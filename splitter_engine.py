"""
Splitter Engine — Dataset splitting backend.

Splits large dataset files into Excel-compatible chunks (≤1,048,570 rows).
Supports: CSV, XLSX, Parquet, Feather, HDF5, Jay, GZip-compressed CSV.

Optimized for performance:
  - Fast binary row counting for uncompressed CSV (instant for multi-GB files).
  - Larger read chunk sizes (250K rows) for better throughput.
  - Vectorised string sanitisation — no slow row-by-row apply().
  - Streaming: CSV and Parquet are never loaded fully into RAM.
"""

import gc
import math
import os
import re
from dataclasses import dataclass
from typing import Callable, Optional

# ───────────────────────────────────────────────────────────────────────────
# Constants
# ───────────────────────────────────────────────────────────────────────────
MAX_ROWS = 1_048_570  # Slightly below Excel's hard limit of 1,048,576

SUPPORTED_EXTENSIONS = {
    ".csv", ".xlsx", ".xls",
    ".parquet", ".pq",
    ".feather", ".ftr",
    ".h5", ".hdf5",
    ".jay",
    ".gz",
}

FILETYPES = [
    ("All Supported",
     "*.csv *.xlsx *.xls *.parquet *.pq *.feather *.ftr *.h5 *.hdf5 *.jay *.gz"),
    ("CSV files",      "*.csv"),
    ("Excel files",    "*.xlsx *.xls"),
    ("Parquet files",  "*.parquet *.pq"),
    ("Feather files",  "*.feather *.ftr"),
    ("HDF5 files",     "*.h5 *.hdf5"),
    ("Jay files",      "*.jay"),
    ("GZip CSV files", "*.gz"),
    ("All files",      "*.*"),
]

# Regex: characters illegal inside an XLSX XML cell
_ILLEGAL_XML_RE = re.compile(
    r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u2028\u2029\ufffe\uffff]'
)

# ───────────────────────────────────────────────────────────────────────────
# Callback type aliases
# ───────────────────────────────────────────────────────────────────────────
ProgressCallback = Callable[[int], None]   # 0-100
LogCallback      = Callable[[str], None]


# ───────────────────────────────────────────────────────────────────────────
# Result container
# ───────────────────────────────────────────────────────────────────────────
@dataclass
class SplitResult:
    """Outcome of a single file-split operation."""
    file_path: str
    num_parts: int
    output_folder: str
    success: bool
    error: Optional[str] = None


# ═══════════════════════════════════════════════════════════════════════════
# XLSX writer — sanitise exotic dtypes so openpyxl never crashes
# ═══════════════════════════════════════════════════════════════════════════
def _write_xlsx(df, out_path: str) -> None:
    import pandas as pd

    df = df.copy()
    for col in df.columns:
        dtype_name = type(df[col].dtype).__name__
        dtype_str  = str(df[col].dtype)

        # Convert PyArrow-backed / nullable extension dtypes → plain objects
        if "ArrowDtype" in dtype_name or dtype_str.startswith(
            ("string[", "Int", "UInt", "Float", "boolean")
        ):
            try:
                df[col] = df[col].to_numpy(dtype=object, na_value=pd.NA)
            except Exception:
                df[col] = df[col].astype(object)

        # Unpack categoricals
        if hasattr(df[col], "cat"):
            df[col] = df[col].astype(object)

        is_string_col = (
            df[col].dtype == object
            or pd.api.types.is_string_dtype(df[col])
        )

        if is_string_col:
            mask = df[col].isna()
            df[col] = df[col].astype(str)
            df[col] = df[col].where(~mask, other=pd.NA)
            # Vectorised: strip illegal XML chars in one shot
            df[col] = df[col].str.replace(_ILLEGAL_XML_RE, "", regex=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")


# ═══════════════════════════════════════════════════════════════════════════
# Fast row counters
# ═══════════════════════════════════════════════════════════════════════════
def _count_csv_rows(csv_path: str, compression: str | None = None) -> int:
    """Count rows without loading the data.

    For uncompressed CSV: counts raw newlines in 8 MB blocks (very fast).
    For gzip CSV: falls back to pandas chunked read.
    """
    if compression is None:
        count = 0
        with open(csv_path, "rb") as fh:
            while True:
                buf = fh.read(8 * 1024 * 1024)
                if not buf:
                    break
                count += buf.count(b"\n")
        return max(count - 1, 0)           # subtract header line
    else:
        import pandas as pd
        total = 0
        for chunk in pd.read_csv(
            csv_path,
            chunksize=500_000,
            compression=compression,
            usecols=[0],
            low_memory=True,
        ):
            total += len(chunk)
        return total


# ═══════════════════════════════════════════════════════════════════════════
# CSV stream-split
# ═══════════════════════════════════════════════════════════════════════════
def _stream_split_csv(
    csv_path: str,
    out_folder: str,
    base_name: str,
    total_rows: int,
    compression: str | None,
    log_fn: LogCallback | None = None,
    progress_fn: ProgressCallback | None = None,
    output_format: str = "xlsx",
) -> int:
    import pandas as pd

    part_num = 0
    rows_in_part = 0
    rows_processed = 0
    writer_path: str | None = None
    first_write = True
    xlsx_buffers: list[pd.DataFrame] = []

    read_kwargs: dict = dict(
        chunksize=250_000,
        compression=compression or "infer",
        low_memory=True,
    )
    if output_format == "xlsx":
        read_kwargs["dtype"] = str
        read_kwargs["keep_default_na"] = False

    reader = pd.read_csv(csv_path, **read_kwargs)

    for chunk in reader:
        offset = 0
        while offset < len(chunk):
            if writer_path is None:
                part_num += 1
                ext = ".xlsx" if output_format == "xlsx" else ".csv"
                writer_path = os.path.join(
                    out_folder, f"{base_name}_part{part_num}{ext}"
                )
                first_write = True
                rows_in_part = 0
                xlsx_buffers = []

            remaining = MAX_ROWS - rows_in_part
            slice_df = chunk.iloc[offset : offset + remaining]

            if output_format == "xlsx":
                xlsx_buffers.append(slice_df)
            else:
                slice_df.to_csv(writer_path, index=False, mode="a",
                                header=first_write)
            first_write = False
            n = len(slice_df)
            rows_in_part  += n
            rows_processed += n
            offset += n

            if rows_in_part >= MAX_ROWS:
                if output_format == "xlsx":
                    _write_xlsx(
                        pd.concat(xlsx_buffers, ignore_index=True), writer_path
                    )
                    xlsx_buffers = []
                if log_fn:
                    log_fn(
                        f"  ✓ Part {part_num}  →  "
                        f"{os.path.basename(writer_path)}  "
                        f"({rows_in_part:,} rows)"
                    )
                if progress_fn and total_rows > 0:
                    progress_fn(min(int(rows_processed / total_rows * 100), 99))
                writer_path = None

    # flush last part
    if writer_path is not None:
        if output_format == "xlsx" and xlsx_buffers:
            _write_xlsx(
                pd.concat(xlsx_buffers, ignore_index=True), writer_path
            )
        if log_fn:
            log_fn(
                f"  ✓ Part {part_num}  →  "
                f"{os.path.basename(writer_path)}  "
                f"({rows_in_part:,} rows)"
            )
        if progress_fn:
            progress_fn(100)

    return part_num


# ═══════════════════════════════════════════════════════════════════════════
# Parquet stream-split (PyArrow batches)
# ═══════════════════════════════════════════════════════════════════════════
def _stream_split_parquet(
    parquet_path: str,
    out_folder: str,
    base_name: str,
    log_fn: LogCallback | None = None,
    progress_fn: ProgressCallback | None = None,
    output_format: str = "xlsx",
) -> int:
    import pyarrow.parquet as pq
    import pandas as pd

    pf = pq.ParquetFile(parquet_path)
    total_rows = pf.metadata.num_rows
    part_num = 0
    rows_processed = 0
    buffer: pd.DataFrame | None = None

    for batch in pf.iter_batches(batch_size=250_000):
        chunk = batch.to_pandas()
        if buffer is not None:
            chunk = pd.concat([buffer, chunk], ignore_index=True)
            buffer = None

        while len(chunk) >= MAX_ROWS:
            part_num += 1
            part_df = chunk.iloc[:MAX_ROWS]
            chunk   = chunk.iloc[MAX_ROWS:]

            ext = ".xlsx" if output_format == "xlsx" else ".csv"
            out_name = f"{base_name}_part{part_num}{ext}"
            out_path = os.path.join(out_folder, out_name)

            if output_format == "xlsx":
                _write_xlsx(part_df, out_path)
            else:
                part_df.to_csv(out_path, index=False)

            rows_processed += len(part_df)
            if log_fn:
                log_fn(f"  ✓ Part {part_num}  →  {out_name}  ({len(part_df):,} rows)")
            if progress_fn and total_rows > 0:
                progress_fn(min(int(rows_processed / total_rows * 100), 99))

            del part_df
            gc.collect()

        if len(chunk) > 0:
            buffer = chunk

    if buffer is not None and len(buffer) > 0:
        part_num += 1
        ext = ".xlsx" if output_format == "xlsx" else ".csv"
        out_name = f"{base_name}_part{part_num}{ext}"
        out_path = os.path.join(out_folder, out_name)
        if output_format == "xlsx":
            _write_xlsx(buffer, out_path)
        else:
            buffer.to_csv(out_path, index=False)
        if log_fn:
            log_fn(f"  ✓ Part {part_num}  →  {out_name}  ({len(buffer):,} rows)")
        if progress_fn:
            progress_fn(100)
        del buffer
        gc.collect()

    return part_num


# ═══════════════════════════════════════════════════════════════════════════
# Loader for non-streamable formats (xlsx, feather, h5, jay)
# ═══════════════════════════════════════════════════════════════════════════
def _load_dataframe(file_path: str, log_fn: LogCallback | None = None):
    import pandas as pd

    ext = os.path.splitext(file_path)[1].lower()
    if log_fn:
        log_fn(f"Loading {ext} file into memory…")

    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(
            file_path, engine="openpyxl" if ext == ".xlsx" else None
        )
    elif ext in (".feather", ".ftr"):
        df = pd.read_feather(file_path)
    elif ext in (".h5", ".hdf5"):
        try:
            with pd.HDFStore(file_path, mode="r") as store:
                keys = store.keys()
                if not keys:
                    raise ValueError("HDF5 file has no datasets.")
                if log_fn:
                    log_fn(f"  HDF5 keys: {keys} – reading '{keys[0]}'")
                df = store[keys[0]]
        except ImportError:
            raise ImportError(
                "The 'tables' (PyTables) package is required for .h5/.hdf5.\n"
                "Install: pip install tables"
            )
    elif ext == ".jay":
        try:
            import datatable as dt  # type: ignore[import-untyped]
            frame = dt.fread(file_path)
            df = frame.to_pandas()
            del frame
        except ImportError:
            raise ImportError(
                "The 'datatable' package is required for .jay files.\n"
                "Install: pip install datatable"
            )
    else:
        raise ValueError(f"Unsupported format: {ext}")

    if log_fn:
        log_fn(f"  Loaded {len(df):,} rows × {len(df.columns)} columns.")
    return df


# ═══════════════════════════════════════════════════════════════════════════
# In-memory DataFrame split (no CSV round-trip)
# ═══════════════════════════════════════════════════════════════════════════
def _direct_split_dataframe(
    df,
    out_folder: str,
    base_name: str,
    log_fn: LogCallback | None = None,
    progress_fn: ProgressCallback | None = None,
    output_format: str = "xlsx",
) -> int:
    total_rows = len(df)
    num_chunks = math.ceil(total_rows / MAX_ROWS) if total_rows > 0 else 1
    part_num = 0

    for start in range(0, total_rows, MAX_ROWS):
        part_num += 1
        part_df = df.iloc[start : start + MAX_ROWS]

        ext = ".xlsx" if output_format == "xlsx" else ".csv"
        out_name = f"{base_name}_part{part_num}{ext}"
        out_path = os.path.join(out_folder, out_name)

        if output_format == "xlsx":
            _write_xlsx(part_df, out_path)
        else:
            part_df.to_csv(out_path, index=False)

        if log_fn:
            log_fn(f"  ✓ Part {part_num}  →  {out_name}  ({len(part_df):,} rows)")
        if progress_fn and num_chunks > 0:
            progress_fn(int(part_num / num_chunks * 100))

    if progress_fn:
        progress_fn(100)
    return part_num


# ═══════════════════════════════════════════════════════════════════════════
# Public API — split a single file
# ═══════════════════════════════════════════════════════════════════════════
def split_file(
    file_path: str,
    output_dir: str | None = None,
    output_format: str = "xlsx",
    progress_fn: ProgressCallback | None = None,
    log_fn: LogCallback | None = None,
) -> SplitResult:
    """Split *file_path* into Excel-sized chunk files.

    Parameters
    ----------
    file_path : str
        Path to the input dataset file.
    output_dir : str | None
        Directory for output parts (default: ``splitted/`` next to file).
    output_format : str
        ``"xlsx"`` or ``"csv"``.
    progress_fn : callback(int)
        Called with a percentage 0-100 as the file is processed.
    log_fn : callback(str)
        Called with human-readable log messages.

    Returns
    -------
    SplitResult
        Dataclass with ``success``, ``num_parts``, ``output_folder``, ``error``.
    """
    try:
        ext = os.path.splitext(file_path)[1].lower()
        base_name = os.path.splitext(os.path.basename(file_path))[0]

        if ext not in SUPPORTED_EXTENSIONS:
            return SplitResult(file_path, 0, "", False,
                               f"Unsupported format: {ext}")
        if not os.path.isfile(file_path):
            return SplitResult(file_path, 0, "", False,
                               f"File not found: {file_path}")

        out_folder = output_dir or os.path.join(
            os.path.dirname(os.path.abspath(file_path)), "splitted"
        )
        os.makedirs(out_folder, exist_ok=True)

        file_size_mb = os.path.getsize(file_path) / (1024 * 1024)
        if log_fn:
            log_fn(f"File: {os.path.basename(file_path)}  "
                   f"({file_size_mb:,.1f} MB)")
            log_fn(f"Output → {out_folder}  |  Format: {output_format.upper()}")

        # ── CSV / GZip CSV ────────────────────────────────────────────
        if ext in (".csv", ".gz"):
            compression = "gzip" if ext == ".gz" else None
            if log_fn:
                log_fn("Counting rows…")
            total_rows = _count_csv_rows(file_path, compression)
            if log_fn:
                log_fn(f"Total rows: {total_rows:,}")
            if total_rows == 0:
                if log_fn:
                    log_fn("⚠  Empty file — nothing to split.")
                return SplitResult(file_path, 0, out_folder, True)

            num_parts = _stream_split_csv(
                file_path, out_folder, base_name, total_rows, compression,
                log_fn=log_fn, progress_fn=progress_fn,
                output_format=output_format,
            )

        # ── Parquet ───────────────────────────────────────────────────
        elif ext in (".parquet", ".pq"):
            import pyarrow.parquet as pq
            pf = pq.ParquetFile(file_path)
            total_rows = pf.metadata.num_rows
            if log_fn:
                log_fn(f"Total rows: {total_rows:,}")
            if total_rows == 0:
                if log_fn:
                    log_fn("⚠  Empty file — nothing to split.")
                return SplitResult(file_path, 0, out_folder, True)

            num_parts = _stream_split_parquet(
                file_path, out_folder, base_name,
                log_fn=log_fn, progress_fn=progress_fn,
                output_format=output_format,
            )

        # ── Other formats (xlsx, feather, h5, jay) ────────────────────
        else:
            df = _load_dataframe(file_path, log_fn=log_fn)
            total_rows = len(df)
            if total_rows == 0:
                if log_fn:
                    log_fn("⚠  Empty file — nothing to split.")
                del df
                gc.collect()
                return SplitResult(file_path, 0, out_folder, True)

            num_parts = _direct_split_dataframe(
                df, out_folder, base_name,
                log_fn=log_fn, progress_fn=progress_fn,
                output_format=output_format,
            )
            del df
            gc.collect()

        if log_fn:
            log_fn(f"✅  Done — {num_parts} part(s) created.")
        if progress_fn:
            progress_fn(100)

        return SplitResult(file_path, num_parts, out_folder, True)

    except Exception as exc:
        if log_fn:
            log_fn(f"❌  Error: {exc}")
        return SplitResult(file_path, 0, "", False, str(exc))

    finally:
        gc.collect()
