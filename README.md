# Dataset Splitter

A professional desktop GUI application for splitting large dataset files into **Excel-compatible chunks** (≤ 1,048,570 rows per file).

![Python](https://img.shields.io/badge/Python-3.10%2B-blue)
![License](https://img.shields.io/badge/License-MIT-green)

---

## Features

- **Multi-format support** — CSV, XLSX/XLS, Parquet, Feather, HDF5, Jay, GZip-compressed CSV.
- **Streaming split** — CSV and Parquet files are never fully loaded into RAM, enabling multi-GB file processing.
- **Fast row counting** — Binary newline counting for uncompressed CSV (instant even for huge files).
- **Output formats** — Split into XLSX (preserves data types) or CSV (faster for very large files).
- **Drag & drop** — Drop files directly onto the window (via `windnd` or `tkinterdnd2`).
- **Duplicate prevention** — Normalised path comparison ensures the same file isn't added twice.
- **Per-file & overall progress bars** with percentage labels.
- **Background processing** — GUI stays fully responsive during splits.
- **Dark-themed UI** — Clean, professional Catppuccin Mocha-inspired colour scheme.

---

## Quick Start

### 1. Clone the repository

```bash
git clone https://github.com/DazedSaturn07/Dataset_Splitter.git
cd Dataset_Splitter
```

### 2. Create a virtual environment (recommended)

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Run the application

```bash
python dataset_splitter.py
```

---

## Supported File Formats

| Format | Extensions | Notes |
|--------|-----------|-------|
| CSV | `.csv` | Streamed — low memory usage |
| GZip CSV | `.gz` | Streamed via pandas |
| Excel | `.xlsx`, `.xls` | Loaded into memory |
| Parquet | `.parquet`, `.pq` | Streamed via PyArrow batches |
| Feather | `.feather`, `.ftr` | Loaded into memory |
| HDF5 | `.h5`, `.hdf5` | Requires `tables` package |
| Jay | `.jay` | Requires `datatable` package |

---

## Optional Dependencies

These are only needed if you work with specific formats:

```bash
pip install windnd          # Windows drag-and-drop support
pip install tkinterdnd2     # Cross-platform drag-and-drop
pip install tables          # HDF5 file support
pip install datatable       # Jay file support
```

---

## Project Structure

```
├── dataset_splitter.py   # GUI application (Tkinter)
├── splitter_engine.py    # Backend splitting logic
├── requirements.txt      # Core Python dependencies
├── package.json          # Node/datatable version ref
└── README.md
```

---

## How It Works

1. **Add files** via drag-and-drop or the file browser dialog.
2. **Choose output format** — XLSX or CSV.
3. **Click "Split All Files"** — each file is processed sequentially in a background thread.
4. Split parts are saved into a `splitted/` folder next to the source file.

Each output file contains at most **1,048,570 rows** (just below Excel's hard limit of 1,048,576).

---

## License

MIT
