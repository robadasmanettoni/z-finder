# Z-Finder

Fast file search for Windows with wildcard support, multi-thread scanning, dark mode UI and advanced filters.

![Python](https://img.shields.io/badge/Python-3.10%2B-blue?logo=python)
![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey?logo=windows)
![License](https://img.shields.io/badge/License-MIT-green)

---

## Features

- **Wildcard search** — `*` for any sequence, `?` for a single character
  - `relazione` → finds all files containing "relazione" in the name
  - `report_202*` → finds `report_2023.xlsx`, `report_2024.pdf` …
  - `micr?soft` → finds `Microsoft Excel.lnk`, `Microsoft Word.lnk` …
- **Multi-thread scanning** — up to 16 parallel threads, optimized for NTFS
- **Dark mode UI** — clean and modern interface built with Tkinter
- **Advanced filters** — filter results by date (creation, modification, access) and file size
- **File type filter** — All, Files only, Folders only, Documents, Images, Video
- **Case sensitive search** — optional toggle
- **Recursive search** — enable/disable subdirectory scanning
- **Emoji icons** — quick visual identification of file types
- **Context menu** — open file, open folder, copy path
- **Sortable columns** — click any column header to sort results
- **Protection against NTFS junction point loops** — via file ID tracking (st_dev + st_ino)
- **Result cap** — maximum 50,000 results with user notification

---

## Requirements

- Windows 10 / 11
- Python 3.10 or higher
- No external dependencies — uses only the Python standard library

---

## Installation

```bash
git clone https://github.com/robadasmanettoni/z-finder.git
cd z-finder
python Z-Finder.pyw
```

Or simply download `Z-Finder.pyw` and run it directly.

---

## Usage

1. Select a **drive or path** from the dropdown, or paste a path manually
2. Type a **search keyword** in the search field (wildcards supported)
3. Optionally set **Type**, **Advanced filters** (date, size) and other options
4. Press **▶ Cerca** or hit `Enter`

### Wildcard reference

| Pattern | Matches |
|---|---|
| `relazione` | any file containing "relazione" |
| `*.pdf` | all PDF files |
| `report_202*` | files starting with "report_202" |
| `dis?gno*` | "disegno", "disugno", etc. |
| `*budget*2024*` | files containing both "budget" and "2024" |

### Advanced filters

Expand **▼ Filtri avanzati** to filter by:

- **Date type** — Modification, Creation, Access
- **Mode** — Exact date or Period (date range)
- **Size** — ≥ / ≤ / = with unit (B, KB, MB, GB, TB)

---

## Notes

- **Windows only** — `st_ctime` is used as creation date (on Linux/Mac it means last metadata change), and `os.startfile()` is a Windows-only API
- The program scans drives and network shares available at launch
- Network drives are shown with their UNC path (e.g. `\\server\share`)

---

## License

MIT — feel free to use, modify and distribute.
