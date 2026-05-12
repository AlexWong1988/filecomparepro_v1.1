# ⬡ FileCompare Pro v1.0

**Portable file comparison tool for Windows 11** — compare Excel, CSV, Text, JSON, XML, Config, and Code files with a modern dark UI.

---

## Features

- **Excel Comparison** — cell-by-cell diff with sheet selector, column/row highlighting
- **CSV / TSV** — grid-based comparison with cell-level change detection
- **Text / Code / Markdown** — side-by-side diff with line numbers, synced scrolling
- **JSON** — pretty-printed, sorted-key comparison for structural diffs
- **XML** — auto-formatted before diffing for cleaner results
- **Config files** — INI, YAML, TOML, ENV, properties
- **Code files** — Python, JS, TS, Java, C#, Go, Rust, SQL, HTML, CSS, and more

### UI Features

- 🎨 Midnight Teal dark theme — easy on the eyes
- 🔀 Color-coded diffs: green (added), red (deleted), yellow (modified)
- ↕️ Synchronized scroll for side-by-side text views
- 🔍 Diff navigation (Prev/Next) to jump between changes
- 📊 Summary stats bar with change counts
- 💡 Hover tooltips on modified Excel/CSV cells
- 📄 Export to TXT or HTML reports
- ⇄ Swap files with one click
- ☑️ Toggle unchanged lines on/off

---

## Quick Start (Run from Source)

```bash
pip install customtkinter openpyxl
python file_compare_pro.py
```

## Build Portable EXE (Windows 11)

```bash
# 1. Open terminal in this folder
# 2. Run:
build.bat
# 3. Output: dist\FileComparePro\FileComparePro.exe
```

Distribute the entire `dist\FileComparePro\` folder — no installation needed on target machines.

---

## Supported File Types

| Category | Extensions                                                        |
|----------|-------------------------------------------------------------------|
| Excel    | `.xlsx`, `.xls`                                                   |
| CSV      | `.csv`, `.tsv`                                                    |
| Text     | `.txt`, `.log`, `.md`, `.rst`                                     |
| JSON     | `.json`                                                           |
| XML      | `.xml`                                                            |
| Config   | `.ini`, `.cfg`, `.conf`, `.yaml`, `.yml`, `.toml`, `.env`         |
| Code     | `.py`, `.js`, `.ts`, `.java`, `.cs`, `.cpp`, `.go`, `.rs`, `.sql` |
|          | `.rb`, `.php`, `.swift`, `.html`, `.css`, `.jsx`, `.tsx`, `.vue`  |

---

## Requirements

- Python 3.10+
- Windows 10/11
- Dependencies: `customtkinter`, `openpyxl`, `pyinstaller` (build only)
