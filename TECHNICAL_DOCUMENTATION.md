# Technical Documentation — DOCX → CSV Extractor

## Overview
This project is a Windows-friendly Python desktop application that batch-processes Microsoft Word documents (`.docx`) and generates:

- `results.csv` — extracted and normalized records
- `summary.txt` — processing counts and unmatched city diagnostics

The app provides a minimal GUI (Tkinter) to select input/output folders and runs extraction logic over all `.docx` files in the selected source directory.

## Project Layout

- `extract_app.py`
  - Main application entry point
  - GUI and extraction pipeline
- `lookup.py`
  - Auto-generated module containing `CITY_MAP` (dictionary) used to map city names to `Region` and `State`
- `city_lookup.csv`
  - Source data used to generate `lookup.py`
- `generate_csv_map.py`
  - Utility script that regenerates `lookup.py` from `city_lookup.csv`
- `extract_app.spec`
  - PyInstaller spec used to build the Windows executable
- `app_icon.ico`
  - Application icon used by the built executable

## Runtime Dependencies

- Python 3.8+
- `python-docx` (imported as `from docx import Document`)
- Tkinter (bundled with standard Windows Python distributions)

## Build/Packaging Dependencies

- `pyinstaller`

## Execution Model

### Entry Point
`extract_app.py` runs `build_gui()` when executed as a script:

- Creates the Tkinter root window
- Allows selecting:
  - **Source Folder** (contains `.docx` files)
  - **Output Folder** (where `results.csv` and `summary.txt` are written)
- Runs extraction when the user clicks **Extract**

### Bundle-root Detection (PyInstaller Support)
The app uses `sys.frozen` / `sys._MEIPASS` to locate bundled resources (specifically the icon):

- When frozen (running as `.exe`): `BUNDLE_ROOT = sys._MEIPASS`
- When running from source: `BUNDLE_ROOT = directory of extract_app.py`

`ICON_PATH = os.path.join(BUNDLE_ROOT, 'app_icon.ico')`

## DOCX Parsing and Extraction

### Source Assumptions
Each `.docx` file is expected to have meaningful content in paragraph text. Empty paragraphs are ignored.

The extractor reads paragraphs as:

- `paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]`

If fewer than 2 non-empty paragraphs exist, the file is considered invalid and extraction for that file fails.

### Extraction Heuristics (`extract_from_docx`)
The function `extract_from_docx(path)` returns:

- `raw_city`
- `key_city`
- `district`
- `author`
- `date_`
- `batch`
- `transcription`

#### City
- `raw_city = paras[0]` (first non-empty paragraph)
- `key_city` is used for lookup:
  - Takes the part before the first comma
  - Trims
  - Lowercases

Example:

- `raw_city`: `NARVON, PA`
- `key_city`: `narvon`

#### Date Detection
The code scans paragraphs 1 through 5 for a date-like line using `DATE_RE`.

Current supported patterns include:

- `January 26,`
- `January 26, 2026`
- `Monday, January 26, 2026`

Regex:

```python
DATE_RE = re.compile(r'^(?:[A-Za-z]+,\s*)?[A-Za-z]+ \d{1,2},(?:\s*\d{4})?')
```

The first matching paragraph index is treated as the date line.

#### District / Author / Transcription
If a date is found at paragraph index `date_idx`:

- `date_ = paras[date_idx]`
- `author = paras[date_idx - 1]` (if present)
- `district = paras[date_idx - 2]` (if present)
- `transcription = "\n".join(paras[date_idx + 1:])`

If no date is detected (`date_idx is None`), it falls back to a less-structured parse:

- `date_ = ''`
- `author = paras[1]` (if present)
- `district = ''`
- `transcription = "\n".join(paras[2:])`

#### Batch
`batch` is derived from the filename without extension:

- `batch = os.path.splitext(os.path.basename(path))[0]`

## City → Region/State Lookup

### Lookup Data Source
`lookup.py` contains `CITY_MAP`, a dictionary keyed by `key_city`.

Each value is expected to be a mapping like:

```python
{
  "Region": "...",
  "State": "..."
}
```

At runtime:

- `lookup = CITY_MAP.get(key_city, {})`
- `region = lookup.get('Region', '')`
- `state = lookup.get('State', 'No Match Found')`

### Unmatched City Tracking
If `state == 'No Match Found'`, the app records `raw_city` in `unmatched_cities` and includes it in `summary.txt`.

## CSV Output

### Output Files
Written to the chosen output folder:

- `results.csv` (UTF-8 with BOM via `utf-8-sig`)
- `summary.txt` (UTF-8)

### CSV Columns
The CSV header is defined by `FIELDNAMES`:

- `StateAbbreviation`
- `StateFullName`
- `RegionState`
- `City`
- `District`
- `Author`
- `Date`
- `Batch`
- `Transcription`

### Column Semantics

- `StateAbbreviation`
  - Derived from the text after the comma in `raw_city` if present (e.g., `PA` from `NARVON, PA`)
  - Empty string if not present
- `StateFullName`
  - Comes from lookup `state` (e.g., `PENNSYLVANIA`, `CANADA`, etc.)
  - `No Match Found` if lookup fails
- `RegionState`
  - If `region` exists: `"{region}, {state}"`
  - Else: `state`
- `City`
  - The original `raw_city` (first paragraph)
- `District`, `Author`, `Date`, `Batch`, `Transcription`
  - As extracted from the DOCX as described above

### Sorting
Before writing, rows are sorted with a tiered key:

- Tier 0: likely US (state abbreviation matches `^[A-Z]{2,3}$`)
- Tier 1: Canadian provinces (`CANADIAN_PROVINCES` set)
- Tier 2: Latin American country codes (`LATIN_COUNTRIES` set)
- Tier 3: everything else

Final sort key:

- `(tier, StateAbbreviation, City)`

## Summary Output (`summary.txt`)
Contains:

- Total processed count
- Total failed count
- Unmatched city list (if any)

## Error Handling

- Parsing failures are caught per-file inside `do_extract`.
- Failures increment a `fail` counter.
- The exception is not currently logged; only the count is reported.

## Building the Windows Executable

### Recommended (Spec File)
From the project folder:

```powershell
python -m PyInstaller extract_app.spec
```

Artifacts:

- `dist/` — contains the built executable and support files (depending on spec settings)
- `build/` — intermediate build output

### Notes
- If `pyinstaller` is installed but not found as a command, using `python -m PyInstaller ...` avoids PATH issues.
- The application icon is configured in `extract_app.spec`.

## Regenerating `lookup.py`
If `city_lookup.csv` is updated, regenerate the lookup module:

```powershell
python generate_csv_map.py
```

This will recreate `lookup.py` (auto-generated; do not edit by hand).
