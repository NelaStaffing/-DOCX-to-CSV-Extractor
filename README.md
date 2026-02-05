# DOCX → CSV Extractor

A desktop application that extracts structured data from Word documents (.docx) and outputs a CSV file with geographic and transcription metadata.

## Features

- Batch process multiple `.docx` files from a folder
- Automatic city-to-region/state lookup
- Sorted output by geographic tier (US → Canada → Latin America → Other)
- Summary report of processed files and unmatched cities

## Requirements

- Python 3.8+
- Dependencies:
  - `python-docx`
  - `tkinter` (included with Python on Windows)

## Installation

1. Clone or download this repository
2. Create a virtual environment (optional but recommended):
   ```bash
   python -m venv .venv
   .venv\Scripts\activate  # Windows
   ```
3. Install dependencies:
   ```bash
   pip install python-docx pyinstaller
   ```

## Usage

### Running from Source

```bash
python extract_app.py
```

### Using the Application

1. Click **Browse** next to "Source Folder" and select the folder containing your `.docx` files
2. Click **Browse** next to "Output Folder" and select where to save results
3. Click **Extract** to process all files

### Output Files

- **results.csv** – Extracted data with columns:
  - `StateAbbreviation`, `RegionState`, `City`, `District`, `Author`, `Date`, `Batch`, `Transcription`
- **summary.txt** – Processing summary and list of unmatched cities

## Building the Executable

### Quick Build (One-File)

```bash
pyinstaller --onefile --windowed --icon=app_icon.ico --add-data "lookup.py;." --name extract_app extract_app.py
```

### Using the Spec File

```bash
pyinstaller extract_app.spec
```

The executable will be created in the `dist/` folder.

### Build Options Explained

| Option | Description |
|--------|-------------|
| `--onefile` | Bundle everything into a single `.exe` |
| `--windowed` | No console window (GUI only) |
| `--icon=app_icon.ico` | Application icon |
| `--add-data "lookup.py;."` | Include the city lookup module |

## Updating the City Lookup

To regenerate `lookup.py` from `city_lookup.csv`:

```bash
python generate_csv_map.py
```

## Document Format

The application expects `.docx` files with the following structure:

```
City, STATE
District (optional)
Author Name
Monday, January 26, 2026
[Transcription content...]
```

## Troubleshooting

- **"No Match Found" for cities** – Add missing cities to `city_lookup.csv` and regenerate `lookup.py`
- **Date not detected** – Ensure date follows format: `Month DD, YYYY` or `DayOfWeek, Month DD, YYYY`
- **Silent failures** – Check `summary.txt` for failed file count
