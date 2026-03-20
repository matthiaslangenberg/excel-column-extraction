# Excel Column Extraction

Excel Column Extraction is a small desktop app built with Tkinter and `openpyxl`. It lets you select one or more Excel workbooks, keep only specific columns, optionally ignore selected row numbers or ranges, and export the result either as one merged workbook or as one output workbook per input file.

## Features

- Select multiple Excel files from a desktop UI
- Keep only the columns you want, for example `G,H,N,O`
- Ignore specific rows or row ranges, for example `1,3-5,10`
- Export everything into:
  - one merged workbook, or
  - separate workbooks for each selected input file
- Automatically resize output columns
- Skip sheets that do not contain the required columns and add a notice row to the output
- Switch the UI language between German, English, Dutch, and French
- Store theme, font, colors, padding, and default language in `app_style.config`

## Requirements

- Python 3
- Tkinter available in your Python installation
- `openpyxl`

## Installation

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install openpyxl
```

## Run

```bash
python3 main.py
```

## How It Works

1. Select one or more Excel files.
2. Choose the output mode:
   - `Single file`: merge all processed rows into one workbook
   - `Split files`: create one output workbook per selected input file
3. Enter the columns to keep, separated by commas or semicolons.
4. Optionally enter rows to ignore.
5. Choose the output file or folder.
6. Start processing.

Supported input formats in the file picker:

- `.xlsx`
- `.xlsm`
- `.xltx`
- `.xltm`

## Output Behavior

- In merged mode, the header row is written only once, from the first processed sheet that contributes data.
- Rows listed in the ignore field are skipped before writing output.
- Rows where all selected values are empty are skipped.
- String values are trimmed.
- Numeric `0`, empty strings, whitespace-only strings, and boolean values are treated as empty.
- If a sheet does not contain all requested columns, it is skipped and a notice row is written to the output workbook.

## Configuration

The app reads visual settings and the default UI language from [`app_style.config`](app_style.config).

Available sections:

- `theme`
- `layout`
- `font`
- `color`
- `app`

Important keys:

- `app.language`: default UI language (`de`, `en`, `nl`, `fr`)
- `theme.name`: ttk theme name, for example `clam`
- `layout.frame_padding`: outer spacing
- `font.family` and `font.size`
- colors for window, labels, buttons, and input fields

Language changes made in the app are written back to `app_style.config`.

## Project Structure

- [`main.py`](main.py): UI and Excel processing logic
- [`i18n.py`](i18n.py): locale loading and translation helper
- [`locale/`](locale): translation files
- [`app_style.config`](app_style.config): theme and app settings

## Notes

- The default output filename in single-file mode is `output_spalten.xlsx`.
- The default columns are `G, H, N, O`.
- The code includes support for PyInstaller-style bundled locale files via `sys._MEIPASS`.
