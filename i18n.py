import configparser
from pathlib import Path
import sys


def _resolve_locale_dir() -> Path:
    # In a PyInstaller one-file build, bundled data files are unpacked under _MEIPASS.
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass) / "locale"
    return Path(__file__).resolve().parent / "locale"


_LOCALE_DIR = _resolve_locale_dir()
_strings: dict = {}

_FALLBACKS = {
    "de": {
        "app_title": "Excel Spalten-Extraktion",
        "sheet_name_merged": "Zusammengefuehrt",
        "section_input": "Eingabedateien",
        "btn_select_files": "Dateien auswaehlen",
        "no_files_selected": "Keine Eingabedateien ausgewaehlt",
        "files_selected": "{count} Datei(en) ausgewaehlt: {preview}",
        "section_options": "Optionen",
        "label_output_mode": "Ausgabemodus",
        "mode_single": "Eine Datei",
        "mode_split": "Gesplittete Dateien",
        "label_columns": "Spalten (z. B. G,H,N,O)",
        "label_ignore_rows": "Zeilen ignorieren (z. B. 1,3-5)",
        "section_output": "Ausgabe",
        "btn_select_target": "Ziel waehlen",
        "btn_start": "Verarbeitung starten",
        "dlg_select_files_title": "Eingabedateien auswaehlen",
        "ft_excel": "Excel-Dateien",
        "ft_all": "Alle Dateien",
        "dlg_save_output_title": "Ausgabedatei waehlen",
        "dlg_select_folder_title": "Ausgabeordner waehlen",
        "hint_title": "Hinweis",
        "err_title": "Fehler",
        "done_title": "Fertig",
        "err_processing_title": "Fehler bei der Verarbeitung",
        "warn_no_files": "Bitte zuerst Eingabedateien auswaehlen.",
        "err_file_missing": "Eingabedatei existiert nicht mehr: {path}",
        "err_invalid_cols_title": "Ungueltige Spaltenangabe",
        "warn_no_cols": "Bitte mindestens eine gueltige Spalte angeben.",
        "err_invalid_rows_title": "Ungueltige Zeilenangabe",
        "warn_no_target": "Bitte ein Ausgabeziel angeben.",
        "done_single": "Verarbeitung abgeschlossen.\\nAusgabe: {path}\\nGeschriebene Zeilen: {rows}",
        "done_split": "Verarbeitung abgeschlossen.\\nErzeugte Dateien: {count}\\nGeschriebene Zeilen gesamt: {total}\\nOrdner: {folder}",
        "notice_missing_cols": "Hinweis: Uebersprungen, da Spalten fehlen ({cols}) in Datei '{file}', Arbeitsmappe '{sheet}'.",
        "err_invalid_row_range": "Ungueltiger Zeilenbereich: '{range}'. Beispiel: 1,3-5,10",
        "err_invalid_row_num": "Ungueltige Zeilennummer: '{num}'. Zeilen muessen >= 1 sein.",
    },
    "en": {
        "app_title": "Excel Column Extraction",
        "sheet_name_merged": "Merged",
        "section_input": "Input Files",
        "btn_select_files": "Select files",
        "no_files_selected": "No input files selected",
        "files_selected": "{count} file(s) selected: {preview}",
        "section_options": "Options",
        "label_output_mode": "Output mode",
        "mode_single": "Single file",
        "mode_split": "Split files",
        "label_columns": "Columns (e.g. G,H,N,O)",
        "label_ignore_rows": "Ignore rows (e.g. 1,3-5)",
        "section_output": "Output",
        "btn_select_target": "Choose target",
        "btn_start": "Start processing",
        "dlg_select_files_title": "Select input files",
        "ft_excel": "Excel files",
        "ft_all": "All files",
        "dlg_save_output_title": "Choose output file",
        "dlg_select_folder_title": "Choose output folder",
        "hint_title": "Note",
        "err_title": "Error",
        "done_title": "Done",
        "err_processing_title": "Processing error",
        "warn_no_files": "Please select input files first.",
        "err_file_missing": "Input file no longer exists: {path}",
        "err_invalid_cols_title": "Invalid column specification",
        "warn_no_cols": "Please specify at least one valid column.",
        "err_invalid_rows_title": "Invalid row specification",
        "warn_no_target": "Please specify an output target.",
        "done_single": "Processing complete.\\nOutput: {path}\\nRows written: {rows}",
        "done_split": "Processing complete.\\nFiles created: {count}\\nTotal rows written: {total}\\nFolder: {folder}",
        "notice_missing_cols": "Notice: Skipped, columns missing ({cols}) in file '{file}', sheet '{sheet}'.",
        "err_invalid_row_range": "Invalid row range: '{range}'. Example: 1,3-5,10",
        "err_invalid_row_num": "Invalid row number: '{num}'. Rows must be >= 1.",
    },
}


def load(lang: str) -> None:
    global _strings
    lang = (lang or "de").strip().lower()
    base = _FALLBACKS.get(lang, _FALLBACKS["de"]).copy()

    path = _LOCALE_DIR / f"{lang}.ini"
    if not path.exists():
        _strings = base
        return

    config = configparser.ConfigParser(interpolation=None, delimiters=("=",))
    config.read(path, encoding="utf-8")
    loaded = dict(config["strings"]) if "strings" in config else {}
    base.update(loaded)
    _strings = base


def t(key: str, **kwargs) -> str:
    raw = _strings.get(key, key)
    if kwargs:
        try:
            raw = raw.format(**kwargs)
        except (KeyError, ValueError):
            pass
    return raw.replace("\\n", "\n")
