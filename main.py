import configparser
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from numbers import Number

from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string


# =========================
# KONFIGURATION
# =========================
DEFAULT_OUTPUT_FILE = "output_spalten.xlsx"
DEFAULT_COLUMNS_TO_KEEP = ["G", "H", "N", "O"]
STYLE_CONFIG_FILE = "app_style.config"


# =========================
# HILFSFUNKTIONEN
# =========================
def normalize_column_letters(columns):
    normalized = []
    for col in columns:
        col = str(col).strip().upper()
        if not col:
            continue
        column_index_from_string(col)  # validiert
        normalized.append(col)
    return normalized


def parse_columns(raw_text):
    tokens = []
    for part in raw_text.replace(";", ",").split(","):
        cleaned = part.strip()
        if cleaned:
            tokens.append(cleaned)
    return normalize_column_letters(tokens)


def parse_ignored_rows(raw_text):
    ignored_rows = set()
    normalized = raw_text.strip()
    if not normalized:
        return ignored_rows

    for token in normalized.replace(";", ",").split(","):
        part = token.strip()
        if not part:
            continue

        if "-" in part:
            start_text, end_text = part.split("-", 1)
            start = int(start_text.strip())
            end = int(end_text.strip())
            if start < 1 or end < 1 or end < start:
                raise ValueError(
                    f"Ungueltiger Zeilenbereich: '{part}'. Beispiel: 1,3-5,10"
                )
            ignored_rows.update(range(start, end + 1))
        else:
            row = int(part)
            if row < 1:
                raise ValueError(
                    f"Ungueltige Zeilennummer: '{part}'. Zeilen muessen >= 1 sein."
                )
            ignored_rows.add(row)

    return ignored_rows


def get_missing_columns(ws, columns_to_keep):
    return [
        col for col in columns_to_keep if column_index_from_string(col) > ws.max_column
    ]


def append_missing_columns_notice(ws_out, state, input_path, sheet_name, missing_columns):
    target_row = state["next_row"]
    missing_text = ", ".join(missing_columns)
    file_name = Path(input_path).name
    ws_out.cell(
        row=target_row,
        column=1,
        value=(
            "Hinweis: Uebersprungen, da Spalten fehlen "
            f"({missing_text}) in Datei '{file_name}', Arbeitsmappe '{sheet_name}'."
        ),
    )
    state["next_row"] += 1


def autosize_columns(ws):
    for column_cells in ws.columns:
        column_cells = tuple(column_cells)
        if not column_cells:
            continue

        max_length = 0
        column_letter = column_cells[0].column_letter
        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = min(max_length + 2, 60)


def create_output_workbook(sheet_name="Zusammengefuehrt"):
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = sheet_name
    return wb_out, ws_out


def normalize_cell_value(value):
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped or stripped == "0":
            return None
        return stripped

    if isinstance(value, bool):
        return None

    if isinstance(value, Number):
        if value == 0:
            return None
        return value

    return None


def append_selected_rows_from_sheet(
    ws_in,
    ws_out,
    col_indices,
    ignored_rows,
    state,
):
    max_row = ws_in.max_row
    added_rows = 0

    for row_idx in range(1, max_row + 1):
        if row_idx in ignored_rows:
            continue

        # Kopfzeile nur einmal aus der ersten verarbeiteten Tabelle uebernehmen.
        if row_idx == 1 and state["header_written"]:
            continue

        row_values = []
        for in_col_idx in col_indices:
            value = ws_in.cell(row=row_idx, column=in_col_idx).value
            row_values.append(normalize_cell_value(value))

        if all(value is None for value in row_values):
            continue

        target_row = state["next_row"]
        for out_col_idx, value in enumerate(row_values, start=1):
            ws_out.cell(row=target_row, column=out_col_idx, value=value)

        state["next_row"] += 1
        added_rows += 1
        if row_idx == 1:
            state["header_written"] = True

    return added_rows


def append_from_workbook(input_path, ws_out, columns_to_keep, ignored_rows, state):
    added_rows = 0
    col_indices = [column_index_from_string(col) for col in columns_to_keep]

    wb_in = load_workbook(input_path, data_only=True)
    try:
        for sheet_name in wb_in.sheetnames:
            ws_in = wb_in[sheet_name]
            missing_columns = get_missing_columns(ws_in, columns_to_keep)
            if missing_columns:
                append_missing_columns_notice(
                    ws_out=ws_out,
                    state=state,
                    input_path=input_path,
                    sheet_name=sheet_name,
                    missing_columns=missing_columns,
                )
                continue

            added_rows += append_selected_rows_from_sheet(
                ws_in=ws_in,
                ws_out=ws_out,
                col_indices=col_indices,
                ignored_rows=ignored_rows,
                state=state,
            )
    finally:
        wb_in.close()

    return added_rows


def process_to_single_file(input_files, output_file, columns_to_keep, ignored_rows):
    wb_out, ws_out = create_output_workbook()
    state = {"next_row": 1, "header_written": False}
    total_added_rows = 0

    try:
        for input_file in input_files:
            total_added_rows += append_from_workbook(
                input_path=input_file,
                ws_out=ws_out,
                columns_to_keep=columns_to_keep,
                ignored_rows=ignored_rows,
                state=state,
            )

        autosize_columns(ws_out)
        wb_out.save(output_file)
    finally:
        wb_out.close()

    return total_added_rows


def process_to_split_files(input_files, output_dir, columns_to_keep, ignored_rows):
    created_files = []
    for input_file in input_files:
        wb_out, ws_out = create_output_workbook()
        state = {"next_row": 1, "header_written": False}

        try:
            added_rows = append_from_workbook(
                input_path=input_file,
                ws_out=ws_out,
                columns_to_keep=columns_to_keep,
                ignored_rows=ignored_rows,
                state=state,
            )

            autosize_columns(ws_out)
            output_file = output_dir / f"{Path(input_file).stem}_spalten.xlsx"
            wb_out.save(output_file)
            created_files.append((output_file, added_rows))
        finally:
            wb_out.close()

    return created_files


def load_style_config(config_path):
    config = configparser.ConfigParser()
    config.read_dict(
        {
            "theme": {
                "name": "clam",
            },
            "layout": {
                "frame_padding": "16",
            },
            "font": {
                "family": "Helvetica",
                "size": "11",
            },
            "color": {
                "window_bg": "#f7f9fc",
                "frame_bg": "#f7f9fc",
                "label_fg": "#1f2937",
                "button_bg": "#1d4ed8",
                "button_fg": "#ffffff",
                "button_bg_active": "#1e40af",
                "button_fg_active": "#ffffff",
                "entry_bg": "#ffffff",
                "entry_fg": "#111827",
                "entry_border": "#93a3b8",
            },
        }
    )

    if config_path.exists():
        config.read(config_path, encoding="utf-8")

    return config


def get_config_int(config, section, option, fallback):
    try:
        return config.getint(section, option)
    except ValueError:
        return fallback


class ExcelExtractApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Spalten-Extraktion")
        self.root.minsize(760, 360)

        self.script_dir = Path(__file__).resolve().parent
        self.selected_inputs = []
        self.style_config = load_style_config(self.script_dir / STYLE_CONFIG_FILE)

        self.mode_var = tk.StringVar(value="single")
        self.columns_var = tk.StringVar(value=", ".join(DEFAULT_COLUMNS_TO_KEEP))
        self.ignore_rows_var = tk.StringVar(value="")
        self.target_var = tk.StringVar(
            value=str((self.script_dir / DEFAULT_OUTPUT_FILE).resolve())
        )
        self.files_label_var = tk.StringVar(value="Keine Eingabedateien ausgewaehlt")
        self.frame_padding = get_config_int(
            self.style_config,
            "layout",
            "frame_padding",
            fallback=16,
        )

        self._apply_style()
        self._build_ui()

    def _apply_style(self):
        style = ttk.Style(self.root)

        theme_name = self.style_config.get("theme", "name", fallback="clam")
        if theme_name in style.theme_names():
            style.theme_use(theme_name)

        font_family = self.style_config.get("font", "family", fallback="Helvetica")
        font_size = get_config_int(self.style_config, "font", "size", fallback=11)

        window_bg = self.style_config.get("color", "window_bg", fallback="#f7f9fc")
        frame_bg = self.style_config.get("color", "frame_bg", fallback="#f7f9fc")
        label_fg = self.style_config.get("color", "label_fg", fallback="#1f2937")
        button_bg = self.style_config.get("color", "button_bg", fallback="#1d4ed8")
        button_fg = self.style_config.get("color", "button_fg", fallback="#ffffff")
        button_bg_active = self.style_config.get(
            "color", "button_bg_active", fallback="#1e40af"
        )
        button_fg_active = self.style_config.get(
            "color", "button_fg_active", fallback="#ffffff"
        )
        entry_bg = self.style_config.get("color", "entry_bg", fallback="#ffffff")
        entry_fg = self.style_config.get("color", "entry_fg", fallback="#111827")
        entry_border = self.style_config.get("color", "entry_border", fallback="#93a3b8")

        self.root.configure(bg=window_bg)

        style.configure(".", font=(font_family, font_size), background=frame_bg)
        style.configure("TFrame", background=frame_bg)
        style.configure("TLabel", background=frame_bg, foreground=label_fg)
        style.configure(
            "TRadiobutton",
            background=frame_bg,
            foreground=label_fg,
        )
        style.map("TRadiobutton", background=[("active", frame_bg)])

        style.configure(
            "TButton",
            background=button_bg,
            foreground=button_fg,
            padding=(10, 6),
            borderwidth=0,
        )
        style.map(
            "TButton",
            background=[("active", button_bg_active)],
            foreground=[("active", button_fg_active)],
        )

        style.configure(
            "TEntry",
            fieldbackground=entry_bg,
            foreground=entry_fg,
            bordercolor=entry_border,
            insertcolor=entry_fg,
        )

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=self.frame_padding)
        frame.grid(row=0, column=0, sticky="nsew")

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="Eingabedateien").grid(row=0, column=0, sticky="w")
        ttk.Button(
            frame,
            text="Dateien auswaehlen",
            command=self.select_input_files,
        ).grid(row=0, column=1, sticky="ew")

        ttk.Label(frame, textvariable=self.files_label_var).grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(6, 14)
        )

        ttk.Label(frame, text="Ausgabemodus").grid(row=2, column=0, sticky="w")
        mode_frame = ttk.Frame(frame)
        mode_frame.grid(row=2, column=1, sticky="w")

        ttk.Radiobutton(
            mode_frame,
            text="Eine Datei",
            variable=self.mode_var,
            value="single",
            command=self.on_mode_changed,
        ).grid(row=0, column=0, sticky="w")

        ttk.Radiobutton(
            mode_frame,
            text="Gesplittete Dateien",
            variable=self.mode_var,
            value="split",
            command=self.on_mode_changed,
        ).grid(row=0, column=1, sticky="w", padx=(16, 0))

        ttk.Label(frame, text="Spalten (z. B. G,H,N,O)").grid(
            row=3, column=0, sticky="w", pady=(14, 0)
        )
        ttk.Entry(frame, textvariable=self.columns_var).grid(
            row=3, column=1, sticky="ew", pady=(14, 0)
        )

        ttk.Label(frame, text="Zeilen ignorieren (z. B. 1,3-5)").grid(
            row=4, column=0, sticky="w", pady=(14, 0)
        )
        ttk.Entry(frame, textvariable=self.ignore_rows_var).grid(
            row=4, column=1, sticky="ew", pady=(14, 0)
        )

        ttk.Label(frame, text="Ausgabeziel").grid(row=5, column=0, sticky="w", pady=(14, 0))
        target_frame = ttk.Frame(frame)
        target_frame.grid(row=5, column=1, sticky="ew", pady=(14, 0))
        target_frame.columnconfigure(0, weight=1)

        ttk.Entry(target_frame, textvariable=self.target_var).grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(
            target_frame,
            text="Ziel waehlen",
            command=self.select_target,
        ).grid(row=0, column=1, padx=(8, 0))

        ttk.Button(frame, text="Start", command=self.run_processing).grid(
            row=6, column=1, sticky="ew", pady=(20, 0)
        )

    def select_input_files(self):
        paths = filedialog.askopenfilenames(
            title="Eingabedateien auswaehlen",
            initialdir=str(self.script_dir),
            filetypes=[
                ("Excel-Dateien", "*.xlsx *.xlsm *.xltx *.xltm"),
                ("Alle Dateien", "*.*"),
            ],
        )
        self.selected_inputs = [Path(p) for p in paths]

        if self.selected_inputs:
            preview = ", ".join(p.name for p in self.selected_inputs[:3])
            if len(self.selected_inputs) > 3:
                preview = f"{preview}, ..."
            self.files_label_var.set(
                f"{len(self.selected_inputs)} Datei(en) ausgewaehlt: {preview}"
            )
        else:
            self.files_label_var.set("Keine Eingabedateien ausgewaehlt")

    def on_mode_changed(self):
        if self.mode_var.get() == "single":
            default_target = self.script_dir / DEFAULT_OUTPUT_FILE
            self.target_var.set(str(default_target.resolve()))
        else:
            self.target_var.set(str(self.script_dir.resolve()))

    def select_target(self):
        if self.mode_var.get() == "single":
            selected = filedialog.asksaveasfilename(
                title="Ausgabedatei waehlen",
                initialdir=str(self.script_dir),
                defaultextension=".xlsx",
                filetypes=[("Excel-Dateien", "*.xlsx")],
                initialfile=DEFAULT_OUTPUT_FILE,
            )
            if selected:
                self.target_var.set(selected)
        else:
            selected = filedialog.askdirectory(
                title="Ausgabeordner waehlen",
                initialdir=str(self.script_dir),
            )
            if selected:
                self.target_var.set(selected)

    def run_processing(self):
        if not self.selected_inputs:
            messagebox.showwarning("Hinweis", "Bitte zuerst Eingabedateien auswaehlen.")
            return

        for input_file in self.selected_inputs:
            if not input_file.exists():
                messagebox.showerror(
                    "Fehler",
                    f"Eingabedatei existiert nicht mehr: {input_file}",
                )
                return

        try:
            columns_to_keep = parse_columns(self.columns_var.get())
        except ValueError as exc:
            messagebox.showerror("Ungueltige Spaltenangabe", str(exc))
            return

        if not columns_to_keep:
            messagebox.showwarning(
                "Hinweis",
                "Bitte mindestens eine gueltige Spalte angeben.",
            )
            return

        try:
            ignored_rows = parse_ignored_rows(self.ignore_rows_var.get())
        except ValueError as exc:
            messagebox.showerror("Ungueltige Zeilenangabe", str(exc))
            return

        target_text = self.target_var.get().strip()
        if not target_text:
            messagebox.showwarning("Hinweis", "Bitte ein Ausgabeziel angeben.")
            return

        try:
            if self.mode_var.get() == "single":
                output_file = Path(target_text)
                if not output_file.is_absolute():
                    output_file = self.script_dir / output_file

                added_rows = process_to_single_file(
                    input_files=self.selected_inputs,
                    output_file=output_file,
                    columns_to_keep=columns_to_keep,
                    ignored_rows=ignored_rows,
                )

                messagebox.showinfo(
                    "Fertig",
                    "Verarbeitung abgeschlossen.\n"
                    f"Ausgabe: {output_file.resolve()}\n"
                    f"Geschriebene Zeilen: {added_rows}",
                )
            else:
                output_dir = Path(target_text)
                if not output_dir.is_absolute():
                    output_dir = self.script_dir / output_dir
                output_dir.mkdir(parents=True, exist_ok=True)

                created_files = process_to_split_files(
                    input_files=self.selected_inputs,
                    output_dir=output_dir,
                    columns_to_keep=columns_to_keep,
                    ignored_rows=ignored_rows,
                )

                total_rows = sum(rows for _, rows in created_files)
                messagebox.showinfo(
                    "Fertig",
                    "Verarbeitung abgeschlossen.\n"
                    f"Erzeugte Dateien: {len(created_files)}\n"
                    f"Geschriebene Zeilen gesamt: {total_rows}\n"
                    f"Ordner: {output_dir.resolve()}",
                )
        except Exception as exc:
            messagebox.showerror("Fehler bei der Verarbeitung", str(exc))


# =========================
# HAUPTPROGRAMM
# =========================
def main():
    root = tk.Tk()
    ExcelExtractApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
