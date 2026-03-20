import configparser
from pathlib import Path
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from numbers import Number

import i18n
from i18n import t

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
                raise ValueError(t("err_invalid_row_range", range=part))
            ignored_rows.update(range(start, end + 1))
        else:
            row = int(part)
            if row < 1:
                raise ValueError(t("err_invalid_row_num", num=part))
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
        value=t("notice_missing_cols", cols=missing_text, file=file_name, sheet=sheet_name),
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


def create_output_workbook(sheet_name=None):
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = sheet_name if sheet_name is not None else t("sheet_name_merged")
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
                "window_bg": "#f8fafc",
                "frame_bg": "#f8fafc",
                "label_fg": "#0f172a",
                "heading_fg": "#1e293b",
                "muted_fg": "#64748b",
                "button_bg": "#2563eb",
                "button_fg": "#ffffff",
                "button_bg_active": "#1d4fbb",
                "button_fg_active": "#ffffff",
                "entry_bg": "#ffffff",
                "entry_fg": "#0f172a",
                "entry_border": "#cbd5e1",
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
        self.root.minsize(760, 440)

        self.script_dir = Path(__file__).resolve().parent
        self.selected_inputs = []
        self.style_config = load_style_config(self.script_dir / STYLE_CONFIG_FILE)
        self._lang = self.style_config.get("app", "language", fallback="de")
        i18n.load(self._lang)

        self.root.title(t("app_title"))
        self.mode_var = tk.StringVar(value="single")
        self.columns_var = tk.StringVar(value=", ".join(DEFAULT_COLUMNS_TO_KEEP))
        self.ignore_rows_var = tk.StringVar(value="")
        self.target_var = tk.StringVar(
            value=str((self.script_dir / DEFAULT_OUTPUT_FILE).resolve())
        )
        self.files_label_var = tk.StringVar(value=t("no_files_selected"))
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
        font_size = get_config_int(self.style_config, "font", "size", fallback=12)
        font_bold = (font_family, font_size, "bold")

        window_bg = self.style_config.get("color", "window_bg", fallback="#f8fafc")
        frame_bg = self.style_config.get("color", "frame_bg", fallback="#f8fafc")
        label_fg = self.style_config.get("color", "label_fg", fallback="#0f172a")
        heading_fg = self.style_config.get("color", "heading_fg", fallback="#1e293b")
        muted_fg = self.style_config.get("color", "muted_fg", fallback="#64748b")
        button_bg = self.style_config.get("color", "button_bg", fallback="#2563eb")
        button_fg = self.style_config.get("color", "button_fg", fallback="#ffffff")
        button_bg_active = self.style_config.get(
            "color", "button_bg_active", fallback="#1d4fbb"
        )
        button_fg_active = self.style_config.get(
            "color", "button_fg_active", fallback="#ffffff"
        )
        entry_bg = self.style_config.get("color", "entry_bg", fallback="#ffffff")
        entry_fg = self.style_config.get("color", "entry_fg", fallback="#0f172a")
        entry_border = self.style_config.get("color", "entry_border", fallback="#cbd5e1")

        self.root.configure(bg=window_bg)

        style.configure(".", font=(font_family, font_size), background=frame_bg)
        style.configure("TFrame", background=frame_bg)
        style.configure("TLabel", background=frame_bg, foreground=label_fg)
        style.configure("Muted.TLabel", background=frame_bg, foreground=muted_fg)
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
            padding=(12, 6),
            borderwidth=0,
        )
        style.map(
            "TButton",
            background=[("active", button_bg_active)],
            foreground=[("active", button_fg_active)],
        )
        style.configure(
            "Primary.TButton",
            background=button_bg,
            foreground=button_fg,
            padding=(14, 10),
            borderwidth=0,
            font=font_bold,
        )
        style.map(
            "Primary.TButton",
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

        style.configure(
            "TLabelframe",
            background=frame_bg,
            bordercolor=entry_border,
            relief="groove",
        )
        style.configure(
            "TLabelframe.Label",
            background=frame_bg,
            foreground=heading_fg,
            font=font_bold,
        )

        style.configure(
            "Ghost.TMenubutton",
            background=frame_bg,
            foreground=muted_fg,
            borderwidth=0,
            padding=(4, 2),
            font=(font_family, font_size - 1),
            relief="flat",
            arrowsize=0,
        )
        style.map(
            "Ghost.TMenubutton",
            background=[("active", frame_bg), ("readonly", frame_bg)],
            foreground=[("active", label_fg)],
        )

    def _build_ui(self):
        pad = self.frame_padding

        outer = ttk.Frame(self.root, padding=(pad, pad, pad, pad))
        outer.grid(row=0, column=0, sticky="nsew")
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)

        # --- Sprachauswahl oben rechts ---
        lang_btn = ttk.Menubutton(
            self.root,
            text=f"\U0001f310 {self._lang.upper()}",
            style="Ghost.TMenubutton",
            direction="below",
        )
        lang_btn.place(relx=1.0, rely=0.0, anchor="ne", x=-6, y=6)
        self._lang_btn = lang_btn

        lang_menu = tk.Menu(lang_btn, tearoff=False)
        for code, label in [("de", "Deutsch"), ("en", "English"), ("nl", "Nederlands"), ("fr", "Français")]:
            lang_menu.add_command(
                label=label,
                command=lambda c=code: self._change_language(c),
            )
        lang_btn["menu"] = lang_menu

        # Eingabedateien
        input_section = ttk.LabelFrame(outer, text=t("section_input"))
        input_section.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        input_section.columnconfigure(0, weight=1)

        ttk.Button(
            input_section,
            text=t("btn_select_files"),
            command=self.select_input_files,
        ).grid(row=0, column=0, sticky="w")

        ttk.Label(
            input_section,
            textvariable=self.files_label_var,
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(6, 0))

        # Optionen
        options_section = ttk.LabelFrame(outer, text=t("section_options"))
        options_section.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        options_section.columnconfigure(1, weight=1)

        ttk.Label(options_section, text=t("label_output_mode")).grid(row=0, column=0, sticky="w")
        mode_frame = ttk.Frame(options_section)
        mode_frame.grid(row=0, column=1, sticky="w")

        ttk.Radiobutton(
            mode_frame,
            text=t("mode_single"),
            variable=self.mode_var,
            value="single",
            command=self.on_mode_changed,
        ).grid(row=0, column=0, sticky="w")

        ttk.Radiobutton(
            mode_frame,
            text=t("mode_split"),
            variable=self.mode_var,
            value="split",
            command=self.on_mode_changed,
        ).grid(row=0, column=1, sticky="w", padx=(16, 0))

        ttk.Label(options_section, text=t("label_columns")).grid(
            row=1, column=0, sticky="w", pady=(10, 0)
        )
        ttk.Entry(options_section, textvariable=self.columns_var).grid(
            row=1, column=1, sticky="ew", pady=(10, 0)
        )

        ttk.Label(options_section, text=t("label_ignore_rows")).grid(
            row=2, column=0, sticky="w", pady=(10, 0)
        )
        ttk.Entry(options_section, textvariable=self.ignore_rows_var).grid(
            row=2, column=1, sticky="ew", pady=(10, 0)
        )

        # Ausgabe
        output_section = ttk.LabelFrame(outer, text=t("section_output"))
        output_section.grid(row=3, column=0, sticky="ew", pady=(0, 16))
        output_section.columnconfigure(0, weight=1)

        target_row_frame = ttk.Frame(output_section)
        target_row_frame.grid(row=0, column=0, sticky="ew")
        target_row_frame.columnconfigure(0, weight=1)

        ttk.Entry(target_row_frame, textvariable=self.target_var).grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(
            target_row_frame,
            text=t("btn_select_target"),
            command=self.select_target,
        ).grid(row=0, column=1, padx=(8, 0))

        # Start
        self._start_btn = ttk.Button(
            outer,
            text=t("btn_start"),
            command=self.run_processing,
            style="Primary.TButton",
        )
        self._start_btn.grid(row=4, column=0, sticky="ew")

        self._progressbar = ttk.Progressbar(
            outer,
            mode="indeterminate",
            length=200,
        )
        self._progressbar.grid(row=5, column=0, sticky="ew", pady=(10, 0))
        self._progressbar.grid_remove()

    def _change_language(self, lang_code: str) -> None:
        self._lang = lang_code
        i18n.load(lang_code)
        if not self.style_config.has_section("app"):
            self.style_config.add_section("app")
        self.style_config.set("app", "language", lang_code)
        config_path = self.script_dir / STYLE_CONFIG_FILE
        with open(config_path, "w", encoding="utf-8") as fh:
            self.style_config.write(fh)
        self.root.title(t("app_title"))
        for widget in self.root.winfo_children():
            widget.destroy()
        self._build_ui()

    def select_input_files(self):
        paths = filedialog.askopenfilenames(
            title=t("dlg_select_files_title"),
            initialdir=str(self.script_dir),
            filetypes=[
                (t("ft_excel"), "*.xlsx *.xlsm *.xltx *.xltm"),
                (t("ft_all"), "*.*"),
            ],
        )
        self.selected_inputs = [Path(p) for p in paths]

        if self.selected_inputs:
            preview = ", ".join(p.name for p in self.selected_inputs[:3])
            if len(self.selected_inputs) > 3:
                preview = f"{preview}, ..."
            self.files_label_var.set(
                t("files_selected", count=len(self.selected_inputs), preview=preview)
            )
        else:
            self.files_label_var.set(t("no_files_selected"))

    def on_mode_changed(self):
        if self.mode_var.get() == "single":
            default_target = self.script_dir / DEFAULT_OUTPUT_FILE
            self.target_var.set(str(default_target.resolve()))
        else:
            self.target_var.set(str(self.script_dir.resolve()))

    def select_target(self):
        if self.mode_var.get() == "single":
            selected = filedialog.asksaveasfilename(
                title=t("dlg_save_output_title"),
                initialdir=str(self.script_dir),
                defaultextension=".xlsx",
                filetypes=[(t("ft_excel"), "*.xlsx")],
                initialfile=DEFAULT_OUTPUT_FILE,
            )
            if selected:
                self.target_var.set(selected)
        else:
            selected = filedialog.askdirectory(
                title=t("dlg_select_folder_title"),
                initialdir=str(self.script_dir),
            )
            if selected:
                self.target_var.set(selected)

    def _set_processing(self, active):
        if active:
            self._start_btn.configure(state="disabled")
            self._progressbar.grid()
            self._progressbar.start(12)
        else:
            self._progressbar.stop()
            self._progressbar.grid_remove()
            self._start_btn.configure(state="normal")

    def run_processing(self):
        if not self.selected_inputs:
            messagebox.showwarning(t("hint_title"), t("warn_no_files"))
            return

        for input_file in self.selected_inputs:
            if not input_file.exists():
                messagebox.showerror(
                    t("err_title"),
                    t("err_file_missing", path=input_file),
                )
                return

        try:
            columns_to_keep = parse_columns(self.columns_var.get())
        except ValueError as exc:
            messagebox.showerror(t("err_invalid_cols_title"), str(exc))
            return

        if not columns_to_keep:
            messagebox.showwarning(
                t("hint_title"),
                t("warn_no_cols"),
            )
            return

        try:
            ignored_rows = parse_ignored_rows(self.ignore_rows_var.get())
        except ValueError as exc:
            messagebox.showerror(t("err_invalid_rows_title"), str(exc))
            return

        target_text = self.target_var.get().strip()
        if not target_text:
            messagebox.showwarning(t("hint_title"), t("warn_no_target"))
            return

        self._set_processing(True)

        def worker():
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

                    done_msg = t("done_single", path=output_file.resolve(), rows=added_rows)
                    self.root.after(0, lambda m=done_msg: (
                        self._set_processing(False),
                        messagebox.showinfo(t("done_title"), m),
                    ))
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
                    done_msg = t("done_split", count=len(created_files), total=total_rows, folder=output_dir.resolve())
                    self.root.after(0, lambda m=done_msg: (
                        self._set_processing(False),
                        messagebox.showinfo(t("done_title"), m),
                    ))
            except Exception as exc:
                err_msg = str(exc)
                self.root.after(0, lambda m=err_msg: (
                    self._set_processing(False),
                    messagebox.showerror(t("err_processing_title"), m),
                ))

        threading.Thread(target=worker, daemon=True).start()


# =========================
# HAUPTPROGRAMM
# =========================
def main():
    root = tk.Tk()
    ExcelExtractApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
