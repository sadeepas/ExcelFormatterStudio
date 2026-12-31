"""Modern Windows Desktop GUI for formatting Excel workbooks.

Supports:
1. Built-in Service Report preset (IO / WO / PM sheets, exact layout, filters & hidden cols)
2. Custom Template Mode (apply ANY reference .xlsx template's sheets, layout, styles & filters)
"""

from __future__ import annotations

import os
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from formatter import (
    DEFAULT_PM_CITIES,
    format_excel,
    format_with_template,
    inspect_template,
)

# Color palette (Modern Slate & Blue)
BG_APP = "#F1F5F9"
BG_HEADER = "#1E293B"
BG_CARD = "#FFFFFF"
BORDER_CARD = "#CBD5E1"
TEXT_PRIMARY = "#0F172A"
TEXT_MUTED = "#475569"
ACCENT = "#2563EB"
ACCENT_HOVER = "#1D4ED8"
SUCCESS = "#059669"
ERROR = "#DC2626"
LOG_BG = "#0F172A"
LOG_FG = "#E2E8F0"


class ExcelFormatterApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Excel Formatter Studio")
        self.geometry("760x700")
        self.minsize(680, 620)
        self.configure(bg=BG_APP)

        # Shared state
        self.input_var = tk.StringVar()
        self.output_name_var = tk.StringVar()
        self.output_dir_var = tk.StringVar()
        self.template_var = tk.StringVar()
        self.template_info_var = tk.StringVar(
            value="No template selected. Choose a formatted .xlsx file to inspect its sheets & filters."
        )

        # Formatting options
        self.pm_city_filter_var = tk.BooleanVar(value=False)
        self.borders_var = tk.BooleanVar(value=True)
        self.wrap_var = tk.BooleanVar(value=True)
        self.row_height_var = tk.StringVar(value="30")
        self.open_file_var = tk.BooleanVar(value=True)
        self.open_folder_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="Ready — select an input Excel file (.xlsx) to begin.")

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("App.TFrame", background=BG_APP)
        style.configure("Card.TFrame", background=BG_CARD)
        style.configure("Card.TLabelframe", background=BG_CARD, bordercolor=BORDER_CARD, relief="solid")
        style.configure("Card.TLabelframe.Label", background=BG_CARD, foreground=TEXT_PRIMARY, font=("Segoe UI", 9, "bold"))
        style.configure("Card.TLabel", background=BG_CARD, foreground=TEXT_PRIMARY, font=("Segoe UI", 9))
        style.configure("Muted.TLabel", background=BG_CARD, foreground=TEXT_MUTED, font=("Segoe UI", 8))
        style.configure("Card.TCheckbutton", background=BG_CARD, foreground=TEXT_PRIMARY, font=("Segoe UI", 9))
        style.configure("App.TNotebook", background=BG_APP, borderwidth=0)
        style.configure("App.TNotebook.Tab", padding=(14, 7), font=("Segoe UI", 9, "bold"))
        style.map(
            "App.TNotebook.Tab",
            background=[("selected", BG_CARD), ("!selected", "#E2E8F0")],
            foreground=[("selected", ACCENT), ("!selected", TEXT_MUTED)],
        )
        style.configure("Secondary.TButton", font=("Segoe UI", 9), padding=(10, 4))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(18, 7), background=ACCENT, foreground="#FFFFFF")
        style.map(
            "Primary.TButton",
            background=[("active", ACCENT_HOVER), ("disabled", "#94A3B8")],
            foreground=[("disabled", "#F1F5F9")],
        )
        style.configure("Blue.Horizontal.TProgressbar", troughcolor="#E2E8F0", background=ACCENT, thickness=8)

    def _make_card(self, parent: tk.Widget, title: str | None = None) -> tk.Frame:
        outer = tk.Frame(parent, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        outer.pack(fill=tk.X, pady=(0, 10))
        if title:
            hdr = tk.Label(outer, text=title, bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9, "bold"), anchor="w")
            hdr.pack(fill=tk.X, padx=14, pady=(10, 2))
        body = tk.Frame(outer, bg=BG_CARD)
        body.pack(fill=tk.X, padx=14, pady=(4, 12))
        return body

    def _build_ui(self) -> None:
        # Top Header Banner
        banner = tk.Frame(self, bg=BG_HEADER, height=74)
        banner.pack(fill=tk.X)
        banner.pack_propagate(False)

        banner_inner = tk.Frame(banner, bg=BG_HEADER)
        banner_inner.pack(fill=tk.BOTH, expand=True, padx=20, pady=12)

        tk.Label(
            banner_inner,
            text="Excel Formatter Studio",
            bg=BG_HEADER,
            fg="#FFFFFF",
            font=("Segoe UI", 15, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            banner_inner,
            text="Format raw Excel reports into multi-sheet filtered workbooks — zero data changes.",
            bg=BG_HEADER,
            fg="#CBD5E1",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill=tk.X, pady=(2, 0))

        # Main Content Area
        main = tk.Frame(self, bg=BG_APP)
        main.pack(fill=tk.BOTH, expand=True, padx=18, pady=14)

        # Card 1: Input & Output Files
        files_body = self._make_card(main, "1. Select Files & Output Name")
        files_body.columnconfigure(1, weight=1)

        tk.Label(files_body, text="Input Excel:", bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9)).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=4
        )
        ttk.Entry(files_body, textvariable=self.input_var).grid(row=0, column=1, sticky=tk.EW, pady=4)
        ttk.Button(files_body, text="Browse...", style="Secondary.TButton", command=self._browse_input).grid(
            row=0, column=2, padx=(8, 0), pady=4
        )

        tk.Label(files_body, text="Output Name:", bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9)).grid(
            row=1, column=0, sticky=tk.W, padx=(0, 10), pady=4
        )
        ttk.Entry(files_body, textvariable=self.output_name_var).grid(row=1, column=1, sticky=tk.EW, pady=4)
        tk.Label(files_body, text=".xlsx", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9, "bold")).grid(
            row=1, column=2, sticky=tk.W, padx=(10, 0), pady=4
        )

        tk.Label(files_body, text="Output Folder:", bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9)).grid(
            row=2, column=0, sticky=tk.W, padx=(0, 10), pady=4
        )
        ttk.Entry(files_body, textvariable=self.output_dir_var).grid(row=2, column=1, sticky=tk.EW, pady=4)
        ttk.Button(files_body, text="Folder...", style="Secondary.TButton", command=self._browse_output_dir).grid(
            row=2, column=2, padx=(8, 0), pady=4
        )

        # Card 2: Mode Tabs
        mode_lbl = tk.Label(main, text="2. Choose Formatting Mode", bg=BG_APP, fg=TEXT_PRIMARY, font=("Segoe UI", 9, "bold"), anchor="w")
        mode_lbl.pack(fill=tk.X, pady=(2, 4))

        self.notebook = ttk.Notebook(main, style="App.TNotebook")
        self.notebook.pack(fill=tk.X, pady=(0, 10))

        # Tab 1: Default Service Report Mode
        tab_default = tk.Frame(self.notebook, bg=BG_CARD, padx=14, pady=12)
        self.notebook.add(tab_default, text="  Service Report (IO / WO / PM)  ")

        tk.Label(
            tab_default,
            text="Creates IO, WO, and PM sheets with yellow headers, hidden columns (including Sub Status, Complaint, User Inserted, etc.), freeze panes, and AutoFilters.",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
            wraplength=670,
            justify=tk.LEFT,
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 8))

        ttk.Checkbutton(
            tab_default,
            text=f"Apply template PM City filter ({len(DEFAULT_PM_CITIES)} cities)",
            variable=self.pm_city_filter_var,
            style="Card.TCheckbutton",
        ).pack(anchor=tk.W)

        # Tab 2: Custom Template Mode
        tab_custom = tk.Frame(self.notebook, bg=BG_CARD, padx=14, pady=12)
        self.notebook.add(tab_custom, text="  Custom Template Mode (Any Format)  ")

        tab_custom.columnconfigure(1, weight=1)
        tk.Label(tab_custom, text="Template Excel:", bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9)).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=2
        )
        ttk.Entry(tab_custom, textvariable=self.template_var).grid(row=0, column=1, sticky=tk.EW, pady=2)
        ttk.Button(tab_custom, text="Choose Template...", style="Secondary.TButton", command=self._browse_template).grid(
            row=0, column=2, padx=(8, 0), pady=2
        )

        tk.Label(
            tab_custom,
            textvariable=self.template_info_var,
            bg="#F8FAFC",
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
            wraplength=660,
            justify=tk.LEFT,
            anchor="w",
            padx=8,
            pady=6,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        ).grid(row=1, column=0, columnspan=3, sticky=tk.EW, pady=(8, 0))

        # Card 3: Style & Output Options
        opts_body = self._make_card(main, "3. Formatting & Behavior")
        row_a = tk.Frame(opts_body, bg=BG_CARD)
        row_a.pack(fill=tk.X, pady=(0, 4))

        ttk.Checkbutton(row_a, text="All Borders", variable=self.borders_var, style="Card.TCheckbutton").pack(side=tk.LEFT, padx=(0, 18))
        ttk.Checkbutton(row_a, text="Wrap Text", variable=self.wrap_var, style="Card.TCheckbutton").pack(side=tk.LEFT, padx=(0, 18))

        tk.Label(row_a, text="Row Height:", bg=BG_CARD, fg=TEXT_PRIMARY, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(6, 6))
        ttk.Entry(row_a, textvariable=self.row_height_var, width=6).pack(side=tk.LEFT)

        row_b = tk.Frame(opts_body, bg=BG_CARD)
        row_b.pack(fill=tk.X, pady=(6, 0))
        ttk.Checkbutton(row_b, text="Open formatted Excel when done", variable=self.open_file_var, style="Card.TCheckbutton").pack(
            side=tk.LEFT, padx=(0, 18)
        )
        ttk.Checkbutton(row_b, text="Open output folder when done", variable=self.open_folder_var, style="Card.TCheckbutton").pack(
            side=tk.LEFT
        )

        # Action Row
        action = tk.Frame(main, bg=BG_APP)
        action.pack(fill=tk.X, pady=(2, 8))

        self.run_btn = ttk.Button(action, text="Format Excel", style="Primary.TButton", command=self._start_format)
        self.run_btn.pack(side=tk.LEFT)

        self.progress = ttk.Progressbar(action, mode="indeterminate", style="Blue.Horizontal.TProgressbar")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(14, 0))

        # Status Bar
        self.status_lbl = tk.Label(main, textvariable=self.status_var, bg=BG_APP, fg=ACCENT, font=("Segoe UI", 9, "bold"), anchor="w")
        self.status_lbl.pack(fill=tk.X, pady=(0, 6))

        # Activity Log Card
        log_outer = tk.Frame(main, bg=LOG_BG, highlightbackground=BORDER_CARD, highlightthickness=1)
        log_outer.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            log_outer,
            height=8,
            bg=LOG_BG,
            fg=LOG_FG,
            insertbackground=LOG_FG,
            relief=tk.FLAT,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9),
            padx=10,
            pady=8,
        )
        sb = ttk.Scrollbar(log_outer, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    # ---------- Dialogs ----------
    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Input Excel File",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if not path:
            return
        self.input_var.set(path)
        inp = Path(path)
        if not self.output_dir_var.get().strip():
            self.output_dir_var.set(str(inp.parent))
        else:
            self.output_dir_var.set(str(inp.parent))
        self.output_name_var.set(f"{inp.stem}_Formatted")

    def _browse_output_dir(self) -> None:
        current = self.output_dir_var.get().strip()
        folder = filedialog.askdirectory(title="Select Output Folder", initialdir=current or "")
        if folder:
            self.output_dir_var.set(folder)

    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Reference Template Excel File",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if not path:
            return
        self.template_var.set(path)
        self.template_info_var.set("Inspecting template...")
        threading.Thread(target=self._inspect_template_worker, args=(path,), daemon=True).start()

    def _inspect_template_worker(self, path: str) -> None:
        try:
            info = inspect_template(path)
            lines = [f"Template: {info['file']}  ({len(info['sheets'])} sheet(s))"]
            for s in info["sheets"]:
                lines.append(
                    f"  • {s['name']}: {s['cols']} cols, {s['hidden_cols']} hidden, freeze={s['freeze']}, filters={s['filter_cols']}"
                )
            text = "\n".join(lines)
            self.after(0, lambda: self.template_info_var.set(text))
        except Exception as exc:
            self.after(0, lambda e=exc: self.template_info_var.set(f"Could not read template: {e}"))

    def _resolve_output_path(self, inp_path: Path) -> str:
        raw_name = self.output_name_var.get().strip()
        if not raw_name:
            raw_name = f"{inp_path.stem}_Formatted"
        if not raw_name.lower().endswith(".xlsx"):
            raw_name += ".xlsx"
        out_dir = self.output_dir_var.get().strip()
        target_dir = Path(out_dir) if out_dir else inp_path.parent
        return str(target_dir / raw_name)

    def _parse_row_height(self) -> float:
        try:
            h = float(self.row_height_var.get().strip())
            if h < 10 or h > 400:
                raise ValueError
            return h
        except ValueError:
            raise ValueError("Row Height must be a number between 10 and 400.")

    # ---------- Logging / Status ----------
    def _append_log(self, message: str) -> None:
        def _do() -> None:
            self.log_text.configure(state=tk.NORMAL)
            self.log_text.insert(tk.END, message + "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state=tk.DISABLED)

        self.after(0, _do)

    def _set_status(self, message: str, color: str = ACCENT) -> None:
        def _do() -> None:
            self.status_var.set(message)
            self.status_lbl.configure(fg=color)

        self.after(0, _do)

    # ---------- Execution ----------
    def _start_format(self) -> None:
        inp = self.input_var.get().strip()
        if not inp:
            messagebox.showwarning("Missing Input", "Please select an input Excel (.xlsx) file.")
            return
        inp_path = Path(inp)
        if not inp_path.exists():
            messagebox.showerror("File Not Found", f"Input file does not exist:\n{inp}")
            return

        try:
            row_h = self._parse_row_height()
        except ValueError as exc:
            messagebox.showwarning("Invalid Row Height", str(exc))
            return

        tab_idx = self.notebook.index(self.notebook.select())
        use_custom = tab_idx == 1
        tpl = self.template_var.get().strip()
        if use_custom:
            if not tpl:
                messagebox.showwarning("Missing Template", "Please choose a reference Template Excel (.xlsx) file.")
                return
            if not Path(tpl).exists():
                messagebox.showerror("Template Not Found", f"Template file does not exist:\n{tpl}")
                return

        out = self._resolve_output_path(inp_path)

        self.run_btn.configure(state=tk.DISABLED)
        self.progress.start(10)
        self._set_status("Formatting... please wait.", ACCENT)
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

        args = (
            use_custom,
            inp,
            tpl,
            out,
            self.pm_city_filter_var.get(),
            self.borders_var.get(),
            self.wrap_var.get(),
            row_h,
        )
        threading.Thread(target=self._run_worker, args=args, daemon=True).start()

    def _run_worker(
        self,
        use_custom: bool,
        inp: str,
        tpl: str,
        out: str,
        pm_city: bool,
        borders: bool,
        wrap: bool,
        row_h: float,
    ) -> None:
        try:
            if use_custom:
                summary = format_with_template(
                    input_path=inp,
                    template_path=tpl,
                    output_path=out,
                    apply_borders=borders,
                    apply_wrap_text=wrap,
                    row_height=row_h,
                    log=self._append_log,
                )
            else:
                summary = format_excel(
                    input_path=inp,
                    output_path=out,
                    apply_pm_city_filter=pm_city,
                    apply_borders=borders,
                    apply_wrap_text=wrap,
                    row_height=row_h,
                    log=self._append_log,
                )
            self.after(0, lambda: self._on_success(summary))
        except Exception as exc:
            self.after(0, lambda e=exc: self._on_error(e))

    def _on_success(self, summary: dict) -> None:
        self.progress.stop()
        self.run_btn.configure(state=tk.NORMAL)
        vis_parts = " | ".join(f"{k}: {v}" for k, v in summary["visible"].items())
        msg = f"Completed! Rows: {summary['total_data_rows']} | {vis_parts}"
        self._set_status(msg, SUCCESS)
        self._append_log("\n" + msg)

        out_path = summary["output_file"]
        if self.open_file_var.get():
            try:
                os.startfile(out_path)  # type: ignore[attr-defined]
            except Exception as exc:
                self._append_log(f"Could not open file automatically: {exc}")
        if self.open_folder_var.get():
            try:
                subprocess.Popen(["explorer", "/select,", out_path])
            except Exception as exc:
                self._append_log(f"Could not open folder automatically: {exc}")

        messagebox.showinfo("Done", f"Excel formatted successfully!\n\n{msg}\n\nSaved to:\n{out_path}")

    def _on_error(self, exc: Exception) -> None:
        self.progress.stop()
        self.run_btn.configure(state=tk.NORMAL)
        self._set_status("Error occurred — check log below.", ERROR)
        self._append_log(f"\nERROR: {exc}")
        messagebox.showerror("Error", f"Failed to format Excel:\n\n{exc}")


def main() -> None:
    app = ExcelFormatterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
