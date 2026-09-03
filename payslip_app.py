"""Sunaar Bulk Payslip Generator - desktop UI and command-line entry point."""

from __future__ import annotations

import argparse
import os
import queue
import shutil
import sys
import threading
import traceback
from pathlib import Path
from tkinter import END, HORIZONTAL, LEFT, RIGHT, W, X, Y, filedialog, messagebox
import tkinter as tk
from tkinter import ttk

from payslip.generator import (
    InputValidationError,
    amount_in_words,
    decimal_plain,
    default_bulk_template_path,
    generate_bulk_payslips,
    load_employee_records,
)


APP_NAME = "Sunaar Bulk Payslip Generator"
NAVY = "#1F3864"
GOLD = "#C99A3D"
PALE_BLUE = "#D9E2F3"
OFF_WHITE = "#F7F8FA"
TEXT = "#243447"


def _default_output_directory() -> Path:
    documents = Path.home() / "Documents"
    base = documents if documents.exists() else Path.home()
    return base / "Sunaar Payslips"


def _open_path(path: Path) -> None:
    if sys.platform == "win32":
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        import subprocess

        subprocess.Popen(["open", str(path)])
    else:
        import subprocess

        subprocess.Popen(["xdg-open", str(path)])


class PayslipApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_NAME)
        self.geometry("980x720")
        self.minsize(860, 650)
        self.configure(bg=OFF_WHITE)
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar(value=str(_default_output_directory()))
        self.status_text = tk.StringVar(value="Excel file select karke validation run karein.")
        self.progress_value = tk.DoubleVar(value=0)
        self.last_output: Path | None = None
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self._busy = False
        self._build_styles()
        self._build_ui()
        self.after(150, self._poll_events)

    def _build_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=OFF_WHITE)
        style.configure("Card.TFrame", background="#FFFFFF", relief="flat")
        style.configure("TLabel", background=OFF_WHITE, foreground=TEXT, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background="#FFFFFF", foreground=TEXT, font=("Segoe UI", 10))
        style.configure("Step.TLabel", background="#FFFFFF", foreground=NAVY, font=("Segoe UI Semibold", 11))
        style.configure("Primary.TButton", font=("Segoe UI Semibold", 10), padding=(18, 10))
        style.map("Primary.TButton", background=[("!disabled", NAVY), ("active", "#294A80")], foreground=[("!disabled", "#FFFFFF")])
        style.configure("Secondary.TButton", font=("Segoe UI Semibold", 9), padding=(12, 8))
        style.configure("Horizontal.TProgressbar", troughcolor="#E8ECF2", background=GOLD, bordercolor="#E8ECF2")
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25, background="#FFFFFF", fieldbackground="#FFFFFF")
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 9), background=PALE_BLUE, foreground=NAVY)

    def _build_ui(self) -> None:
        header = tk.Frame(self, bg=NAVY, height=104)
        header.pack(fill=X)
        header.pack_propagate(False)
        tk.Label(
            header,
            text="SUNAAR",
            bg=NAVY,
            fg="#F7DF9B",
            font=("Georgia", 18, "bold"),
        ).pack(side=LEFT, padx=(28, 22))
        title_box = tk.Frame(header, bg=NAVY)
        title_box.pack(side=LEFT, fill=Y, pady=18)
        tk.Label(
            title_box,
            text="Bulk Payslip Generator",
            bg=NAVY,
            fg="#FFFFFF",
            font=("Segoe UI Semibold", 21),
        ).pack(anchor=W)
        tk.Label(
            title_box,
            text="Bulk Excel upload se editable Excel payslips aur matching PDFs banayein",
            bg=NAVY,
            fg="#D9E2F3",
            font=("Segoe UI", 10),
        ).pack(anchor=W, pady=(3, 0))

        body = ttk.Frame(self, padding=(24, 18, 24, 12))
        body.pack(fill="both", expand=True)

        action_bar = ttk.Frame(body)
        action_bar.pack(fill=X, pady=(0, 12))
        ttk.Button(
            action_bar,
            text="Excel Template Save Karein",
            style="Secondary.TButton",
            command=self._save_template_copy,
        ).pack(side=LEFT)
        ttk.Label(
            action_bar,
            text="Data isi template mein bharein; ek row = ek employee/pay period.",
        ).pack(side=LEFT, padx=14)

        card = ttk.Frame(body, style="Card.TFrame", padding=18)
        card.pack(fill=X)
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="1. Bulk Excel file", style="Step.TLabel").grid(row=0, column=0, columnspan=3, sticky=W, pady=(0, 7))
        input_entry = ttk.Entry(card, textvariable=self.input_path)
        input_entry.grid(row=1, column=0, columnspan=2, sticky="ew", padx=(0, 10))
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._browse_input).grid(row=1, column=2, sticky="ew")

        ttk.Label(card, text="2. Output folder", style="Step.TLabel").grid(row=2, column=0, columnspan=3, sticky=W, pady=(16, 7))
        output_entry = ttk.Entry(card, textvariable=self.output_path)
        output_entry.grid(row=3, column=0, columnspan=2, sticky="ew", padx=(0, 10))
        ttk.Button(card, text="Browse...", style="Secondary.TButton", command=self._browse_output).grid(row=3, column=2, sticky="ew")

        buttons = ttk.Frame(card, style="Card.TFrame")
        buttons.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(18, 0))
        self.validate_button = ttk.Button(buttons, text="Validate & Preview", style="Secondary.TButton", command=self._validate)
        self.validate_button.pack(side=LEFT)
        self.generate_button = ttk.Button(buttons, text="Generate Excel + PDF", style="Primary.TButton", command=self._generate)
        self.generate_button.pack(side=LEFT, padx=10)
        self.open_output_button = ttk.Button(buttons, text="Open Last Output", style="Secondary.TButton", command=self._open_last_output, state="disabled")
        self.open_output_button.pack(side=RIGHT)

        ttk.Label(body, text="Validation preview", font=("Segoe UI Semibold", 11), foreground=NAVY).pack(anchor=W, pady=(16, 6))
        preview_frame = ttk.Frame(body, style="Card.TFrame")
        preview_frame.pack(fill="both", expand=True)
        columns = ("row", "period", "id", "name", "gross", "deductions", "net")
        self.preview = ttk.Treeview(preview_frame, columns=columns, show="headings", height=8)
        headings = {
            "row": "Row",
            "period": "Pay Period",
            "id": "Employee ID",
            "name": "Employee Name",
            "gross": "Gross",
            "deductions": "Deductions",
            "net": "Net Pay",
        }
        widths = {"row": 55, "period": 90, "id": 100, "name": 210, "gross": 105, "deductions": 105, "net": 105}
        for column in columns:
            self.preview.heading(column, text=headings[column])
            self.preview.column(column, width=widths[column], anchor="e" if column in {"gross", "deductions", "net"} else "w")
        scrollbar = ttk.Scrollbar(preview_frame, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=scrollbar.set)
        self.preview.pack(side=LEFT, fill="both", expand=True)
        scrollbar.pack(side=RIGHT, fill=Y)

        status_frame = ttk.Frame(body)
        status_frame.pack(fill=X, pady=(12, 0))
        ttk.Label(status_frame, textvariable=self.status_text).pack(anchor=W)
        self.progress = ttk.Progressbar(status_frame, variable=self.progress_value, maximum=100, orient=HORIZONTAL)
        self.progress.pack(fill=X, pady=(6, 0))
        ttk.Label(
            body,
            text="Privacy: saari processing isi computer par hoti hai; employee data internet par upload nahi hota.",
            foreground="#6B7280",
            font=("Segoe UI", 8),
        ).pack(anchor=W, pady=(10, 0))

    def _browse_input(self) -> None:
        selected = filedialog.askopenfilename(
            title="Bulk payslip Excel select karein",
            filetypes=[("Excel workbook", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if selected:
            self.input_path.set(selected)
            if not self.output_path.get().strip():
                self.output_path.set(str(Path(selected).parent / "Payslip Output"))
            self.status_text.set("File selected. Validate & Preview run karein.")

    def _browse_output(self) -> None:
        selected = filedialog.askdirectory(title="Output folder select karein")
        if selected:
            self.output_path.set(selected)

    def _save_template_copy(self) -> None:
        template = default_bulk_template_path()
        if not template.exists():
            messagebox.showerror(APP_NAME, f"Bulk Excel template nahi mila:\n{template}")
            return
        destination = filedialog.asksaveasfilename(
            title="Excel template ki copy save karein",
            defaultextension=".xlsx",
            initialfile="Sunaar_Payslip_Bulk_Upload_Template.xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if destination:
            shutil.copy2(template, destination)
            self.input_path.set(destination)
            self.status_text.set("Template copy save ho gayi. Employee rows fill karke Validate karein.")
            try:
                _open_path(Path(destination))
            except Exception:
                pass

    def _clear_preview(self) -> None:
        for item in self.preview.get_children():
            self.preview.delete(item)

    def _validate(self) -> bool:
        path = Path(self.input_path.get().strip())
        self._clear_preview()
        try:
            records = load_employee_records(path)
        except InputValidationError as exc:
            self.status_text.set(f"Validation failed: {len(exc.errors)} issue(s).")
            messagebox.showerror(APP_NAME, "Please fix these Excel issues:\n\n" + "\n".join(exc.errors[:20]))
            return False
        except Exception as exc:
            self.status_text.set("Validation failed.")
            messagebox.showerror(APP_NAME, f"Excel file read nahi ho saki:\n{exc}")
            return False

        for record in records[:200]:
            self.preview.insert(
                "",
                END,
                values=(
                    record.source_row,
                    record.text("Pay Period"),
                    record.text("Employee ID"),
                    record.text("Employee Name"),
                    decimal_plain(record.gross_earnings),
                    decimal_plain(record.total_deductions),
                    decimal_plain(record.net_pay),
                ),
            )
        warning_count = sum(len(record.warnings) for record in records)
        suffix = f"; {warning_count} warning(s)" if warning_count else ""
        self.status_text.set(f"Validation passed: {len(records)} payslip(s) ready{suffix}.")
        return True

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        self.validate_button.configure(state=state)
        self.generate_button.configure(state=state)
        if busy:
            self.open_output_button.configure(state="disabled")

    def _generate(self) -> None:
        if self._busy or not self._validate():
            return
        output = self.output_path.get().strip()
        if not output:
            messagebox.showerror(APP_NAME, "Output folder select karein.")
            return
        self._set_busy(True)
        self.progress_value.set(0)
        self.status_text.set("Generation start ho rahi hai...")
        thread = threading.Thread(target=self._generation_worker, daemon=True)
        thread.start()

    def _generation_worker(self) -> None:
        try:
            result = generate_bulk_payslips(
                self.input_path.get().strip(),
                self.output_path.get().strip(),
                progress=lambda current, total, message: self.events.put(("progress", (current, total, message))),
            )
            self.events.put(("done", result))
        except Exception as exc:
            self.events.put(("error", (exc, traceback.format_exc())))

    def _poll_events(self) -> None:
        try:
            while True:
                event, payload = self.events.get_nowait()
                if event == "progress":
                    current, total, message = payload  # type: ignore[misc]
                    percent = 100 if not total else (float(current) / float(total)) * 100
                    self.progress_value.set(percent)
                    self.status_text.set(str(message))
                elif event == "done":
                    result = payload
                    self.last_output = result.run_directory  # type: ignore[attr-defined]
                    self.progress_value.set(100)
                    backends = ", ".join(result.pdf_backends)  # type: ignore[attr-defined]
                    self.status_text.set(
                        f"Done: {result.generated_count} Excel + PDF payslip(s). PDF: {backends}."  # type: ignore[attr-defined]
                    )
                    self._set_busy(False)
                    self.open_output_button.configure(state="normal")
                    warning_text = ""
                    if result.warnings:  # type: ignore[attr-defined]
                        warning_text = f"\n\nWarnings: {len(result.warnings)} (manifest mein details hain)."  # type: ignore[attr-defined]
                    messagebox.showinfo(
                        APP_NAME,
                        f"{result.generated_count} payslip(s) generate ho gaye.\n\n"  # type: ignore[attr-defined]
                        f"Folder: {result.run_directory}\nZIP: {result.zip_path}{warning_text}",  # type: ignore[attr-defined]
                    )
                elif event == "error":
                    exc, trace = payload  # type: ignore[misc]
                    self._set_busy(False)
                    self.status_text.set("Generation failed.")
                    messagebox.showerror(APP_NAME, f"Generation complete nahi ho saki:\n\n{exc}")
                    error_log = Path(self.output_path.get().strip() or ".") / "payslip_error.log"
                    try:
                        error_log.parent.mkdir(parents=True, exist_ok=True)
                        error_log.write_text(str(trace), encoding="utf-8")
                    except Exception:
                        pass
        except queue.Empty:
            pass
        self.after(150, self._poll_events)

    def _open_last_output(self) -> None:
        if self.last_output and self.last_output.exists():
            _open_path(self.last_output)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Generate Sunaar Excel and PDF payslips in bulk.")
    parser.add_argument("--input", help="Bulk employee .xlsx/.xlsm file")
    parser.add_argument("--output", help="Output root directory")
    parser.add_argument("--validate-only", action="store_true", help="Validate and print a summary without generating")
    parser.add_argument("--built-in-pdf", action="store_true", help="Skip Microsoft Excel PDF export")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    if not args.input:
        app = PayslipApp()
        app.mainloop()
        return 0
    try:
        records = load_employee_records(args.input)
        if args.validate_only:
            print(f"Validation passed: {len(records)} payslip(s).")
            for record in records:
                print(
                    f"Row {record.source_row}: {record.text('Employee ID')} | "
                    f"{record.text('Employee Name')} | {record.text('Pay Period')} | "
                    f"Net {decimal_plain(record.net_pay)}"
                )
            return 0
        output = args.output or str(_default_output_directory())
        result = generate_bulk_payslips(
            args.input,
            output,
            prefer_excel_pdf=not args.built_in_pdf,
            progress=lambda current, total, message: print(f"[{current}/{total}] {message}"),
        )
        print(f"Generated {result.generated_count} payslip(s).")
        print(f"Folder: {result.run_directory}")
        print(f"ZIP: {result.zip_path}")
        if result.warnings:
            print(f"Warnings: {len(result.warnings)} (see generation_manifest.csv)")
        return 0
    except InputValidationError as exc:
        print("Validation failed:", file=sys.stderr)
        for error in exc.errors:
            print(f"- {error}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Generation failed: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
