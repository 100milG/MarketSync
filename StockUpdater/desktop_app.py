"""Small Windows desktop app for the stock updater."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from .config import CONFIG
from .excel_handler import ExcelHandler
from .logger import configure_logging
from .workbook_editor import WorkbookEditor


DEFAULT_WORKBOOK = "Satyen Share Prediction data updated 6th Juky 2026.xlsx"


@dataclass(frozen=True)
class AppMessage:
    kind: str
    title: str
    body: str


class StockUpdaterApp(tk.Tk):
    """Three-button desktop app for non-terminal use."""

    def __init__(self) -> None:
        super().__init__()
        self.title("Stock Workbook Updater")
        self.geometry("620x390")
        self.minsize(560, 360)
        self.queue: queue.Queue[AppMessage] = queue.Queue()
        self.workbook_path = self._default_workbook_path()
        self.logger = configure_logging(CONFIG.log_folder, CONFIG.logging_level)
        self._build_ui()
        self.after(250, self._process_messages)

    def _build_ui(self) -> None:
        outer = ttk.Frame(self, padding=20)
        outer.pack(fill=tk.BOTH, expand=True)

        title = ttk.Label(outer, text="Stock Workbook Updater", font=("Segoe UI", 18, "bold"))
        title.pack(anchor=tk.W)

        self.path_var = tk.StringVar(value=str(self.workbook_path) if self.workbook_path else "No workbook selected")
        path_frame = ttk.Frame(outer)
        path_frame.pack(fill=tk.X, pady=(16, 12))
        ttk.Label(path_frame, text="Workbook:").pack(anchor=tk.W)
        ttk.Label(path_frame, textvariable=self.path_var, wraplength=560).pack(anchor=tk.W, pady=(4, 8))
        ttk.Button(path_frame, text="Choose Workbook", command=self.choose_workbook).pack(anchor=tk.W)

        buttons = ttk.Frame(outer)
        buttons.pack(fill=tk.X, pady=(16, 12))
        self.refresh_button = ttk.Button(buttons, text="Refresh Prices", command=self.refresh_prices)
        self.refresh_button.pack(fill=tk.X, pady=5)
        ttk.Button(buttons, text="Add New Stock", command=self.add_stock).pack(fill=tk.X, pady=5)
        ttk.Button(buttons, text="Remove Stock", command=self.remove_stock).pack(fill=tk.X, pady=5)

        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(outer, textvariable=self.status_var, wraplength=560).pack(anchor=tk.W, pady=(18, 0))

    def choose_workbook(self) -> None:
        selected = filedialog.askopenfilename(
            title="Choose stock workbook",
            filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")],
            initialdir=str(Path.cwd()),
        )
        if selected:
            self.workbook_path = Path(selected)
            self.path_var.set(str(self.workbook_path))
            self.status_var.set("Workbook selected.")

    def refresh_prices(self) -> None:
        if not self._require_workbook():
            return
        self.refresh_button.configure(state=tk.DISABLED)
        self.status_var.set("Refreshing prices. This may take a minute...")
        thread = threading.Thread(target=self._refresh_worker, daemon=True)
        thread.start()

    def add_stock(self) -> None:
        if not self._require_workbook():
            return
        dialog = AddStockDialog(self)
        self.wait_window(dialog)
        if not dialog.result:
            return
        try:
            result = WorkbookEditor(self.workbook_path, CONFIG).add_stock(**dialog.result)
        except Exception as exc:
            messagebox.showerror("Add Stock Failed", self._friendly_error(exc))
            return
        self.status_var.set(result.message)
        messagebox.showinfo(
            "Stock Added",
            f"{result.message}\n\nBackup created:\n{result.backup_path}",
        )

    def remove_stock(self) -> None:
        if not self._require_workbook():
            return
        query = simpledialog.askstring("Remove Stock", "Enter ticker or share name to remove:", parent=self)
        if not query:
            return
        if not messagebox.askyesno("Confirm Remove", f"Remove the first stock matching:\n\n{query}"):
            return
        try:
            result = WorkbookEditor(self.workbook_path, CONFIG).remove_stock(query)
        except Exception as exc:
            messagebox.showerror("Remove Stock Failed", self._friendly_error(exc))
            return
        self.status_var.set(result.message)
        messagebox.showinfo(
            "Stock Removed",
            f"{result.message}\n\nBackup created:\n{result.backup_path}",
        )

    def _refresh_worker(self) -> None:
        try:
            result = ExcelHandler(self.workbook_path, CONFIG, self.logger).update()
        except Exception as exc:
            self.queue.put(AppMessage("error", "Refresh Failed", self._friendly_error(exc)))
            return
        body = (
            f"Updated workbook created:\n{result.output_path}\n\n"
            f"Total stocks: {result.total_stocks}\n"
            f"Successful updates: {result.successful_updates}\n"
            f"Failed updates: {result.failed_updates}\n"
            f"Elapsed time: {result.elapsed_seconds:.1f}s"
        )
        self.queue.put(AppMessage("info", "Refresh Complete", body))

    def _process_messages(self) -> None:
        try:
            while True:
                message = self.queue.get_nowait()
                self.refresh_button.configure(state=tk.NORMAL)
                self.status_var.set(message.title)
                if message.kind == "error":
                    messagebox.showerror(message.title, message.body)
                else:
                    messagebox.showinfo(message.title, message.body)
        except queue.Empty:
            pass
        self.after(250, self._process_messages)

    def _require_workbook(self) -> bool:
        if self.workbook_path and self.workbook_path.exists():
            return True
        messagebox.showwarning("Workbook Missing", "Please choose the Excel workbook first.")
        return False

    @staticmethod
    def _friendly_error(exc: Exception) -> str:
        text = str(exc)
        if "Permission denied" in text or "Errno 13" in text:
            return "Excel may have the workbook open. Close the workbook and try again."
        return text or exc.__class__.__name__

    @staticmethod
    def _default_workbook_path() -> Path | None:
        root = Path(__file__).resolve().parents[1]
        candidates = [
            Path.cwd() / DEFAULT_WORKBOOK,
            Path.cwd() / "data" / DEFAULT_WORKBOOK,
            root / DEFAULT_WORKBOOK,
            root / "data" / DEFAULT_WORKBOOK,
        ]
        for candidate in candidates:
            if candidate.exists():
                return candidate
        return None


class AddStockDialog(tk.Toplevel):
    """Dialog for entering a new stock row."""

    def __init__(self, parent: tk.Tk) -> None:
        super().__init__(parent)
        self.title("Add New Stock")
        self.resizable(False, False)
        self.result: dict[str, object] | None = None
        self.transient(parent)
        self.grab_set()
        self._build_ui()
        self.share_name_entry.focus_set()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)

        self.share_name_entry = self._entry(frame, "Share name", 0)
        self.ticker_entry = self._entry(frame, "Ticker, e.g. XNSE:TCS or XBOM:500325", 1)
        self.cmp_entry = self._entry(frame, "CMP on suggestion date (optional)", 2)
        self.target_entry = self._entry(frame, "Target (optional)", 3)
        self.industry_entry = self._entry(frame, "Industry type (optional)", 4)
        self.remarks_entry = self._entry(frame, "Remarks (optional)", 5, width=52)

        buttons = ttk.Frame(frame)
        buttons.grid(row=6, column=0, columnspan=2, sticky=tk.E, pady=(14, 0))
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side=tk.RIGHT, padx=(8, 0))
        ttk.Button(buttons, text="Add Stock", command=self._submit).pack(side=tk.RIGHT)

    def _entry(self, frame: ttk.Frame, label: str, row: int, width: int = 38) -> ttk.Entry:
        ttk.Label(frame, text=label).grid(row=row, column=0, sticky=tk.W, pady=4)
        entry = ttk.Entry(frame, width=width)
        entry.grid(row=row, column=1, sticky=tk.W, pady=4, padx=(10, 0))
        return entry

    def _submit(self) -> None:
        try:
            cmp_value = self._optional_float(self.cmp_entry.get())
            target_value = self._optional_float(self.target_entry.get())
        except ValueError as exc:
            messagebox.showerror("Invalid Number", str(exc), parent=self)
            return
        self.result = {
            "share_name": self.share_name_entry.get(),
            "ticker": self.ticker_entry.get(),
            "cmp_on_suggestion": cmp_value,
            "target": target_value,
            "industry_type": self.industry_entry.get().strip() or None,
            "remarks": self.remarks_entry.get().strip() or None,
        }
        self.destroy()

    @staticmethod
    def _optional_float(value: str) -> float | None:
        text = value.strip()
        if not text:
            return None
        try:
            return float(text)
        except ValueError as exc:
            raise ValueError(f"Not a valid number: {text}") from exc


def main() -> int:
    app = StockUpdaterApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
