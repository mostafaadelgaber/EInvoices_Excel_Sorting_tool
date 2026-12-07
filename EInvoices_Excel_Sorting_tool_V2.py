# App Name: Sorting Tool
# Version: v1.1.0
# Last Update: 2026-12-07 23:20
# Changes in this version: Draggable toast popup, single-execution guard (state + sheet marker), unconditional Total/Qty formula with IFERROR ignoring VAT
# Author: AI + User

import sys
import os
import re
import shutil
import time
import threading
import traceback
from datetime import datetime
import tkinter as tk
from tkinter import scrolledtext

import pythoncom
import xlwings as xw
import pystray
from PIL import Image, ImageDraw

# Fix console UTF-8 encoding for Windows CMD
os.system("chcp 65001 >nul 2>&1")
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

# ==============================================================================
# CONFIGURATION & CONSTANTS
# ==============================================================================
APP_NAME = "Sorting Tool"
TARGET_KEYWORD = "invoices"
TARGET_SHEET_NAME = "بيانات الفواتير"
RESULT_COLUMN_HEADER = "الاجمالي علي الكمية"
EXECUTION_MARKER_NOTE = "SORTING_TOOL_EXECUTED_V1"
POLL_INTERVAL_SEC = 2.0

# Excel COM constants used under xlwings .api
XL_TO_RIGHT = -4161  # xlToRight
XL_UP = -4162        # xlUp
XL_PASTE_FORMATS = -4122
XL_SOLID = 1         # xlSolid


def normalize_arabic(text) -> str:
    """Normalize Arabic characters (ى->ي, أ/إ/آ->ا) and collapse whitespace."""
    if text is None:
        return ""
    s = str(text).strip()
    s = re.sub(r"\s+", " ", s)
    s = s.replace("ى", "ي").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    return s


def fuzzy_chars_match(target: str, candidate: str) -> bool:
    """
    Returns True if every character in `target` (case-insensitive) appears
    inside `candidate`, regardless of order or separating characters.
    """
    if not target:
        return True
    t_norm = target.lower().strip()
    c_norm = (candidate or "").lower()
    return all(ch in c_norm for ch in t_norm)


def col_index_to_letter(col_idx: int) -> str:
    """Convert 1-based column index to Excel column letter (e.g., 5 -> 'E')."""
    result = ""
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _rgb_to_excel_color(r: int, g: int, b: int) -> int:
    """Convert RGB tuple to Excel COM Color integer (BGR order)."""
    return r + (g << 8) + (b << 16)


# ==============================================================================
# LIVE EXCEL PROCESSOR (XLWINGS + WIN32COM API)
# ==============================================================================
class ExcelProcessor:
    """Connects to active Excel instances via xlwings and applies transformation rules."""

    @staticmethod
    def find_matching_workbooks() -> list[tuple[str, str]]:
        """
        Scans all running Excel instances for open workbooks matching TARGET_KEYWORD
        via fuzzy character matching. Returns a list of (workbook_name, full_path).
        """
        matches = []
        seen = set()
        try:
            for app in xw.apps:
                for wb in app.books:
                    name = str(wb.name)
                    low_name = name.lower()
                    if fuzzy_chars_match(TARGET_KEYWORD, low_name) and low_name not in seen:
                        seen.add(low_name)
                        try:
                            full_path = str(wb.fullname)
                        except Exception:
                            full_path = name
                        matches.append((name, full_path))
        except Exception:
            # Excel not running or temporarily locked in cell-editing mode
            pass
        return matches

    @staticmethod
    def _get_header_map(ws_api, max_col: int) -> dict[str, int]:
        """
        Reads row 1 headers and builds a normalized lookup dictionary.
        Stores the FIRST occurrence of each header so duplicate secondary
        headers are safely ignored.
        """
        header_map = {}
        for col in range(1, max_col + 1):
            raw_val = ws_api.Cells(1, col).Value
            norm_val = normalize_arabic(raw_val)
            if norm_val and norm_val not in header_map:
                header_map[norm_val] = col
        return header_map

    @staticmethod
    def _find_col(header_map: dict[str, int], candidates: list[str]) -> int | None:
        for cand in candidates:
            norm_cand = normalize_arabic(cand)
            if norm_cand in header_map:
                return header_map[norm_cand]
        return None

    @staticmethod
    def _swap_columns(ws_api, col_a: int, col_b: int):
        """
        Swaps two entire columns (headers, values, number formats, and styling)
        natively in Excel using Cut/Insert.
        """
        if not col_a or not col_b or col_a == col_b:
            return
        left_col, right_col = min(col_a, col_b), max(col_a, col_b)

        ws_api.Columns(right_col).Cut()
        ws_api.Columns(left_col).Insert(Shift=XL_TO_RIGHT)

        if right_col - left_col > 1:
            ws_api.Columns(left_col + 1).Cut()
            ws_api.Columns(right_col + 1).Insert(Shift=XL_TO_RIGHT)

    @staticmethod
    def _has_sheet_marker(ws_api, header_map: dict[str, int]) -> bool:
        """
        Checks whether this worksheet was already processed by Sorting Tool
        (via header comment/note or result column presence).
        """
        result_header_norm = normalize_arabic(RESULT_COLUMN_HEADER)
        if result_header_norm in header_map:
            col_idx = header_map[result_header_norm]
            try:
                comment_obj = ws_api.Cells(1, col_idx).Comment
                if comment_obj and EXECUTION_MARKER_NOTE in str(comment_obj.Text()):
                    return True
            except Exception:
                pass
            return True
        return False

    @staticmethod
    def _set_sheet_marker(ws_api, col_idx: int):
        """Attaches an execution marker comment to the result column header cell."""
        try:
            cell = ws_api.Cells(1, col_idx)
            if cell.Comment is not None:
                cell.Comment.Delete()
            cell.AddComment(EXECUTION_MARKER_NOTE)
            try:
                cell.Comment.Visible = False
            except Exception:
                pass
        except Exception:
            pass

    @classmethod
    def process_workbook(
        cls,
        target_wb_name: str,
        create_backup: bool = False,
        save_after: bool = False,
    ) -> tuple[bool, str, str]:
        """
        Executes transformation rules on 'بيانات الفواتير' in the live open workbook.
        Returns (success: bool, status_code: str, message: str).
        """
        target_app = None
        target_wb = None

        try:
            for app in xw.apps:
                for wb in app.books:
                    if str(wb.name).lower() == target_wb_name.lower():
                        target_app = app
                        target_wb = wb
                        break
                if target_wb is not None:
                    break
        except Exception:
            return False, "EXCEL_BUSY", "Microsoft Excel is closed or busy (exit cell edit mode)."

        if target_wb is None or target_app is None:
            return False, "NOT_FOUND", f"Workbook '{target_wb_name}' is no longer open."

        # Locate worksheet "بيانات الفواتير"
        target_ws = None
        target_sheet_norm = normalize_arabic(TARGET_SHEET_NAME)
        for sheet in target_wb.sheets:
            if normalize_arabic(sheet.name) == target_sheet_norm:
                target_ws = sheet
                break

        if target_ws is None:
            return (
                False,
                "MISSING_SHEET",
                f"Worksheet '{TARGET_SHEET_NAME}' was not found in '{target_wb.name}'.",
            )

        # Optional timestamped backup copy before editing
        backup_note = ""
        if create_backup:
            try:
                full_path = str(target_wb.fullname)
                if os.path.isfile(full_path):
                    folder, fname = os.path.split(full_path)
                    stem, ext = os.path.splitext(fname)
                    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    backup_path = os.path.join(folder, f"{stem}_backup_{stamp}{ext}")
                    shutil.copy2(full_path, backup_path)
                    backup_note = f" (Backup saved: {os.path.basename(backup_path)})"
            except Exception as bk_err:
                backup_note = f" (Backup skipped: {bk_err})"

        excel_api = target_app.api
        ws_api = target_ws.api

        # Verify Excel is not locked in active cell editing
        try:
            _ = ws_api.Cells(1, 1).Value
        except Exception:
            return False, "EXCEL_BUSY", "Excel is currently editing a cell. Press Enter/Esc and retry."

        prev_screen_updating = excel_api.ScreenUpdating
        prev_display_alerts = excel_api.DisplayAlerts

        try:
            excel_api.ScreenUpdating = False
            excel_api.DisplayAlerts = False

            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)

            # Guard against running twice on an already-processed sheet
            if cls._has_sheet_marker(ws_api, header_map):
                return False, "ALREADY_EXECUTED", f"'{target_wb.name}' was already modified once."

            # Resolve required columns dynamically from Row 1
            issue_col = cls._find_col(header_map, ["تاريخ الإصدار", "تاريخ الاصدار"])
            submit_col = cls._find_col(header_map, ["تاريخ التقديم"])
            qty_col = cls._find_col(header_map, ["الكمية", "الكميه"])
            total_col = cls._find_col(header_map, ["الإجمالي", "الإجمالى", "الاجمالي", "الاجمالى"])

            seller_name_col = cls._find_col(header_map, ["إسم البائع", "اسم البائع"])
            seller_tax_col = cls._find_col(header_map, ["الرقم الضريبى للبائع", "الرقم الضريبي للبائع"])

            buyer_name_col = cls._find_col(
                header_map,
                ["إسم المشترى", "اسم المشتري", "إسم المشتري", "اسم المشترى"],
            )
            buyer_tax_col = cls._find_col(
                header_map,
                ["الرقم الضريبى للمشترى", "الرقم الضريبي للمشتري"],
            )

            missing = []
            if not issue_col:
                missing.append("تاريخ الإصدار")
            if not submit_col:
                missing.append("تاريخ التقديم")
            if not qty_col:
                missing.append("الكمية")
            if not total_col:
                missing.append("الإجمالي")
            if not seller_name_col:
                missing.append("إسم البائع")
            if not seller_tax_col:
                missing.append("الرقم الضريبى للبائع")
            if not buyer_name_col:
                missing.append("إسم المشترى")
            if not buyer_tax_col:
                missing.append("الرقم الضريبى للمشترى")

            if missing:
                return False, "MISSING_COLS", f"Missing required column(s): {', '.join(missing)}"

            # Last populated row based on Issue Date column
            last_row = ws_api.Cells(ws_api.Rows.Count, issue_col).End(XL_UP).Row
            if last_row < 2:
                return False, "EMPTY_DATA", f"No invoice rows found in '{TARGET_SHEET_NAME}'."

            # ------------------------------------------------------------------
            # RULE 1: Insert Date Column strictly between "تاريخ الإصدار" & "تاريخ التقديم"
            # ------------------------------------------------------------------
            insert_date_idx = issue_col + 1
            ws_api.Columns(insert_date_idx).Insert(Shift=XL_TO_RIGHT)

            ws_api.Cells(1, issue_col).Copy()
            ws_api.Cells(1, insert_date_idx).PasteSpecial(Paste=XL_PASTE_FORMATS)
            excel_api.CutCopyMode = False
            ws_api.Cells(1, insert_date_idx).Value = "تاريخ الإصدار (تاريخ فقط)"

            issue_col_letter = col_index_to_letter(issue_col)
            date_formula_range = ws_api.Range(
                ws_api.Cells(2, insert_date_idx),
                ws_api.Cells(last_row, insert_date_idx),
            )
            date_formula_range.Formula = f"=INT({issue_col_letter}2)"
            date_formula_range.NumberFormat = "mm-dd-yy"

            # ------------------------------------------------------------------
            # RULE 2: Insert "الاجمالي علي الكمية" right after "الإجمالي"
            # Unconditional formula (=IFERROR(Total/Qty, 0)) for ALL rows,
            # ignoring the VAT column completely.
            # ------------------------------------------------------------------
            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)
            qty_col = cls._find_col(header_map, ["الكمية", "الكميه"])
            total_col = cls._find_col(header_map, ["الإجمالي", "الإجمالى", "الاجمالي", "الاجمالى"])

            calc_col_idx = total_col + 1
            ws_api.Columns(calc_col_idx).Insert(Shift=XL_TO_RIGHT)

            ws_api.Cells(1, total_col).Copy()
            ws_api.Cells(1, calc_col_idx).PasteSpecial(Paste=XL_PASTE_FORMATS)
            excel_api.CutCopyMode = False
            ws_api.Cells(1, calc_col_idx).Value = RESULT_COLUMN_HEADER

            # Re-fetch column indices after inserting calc_col_idx
            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)
            qty_col = cls._find_col(header_map, ["الكمية", "الكميه"])
            total_col = cls._find_col(header_map, ["الإجمالي", "الإجمالى", "الاجمالي", "الاجمالى"])

            qty_letter = col_index_to_letter(qty_col)
            total_letter = col_index_to_letter(total_col)

            # Build per-row formulas so relative row references stay exact from row 2..last_row
            formula_rows = [
                [f"=IFERROR({total_letter}{r}/{qty_letter}{r}, 0)"]
                for r in range(2, last_row + 1)
            ]
            target_ws.range((2, calc_col_idx), (last_row, calc_col_idx)).formula = formula_rows

            calc_range = ws_api.Range(
                ws_api.Cells(2, calc_col_idx),
                ws_api.Cells(last_row, calc_col_idx),
            )
            calc_range.NumberFormat = "0.000000"

            light_green_color = _rgb_to_excel_color(198, 239, 206)
            calc_range.Interior.Pattern = XL_SOLID
            calc_range.Interior.Color = light_green_color

            # ------------------------------------------------------------------
            # RULE 3: Swap Seller Columns ("إسم البائع" <-> "الرقم الضريبى للبائع")
            # ------------------------------------------------------------------
            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)
            seller_name_col = cls._find_col(header_map, ["إسم البائع", "اسم البائع"])
            seller_tax_col = cls._find_col(header_map, ["الرقم الضريبى للبائع", "الرقم الضريبي للبائع"])
            cls._swap_columns(ws_api, seller_name_col, seller_tax_col)

            # ------------------------------------------------------------------
            # RULE 4: Swap Buyer Columns ("إسم المشترى" <-> "الرقم الضريبى للمشترى")
            # ------------------------------------------------------------------
            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)
            buyer_name_col = cls._find_col(
                header_map,
                ["إسم المشترى", "اسم المشتري", "إسم المشتري", "اسم المشترى"],
            )
            buyer_tax_col = cls._find_col(
                header_map,
                ["الرقم الضريبى للمشترى", "الرقم الضريبي للمشتري"],
            )
            cls._swap_columns(ws_api, buyer_name_col, buyer_tax_col)

            # Stamp execution marker on result column header
            max_col = max(1, ws_api.UsedRange.Columns.Count + ws_api.UsedRange.Column - 1)
            header_map = cls._get_header_map(ws_api, max_col)
            final_calc_col = cls._find_col(header_map, [RESULT_COLUMN_HEADER])
            if final_calc_col:
                cls._set_sheet_marker(ws_api, final_calc_col)
                ws_api.Columns(final_calc_col).AutoFit()

            ws_api.Columns(insert_date_idx).AutoFit()

            if save_after:
                target_wb.save()

            return (
                True,
                "SUCCESS",
                f"Updated '{target_wb.name}' ({last_row - 1} rows) successfully.{backup_note}",
            )

        except Exception as exc:
            return False, "ERROR", f"Unexpected error: {exc}"
        finally:
            try:
                excel_api.CutCopyMode = False
                excel_api.ScreenUpdating = prev_screen_updating
                excel_api.DisplayAlerts = prev_display_alerts
            except Exception:
                pass


# ==============================================================================
# FLOATING DRAGGABLE MINI-POPUP CARD
# ==============================================================================
class FloatingToastPopup(tk.Toplevel):
    """
    Sleek borderless floating mini-menu positioned in the bottom-right corner
    and freely draggable anywhere on the screen using the mouse.
    """

    def __init__(self, master, app_controller):
        super().__init__(master)
        self.app = app_controller
        self.current_filename: str | None = None
        self._drag_start_x = 0
        self._drag_start_y = 0
        self._user_moved = False

        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg="#1E293B")  # Slate border accent

        card = tk.Frame(self, bg="#0F172A", padx=16, pady=14)
        card.pack(fill="both", expand=True, padx=1, pady=1)

        header_row = tk.Frame(card, bg="#0F172A")
        header_row.pack(fill="x")

        badge = tk.Label(
            header_row,
            text="● EXCEL DETECTED (DRAG)",
            font=("Segoe UI", 8, "bold"),
            fg="#38BDF8",
            bg="#0F172A",
            cursor="fleur",
        )
        badge.pack(side="left")

        close_x = tk.Label(
            header_row,
            text="✕",
            font=("Segoe UI", 10, "bold"),
            fg="#94A3B8",
            bg="#0F172A",
            cursor="hand2",
        )
        close_x.pack(side="right")
        close_x.bind("<Button-1>", lambda e: self.dismiss())

        title_lbl = tk.Label(
            card,
            text="Sorting Tool - Excel Detected",
            font=("Segoe UI", 11, "bold"),
            fg="#F8FAFC",
            bg="#0F172A",
            anchor="w",
            cursor="fleur",
        )
        title_lbl.pack(fill="x", pady=(4, 2))

        self.file_lbl = tk.Label(
            card,
            text="invoices.xlsx",
            font=("Consolas", 10, "bold"),
            fg="#4ADE80",
            bg="#1E293B",
            padx=8,
            pady=4,
            anchor="w",
        )
        self.file_lbl.pack(fill="x", pady=(4, 8))

        opts_frame = tk.Frame(card, bg="#0F172A")
        opts_frame.pack(fill="x", pady=(0, 10))

        self.backup_chk = tk.Checkbutton(
            opts_frame,
            text="Create backup before editing",
            variable=self.app.backup_before_edit_var,
            font=("Segoe UI", 9),
            fg="#CBD5E1",
            bg="#0F172A",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            cursor="hand2",
        )
        self.backup_chk.pack(anchor="w")

        self.autorun_chk = tk.Checkbutton(
            opts_frame,
            text="Auto-run next time",
            variable=self.app.auto_run_next_time_var,
            font=("Segoe UI", 9),
            fg="#CBD5E1",
            bg="#0F172A",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            cursor="hand2",
        )
        self.autorun_chk.pack(anchor="w")

        btn_row = tk.Frame(card, bg="#0F172A")
        btn_row.pack(fill="x")

        self.run_btn = tk.Button(
            btn_row,
            text="تعديل البيانات الآن  (Run Sorting Now)",
            font=("Segoe UI", 9, "bold"),
            fg="#FFFFFF",
            bg="#16A34A",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=10,
            pady=6,
            cursor="hand2",
            command=self._on_run_clicked,
        )
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.dismiss_btn = tk.Button(
            btn_row,
            text="تجاهل",
            font=("Segoe UI", 9),
            fg="#E2E8F0",
            bg="#334155",
            activebackground="#475569",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.dismiss,
        )
        self.dismiss_btn.pack(side="right")

        # Bind free drag-and-drop across non-interactive popup surfaces
        self._bind_drag_events(self)
        self._bind_drag_events(card)
        self._bind_drag_events(header_row)
        self._bind_drag_events(badge)
        self._bind_drag_events(title_lbl)
        self._bind_drag_events(opts_frame)
        self._bind_drag_events(btn_row)

        self.withdraw()

    def _bind_drag_events(self, widget):
        widget.bind("<ButtonPress-1>", self._start_drag, add="+")
        widget.bind("<B1-Motion>", self._on_drag, add="+")
        widget.bind("<ButtonRelease-1>", self._stop_drag, add="+")

    def _start_drag(self, event):
        self._drag_start_x = event.x_root - self.winfo_x()
        self._drag_start_y = event.y_root - self.winfo_y()

    def _on_drag(self, event):
        new_x = event.x_root - self._drag_start_x
        new_y = event.y_root - self._drag_start_y

        max_x = max(0, self.winfo_screenwidth() - self.winfo_width())
        max_y = max(0, self.winfo_screenheight() - self.winfo_height())

        clamped_x = max(0, min(new_x, max_x))
        clamped_y = max(0, min(new_y, max_y))

        self._user_moved = True
        self.geometry(f"+{clamped_x}+{clamped_y}")

    def _stop_drag(self, event):
        pass

    def _position_bottom_right(self):
        self.update_idletasks()
        width = 365
        height = self.winfo_reqheight()

        if self._user_moved:
            cur_x = self.winfo_x()
            cur_y = self.winfo_y()
            self.geometry(f"{width}x{height}+{cur_x}+{cur_y}")
            return

        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        margin_x = 16
        margin_y = 56

        x = screen_w - width - margin_x
        y = screen_h - height - margin_y
        self.geometry(f"{width}x{height}+{x}+{y}")

    def show_for_file(self, filename: str):
        self.current_filename = filename
        self.file_lbl.config(text=f"📄 {filename}")
        self.run_btn.config(state="normal", text="تعديل البيانات الآن  (Run Sorting Now)")
        self._position_bottom_right()
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)

    def _on_run_clicked(self):
        if not self.current_filename:
            return
        fname = self.current_filename
        self.app.mark_file_seen(fname)
        self.withdraw()
        self.app.trigger_processing(fname, source="Popup Menu")

    def dismiss(self):
        if self.current_filename:
            self.app.mark_file_seen(self.current_filename)
            self.app.log_event(f"Dismissed popup for '{self.current_filename}'.")
        self.withdraw()


# ==============================================================================
# MAIN SETTINGS & CONTROL PANEL WINDOW (HIDDEN BY DEFAULT)
# ==============================================================================
class ControlPanelWindow(tk.Toplevel):
    """Main Settings & Diagnostics Window opened from the System Tray menu."""

    def __init__(self, master, app_controller):
        super().__init__(master)
        self.app = app_controller

        self.title(f"{APP_NAME} — Control Panel")
        self.geometry("560x430")
        self.minsize(520, 390)
        self.configure(bg="#F8FAFC")
        self.protocol("WM_DELETE_WINDOW", self.hide_window)

        self._build_ui()
        self.withdraw()

    def _build_ui(self):
        container = tk.Frame(self, bg="#F8FAFC", padx=18, pady=16)
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="Sorting Tool — e-Invoices Control Panel",
            font=("Segoe UI", 14, "bold"),
            fg="#0F172A",
            bg="#F8FAFC",
        ).pack(anchor="w")

        tk.Label(
            container,
            text="Background monitor active in Windows System Tray (Show hidden icons).",
            font=("Segoe UI", 9),
            fg="#475569",
            bg="#F8FAFC",
        ).pack(anchor="w", pady=(2, 12))

        status_card = tk.Frame(container, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=10)
        status_card.pack(fill="x", pady=(0, 12))

        self.status_lbl = tk.Label(
            status_card,
            text=f"Detected File Status: Waiting for an open '{TARGET_KEYWORD}' Excel file...",
            font=("Segoe UI", 10, "bold"),
            fg="#0369A1",
            bg="#FFFFFF",
            anchor="w",
        )
        self.status_lbl.pack(fill="x")

        opts_frame = tk.Frame(container, bg="#F8FAFC")
        opts_frame.pack(fill="x", pady=(0, 10))

        tk.Checkbutton(
            opts_frame,
            text="Create backup copy before editing (.xlsx)",
            variable=self.app.backup_before_edit_var,
            font=("Segoe UI", 9),
            bg="#F8FAFC",
            fg="#1E293B",
        ).pack(anchor="w")

        tk.Checkbutton(
            opts_frame,
            text=f"Auto-run immediately when a '{TARGET_KEYWORD}' file is detected",
            variable=self.app.auto_run_next_time_var,
            font=("Segoe UI", 9),
            bg="#F8FAFC",
            fg="#1E293B",
        ).pack(anchor="w")

        btn_bar = tk.Frame(container, bg="#F8FAFC")
        btn_bar.pack(fill="x", pady=(0, 12))

        self.manual_run_btn = tk.Button(
            btn_bar,
            text="▶  Run Now on Active File (تعديل البيانات الآن)",
            font=("Segoe UI", 10, "bold"),
            fg="#FFFFFF",
            bg="#16A34A",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.app.run_now_on_active,
        )
        self.manual_run_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))

        tk.Button(
            btn_bar,
            text="Reset Memory",
            font=("Segoe UI", 9),
            fg="#1E293B",
            bg="#E2E8F0",
            activebackground="#CBD5E1",
            relief="flat",
            padx=12,
            pady=7,
            cursor="hand2",
            command=self.app.reset_detection_memory,
        ).pack(side="right")

        tk.Label(
            container,
            text="Last Execution & Activity Log:",
            font=("Segoe UI", 9, "bold"),
            fg="#334155",
            bg="#F8FAFC",
        ).pack(anchor="w", pady=(0, 4))

        self.log_text = scrolledtext.ScrolledText(
            container,
            height=10,
            font=("Consolas", 9),
            bg="#0F172A",
            fg="#E2E8F0",
            state="disabled",
            wrap="word",
        )
        self.log_text.pack(fill="both", expand=True)

    def append_log(self, line: str):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", line + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def set_status(self, filename: str | None):
        if filename:
            self.status_lbl.config(
                text=f"Detected File Status: Active -> {filename}",
                fg="#15803D",
            )
        else:
            self.status_lbl.config(
                text=f"Detected File Status: Waiting for an open '{TARGET_KEYWORD}' Excel file...",
                fg="#0369A1",
            )

    def show_window(self):
        self.deiconify()
        self.state("normal")
        self.lift()
        self.focus_force()

    def hide_window(self):
        self.withdraw()


# ==============================================================================
# BACKGROUND APPLICATION CONTROLLER (TRAY + MONITOR)
# ==============================================================================
class SortingToolController:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()  # Silent background start

        # Shared Settings Variables
        self.backup_before_edit_var = tk.BooleanVar(value=False)
        self.auto_run_next_time_var = tk.BooleanVar(value=False)

        # Single-Execution & Session State Flags
        self.has_executed = False
        self.executed_workbooks: set[str] = set()
        self.seen_workbooks: set[str] = set()
        self.active_detected_file: str | None = None
        self.is_processing = False
        self.stop_event = threading.Event()
        self.tray_icon: pystray.Icon | None = None

        # Windows
        self.control_panel = ControlPanelWindow(self.root, self)
        self.mini_popup = FloatingToastPopup(self.root, self)

        self.log_event("Sorting Tool started silently in System Tray.")
        self._start_tray_icon()
        self._start_background_monitor()

    def log_event(self, message: str):
        ts = datetime.now().strftime("%H:%M:%S")
        formatted = f"[{ts}] {message}"
        self.root.after(0, lambda: self.control_panel.append_log(formatted))

    def mark_file_seen(self, filename: str):
        self.seen_workbooks.add(filename.lower())

    # --------------------------------------------------------------------------
    # SYSTEM TRAY ICON ("Show hidden icons")
    # --------------------------------------------------------------------------
    @staticmethod
    def _build_tray_icon_image() -> Image.Image:
        img = Image.new("RGB", (64, 64), color=(22, 163, 74))
        draw = ImageDraw.Draw(img)
        draw.rectangle([8, 8, 56, 56], outline=(255, 255, 255), width=4)
        draw.line([24, 8, 24, 56], fill=(255, 255, 255), width=3)
        draw.line([8, 24, 56, 24], fill=(255, 255, 255), width=3)
        draw.line([8, 40, 56, 40], fill=(255, 255, 255), width=3)
        return img

    def _start_tray_icon(self):
        menu = pystray.Menu(
            pystray.MenuItem(
                "Open Control Panel",
                lambda icon, item: self.root.after(0, self.control_panel.show_window),
                default=True,
            ),
            pystray.MenuItem(
                "Run Now on Active File",
                lambda icon, item: self.root.after(0, self.run_now_on_active),
            ),
            pystray.MenuItem(
                "Reset Detection Memory",
                lambda icon, item: self.root.after(0, self.reset_detection_memory),
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(
                "Exit",
                lambda icon, item: self.root.after(0, self.shutdown),
            ),
        )
        self.tray_icon = pystray.Icon(
            APP_NAME,
            self._build_tray_icon_image(),
            f"{APP_NAME} (Monitoring Excel)",
            menu,
        )
        threading.Thread(target=self.tray_icon.run, daemon=True).start()

    def reset_detection_memory(self):
        self.seen_workbooks.clear()
        self.executed_workbooks.clear()
        self.has_executed = False
        self.log_event("Detection & execution memory reset.")

    def shutdown(self):
        self.stop_event.set()
        if self.tray_icon:
            try:
                self.tray_icon.stop()
            except Exception:
                pass
        self.root.destroy()

    # --------------------------------------------------------------------------
    # BACKGROUND POLLING LOOP (EVERY 2 SECONDS)
    # --------------------------------------------------------------------------
    def _start_background_monitor(self):
        threading.Thread(target=self._monitor_worker, daemon=True).start()

    def _monitor_worker(self):
        pythoncom.CoInitialize()
        try:
            while not self.stop_event.is_set():
                if not self.is_processing:
                    matches = ExcelProcessor.find_matching_workbooks()
                    open_lower_names = {name.lower() for name, _ in matches}

                    closed_books = self.seen_workbooks - open_lower_names
                    for closed in closed_books:
                        self.seen_workbooks.remove(closed)
                        self.executed_workbooks.discard(closed)
                        self.log_event(f"Workbook closed: {closed}")

                    if matches:
                        first_name, _ = matches[0]
                        if self.active_detected_file != first_name:
                            self.active_detected_file = first_name
                            self.root.after(0, lambda n=first_name: self.control_panel.set_status(n))

                        for wb_name, _ in matches:
                            low_wb = wb_name.lower()
                            if low_wb not in self.seen_workbooks:
                                self.seen_workbooks.add(low_wb)
                                self.log_event(f"Detected open workbook: {wb_name}")

                                if low_wb in self.executed_workbooks:
                                    self.log_event(f"Skipped '{wb_name}': already executed once.")
                                    continue

                                if self.auto_run_next_time_var.get():
                                    self.trigger_processing(wb_name, source="Auto-Run")
                                else:
                                    self.root.after(0, lambda n=wb_name: self.mini_popup.show_for_file(n))
                                break
                    else:
                        if self.active_detected_file is not None:
                            self.active_detected_file = None
                            self.root.after(0, lambda: self.control_panel.set_status(None))
                            self.root.after(0, self.mini_popup.withdraw)

                time.sleep(POLL_INTERVAL_SEC)
        finally:
            pythoncom.CoUninitialize()

    # --------------------------------------------------------------------------
    # EXECUTION HANDLERS
    # --------------------------------------------------------------------------
    def run_now_on_active(self):
        if self.is_processing:
            self.log_event("Busy: A sorting task is already running.")
            return

        def _find_and_run():
            pythoncom.CoInitialize()
            try:
                matches = ExcelProcessor.find_matching_workbooks()
                if not matches:
                    msg = f"No open Excel file matching '{TARGET_KEYWORD}' was found."
                    self.log_event(f"[ERROR] {msg}")
                    return

                wb_name = matches[0][0]
                self.mark_file_seen(wb_name)
                self.root.after(0, self.mini_popup.withdraw)
                self._execute_task(wb_name, source="Manual Run")
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=_find_and_run, daemon=True).start()

    def trigger_processing(self, wb_name: str, source: str):
        if self.is_processing:
            return

        def _worker():
            pythoncom.CoInitialize()
            try:
                self._execute_task(wb_name, source=source)
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=_worker, daemon=True).start()

    def _execute_task(self, wb_name: str, source: str):
        low_wb = wb_name.lower()
        if low_wb in self.executed_workbooks:
            self.log_event(f"[SKIPPED] '{wb_name}' already executed once.")
            return

        self.is_processing = True
        self.root.after(0, lambda: self.control_panel.manual_run_btn.config(state="disabled"))
        self.log_event(f"[{source}] Processing '{wb_name}' on sheet '{TARGET_SHEET_NAME}'...")

        if source == "Auto-Run":
            time.sleep(0.8)

        try:
            success, code, message = ExcelProcessor.process_workbook(
                target_wb_name=wb_name,
                create_backup=self.backup_before_edit_var.get(),
                save_after=False,
            )

            if success:
                self.has_executed = True
                self.executed_workbooks.add(low_wb)
                self.log_event(f"[SUCCESS] {message}")
            else:
                if code == "ALREADY_EXECUTED":
                    self.has_executed = True
                    self.executed_workbooks.add(low_wb)
                self.log_event(f"[{code}] {message}")

        except Exception as exc:
            err_msg = f"Unexpected failure: {exc}"
            self.log_event(f"[ERROR] {err_msg}\n{traceback.format_exc()}")
        finally:
            self.is_processing = False
            self.root.after(0, lambda: self.control_panel.manual_run_btn.config(state="normal"))

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = SortingToolController()
    app.run()