"""Gridsmith Studio - offline Excel cleanup workstation (CustomTkinter UI)."""
from __future__ import annotations

import os
import queue
import re
import sys
import threading
import time
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
def _check_workbook_memory(path: Path) -> None:
    """Fail early with a clear message instead of dying inside openpyxl."""
    try:
        import ctypes
        class MemoryStatus(ctypes.Structure):
            _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong)] + [
                (name, ctypes.c_ulonglong) for name in (
                    "ullTotalPhys", "ullAvailPhys", "ullTotalPageFile", "ullAvailPageFile",
                    "ullTotalVirtual", "ullAvailVirtual", "ullAvailExtendedVirtual")]
        status = MemoryStatus()
        status.dwLength = ctypes.sizeof(MemoryStatus)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
            return
        available = int(status.ullAvailPhys)
    except Exception:
        return
    estimated = int(path.stat().st_size) * 24 + 256 * 1024 * 1024
    if estimated > available * 0.85:
        raise ValueError(
            f"{path.name} needs roughly {estimated / 1024**3:.1f} GB of free RAM to open safely, "
            f"but only {available / 1024**3:.1f} GB is available. Close other large apps, or split "
            f"the workbook into smaller files. No data was changed."
        )


_CACHE_DIR = APP_DIR / ".cache"
try:
    (_CACHE_DIR / "matplotlib").mkdir(parents=True, exist_ok=True)
    (_CACHE_DIR / "tmp").mkdir(parents=True, exist_ok=True)
    os.environ["TEMP"] = str(_CACHE_DIR / "tmp")
    os.environ["TMP"] = str(_CACHE_DIR / "tmp")
    os.environ["MPLCONFIGDIR"] = str(_CACHE_DIR / "matplotlib")
except Exception:
    pass

import customtkinter as ctk
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from openpyxl import Workbook, load_workbook

from analyzer import DataAnalyzer
from workbook_context import build_workbook_snapshot, context_headline, render_workbook_context
from deep_cleaner import (
    CleanOptions,
    CleanReport,
    DeepCleaner,
    add_live_summary_row,
    apply_ai_category_mapping,
    apply_ai_cleanup_actions,
    create_ai_sheet_outcome,
    apply_all_upgrades,
    build_pivot_tables,
    split_full_address,
    split_full_name,
)
from advanced_engine import ProposalGuard, run_advanced
from exporter import WorkbookExporter
from formula_doctor import FormulaDoctor, FormulaOptions, FormulaReport as FormulaDoctorReport
from sample_generator import generate_nightmare_workbook
from ai_plugin import AIPlugin, PROVIDERS

try:
    from tkinterdnd2.TkinterDnD import DnDWrapper, DND_FILES, _require
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False
    DnDWrapper = object
    DND_FILES = "DND_Files"


BG = "#070B12"
PANEL = "#0D1522"
PANEL_2 = "#121D2E"
PANEL_3 = "#17243A"
BORDER = "#25344B"
TEXT = "#E9F0FA"
MUTED = "#8EA0B9"
ACCENT = "#2DD4BF"
ACCENT_2 = "#22B8A6"
ACCENT_DARK = "#0E7C6B"
RED = "#FF5C6C"
AMBER = "#FFB020"
GREEN = "#35D07F"
BLUE = "#5AA9FF"


def _safe_name(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_]+", "_", value).strip("_") or "Sheet"


class GridsmithApp(ctk.CTk, DnDWrapper):
    def __init__(self):
        ctk.CTk.__init__(self)
        self.title("Gridsmith Studio")
        _sw = self.winfo_screenwidth()
        _sh = self.winfo_screenheight()
        _w = min(1440, max(1120, _sw - 60))
        _h = min(900, max(700, _sh - 80))
        _x = max(0, (_sw - _w) // 2)
        _y = max(0, (_sh - _h) // 2 - 24)
        self.geometry(f"{_w}x{_h}+{_x}+{_y}")
        self.minsize(1060, 680)
        self.configure(fg_color=BG)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        try:
            _icon = Path(getattr(sys, "_MEIPASS", APP_DIR)) / "assets" / "gridsmith.ico"
            if _icon.exists() and sys.platform == "win32":
                self.iconbitmap(str(_icon))
        except Exception:
            pass
        self._dnd_ready = False
        if DND_AVAILABLE:
            try:
                self.TkdndVersion = _require(self)
                self.drop_target_register(DND_FILES)
                self.dnd_bind("<<Drop>>", self._on_drop)
                self._dnd_ready = True
            except Exception:
                self._dnd_ready = False
        self.path: Path | None = None
        self.sheet_names: list[str] = []
        self.workbook_meta: list[dict] = []
        self.sheet_vars: dict[str, ctk.BooleanVar] = {}
        self.formula_report = None
        self.clean_report = None
        self.analysis = None
        self.advanced_report = None
        self.current_outcome = None
        self.ai = AIPlugin()
        self._busy = False
        self._diff_mode = "Cleaned"
        self._preview_rows = 500
        self._preview_all = False
        self.chat_messages: list[dict[str, str]] = []
        self._chat_busy = False
        self._ui_queue: queue.Queue = queue.Queue()
        self._chart_canvas = None
        self._build_fonts()
        self._build_topbar()
        self._build_body()
        self._build_statusbar()
        self._apply_theme()
        self.after(120, self._poll_queue)
        self.after(300, self._refresh_ai_pill)

    def _build_fonts(self):
        family = "Segoe UI Variable" if sys.platform == "win32" else "Segoe UI"
        self.f_brand = ctk.CTkFont(family=family, size=24, weight="bold")
        self.f_brand2 = ctk.CTkFont(family=family, size=10, weight="bold")
        self.f_h1 = ctk.CTkFont(family=family, size=18, weight="bold")
        self.f_h2 = ctk.CTkFont(family=family, size=14, weight="bold")
        self.f_body = ctk.CTkFont(family=family, size=12)
        self.f_small = ctk.CTkFont(family=family, size=10)
        self.f_tiny = ctk.CTkFont(family=family, size=9)
        self.f_mono = ctk.CTkFont(family="Cascadia Mono" if sys.platform == "win32" else "Consolas", size=10)
        self.f_metric = ctk.CTkFont(family=family, size=28, weight="bold")
        self.f_metric_sm = ctk.CTkFont(family=family, size=20, weight="bold")

    def _build_topbar(self):
        bar = ctk.CTkFrame(self, height=78, corner_radius=0, fg_color=PANEL)
        bar.pack(fill="x", side="top")
        bar.pack_propagate(False)
        left = ctk.CTkFrame(bar, fg_color="transparent")
        left.pack(side="left", padx=(22, 0), pady=12)
        logo = ctk.CTkLabel(left, text="G", width=46, height=46, corner_radius=12, fg_color=ACCENT, text_color=BG, font=ctk.CTkFont(size=18, weight="bold"))
        logo.pack(side="left", padx=(0, 12))
        title_box = ctk.CTkFrame(left, fg_color="transparent")
        title_box.pack(side="left")
        ctk.CTkLabel(title_box, text="GRIDSMITH", font=self.f_brand, text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(title_box, text="S T U D I O | OFFLINE DATA WORKSTATION", font=self.f_brand2, text_color=ACCENT).pack(anchor="w")
        right = ctk.CTkFrame(bar, fg_color="transparent")
        right.pack(side="right", padx=20, pady=12)
        self.ai_pill = ctk.CTkButton(right, text="AI: OFF", width=92, height=34, corner_radius=17, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, font=self.f_small, command=self._open_ai_dialog)
        self.ai_pill.pack(side="right", padx=(8, 0))
        self.theme_btn = ctk.CTkSegmentedButton(right, values=["Dark", "Light"], command=self._on_theme, width=128, height=34, font=self.f_small, selected_color=ACCENT, selected_hover_color=ACCENT_2, unselected_color=PANEL_3, fg_color=PANEL_3, text_color=TEXT)
        self.theme_btn.pack(side="right", padx=8)
        self.theme_btn.set("Dark")
        ctk.CTkButton(right, text="Generate Nightmare Demo", width=190, height=34, corner_radius=8, fg_color=PANEL_3, hover_color=BORDER, border_width=1, border_color=BORDER, text_color=TEXT, font=self.f_small, command=self._generate_demo).pack(side="right", padx=8)

    def _build_body(self):
        body = self.body = ctk.CTkFrame(self, fg_color=BG, corner_radius=0)
        body.pack(fill="both", expand=True, padx=14, pady=(12, 8))
        self.sidebar = ctk.CTkFrame(body, width=372, corner_radius=14, fg_color=PANEL, border_width=1, border_color=BORDER)
        self.sidebar.pack(side="left", fill="y", padx=(0, 12))
        self.sidebar.pack_propagate(False)
        self._build_sidebar()
        self.main = ctk.CTkFrame(body, corner_radius=14, fg_color=PANEL, border_width=1, border_color=BORDER)
        self.main.pack(side="left", fill="both", expand=True)
        self._build_primary_bar()
        self._build_tabs()

    def _build_sidebar(self):
        self.sidebar_mode = ctk.CTkSegmentedButton(
        self.sidebar, values=["CLEAN", "ASK AI"], height=34, font=self.f_small,
            selected_color=ACCENT, selected_hover_color=ACCENT_2, unselected_color=PANEL_2,
            fg_color=PANEL_2, text_color=TEXT, command=self._show_sidebar,
        )
        self.sidebar_mode.pack(fill="x", padx=12, pady=(12, 6))
        self.sidebar_mode.set("CLEAN")
        self.sidebar_pages = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.sidebar_pages.pack(fill="both", expand=True)
        self.clean_page = ctk.CTkFrame(self.sidebar_pages, fg_color="transparent")
        self.chat_page = ctk.CTkScrollableFrame(self.sidebar_pages, fg_color="transparent", width=320)
        self._build_clean_page()
        self._build_chat_page()
        self.clean_page.pack(fill="both", expand=True)

    def _build_clean_page(self):
        page = self.clean_page
        action = ctk.CTkFrame(page, fg_color="transparent")
        action.pack(side="bottom", fill="x", padx=12, pady=(6, 8))
        self.progress = ctk.CTkProgressBar(action, height=6, progress_color=ACCENT, fg_color=PANEL_3)
        self.progress.pack(fill="x", pady=(0, 2))
        self.progress.set(0)
        self.progress_label = ctk.CTkLabel(action, text="Ready. Load a workbook to begin.", font=self.f_tiny, text_color=MUTED, anchor="w", wraplength=310)
        self.progress_label.pack(fill="x", pady=(0, 4))
        button_row = ctk.CTkFrame(action, fg_color="transparent")
        button_row.pack(fill="x", pady=(2, 0))
        self.run_btn = ctk.CTkButton(button_row, text="RUN DEEP CLEAN", height=42, corner_radius=10, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=ctk.CTkFont(size=13, weight="bold"), command=self._run_clean)
        self.run_btn.pack(side="left", fill="x", expand=True)
        self.export_btn = ctk.CTkButton(button_row, text="EXPORT", width=82, height=42, corner_radius=10, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, font=ctk.CTkFont(size=11, weight="bold"), command=self._export, state="disabled")
        self.export_btn.pack(side="right", padx=(6, 0))

        ctk.CTkLabel(page, text="1 LOAD WORKBOOK", font=self.f_tiny, text_color=MUTED).pack(anchor="w", padx=16, pady=(6, 4))
        self.drop = ctk.CTkFrame(page, height=108, corner_radius=12, fg_color=PANEL_2, border_width=1, border_color=BORDER)
        self.drop.pack(fill="x", padx=12)
        self.drop.pack_propagate(False)
        self.drop_icon = ctk.CTkLabel(self.drop, text="[ + ]", font=ctk.CTkFont(size=24, weight="bold"), text_color=ACCENT)
        self.drop_icon.pack(pady=(7, 0))
        self.drop_title = ctk.CTkLabel(self.drop, text="Drop .xlsx / .xlsm here", font=self.f_h2, text_color=TEXT)
        self.drop_title.pack()
        self.drop_sub = ctk.CTkLabel(self.drop, text="or click to browse | files never leave this PC", font=self.f_tiny, text_color=MUTED)
        self.drop_sub.pack(pady=(1, 0))
        self.file_label = ctk.CTkLabel(self.drop, text="No workbook loaded", font=self.f_small, text_color=ACCENT)
        self.file_label.pack(pady=(2, 0))
        for widget in (self.drop, self.drop_icon, self.drop_title, self.drop_sub, self.file_label):
            widget.bind("<Button-1>", lambda _e: self._browse())
        ctk.CTkLabel(page, text="2 SHEETS", font=self.f_tiny, text_color=MUTED).pack(anchor="w", padx=16, pady=(10, 2))
        sheet_head = ctk.CTkFrame(page, fg_color="transparent")
        sheet_head.pack(fill="x", padx=16)
        self.all_switch = ctk.CTkSwitch(sheet_head, text="All sheets", font=self.f_small, command=self._toggle_all, progress_color=ACCENT, button_color=TEXT, text_color=TEXT)
        self.all_switch.pack(side="left")
        self.sheet_count = ctk.CTkLabel(sheet_head, text="0", font=self.f_small, text_color=MUTED)
        self.sheet_count.pack(side="right")
        self.sheet_scroll = ctk.CTkScrollableFrame(page, height=64, fg_color=PANEL_2, corner_radius=10, border_width=1, border_color=BORDER)
        self.sheet_scroll.pack(fill="both", expand=True, padx=12, pady=(4, 0))
        self.empty_sheets = ctk.CTkLabel(self.sheet_scroll, text="Load a workbook to choose sheets", font=self.f_tiny, text_color=MUTED)
        self.empty_sheets.pack(pady=12)
        ctk.CTkLabel(page, text="3 CLEANING INTENSITY", font=self.f_tiny, text_color=MUTED).pack(anchor="w", padx=16, pady=(10, 2))
        self.intensity = ctk.CTkSegmentedButton(page, values=["Safe", "Balanced", "Aggressive"], height=32, font=self.f_small, selected_color=ACCENT, selected_hover_color=ACCENT_2, unselected_color=PANEL_2, fg_color=PANEL_2, text_color=TEXT)
        self.intensity.pack(fill="x", padx=12)
        self.intensity.set("Balanced")
        self.date_order_label = ctk.CTkLabel(page, text="Date order", font=self.f_small, text_color=MUTED)
        self.date_order_label.pack(anchor="w", padx=14, pady=(8, 1))
        self.date_order = ctk.CTkOptionMenu(page, values=["Auto (day first)", "Day first", "Month first"], height=30, font=self.f_small, fg_color=PANEL_2, button_color=PANEL_3, button_hover_color=BORDER, text_color=TEXT)
        self.date_order.pack(fill="x", padx=12)
        self.date_order.set("Auto (day first)")
        options = ctk.CTkFrame(page, fg_color="transparent")
        options.pack(fill="x", padx=14, pady=(8, 0))
        self.formula_var = ctk.BooleanVar(value=True)
        self.formula_switch = ctk.CTkSwitch(options, text="Repair formulas", variable=self.formula_var, font=self.f_small, progress_color=ACCENT, button_color=TEXT, text_color=TEXT)
        self.formula_switch.pack(anchor="w")
        self.formula_mode = ctk.CTkOptionMenu(options, values=["Preserve & Repair Live Formulas", "Flatten to Cached Values"], font=self.f_small, dropdown_font=self.f_small, height=30, fg_color=PANEL_2, button_color=PANEL_3, button_hover_color=BORDER, text_color=TEXT)
        self.formula_mode.pack(fill="x", pady=(4, 0))
        self.restore_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(options, text="Restore hardcoded formula cells", variable=self.restore_var, font=self.f_small, checkbox_width=16, checkbox_height=16, fg_color=ACCENT, hover_color=ACCENT_2, text_color=MUTED).pack(anchor="w", pady=(6, 0))
        self.client_ready_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(options, text="Omit audit tabs (client-ready file)", variable=self.client_ready_var, font=self.f_small, checkbox_width=16, checkbox_height=16, fg_color=ACCENT, hover_color=ACCENT_2, text_color=MUTED).pack(anchor="w", pady=(6, 0))
        self.unpivot_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(options, text="Add unpivoted normalized view", variable=self.unpivot_var, font=self.f_small, checkbox_width=16, checkbox_height=16, fg_color=ACCENT, hover_color=ACCENT_2, text_color=MUTED).pack(anchor="w", pady=(6, 0))

    def _build_chat_page(self):
        page = self.chat_page
        ctk.CTkLabel(page, text="ASK GRIDSMITH", font=self.f_h1, text_color=TEXT).pack(anchor="w", padx=14, pady=(4, 0))
        ctk.CTkLabel(page, text="Optional AI. Your data stays on this PC unless you send it to your own provider.", font=self.f_tiny, text_color=MUTED, wraplength=310, justify="left").pack(anchor="w", padx=14, pady=(0, 6))
        ctx_card = ctk.CTkFrame(page, fg_color=PANEL_2, corner_radius=10, border_width=1, border_color=BORDER)
        ctx_card.pack(fill="x", padx=10, pady=(0, 6))
        ctx_head = ctk.CTkFrame(ctx_card, fg_color="transparent")
        ctx_head.pack(fill="x", padx=9, pady=(7, 0))
        self.chat_ctx_dot = ctk.CTkLabel(ctx_head, text="●", font=self.f_tiny, text_color=AMBER, width=12)
        self.chat_ctx_dot.pack(side="left")
        self.chat_ctx_title = ctk.CTkLabel(ctx_head, text="NO WORKBOOK ATTACHED", font=self.f_tiny, text_color=TEXT, anchor="w")
        self.chat_ctx_title.pack(side="left", fill="x", expand=True, padx=(3, 4))
        self.chat_ctx_btn = ctk.CTkButton(ctx_head, text="VIEW", width=50, height=22, font=self.f_tiny, fg_color=PANEL_3, hover_color=BORDER, text_color=ACCENT, border_width=1, border_color=BORDER, command=self._show_ai_context)
        self.chat_ctx_btn.pack(side="right")
        self.chat_ctx_detail = ctk.CTkLabel(ctx_card, text="Load an .xlsx file to give the assistant full context.", font=self.f_tiny, text_color=MUTED, anchor="w", wraplength=275, justify="left")
        self.chat_ctx_detail.pack(fill="x", padx=10, pady=(1, 7))
        self.chat_log = ctk.CTkTextbox(page, height=160, font=self.f_small, fg_color=PANEL_2, text_color=TEXT, border_width=1, border_color=BORDER, wrap="word")
        self.chat_log.pack(fill="x", padx=10, pady=(0, 6))
        self.chat_log.configure(state="disabled")
        quick = ctk.CTkFrame(page, fg_color="transparent")
        quick.pack(fill="x", padx=10)
        for label, prompt in (("Summarize", "Summarize the current workbook and its main data-quality risks."), ("Fix order", "Give me the safest fix order for this workbook.")):
            ctk.CTkButton(quick, text=label, height=26, font=self.f_tiny, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, command=lambda p=prompt: self._chat_quick(p)).pack(side="left", expand=True, fill="x", padx=(0, 4))
        tools = ctk.CTkFrame(page, fg_color="transparent")
        tools.pack(fill="x", padx=10, pady=(0, 4))
        self.ai_tool_menu = ctk.CTkOptionMenu(tools, values=["AI TOOLS", "Briefing", "Semantic mapping", "Formula", "AI clean-up", "New worksheet", "Bug review"], width=150, height=27, font=self.f_tiny, dropdown_font=self.f_tiny, fg_color=PANEL_3, button_color=BORDER, button_hover_color=BORDER, text_color=TEXT, command=self._run_ai_tool)
        self.ai_tool_menu.pack(side="left")
        self.ai_column_menu = ctk.CTkOptionMenu(tools, values=["No category column"], width=150, height=27, font=self.f_tiny, dropdown_font=self.f_tiny, fg_color=PANEL_2, button_color=PANEL_3, button_hover_color=BORDER, text_color=MUTED)
        self.ai_column_menu.pack(side="right", padx=(4, 0))
        self.chat_entry = ctk.CTkTextbox(page, height=54, font=self.f_small, fg_color=PANEL_2, text_color=TEXT, border_width=1, border_color=BORDER, wrap="word")
        self.chat_entry.pack(fill="x", padx=10, pady=(6, 4))
        send_row = ctk.CTkFrame(page, fg_color="transparent")
        send_row.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkButton(send_row, text="AI SETUP", width=88, height=30, font=self.f_small, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, command=self._open_ai_dialog).pack(side="left")
        self.chat_send_btn = ctk.CTkButton(send_row, text="SEND", height=30, font=ctk.CTkFont(size=11, weight="bold"), fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, command=self._chat_send)
        self.chat_send_btn.pack(side="right", fill="x", expand=True, padx=(6, 0))
        self.ai_chat_status = ctk.CTkLabel(page, text="AI is off. Connect a provider to chat.", font=self.f_tiny, text_color=MUTED, anchor="w", wraplength=310, justify="left")
        self.ai_chat_status.pack(fill="x", padx=12, pady=(0, 6))
        self.ai_status = self.ai_chat_status
        self.chat_entry.bind("<Control-Return>", lambda _e: self._chat_send())
        self._chat_append("Gridsmith", "I can explain the audit, suggest a safe fix order, draft formulas, or answer questions about this workbook. Connect your own provider in AI SETUP when you are ready.")

    def _show_sidebar(self, mode: str):
        if mode == "ASK AI":
            self.clean_page.pack_forget()
            self.chat_page.pack(fill="both", expand=True)
            self._refresh_ai_context_badge()
            self._refresh_chat_status()
        else:
            self.chat_page.pack_forget()
            self.clean_page.pack(fill="both", expand=True)

    def _chat_append(self, who: str, text: str):
        self.chat_log.configure(state="normal")
        self.chat_log.insert("end", f"{who}\n{text}\n\n")
        self.chat_log.see("end")
        self.chat_log.configure(state="disabled")

    def _refresh_chat_status(self):
        ready = self._ai_config_ready()
        verified = getattr(self, "_ai_connection_ok", None) is True
        failed = getattr(self, "_ai_connection_ok", None) is False
        if not ready:
            text, color = "AI is off. Open AI SETUP, paste one key, and press Save & Test.", MUTED
        elif failed:
            text, color = "Last connection test failed. Check AI SETUP before asking.", AMBER
        elif verified:
            text, color = "AI connected. Ask anything about this workbook.", GREEN
        else:
            text, color = "AI ready (saved key, not tested yet). Ask a question or run Save & Test.", MUTED
        self.ai_chat_status.configure(text=text, text_color=color)

    def _chat_quick(self, prompt: str):
        self.chat_entry.delete("1.0", "end")
        self.chat_entry.insert("1.0", prompt)
        self._chat_send()

    def _current_workbook_snapshot(self) -> dict:
        return build_workbook_snapshot(
            self.path,
            self.sheet_names,
            self._selected_sheets(),
            self.analysis,
            self.clean_report,
            self.formula_report,
            self.current_outcome,
            self.workbook_meta,
        )

    def _refresh_ai_context_badge(self):
        if not hasattr(self, "chat_ctx_title"):
            return
        try:
            snapshot = self._current_workbook_snapshot()
            title, detail = context_headline(snapshot)
            attached = bool(snapshot.get("attached"))
            self.chat_ctx_title.configure(text=title)
            self.chat_ctx_detail.configure(text=detail)
            self.chat_ctx_dot.configure(text_color=GREEN if attached else AMBER)
            self.chat_ctx_btn.configure(state="normal" if attached else "disabled")
            self._chat_context_snapshot = snapshot
        except Exception:
            pass

    def _chat_context(self) -> str:
        return render_workbook_context(self._current_workbook_snapshot())

    def _show_ai_context(self):
        snapshot = self._current_workbook_snapshot()
        if not snapshot.get("attached"):
            messagebox.showinfo("AI workbook context", "Load an .xlsx workbook first. The assistant automatically receives the live workbook snapshot.")
            return
        if getattr(self, "_ctx_win", None) is not None and self._ctx_win.winfo_exists():
            self._ctx_win.lift()
            self._ctx_win.focus()
            return
        win = ctk.CTkToplevel(self)
        self._ctx_win = win
        win.title("AI Workbook Context")
        win.geometry("780x640")
        win.minsize(640, 480)
        win.configure(fg_color=BG)
        win.transient(self)
        head = ctk.CTkFrame(win, fg_color="transparent")
        head.pack(fill="x", padx=20, pady=(16, 2))
        ctk.CTkLabel(head, text="AI WORKBOOK CONTEXT", font=self.f_h1, text_color=TEXT).pack(side="left")
        ctk.CTkLabel(win, text="This is the exact trusted snapshot attached to every ASK AI request. It updates after every clean and sheet switch.", font=self.f_small, text_color=MUTED, wraplength=720, justify="left").pack(anchor="w", padx=20, pady=(0, 8))
        box = ctk.CTkTextbox(win, font=("Consolas", 10), fg_color=PANEL_2, text_color=TEXT, border_width=1, border_color=BORDER, wrap="word")
        box.pack(fill="both", expand=True, padx=20, pady=(0, 8))
        box.insert("1.0", render_workbook_context(snapshot))
        box.configure(state="disabled")
        actions = ctk.CTkFrame(win, fg_color="transparent")
        actions.pack(fill="x", padx=20, pady=(0, 14))
        def copy_context():
            self.clipboard_clear()
            self.clipboard_append(render_workbook_context(snapshot))
            self._ai_report("Workbook context copied to clipboard.", GREEN)
        ctk.CTkButton(actions, text="COPY CONTEXT", width=130, height=32, font=self.f_small, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, command=copy_context).pack(side="left")
        ctk.CTkButton(actions, text="CLOSE", width=90, height=32, font=self.f_small, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, command=win.destroy).pack(side="right")
        win.grab_set()

    def _chat_send(self):
        text = self.chat_entry.get("1.0", "end").strip()
        if not text:
            return
        if not self._ai_config_ready():
            self.ai_chat_status.configure(text="Connect a provider first: AI SETUP, paste key, Save & Test.", text_color=AMBER)
            self._open_ai_dialog()
            return
        if getattr(self, "_chat_busy", False):
            return
        self._chat_busy = True
        self.chat_send_btn.configure(state="disabled", text="THINKING...")
        self.chat_entry.delete("1.0", "end")
        self._chat_append("You", text)
        self.chat_messages.append({"role": "user", "content": text})
        if len(self.chat_messages) > 200:
            del self.chat_messages[:-200]
        history = list(self.chat_messages[-12:])
        context = self._chat_context()
        def work():
            try:
                reply = self.ai.chat_reply(history, context)
                self._ui_queue.put(("ai_chat", reply))
            except Exception as exc:
                self._ui_queue.put(("ai_chat_fail", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _chat_done(self, text):
        self._chat_busy = False
        self.chat_send_btn.configure(state="normal", text="SEND")
        reply = str(text).strip() or "The model returned an empty reply."
        self.chat_messages.append({"role": "assistant", "content": reply})
        if len(self.chat_messages) > 200:
            del self.chat_messages[:-200]
        self._chat_append("Gridsmith", reply)
        self.ai_chat_status.configure(text="Connected.", text_color=GREEN)

    def _chat_fail(self, message):
        self._chat_busy = False
        self.chat_send_btn.configure(state="normal", text="SEND")
        self.ai_chat_status.configure(text=str(message)[:220], text_color=RED)
        self._chat_append("Gridsmith", f"Request failed: {message}")

    def _build_primary_bar(self):
        bar = ctk.CTkFrame(self.main, height=58, corner_radius=10, fg_color=PANEL_2, border_width=1, border_color=BORDER)
        bar.pack(fill="x", padx=10, pady=(10, 0))
        bar.pack_propagate(False)
        left = ctk.CTkFrame(bar, fg_color="transparent")
        left.pack(side="left", fill="both", expand=True, padx=14)
        self.primary_title = ctk.CTkLabel(left, text="READY TO CLEAN", font=self.f_h2, text_color=TEXT)
        self.primary_title.pack(anchor="w", pady=(9, 0))
        self.primary_hint = ctk.CTkLabel(left, text="Load a workbook, then run the offline cleaner.", font=self.f_tiny, text_color=MUTED)
        self.primary_hint.pack(anchor="w")
        right = ctk.CTkFrame(bar, fg_color="transparent")
        right.pack(side="right", padx=10, pady=10)
        self.run_btn_top = ctk.CTkButton(right, text="RUN DEEP CLEAN", width=190, height=38, corner_radius=9, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=ctk.CTkFont(size=12, weight="bold"), command=self._run_clean)
        self.run_btn_top.pack(side="right", padx=(8, 0))
        self.export_btn_top = ctk.CTkButton(right, text="EXPORT", width=96, height=38, corner_radius=9, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, font=self.f_small, command=self._export, state="disabled")
        self.export_btn_top.pack(side="right")

    def _build_tabs(self):
        self.tabs = ctk.CTkTabview(self.main, corner_radius=10, fg_color=PANEL, segmented_button_fg_color=PANEL_2, segmented_button_selected_color=ACCENT, segmented_button_selected_hover_color=ACCENT_2, segmented_button_unselected_color=PANEL_2, text_color=TEXT, command=self._on_tab)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=10)
        self.tab_diff = self.tabs.add("Diff Grid")
        self.tab_formula = self.tabs.add("Formula Audit")
        self.tab_charts = self.tabs.add("Charts & Insights")
        self.tab_upgrade = self.tabs.add("One-Click Upgrades")
        self._build_diff_tab()
        self._build_formula_tab()
        self._build_charts_tab()
        self._build_upgrade_tab()
        self.tabs.set("Diff Grid")
        self._refresh_ai_columns()

    def _build_diff_tab(self):
        wrap = ctk.CTkFrame(self.tab_diff, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=4, pady=4)
        cards = ctk.CTkFrame(wrap, fg_color="transparent")
        cards.pack(fill="x", pady=(0, 8))
        self.card_before = self._metric_card(cards, "HEALTH BEFORE", "--", RED)
        self.card_before.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.card_after = self._metric_card(cards, "HEALTH AFTER", "--", GREEN)
        self.card_after.pack(side="left", fill="x", expand=True, padx=6)
        self.card_rows = self._metric_card(cards, "CLEAN ROWS", "--", ACCENT)
        self.card_rows.pack(side="left", fill="x", expand=True, padx=6)
        self.card_changes = self._metric_card(cards, "CELLS FIXED", "--", BLUE)
        self.card_changes.pack(side="left", fill="x", expand=True, padx=6)
        self.card_outliers = self._metric_card(cards, "OUTLIER FLAGS", "--", AMBER)
        self.card_outliers.pack(side="left", fill="x", expand=True, padx=(6, 0))
        toolbar = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8, height=38)
        toolbar.pack(fill="x", pady=(0, 6))
        self.grid_title = ctk.CTkLabel(toolbar, text="No sheet loaded", font=self.f_h2, text_color=TEXT)
        self.grid_title.pack(side="left", padx=12, pady=7)
        self.outcome_menu = ctk.CTkOptionMenu(toolbar, values=["No sheets"], width=150, height=26, font=self.f_tiny, dropdown_font=self.f_tiny, fg_color=PANEL_3, button_color=PANEL_3, button_hover_color=BORDER, text_color=TEXT, command=self._select_outcome)
        self.outcome_menu.pack(side="left", padx=8)
        self.diff_toggle = ctk.CTkSegmentedButton(toolbar, values=["Cleaned", "Original"], command=self._on_diff_mode, height=26, font=self.f_tiny, selected_color=ACCENT, selected_hover_color=ACCENT_2, unselected_color=PANEL_3, fg_color=PANEL_3, text_color=TEXT)
        self.diff_toggle.pack(side="right", padx=8, pady=6)
        self.diff_toggle.set("Cleaned")
        self.diff_legend = ctk.CTkLabel(toolbar, text="amber = flagged   |   teal = edited", font=self.f_tiny, text_color=MUTED)
        self.diff_legend.pack(side="right", padx=8)
        tree_frame = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8)
        tree_frame.pack(fill="both", expand=True)
        self.diff_tree = ttk.Treeview(tree_frame, show="headings", style="Gridsmith.Treeview")
        self.diff_tree.pack(side="left", fill="both", expand=True)
        yscroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.diff_tree.yview)
        yscroll.pack(side="right", fill="y")
        xscroll = ttk.Scrollbar(wrap, orient="horizontal", command=self.diff_tree.xview)
        xscroll.pack(fill="x")
        self.diff_tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.diff_tree.tag_configure("changed", background="#102A2A")
        self.diff_tree.tag_configure("outlier", background="#2E2411")
        self.diff_tree.tag_configure("both", background="#23301A")

    def _metric_card(self, parent, label, value, color):
        card = ctk.CTkFrame(parent, fg_color=PANEL_2, corner_radius=9, border_width=1, border_color=BORDER)
        ctk.CTkLabel(card, text=label, font=self.f_tiny, text_color=MUTED).pack(anchor="w", padx=12, pady=(9, 0))
        metric = ctk.CTkLabel(card, text=value, font=self.f_metric_sm, text_color=color)
        metric.pack(anchor="w", padx=12, pady=(0, 8))
        card.metric = metric
        return card

    def _build_formula_tab(self):
        wrap = ctk.CTkFrame(self.tab_formula, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=4, pady=4)
        head = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8)
        head.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(head, text="FORMULA DOCTOR", font=self.f_h2, text_color=TEXT).pack(side="left", padx=12, pady=9)
        self.formula_summary = ctk.CTkLabel(head, text="No formula audit yet", font=self.f_small, text_color=MUTED)
        self.formula_summary.pack(side="left", padx=10)
        self.formula_filter = ctk.CTkOptionMenu(head, values=["All issues", "Only problems", "Repaired only"], height=28, width=150, font=self.f_small, dropdown_font=self.f_small, fg_color=PANEL_3, button_color=PANEL_3, button_hover_color=BORDER, text_color=TEXT, command=lambda _v: self._render_formula_table())
        self.formula_filter.pack(side="right", padx=10, pady=7)
        tree_frame = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8)
        tree_frame.pack(fill="both", expand=True)
        columns = ("sheet", "cell", "status", "severity", "issue", "original", "repaired")
        self.formula_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", style="Gridsmith.Treeview")
        widths = {"sheet": 100, "cell": 65, "status": 90, "severity": 70, "issue": 260, "original": 320, "repaired": 360}
        labels = {"sheet": "Sheet", "cell": "Cell", "status": "Status", "severity": "Severity", "issue": "Issue", "original": "Original", "repaired": "Repaired"}
        for col in columns:
            self.formula_tree.heading(col, text=labels[col])
            self.formula_tree.column(col, width=widths[col], anchor="w", stretch=True)
        self.formula_tree.tag_configure("error", background="#2E1520")
        self.formula_tree.tag_configure("warning", background="#2E2411")
        self.formula_tree.tag_configure("ok", background="#0F1A26")
        self.formula_tree.pack(side="left", fill="both", expand=True)
        yscroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.formula_tree.yview)
        yscroll.pack(side="right", fill="y")
        self.formula_tree.configure(yscrollcommand=yscroll.set)

    def _build_charts_tab(self):
        wrap = ctk.CTkFrame(self.tab_charts, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=4, pady=4)
        head = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8)
        head.pack(fill="x", pady=(0, 8))
        self.insight_health = ctk.CTkLabel(head, text="Health  --", font=self.f_h2, text_color=ACCENT)
        self.insight_health.pack(side="left", padx=12, pady=9)
        self.insight_rows = ctk.CTkLabel(head, text="Rows  --", font=self.f_small, text_color=MUTED)
        self.insight_rows.pack(side="left", padx=12)
        self.insight_grade = ctk.CTkLabel(head, text="", font=self.f_small, text_color=GREEN)
        self.insight_grade.pack(side="right", padx=12)
        body = ctk.CTkFrame(wrap, fg_color="transparent")
        body.pack(fill="both", expand=True)
        self.chart_host = ctk.CTkFrame(body, fg_color=PANEL_2, corner_radius=8)
        self.chart_host.pack(side="left", fill="both", expand=True, padx=(0, 6))
        self.chart_placeholder = ctk.CTkLabel(self.chart_host, text="Run a clean to generate charts", font=self.f_body, text_color=MUTED)
        self.chart_placeholder.pack(expand=True)
        side = ctk.CTkFrame(body, width=350, fg_color=PANEL_2, corner_radius=8)
        side.pack(side="right", fill="y", padx=(6, 0))
        side.pack_propagate(False)
        ctk.CTkLabel(side, text="EXECUTIVE READOUT", font=self.f_tiny, text_color=ACCENT).pack(anchor="w", padx=14, pady=(12, 4))
        self.insights = ctk.CTkTextbox(side, fg_color=PANEL_2, text_color=TEXT, font=self.f_body, wrap="word", border_width=0)
        self.insights.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.insights.insert("1.0", "Load a workbook and run Deep Clean.\n\nThe offline analyzer will report:\n- Data Health Score before/after\n- Missing cells and duplicates\n- Outliers by method\n- Formula repairs\n- Prioritized review actions")
        self.insights.configure(state="disabled")

    def _build_upgrade_tab(self):
        wrap = ctk.CTkFrame(self.tab_upgrade, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=4, pady=4)
        hero = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=10, border_width=1, border_color=BORDER)
        hero.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(hero, text="TURN CLEAN DATA INTO DECISIONS", font=self.f_h1, text_color=TEXT).pack(anchor="w", padx=18, pady=(16, 2))
        ctk.CTkLabel(hero, text="Each upgrade is deterministic and reversible by re-running the clean. No formulas are flattened unless you choose to flatten.", font=self.f_small, text_color=MUTED).pack(anchor="w", padx=18, pady=(0, 14))
        grid = ctk.CTkFrame(wrap, fg_color="transparent")
        grid.pack(fill="both", expand=True)
        self.upgrade_buttons = {}
        cards = [
            ("names", "Split Full Name", "Create First Name and Last Name columns while keeping the original."),
            ("address", "Split Address", "Extract Address Line, City, State, and Postal Code from one text field."),
            ("summary", "Live Summary Row", "Inject =SUM() totals at the bottom of every numeric column."),
            ("pivot", "Pivot Summary Tabs", "Build grouped summary tabs by low-cardinality dimensions."),
        ]
        for idx, (key, title, description) in enumerate(cards):
            card = ctk.CTkFrame(grid, fg_color=PANEL_2, corner_radius=10, border_width=1, border_color=BORDER)
            card.grid(row=idx // 2, column=idx % 2, padx=(0, 8) if idx % 2 == 0 else (8, 0), pady=8, sticky="nsew")
            ctk.CTkLabel(card, text=title, font=self.f_h2, text_color=TEXT).pack(anchor="w", padx=16, pady=(14, 3))
            ctk.CTkLabel(card, text=description, font=self.f_small, text_color=MUTED, wraplength=360, justify="left").pack(anchor="w", padx=16)
            btn = ctk.CTkButton(card, text="Apply", width=110, height=32, fg_color=PANEL_3, hover_color=BORDER, border_width=1, border_color=BORDER, text_color=TEXT, font=self.f_small, command=lambda k=key: self._apply_upgrade(k), state="disabled")
            btn.pack(anchor="w", padx=16, pady=(12, 14))
            self.upgrade_buttons[key] = btn
        grid.grid_columnconfigure(0, weight=1)
        grid.grid_columnconfigure(1, weight=1)
        grid.grid_rowconfigure(0, weight=1)
        grid.grid_rowconfigure(1, weight=1)
        footer = ctk.CTkFrame(wrap, fg_color=PANEL_2, corner_radius=8)
        footer.pack(fill="x", pady=(8, 0))
        self.apply_all_btn = ctk.CTkButton(footer, text="APPLY ALL SAFE UPGRADES", height=38, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=ctk.CTkFont(size=12, weight="bold"), command=self._apply_all_upgrades, state="disabled")
        self.apply_all_btn.pack(side="left", padx=12, pady=10)
        self.upgrade_note = ctk.CTkLabel(footer, text="Upgrades run on the cleaned sheet.", font=self.f_tiny, text_color=MUTED)
        self.upgrade_note.pack(side="left", padx=10)
        self.advanced_note = ctk.CTkLabel(footer, text="Zones  --  |  locale  --  |  entities  --  |  forensics  --", font=self.f_tiny, text_color=MUTED)
        self.advanced_note.pack(side="right", padx=10)

    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, height=28, fg_color=PANEL, corner_radius=0)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        self.status_left = ctk.CTkLabel(bar, text="Ready  |  Offline mode  |  Zero API keys required", font=self.f_tiny, text_color=MUTED)
        self.status_left.pack(side="left", padx=16)
        self.status_right = ctk.CTkLabel(bar, text="NO TELEMETRY", font=self.f_tiny, text_color=ACCENT)
        self.status_right.pack(side="right", padx=16)

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._ui_queue.get_nowait()
                if kind == "loaded":
                    self._workbook_loaded(*payload)
                elif kind == "demo_ready":
                    self._set_busy(False)
                    self.status_left.configure(text=f"Demo generated: {payload.name}")
                    self._load_workbook_async(Path(payload))
                elif kind == "progress":
                    pct, message = payload
                    self.progress.set(max(0.0, min(1.0, float(pct) / 100.0)))
                    self.progress_label.configure(text=str(message))
                elif kind == "done":
                    self._results_ready(*payload)
                elif kind == "exported":
                    target = Path(payload)
                    self._set_busy(False)
                    self.progress.set(1.0)
                    self.progress_label.configure(text="Export complete")
                    self.status_left.configure(text=f"Exported {target.name}")
                    if messagebox.askyesno("Export complete", f"Saved:\n{target}\n\nOpen it in Excel now?"):
                        try:
                            os.startfile(target)
                        except Exception:
                            pass
                elif kind == "ai_test":
                    self._ai_done(("test", payload))
                elif kind == "ai_setup_test":
                    self._ai_setup_test_done(payload)
                elif kind == "ai_briefing":
                    self._ai_done(("briefing", payload))
                elif kind == "ai_mapping":
                    self._ai_done(("mapping", payload))
                elif kind == "ai_formula":
                    self._ai_done(("formula", payload))
                elif kind == "ai_cleanup":
                    self._ai_done(("cleanup", payload))
                elif kind == "ai_scratch":
                    self._ai_done(("scratch", payload))
                elif kind == "ai_bugs":
                    self._ai_done(("bugs", payload))
                elif kind == "ai_chat":
                    self._chat_done(payload)
                elif kind == "ai_chat_fail":
                    self._chat_fail(payload)
                elif kind == "ai_fail":
                    self._set_busy(False)
                    self._ai_report(str(payload))
                elif kind == "error":
                    self._set_busy(False)
                    self.progress_label.configure(text="Something went wrong. See the dialog.")
                    messagebox.showerror("Gridsmith Studio", str(payload))
        except queue.Empty:
            pass
        self.after(120, self._poll_queue)

    def _set_busy(self, busy: bool, message: str = ""):
        self._busy = busy
        self.run_btn.configure(state="disabled" if busy else "normal", text="WORKING..." if busy else "RUN DEEP CLEAN")
        self.run_btn_top.configure(state="disabled" if busy else "normal", text="WORKING..." if busy else "RUN DEEP CLEAN")
        if busy:
            self.status_left.configure(text=message or "Working...")

    def _ai_report(self, message: str, color: str = RED):
        """AI feedback that never crashes if the question is closed."""
        try:
            self.ai_status.configure(text=str(message)[:220], text_color=color, wraplength=420)
        except Exception:
            pass
        try:
            self._ai_set_test_button("normal")
        except Exception:
            pass

    def _ai_set_test_button(self, state: str, text: str | None = None):
        try:
            self.ai_test.configure(state=state)
            if text:
                self.ai_test.configure(text=text)
        except Exception:
            pass

    def _set_export_enabled(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        for button in (self.export_btn, self.export_btn_top):
            try:
                button.configure(state=state)
            except Exception:
                pass

    def _reset_results_ui(self):
        self.card_before.metric.configure(text="--")
        self.card_after.metric.configure(text="--")
        self.card_rows.metric.configure(text="--")
        self.card_changes.metric.configure(text="--")
        self.card_outliers.metric.configure(text="--")
        self.grid_title.configure(text="Run Deep Clean to compare before and after")
        self.formula_summary.configure(text="No formula audit yet")
        self.insight_health.configure(text="Health  --")
        self.insight_rows.configure(text="Rows  --")
        self.insight_grade.configure(text="")
        for tree in (self.diff_tree, self.formula_tree):
            tree.delete(*tree.get_children())
        self._set_export_enabled(False)
        if hasattr(self, "advanced_note"):
            self.advanced_note.configure(text="Zones  --  |  locale  --  |  entities  --  |  forensics  --")
        self._refresh_ai_context_badge()
        self.apply_all_btn.configure(state="disabled")
        for btn in self.upgrade_buttons.values():
            btn.configure(state="disabled")

    def _results_ready(self, formula_report, clean_report, analysis, advanced=None):
        self.formula_report = formula_report
        self.clean_report = clean_report
        self.analysis = analysis
        self.advanced_report = advanced
        self.progress.set(1.0)
        self.progress_label.configure(text=f"Done in {clean_report.elapsed:.1f}s. Export when ready.")
        self._set_busy(False)
        self.status_left.configure(text=f"Clean complete  |  {analysis.rows:,} rows  |  health {analysis.health_before:.1f}% -> {analysis.health_after:.1f}%")
        self.primary_title.configure(text="CLEAN COMPLETE")
        self._refresh_ai_context_badge()
        self.primary_hint.configure(text=f"{analysis.changed_cells:,} cells fixed  |  health {analysis.health_before:.1f}% -> {analysis.health_after:.1f}%  |  export when ready.")
        self.card_before.metric.configure(text=f"{analysis.health_before:.1f}%")
        self.card_after.metric.configure(text=f"{analysis.health_after:.1f}%")
        self.card_rows.metric.configure(text=f"{analysis.rows:,}")
        self.card_changes.metric.configure(text=f"{analysis.changed_cells:,}")
        self.card_outliers.metric.configure(text=f"{analysis.outliers:,}")
        names = [o.name for o in clean_report.outcomes]
        self.outcome_menu.configure(values=names or ["No sheets"])
        if names:
            self.outcome_menu.set(names[0])
            self.outcome_menu.configure(state="normal")
            self.current_outcome = clean_report.outcomes[0]
        self._set_export_enabled(True)
        for btn in self.upgrade_buttons.values():
            btn.configure(state="normal")
        self.apply_all_btn.configure(state="normal")
        self._upgrade_note()
        if advanced is not None:
            summary = advanced.summary()
            self.advanced_note.configure(text=f"Zones  {summary.get('zones', 0)}  |  locale  {summary.get('ambiguous_dates', 0)} ambiguous  |  entities  {summary.get('entity_groups', 0)} ({summary.get('entity_conflicts', 0)} conflicts)  |  forensics  {summary.get('forensics', 0)}")
        else:
            self.advanced_note.configure(text="Zones  --  |  locale  --  |  entities  --  |  forensics  --")
        self._render_formula_table()
        self._render_diff()
        self._render_charts()
        self._render_insights()
        self.tabs.set("Diff Grid")

    def _select_outcome(self, name: str):
        if not self.clean_report:
            return
        outcome = self.clean_report.by_name(name)
        if outcome is None:
            return
        self.current_outcome = outcome
        self._render_diff()
        self._render_charts()

        self._refresh_ai_context_badge()

    def _on_diff_mode(self, mode: str):
        self._diff_mode = mode
        self._render_diff()

    def _render_diff(self):
        tree = self.diff_tree
        tree.delete(*tree.get_children())
        outcome = self.current_outcome
        if outcome is None:
            return
        show = self._diff_mode == "Original"
        df = outcome.before_df if show else outcome.display_df
        if df is None:
            df = outcome.after_df
        # A preview pane never needs the whole sheet; rendering 100k+ Tk rows freezes the app.
        max_rows = self._preview_rows
        columns = [str(c) for c in df.columns]
        tree.configure(columns=[f"c{i}" for i in range(len(columns))])
        for i, name in enumerate(columns):
            tree.heading(f"c{i}", text=name)
            tree.column(f"c{i}", width=max(110, min(260, len(name) * 9 + 40)), anchor="w", stretch=False)
        changed_cells = {(int(a.row), int(a.column)) for a in outcome.audits if isinstance(a.row, int) and isinstance(a.column, int)}
        outlier_cells = {(int(o.row), int(o.column)) for o in outcome.outliers}
        total_rows = int(df.shape[0])
        rows = []
        index = []
        for idx, row in df.head(max_rows).iterrows():
            values = []
            tags = set()
            for pos, value in enumerate(row, start=1):
                text = "" if value is None else str(value)
                if len(text) > 120:
                    text = text[:117] + "..."
                values.append(text)
                if not show and isinstance(idx, int):
                    if (idx, pos) in outlier_cells:
                        tags.add("outlier")
                    if (idx, pos) in changed_cells:
                        tags.add("changed")
            if len(tags) > 1:
                tags = {"both"}
            rows.append(values)
            index.append(tuple(sorted(tags)))
        for values, tags in zip(rows, index):
            tree.insert("", "end", values=values, tags=tags)
        label = "Original" if show else "Cleaned"
        extra = "" if total_rows <= max_rows else f" (showing first {max_rows:,} of {total_rows:,} rows)"
        self.grid_title.configure(text=f"{outcome.name} | {label} | {df.shape[1]} cols{extra}")

    def _render_formula_table(self):
        self.formula_tree.delete(*self.formula_tree.get_children())
        if self.formula_report is None:
            return
        mode = self.formula_filter.get()
        shown = 0
        for rec in self.formula_report.records:
            has_issue = bool(rec.issues)
            if mode == "Only problems" and not has_issue:
                continue
            if mode == "Repaired only" and not rec.applied:
                continue
            tag = "error" if has_issue and rec.severity in ("high", "error") else ("warning" if has_issue else "ok")
            self.formula_tree.insert("", "end", values=(rec.sheet, rec.cell, rec.status, rec.severity, rec.issue_text(), rec.preview, rec.repaired_preview), tags=(tag,))
            shown += 1
            if shown >= 1500:
                break
        for hard in self.formula_report.hardcoded:
            if mode == "Repaired only" and not hard.applied:
                continue
            self.formula_tree.insert("", "end", values=(hard.sheet, hard.cell, "Hardcoded", "warning", "Hardcoded value in formula column", hard.value, hard.suggested_formula), tags=("warning",))
            shown += 1
        s = self.formula_report.summary()
        self.formula_summary.configure(text=f"{s['formulas_found']} formulas  |  {s['broken']} broken  |  {s['repaired']} repaired  |  {s['range_expansions']} ranges expanded  |  {s['hardcoded']} hardcoded")


    def _browse(self):
        path = filedialog.askopenfilename(title="Open workbook", filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if path:
            self._load_workbook_async(Path(path))

    def _on_drop(self, event):
        try:
            paths = self.tk.splitlist(event.data)
        except Exception:
            paths = [event.data]
        for raw in paths:
            path = Path(str(raw).strip("{}"))
            if path.suffix.lower() in (".xlsx", ".xlsm"):
                self._load_workbook_async(path)
                return
        messagebox.showwarning("Unsupported file", "Drop an .xlsx or .xlsm workbook. Legacy .xls files should be resaved as .xlsx.")

    def _load_workbook_async(self, path: Path):
        if self._busy:
            return
        self._set_busy(True, "Opening workbook...")
        def work():
            try:
                _check_workbook_memory(path)
                wb = load_workbook(path, read_only=True)
                names = list(wb.sheetnames)
                meta = []
                for ws in wb.worksheets:
                 visible = getattr(ws, "sheet_state", "visible") == "visible"
                 empty = True
                 preview: list[list[str]] = []
                 max_row = int(getattr(ws, "max_row", 1) or 1)
                 max_col = int(getattr(ws, "max_column", 1) or 1)
                 for row in ws.iter_rows(min_row=1, max_row=min(max_row, 8), max_col=min(max_col, 40), values_only=True):
                  if any(v is not None and str(v).strip() != "" for v in row):
                   empty = False
                   if len(preview) < 3:
                    preview.append(["" if v is None else str(v)[:60] for v in row])
                 meta.append({"name": ws.title, "visible": visible, "empty": empty, "rows": max_row, "cols": max_col, "preview": preview})
                wb.close()
                self._ui_queue.put(("loaded", (path, names, meta)))
            except Exception as exc:
                self._ui_queue.put(("error", f"Could not open workbook:\n{exc}"))
        threading.Thread(target=work, daemon=True).start()

    def _workbook_loaded(self, path: Path, names: list[str], meta: list[dict] | None = None):
        self.path = path
        self.sheet_names = names
        self.workbook_meta = list(meta or [])
        self.formula_report = None
        self.clean_report = None
        self.analysis = None
        self.advanced_report = None
        self.current_outcome = None
        for child in self.sheet_scroll.winfo_children():
            child.destroy()
        self.sheet_vars = {}
        flags = {m.get("name"): m for m in (meta or [])}
        selected = 0
        for name in names:
         info = flags.get(name, {})
         visible = bool(info.get("visible", True))
         empty = bool(info.get("empty", False))
         default_on = visible and not empty
         var = ctk.BooleanVar(value=default_on)
         label = name if visible else f"{name}  (hidden)"
         if empty and visible:
          label = f"{name}  (empty)"
         cb = ctk.CTkCheckBox(self.sheet_scroll, text=label, variable=var, font=self.f_small, width=16, checkbox_width=16, checkbox_height=16, fg_color=ACCENT, hover_color=ACCENT_2, text_color=TEXT, command=self._update_sheet_count)
         cb.pack(anchor="w", padx=10, pady=5)
         self.sheet_vars[name] = var
         selected += int(default_on)
        if selected == len(names):
         self.all_switch.select()
        else:
         self.all_switch.deselect()
        self.sheet_count.configure(text=f"{selected}/{len(names)} selected")
        self.file_label.configure(text=path.name)
        self.drop_sub.configure(text=str(path.parent)[:44])
        self.status_left.configure(text=f"Loaded {path.name}  |  {len(names)} sheet(s)  |  offline")
        self.progress_label.configure(text="Workbook ready. Choose options, then run Deep Clean.")
        self.primary_title.configure(text="WORKBOOK READY")
        self.primary_hint.configure(text=f"{path.name}  |  choose sheets and intensity, then run.")
        self._reset_results_ui()
        self._set_busy(False)

    def _toggle_all(self):
        enabled = bool(self.all_switch.get())
        for var in self.sheet_vars.values():
            var.set(enabled)
        self._update_sheet_count()

    def _update_sheet_count(self):
        total = len(self.sheet_vars)
        selected = len(self._selected_sheets())
        self.sheet_count.configure(text=f"{selected}/{total} selected")

    def _selected_sheets(self) -> list[str]:
        return [name for name, var in self.sheet_vars.items() if bool(var.get())]

    def _generate_demo(self):
        if self._busy:
            return
        self._set_busy(True, "Generating Nightmare Audit Demo...")
        def work():
            try:
                target = APP_DIR / "Nightmare_Audit_Demo.xlsx"
                generate_nightmare_workbook(target)
                self._ui_queue.put(("demo_ready", target))
            except Exception as exc:
                self._ui_queue.put(("error", f"Could not generate demo:\n{exc}"))
        threading.Thread(target=work, daemon=True).start()

    def _run_clean(self):
        if self._busy:
            return
        if not self.path or not self.path.exists():
            messagebox.showinfo("Load a workbook", "Load an .xlsx or .xlsm workbook first, or generate the nightmare demo.")
            return
        selected = self._selected_sheets()
        if not selected:
            messagebox.showinfo("Choose sheets", "Select at least one sheet to clean.")
            return
        self._set_busy(True, "Starting offline engines...")
        self.progress.set(0.02)
        self.progress_label.configure(text="Preparing workbook...")
        flatten = self.formula_mode.get().startswith("Flatten")
        options = CleanOptions.preset(
            self.intensity.get(),
            formula_mode=self.formula_mode.get(),
            repair_formulas=bool(self.formula_var.get()),
            restore_hardcoded=bool(self.restore_var.get()),
            exact_dedupe=True,
            fuzzy_dedupe=True,
            fill_merged_groups=True,
            detect_outliers=True,
            day_first={"Auto (day first)": "auto", "Day first": "DMY", "Month first": "MDY"}[self.date_order.get()],
        )
        f_options = FormulaOptions(
            repair=bool(self.formula_var.get()),
            wrap_errors=bool(self.formula_var.get()),
            expand_ranges=bool(self.formula_var.get()),
            restore_hardcoded=bool(self.restore_var.get()),
            flatten=flatten,
        )
        path = self.path
        def progress(pct, message):
            self._ui_queue.put(("progress", (pct, message)))
        def work():
            try:
                _check_workbook_memory(path)
                wb = load_workbook(path)
                vwb = load_workbook(path, data_only=True)
                doctor = FormulaDoctor(wb, vwb, progress=progress)
                fr = doctor.analyze_all(f_options)
                doctor.apply_repairs(fr, f_options)
                cleaner = DeepCleaner(wb, vwb, options, progress=progress)
                report = cleaner.run(selected)
                analysis = DataAnalyzer().analyze(report, fr)
                progress(90, "Detecting zones, locales, entities and forensic risks...")
                advanced = run_advanced(wb, report, fr, options, unpivot=bool(self.unpivot_var.get()))
                self._ui_queue.put(("done", (fr, report, analysis, advanced)))
            except Exception as exc:
                detail = traceback.format_exc()
                self._ui_queue.put(("error", f"Clean failed:\n{exc}\n\n{detail[-1500:]}"))
        threading.Thread(target=work, daemon=True).start()

    def _refresh_ai_pill(self):
        ready = bool(self.ai.config.enabled) and (bool(self.ai.config.api_key_protected) or self.ai.config.provider == "Custom / OpenAI-compatible")
        try:
            self._refresh_chat_status()
        except Exception:
            pass
        self.ai_pill.configure(text="AI: READY" if ready else "AI: OFF", fg_color=ACCENT_DARK if ready else PANEL_3, text_color=TEXT if ready else MUTED)

    def _open_ai_dialog(self):
        if getattr(self, "ai_win", None) is not None and self.ai_win.winfo_exists():
            self.ai_win.lift()
            self.ai_win.focus()
            return
        win = ctk.CTkToplevel(self)
        self.ai_win = win
        win.title("Connect AI")
        win.geometry("620x620")
        win.minsize(560, 560)
        win.configure(fg_color=PANEL)
        win.transient(self)
        win.grab_set()
        head = ctk.CTkFrame(win, fg_color="transparent")
        head.pack(fill="x", padx=22, pady=(18, 2))
        ctk.CTkLabel(head, text="CONNECT YOUR AI", font=self.f_h1, text_color=TEXT).pack(side="left")
        self.ai_setup_chip = ctk.CTkLabel(head, text="OPTIONAL", font=self.f_tiny, text_color=BG, fg_color=ACCENT, corner_radius=10, width=86, height=24)
        self.ai_setup_chip.pack(side="right")
        ctk.CTkLabel(win, text="Paste one key. Base URL and model fill in automatically. Keys are encrypted with Windows DPAPI and never logged.", font=self.f_small, text_color=MUTED, wraplength=560, justify="left").pack(anchor="w", padx=22, pady=(0, 10))
        ctk.CTkLabel(win, text="1  CHOOSE A PROVIDER", font=self.f_tiny, text_color=ACCENT).pack(anchor="w", padx=22, pady=(0, 4))
        grid = ctk.CTkFrame(win, fg_color="transparent")
        grid.pack(fill="x", padx=18)
        for col in range(2):
            grid.grid_columnconfigure(col, weight=1)
        providers = [("Gemini", "Gemini"), ("Groq", "Groq"), ("OpenRouter", "OpenRouter"), ("OpenAI", "OpenAI"), ("Local / Custom", "Custom / OpenAI-compatible")]
        self.ai_provider = ctk.StringVar(value=self.ai.config.provider)
        self.ai_provider_labels = {label: actual for label, actual in providers}
        self.ai_provider_cards = {}
        for idx, (label, actual) in enumerate(providers):
            card = ctk.CTkButton(grid, text=label, height=40, font=self.f_small, fg_color=PANEL_2, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, command=lambda value=actual: self._ai_pick_provider(value))
            card.grid(row=idx // 2, column=idx % 2, sticky="ew", padx=4, pady=4)
            self.ai_provider_cards[actual] = card
        ctk.CTkLabel(win, text="2  PASTE API KEY", font=self.f_tiny, text_color=ACCENT).pack(anchor="w", padx=22, pady=(8, 2))
        self.ai_key = ctk.CTkEntry(win, height=38, font=self.f_body, fg_color=PANEL_2, border_color=BORDER, show="*", placeholder_text=("Saved key on this PC - paste to replace" if self.ai.config.api_key_protected else "Paste your provider API key"))
        self.ai_key.pack(fill="x", padx=22)
        ctk.CTkLabel(win, text="Power users can override the endpoint or model below. Most people never need to.", font=self.f_tiny, text_color=MUTED, wraplength=560, justify="left").pack(anchor="w", padx=22, pady=(4, 0))
        self.ai_advanced_btn = ctk.CTkButton(win, text="Advanced settings  v", height=28, width=150, font=self.f_tiny, fg_color="transparent", hover_color=PANEL_2, text_color=ACCENT, command=self._ai_toggle_advanced)
        self.ai_advanced_btn.pack(anchor="w", padx=18)
        self.ai_advanced = ctk.CTkFrame(win, fg_color="transparent")
        adv_left = ctk.CTkFrame(self.ai_advanced, fg_color="transparent")
        adv_left.pack(side="left", fill="x", expand=True, padx=(4, 4))
        ctk.CTkLabel(adv_left, text="Base URL", font=self.f_tiny, text_color=MUTED).pack(anchor="w")
        self.ai_base = ctk.CTkEntry(adv_left, height=32, font=self.f_small, fg_color=PANEL_2, border_color=BORDER)
        self.ai_base.pack(fill="x")
        adv_right = ctk.CTkFrame(self.ai_advanced, fg_color="transparent")
        adv_right.pack(side="left", fill="x", expand=True, padx=(4, 4))
        ctk.CTkLabel(adv_right, text="Model", font=self.f_tiny, text_color=MUTED).pack(anchor="w")
        self.ai_model = ctk.CTkEntry(adv_right, height=32, font=self.f_small, fg_color=PANEL_2, border_color=BORDER)
        self.ai_model.pack(fill="x")
        self.ai_base.insert(0, self.ai.config.effective_base_url())
        self.ai_model.insert(0, self.ai.config.effective_model())
        self.ai_enabled = ctk.BooleanVar(value=True)
        self.ai_setup_status = ctk.CTkLabel(win, text="Ready. Paste a key and press Save & Test.", font=self.f_small, text_color=MUTED, wraplength=560, justify="left")
        self.ai_setup_status.pack(fill="x", padx=22, pady=(10, 4))
        row = ctk.CTkFrame(win, fg_color="transparent")
        row.pack(fill="x", padx=22, pady=(0, 8))
        self.ai_test = ctk.CTkButton(row, text="SAVE & TEST", height=38, font=ctk.CTkFont(size=12, weight="bold"), fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, command=lambda: self._ai_easy_save(True))
        self.ai_test.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(row, text="Save only", height=38, width=100, font=self.f_small, fg_color=PANEL_3, hover_color=BORDER, text_color=TEXT, border_width=1, border_color=BORDER, command=lambda: self._ai_easy_save(False)).pack(side="left", padx=(8, 0))
        ctk.CTkButton(row, text="Close", height=38, width=80, font=self.f_small, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, command=win.destroy).pack(side="right", padx=(8, 0))
        bottom = ctk.CTkFrame(win, fg_color="transparent")
        bottom.pack(fill="x", padx=22, pady=(0, 12))
        ctk.CTkButton(bottom, text="Remove saved key", height=26, width=130, font=self.f_tiny, fg_color="transparent", hover_color=PANEL_2, text_color=RED, command=self._ai_clear_key).pack(side="left")
        ctk.CTkLabel(bottom, text="Stored locally, encrypted, never sent anywhere except your chosen provider.", font=self.f_tiny, text_color=MUTED, wraplength=380, justify="right").pack(side="right")
        self._ai_pick_provider(self.ai.config.provider)
        self.ai_base.delete(0, "end")
        self.ai_base.insert(0, self.ai.config.effective_base_url())
        self.ai_model.delete(0, "end")
        self.ai_model.insert(0, self.ai.config.effective_model())
        self._ai_connection_ok = None
        self._refresh_ai_setup_chip()

    def _ai_pick_provider(self, provider: str):
        if provider not in PROVIDERS:
            provider = "Gemini"
        self.ai_provider.set(provider)
        for name, card in getattr(self, "ai_provider_cards", {}).items():
            card.configure(fg_color=ACCENT if name == provider else PANEL_2, text_color=BG if name == provider else TEXT, border_color=ACCENT if name == provider else BORDER)
        self._ai_provider_changed(provider)
        if provider != self.ai.config.provider:
            self.ai_key.delete(0, "end")
        self.ai_key.configure(placeholder_text=f"Paste your {provider.replace(" / OpenAI-compatible", "")} API key")

    def _ai_toggle_advanced(self):
        if self.ai_advanced.winfo_ismapped():
            self.ai_advanced.pack_forget()
            self.ai_advanced_btn.configure(text="Advanced settings  v")
        else:
            self.ai_advanced.pack(fill="x", padx=22, pady=(2, 0))
            self.ai_advanced_btn.configure(text="Advanced settings  ^")

    def _ai_easy_save(self, test: bool = True):
        provider = self.ai_provider.get()
        key = self.ai_key.get().strip()
        base = self.ai_base.get().strip() or PROVIDERS.get(provider, {}).get("base_url", "")
        model = self.ai_model.get().strip() or PROVIDERS.get(provider, {}).get("model", "")
        saved_provider = str(getattr(self.ai.config, "provider", "") or "")
        switching = bool(saved_provider) and provider != saved_provider
        if base and not base.lower().startswith(("http://", "https://")):
            self.ai_setup_status.configure(text="Base URL must start with http:// or https://. Nothing was saved.", text_color=RED)
            return
        if not key and provider != "Custom / OpenAI-compatible":
            if switching and self.ai.config.api_key_protected:
                self.ai_setup_status.configure(
                    text=f"Paste a key for {provider}. The saved key belongs to {saved_provider}.",
                    text_color=AMBER,
                )
                return
            if not self.ai.config.api_key_protected:
                self.ai_setup_status.configure(text="Paste an API key first. No key was saved.", text_color=AMBER)
                return
        try:
            self.ai.configure(provider, base, model, key, enabled=True)
            self.ai.save_config()
        except Exception as exc:
            self.ai_setup_status.configure(text=f"Could not save: {exc}", text_color=RED)
            return
        self.ai_key.delete(0, "end")
        self.ai_key.configure(placeholder_text="Saved key on this PC - paste to replace")
        self._ai_connection_ok = None
        self._refresh_ai_pill()
        self._refresh_chat_status()
        self._refresh_ai_setup_chip()
        if not test:
            self.ai_setup_status.configure(text="Saved. AI is on. Open ASK AI to chat.", text_color=GREEN)
            return
        self.ai_setup_status.configure(text=f"Testing {model}...", text_color=MUTED)
        self.ai_test.configure(state="disabled", text="TESTING...")
        def work():
            ok, message = self.ai.test_connection()
            self._ui_queue.put(("ai_setup_test", (ok, message)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_setup_test_done(self, payload):
        ok, message = payload
        self._ai_connection_ok = bool(ok)
        self._ai_set_test_button("normal", "SAVE & TEST")
        try:
            self.ai_setup_status.configure(text=str(message), text_color=GREEN if ok else RED)
        except Exception:
            pass
        self._ai_report(str(message), GREEN if ok else RED)
        self._refresh_ai_setup_chip()
        self._refresh_chat_status()

    def _refresh_ai_setup_chip(self):
        ready = self._ai_config_ready() and getattr(self, "_ai_connection_ok", None) is not False
        verified = getattr(self, "_ai_connection_ok", None) is True
        try:
            self.ai_setup_chip.configure(text="CONNECTED" if verified else ("UNVERIFIED" if ready else "OPTIONAL"), fg_color=GREEN if verified else (AMBER if ready else ACCENT))
        except Exception:
            pass

    def _ai_clear_key(self):
        self.ai.config.api_key_protected = ""
        self.ai.config.enabled = False
        self.ai.save_config()
        self._ai_connection_ok = None
        self._refresh_ai_pill()
        self._refresh_chat_status()
        self._refresh_ai_setup_chip()
        self.ai_setup_status.configure(text="Saved key removed. AI is off.", text_color=MUTED)

    def _run_ai_tool(self, choice: str):
        try:
            self.ai_tool_menu.set("AI TOOLS")
        except Exception:
            pass
        if choice == "Briefing":
            self._ai_briefing()
        elif choice == "Semantic mapping":
            self._ai_standardize()
        elif choice == "Formula":
            self._ai_formula()
        elif choice == "AI clean-up":
            self._ai_cleanup()
        elif choice == "New worksheet":
            self._ai_scratch()
        elif choice == "Bug review":
            self._ai_bugs()

    def _refresh_ai_columns(self):
        if self.analysis is None:
            return
        names = [p.name for p in self.analysis.category_profiles][:12]
        self.ai_column_menu.configure(values=names or ["No category column"])
        if names:
            self.ai_column_menu.set(names[0])

    def _ai_provider_changed(self, provider: str):
        meta = PROVIDERS.get(provider, {})
        self.ai_base.delete(0, "end")
        self.ai_base.insert(0, meta.get("base_url", ""))
        self.ai_model.delete(0, "end")
        self.ai_model.insert(0, meta.get("model", ""))

    def _ai_save(self):
        provider = self.ai_provider.get()
        base = self.ai_base.get().strip()
        model = self.ai_model.get().strip()
        key = self.ai_key.get().strip()
        try:
            self.ai.configure(provider, base, model, key, enabled=bool(self.ai_enabled.get()))
            self.ai.save_config()
        except Exception as exc:
            self._ai_report(f"Save failed: {exc}", RED)
            return
        self.ai_key.delete(0, "end")
        self._refresh_ai_pill()
        self._ai_report("Configuration saved. AI is " + ("enabled." if self.ai.config.enabled else "disabled."), GREEN)

    def _ai_test(self):
        self._ai_save()
        if not self.ai.config.enabled:
            self._ai_report("Enable the plugin before testing.", AMBER)
            return
        self._ai_set_test_button("disabled")
        self._ai_report("Testing connection...", MUTED)
        def work():
            ok, message = self.ai.test_connection()
            self._ui_queue.put(("ai_test", (ok, message)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_briefing(self):
        if self.analysis is None:
            self._ai_report("Run Deep Clean before generating a briefing.", AMBER)
            return
        if not self._ai_config_ready():
            self._ai_report("Save a key and enable the plugin first.", AMBER)
            return
        self._ai_report("Generating briefing (network call to your provider)...", MUTED)
        payload = DataAnalyzer().executive_briefing_payload(self.analysis)
        def work():
            try:
                text = self.ai.executive_briefing(payload)
                self._ui_queue.put(("ai_briefing", text))
            except Exception as exc:
                self._ui_queue.put(("ai_fail", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_standardize(self):
        if self.current_outcome is None:
            self._ai_report("Run Deep Clean first.", AMBER)
            return
        column = self.ai_column_menu.get()
        if column not in self.current_outcome.after_df.columns:
            self._ai_report("Choose a category column.", AMBER)
            return
        if not self._ai_config_ready():
            self._ai_report("Save a key and enable the plugin first.", AMBER)
            return
        values = self.current_outcome.after_df[column].dropna().astype(str).unique().tolist()[:80]
        if not values:
            return
        self._ai_report(f"Sending {len(values)} unique values for semantic grouping...", MUTED)
        def work():
            try:
                mapping = self.ai.semantic_category_mapping(column, values)
                self._ui_queue.put(("ai_mapping", (column, mapping)))
            except Exception as exc:
                self._ui_queue.put(("ai_fail", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_formula(self):
        if not self._ai_config_ready():
            self._ai_report("Save a key and enable the plugin first.", AMBER)
            return
        if self.current_outcome is None:
            self._ai_report("Run Deep Clean first.", AMBER)
            return
        description = simpledialog.askstring("AI formula", "Describe the formula you need in plain English:", parent=self.ai_win)
        if not description:
            return
        headers = [str(c) for c in self.current_outcome.after_df.columns]
        sample = self.current_outcome.after_df.head(5).where(self.current_outcome.after_df.notna(), None).to_dict(orient="records")
        self._ai_report("Generating formula...", MUTED)
        def work():
            try:
                formula = self.ai.generate_formula(description, headers, sample)
                self._ui_queue.put(("ai_formula", formula))
            except Exception as exc:
                self._ui_queue.put(("ai_fail", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_config_ready(self) -> bool:
        return bool(self.ai.config.enabled) and (bool(self.ai.config.api_key_protected) or self.ai.config.provider == "Custom / OpenAI-compatible")

    def _ai_ready(self, need_sheet: bool = True) -> bool:
        """Shared guard: AI enabled, a usable key, and a cleaned sheet selected."""
        if not self._ai_config_ready():
            self._ai_report("Enable the plugin and add a key (Custom providers may use a local key).", AMBER)
            return False
        if need_sheet and self.current_outcome is None:
            self._ai_report("Run Deep Clean first.", AMBER)
            return False
        return True

    def _run_ai(self, label: str, fn, kind: str, args: tuple = ()):
        self._ai_report(f"{label} (network call to your provider)...", MUTED)
        self._set_busy(True, label)
        self._ai_set_test_button("disabled")
        def work():
            try:
                result = fn(*args)
                self._ui_queue.put((kind, result))
            except Exception as exc:
                self._ui_queue.put(("ai_fail", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _sheet_profile(self) -> dict:
        outcome = self.current_outcome
        df = outcome.after_df
        columns = []
        for name in df.columns[:20]:
            series = df[name].dropna()
            columns.append({
                "name": str(name),
                "dtype": str(df[name].dtype),
                "missing": int(df[name].isna().sum()),
                "unique": int(series.astype(str).nunique()),
                "samples": [str(v)[:60] for v in series.astype(str).unique().tolist()[:8]],
            })
        return {"sheet": outcome.name, "rows": int(len(df)), "columns": columns}

    def _ai_cleanup(self):
        if not self._ai_ready():
            return
        self._run_ai("Drafting AI clean-up plan", self.ai.cleanup_plan, "ai_cleanup", (self._sheet_profile(),))

    def _ai_scratch(self):
        if not self._ai_ready(need_sheet=False):
            return
        name = simpledialog.askstring(
            "Build worksheet",
            "Describe the new worksheet you want (for example: a 12-row Q3 sales pipeline tracker with account, owner, stage, amount and close date):",
            parent=getattr(self, "ai_win", self),
        )
        if not name or not name.strip():
            return
        existing = [o.name for o in self.clean_report.outcomes] if self.clean_report else []
        self._run_ai("Drafting new worksheet", self.ai.build_worksheet, "ai_scratch", (name.strip(), existing))

    def _ai_bugs(self):
        if not self._ai_ready():
            return
        payload = DataAnalyzer().bug_payload(self.analysis, self.clean_report, self.formula_report)
        self._run_ai("Auditing for bugs", self.ai.find_bugs, "ai_bugs", (payload,))

    def _apply_ai_cleanup(self, actions: list) -> None:
        outcome = self.current_outcome
        if outcome is None or not actions:
            return
        columns = {str(column) for column in outcome.after_df.columns}
        actions, rejected = ProposalGuard(self.advanced_report).validate(actions, sheet=outcome.name, columns=columns)
        if rejected:
            self._ai_report(f"Blocked {len(rejected)} unsafe AI proposal(s): {rejected[0]}", AMBER)
        if not actions:
            return
        changed = apply_ai_cleanup_actions(outcome, actions)
        self._upgrade_note()
        self._render_diff()
        self._reanalyze()
        self._ai_report(f"AI cleanup applied: {changed:,} cells in {outcome.name}.", GREEN)

    def _adopt_ai_sheet(self, spec: dict) -> None:
        used = {o.name for o in self.clean_report.outcomes} if self.clean_report else set()
        generated = create_ai_sheet_outcome(spec.get("sheet_name", "AI_Sheet"), spec.get("columns", []), spec.get("rows", []), spec.get("notes", ""), used)
        columns = list(generated.before_df.columns)
        rows = generated.before_df.where(generated.before_df.notna(), None).values.tolist()
        wb = Workbook()
        ws = wb.active
        ws.title = generated.name
        ws.append(columns)
        for row in rows:
            ws.append(row)
        options = CleanOptions.preset(
            self.intensity.get(),
            formula_mode=self.formula_mode.get(),
            repair_formulas=bool(self.formula_var.get()),
            restore_hardcoded=bool(self.restore_var.get()),
            exact_dedupe=True,
            fuzzy_dedupe=False,
            day_first={"Auto (day first)": "auto", "Day first": "DMY", "Month first": "MDY"}[self.date_order.get()],
        )
        cleaned = DeepCleaner(wb, None, options).run([generated.name]).outcomes[0]
        if self.clean_report is None:
            self.clean_report = CleanReport(outcomes=[], options=options)
            self.formula_report = FormulaDoctorReport()
        self.clean_report.outcomes.append(cleaned)
        options = [o.name for o in self.clean_report.outcomes]
        self.outcome_menu.configure(values=options)
        self.outcome_menu.set(cleaned.name)
        self._set_export_enabled(True)
        for btn in self.upgrade_buttons.values():
            btn.configure(state="normal")
        self.apply_all_btn.configure(state="normal")
        self._reset_results_ui()
        self.card_before.metric.configure(text="NEW")
        self.current_outcome = cleaned
        self._render_diff()
        self._reanalyze()
        self.tabs.set("Diff Grid")
        self._refresh_ai_context_badge()
        note = (spec.get("notes") or "").strip()
        self._ai_report(f"New sheet added and cleaned offline: {cleaned.name}", GREEN)
        body = [
            f"Sheet: {cleaned.name}",
            f"Rows: {len(rows)} | Columns: {len(columns)}",
        ]
        if note:
            body.append(f"AI notes: {note}")
        body.append("Cleaned by the offline engine and selected in the Diff Grid.")
        messagebox.showinfo("Worksheet built", "\n".join(body))

    def _ai_review(self, kind: str, data) -> None:
        win = ctk.CTkToplevel(self)
        win.title({"cleanup": "AI Clean-Up Plan", "scratch": "AI Worksheet Draft", "bugs": "AI Bug Review"}[kind])
        win.geometry("820x620")
        win.configure(fg_color=PANEL)
        win.transient(self)
        win.grab_set()
        head = {"cleanup": "REVIEW CLEAN-UP PLAN", "scratch": "REVIEW GENERATED WORKSHEET", "bugs": "AI BUG REVIEW (READ ONLY)"}[kind]
        ctk.CTkLabel(win, text=head, font=self.f_h1, text_color=TEXT).pack(anchor="w", padx=20, pady=(16, 4))
        body = ctk.CTkTextbox(win, font=self.f_small, fg_color=PANEL_2, text_color=TEXT, border_width=1, border_color=BORDER, wrap="word")
        body.pack(fill="both", expand=True, padx=20, pady=(4, 10))
        buttons = ctk.CTkFrame(win, fg_color="transparent")
        buttons.pack(fill="x", padx=20, pady=(0, 16))
        if kind == "bugs":
            body.insert("1.0", str(data) if str(data).strip() else "No findings returned.")
            body.configure(state="disabled")
            ctk.CTkButton(buttons, text="Copy Report", height=34, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=self.f_small, command=lambda: (self.clipboard_clear(), self.clipboard_append(str(data)), self._ai_report("Bug report copied.", GREEN))).pack(side="left")
            ctk.CTkButton(buttons, text="Close", height=34, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, font=self.f_small, command=win.destroy).pack(side="right")
            return
        if kind == "cleanup":
            actions = list(data or [])
            if not actions:
                body.insert("1.0", "The AI found nothing worth changing in this sheet.")
                body.configure(state="disabled")
                ctk.CTkButton(buttons, text="Close", height=34, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, font=self.f_small, command=win.destroy).pack(side="right")
                return
            lines = ["These whitelisted actions will be applied only to the selected sheet after you confirm.", ""]
            for i, action in enumerate(actions, 1):
                desc = f"{i}. {action.get('type')} on column '{action.get('column')}'"
                if "mapping" in action:
                    pairs = list(action["mapping"].items())[:12]
                    desc += " -> " + "; ".join(f"{k} => {v}" for k, v in pairs)
                if "value" in action:
                    desc += f" -> fill blanks with {action['value']!r}"
                if "mode" in action:
                    desc += f" -> {action['mode']} case"
                lines.append(desc)
            body.insert("1.0", "\n".join(lines))
            body.configure(state="disabled")
            def apply_plan():
                win.destroy()
                self._apply_ai_cleanup(actions)
            ctk.CTkButton(buttons, text=f"Apply {len(actions)} Action(s)", height=34, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=self.f_small, command=apply_plan).pack(side="left")
            ctk.CTkButton(buttons, text="Discard", height=34, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, font=self.f_small, command=win.destroy).pack(side="right")
            return
        columns = list(data.get("columns", []))
        rows = list(data.get("rows", []))
        preview = ["Sheet name: " + str(data.get("sheet_name", "AI_Sheet")), f"{len(rows)} rows x {len(columns)} columns", ""]
        preview.append(" | ".join(columns))
        preview.append("-" * 60)
        for row in rows[:200]:
            preview.append(" | ".join("" if v is None else str(v)[:28] for v in row))
        if data.get("notes"):
            preview += ["", "AI notes: " + str(data["notes"])]
        body.insert("1.0", "\n".join(preview))
        body.configure(state="disabled")
        def adopt():
            win.destroy()
            self._adopt_ai_sheet(data)
        ctk.CTkButton(buttons, text="Add Sheet to Workbook", height=34, fg_color=ACCENT, hover_color=ACCENT_2, text_color=BG, font=self.f_small, command=adopt).pack(side="left")
        ctk.CTkButton(buttons, text="Discard", height=34, fg_color=PANEL_3, hover_color=BORDER, text_color=MUTED, font=self.f_small, command=win.destroy).pack(side="right")


    def _ai_done(self, payload):
        kind, data = payload
        self._set_busy(False)
        if kind != "test":
            self._ai_set_test_button("normal")
        if kind in ("cleanup", "scratch", "bugs"):
            self._ai_review(kind, data)
            return
        if kind == "test":
            ok, message = data
            self._ai_report(message, GREEN if ok else RED)
            self._ai_set_test_button("normal")
        elif kind == "briefing":
            self.analysis.ai_briefing = data
            self._render_insights()
            self._ai_report("Briefing added to Charts & Insights.", GREEN)
        elif kind == "formula":
            self.clipboard_clear()
            self.clipboard_append(str(data))
            self._ai_report("Formula copied to clipboard.", GREEN)
            messagebox.showinfo("AI formula", f"{data}\n\nCopied to the clipboard.")
        elif kind == "mapping":
            column, mapping = data
            if not mapping:
                self._ai_report("The model returned no mapping.", AMBER)
                return
            preview = "\n".join(f"{k}  ->  {v}" for k, v in list(mapping.items())[:18])
            if messagebox.askyesno("Apply semantic mapping?", f"Column: {column}\n\n{preview}\n\nApply {len(mapping)} mapping(s)?"):
                changed = apply_ai_category_mapping(self.current_outcome, column, mapping)
                self._reanalyze()
                self._ai_report(f"Applied {changed} semantic change(s).", GREEN)

    def _apply_theme(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Gridsmith.Treeview", background=PANEL_2, fieldbackground=PANEL_2, foreground=TEXT, rowheight=27, borderwidth=0, font=("Segoe UI", 9))
        style.configure("Gridsmith.Treeview.Heading", background=PANEL_3, foreground=TEXT, relief="flat", font=("Segoe UI", 9, "bold"), padding=6)
        style.map("Gridsmith.Treeview", background=[("selected", "#174F4A")], foreground=[("selected", TEXT)])
        style.map("Gridsmith.Treeview.Heading", background=[("active", BORDER)])

    def _on_theme(self, value: str):
        ctk.set_appearance_mode("light" if value == "Light" else "dark")
        try:
            self.body.configure(fg_color="#DCE6F2" if value == "Light" else BG)
        except Exception:
            pass
        self._render_charts() if self.analysis is not None else None

    def _on_close(self):
        if self._busy and not messagebox.askyesno("Work in progress", "A clean is running. Close anyway?"):
            return
        self.destroy()


    def _render_charts(self):
        if self.analysis is None:
            return
        try:
            self.chart_placeholder.pack_forget()
        except Exception:
            pass
        if self._chart_canvas is not None:
            try:
                self._chart_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self._chart_canvas = None
        result = self.analysis
        self.insight_health.configure(text=f"Health  {result.health_before:.1f}%  ->  {result.health_after:.1f}%", text_color=GREEN if result.health_after >= result.health_before else AMBER)
        self.insight_rows.configure(text=f"Rows  {result.rows:,}  |  Changed  {result.changed_cells:,}")
        self.insight_grade.configure(text=result.grade().upper())
        fig = Figure(figsize=(7.4, 4.6), dpi=100, facecolor=PANEL_2)
        fig.subplots_adjust(left=0.09, right=0.97, top=0.88, bottom=0.22, wspace=0.35)
        ax1 = fig.add_subplot(1, 2, 1)
        ax1.set_facecolor(PANEL_2)
        bars = ax1.bar(["Before", "After"], [result.health_before, result.health_after], color=[RED, ACCENT], width=0.55)
        for bar, val in zip(bars, [result.health_before, result.health_after]):
            ax1.text(bar.get_x() + bar.get_width() / 2, val + 1.5, f"{val:.1f}%", ha="center", color=TEXT, fontsize=10, fontweight="bold")
        ax1.set_ylim(0, 108)
        ax1.set_title("Data Health Score", color=TEXT, fontsize=11)
        for spine in ax1.spines.values():
            spine.set_color(BORDER)
        ax1.tick_params(colors=MUTED, labelsize=9)
        ax1.grid(axis="y", color=BORDER, alpha=0.35, linestyle=":")
        ax2 = fig.add_subplot(1, 2, 2)
        ax2.set_facecolor(PANEL_2)
        gaps = sorted(result.missing_by_column.items(), key=lambda kv: -kv[1])[:5]
        if gaps:
            names = [str(k)[:22] for k, _v in gaps]
            vals = [v for _k, v in gaps]
            ax2.barh(names[::-1], vals[::-1], color=AMBER)
            ax2.set_title("Largest blank columns", color=TEXT, fontsize=11)
            for spine in ax2.spines.values():
                spine.set_color(BORDER)
            ax2.tick_params(colors=MUTED, labelsize=8)
            ax2.grid(axis="x", color=BORDER, alpha=0.35, linestyle=":")
        else:
            ax2.text(0.5, 0.5, "No blank columns", ha="center", va="center", color=MUTED)
            ax2.set_axis_off()
        canvas = FigureCanvasTkAgg(fig, master=self.chart_host)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)
        self._chart_canvas = canvas

    def _render_insights(self):
        if self.analysis is None:
            return
        result = self.analysis
        lines = [result.narrative, "", "PRIORITY REVIEW", ""]
        for i, issue in enumerate(result.top_issues[:6], start=1):
            lines.append(f"{i}. {issue}")
        lines += ["", "OUTLIERS BY METHOD", ""]
        for method, count in sorted(result.outliers_by_method.items(), key=lambda kv: -kv[1]):
            lines.append(f"- {method}: {count}")
        risks = list(getattr(result, "column_risks", None) or [])
        if risks:
            lines += ["", "COLUMN RISK RADAR (REVIEW FIRST)", ""]
            for risk in risks[:10]:
                bar = "#" * max(1, min(10, int(round(risk.score / 10.0))))
                lines.append(f"- {risk.sheet}.{risk.column} [{bar:<10}] {risk.score:.0f} | {risk.reason}")
        lines += ["", "SHEETS", ""]
        for sheet in result.sheets:
            lines.append(f"- {sheet.name}: {sheet.health_before:.1f}% -> {sheet.health_after:.1f}%  ({sheet.rows_after:,} rows)")
        if result.ai_briefing:
            lines += ["", "AI BRIEFING (OPTIONAL BYOK)", "", str(result.ai_briefing)]
        self.insights.configure(state="normal")
        self.insights.delete("1.0", "end")
        self.insights.insert("1.0", "\n".join(lines))
        self.insights.configure(state="disabled")

    def _on_tab(self):
        if self.tabs.get() == "Charts & Insights":
            self._render_charts()
            self._render_insights()

    def _apply_upgrade(self, key: str):
        if self.current_outcome is None:
            return
        funcs = {"names": split_full_name, "address": split_full_address, "summary": add_live_summary_row, "pivot": build_pivot_tables}
        done = funcs[key](self.current_outcome)
        if not done:
            messagebox.showinfo("Upgrade unavailable", "This sheet has no matching column for that upgrade.")
            return
        self._upgrade_note()
        self._render_diff()
        self._reanalyze()

    def _apply_all_upgrades(self):
        if self.clean_report is None:
            return
        applied = []
        for outcome in self.clean_report.outcomes:
            applied.extend(apply_all_upgrades(outcome))
        self._upgrade_note()
        self._render_diff()
        self._reanalyze()
        messagebox.showinfo("Upgrades applied", "Applied: " + (", ".join(sorted(set(applied))) if applied else "nothing applicable"))

    def _reanalyze(self):
        try:
            self.analysis = DataAnalyzer().analyze(self.clean_report, self.formula_report)
            self.card_after.metric.configure(text=f"{self.analysis.health_after:.1f}%")
            self.card_changes.metric.configure(text=f"{self.analysis.changed_cells:,}")
            self.card_outliers.metric.configure(text=f"{self.analysis.outliers:,}")
            self._render_charts()
            self._render_insights()
        except Exception as exc:
            self.status_left.configure(text=f"Re-analysis skipped: {exc}")

    def _upgrade_note(self):
        if self.current_outcome is None:
            return
        applied = self.current_outcome.upgrades_applied
        self.upgrade_note.configure(text=("Applied: " + "; ".join(sorted(set(applied)))[:160]) if applied else "No upgrades applied yet.")

    def _export(self):
        if self.clean_report is None or self._busy:
            return
        default = f"{self.path.stem}_CLEANED.xlsx" if self.path else "Gridsmith_Output.xlsx"
        path = filedialog.asksaveasfilename(title="Export clean workbook", defaultextension=".xlsx", initialfile=default, initialdir=str(self.path.parent if self.path else APP_DIR), filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        self._set_busy(True, "Exporting clean workbook...")
        def progress(pct, message):
            self._ui_queue.put(("progress", (pct, message)))
        def work():
            try:
                target = WorkbookExporter().export(
                    path, self.clean_report, self.analysis, self.formula_report,
                    progress=progress, client_ready=self.client_ready_var.get(),
                    advanced=getattr(self, "advanced_report", None),
                )
                self._ui_queue.put(("exported", str(target)))
            except Exception as exc:
                self._ui_queue.put(("error", f"Export failed:\n{exc}"))
        threading.Thread(target=work, daemon=True).start()


def main():
    ctk.set_appearance_mode("Dark")
    ctk.set_default_color_theme("blue")
    app = GridsmithApp()
    app.mainloop()


if __name__ == "__main__":
    main()




