"""Daily Deposit & Phone Pay Formatter — Modern Flux Dashboard Desktop App.

Built by Abhishek Shevante(AK-47).
"""

from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Optional

from deposit_processor import (
    DENOMINATIONS,
    DepositOptions,
    ParsedReport,
    build_bank_deposit_text,
    build_phonepe_text,
    generate_deposit_excel,
    parse_raw_file,
    short_co_label,
)


APP_TITLE = "Daily Deposit & Phone Pay Formatter"
APP_VERSION = "2.0"
BUILDER_NAME = "Abhishek Shevante(AK-47)"


def _config_path() -> Path:
    appdata = os.environ.get("APPDATA")
    folder = (Path(appdata) / "DailyDepositFormatter") if appdata else (Path.home() / ".daily_deposit_formatter")
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "config.json"


def _load_config() -> dict:
    try:
        p = _config_path()
        if p.is_file():
            data = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def _save_config(cfg: dict) -> None:
    try:
        _config_path().write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    except Exception:
        pass

# Modern Flux / Fluent Color Palette
C_BG = "#F1F5F9"           # Cool slate canvas
C_SURFACE = "#FFFFFF"      # Pure white cards
C_HEADER = "#0F172A"       # Deep navy-slate header
C_HEADER_SUB = "#94A3B8"   # Muted slate subtitle
C_ACCENT = "#10B981"       # Emerald accent
C_BORDER = "#CBD5E1"       # Crisp card border
C_BORDER_LIGHT = "#E2E8F0" # Inner divider
C_TEXT = "#0F172A"         # Primary text
C_MUTED = "#475569"        # Secondary text
C_SOFT_GREEN = "#ECFDF5"
C_SOFT_VIOLET = "#F5F3FF"
C_SOFT_BLUE = "#EFF6FF"
C_SOFT_AMBER = "#FFFBEB"
C_PRIMARY = "#059669"      # Emerald button
C_PRIMARY_H = "#047857"
C_BLUE = "#2563EB"
C_BLUE_H = "#1D4ED8"
C_INDIGO = "#4F46E5"
C_RED = "#DC2626"
C_PURPLE = "#6D28D9"

_RAW_REPORT_RE = re.compile(
    r"^\d{8}_CollectionReport(?:\s*\(\d+\))?\.(?:xls|xlsx|xlsm|html|htm|csv)$",
    re.IGNORECASE,
)


def _enable_hidpi() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def _get_user_downloads_dir() -> Path:
    if sys.platform == "win32":
        try:
            import uuid
            from ctypes import byref, c_void_p, c_wchar_p, windll

            folder_id = uuid.UUID("{374DE290-123F-4565-9164-39C4925E467B}")
            guid_bytes = (ctypes.c_byte * 16).from_buffer_copy(folder_id.bytes_le)
            out_ptr = c_wchar_p()
            hr = windll.shell32.SHGetKnownFolderPath(byref(guid_bytes), 0, c_void_p(0), byref(out_ptr))
            if hr == 0 and out_ptr.value:
                p = Path(out_ptr.value)
                windll.ole32.CoTaskMemFree(out_ptr)
                if p.is_dir():
                    return p
        except Exception:
            pass
    return Path.home() / "Downloads"


def _find_latest_collection_report(downloads_dir: Optional[Path] = None) -> Optional[str]:
    folder = downloads_dir or _get_user_downloads_dir()
    if not folder.is_dir():
        return None
    matches: list[tuple[float, Path]] = []
    try:
        for entry in folder.iterdir():
            if not entry.is_file() or entry.name.startswith("~$"):
                continue
            if _RAW_REPORT_RE.match(entry.name):
                try:
                    matches.append((entry.stat().st_mtime, entry))
                except OSError:
                    continue
    except OSError:
        return None
    if not matches:
        return None
    matches.sort(key=lambda t: t[0], reverse=True)
    return str(matches[0][1])


def _cleanup_old_temp_dirs(max_age_hours: int = 24) -> None:
    base = Path(tempfile.gettempdir()) / "DailyDepositTemp"
    if not base.is_dir():
        return
    cutoff = time.time() - max_age_hours * 3600
    for child in base.iterdir():
        try:
            if child.stat().st_mtime < cutoff:
                shutil.rmtree(child, ignore_errors=True) if child.is_dir() else child.unlink(missing_ok=True)
        except OSError:
            pass


def _open_path(path: str) -> None:
    if sys.platform == "win32":
        os.startfile(path)


def _fmt_money(v: float) -> str:
    return f"{v:,.2f}" if abs(v - round(v)) > 1e-6 else f"{int(round(v)):,}"


def _parse_int(s: str) -> int:
    s = s.strip().replace(",", "")
    if not s:
        return 0
    try:
        return max(0, int(float(s)))
    except ValueError:
        return 0


def _parse_float(s: str) -> float:
    s = s.strip().replace(",", "").replace("₹", "")
    if not s:
        return 0.0
    try:
        return max(0.0, float(s))
    except ValueError:
        return 0.0


def _make_card(parent: tk.Widget, border_color: str = C_BORDER, pad: tuple[int, int] = (10, 8)) -> tk.Frame:
    outer = tk.Frame(parent, bg=border_color, bd=0, highlightthickness=0)
    inner = tk.Frame(outer, bg=C_SURFACE, padx=pad[0], pady=pad[1])
    inner.pack(fill="both", expand=True, padx=1, pady=1)
    outer.body = inner  # type: ignore[attr-defined]
    return outer


def _make_button(
    parent: tk.Widget,
    text: str,
    command,
    bg: str = C_PRIMARY,
    fg: str = "#FFFFFF",
    hover: str = C_PRIMARY_H,
    font: tuple = ("Segoe UI", 9, "bold"),
    padx: int = 12,
    pady: int = 5,
) -> tk.Button:
    btn = tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=hover,
        activeforeground=fg,
        relief="flat",
        bd=0,
        font=font,
        padx=padx,
        pady=pady,
        cursor="hand2",
    )
    btn.bind("<Enter>", lambda _e: btn.configure(bg=hover))
    btn.bind("<Leave>", lambda _e: btn.configure(bg=bg))
    return btn


class StaffSettingsDialog(tk.Toplevel):
    """Modern modal dialog to Add, Rename, Remove, Reorder, or Reset staff denomination columns."""

    def __init__(self, parent: "DailyDepositApp") -> None:
        super().__init__(parent)
        self.app = parent
        self.title("Settings — Manage Staff & Defaults")
        self.geometry("620x460")
        self.minsize(540, 400)
        self.configure(bg=C_BG)
        self.transient(parent)
        self.grab_set()

        # Working copies (commit only on Save & Apply)
        self.aliases: dict[str, str] = dict(parent.cfg.get("staff_aliases", {}))
        self.hidden: list[str] = list(parent.cfg.get("hidden_staff", []))
        self.custom: list[dict[str, str]] = [dict(x) for x in parent.cfg.get("custom_staff", [])]
        self.order: list[str] = list(parent.cfg.get("staff_order", []))
        self.default_bank_var = tk.StringVar(value=parent.cfg.get("default_bank", parent.bank_var.get()))

        self._rows: list[tuple[str, str, str, float]] = []  # (key, display, source, expected)
        self._build_ui()
        self._refresh_list()
        self._center_over_parent()

    def _center_over_parent(self) -> None:
        self.update_idletasks()
        pw, ph = self.app.winfo_width(), self.app.winfo_height()
        px, py = self.app.winfo_rootx(), self.app.winfo_rooty()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f"{w}x{h}+{max(0, px + (pw - w) // 2)}+{max(0, py + (ph - h) // 2)}")

    def _build_ui(self) -> None:
        hdr = tk.Frame(self, bg=C_HEADER, padx=14, pady=9)
        hdr.pack(fill="x")
        tk.Label(hdr, text="⚙  Staff & Default Settings", bg=C_HEADER, fg="#FFFFFF", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        tk.Label(
            hdr,
            text="Add, rename, remove, or reorder columns shown in Cash Denomination Tally & Excel",
            bg=C_HEADER,
            fg=C_HEADER_SUB,
            font=("Segoe UI", 8),
        ).pack(anchor="w")
        tk.Frame(self, bg=C_ACCENT, height=2).pack(fill="x")

        # Bottom Save / Cancel pinned first
        foot = tk.Frame(self, bg=C_SURFACE, padx=14, pady=8, highlightbackground=C_BORDER, highlightthickness=1)
        foot.pack(fill="x", side="bottom")
        _make_button(foot, "Cancel", self.destroy, bg="#F1F5F9", fg=C_TEXT, hover="#E2E8F0", padx=14, pady=5).pack(side="right", padx=(6, 0))
        _make_button(foot, "Save & Apply", self._save_and_close, bg=C_PRIMARY, hover=C_PRIMARY_H, padx=16, pady=5).pack(side="right")
        _make_button(foot, "Reset to Raw COs", self._reset_defaults, bg="#FEF3C7", fg="#92400E", hover="#FDE68A", padx=12, pady=5).pack(side="left")

        body = tk.Frame(self, bg=C_BG, padx=12, pady=10)
        body.pack(fill="both", expand=True)

        # Default Bank strip
        bank_card = _make_card(body, pad=(10, 6))
        bank_card.pack(fill="x", pady=(0, 8))
        bf = bank_card.body
        tk.Label(bf, text="Default Bank Name:", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 8))
        tk.Entry(bf, textvariable=self.default_bank_var, bg="#F8FAFC", fg=C_TEXT, relief="solid", bd=1, font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, ipady=2
        )

        # Staff list card
        card = _make_card(body, pad=(10, 8))
        card.pack(fill="both", expand=True)
        cb = card.body

        btn_col = tk.Frame(cb, bg=C_SURFACE)
        btn_col.pack(side="right", fill="y", padx=(8, 0))
        _make_button(btn_col, "+ Add Staff", self._add_staff, bg=C_BLUE, hover=C_BLUE_H, padx=12, pady=5).pack(fill="x", pady=(0, 6))
        _make_button(btn_col, "Rename", self._rename_staff, bg="#0F172A", hover="#334155", padx=12, pady=5).pack(fill="x", pady=(0, 6))
        _make_button(btn_col, "Remove", self._remove_staff, bg="#FEE2E2", fg="#991B1B", hover="#FECACA", padx=12, pady=5).pack(fill="x", pady=(0, 12))
        _make_button(btn_col, "▲ Move Up", lambda: self._move(-1), bg="#E2E8F0", fg=C_TEXT, hover="#CBD5E1", padx=10, pady=4).pack(fill="x", pady=(0, 5))
        _make_button(btn_col, "▼ Move Down", lambda: self._move(1), bg="#E2E8F0", fg=C_TEXT, hover="#CBD5E1", padx=10, pady=4).pack(fill="x")

        tw = tk.Frame(cb, bg=C_BORDER_LIGHT, bd=1, relief="solid")
        tw.pack(side="left", fill="both", expand=True)
        self.tree = ttk.Treeview(tw, columns=("pos", "name", "source", "exp"), show="headings", selectmode="browse")
        self.tree.heading("pos", text="#")
        self.tree.heading("name", text="Display Name")
        self.tree.heading("source", text="Source")
        self.tree.heading("exp", text="Expected Cash")
        self.tree.column("pos", width=36, anchor="center", stretch=False)
        self.tree.column("name", width=180, anchor="w", stretch=True)
        self.tree.column("source", width=120, anchor="center", stretch=False)
        self.tree.column("exp", width=95, anchor="e", stretch=False)
        vsb = ttk.Scrollbar(tw, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda _e: self._rename_staff())

    def _compute_rows(self) -> list[tuple[str, str, str, float]]:
        raw_cos = self.app.report.co_names if self.app.report else []
        available: dict[str, tuple[str, str, float]] = {}

        for co in raw_cos:
            if co in self.hidden:
                continue
            disp = self.aliases.get(co) or short_co_label(co)
            exp = self.app.report.co_cash_total(co) if self.app.report else 0.0
            available[co] = (disp, "Raw CO", exp)

        for item in self.custom:
            key = item["key"]
            disp = self.aliases.get(key) or item["name"]
            available[key] = (disp, "Custom", 0.0)

        ordered: list[tuple[str, str, str, float]] = []
        seen: set[str] = set()
        for k in self.order:
            if k in available and k not in seen:
                d, s, e = available[k]
                ordered.append((k, d, s, e))
                seen.add(k)
        for k, (d, s, e) in available.items():
            if k not in seen:
                ordered.append((k, d, s, e))
        return ordered

    def _refresh_list(self, select_key: Optional[str] = None) -> None:
        self._rows = self._compute_rows()
        self.tree.delete(*self.tree.get_children())
        for idx, (k, disp, src, exp) in enumerate(self._rows, start=1):
            self.tree.insert("", "end", iid=k, values=(idx, disp, src, _fmt_money(exp)))
        if select_key and select_key in self.tree.get_children():
            self.tree.selection_set(select_key)
        elif self._rows:
            self.tree.selection_set(self._rows[0][0])

    def _selected_key(self) -> Optional[str]:
        sel = self.tree.selection()
        return sel[0] if sel else None

    def _add_staff(self) -> None:
        name = simpledialog.askstring("Add Staff", "Enter new staff column name (e.g. Abhishek):", parent=self)
        if not name or not name.strip():
            return
        clean = name.strip()
        key = f"CUSTOM:{clean.upper()}"
        # Ensure uniqueness
        n = 2
        existing = {x["key"] for x in self.custom}
        while key in existing:
            key = f"CUSTOM:{clean.upper()}_{n}"
            n += 1
        self.custom.append({"key": key, "name": clean})
        self.order = [r[0] for r in self._rows] + [key]
        self._refresh_list(select_key=key)

    def _rename_staff(self) -> None:
        key = self._selected_key()
        if not key:
            messagebox.showinfo("Settings", "Select a staff row to rename.", parent=self)
            return
        cur_name = next((r[1] for r in self._rows if r[0] == key), "")
        new_name = simpledialog.askstring("Rename Staff", "Enter new display name:", initialvalue=cur_name, parent=self)
        if not new_name or not new_name.strip():
            return
        clean = new_name.strip()
        self.aliases[key] = clean
        for item in self.custom:
            if item["key"] == key:
                item["name"] = clean
        self._refresh_list(select_key=key)

    def _remove_staff(self) -> None:
        key = self._selected_key()
        if not key:
            messagebox.showinfo("Settings", "Select a staff row to remove.", parent=self)
            return
        if key.startswith("CUSTOM:"):
            self.custom = [x for x in self.custom if x["key"] != key]
            self.aliases.pop(key, None)
        else:
            if key not in self.hidden:
                self.hidden.append(key)
        self.order = [r[0] for r in self._rows if r[0] != key]
        self._refresh_list()

    def _move(self, delta: int) -> None:
        key = self._selected_key()
        if not key:
            return
        keys = [r[0] for r in self._rows]
        idx = keys.index(key)
        new_idx = idx + delta
        if 0 <= new_idx < len(keys):
            keys[idx], keys[new_idx] = keys[new_idx], keys[idx]
            self.order = keys
            self._refresh_list(select_key=key)

    def _reset_defaults(self) -> None:
        if not messagebox.askyesno("Reset Staff", "Restore all raw CO columns and clear custom names/order?", parent=self):
            return
        self.aliases.clear()
        self.hidden.clear()
        self.custom.clear()
        self.order.clear()
        self._refresh_list()

    def _save_and_close(self) -> None:
        final_order = [r[0] for r in self._compute_rows()]
        self.app.cfg["staff_aliases"] = self.aliases
        self.app.cfg["hidden_staff"] = self.hidden
        self.app.cfg["custom_staff"] = self.custom
        self.app.cfg["staff_order"] = final_order
        b = self.default_bank_var.get().strip()
        if b:
            self.app.cfg["default_bank"] = b
            self.app.bank_var.set(b)
        _save_config(self.app.cfg)
        self.app._build_denom_grid()
        self.app._refresh_narrations()
        self.app.status_var.set(f"✓ Saved staff settings ({len(final_order)} column(s)).")
        self.destroy()


class DailyDepositApp(tk.Tk):
    def __init__(self, initial_file: Optional[str] = None) -> None:
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry("1220x740")
        self.minsize(1020, 640)
        self.configure(bg=C_BG)

        _cleanup_old_temp_dirs()
        self.cfg = _load_config()
        self.raw_report: Optional[ParsedReport] = None
        self.report: Optional[ParsedReport] = None
        self.last_output_path: Optional[str] = None

        # Dynamic denomination state
        self.denom_vars: dict[str, dict[int, tk.StringVar]] = {}
        self.denom_entries: dict[str, list[tk.Entry]] = {}
        self.cell_amt_labels: dict[str, dict[int, tk.Label]] = {}
        self.col_total_labels: dict[str, tk.Label] = {}
        self.col_diff_labels: dict[str, tk.Label] = {}
        self.row_total_labels: dict[int, tuple[tk.Label, tk.Label]] = {}
        self.recon_widgets: dict[str, tuple[tk.Label, tk.Canvas, str]] = {}
        self.grand_total_lbl: Optional[tk.Label] = None
        self.grand_exp_lbl: Optional[tk.Label] = None
        self.grand_diff_lbl: Optional[tk.Label] = None
        self._block_keys: list[tuple[str, str, float]] = []

        self._build_vars()
        self._build_ui()
        self._center_window()

        if initial_file and os.path.isfile(initial_file):
            self.after(100, lambda: self._load_raw_file(initial_file))
        else:
            self.after(150, lambda: self._auto_detect_latest(silent=True))

    def _build_vars(self) -> None:
        self.raw_path_var = tk.StringVar()
        self.date_filter_var = tk.StringVar(value="All Dates")
        self.bank_var = tk.StringVar(value="MGB BEED")
        self.yesterday_cash_var = tk.StringVar(value="0")
        self.yesterday_rcpt_var = tk.StringVar(value="")
        self.cash_calc_var = tk.StringVar(value="Today Cash: 0  |  Bank Deposit: 0")
        self.phone_calc_var = tk.StringVar(value="Today Phone Pay: 0")
        self.status_var = tk.StringVar(value="Ready — auto-detecting latest Collection Report from Downloads...")

        # KPI StringVars
        self.kpi_date_var = tk.StringVar(value="—")
        self.kpi_date_sub = tk.StringVar(value="No file loaded")
        self.kpi_cash_var = tk.StringVar(value="0")
        self.kpi_cash_sub = tk.StringVar(value="0 receipts")
        self.kpi_dep_var = tk.StringVar(value="0")
        self.kpi_dep_sub = tk.StringVar(value="Today + Yesterday")
        self.kpi_phone_var = tk.StringVar(value="0")
        self.kpi_phone_sub = tk.StringVar(value="0 receipts")

        # Reconciliation panel vars
        self.recon_counted_var = tk.StringVar(value="0")
        self.recon_expected_var = tk.StringVar(value="0")
        self.recon_diff_var = tk.StringVar(value="0")
        self.recon_badge_var = tk.StringVar(value="WAITING FOR DATA")

        self.bank_var.trace_add("write", lambda *_: self._refresh_narrations())
        self.yesterday_cash_var.trace_add("write", lambda *_: self._on_yesterday_cash_changed())
        self.yesterday_rcpt_var.trace_add("write", lambda *_: self._refresh_narrations())

    def _build_ui(self) -> None:
        # ---- 1) Modern Dark Header + Emerald Accent Strip (compact!) ----
        header = tk.Frame(self, bg=C_HEADER, padx=16, pady=6)
        header.pack(fill="x", side="top")

        h_left = tk.Frame(header, bg=C_HEADER)
        h_left.pack(side="left", fill="x", expand=True)
        tk.Label(
            h_left,
            text=APP_TITLE,
            bg=C_HEADER,
            fg="#FFFFFF",
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w")
        tk.Label(
            h_left,
            text="Automated Bank Deposit & Phone Pay narrations with live CO cash denomination reconciliation",
            bg=C_HEADER,
            fg=C_HEADER_SUB,
            font=("Segoe UI", 7),
        ).pack(anchor="w")

        h_right = tk.Frame(header, bg=C_HEADER)
        h_right.pack(side="right", anchor="center")
        _make_button(
            h_right,
            "⚙  Settings",
            self._open_settings,
            bg="#1E293B",
            fg="#FFFFFF",
            hover="#334155",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(side="left", padx=(0, 8))
        tk.Label(
            h_right,
            text=f"  {BUILDER_NAME}  ",
            bg="#1E293B",
            fg="#34D399",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
            highlightbackground="#334155",
            highlightthickness=1,
        ).pack(side="left")

        tk.Frame(self, bg=C_ACCENT, height=2).pack(fill="x", side="top")

        # ---- 2) Pinned Bottom Status Bar + Action Bar (NEVER cut off!) ----
        status_bar = tk.Frame(self, bg="#E2E8F0", padx=14, pady=3)
        status_bar.pack(fill="x", side="bottom")
        tk.Label(
            status_bar,
            text=f"Built by {BUILDER_NAME}",
            bg="#E2E8F0",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
        ).pack(side="right")
        tk.Label(
            status_bar,
            textvariable=self.status_var,
            bg="#E2E8F0",
            fg="#1E293B",
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        action_border = tk.Frame(self, bg=C_BORDER, height=1)
        action_border.pack(fill="x", side="bottom")
        action_bar = tk.Frame(self, bg=C_SURFACE, padx=14, pady=5)
        action_bar.pack(fill="x", side="bottom")

        _make_button(
            action_bar,
            "  Open Excel (Temp)  ",
            self._run_open_temp,
            bg=C_PRIMARY,
            hover=C_PRIMARY_H,
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=5,
        ).pack(side="left", padx=(0, 8))

        _make_button(
            action_bar,
            "  Save Excel As...  ",
            self._run_save_as,
            bg=C_BLUE,
            hover=C_BLUE_H,
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
        ).pack(side="left", padx=(0, 8))

        _make_button(
            action_bar,
            "Copy Deposit Text",
            self._copy_deposit,
            bg="#F1F5F9",
            fg=C_TEXT,
            hover="#E2E8F0",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=5,
        ).pack(side="left", padx=(0, 6))

        _make_button(
            action_bar,
            "Copy Phone Pay Text",
            self._copy_phonepe,
            bg="#F1F5F9",
            fg=C_TEXT,
            hover="#E2E8F0",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=5,
        ).pack(side="left", padx=(0, 6))

        _make_button(
            action_bar,
            "Clear Notes",
            self._clear_denominations,
            bg="#FEE2E2",
            fg="#991B1B",
            hover="#FECACA",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=5,
        ).pack(side="right")

        # ---- 3) Fluid Main Workspace (tighter vertical rhythm so ALL 13 rows fit!) ----
        main = tk.Frame(self, bg=C_BG, padx=12, pady=6)
        main.pack(fill="both", expand=True)

        # Row A: Compact Raw File Picker + Date Filter Card
        file_card = _make_card(main, pad=(10, 5))
        file_card.pack(fill="x", pady=(0, 5))
        fb = file_card.body
        tk.Label(fb, text="RAW REPORT", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 6))
        tk.Entry(
            fb,
            textvariable=self.raw_path_var,
            bg="#F8FAFC",
            fg=C_TEXT,
            relief="solid",
            bd=1,
            font=("Segoe UI", 8),
        ).pack(side="left", fill="x", expand=True, padx=(0, 8), ipady=2)

        tk.Label(fb, text="Date:", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 4))
        self.date_combo = ttk.Combobox(fb, textvariable=self.date_filter_var, values=["All Dates"], width=14, state="readonly")
        self.date_combo.pack(side="left", padx=(0, 8))
        self.date_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_date_filter_changed())

        _make_button(fb, "Auto-Latest", lambda: self._auto_detect_latest(silent=False), bg="#0F172A", hover="#334155", font=("Segoe UI", 8, "bold"), padx=10, pady=3).pack(side="left", padx=(0, 6))
        _make_button(fb, "Browse File...", self._browse_raw_file, bg=C_BLUE, hover=C_BLUE_H, font=("Segoe UI", 8, "bold"), padx=10, pady=3).pack(side="left")

        # Row B: 4 Compact Equal-Width KPI Metric Tiles
        kpi_row = tk.Frame(main, bg=C_BG)
        kpi_row.pack(fill="x", pady=(0, 5))
        for i in range(4):
            kpi_row.columnconfigure(i, weight=1, uniform="kpi")

        kpis = [
            ("REPORT DATE & BRANCH", self.kpi_date_var, self.kpi_date_sub, "#6366F1"),
            ("TODAY'S CASH", self.kpi_cash_var, self.kpi_cash_sub, "#10B981"),
            ("TOTAL BANK DEPOSIT", self.kpi_dep_var, self.kpi_dep_sub, "#0EA5E9"),
            ("PHONE PAY COLLECTION", self.kpi_phone_var, self.kpi_phone_sub, "#8B5CF6"),
        ]
        for idx, (title, val_var, sub_var, accent) in enumerate(kpis):
            wrap = tk.Frame(kpi_row, bg=C_BORDER, highlightthickness=0)
            wrap.grid(row=0, column=idx, sticky="nsew", padx=(0, 5 if idx < 3 else 0))
            inner = tk.Frame(wrap, bg=C_SURFACE)
            inner.pack(fill="both", expand=True, padx=1, pady=1)
            tk.Frame(inner, bg=accent, height=2).pack(fill="x")
            content = tk.Frame(inner, bg=C_SURFACE, padx=10, pady=4)
            content.pack(fill="both", expand=True)
            tk.Label(content, text=title, bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 7, "bold")).pack(anchor="w")
            tk.Label(content, textvariable=val_var, bg=C_SURFACE, fg=C_TEXT, font=("Segoe UI", 13, "bold")).pack(anchor="w")
            tk.Label(content, textvariable=sub_var, bg=C_SURFACE, fg=accent, font=("Segoe UI", 7, "bold")).pack(anchor="w")

        # Row C: Two Equal Side-by-Side Narration Cards (compact + scrollbar safety)
        nar_row = tk.Frame(main, bg=C_BG)
        nar_row.pack(fill="x", pady=(0, 5))
        nar_row.columnconfigure(0, weight=11, uniform="nar")
        nar_row.columnconfigure(1, weight=9, uniform="nar")

        # Left Card: Cash / Bank Deposit Section (includes Yesterday Cash & Receipt No.)
        cash_card = _make_card(nar_row, pad=(10, 5))
        cash_card.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        cb = cash_card.body

        c_hdr = tk.Frame(cb, bg=C_SURFACE)
        c_hdr.pack(fill="x", pady=(0, 3))
        tk.Label(c_hdr, text="●  CASH / BANK DEPOSIT  (Yesterday Cash Applies Here Only)", bg=C_SURFACE, fg="#059669", font=("Segoe UI", 8, "bold")).pack(side="left")
        _make_button(c_hdr, "Copy", self._copy_deposit, bg=C_PRIMARY, hover=C_PRIMARY_H, font=("Segoe UI", 7, "bold"), padx=9, pady=1).pack(side="right")

        inputs = tk.Frame(cb, bg=C_SURFACE)
        inputs.pack(fill="x", pady=(0, 3))
        tk.Label(inputs, text="Bank:", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 3))
        tk.Entry(inputs, textvariable=self.bank_var, width=12, bg="#F8FAFC", relief="solid", bd=1, font=("Segoe UI", 8)).pack(side="left", padx=(0, 8), ipady=1)

        tk.Label(inputs, text="Yesterday Cash:", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 3))
        tk.Entry(inputs, textvariable=self.yesterday_cash_var, width=9, bg="#FFFBEB", relief="solid", bd=1, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 8), ipady=1)

        tk.Label(inputs, text="Yesterday Rcpt:", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 3))
        tk.Entry(inputs, textvariable=self.yesterday_rcpt_var, bg="#FFFBEB", relief="solid", bd=1, font=("Segoe UI", 8)).pack(side="left", fill="x", expand=True, ipady=1)

        tk.Label(cb, textvariable=self.cash_calc_var, bg=C_SURFACE, fg="#047857", font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x", pady=(0, 2))
        dep_tframe = tk.Frame(cb, bg=C_SOFT_GREEN, bd=1, relief="solid")
        dep_tframe.pack(fill="x", expand=True)
        self.txt_deposit = tk.Text(
            dep_tframe,
            height=3,
            wrap="word",
            bg=C_SOFT_GREEN,
            fg=C_TEXT,
            font=("Consolas", 8, "bold"),
            relief="flat",
            highlightthickness=0,
            padx=6,
            pady=2,
        )
        dep_vsb = ttk.Scrollbar(dep_tframe, orient="vertical", command=self.txt_deposit.yview)
        self.txt_deposit.configure(yscrollcommand=dep_vsb.set)
        self.txt_deposit.pack(side="left", fill="both", expand=True)
        dep_vsb.pack(side="right", fill="y")

        # Right Card: Phone Pay Collection Section
        ph_card = _make_card(nar_row, pad=(10, 5))
        ph_card.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        pb = ph_card.body

        p_hdr = tk.Frame(pb, bg=C_SURFACE)
        p_hdr.pack(fill="x", pady=(0, 3))
        tk.Label(p_hdr, text="●  PHONE PAY COLLECTION  (Today Only)", bg=C_SURFACE, fg="#6D28D9", font=("Segoe UI", 8, "bold")).pack(side="left")
        _make_button(p_hdr, "Copy", self._copy_phonepe, bg=C_INDIGO, hover="#4338CA", font=("Segoe UI", 7, "bold"), padx=9, pady=1).pack(side="right")

        tk.Label(pb, textvariable=self.phone_calc_var, bg=C_SURFACE, fg="#6D28D9", font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x", pady=(0, 2))
        ph_tframe = tk.Frame(pb, bg=C_SOFT_VIOLET, bd=1, relief="solid")
        ph_tframe.pack(fill="both", expand=True)
        self.txt_phonepe = tk.Text(
            ph_tframe,
            height=4,
            wrap="word",
            bg=C_SOFT_VIOLET,
            fg=C_TEXT,
            font=("Consolas", 8, "bold"),
            relief="flat",
            highlightthickness=0,
            padx=6,
            pady=2,
        )
        ph_vsb = ttk.Scrollbar(ph_tframe, orient="vertical", command=self.txt_phonepe.yview)
        self.txt_phonepe.configure(yscrollcommand=ph_vsb.set)
        self.txt_phonepe.pack(side="left", fill="both", expand=True)
        ph_vsb.pack(side="right", fill="y")

        # Row D: Expanding Bottom Workspace (Left = Denomination Grid, Right = Live Reconciliation)
        work = tk.Frame(main, bg=C_BG)
        work.pack(fill="both", expand=True)
        work.columnconfigure(0, weight=7)
        work.columnconfigure(1, weight=3, minsize=270)
        work.rowconfigure(0, weight=1)

        # Left Panel: Full-width Denomination Tally Card (ALL rows fit + scrollbar fallback!)
        denom_card = _make_card(work, pad=(8, 5))
        denom_card.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        db = denom_card.body

        d_hdr = tk.Frame(db, bg=C_SURFACE)
        d_hdr.pack(fill="x", pady=(0, 3))
        tk.Label(d_hdr, text="CASH DENOMINATION TALLY", bg=C_SURFACE, fg=C_TEXT, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Label(d_hdr, text="  •  Enter/Arrows move down  •  Optional (can fill in Excel)", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 7)).pack(side="left")

        grid_wrap = tk.Frame(db, bg=C_SURFACE)
        grid_wrap.pack(fill="both", expand=True)
        self.denom_canvas = tk.Canvas(grid_wrap, bg=C_SURFACE, highlightthickness=0)
        self.denom_vsb = ttk.Scrollbar(grid_wrap, orient="vertical", command=self.denom_canvas.yview)
        self.denom_hsb = ttk.Scrollbar(grid_wrap, orient="horizontal", command=self.denom_canvas.xview)
        self.denom_inner = tk.Frame(self.denom_canvas, bg=C_SURFACE)
        self.denom_inner.bind("<Configure>", lambda _e: self.denom_canvas.configure(scrollregion=self.denom_canvas.bbox("all")))
        self._canvas_win = self.denom_canvas.create_window((0, 0), window=self.denom_inner, anchor="nw")
        self.denom_canvas.configure(xscrollcommand=self.denom_hsb.set, yscrollcommand=self.denom_vsb.set)
        self.denom_vsb.pack(side="right", fill="y")
        self.denom_hsb.pack(side="bottom", fill="x")
        self.denom_canvas.pack(side="left", fill="both", expand=True)
        self.denom_canvas.bind("<MouseWheel>", lambda e: self.denom_canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        tk.Label(
            self.denom_inner,
            text="Load a raw Collection Report file to populate CO denomination columns.",
            bg=C_SURFACE,
            fg=C_MUTED,
            font=("Segoe UI", 9),
        ).pack(padx=14, pady=24)

        # Right Panel: Live Reconciliation & Progress Bars (fills the previously wasted right space!)
        recon_card = _make_card(work, pad=(12, 8))
        recon_card.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        rb = recon_card.body

        r_hdr = tk.Frame(rb, bg=C_SURFACE)
        r_hdr.pack(fill="x", pady=(0, 6))
        tk.Label(r_hdr, text="LIVE RECONCILIATION", bg=C_SURFACE, fg=C_TEXT, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.badge_lbl = tk.Label(
            r_hdr,
            textvariable=self.recon_badge_var,
            bg="#E2E8F0",
            fg="#334155",
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=2,
        )
        self.badge_lbl.pack(side="right")

        # Mini stat row inside Reconciliation panel
        stats_box = tk.Frame(rb, bg="#F8FAFC", highlightbackground=C_BORDER_LIGHT, highlightthickness=1, padx=10, pady=6)
        stats_box.pack(fill="x", pady=(0, 8))
        for i, (lbl, var, clr) in enumerate([
            ("Counted", self.recon_counted_var, C_PURPLE),
            ("Expected", self.recon_expected_var, C_TEXT),
            ("Diff (+/-)", self.recon_diff_var, C_RED),
        ]):
            stats_box.columnconfigure(i, weight=1, uniform="rs")
            f = tk.Frame(stats_box, bg="#F8FAFC")
            f.grid(row=0, column=i, sticky="ew")
            tk.Label(f, text=lbl, bg="#F8FAFC", fg=C_MUTED, font=("Segoe UI", 7, "bold")).pack(anchor="center")
            lbl_w = tk.Label(f, textvariable=var, bg="#F8FAFC", fg=clr, font=("Segoe UI", 11, "bold"))
            lbl_w.pack(anchor="center")
            if lbl == "Diff (+/-)":
                self._recon_diff_widget = lbl_w

        # Scrollable/clean per-CO progress bars
        self.recon_list = tk.Frame(rb, bg=C_SURFACE)
        self.recon_list.pack(fill="both", expand=True)

    def _center_window(self) -> None:
        self.update_idletasks()
        w = min(self.winfo_width(), self.winfo_screenwidth() - 30)
        h = min(self.winfo_height(), self.winfo_screenheight() - 60)
        x = max(0, (self.winfo_screenwidth() - w) // 2)
        y = max(0, (self.winfo_screenheight() - h) // 2 - 12)
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ------------------------------------------------------------------
    # File Loading & Detection
    # ------------------------------------------------------------------

    def _browse_raw_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Raw Collection Report File",
            initialdir=str(_get_user_downloads_dir()),
            filetypes=[("Collection Report Files", "*.xls *.xlsx *.xlsm *.html *.htm *.csv"), ("All Files", "*.*")],
        )
        if path:
            self._load_raw_file(path)

    def _auto_detect_latest(self, silent: bool = False) -> None:
        dl = _get_user_downloads_dir()
        latest = _find_latest_collection_report(dl)
        if latest:
            self._load_raw_file(latest)
            self.status_var.set(f"Auto-detected latest report: {Path(latest).name}")
        elif not silent:
            messagebox.showinfo(APP_TITLE, f"No YYYYMMDD_CollectionReport file found in:\n{dl}")

    def _load_raw_file(self, path: str) -> None:
        self.raw_path_var.set(path)
        self.status_var.set(f"Reading {Path(path).name}...")

        def worker() -> None:
            try:
                parsed = parse_raw_file(path)
                self.after(0, lambda: self._on_loaded(parsed))
            except Exception as exc:
                self.after(0, lambda: messagebox.showerror(APP_TITLE, f"Could not read file:\n{exc}"))

        threading.Thread(target=worker, daemon=True).start()

    def _on_loaded(self, parsed: ParsedReport) -> None:
        self.raw_report = parsed
        dates = parsed.recovery_dates
        combo_vals = ["All Dates"] + dates if len(dates) > 1 else (dates or ["All Dates"])
        self.date_combo.configure(values=combo_vals)
        self.date_filter_var.set("All Dates" if len(dates) > 1 else (dates[0] if dates else "All Dates"))
        self._apply_date_view()

    def _on_date_filter_changed(self) -> None:
        if not self.raw_report:
            return
        self._apply_date_view()

    def _apply_date_view(self) -> None:
        if not self.raw_report:
            return
        dv = self.date_filter_var.get()
        if dv and dv != "All Dates" and dv in self.raw_report.recovery_dates:
            parsed = self.raw_report.filter_by_date(dv)
            d_label = dv
            d_sub = f"{parsed.branch_name}  •  {len(parsed.co_names)} COs  •  {len(parsed.records)} rows"
        else:
            parsed = self.raw_report
            dates = parsed.recovery_dates
            d_label = parsed.from_date or "—"
            d_note = f"{len(dates)} dates" if len(dates) > 1 else "1 date"
            d_sub = f"{parsed.branch_name}  •  {d_note}  •  {len(parsed.records)} rows"

        self.report = parsed
        self.bank_var.set(self.cfg.get("default_bank") or (f"MGB {parsed.branch_name}" if parsed.branch_name else "MGB BEED"))

        # Update KPI tiles
        self.kpi_date_var.set(d_label)
        self.kpi_date_sub.set(d_sub)
        self.kpi_cash_var.set(_fmt_money(parsed.cash_total))
        self.kpi_cash_sub.set(f"{len(parsed.cash_receipts)} unique cash receipt(s)")
        self.kpi_phone_var.set(_fmt_money(parsed.phonepe_total))
        self.kpi_phone_sub.set(f"{len(parsed.phonepe_receipts)} unique Phone Pay receipt(s)")

        self._build_denom_grid()
        self._refresh_narrations()
        self.status_var.set(
            f"Loaded {Path(parsed.source_path).name} [{dv}]  •  {len(parsed.records)} records  •  Grand Total {_fmt_money(parsed.cash_total + parsed.phonepe_total)}"
        )

    # ------------------------------------------------------------------
    # Dynamic Denomination Grid & Live Reconciliation Bars
    # ------------------------------------------------------------------

    def _open_settings(self) -> None:
        StaffSettingsDialog(self)

    def _active_staff_columns(self) -> list[tuple[str, str, float]]:
        """Return ordered list of (display_label, key, expected_cash) honoring saved Settings."""
        aliases: dict[str, str] = self.cfg.get("staff_aliases", {})
        hidden: set[str] = set(self.cfg.get("hidden_staff", []))
        custom: list[dict[str, str]] = self.cfg.get("custom_staff", [])
        order: list[str] = self.cfg.get("staff_order", [])

        available: dict[str, tuple[str, float]] = {}
        if self.report:
            for co in self.report.co_names:
                if co in hidden:
                    continue
                disp = aliases.get(co) or short_co_label(co)
                available[co] = (disp, self.report.co_cash_total(co))
        for item in custom:
            k = item.get("key", "")
            if k:
                disp = aliases.get(k) or item.get("name", "Staff")
                available[k] = (disp, 0.0)

        result: list[tuple[str, str, float]] = []
        seen: set[str] = set()
        for k in order:
            if k in available and k not in seen:
                d, e = available[k]
                result.append((d, k, e))
                seen.add(k)
        for k, (d, e) in available.items():
            if k not in seen:
                result.append((d, k, e))
        return result

    def _build_denom_grid(self) -> None:
        for w in self.denom_inner.winfo_children():
            w.destroy()
        for w in self.recon_list.winfo_children():
            w.destroy()

        self.denom_vars.clear()
        self.denom_entries.clear()
        self.cell_amt_labels.clear()
        self.col_total_labels.clear()
        self.col_diff_labels.clear()
        self.row_total_labels.clear()
        self.recon_widgets.clear()
        self._block_keys.clear()

        if not self.report:
            return

        y_cash = _parse_float(self.yesterday_cash_var.get())
        staff_cols = self._active_staff_columns()
        co_list = [
            (
                label,
                key,
                expected,
                "#FACC15" if i == len(staff_cols) - 1 else "#0EA5E9",
                "#0F172A",
            )
            for i, (label, key, expected) in enumerate(staff_cols)
        ]
        co_list.append(("Yesterday", "Yesterday", y_cash, "#FDE047", "#0F172A"))

        for b_idx, (label, key, expected, hdr_bg, hdr_fg) in enumerate(co_list):
            self._block_keys.append((label, key, expected))
            base_c = b_idx * 4  # 3 columns + 1 subtle spacer

            # Column spacer
            if b_idx > 0:
                tk.Frame(self.denom_inner, bg=C_SURFACE, width=8).grid(row=0, column=base_c - 1, rowspan=13)

            tk.Label(
                self.denom_inner,
                text=label,
                bg=hdr_bg,
                fg=hdr_fg,
                font=("Segoe UI", 8, "bold"),
                pady=2,
                bd=1,
                relief="solid",
            ).grid(row=0, column=base_c, columnspan=3, sticky="ew")

            vmap: dict[int, tk.StringVar] = {}
            amap: dict[int, tk.Label] = {}
            elist: list[tk.Entry] = []
            self.denom_vars[key] = vmap
            self.cell_amt_labels[key] = amap
            self.denom_entries[key] = elist

            for r_i, denom in enumerate(DENOMINATIONS):
                row = r_i + 1
                row_bg = "#FFFFFF" if r_i % 2 == 0 else "#F8FAFC"

                tk.Label(
                    self.denom_inner,
                    text=str(denom),
                    bg=row_bg,
                    fg=C_MUTED,
                    font=("Segoe UI", 8, "bold"),
                    width=5,
                    anchor="e",
                    padx=3,
                    bd=1,
                    relief="solid",
                ).grid(row=row, column=base_c, sticky="nsew")

                sv = tk.StringVar()
                sv.trace_add("write", lambda *_: self._recalc_grid())
                vmap[denom] = sv
                ent = tk.Entry(
                    self.denom_inner,
                    textvariable=sv,
                    width=6,
                    justify="center",
                    font=("Segoe UI", 8, "bold"),
                    bg="#FFFFFF",
                    fg=C_TEXT,
                    relief="solid",
                    bd=1,
                    highlightthickness=0,
                )
                ent.grid(row=row, column=base_c + 1, sticky="nsew", ipady=0)
                ent.bind("<Return>", lambda _e, k=key, idx=r_i: self._focus_next(k, idx))
                ent.bind("<Down>", lambda _e, k=key, idx=r_i: self._focus_next(k, idx))
                ent.bind("<Up>", lambda _e, k=key, idx=r_i: self._focus_prev(k, idx))
                elist.append(ent)

                al = tk.Label(
                    self.denom_inner,
                    text="0",
                    bg=row_bg,
                    fg="#64748B",
                    font=("Segoe UI", 8),
                    width=8,
                    anchor="e",
                    padx=3,
                    bd=1,
                    relief="solid",
                )
                al.grid(row=row, column=base_c + 2, sticky="nsew")
                amap[denom] = al

            # TOTAL / Exp / Diff footer rows (compact, ALL visible without clipping!)
            tk.Label(self.denom_inner, text="TOTAL", bg="#DC2626", fg="#FFFFFF", font=("Segoe UI", 7, "bold"), bd=1, relief="solid", pady=1).grid(
                row=10, column=base_c, columnspan=2, sticky="nsew"
            )
            tl = tk.Label(self.denom_inner, text="0", bg=C_PURPLE, fg="#FFFFFF", font=("Segoe UI", 7, "bold"), anchor="e", padx=3, bd=1, relief="solid")
            tl.grid(row=10, column=base_c + 2, sticky="nsew")
            self.col_total_labels[key] = tl

            tk.Label(self.denom_inner, text="Expected", bg="#F1F5F9", fg=C_MUTED, font=("Segoe UI", 7), bd=1, relief="solid", pady=1).grid(
                row=11, column=base_c, columnspan=2, sticky="nsew"
            )
            tk.Label(self.denom_inner, text=_fmt_money(expected), bg="#F1F5F9", fg=C_TEXT, font=("Segoe UI", 7, "bold"), anchor="e", padx=3, bd=1, relief="solid").grid(
                row=11, column=base_c + 2, sticky="nsew"
            )

            tk.Label(self.denom_inner, text="Diff", bg="#FFFFFF", fg=C_MUTED, font=("Segoe UI", 7), bd=1, relief="solid", pady=1).grid(
                row=12, column=base_c, columnspan=2, sticky="nsew"
            )
            dl = tk.Label(self.denom_inner, text="0", bg="#FFFFFF", fg=C_RED, font=("Segoe UI", 7, "bold"), anchor="e", padx=3, bd=1, relief="solid")
            dl.grid(row=12, column=base_c + 2, sticky="nsew")
            self.col_diff_labels[key] = dl

            # Right-side Live Reconciliation Progress Row
            row_f = tk.Frame(self.recon_list, bg=C_SURFACE, pady=4)
            row_f.pack(fill="x")
            top_l = tk.Frame(row_f, bg=C_SURFACE)
            top_l.pack(fill="x")
            tk.Label(top_l, text=label, bg=C_SURFACE, fg=C_TEXT, font=("Segoe UI", 8, "bold")).pack(side="left")
            rl = tk.Label(top_l, text=f"0 / {_fmt_money(expected)}", bg=C_SURFACE, fg=C_MUTED, font=("Segoe UI", 8))
            rl.pack(side="right")
            bar = tk.Canvas(row_f, height=8, bg="#E2E8F0", highlightthickness=0)
            bar.pack(fill="x", pady=(2, 0))
            bar.bind("<Configure>", lambda _e, k=key: self._draw_single_bar(k))
            self.recon_widgets[key] = (rl, bar, hdr_bg)

        # Final Grand TOTAL Denomination Column
        t_base = len(co_list) * 4
        tk.Frame(self.denom_inner, bg=C_SURFACE, width=8).grid(row=0, column=t_base - 1, rowspan=13)
        tk.Label(self.denom_inner, text="GRAND TOTAL", bg="#DC2626", fg="#FFFFFF", font=("Segoe UI", 8, "bold"), pady=2, bd=1, relief="solid").grid(
            row=0, column=t_base, columnspan=3, sticky="ew"
        )
        for r_i, denom in enumerate(DENOMINATIONS):
            row = r_i + 1
            tk.Label(self.denom_inner, text=str(denom), bg="#FFF7ED", fg=C_TEXT, font=("Segoe UI", 8, "bold"), width=5, anchor="e", padx=3, bd=1, relief="solid").grid(
                row=row, column=t_base, sticky="nsew"
            )
            lc = tk.Label(self.denom_inner, text="0", bg="#FFF7ED", fg=C_TEXT, font=("Segoe UI", 8, "bold"), width=5, bd=1, relief="solid")
            lc.grid(row=row, column=t_base + 1, sticky="nsew")
            la = tk.Label(self.denom_inner, text="0", bg="#FFF7ED", fg=C_TEXT, font=("Segoe UI", 8, "bold"), width=9, anchor="e", padx=3, bd=1, relief="solid")
            la.grid(row=row, column=t_base + 2, sticky="nsew")
            self.row_total_labels[denom] = (lc, la)

        tk.Label(self.denom_inner, text="TOTAL", bg="#DC2626", fg="#FFFFFF", font=("Segoe UI", 7, "bold"), bd=1, relief="solid", pady=1).grid(
            row=10, column=t_base, columnspan=2, sticky="nsew"
        )
        self.grand_total_lbl = tk.Label(self.denom_inner, text="0", bg=C_PURPLE, fg="#FFFFFF", font=("Segoe UI", 8, "bold"), anchor="e", padx=3, bd=1, relief="solid")
        self.grand_total_lbl.grid(row=10, column=t_base + 2, sticky="nsew")

        tk.Label(self.denom_inner, text="Exp. Deposit", bg="#F1F5F9", fg=C_MUTED, font=("Segoe UI", 7), bd=1, relief="solid", pady=1).grid(
            row=11, column=t_base, columnspan=2, sticky="nsew"
        )
        self.grand_exp_lbl = tk.Label(
            self.denom_inner,
            text=_fmt_money(self.report.cash_total + y_cash),
            bg="#F1F5F9",
            fg=C_TEXT,
            font=("Segoe UI", 7, "bold"),
            anchor="e",
            padx=3,
            bd=1,
            relief="solid",
        )
        self.grand_exp_lbl.grid(row=11, column=t_base + 2, sticky="nsew")

        tk.Label(self.denom_inner, text="Diff (+/-)", bg="#FFFFFF", fg=C_MUTED, font=("Segoe UI", 7), bd=1, relief="solid", pady=1).grid(
            row=12, column=t_base, columnspan=2, sticky="nsew"
        )
        self.grand_diff_lbl = tk.Label(self.denom_inner, text="0", bg="#FFFFFF", fg=C_RED, font=("Segoe UI", 7, "bold"), anchor="e", padx=3, bd=1, relief="solid")
        self.grand_diff_lbl.grid(row=12, column=t_base + 2, sticky="nsew")

        # Tip inside Reconciliation panel
        tip = tk.Frame(self.recon_list, bg=C_SOFT_BLUE, highlightbackground="#BFDBFE", highlightthickness=1, padx=8, pady=6)
        tip.pack(fill="x", side="bottom", pady=(8, 0))
        tk.Label(
            tip,
            text="Tip: All Excel formulas (=SUM, =B*C) are live even if you leave note counts blank and fill them later in Excel.",
            bg=C_SOFT_BLUE,
            fg="#1E40AF",
            font=("Segoe UI", 7),
            wraplength=245,
            justify="left",
        ).pack(anchor="w")

        self._recalc_grid()

    def _focus_next(self, key: str, idx: int) -> None:
        elist = self.denom_entries.get(key, [])
        if idx + 1 < len(elist):
            elist[idx + 1].focus_set()
            elist[idx + 1].select_range(0, "end")

    def _focus_prev(self, key: str, idx: int) -> None:
        elist = self.denom_entries.get(key, [])
        if idx - 1 >= 0:
            elist[idx - 1].focus_set()
            elist[idx - 1].select_range(0, "end")

    def _draw_single_bar(self, key: str) -> None:
        if key not in self.recon_widgets or not self.report:
            return
        rl, bar, color = self.recon_widgets[key]
        expected = next((exp for _l, k, exp in self._block_keys if k == key), 0.0)
        counted = sum(d * _parse_int(self.denom_vars[key][d].get()) for d in DENOMINATIONS)
        rl.configure(text=f"{_fmt_money(counted)} / {_fmt_money(expected)}")
        bar.delete("all")
        w = max(1, bar.winfo_width())
        pct = 0.0 if expected <= 0 else min(1.0, counted / expected)
        if pct > 0:
            fill = "#10B981" if abs(counted - expected) < 1e-6 else ("#F59E0B" if counted > expected else color)
            bar.create_rectangle(0, 0, int(w * pct), 8, fill=fill, width=0)

    def _on_yesterday_cash_changed(self) -> None:
        self._refresh_narrations()
        if self.report:
            y_cash = _parse_float(self.yesterday_cash_var.get())
            self._block_keys = [(lbl, k, y_cash if k == "Yesterday" else exp) for lbl, k, exp in self._block_keys]
            if self.grand_exp_lbl:
                self.grand_exp_lbl.configure(text=_fmt_money(self.report.cash_total + y_cash))
            self._recalc_grid()

    def _recalc_grid(self) -> None:
        if not self.report or not self._block_keys:
            return
        row_cnts = {d: 0 for d in DENOMINATIONS}
        grand_amt = 0
        for _lbl, key, expected in self._block_keys:
            col_sum = 0
            for d in DENOMINATIONS:
                cnt = _parse_int(self.denom_vars[key][d].get())
                amt = d * cnt
                row_cnts[d] += cnt
                col_sum += amt
                self.cell_amt_labels[key][d].configure(
                    text=_fmt_money(amt) if amt else "0",
                    fg=C_TEXT if amt else "#94A3B8",
                )
            grand_amt += col_sum
            self.col_total_labels[key].configure(text=_fmt_money(col_sum))
            diff = col_sum - expected
            dl = self.col_diff_labels[key]
            dl.configure(
                text=f"{'+' if diff > 0 else ''}{_fmt_money(diff)}",
                fg=C_PRIMARY if abs(diff) < 1e-6 else ("#D97706" if diff > 0 else C_RED),
            )
            self._draw_single_bar(key)

        for d in DENOMINATIONS:
            lc, la = self.row_total_labels[d]
            lc.configure(text=str(row_cnts[d]))
            la.configure(text=_fmt_money(d * row_cnts[d]))

        y_cash = _parse_float(self.yesterday_cash_var.get())
        exp_dep = self.report.cash_total + y_cash
        gdiff = grand_amt - exp_dep
        gcolor = C_PRIMARY if abs(gdiff) < 1e-6 else ("#D97706" if gdiff > 0 else C_RED)

        if self.grand_total_lbl:
            self.grand_total_lbl.configure(text=_fmt_money(grand_amt))
        if self.grand_diff_lbl:
            self.grand_diff_lbl.configure(text=f"{'+' if gdiff > 0 else ''}{_fmt_money(gdiff)}", fg=gcolor)

        self.recon_counted_var.set(_fmt_money(grand_amt))
        self.recon_expected_var.set(_fmt_money(exp_dep))
        self.recon_diff_var.set(f"{'+' if gdiff > 0 else ''}{_fmt_money(gdiff)}")
        if hasattr(self, "_recon_diff_widget"):
            self._recon_diff_widget.configure(fg=gcolor)

        if grand_amt == 0 and exp_dep > 0:
            self.recon_badge_var.set("NOT COUNTED")
            self.badge_lbl.configure(bg="#E2E8F0", fg="#334155")
        elif abs(gdiff) < 1e-6:
            self.recon_badge_var.set("BALANCED ✓")
            self.badge_lbl.configure(bg="#DCFCE7", fg="#166534")
        elif gdiff > 0:
            self.recon_badge_var.set("EXCESS")
            self.badge_lbl.configure(bg="#FEF3C7", fg="#92400E")
        else:
            self.recon_badge_var.set("SHORT")
            self.badge_lbl.configure(bg="#FEE2E2", fg="#991B1B")

    def _clear_denominations(self) -> None:
        for vmap in self.denom_vars.values():
            for sv in vmap.values():
                sv.set("")

    def _collect_denominations(self) -> dict[str, dict[int, int]]:
        return {
            key: {d: _parse_int(sv.get()) for d, sv in vmap.items() if _parse_int(sv.get()) > 0}
            for key, vmap in self.denom_vars.items()
        }

    # ------------------------------------------------------------------
    # Narrations & Copy
    # ------------------------------------------------------------------

    def _refresh_narrations(self) -> None:
        if not self.report:
            return
        y_cash = _parse_float(self.yesterday_cash_var.get())
        y_rcpt = self.yesterday_rcpt_var.get().strip()
        dep_total = round(self.report.cash_total + y_cash, 2)

        self.kpi_dep_var.set(_fmt_money(dep_total))
        self.kpi_dep_sub.set(f"Cash {_fmt_money(self.report.cash_total)} + Yest {_fmt_money(y_cash)}" if y_cash > 0 else "Today's cash deposit")

        if y_cash > 0 or y_rcpt:
            extra = f"  •  Yest Rcpt: {y_rcpt}" if y_rcpt else ""
            self.cash_calc_var.set(f"Today: {_fmt_money(self.report.cash_total)} + Yesterday: {_fmt_money(y_cash)} = Deposit: {_fmt_money(dep_total)}{extra}")
        else:
            self.cash_calc_var.set(f"Today Cash: {_fmt_money(self.report.cash_total)}  •  Bank Deposit: {_fmt_money(dep_total)}")
        self.phone_calc_var.set(f"Today Phone Pay: {_fmt_money(self.report.phonepe_total)}  •  {len(self.report.phonepe_receipts)} receipt(s)")

        dep = build_bank_deposit_text(self.report, self.bank_var.get(), y_cash, y_rcpt)
        ph = build_phonepe_text(self.report)
        self.txt_deposit.delete("1.0", "end")
        self.txt_deposit.insert("1.0", dep)
        self.txt_phonepe.delete("1.0", "end")
        self.txt_phonepe.insert("1.0", ph)

    def _copy_text(self, text: str, label: str) -> None:
        if not text.strip():
            return
        self.clipboard_clear()
        self.clipboard_append(text.strip())
        self.status_var.set(f"✓ Copied {label} to clipboard!")

    def _copy_deposit(self) -> None:
        self._copy_text(self.txt_deposit.get("1.0", "end"), "Bank Deposit text")

    def _copy_phonepe(self) -> None:
        self._copy_text(self.txt_phonepe.get("1.0", "end"), "Phone Pay text")

    # ------------------------------------------------------------------
    # Excel Export
    # ------------------------------------------------------------------

    def _run_open_temp(self) -> None:
        if not self.report:
            messagebox.showwarning(APP_TITLE, "Please load a raw Collection Report file first.")
            return
        temp_dir = Path(tempfile.gettempdir()) / "DailyDepositTemp" / datetime.now().strftime("%Y%m%d_%H%M%S")
        opts = DepositOptions(
            output_dir=str(temp_dir),
            bank_label=self.bank_var.get().strip(),
            yesterday_cash=_parse_float(self.yesterday_cash_var.get()),
            yesterday_receipts=self.yesterday_rcpt_var.get().strip(),
            denominations=self._collect_denominations(),
            staff_columns=self._active_staff_columns(),
        )
        try:
            res = generate_deposit_excel(self.report, opts)
            self.last_output_path = res["path"]
            _open_path(res["path"])
            self.status_var.set(f"Opened temp sheet: {Path(res['path']).name}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not generate Excel file:\n{exc}")

    def _run_save_as(self) -> None:
        if not self.report:
            messagebox.showwarning(APP_TITLE, "Please load a raw Collection Report file first.")
            return
        path = filedialog.asksaveasfilename(
            title="Save Daily Deposit Sheet",
            defaultextension=".xlsx",
            initialdir=str(_get_user_downloads_dir()),
            initialfile=f"DailyDepositSheet_{datetime.now().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        opts = DepositOptions(
            output_dir=str(Path(path).parent),
            bank_label=self.bank_var.get().strip(),
            yesterday_cash=_parse_float(self.yesterday_cash_var.get()),
            yesterday_receipts=self.yesterday_rcpt_var.get().strip(),
            denominations=self._collect_denominations(),
            staff_columns=self._active_staff_columns(),
            filename=Path(path).name,
        )
        try:
            res = generate_deposit_excel(self.report, opts)
            self.last_output_path = res["path"]
            _open_path(res["path"])
            self.status_var.set(f"Saved and opened: {Path(res['path']).name}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not save Excel file:\n{exc}")


def main() -> None:
    _enable_hidpi()
    initial = sys.argv[1] if len(sys.argv) > 1 else None
    app = DailyDepositApp(initial_file=initial)
    app.mainloop()


if __name__ == "__main__":
    main()
