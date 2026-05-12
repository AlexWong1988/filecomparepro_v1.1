#!/usr/bin/env python3
"""
FileCompare Pro v1.1
Portable file comparison tool for Windows 11
Supports: Excel (.xlsx/.xls/.csv), Text, JSON, XML, Markdown, Code files
"""

import os
import sys
import subprocess
import json
import csv
import difflib
import hashlib
import tempfile
import traceback
from datetime import datetime
from pathlib import Path

# ─── Auto-install dependencies ──────────────────────────────────────────────
# Users can just double-click — no separate pip install needed.

def _ensure_package(package_name, import_name=None):
    """Install a package if it's not already available."""
    import_name = import_name or package_name
    try:
        __import__(import_name)
    except ImportError:
        print(f"[FileCompare Pro] Installing {package_name}...")
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", package_name, "--quiet"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            print(f"[FileCompare Pro] {package_name} installed successfully.")
        except subprocess.CalledProcessError:
            # Retry without --quiet so user can see what went wrong
            print(f"[FileCompare Pro] Retrying {package_name} install (verbose)...")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", package_name]
            )

try:
    _ensure_package("customtkinter")
    _ensure_package("openpyxl")
except Exception as e:
    # If pip itself is broken, show a helpful message
    print(f"\n[FileCompare Pro] Failed to install dependencies: {e}")
    print("Please run manually:  pip install customtkinter openpyxl")
    input("Press Enter to exit...")
    sys.exit(1)

# ─── Now safe to import ─────────────────────────────────────────────────────

import customtkinter as ctk
from tkinter import filedialog, messagebox
import tkinter as tk

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ─── App Config ──────────────────────────────────────────────────────────────

APP_NAME = "FileCompare Pro"
APP_VERSION = "1.1"
WINDOW_WIDTH = 1400
WINDOW_HEIGHT = 850

COLORS = {
    "bg_dark":       "#0F1923",
    "bg_panel":      "#15232F",
    "bg_card":       "#1B2D3D",
    "bg_input":      "#1E3346",
    "border":        "#2A4A5F",
    "border_light":  "#3A6A8F",
    "accent":        "#00D4AA",
    "accent_hover":  "#00E8BC",
    "accent_dim":    "#008F72",
    "warn":          "#FF6B6B",
    "warn_bg":       "#3D1F1F",
    "add":           "#4ADE80",
    "add_bg":        "#1A3D2A",
    "del":           "#F87171",
    "del_bg":        "#3D1A1A",
    "mod":           "#FBBF24",
    "mod_bg":        "#3D3310",
    "text":          "#E8F0F8",
    "text_dim":      "#8BA4B8",
    "text_muted":    "#5A7A90",
    "white":         "#FFFFFF",
    "identical":     "#34D399",
}

SUPPORTED_EXTENSIONS = {
    "Excel":   [".xlsx", ".xls"],
    "CSV":     [".csv", ".tsv"],
    "Text":    [".txt", ".log", ".md", ".rst"],
    "JSON":    [".json"],
    "XML":     [".xml"],
    "Config":  [".ini", ".cfg", ".conf", ".yaml", ".yml", ".toml", ".env", ".properties"],
    "Code":    [".py", ".js", ".ts", ".java", ".cs", ".cpp", ".c", ".h", ".go",
                ".rs", ".rb", ".php", ".swift", ".kt", ".r", ".sql", ".sh", ".bat",
                ".ps1", ".html", ".css", ".scss", ".less", ".jsx", ".tsx", ".vue"],
}

ALL_EXTENSIONS = []
for exts in SUPPORTED_EXTENSIONS.values():
    ALL_EXTENSIONS.extend(exts)

FILETYPES = [("All Supported", " ".join(f"*{e}" for e in ALL_EXTENSIONS))]
for cat, exts in SUPPORTED_EXTENSIONS.items():
    FILETYPES.append((f"{cat} Files", " ".join(f"*{e}" for e in exts)))
FILETYPES.append(("All Files", "*.*"))


# ─── Comparison Engine ──────────────────────────────────────────────────────

class FileComparator:
    """Core comparison engine supporting multiple file types."""

    @staticmethod
    def file_hash(filepath):
        h = hashlib.sha256()
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                h.update(chunk)
        return h.hexdigest()

    @staticmethod
    def file_meta(filepath):
        stat = os.stat(filepath)
        return {
            "name": os.path.basename(filepath),
            "size": stat.st_size,
            "modified": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            "ext": Path(filepath).suffix.lower(),
        }

    @staticmethod
    def detect_type(filepath):
        ext = Path(filepath).suffix.lower()
        for cat, exts in SUPPORTED_EXTENSIONS.items():
            if ext in exts:
                return cat
        return "Text"

    @staticmethod
    def compare_text(file1, file2):
        try:
            with open(file1, "r", encoding="utf-8", errors="replace") as f:
                lines1 = f.readlines()
            with open(file2, "r", encoding="utf-8", errors="replace") as f:
                lines2 = f.readlines()
        except Exception as e:
            return {"error": str(e)}

        matcher = difflib.SequenceMatcher(None, lines1, lines2)
        side_by_side = []
        stats = {"added": 0, "deleted": 0, "modified": 0, "unchanged": 0}

        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == "equal":
                for i in range(i2 - i1):
                    side_by_side.append({
                        "type": "equal",
                        "line_left": i1 + i + 1,
                        "line_right": j1 + i + 1,
                        "left": lines1[i1 + i].rstrip("\n\r"),
                        "right": lines2[j1 + i].rstrip("\n\r"),
                    })
                    stats["unchanged"] += 1
            elif tag == "replace":
                max_len = max(i2 - i1, j2 - j1)
                for i in range(max_len):
                    left = lines1[i1 + i].rstrip("\n\r") if i < (i2 - i1) else ""
                    right = lines2[j1 + i].rstrip("\n\r") if i < (j2 - j1) else ""
                    left_num = (i1 + i + 1) if i < (i2 - i1) else None
                    right_num = (j1 + i + 1) if i < (j2 - j1) else None
                    side_by_side.append({
                        "type": "modified",
                        "line_left": left_num,
                        "line_right": right_num,
                        "left": left,
                        "right": right,
                    })
                    stats["modified"] += 1
            elif tag == "delete":
                for i in range(i2 - i1):
                    side_by_side.append({
                        "type": "deleted",
                        "line_left": i1 + i + 1,
                        "line_right": None,
                        "left": lines1[i1 + i].rstrip("\n\r"),
                        "right": "",
                    })
                    stats["deleted"] += 1
            elif tag == "insert":
                for i in range(j2 - j1):
                    side_by_side.append({
                        "type": "added",
                        "line_left": None,
                        "line_right": j1 + i + 1,
                        "left": "",
                        "right": lines2[j1 + i].rstrip("\n\r"),
                    })
                    stats["added"] += 1

        return {
            "type": "text",
            "side_by_side": side_by_side,
            "stats": stats,
            "total_left": len(lines1),
            "total_right": len(lines2),
        }

    @staticmethod
    def compare_json(file1, file2):
        try:
            with open(file1, "r", encoding="utf-8") as f:
                data1 = json.load(f)
            with open(file2, "r", encoding="utf-8") as f:
                data2 = json.load(f)
        except json.JSONDecodeError as e:
            return {"error": f"JSON parse error: {e}"}
        except Exception as e:
            return {"error": str(e)}

        text1 = json.dumps(data1, indent=2, ensure_ascii=False, sort_keys=True)
        text2 = json.dumps(data2, indent=2, ensure_ascii=False, sort_keys=True)

        tmp1 = tmp2 = None
        try:
            with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False, encoding="utf-8") as t1:
                t1.write(text1)
                tmp1 = t1.name
            with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False, encoding="utf-8") as t2:
                t2.write(text2)
                tmp2 = t2.name
            result = FileComparator.compare_text(tmp1, tmp2)
        finally:
            if tmp1 and os.path.exists(tmp1):
                os.unlink(tmp1)
            if tmp2 and os.path.exists(tmp2):
                os.unlink(tmp2)

        result["type"] = "json"
        return result

    @staticmethod
    def compare_csv(file1, file2):
        try:
            def read_csv(fp):
                ext = Path(fp).suffix.lower()
                delimiter = "\t" if ext == ".tsv" else ","
                with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                    reader = csv.reader(f, delimiter=delimiter)
                    return [row for row in reader]

            rows1 = read_csv(file1)
            rows2 = read_csv(file2)
        except Exception as e:
            return {"error": str(e)}

        max_cols = max(
            max((len(r) for r in rows1), default=0),
            max((len(r) for r in rows2), default=0),
        )
        max_rows = max(len(rows1), len(rows2))

        cells = []
        stats = {"added": 0, "deleted": 0, "modified": 0, "unchanged": 0}

        for r in range(max_rows):
            row_cells = []
            for c in range(max_cols):
                val1 = rows1[r][c] if r < len(rows1) and c < len(rows1[r]) else None
                val2 = rows2[r][c] if r < len(rows2) and c < len(rows2[r]) else None

                if val1 == val2:
                    row_cells.append({"type": "equal", "left": val1 or "", "right": val2 or ""})
                    if val1 is not None:
                        stats["unchanged"] += 1
                elif val1 is None:
                    row_cells.append({"type": "added", "left": "", "right": val2 or ""})
                    stats["added"] += 1
                elif val2 is None:
                    row_cells.append({"type": "deleted", "left": val1 or "", "right": ""})
                    stats["deleted"] += 1
                else:
                    row_cells.append({"type": "modified", "left": val1, "right": val2})
                    stats["modified"] += 1
            cells.append(row_cells)

        return {
            "type": "csv",
            "cells": cells,
            "stats": stats,
            "rows_left": len(rows1),
            "rows_right": len(rows2),
            "cols": max_cols,
        }

    @staticmethod
    def compare_excel(file1, file2, sheet1=None, sheet2=None):
        if not HAS_OPENPYXL:
            return {"error": "openpyxl not installed.\nRun: pip install openpyxl"}
        try:
            wb1 = openpyxl.load_workbook(file1, data_only=True)
            wb2 = openpyxl.load_workbook(file2, data_only=True)
        except Exception as e:
            return {"error": f"Excel read error: {e}"}

        sheets1 = wb1.sheetnames
        sheets2 = wb2.sheetnames

        ws1 = wb1[sheet1] if sheet1 and sheet1 in sheets1 else wb1.active
        ws2 = wb2[sheet2] if sheet2 and sheet2 in sheets2 else wb2.active

        max_row = max(ws1.max_row or 1, ws2.max_row or 1)
        max_col = max(ws1.max_column or 1, ws2.max_column or 1)

        cells = []
        stats = {"added": 0, "deleted": 0, "modified": 0, "unchanged": 0}

        for r in range(1, max_row + 1):
            row_cells = []
            for c in range(1, max_col + 1):
                v1 = ws1.cell(row=r, column=c).value
                v2 = ws2.cell(row=r, column=c).value

                s1 = str(v1) if v1 is not None else ""
                s2 = str(v2) if v2 is not None else ""

                if v1 == v2:
                    row_cells.append({"type": "equal", "left": s1, "right": s2})
                    if v1 is not None:
                        stats["unchanged"] += 1
                elif v1 is None:
                    row_cells.append({"type": "added", "left": "", "right": s2})
                    stats["added"] += 1
                elif v2 is None:
                    row_cells.append({"type": "deleted", "left": s1, "right": ""})
                    stats["deleted"] += 1
                else:
                    row_cells.append({"type": "modified", "left": s1, "right": s2})
                    stats["modified"] += 1
            cells.append(row_cells)

        wb1.close()
        wb2.close()

        return {
            "type": "excel",
            "cells": cells,
            "stats": stats,
            "rows_left": ws1.max_row or 0,
            "rows_right": ws2.max_row or 0,
            "cols": max_col,
            "sheets_left": sheets1,
            "sheets_right": sheets2,
            "active_left": ws1.title,
            "active_right": ws2.title,
        }

    @staticmethod
    def compare_xml(file1, file2):
        try:
            import xml.dom.minidom as minidom
            with open(file1, "r", encoding="utf-8") as f:
                dom1 = minidom.parseString(f.read())
            with open(file2, "r", encoding="utf-8") as f:
                dom2 = minidom.parseString(f.read())
            text1 = dom1.toprettyxml(indent="  ")
            text2 = dom2.toprettyxml(indent="  ")
        except Exception:
            return FileComparator.compare_text(file1, file2)

        tmp1 = tmp2 = None
        try:
            with tempfile.NamedTemporaryFile(mode="w", suffix=".xml", delete=False, encoding="utf-8") as t1:
                t1.write(text1)
                tmp1 = t1.name
            with tempfile.NamedTemporaryFile(mode="w", suffix=".xml", delete=False, encoding="utf-8") as t2:
                t2.write(text2)
                tmp2 = t2.name
            result = FileComparator.compare_text(tmp1, tmp2)
        finally:
            if tmp1 and os.path.exists(tmp1):
                os.unlink(tmp1)
            if tmp2 and os.path.exists(tmp2):
                os.unlink(tmp2)

        result["type"] = "xml"
        return result

    @staticmethod
    def compare(file1, file2, **kwargs):
        ftype = FileComparator.detect_type(file1)
        if ftype == "Excel":
            return FileComparator.compare_excel(file1, file2, **kwargs)
        elif ftype == "CSV":
            return FileComparator.compare_csv(file1, file2)
        elif ftype == "JSON":
            return FileComparator.compare_json(file1, file2)
        elif ftype == "XML":
            return FileComparator.compare_xml(file1, file2)
        else:
            return FileComparator.compare_text(file1, file2)


# ─── GUI Application ────────────────────────────────────────────────────────

class FileCompareApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("dark-blue")

        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.minsize(1000, 600)

        # Try to set icon (optional)
        try:
            icon_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "icon.ico")
            if os.path.exists(icon_path):
                self.iconbitmap(icon_path)
        except Exception:
            pass

        self.configure(fg_color=COLORS["bg_dark"])

        self.file1_path = tk.StringVar()
        self.file2_path = tk.StringVar()
        self.result = None
        self.diff_positions = []
        self.current_diff_idx = -1

        # Scroll sync guard to prevent infinite recursion
        self._syncing_scroll = False

        # Widget references (set during render, None when not active)
        self.text_left = None
        self.text_right = None
        self.text_diff_frame = None
        self.grid_diff_frame = None
        self._tooltip_win = None
        self._grid_canvas = None

        self._build_ui()

    # ── Helpers ──

    @staticmethod
    def _fmt_size(size):
        for unit in ("B", "KB", "MB", "GB"):
            if size < 1024:
                return f"{size:.1f} {unit}"
            size /= 1024
        return f"{size:.1f} TB"

    @staticmethod
    def _esc(s):
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    # ── Build UI ──

    def _build_ui(self):
        # ── Top bar ──
        top_bar = ctk.CTkFrame(self, fg_color=COLORS["bg_panel"], corner_radius=0, height=56)
        top_bar.pack(fill="x")
        top_bar.pack_propagate(False)

        ctk.CTkLabel(top_bar, text=f"⬡  {APP_NAME}",
                      font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
                      text_color=COLORS["accent"]).pack(side="left", padx=20)

        ctk.CTkLabel(top_bar, text=f"v{APP_VERSION}",
                      font=ctk.CTkFont(size=11),
                      text_color=COLORS["text_muted"]).pack(side="left", padx=(0, 10))

        self.btn_export = ctk.CTkButton(top_bar, text="📄 Export Report", width=130,
                                         fg_color=COLORS["bg_card"], hover_color=COLORS["border"],
                                         text_color=COLORS["text_dim"], font=ctk.CTkFont(size=12),
                                         command=self._export_report, state="disabled")
        self.btn_export.pack(side="right", padx=10, pady=10)

        ctk.CTkButton(top_bar, text="⇄  Swap Files", width=120,
                       fg_color=COLORS["bg_card"], hover_color=COLORS["border"],
                       text_color=COLORS["text_dim"], font=ctk.CTkFont(size=12),
                       command=self._swap_files).pack(side="right", padx=5, pady=10)

        # ── File picker section ──
        picker_frame = ctk.CTkFrame(self, fg_color=COLORS["bg_dark"], corner_radius=0)
        picker_frame.pack(fill="x", padx=20, pady=(12, 6))

        self._build_file_picker(picker_frame, "FILE A  (Original / Left)",
                                 self.file1_path, 1, side="left", padx=(0, 6))
        self._build_file_picker(picker_frame, "FILE B  (Modified / Right)",
                                 self.file2_path, 2, side="right", padx=(6, 0))

        # ── Action bar ──
        action_frame = ctk.CTkFrame(self, fg_color=COLORS["bg_dark"], corner_radius=0)
        action_frame.pack(fill="x", padx=20, pady=(4, 6))

        # Sheet selectors (hidden by default)
        self.sheet_frame = ctk.CTkFrame(action_frame, fg_color="transparent")
        self.sheet_frame.pack(side="left", padx=(0, 10))

        self.sheet1_var = tk.StringVar()
        self.sheet2_var = tk.StringVar()
        self.sheet1_label = ctk.CTkLabel(self.sheet_frame, text="Sheet A:",
                                          font=ctk.CTkFont(size=11), text_color=COLORS["text_dim"])
        self.sheet1_combo = ctk.CTkComboBox(self.sheet_frame, variable=self.sheet1_var,
                                             values=[""], width=160, height=36,
                                             fg_color=COLORS["bg_input"], border_color=COLORS["border"],
                                             button_color=COLORS["accent_dim"],
                                             dropdown_fg_color=COLORS["bg_card"],
                                             font=ctk.CTkFont(size=12))
        self.sheet2_label = ctk.CTkLabel(self.sheet_frame, text="Sheet B:",
                                          font=ctk.CTkFont(size=11), text_color=COLORS["text_dim"])
        self.sheet2_combo = ctk.CTkComboBox(self.sheet_frame, variable=self.sheet2_var,
                                             values=[""], width=160, height=36,
                                             fg_color=COLORS["bg_input"], border_color=COLORS["border"],
                                             button_color=COLORS["accent_dim"],
                                             dropdown_fg_color=COLORS["bg_card"],
                                             font=ctk.CTkFont(size=12))

        # Compare button
        self.btn_compare = ctk.CTkButton(action_frame, text="▶  COMPARE NOW", width=200, height=42,
                                          fg_color=COLORS["accent"], hover_color=COLORS["accent_hover"],
                                          text_color=COLORS["bg_dark"],
                                          font=ctk.CTkFont(size=14, weight="bold"),
                                          corner_radius=8, command=self._run_comparison)
        self.btn_compare.pack(side="left", padx=(0, 10))

        # Filter
        self.show_unchanged = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(action_frame, text="Show unchanged", variable=self.show_unchanged,
                         fg_color=COLORS["accent_dim"], hover_color=COLORS["accent"],
                         text_color=COLORS["text_dim"], font=ctk.CTkFont(size=11),
                         command=self._apply_filter).pack(side="left", padx=10)

        # Diff nav
        nav_frame = ctk.CTkFrame(action_frame, fg_color="transparent")
        nav_frame.pack(side="right")

        self.diff_count_label = ctk.CTkLabel(nav_frame, text="",
                                              font=ctk.CTkFont(size=11),
                                              text_color=COLORS["text_muted"])
        self.diff_count_label.pack(side="left", padx=5)

        self.btn_prev_diff = ctk.CTkButton(nav_frame, text="▲ Prev", width=70, height=30,
                                            fg_color=COLORS["bg_card"], hover_color=COLORS["border"],
                                            text_color=COLORS["text_dim"], font=ctk.CTkFont(size=11),
                                            command=self._prev_diff, state="disabled")
        self.btn_prev_diff.pack(side="left", padx=2)

        self.btn_next_diff = ctk.CTkButton(nav_frame, text="▼ Next", width=70, height=30,
                                            fg_color=COLORS["bg_card"], hover_color=COLORS["border"],
                                            text_color=COLORS["text_dim"], font=ctk.CTkFont(size=11),
                                            command=self._next_diff, state="disabled")
        self.btn_next_diff.pack(side="left", padx=2)

        # ── Stats bar ──
        self.stats_frame = ctk.CTkFrame(self, fg_color=COLORS["bg_panel"], corner_radius=8, height=48)
        self.stats_frame.pack(fill="x", padx=20, pady=(0, 6))
        self.stats_frame.pack_propagate(False)

        stats_inner = ctk.CTkFrame(self.stats_frame, fg_color="transparent")
        stats_inner.pack(fill="x", padx=16, pady=8)

        self.lbl_status = ctk.CTkLabel(stats_inner, text="Ready — Select two files to compare",
                                        font=ctk.CTkFont(size=12), text_color=COLORS["text_dim"])
        self.lbl_status.pack(side="left")

        self._stat_labels = {}
        for key, icon, color in [
            ("unchanged", "═", COLORS["text_muted"]),
            ("modified",  "≠", COLORS["mod"]),
            ("added",     "+", COLORS["add"]),
            ("deleted",   "−", COLORS["del"]),
        ]:
            lbl = ctk.CTkLabel(stats_inner, text="", font=ctk.CTkFont(size=12, weight="bold"),
                                text_color=color)
            lbl.pack(side="right", padx=(12, 0))
            self._stat_labels[key] = (lbl, icon)

        self.hash_label = ctk.CTkLabel(stats_inner, text="", font=ctk.CTkFont(size=10),
                                        text_color=COLORS["text_muted"])
        self.hash_label.pack(side="right", padx=(20, 0))

        # ── Result area ──
        self.result_frame = ctk.CTkFrame(self, fg_color=COLORS["bg_dark"], corner_radius=0)
        self.result_frame.pack(fill="both", expand=True, padx=20, pady=(0, 12))

        # Welcome screen
        self.welcome_frame = ctk.CTkFrame(self.result_frame, fg_color=COLORS["bg_card"],
                                           corner_radius=12, border_width=1, border_color=COLORS["border"])
        self.welcome_frame.pack(fill="both", expand=True)

        welcome_inner = ctk.CTkFrame(self.welcome_frame, fg_color="transparent")
        welcome_inner.place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(welcome_inner, text="⬡", font=ctk.CTkFont(size=64),
                      text_color=COLORS["accent_dim"]).pack(pady=(0, 10))
        ctk.CTkLabel(welcome_inner, text="FileCompare Pro",
                      font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"),
                      text_color=COLORS["text"]).pack()
        ctk.CTkLabel(welcome_inner, text="Compare Excel, CSV, Text, JSON, XML, Config & Code files",
                      font=ctk.CTkFont(size=13), text_color=COLORS["text_dim"]).pack(pady=(6, 20))

        badge_frame = ctk.CTkFrame(welcome_inner, fg_color="transparent")
        badge_frame.pack()
        for b in ["XLSX", "CSV", "JSON", "XML", "TXT", "PY", "MD", "INI", "SQL", "HTML"]:
            ctk.CTkLabel(badge_frame, text=f" .{b.lower()} ",
                          font=ctk.CTkFont(size=10, weight="bold"),
                          text_color=COLORS["accent"], fg_color=COLORS["bg_input"],
                          corner_radius=4).pack(side="left", padx=3, pady=2)

        ctk.CTkLabel(welcome_inner, text="Select files above and click Compare",
                      font=ctk.CTkFont(size=11), text_color=COLORS["text_muted"]).pack(pady=(16, 0))

    def _build_file_picker(self, parent, label_text, path_var, file_num, side="left", padx=(0, 0)):
        frame = ctk.CTkFrame(parent, fg_color=COLORS["bg_card"], corner_radius=10,
                              border_width=1, border_color=COLORS["border"])
        frame.pack(side=side, fill="x", expand=True, padx=padx)

        inner = ctk.CTkFrame(frame, fg_color="transparent")
        inner.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(inner, text=label_text, font=ctk.CTkFont(size=11, weight="bold"),
                      text_color=COLORS["text_muted"]).pack(anchor="w")

        row = ctk.CTkFrame(inner, fg_color="transparent")
        row.pack(fill="x", pady=(4, 0))

        entry = ctk.CTkEntry(row, textvariable=path_var,
                              fg_color=COLORS["bg_input"], border_color=COLORS["border"],
                              text_color=COLORS["text"],
                              placeholder_text="Click Browse to select a file...",
                              font=ctk.CTkFont(size=12), height=36)
        entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(row, text="Browse", width=80, height=36,
                       fg_color=COLORS["accent_dim"], hover_color=COLORS["accent"],
                       text_color=COLORS["white"], font=ctk.CTkFont(size=12, weight="bold"),
                       command=lambda: self._browse_file(file_num)).pack(side="right")

    # ── File actions ──

    def _browse_file(self, which):
        fp = filedialog.askopenfilename(filetypes=FILETYPES)
        if fp:
            if which == 1:
                self.file1_path.set(fp)
            else:
                self.file2_path.set(fp)
            self._check_excel_sheets()

    def _swap_files(self):
        f1, f2 = self.file1_path.get(), self.file2_path.get()
        self.file1_path.set(f2)
        self.file2_path.set(f1)
        self._check_excel_sheets()

    def _check_excel_sheets(self):
        self._hide_sheets()
        f1, f2 = self.file1_path.get(), self.file2_path.get()
        if not f1 or not f2 or not HAS_OPENPYXL:
            return
        ext1 = Path(f1).suffix.lower()
        ext2 = Path(f2).suffix.lower()
        if ext1 in SUPPORTED_EXTENSIONS["Excel"] and ext2 in SUPPORTED_EXTENSIONS["Excel"]:
            try:
                wb1 = openpyxl.load_workbook(f1, data_only=True)
                wb2 = openpyxl.load_workbook(f2, data_only=True)
                self._show_sheets(wb1.sheetnames, wb2.sheetnames,
                                   wb1.active.title, wb2.active.title)
                wb1.close()
                wb2.close()
            except Exception:
                pass

    def _show_sheets(self, sheets1, sheets2, active1, active2):
        self.sheet1_label.pack(side="left", padx=(0, 4))
        self.sheet1_combo.configure(values=sheets1)
        self.sheet1_var.set(active1)
        self.sheet1_combo.pack(side="left", padx=(0, 10))
        self.sheet2_label.pack(side="left", padx=(0, 4))
        self.sheet2_combo.configure(values=sheets2)
        self.sheet2_var.set(active2)
        self.sheet2_combo.pack(side="left", padx=(0, 10))

    def _hide_sheets(self):
        for w in [self.sheet1_label, self.sheet1_combo, self.sheet2_label, self.sheet2_combo]:
            w.pack_forget()

    # ── Comparison ──

    def _run_comparison(self):
        f1 = self.file1_path.get().strip()
        f2 = self.file2_path.get().strip()

        if not f1 or not f2:
            messagebox.showwarning("Missing Files", "Please select both files before comparing.")
            return
        if not os.path.isfile(f1):
            messagebox.showerror("File Not Found", f"File A not found:\n{f1}")
            return
        if not os.path.isfile(f2):
            messagebox.showerror("File Not Found", f"File B not found:\n{f2}")
            return

        self.btn_compare.configure(state="disabled", text="⏳ Comparing...")
        self.update_idletasks()

        try:
            kwargs = {}
            ftype = FileComparator.detect_type(f1)
            if ftype == "Excel":
                s1 = self.sheet1_var.get()
                s2 = self.sheet2_var.get()
                if s1:
                    kwargs["sheet1"] = s1
                if s2:
                    kwargs["sheet2"] = s2

            self.result = FileComparator.compare(f1, f2, **kwargs)

            if "error" in self.result:
                messagebox.showerror("Comparison Error", self.result["error"])
                return

            meta1 = FileComparator.file_meta(f1)
            meta2 = FileComparator.file_meta(f2)
            hash1 = FileComparator.file_hash(f1)
            hash2 = FileComparator.file_hash(f2)
            identical = hash1 == hash2

            self.result["meta1"] = meta1
            self.result["meta2"] = meta2
            self.result["identical"] = identical

            stats = self.result.get("stats", {})
            total_changes = stats.get("added", 0) + stats.get("deleted", 0) + stats.get("modified", 0)

            if identical:
                self.lbl_status.configure(text="✓  Files are IDENTICAL", text_color=COLORS["identical"])
            else:
                self.lbl_status.configure(
                    text=f"Found {total_changes} difference{'s' if total_changes != 1 else ''}   |   "
                         f"{meta1['name']} ({self._fmt_size(meta1['size'])})  ↔  "
                         f"{meta2['name']} ({self._fmt_size(meta2['size'])})",
                    text_color=COLORS["text"])

            for key, (lbl, icon) in self._stat_labels.items():
                val = stats.get(key, 0)
                lbl.configure(text=f"{icon} {val} {key}")

            short1 = hash1[:10]
            short2 = hash2[:10]
            hash_mark = "✓" if identical else "✗"
            self.hash_label.configure(text=f"SHA256: {short1}… {hash_mark} {short2}…")

            if self.result.get("type") == "excel":
                self._show_sheets(
                    self.result.get("sheets_left", []),
                    self.result.get("sheets_right", []),
                    self.result.get("active_left", ""),
                    self.result.get("active_right", ""),
                )

            self._render_results()
            self.btn_export.configure(state="normal")

        except Exception as e:
            messagebox.showerror("Error", f"Unexpected error:\n{e}\n\n{traceback.format_exc()}")
        finally:
            self.btn_compare.configure(state="normal", text="▶  COMPARE NOW")

    # ── Render results ──

    def _clear_results(self):
        """Safely destroy previous result widgets."""
        self._hide_tooltip()
        self.text_left = None
        self.text_right = None
        self._grid_canvas = None
        if self.text_diff_frame is not None:
            try:
                self.text_diff_frame.destroy()
            except Exception:
                pass
            self.text_diff_frame = None
        if self.grid_diff_frame is not None:
            try:
                self.grid_diff_frame.destroy()
            except Exception:
                pass
            self.grid_diff_frame = None
        try:
            self.welcome_frame.pack_forget()
        except Exception:
            pass

    def _render_results(self):
        self._clear_results()
        self.diff_positions = []
        self.current_diff_idx = -1
        self.btn_prev_diff.configure(state="disabled")
        self.btn_next_diff.configure(state="disabled")
        self.diff_count_label.configure(text="")

        rtype = self.result.get("type", "text")
        if rtype in ("excel", "csv"):
            self._render_grid_diff()
        else:
            self._render_text_diff()

    def _render_text_diff(self):
        self.text_diff_frame = ctk.CTkFrame(self.result_frame, fg_color="transparent")
        self.text_diff_frame.pack(fill="both", expand=True)

        meta1 = self.result.get("meta1", {})
        meta2 = self.result.get("meta2", {})

        # Headers
        header = ctk.CTkFrame(self.text_diff_frame, fg_color="transparent", height=28)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(header, text=f"  {meta1.get('name', 'File A')}",
                      font=ctk.CTkFont(size=12, weight="bold"),
                      text_color=COLORS["accent"]).pack(side="left", padx=10)
        ctk.CTkLabel(header, text=f"{meta2.get('name', 'File B')}  ",
                      font=ctk.CTkFont(size=12, weight="bold"),
                      text_color=COLORS["accent"]).pack(side="right", padx=10)

        # Paned container
        pane = ctk.CTkFrame(self.text_diff_frame, fg_color=COLORS["bg_card"],
                             corner_radius=8, border_width=1, border_color=COLORS["border"])
        pane.pack(fill="both", expand=True, pady=(2, 0))

        # Left panel — use plain tk.Frame to avoid customtkinter nesting issues
        left_frame = tk.Frame(pane, bg=COLORS["bg_dark"])
        left_frame.pack(side="left", fill="both", expand=True, padx=(4, 0), pady=4)

        self.text_left = tk.Text(left_frame, wrap="none", bg=COLORS["bg_dark"], fg=COLORS["text"],
                                  font=("Consolas", 10), selectbackground=COLORS["accent_dim"],
                                  selectforeground=COLORS["white"], borderwidth=0,
                                  highlightthickness=0, padx=8, pady=6, cursor="arrow")
        sb_left_y = tk.Scrollbar(left_frame, orient="vertical", command=self.text_left.yview)
        sb_left_x = tk.Scrollbar(left_frame, orient="horizontal", command=self.text_left.xview)
        self.text_left.configure(yscrollcommand=self._on_left_scroll, xscrollcommand=sb_left_x.set)

        sb_left_y.pack(side="right", fill="y")
        sb_left_x.pack(side="bottom", fill="x")
        self.text_left.pack(fill="both", expand=True)

        # Separator
        tk.Frame(pane, bg=COLORS["border"], width=2).pack(side="left", fill="y")

        # Right panel
        right_frame = tk.Frame(pane, bg=COLORS["bg_dark"])
        right_frame.pack(side="right", fill="both", expand=True, padx=(0, 4), pady=4)

        self.text_right = tk.Text(right_frame, wrap="none", bg=COLORS["bg_dark"], fg=COLORS["text"],
                                   font=("Consolas", 10), selectbackground=COLORS["accent_dim"],
                                   selectforeground=COLORS["white"], borderwidth=0,
                                   highlightthickness=0, padx=8, pady=6, cursor="arrow")
        sb_right_y = tk.Scrollbar(right_frame, orient="vertical", command=self.text_right.yview)
        sb_right_x = tk.Scrollbar(right_frame, orient="horizontal", command=self.text_right.xview)
        self.text_right.configure(yscrollcommand=self._on_right_scroll, xscrollcommand=sb_right_x.set)

        sb_right_y.pack(side="right", fill="y")
        sb_right_x.pack(side="bottom", fill="x")
        self.text_right.pack(fill="both", expand=True)

        # Tags for color-coded diff
        for tw in (self.text_left, self.text_right):
            tw.tag_configure("added", background=COLORS["add_bg"], foreground=COLORS["add"])
            tw.tag_configure("deleted", background=COLORS["del_bg"], foreground=COLORS["del"])
            tw.tag_configure("modified", background=COLORS["mod_bg"], foreground=COLORS["mod"])
            tw.tag_configure("equal", foreground=COLORS["text_dim"])
            tw.tag_configure("line_no", foreground=COLORS["text_muted"])

        # Populate lines
        show_unchanged = self.show_unchanged.get()
        line_idx = 0

        for entry in self.result.get("side_by_side", []):
            etype = entry["type"]
            if etype == "equal" and not show_unchanged:
                continue

            ln_left = str(entry.get("line_left", "")).rjust(4) if entry.get("line_left") else "    "
            ln_right = str(entry.get("line_right", "")).rjust(4) if entry.get("line_right") else "    "
            tag = etype if etype != "equal" else "equal"

            if etype != "equal":
                self.diff_positions.append(f"{line_idx + 1}.0")

            self.text_left.insert("end", f" {ln_left} | ", "line_no")
            self.text_left.insert("end", f"{entry['left']}\n", tag)
            self.text_right.insert("end", f" {ln_right} | ", "line_no")
            self.text_right.insert("end", f"{entry['right']}\n", tag)
            line_idx += 1

        self.text_left.configure(state="disabled")
        self.text_right.configure(state="disabled")

        # Bind mousewheel for synced scrolling (Windows)
        self.text_left.bind("<MouseWheel>", self._on_mousewheel)
        self.text_right.bind("<MouseWheel>", self._on_mousewheel)
        # Linux scroll buttons
        self.text_left.bind("<Button-4>", self._on_mousewheel_linux)
        self.text_left.bind("<Button-5>", self._on_mousewheel_linux)
        self.text_right.bind("<Button-4>", self._on_mousewheel_linux)
        self.text_right.bind("<Button-5>", self._on_mousewheel_linux)

        self._update_diff_nav()

    def _render_grid_diff(self):
        self.grid_diff_frame = ctk.CTkFrame(self.result_frame, fg_color="transparent")
        self.grid_diff_frame.pack(fill="both", expand=True)

        meta1 = self.result.get("meta1", {})
        meta2 = self.result.get("meta2", {})
        active_l = self.result.get("active_left", "")
        active_r = self.result.get("active_right", "")
        sheet_l = f" [{active_l}]" if active_l else ""
        sheet_r = f" [{active_r}]" if active_r else ""

        header = ctk.CTkFrame(self.grid_diff_frame, fg_color="transparent", height=28)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(header, text=f"  {meta1.get('name', 'File A')}{sheet_l}",
                      font=ctk.CTkFont(size=12, weight="bold"),
                      text_color=COLORS["accent"]).pack(side="left", padx=10)
        ctk.CTkLabel(header, text=f"{meta2.get('name', 'File B')}{sheet_r}  ",
                      font=ctk.CTkFont(size=12, weight="bold"),
                      text_color=COLORS["accent"]).pack(side="right", padx=10)

        # Scrollable canvas using plain tk widgets
        container = tk.Frame(self.grid_diff_frame, bg=COLORS["bg_card"], bd=1, highlightthickness=0)
        container.pack(fill="both", expand=True, pady=(2, 0))

        canvas = tk.Canvas(container, bg=COLORS["bg_dark"], highlightthickness=0, borderwidth=0)
        v_scroll = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
        h_scroll = tk.Scrollbar(container, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        v_scroll.pack(side="right", fill="y")
        h_scroll.pack(side="bottom", fill="x")
        canvas.pack(fill="both", expand=True)

        inner = tk.Frame(canvas, bg=COLORS["bg_dark"])
        canvas.create_window((0, 0), window=inner, anchor="nw")
        self._grid_canvas = canvas

        cells = self.result.get("cells", [])
        max_cols = self.result.get("cols", 0)
        is_excel = self.result.get("type") == "excel"

        # Column headers
        tk.Label(inner, text="Row", bg=COLORS["bg_panel"], fg=COLORS["text_muted"],
                 font=("Consolas", 9, "bold"), width=6, relief="flat",
                 padx=4, pady=3).grid(row=0, column=0, sticky="nsew", padx=1, pady=1)

        for c in range(max_cols):
            col_name = get_column_letter(c + 1) if (is_excel and HAS_OPENPYXL) else f"C{c+1}"
            tk.Label(inner, text=col_name, bg=COLORS["bg_panel"], fg=COLORS["text_muted"],
                     font=("Consolas", 9, "bold"), width=18, relief="flat",
                     padx=4, pady=3).grid(row=0, column=c + 1, sticky="nsew", padx=1, pady=1)

        max_display = min(len(cells), 500)

        for r in range(max_display):
            row_has_diff = False
            tk.Label(inner, text=str(r + 1), bg=COLORS["bg_panel"], fg=COLORS["text_muted"],
                     font=("Consolas", 9), width=6, relief="flat", anchor="e",
                     padx=4, pady=2).grid(row=r + 1, column=0, sticky="nsew", padx=1, pady=1)

            for c in range(len(cells[r])):
                cell = cells[r][c]
                ctype = cell["type"]

                if ctype == "equal":
                    bg, fg = COLORS["bg_dark"], COLORS["text_dim"]
                    display = cell["left"][:30] if self.show_unchanged.get() else ""
                elif ctype == "added":
                    bg, fg = COLORS["add_bg"], COLORS["add"]
                    display = f"+ {cell['right'][:28]}"
                    row_has_diff = True
                elif ctype == "deleted":
                    bg, fg = COLORS["del_bg"], COLORS["del"]
                    display = f"- {cell['left'][:28]}"
                    row_has_diff = True
                elif ctype == "modified":
                    bg, fg = COLORS["mod_bg"], COLORS["mod"]
                    display = f"{cell['left'][:12]} -> {cell['right'][:12]}"
                    row_has_diff = True
                else:
                    bg, fg = COLORS["bg_dark"], COLORS["text"]
                    display = cell.get("left", "")[:30]

                lbl = tk.Label(inner, text=display, bg=bg, fg=fg,
                               font=("Consolas", 9), width=18, relief="flat", anchor="w",
                               padx=4, pady=2)
                lbl.grid(row=r + 1, column=c + 1, sticky="nsew", padx=1, pady=1)

                if ctype == "modified":
                    tip = f"A: {cell['left']}\nB: {cell['right']}"
                    lbl.bind("<Enter>", lambda e, t=tip, w=lbl: self._show_tooltip(e, t, w))
                    lbl.bind("<Leave>", lambda e: self._hide_tooltip())

            if row_has_diff:
                self.diff_positions.append(r + 1)

        if len(cells) > max_display:
            tk.Label(inner, text=f"... {len(cells) - max_display} more rows (truncated for performance) ...",
                     bg=COLORS["bg_dark"], fg=COLORS["text_muted"],
                     font=("Consolas", 9)).grid(row=max_display + 1, column=0,
                                                  columnspan=max_cols + 1, pady=8)

        # Configure scroll region after layout
        inner.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))

        # Mousewheel scrolling on canvas and all children
        def _on_canvas_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        def _on_canvas_mousewheel_linux_up(event):
            canvas.yview_scroll(-3, "units")
            return "break"

        def _on_canvas_mousewheel_linux_down(event):
            canvas.yview_scroll(3, "units")
            return "break"

        def _bind_wheel_recursive(widget):
            widget.bind("<MouseWheel>", _on_canvas_mousewheel)
            widget.bind("<Button-4>", _on_canvas_mousewheel_linux_up)
            widget.bind("<Button-5>", _on_canvas_mousewheel_linux_down)
            for child in widget.winfo_children():
                _bind_wheel_recursive(child)

        _bind_wheel_recursive(canvas)
        _bind_wheel_recursive(inner)

        self._update_diff_nav()

    # ── Scroll sync (guarded against infinite recursion) ──

    def _on_left_scroll(self, first, last):
        if self.text_left is None or self._syncing_scroll:
            return
        self._syncing_scroll = True
        try:
            if self.text_right is not None:
                self.text_right.yview_moveto(first)
        finally:
            self._syncing_scroll = False

    def _on_right_scroll(self, first, last):
        if self.text_right is None or self._syncing_scroll:
            return
        self._syncing_scroll = True
        try:
            if self.text_left is not None:
                self.text_left.yview_moveto(first)
        finally:
            self._syncing_scroll = False

    def _on_mousewheel(self, event):
        if self.text_left is None or self.text_right is None:
            return "break"
        delta = int(-1 * (event.delta / 120))
        self._syncing_scroll = True
        try:
            self.text_left.yview_scroll(delta, "units")
            self.text_right.yview_scroll(delta, "units")
        finally:
            self._syncing_scroll = False
        return "break"

    def _on_mousewheel_linux(self, event):
        if self.text_left is None or self.text_right is None:
            return "break"
        delta = -3 if event.num == 4 else 3
        self._syncing_scroll = True
        try:
            self.text_left.yview_scroll(delta, "units")
            self.text_right.yview_scroll(delta, "units")
        finally:
            self._syncing_scroll = False
        return "break"

    # ── Diff navigation ──

    def _update_diff_nav(self):
        if self.diff_positions:
            self.btn_prev_diff.configure(state="normal")
            self.btn_next_diff.configure(state="normal")
            total = len(self.diff_positions)
            self.diff_count_label.configure(text=f"{total} diff{'s' if total != 1 else ''}")
        else:
            self.btn_prev_diff.configure(state="disabled")
            self.btn_next_diff.configure(state="disabled")
            self.diff_count_label.configure(text="No diffs")

    def _next_diff(self):
        if not self.diff_positions:
            return
        self.current_diff_idx = min(self.current_diff_idx + 1, len(self.diff_positions) - 1)
        self._goto_diff(self.current_diff_idx)

    def _prev_diff(self):
        if not self.diff_positions:
            return
        self.current_diff_idx = max(self.current_diff_idx - 1, 0)
        self._goto_diff(self.current_diff_idx)

    def _goto_diff(self, idx):
        pos = self.diff_positions[idx]
        self.diff_count_label.configure(text=f"Diff {idx + 1}/{len(self.diff_positions)}")

        # Text mode: pos is a tk text index like "42.0"
        if self.text_left is not None and self.text_right is not None:
            try:
                self.text_left.see(pos)
                self.text_right.see(pos)
            except Exception:
                pass
        # Grid mode: pos is a row number, scroll canvas proportionally
        elif self._grid_canvas is not None:
            try:
                total_rows = len(self.result.get("cells", []))
                if total_rows > 0:
                    fraction = max(0.0, (pos - 1) / total_rows)
                    self._grid_canvas.yview_moveto(fraction)
            except Exception:
                pass

    def _apply_filter(self):
        if self.result:
            self._render_results()

    # ── Tooltip ──

    def _show_tooltip(self, event, text, widget):
        self._hide_tooltip()
        try:
            x = widget.winfo_rootx() + 20
            y = widget.winfo_rooty() + widget.winfo_height() + 4
            self._tooltip_win = tw = tk.Toplevel(self)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{x}+{y}")
            tw.configure(bg=COLORS["border"])
            lbl = tk.Label(tw, text=text, bg=COLORS["bg_panel"], fg=COLORS["text"],
                            font=("Consolas", 9), justify="left", padx=8, pady=4)
            lbl.pack(padx=1, pady=1)
        except Exception:
            pass

    def _hide_tooltip(self):
        if self._tooltip_win is not None:
            try:
                self._tooltip_win.destroy()
            except Exception:
                pass
            self._tooltip_win = None

    # ── Export ──

    def _export_report(self):
        if not self.result:
            return
        fp = filedialog.asksaveasfilename(
            defaultextension=".html",
            filetypes=[("HTML Report", "*.html"), ("Text Report", "*.txt")],
            initialfile=f"FileCompare_Report_{datetime.now():%Y%m%d_%H%M%S}"
        )
        if not fp:
            return
        try:
            if fp.lower().endswith(".html"):
                self._export_html(fp)
            else:
                self._export_text(fp)
            messagebox.showinfo("Export Complete", f"Report saved to:\n{fp}")
        except Exception as e:
            messagebox.showerror("Export Error", f"{e}\n\n{traceback.format_exc()}")

    def _export_text(self, filepath):
        stats = self.result.get("stats", {})
        meta1 = self.result.get("meta1", {})
        meta2 = self.result.get("meta2", {})

        lines = []
        lines.append("=" * 70)
        lines.append("  FileCompare Pro - Comparison Report")
        lines.append(f"  Generated: {datetime.now():%Y-%m-%d %H:%M:%S}")
        lines.append("=" * 70)
        lines.append("")
        lines.append(f"File A: {meta1.get('name', 'N/A')}  ({self._fmt_size(meta1.get('size', 0))})")
        lines.append(f"File B: {meta2.get('name', 'N/A')}  ({self._fmt_size(meta2.get('size', 0))})")
        lines.append("")
        lines.append("Summary:")
        lines.append(f"  Unchanged : {stats.get('unchanged', 0)}")
        lines.append(f"  Modified  : {stats.get('modified', 0)}")
        lines.append(f"  Added     : {stats.get('added', 0)}")
        lines.append(f"  Deleted   : {stats.get('deleted', 0)}")
        lines.append("-" * 70)
        lines.append("")

        if self.result.get("type") in ("excel", "csv"):
            for r, row in enumerate(self.result.get("cells", [])):
                for c, cell in enumerate(row):
                    if cell["type"] != "equal":
                        lines.append(f"  [{r+1},{c+1}] {cell['type'].upper()}: "
                                     f"'{cell['left']}' -> '{cell['right']}'")
        else:
            for entry in self.result.get("side_by_side", []):
                if entry["type"] != "equal":
                    marker = {"added": "+", "deleted": "-", "modified": "~"}.get(entry["type"], "?")
                    ln = entry.get("line_left") or entry.get("line_right") or "?"
                    lines.append(f"  {marker} L{ln}: {entry['left'][:80]}  ->  {entry['right'][:80]}")

        with open(filepath, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

    def _export_html(self, filepath):
        stats = self.result.get("stats", {})
        meta1 = self.result.get("meta1", {})
        meta2 = self.result.get("meta2", {})
        identical = self.result.get("identical", False)
        rtype = self.result.get("type", "text")
        total_changes = stats.get("added", 0) + stats.get("deleted", 0) + stats.get("modified", 0)
        total_all = total_changes + stats.get("unchanged", 0)
        pct_changed = round(total_changes / total_all * 100, 1) if total_all > 0 else 0

        # ── Build the diff body rows ──
        diff_body = []
        if rtype in ("excel", "csv"):
            diff_body = self._html_grid_rows()
        else:
            diff_body = self._html_text_rows()

        # ── Assemble full HTML ──
        html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>FileCompare Pro Report — {self._esc(meta1.get('name',''))} vs {self._esc(meta2.get('name',''))}</title>
<style>
:root {{
  --bg: #0B1520; --bg2: #111F2E; --bg3: #182A3A; --bg4: #1E3346;
  --border: #253D52; --border2: #2E5570;
  --text: #E4EDF5; --text2: #9BB3C7; --text3: #5E7F96;
  --accent: #00D4AA; --accent2: #00B892;
  --add: #4ADE80; --add-bg: #0E2A1A; --add-bg2: #153D25;
  --del: #F87171; --del-bg: #2A1010; --del-bg2: #3D1818;
  --mod: #FBBF24; --mod-bg: #2A2508; --mod-bg2: #3D3510;
  --eq: #3A506A;
}}
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
body {{ font-family: 'Segoe UI', -apple-system, sans-serif; background: var(--bg); color: var(--text); line-height: 1.5; }}
a {{ color: var(--accent); }}

/* ── Header ── */
.header {{ background: var(--bg2); border-bottom: 1px solid var(--border); padding: 28px 40px; }}
.header-inner {{ max-width: 1400px; margin: 0 auto; }}
.brand {{ display: flex; align-items: center; gap: 12px; margin-bottom: 6px; }}
.brand-icon {{ font-size: 28px; color: var(--accent); }}
.brand-title {{ font-size: 22px; font-weight: 700; color: var(--text); letter-spacing: -0.3px; }}
.brand-tag {{ font-size: 11px; color: var(--text3); background: var(--bg3); padding: 2px 8px; border-radius: 4px; margin-left: 8px; }}
.generated {{ font-size: 12px; color: var(--text3); margin-top: 2px; }}

/* ── Content wrapper ── */
.content {{ max-width: 1400px; margin: 0 auto; padding: 24px 40px 60px; }}

/* ── File cards ── */
.file-cards {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 24px; }}
.file-card {{ background: var(--bg2); border: 1px solid var(--border); border-radius: 10px; padding: 18px 22px; }}
.file-card-label {{ font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: 1.2px; color: var(--text3); margin-bottom: 8px; }}
.file-card-name {{ font-size: 16px; font-weight: 600; color: var(--text); word-break: break-all; }}
.file-card-meta {{ font-size: 12px; color: var(--text2); margin-top: 6px; }}
.file-card-meta span {{ margin-right: 16px; }}

/* ── Summary panel ── */
.summary {{ background: var(--bg2); border: 1px solid var(--border); border-radius: 10px; padding: 22px 28px; margin-bottom: 24px; }}
.summary-title {{ font-size: 13px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; color: var(--text3); margin-bottom: 14px; }}
.summary-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 18px; }}
.stat-card {{ text-align: center; padding: 14px 10px; border-radius: 8px; border: 1px solid var(--border); }}
.stat-card.mod {{ background: var(--mod-bg); border-color: #4A3A10; }}
.stat-card.add {{ background: var(--add-bg); border-color: #1A4A2A; }}
.stat-card.del {{ background: var(--del-bg); border-color: #4A1818; }}
.stat-card.unch {{ background: var(--bg3); }}
.stat-num {{ font-size: 28px; font-weight: 700; line-height: 1.1; }}
.stat-card.mod .stat-num {{ color: var(--mod); }}
.stat-card.add .stat-num {{ color: var(--add); }}
.stat-card.del .stat-num {{ color: var(--del); }}
.stat-card.unch .stat-num {{ color: var(--text3); }}
.stat-label {{ font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; color: var(--text2); margin-top: 4px; }}

/* ── Change bar ── */
.change-bar {{ display: flex; height: 8px; border-radius: 4px; overflow: hidden; background: var(--bg3); }}
.change-bar > div {{ height: 100%; }}
.bar-mod {{ background: var(--mod); }}
.bar-add {{ background: var(--add); }}
.bar-del {{ background: var(--del); }}
.bar-unch {{ background: var(--eq); }}
.change-summary {{ display: flex; justify-content: space-between; margin-top: 8px; font-size: 12px; color: var(--text2); }}
.verdict {{ display: inline-block; margin-top: 12px; padding: 6px 14px; border-radius: 6px; font-size: 13px; font-weight: 600; }}
.verdict.identical {{ background: #0E2A1A; color: var(--add); border: 1px solid #1A4A2A; }}
.verdict.different {{ background: var(--mod-bg); color: var(--mod); border: 1px solid #4A3A10; }}

/* ── Filter toolbar ── */
.toolbar {{ display: flex; align-items: center; gap: 8px; margin-bottom: 12px; flex-wrap: wrap; }}
.toolbar-label {{ font-size: 12px; color: var(--text3); font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; margin-right: 4px; }}
.filter-btn {{ padding: 5px 14px; border-radius: 6px; border: 1px solid var(--border); background: var(--bg3); color: var(--text2); font-size: 12px; font-weight: 600; cursor: pointer; transition: all 0.15s; }}
.filter-btn:hover {{ border-color: var(--border2); color: var(--text); }}
.filter-btn.active {{ background: var(--accent2); color: #000; border-color: var(--accent); }}
.filter-btn.active:hover {{ background: var(--accent); }}

/* ── Diff table (text mode — side-by-side) ── */
.diff-wrapper {{ border: 1px solid var(--border); border-radius: 10px; overflow: hidden; }}
.diff-header {{ display: grid; grid-template-columns: 1fr 1fr; background: var(--bg2); border-bottom: 1px solid var(--border); }}
.diff-header-cell {{ padding: 10px 16px; font-size: 13px; font-weight: 600; color: var(--accent); }}
.diff-header-cell:first-child {{ border-right: 1px solid var(--border); }}

.diff-table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
.diff-table td {{ padding: 1px 0; vertical-align: top; font-family: 'Cascadia Code', 'Fira Code', Consolas, monospace; font-size: 12px; line-height: 1.6; border-bottom: 1px solid #15232F; }}
.diff-table td:nth-child(1), .diff-table td:nth-child(4) {{ width: 44px; text-align: right; padding-right: 8px; color: var(--text3); font-size: 11px; user-select: none; }}
.diff-table td:nth-child(2) {{ border-right: 1px solid var(--border); padding-left: 10px; padding-right: 10px; white-space: pre-wrap; word-break: break-all; }}
.diff-table td:nth-child(3) {{ padding-left: 10px; padding-right: 10px; white-space: pre-wrap; word-break: break-all; }}

.diff-table tr.equal td {{ color: var(--text2); }}
.diff-table tr.modified td:nth-child(2) {{ background: var(--mod-bg); color: var(--mod); }}
.diff-table tr.modified td:nth-child(3) {{ background: var(--mod-bg2); color: var(--mod); }}
.diff-table tr.added td:nth-child(2) {{ background: var(--bg3); color: var(--text3); }}
.diff-table tr.added td:nth-child(3) {{ background: var(--add-bg); color: var(--add); }}
.diff-table tr.deleted td:nth-child(2) {{ background: var(--del-bg); color: var(--del); }}
.diff-table tr.deleted td:nth-child(3) {{ background: var(--bg3); color: var(--text3); }}

/* ── Grid table (excel/csv mode) ── */
.grid-table {{ width: 100%; border-collapse: collapse; }}
.grid-table th {{ position: sticky; top: 0; z-index: 2; background: var(--bg2); color: var(--text3); font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px; padding: 8px 12px; border-bottom: 2px solid var(--border); text-align: left; }}
.grid-table td {{ padding: 5px 12px; font-family: 'Cascadia Code', Consolas, monospace; font-size: 12px; border-bottom: 1px solid #15232F; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 220px; }}
.grid-table tr.equal td {{ color: var(--text2); }}
.grid-table td.cell-mod {{ background: var(--mod-bg); color: var(--mod); }}
.grid-table td.cell-add {{ background: var(--add-bg); color: var(--add); }}
.grid-table td.cell-del {{ background: var(--del-bg); color: var(--del); }}
.grid-table td.rownum {{ color: var(--text3); font-size: 11px; text-align: right; width: 50px; border-right: 1px solid var(--border); }}

/* ── Footer ── */
.footer {{ text-align: center; padding: 30px 0 10px; font-size: 11px; color: var(--text3); }}

/* ── Print overrides ── */
@media print {{
  body {{ background: #fff; color: #222; font-size: 10px; }}
  .header {{ background: #f5f5f5; border-bottom: 2px solid #ccc; }}
  .brand-title, .diff-header-cell {{ color: #006B55; }}
  .file-card, .summary {{ background: #fafafa; border-color: #ddd; }}
  .stat-card {{ border-color: #ddd; }}
  .diff-wrapper {{ border-color: #ccc; }}
  .diff-table td, .grid-table td {{ border-color: #eee; }}
  .toolbar {{ display: none; }}
  .diff-table tr.modified td:nth-child(2), .diff-table tr.modified td:nth-child(3) {{ background: #FFF8E1; color: #8B6E00; }}
  .diff-table tr.added td:nth-child(3) {{ background: #E8F5E9; color: #2E7D32; }}
  .diff-table tr.deleted td:nth-child(2) {{ background: #FFEBEE; color: #C62828; }}
  .grid-table td.cell-mod {{ background: #FFF8E1; color: #8B6E00; }}
  .grid-table td.cell-add {{ background: #E8F5E9; color: #2E7D32; }}
  .grid-table td.cell-del {{ background: #FFEBEE; color: #C62828; }}
}}
</style>
</head>
<body>

<div class="header">
  <div class="header-inner">
    <div class="brand">
      <span class="brand-icon">&#x2B21;</span>
      <span class="brand-title">FileCompare Pro</span>
      <span class="brand-tag">Comparison Report</span>
    </div>
    <div class="generated">Generated {datetime.now():%A, %d %B %Y at %H:%M:%S}</div>
  </div>
</div>

<div class="content">

  <!-- File cards -->
  <div class="file-cards">
    <div class="file-card">
      <div class="file-card-label">File A &mdash; Original</div>
      <div class="file-card-name">{self._esc(meta1.get('name', 'N/A'))}</div>
      <div class="file-card-meta">
        <span>Size: {self._fmt_size(meta1.get('size', 0))}</span>
        <span>Modified: {meta1.get('modified', 'N/A')}</span>
      </div>
    </div>
    <div class="file-card">
      <div class="file-card-label">File B &mdash; Modified</div>
      <div class="file-card-name">{self._esc(meta2.get('name', 'N/A'))}</div>
      <div class="file-card-meta">
        <span>Size: {self._fmt_size(meta2.get('size', 0))}</span>
        <span>Modified: {meta2.get('modified', 'N/A')}</span>
      </div>
    </div>
  </div>

  <!-- Summary -->
  <div class="summary">
    <div class="summary-title">Comparison Summary</div>
    <div class="summary-grid">
      <div class="stat-card mod"><div class="stat-num">{stats.get('modified', 0)}</div><div class="stat-label">Modified</div></div>
      <div class="stat-card add"><div class="stat-num">{stats.get('added', 0)}</div><div class="stat-label">Added</div></div>
      <div class="stat-card del"><div class="stat-num">{stats.get('deleted', 0)}</div><div class="stat-label">Deleted</div></div>
      <div class="stat-card unch"><div class="stat-num">{stats.get('unchanged', 0)}</div><div class="stat-label">Unchanged</div></div>
    </div>
    <div class="change-bar">{self._html_change_bar(stats, total_all)}</div>
    <div class="change-summary">
      <span>{pct_changed}% of content changed</span>
      <span>{total_changes} total difference{'s' if total_changes != 1 else ''}</span>
    </div>
    <div class="verdict {'identical' if identical else 'different'}">
      {'&#10003; Files are identical' if identical else f'&#10007; {total_changes} difference{"s" if total_changes != 1 else ""} found'}
    </div>
  </div>

  <!-- Filter toolbar -->
  <div class="toolbar">
    <span class="toolbar-label">Show:</span>
    <button class="filter-btn active" onclick="filterRows('all')">All</button>
    <button class="filter-btn" onclick="filterRows('modified')">Modified</button>
    <button class="filter-btn" onclick="filterRows('added')">Added</button>
    <button class="filter-btn" onclick="filterRows('deleted')">Deleted</button>
    <button class="filter-btn" onclick="filterRows('changes')">All Changes</button>
  </div>

  <!-- Diff content -->
{"".join(diff_body)}

</div>

<div class="footer">FileCompare Pro &middot; Report generated {datetime.now():%Y-%m-%d %H:%M:%S}</div>

<script>
function filterRows(type) {{
  document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
  event.target.classList.add('active');
  document.querySelectorAll('tr[data-type]').forEach(row => {{
    const rt = row.getAttribute('data-type');
    if (type === 'all') row.style.display = '';
    else if (type === 'changes') row.style.display = rt === 'equal' ? 'none' : '';
    else row.style.display = rt === type ? '' : 'none';
  }});
}}
</script>
</body>
</html>"""

        with open(filepath, "w", encoding="utf-8") as f:
            f.write(html)

    def _html_change_bar(self, stats, total):
        """Generate proportional change bar segments."""
        if total == 0:
            return '<div class="bar-unch" style="width:100%"></div>'
        parts = []
        for key, cls in [("modified", "bar-mod"), ("added", "bar-add"),
                          ("deleted", "bar-del"), ("unchanged", "bar-unch")]:
            val = stats.get(key, 0)
            if val > 0:
                pct = round(val / total * 100, 2)
                parts.append(f'<div class="{cls}" style="width:{pct}%" title="{val} {key}"></div>')
        return "".join(parts)

    def _html_text_rows(self):
        """Generate side-by-side diff HTML for text-based files."""
        meta1 = self.result.get("meta1", {})
        meta2 = self.result.get("meta2", {})
        parts = []
        parts.append('<div class="diff-wrapper">')
        parts.append('<div class="diff-header">')
        parts.append(f'<div class="diff-header-cell">{self._esc(meta1.get("name", "File A"))}</div>')
        parts.append(f'<div class="diff-header-cell">{self._esc(meta2.get("name", "File B"))}</div>')
        parts.append('</div>')
        parts.append('<table class="diff-table">')

        for entry in self.result.get("side_by_side", []):
            etype = entry["type"]
            ln_left = entry.get("line_left", "")
            ln_right = entry.get("line_right", "")
            left = self._esc(entry.get("left", ""))
            right = self._esc(entry.get("right", ""))

            ln_l = str(ln_left) if ln_left else ""
            ln_r = str(ln_right) if ln_right else ""

            parts.append(f'<tr class="{etype}" data-type="{etype}">')
            parts.append(f'<td>{ln_l}</td>')
            parts.append(f'<td>{left}</td>')
            parts.append(f'<td>{right}</td>')
            parts.append(f'<td>{ln_r}</td>')
            parts.append('</tr>')

        parts.append('</table></div>')
        return parts

    def _html_grid_rows(self):
        """Generate grid diff HTML for Excel/CSV files."""
        cells = self.result.get("cells", [])
        max_cols = self.result.get("cols", 0)
        is_excel = self.result.get("type") == "excel"
        active_l = self.result.get("active_left", "")
        active_r = self.result.get("active_right", "")

        parts = []
        sheet_note = ""
        if active_l or active_r:
            sheet_note = f' <span style="color:var(--text3);font-size:12px;">(Sheet A: {self._esc(active_l)} &mdash; Sheet B: {self._esc(active_r)})</span>'

        parts.append(f'<div class="diff-wrapper"><div style="padding:10px 16px;background:var(--bg2);border-bottom:1px solid var(--border);font-size:13px;font-weight:600;color:var(--accent);">Cell-by-Cell Comparison{sheet_note}</div>')
        parts.append('<div style="overflow-x:auto;"><table class="grid-table">')

        # Header row
        parts.append('<thead><tr><th>Row</th>')
        for c in range(max_cols):
            col_name = get_column_letter(c + 1) if (is_excel and HAS_OPENPYXL) else f"C{c+1}"
            parts.append(f'<th>{col_name}</th>')
        parts.append('</tr></thead><tbody>')

        max_display = min(len(cells), 1000)
        for r in range(max_display):
            row_type = "equal"
            cell_htmls = []
            for c in range(len(cells[r])):
                cell = cells[r][c]
                ctype = cell["type"]
                if ctype != "equal":
                    row_type = ctype

                if ctype == "modified":
                    cell_cls = "cell-mod"
                    display = f'{self._esc(cell["left"][:40])} &#8594; {self._esc(cell["right"][:40])}'
                elif ctype == "added":
                    cell_cls = "cell-add"
                    display = f'+ {self._esc(cell["right"][:60])}'
                elif ctype == "deleted":
                    cell_cls = "cell-del"
                    display = f'- {self._esc(cell["left"][:60])}'
                else:
                    cell_cls = ""
                    display = self._esc(cell["left"][:60])

                cls_attr = f' class="{cell_cls}"' if cell_cls else ""
                cell_htmls.append(f'<td{cls_attr}>{display}</td>')

            # Determine the "worst" change type in the row for filtering
            parts.append(f'<tr class="{row_type}" data-type="{row_type}">')
            parts.append(f'<td class="rownum">{r + 1}</td>')
            parts.extend(cell_htmls)
            parts.append('</tr>')

        parts.append('</tbody></table></div>')

        if len(cells) > max_display:
            parts.append(f'<div style="padding:12px 16px;color:var(--text3);font-size:12px;text-align:center;">Showing {max_display} of {len(cells)} rows</div>')

        parts.append('</div>')
        return parts


# ─── Entry Point ──────────────────────────────────────────────────────────

def main():
    try:
        app = FileCompareApp()
        app.mainloop()
    except Exception as e:
        # Last-resort error display for startup crashes
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("FileCompare Pro - Startup Error",
                                  f"Failed to start:\n\n{e}\n\n{traceback.format_exc()}")
            root.destroy()
        except Exception:
            print(f"FATAL ERROR: {e}")
            print(traceback.format_exc())
            input("Press Enter to exit...")


if __name__ == "__main__":
    main()
