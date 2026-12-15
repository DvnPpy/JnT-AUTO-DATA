"""
Modern Windows Desktop GUI for JnT Auto Data (Tkinter/TTK + Native Win32 Drag & Drop).
"""

import ctypes
import datetime
import os
import sys
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional

from config_manager import DEFAULT_CONFIG, get_config_path, load_config, save_config
from data_engine import (
    ExistingFixDataset,
    Stage1Result,
    Stage2Result,
    StatusSortResult,
    chunk_list,
    create_temp_preview_path,
    detect_file_type,
    detect_status_update_file,
    expand_input_paths,
    export_stage1_batches_excel,
    export_stage2_excel,
    export_status_sort_excel,
    find_likely_fix_sheet,
    list_excel_sheets,
    load_existing_fix_data,
    load_status_update_files,
    process_stage1_from_file,
    process_stage1_from_text,
    process_stage2_merge,
    process_status_sorting,
    read_csv_rows,
    read_excel_sheet_rows,
)
from updater import (
    UpdateInfo,
    check_for_updates,
    download_update_exe,
    is_running_as_exe,
    launch_self_replace_and_restart,
)
from version import APP_NAME, APP_VERSION, GITHUB_OWNER, GITHUB_REPO
from win_dnd import WindowsFileDropHook


# Color Palette
BG_APP = "#F1F5F9"
BG_CARD = "#FFFFFF"
BG_HEADER = "#0F172A"
BG_DROP = "#EFF6FF"
BORDER_DROP = "#3B82F6"
BORDER_CARD = "#CBD5E1"
TEXT_DARK = "#0F172A"
TEXT_MUTED = "#475569"
PRIMARY = "#2563EB"
PRIMARY_HOVER = "#1D4ED8"
SUCCESS = "#059669"
SUCCESS_HOVER = "#047857"
WARNING = "#D97706"
DANGER = "#DC2626"
PURPLE = "#7C3AED"


def _fmt_num(n) -> str:
    try:
        return f"{int(round(float(n))):,}".replace(",", ".")
    except Exception:
        return str(n)


def _enable_dpi_awareness():
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


class JnTAutoDataApp(tk.Tk):
    def __init__(self):
        _enable_dpi_awareness()
        super().__init__()
        self.title(f"{APP_NAME} v{APP_VERSION} — Otomatisasi Gabung & Validasi Data Delivery")
        self.geometry("1220x780")
        self.minsize(1020, 680)
        self.configure(bg=BG_APP)

        self.config_data = load_config()
        self.stage1_result: Optional[Stage1Result] = None
        self.stage1_current_file: Optional[str] = None
        self.stage1_all_sheets: List[str] = []
        self.stage1_selected_sheets: List[str] = []
        self._sheet_popup: Optional[tk.Toplevel] = None
        self.existing_fix_data: Optional[ExistingFixDataset] = None
        self.stage2_files: List[str] = []
        self.stage2_result: Optional[Stage2Result] = None
        self.status_files_list: List[str] = []
        self.status_loaded_meta: List = []
        self.status_records_map: dict = {}
        self.status_custom_fix_data: Optional[ExistingFixDataset] = None
        self.status_result: Optional[StatusSortResult] = None
        self.status_filtered_rows: List[dict] = []
        self.status_filter_station: Optional[set] = None
        self.status_filter_jenis: Optional[set] = None
        self.status_filter_alasan: Optional[set] = None
        self.status_filter_ket: Optional[set] = None
        self._busy = False
        self._updating = False

        self._setup_styles()
        self._build_header()
        self._build_notebook()
        self._build_statusbar()

        # Enable native Windows Drag & Drop across the entire window
        self._dnd_hook = WindowsFileDropHook(self, self._on_files_dropped)

        # Auto-check GitHub update shortly after startup
        if self.config_data.get("auto_update", True):
            self.after(1200, lambda: self._check_updates_async(manual=False))

    def _log_error(self, title: str, exc_text: str):
        try:
            log_path = os.path.join(os.path.dirname(get_config_path()), "error.log")
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.datetime.now().isoformat()}] {title}\n{exc_text}\n")
        except Exception:
            pass

    def report_callback_exception(self, exc, val, tb):
        err_text = "".join(traceback.format_exception(exc, val, tb))
        self._log_error("Tkinter Callback Exception", err_text)
        try:
            messagebox.showerror("Terjadi Kesalahan", f"{val}\n\nDetail dicatat ke %APPDATA%\\JnTAutoData\\error.log")
        except Exception:
            pass

    def _setup_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=("Segoe UI", 10), background=BG_APP, foreground=TEXT_DARK)
        style.configure("TFrame", background=BG_APP)
        style.configure("Card.TFrame", background=BG_CARD)
        style.configure("TNotebook", background=BG_APP, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 10, "bold"),
            padding=[16, 9],
            background="#E2E8F0",
            foreground="#334155",
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", BG_CARD), ("active", "#DBEAFE")],
            foreground=[("selected", PRIMARY), ("active", TEXT_DARK)],
        )

        style.configure(
            "Treeview",
            background=BG_CARD,
            foreground=TEXT_DARK,
            fieldbackground=BG_CARD,
            rowheight=26,
            font=("Segoe UI", 9),
            borderwidth=1,
            relief="solid",
        )
        style.configure(
            "Treeview.Heading",
            background="#1E293B",
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=[6, 6],
            relief="flat",
        )
        style.map("Treeview.Heading", background=[("active", "#334155")])
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", TEXT_DARK)])

        style.configure("Horizontal.TProgressbar", troughcolor="#E2E8F0", background=PRIMARY, thickness=8)

    def _make_button(self, parent, text, command, bg=PRIMARY, fg="#FFFFFF", padx=14, pady=7, font_size=9):
        btn = tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=bg,
            activeforeground=fg,
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", font_size, "bold"),
            padx=padx,
            pady=pady,
        )
        return btn

    def _build_header(self):
        hdr = tk.Frame(self, bg=BG_HEADER, height=64)
        hdr.pack(fill="x", side="top")
        hdr.pack_propagate(False)

        left = tk.Frame(hdr, bg=BG_HEADER)
        left.pack(side="left", padx=18, pady=8)
        tk.Label(
            left,
            text=APP_NAME,
            bg=BG_HEADER,
            fg="#FFFFFF",
            font=("Segoe UI", 16, "bold"),
        ).pack(side="left")
        tk.Label(
            left,
            text=f" v{APP_VERSION} ",
            bg="#0EA5E9",
            fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padx=5,
            pady=1,
        ).pack(side="left", padx=(8, 0), pady=(3, 0))
        tk.Label(
            left,
            text="  |  Otomatisasi Gabung & Validasi Delivery + Scan Sampai",
            bg=BG_HEADER,
            fg="#94A3B8",
            font=("Segoe UI", 10),
        ).pack(side="left", pady=(3, 0))

        right = tk.Frame(hdr, bg=BG_HEADER)
        right.pack(side="right", padx=18)

        self.btn_check_update = self._make_button(
            right,
            "↻ Cek Update",
            lambda: self._check_updates_async(manual=True),
            bg="#334155",
            fg="#F8FAFC",
            padx=10,
            pady=4,
            font_size=8,
        )
        self.btn_check_update.pack(side="right", padx=(8, 0))

        self.lbl_update_status = tk.Label(
            right,
            text=f"  v{APP_VERSION}  ",
            bg="#1E293B",
            fg="#CBD5E1",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
        )
        self.lbl_update_status.pack(side="right", padx=(8, 0))

        self.lbl_header_badge = tk.Label(
            right,
            text="  Drag & Drop Aktif  ",
            bg="#1E3A8A",
            fg="#BFDBFE",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
        )
        self.lbl_header_badge.pack(side="right")

    def _build_notebook(self):
        container = tk.Frame(self, bg=BG_APP)
        container.pack(fill="both", expand=True, padx=14, pady=(10, 6))

        self.notebook = ttk.Notebook(container)
        self.notebook.pack(fill="both", expand=True)

        self.tab1 = tk.Frame(self.notebook, bg=BG_APP)
        self.tab2 = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_status = tk.Frame(self.notebook, bg=BG_APP)
        self.tab3 = tk.Frame(self.notebook, bg=BG_APP)
        self.tab4 = tk.Frame(self.notebook, bg=BG_APP)

        self.notebook.add(self.tab1, text="  1. Scan Awal & Batch (1000/500/200)  ")
        self.notebook.add(self.tab2, text="  2. Gabung & Validasi (FIX DATA)  ")
        self.notebook.add(self.tab_status, text="  3. Pemilahan Status / DP Scan  ")
        self.notebook.add(self.tab3, text="  4. Ringkasan & Log Anomali  ")
        self.notebook.add(self.tab4, text="  5. Pengaturan  ")

        self._build_tab1()
        self._build_tab2()
        self._build_tab_status()
        self._build_tab3()
        self._build_tab4()

    def _build_statusbar(self):
        bar = tk.Frame(self, bg="#E2E8F0", height=30)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)

        self.var_status = tk.StringVar(value="Siap. Tarik & lepas (Drag & Drop) file Excel ke jendela aplikasi.")
        tk.Label(
            bar,
            textvariable=self.var_status,
            bg="#E2E8F0",
            fg="#334155",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(side="left", padx=14, fill="x", expand=True)

        self.progress = ttk.Progressbar(bar, mode="determinate", length=200)
        self.progress.pack(side="right", padx=14, pady=6)

    def _set_status(self, msg: str, pct: Optional[float] = None):
        self.var_status.set(msg)
        if pct is not None:
            self.progress["value"] = max(0, min(100, pct))
        self.update_idletasks()

    # =========================================================================
    # DRAG & DROP ROUTER
    # =========================================================================
    def _on_files_dropped(self, raw_paths: List[str]):
        if self._busy:
            return
        try:
            self.lift()
            files = expand_input_paths(raw_paths)
            if not files:
                messagebox.showwarning(
                    "File Tidak Didukung",
                    "Tidak ditemukan file .xlsx atau .csv yang valid dari item yang dijatuhkan.",
                )
                return

            current_tab = self.notebook.index(self.notebook.select())

            # Auto-detect 'Pencarian Status Ter-update' files dropped anywhere -> Tab 3 Pemilahan Status
            status_files = [f for f in files if detect_status_update_file(f)]
            other_files = [f for f in files if f not in status_files]
            if status_files:
                self.notebook.select(2)
                self._load_status_update_files(status_files, append=(current_tab == 2 and bool(self.status_files_list)))
                if len(other_files) == 1:
                    self._load_status_fix_file(other_files[0])
                return

            # If currently on Tab 3 (Pemilahan Status) and user drops a FIX DATA workbook
            if current_tab == 2:
                self._load_status_fix_file(files[0])
                return

            # Smart auto-detect if user drops raw Delivery/Sampai files on another tab
            if current_tab == 0 and len(files) == 1:
                ftype = self._quick_detect_file(files[0])
                if ftype in ("delivery", "sampai"):
                    ans = messagebox.askyesno(
                        "File Raw Terdeteksi",
                        f"File '{os.path.basename(files[0])}' terdeteksi sebagai file raw Monitor {ftype.title()}.\n\n"
                        "Masukkan ke Tahap 2 (Gabung & Validasi)?\n"
                        "(Pilih 'No' jika tetap ingin memprosesnya di Tahap 1)",
                    )
                    if ans:
                        self.notebook.select(1)
                        self._add_stage2_files(files)
                        return
                self._load_stage1_file(files[0])
                return

            if current_tab == 0 and len(files) > 1:
                self.notebook.select(1)
                self._add_stage2_files(files)
                return

            if current_tab == 1:
                self._add_stage2_files(files)
                return

            # On Tab 3 or Tab 4: auto-route by file count / header
            if len(files) > 1 or self._quick_detect_file(files[0]) in ("delivery", "sampai"):
                self.notebook.select(1)
                self._add_stage2_files(files)
            else:
                self.notebook.select(0)
                self._load_stage1_file(files[0])
        except Exception as exc:
            self._log_error("Drag & Drop Error", traceback.format_exc())
            messagebox.showerror("Error Drag & Drop", str(exc))

    def _quick_detect_file(self, fp: str) -> str:
        try:
            if fp.lower().endswith(".csv"):
                rows = read_csv_rows(fp)
            else:
                sheets = list_excel_sheets(fp)
                if len(sheets) > 1:
                    return "stage1_workbook"
                _, rows = read_excel_sheet_rows(fp)
            for r in rows:
                if any(c is not None and str(c).strip() != "" for c in r):
                    return detect_file_type(list(r))
        except Exception:
            pass
        return "unknown"

    # =========================================================================
    # TAB 1: TAHAP 1 — SCAN AWAL & BATCHING (PER 500 / PER 200)
    # =========================================================================
    def _build_tab1(self):
        # Top File Drop & Picker Card
        top_card = tk.Frame(self.tab1, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        top_card.pack(fill="x", pady=(8, 8))

        drop_box = tk.Frame(top_card, bg=BG_DROP, highlightbackground=BORDER_DROP, highlightthickness=1)
        drop_box.pack(fill="x", padx=12, pady=10)

        drop_left = tk.Frame(drop_box, bg=BG_DROP)
        drop_left.pack(side="left", padx=12, pady=10, fill="x", expand=True)
        tk.Label(
            drop_left,
            text="Tahap 1: Bersihkan Data Scan Awal, Hapus Duplikat & Noise, Pecah Batch Per 500 / Per 200",
            bg=BG_DROP,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x")
        self.lbl_s1_file = tk.Label(
            drop_left,
            text="Tarik & lepas file Excel hasil scan (format multi-kolom Sheet1 / 1 kolom) ke sini, atau pilih file / paste di bawah.",
            bg=BG_DROP,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.lbl_s1_file.pack(fill="x", pady=(2, 0))

        drop_right = tk.Frame(drop_box, bg=BG_DROP)
        drop_right.pack(side="right", padx=12, pady=8)

        self.btn_s1_sheets = tk.Button(
            drop_right,
            text="Pilih Sheet (0/0) ▾",
            command=self._open_sheet_selector_popup,
            bg="#FFFFFF",
            fg=TEXT_DARK,
            activebackground="#E2E8F0",
            activeforeground=TEXT_DARK,
            relief="solid",
            bd=1,
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6,
            state="disabled",
        )
        self.btn_s1_sheets.pack(side="left", padx=(0, 8))

        self._make_button(drop_right, "Pilih File Excel/CSV", self._browse_stage1_file, bg=PRIMARY).pack(side="left")

        # Existing DATA FIKS Exclusion Bar (same workbook sheet OR separate Excel file)
        excl_bar = tk.Frame(top_card, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        excl_bar.pack(fill="x", padx=12, pady=(0, 10))

        tk.Label(
            excl_bar,
            text="Pembanding Sudah Ada (DATA FIKS):",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(10, 6), pady=6)

        self.var_excl_sheet = tk.StringVar(value="(Tidak Ada)")
        self.cmb_excl_sheet = ttk.Combobox(
            excl_bar,
            textvariable=self.var_excl_sheet,
            values=["(Tidak Ada)"],
            width=26,
            state="readonly",
        )
        self.cmb_excl_sheet.pack(side="left", padx=(0, 6), pady=6)
        self.cmb_excl_sheet.bind("<<ComboboxSelected>>", lambda _e: self._on_excl_sheet_selected())

        self._make_button(
            excl_bar,
            "📂 Pilih File Pembanding Lain",
            self._browse_existing_fix_file,
            bg="#475569",
            padx=10,
            pady=4,
            font_size=8,
        ).pack(side="left", padx=(0, 6), pady=5)

        self._make_button(
            excl_bar,
            "✕ Reset",
            self._clear_existing_fix,
            bg="#94A3B8",
            fg="#FFFFFF",
            padx=8,
            pady=4,
            font_size=8,
        ).pack(side="left", padx=(0, 10), pady=5)

        self.var_only_new = tk.BooleanVar(value=True)
        self.chk_only_new = tk.Checkbutton(
            excl_bar,
            text="Fokus Resi Baru Saja (lewatkan yg sudah ada)",
            variable=self.var_only_new,
            command=self._reprocess_stage1_current,
            bg="#F8FAFC",
            fg=PRIMARY,
            font=("Segoe UI", 9, "bold"),
            activebackground="#F8FAFC",
        )
        self.chk_only_new.pack(side="left", padx=4)

        self.lbl_excl_info = tk.Label(
            excl_bar,
            text="Belum ada pembanding",
            bg="#F8FAFC",
            fg=TEXT_MUTED,
            font=("Segoe UI", 8, "italic"),
        )
        self.lbl_excl_info.pack(side="right", padx=10)

        # Main split area: Left (Paste box), Right (Stats + Copy Batch buttons)
        body = tk.Frame(self.tab1, bg=BG_APP)
        body.pack(fill="both", expand=True)

        # Left card: Paste input
        left_card = tk.Frame(body, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1, width=360)
        left_card.pack(side="left", fill="both", padx=(0, 8))
        left_card.pack_propagate(False)

        tk.Label(
            left_card,
            text="Atau Paste Langsung dari Excel / Scanner",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", padx=12, pady=(10, 4))

        txt_wrap = tk.Frame(left_card, bg=BG_CARD)
        txt_wrap.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self.txt_s1_paste = tk.Text(
            txt_wrap,
            font=("Consolas", 9),
            wrap="none",
            relief="solid",
            bd=1,
            bg="#F8FAFC",
            fg=TEXT_DARK,
        )
        sb_y = ttk.Scrollbar(txt_wrap, orient="vertical", command=self.txt_s1_paste.yview)
        sb_x = ttk.Scrollbar(txt_wrap, orient="horizontal", command=self.txt_s1_paste.xview)
        self.txt_s1_paste.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.txt_s1_paste.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        txt_wrap.grid_rowconfigure(0, weight=1)
        txt_wrap.grid_columnconfigure(0, weight=1)

        btn_row_l = tk.Frame(left_card, bg=BG_CARD)
        btn_row_l.pack(fill="x", padx=12, pady=(0, 12))
        self._make_button(btn_row_l, "Proses Data Paste", self._process_stage1_paste, bg=PRIMARY).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._make_button(btn_row_l, "Bersihkan", self._clear_stage1, bg="#64748B", padx=10).pack(side="right")

        # Right card: KPI + Batch Copy Buttons
        right_card = tk.Frame(body, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        right_card.pack(side="right", fill="both", expand=True)

        # KPI Row (5 cards including Sudah Ada / Dilewati)
        kpi_frame = tk.Frame(right_card, bg=BG_CARD)
        kpi_frame.pack(fill="x", padx=12, pady=12)
        self.s1_kpi_total = self._create_kpi_card(kpi_frame, "Total Scan", "0", "#334155")
        self.s1_kpi_existing = self._create_kpi_card(kpi_frame, "Sudah Ada (Dilewati)", "0", PURPLE)
        self.s1_kpi_valid = self._create_kpi_card(kpi_frame, "Resi Siap Tarik", "0", SUCCESS)
        self.s1_kpi_dups = self._create_kpi_card(kpi_frame, "Duplikat Dibuang", "0", WARNING)
        self.s1_kpi_noise = self._create_kpi_card(kpi_frame, "Noise / Salah Scan", "0", DANGER)

        # Scrollable Batch Container
        batch_outer = tk.Frame(right_card, bg=BG_CARD)
        batch_outer.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self.s1_canvas = tk.Canvas(batch_outer, bg=BG_CARD, highlightthickness=0)
        s1_sb = ttk.Scrollbar(batch_outer, orient="vertical", command=self.s1_canvas.yview)
        self.s1_batch_inner = tk.Frame(self.s1_canvas, bg=BG_CARD)
        self.s1_batch_inner.bind(
            "<Configure>",
            lambda _e: self.s1_canvas.configure(scrollregion=self.s1_canvas.bbox("all")),
        )
        self._s1_canvas_win = self.s1_canvas.create_window((0, 0), window=self.s1_batch_inner, anchor="nw")
        self.s1_canvas.bind(
            "<Configure>",
            lambda e: self.s1_canvas.itemconfig(self._s1_canvas_win, width=e.width),
        )
        self.s1_canvas.configure(yscrollcommand=s1_sb.set)
        self.s1_canvas.pack(side="left", fill="both", expand=True)
        s1_sb.pack(side="right", fill="y")

        tk.Label(
            self.s1_batch_inner,
            text="Belum ada data diproses. Drop file Excel atau paste daftar resi untuk membuat tombol Copy Batch per 500 & per 200.",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9, "italic"),
            wraplength=560,
            justify="left",
        ).pack(anchor="w", pady=10)

        # Bottom action bar for Stage 1
        s1_bottom = tk.Frame(right_card, bg=BG_CARD)
        s1_bottom.pack(fill="x", padx=12, pady=(4, 12))
        self.btn_s1_preview = self._make_button(
            s1_bottom, "👁 Preview di Excel", self._preview_stage1_excel, bg="#7C3AED"
        )
        self.btn_s1_preview.pack(side="left", padx=(0, 8))
        self.btn_s1_export = self._make_button(
            s1_bottom, "💾 Export Daftar Batch (.xlsx)", self._export_stage1_excel, bg=SUCCESS
        )
        self.btn_s1_export.pack(side="left", padx=(0, 8))
        self.btn_s1_copy_all = self._make_button(
            s1_bottom, "Copy Semua Resi Valid", self._copy_all_stage1, bg="#0284C7"
        )
        self.btn_s1_copy_all.pack(side="left", padx=(0, 8))
        self._make_button(
            s1_bottom, "Lanjut ke Tahap 2 →", lambda: self.notebook.select(1), bg="#1E293B"
        ).pack(side="right")

    def _create_kpi_card(self, parent, title: str, initial: str, accent: str) -> tk.Label:
        card = tk.Frame(parent, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        card.pack(side="left", fill="x", expand=True, padx=4)
        strip = tk.Frame(card, bg=accent, height=4)
        strip.pack(fill="x")
        tk.Label(card, text=title, bg="#F8FAFC", fg=TEXT_MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=10, pady=(6, 0))
        lbl = tk.Label(card, text=initial, bg="#F8FAFC", fg=accent, font=("Segoe UI", 16, "bold"))
        lbl.pack(anchor="w", padx=10, pady=(0, 8))
        return lbl

    def _browse_stage1_file(self):
        fp = filedialog.askopenfilename(
            title="Pilih File Excel/CSV Hasil Scan Awal",
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("Semua File", "*.*")],
        )
        if fp:
            self._load_stage1_file(fp)

    def _update_sheet_button_label(self):
        total = len(self.stage1_all_sheets)
        sel = len(self.stage1_selected_sheets)
        if total == 0:
            self.btn_s1_sheets.config(text="Pilih Sheet (0/0) ▾", state="disabled", bg="#F1F5F9", fg=TEXT_MUTED)
            return
        if sel == 1:
            name = self.stage1_selected_sheets[0]
            short = name if len(name) <= 16 else name[:14] + "…"
            txt = f"Sheet: {short} (1/{total}) ▾"
        else:
            txt = f"Pilih Sheet ({sel}/{total} dipilih) ▾"
        self.btn_s1_sheets.config(text=txt, state="normal", bg="#FFFFFF", fg=TEXT_DARK)

    def _open_sheet_selector_popup(self):
        if not self.stage1_all_sheets:
            return
        if self._sheet_popup is not None and self._sheet_popup.winfo_exists():
            self._sheet_popup.lift()
            return

        pop = tk.Toplevel(self)
        self._sheet_popup = pop
        pop.title("Pilih Sheet (Multi-Ceklis)")
        pop.configure(bg=BG_CARD)
        pop.resizable(False, False)
        pop.transient(self)
        pop.grab_set()

        # Position cleanly right under the sheet picker button
        self.update_idletasks()
        bx = self.btn_s1_sheets.winfo_rootx()
        by = self.btn_s1_sheets.winfo_rooty() + self.btn_s1_sheets.winfo_height() + 4
        pop_w = 340
        row_h = 28
        list_h = min(260, max(90, len(self.stage1_all_sheets) * row_h + 12))
        pop_h = list_h + 130
        screen_w = self.winfo_screenwidth()
        if bx + pop_w > screen_w - 20:
            bx = max(20, screen_w - pop_w - 20)
        pop.geometry(f"{pop_w}x{pop_h}+{bx}+{by}")

        tk.Label(
            pop,
            text="Pilih Sheet yang Ingin Digabung",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w", padx=14, pady=(12, 2))
        tk.Label(
            pop,
            text="Ceklis 1 atau lebih sheet (deduplikasi otomatis lintas sheet):",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
        ).pack(anchor="w", padx=14, pady=(0, 8))

        # Quick select/clear bar
        qbar = tk.Frame(pop, bg=BG_CARD)
        qbar.pack(fill="x", padx=14, pady=(0, 6))

        sheet_vars = {}
        selected_set = set(self.stage1_selected_sheets)

        def set_all(val: bool):
            for v in sheet_vars.values():
                v.set(val)

        self._make_button(qbar, "✓ Pilih Semua", lambda: set_all(True), bg="#E2E8F0", fg=TEXT_DARK, padx=8, pady=3, font_size=8).pack(side="left", padx=(0, 6))
        self._make_button(qbar, "✕ Kosongkan", lambda: set_all(False), bg="#E2E8F0", fg=TEXT_DARK, padx=8, pady=3, font_size=8).pack(side="left")

        # Scrollable checkbox list
        list_outer = tk.Frame(pop, bg="#F8FAFC", highlightbackground=BORDER_CARD, highlightthickness=1)
        list_outer.pack(fill="both", expand=True, padx=14, pady=(0, 10))

        cvs = tk.Canvas(list_outer, bg="#F8FAFC", highlightthickness=0, height=list_h)
        sb = ttk.Scrollbar(list_outer, orient="vertical", command=cvs.yview)
        inner = tk.Frame(cvs, bg="#F8FAFC")
        inner.bind("<Configure>", lambda _e: cvs.configure(scrollregion=cvs.bbox("all")))
        cvs.create_window((0, 0), window=inner, anchor="nw")
        cvs.configure(yscrollcommand=sb.set)
        cvs.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        for sname in self.stage1_all_sheets:
            var = tk.BooleanVar(value=(sname in selected_set))
            sheet_vars[sname] = var
            cb = tk.Checkbutton(
                inner,
                text=sname,
                variable=var,
                bg="#F8FAFC",
                fg=TEXT_DARK,
                activebackground="#EFF6FF",
                font=("Segoe UI", 9),
                anchor="w",
                padx=8,
                pady=3,
            )
            cb.pack(fill="x", anchor="w")

        def on_apply():
            chosen = [s for s in self.stage1_all_sheets if sheet_vars[s].get()]
            if not chosen:
                messagebox.showwarning("Belum Ada Sheet", "Pilih minimal 1 sheet untuk diproses.", parent=pop)
                return
            self.stage1_selected_sheets = chosen
            self._update_sheet_button_label()
            pop.destroy()
            self._sheet_popup = None
            self._reprocess_stage1_file()

        def on_cancel():
            pop.destroy()
            self._sheet_popup = None

        pop.protocol("WM_DELETE_WINDOW", on_cancel)

        fbar = tk.Frame(pop, bg=BG_CARD)
        fbar.pack(fill="x", padx=14, pady=(0, 12))
        self._make_button(fbar, "✓ Terapkan & Proses", on_apply, bg=PRIMARY, padx=12, pady=6, font_size=9).pack(side="right")
        self._make_button(fbar, "Batal", on_cancel, bg="#64748B", padx=12, pady=6, font_size=9).pack(side="right", padx=(0, 8))

    def _sync_existing_fix_ui(self):
        """Sync existing DATA FIKS labels across Tab 1 and Tab 2."""
        if self.existing_fix_data and self.existing_fix_data.waybills:
            cnt = len(self.existing_fix_data.waybills)
            lbl = f"Aktif: {self.existing_fix_data.source_label} ({_fmt_num(cnt)} resi)"
            self.lbl_excl_info.config(text=lbl, fg=PURPLE, font=("Segoe UI", 8, "bold"))
            if hasattr(self, "lbl_s2_existing"):
                self.lbl_s2_existing.config(text=lbl, fg=PURPLE, font=("Segoe UI", 9, "bold"))
        else:
            self.lbl_excl_info.config(text="Belum ada pembanding", fg=TEXT_MUTED, font=("Segoe UI", 8, "italic"))
            if hasattr(self, "lbl_s2_existing"):
                self.lbl_s2_existing.config(
                    text="Belum ada DATA FIKS lama dipilih (opsional)",
                    fg=TEXT_MUTED,
                    font=("Segoe UI", 9, "italic"),
                )
        if hasattr(self, "lbl_st_fix_src"):
            self._recompute_status_sort()

    def _refresh_excl_sheet_options(self):
        opts = ["(Tidak Ada)"]
        if self.stage1_all_sheets:
            likely = find_likely_fix_sheet(self.stage1_all_sheets)
            if likely:
                opts.append(f"Sheet: {likely} (disarankan)")
            for s in self.stage1_all_sheets:
                if s != likely:
                    opts.append(f"Sheet: {s}")
        self.cmb_excl_sheet["values"] = opts

    def _on_excl_sheet_selected(self):
        val = self.var_excl_sheet.get()
        if not val or val == "(Tidak Ada)":
            self.existing_fix_data = None
            self._sync_existing_fix_ui()
            self._reprocess_stage1_current()
            return
        if val.startswith("Sheet: ") and self.stage1_current_file:
            sname = val[len("Sheet: "):].replace(" (disarankan)", "").strip()
            try:
                self._set_status(f"Memuat pembanding DATA FIKS dari sheet '{sname}'...", 30)
                self.existing_fix_data = load_existing_fix_data(
                    self.stage1_current_file, self.config_data, sheet_name=sname
                )
                self._sync_existing_fix_ui()
                self._reprocess_stage1_current()
            except Exception as exc:
                messagebox.showerror("Gagal Membaca Sheet Pembanding", str(exc))

    def _browse_existing_fix_file(self):
        fp = filedialog.askopenfilename(
            title="Pilih File Excel Pembanding (DATA FIKS / FIX DATA Lama)",
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("Semua File", "*.*")],
        )
        if not fp:
            return
        chosen_sheet = None
        if fp.lower().endswith(".xlsx"):
            sheets = list_excel_sheets(fp)
            if len(sheets) > 1:
                chosen_sheet = self._prompt_single_sheet(fp, sheets)
                if chosen_sheet is None:
                    return
            elif sheets:
                chosen_sheet = sheets[0]
        try:
            self._set_status(f"Memuat DATA FIKS pembanding: {os.path.basename(fp)}...", 35)
            self.existing_fix_data = load_existing_fix_data(fp, self.config_data, sheet_name=chosen_sheet)
            self.var_excl_sheet.set(f"File: {os.path.basename(fp)}")
            self._sync_existing_fix_ui()
            self._reprocess_stage1_current()
            self._set_status(
                f"DATA FIKS pembanding dimuat: {len(self.existing_fix_data.waybills)} resi ({self.existing_fix_data.source_label}).",
                100,
            )
        except Exception as exc:
            messagebox.showerror("Gagal Memuat File Pembanding", str(exc))

    def _prompt_single_sheet(self, fp: str, sheets: List[str]) -> Optional[str]:
        """Small modal dialog to pick which sheet holds DATA FIKS in an external workbook."""
        result = {"sheet": None}
        dlg = tk.Toplevel(self)
        dlg.title("Pilih Sheet DATA FIKS")
        dlg.geometry("360x165")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_CARD)
        dlg.transient(self)
        dlg.grab_set()

        tk.Label(
            dlg,
            text=f"File: {os.path.basename(fp)}",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            wraplength=330,
        ).pack(anchor="w", padx=16, pady=(14, 4))
        tk.Label(
            dlg,
            text="Pilih sheet yang berisi DATA FIKS / resi yang sudah ada:",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
        ).pack(anchor="w", padx=16, pady=(0, 6))

        likely = find_likely_fix_sheet(sheets) or sheets[0]
        var_s = tk.StringVar(value=likely)
        ttk.Combobox(dlg, textvariable=var_s, values=sheets, width=36, state="readonly").pack(padx=16, pady=(0, 12))

        btns = tk.Frame(dlg, bg=BG_CARD)
        btns.pack(fill="x", padx=16)

        def ok():
            result["sheet"] = var_s.get()
            dlg.destroy()

        self._make_button(btns, "✓ Pilih Sheet", ok, bg=PRIMARY, padx=12, pady=5).pack(side="right")
        self._make_button(btns, "Batal", dlg.destroy, bg="#64748B", padx=12, pady=5).pack(side="right", padx=(0, 8))
        self.wait_window(dlg)
        return result["sheet"]

    def _clear_existing_fix(self):
        self.existing_fix_data = None
        self.var_excl_sheet.set("(Tidak Ada)")
        self._sync_existing_fix_ui()
        self._reprocess_stage1_current()
        self._set_status("Pembanding DATA FIKS dikosongkan.", 0)

    def _reprocess_stage1_current(self):
        if self.stage1_current_file:
            self._reprocess_stage1_file()
        elif self.txt_s1_paste.get("1.0", "end").strip():
            self._process_stage1_paste()

    def _load_stage1_file(self, fp: str):
        self.stage1_current_file = fp
        self.lbl_s1_file.config(text=f"File aktif: {fp}")
        if fp.lower().endswith(".xlsx"):
            sheets = list_excel_sheets(fp)
            self.stage1_all_sheets = sheets
            if "Sheet1" in sheets:
                self.stage1_selected_sheets = ["Sheet1"]
            elif sheets:
                self.stage1_selected_sheets = [sheets[0]]
            else:
                self.stage1_selected_sheets = []
        else:
            self.stage1_all_sheets = []
            self.stage1_selected_sheets = []

        # Reset same-file sheet exclusion if previous exclusion came from a different file's sheet
        if self.existing_fix_data and self.var_excl_sheet.get().startswith("Sheet: "):
            self.existing_fix_data = None
            self.var_excl_sheet.set("(Tidak Ada)")

        self._refresh_excl_sheet_options()
        self._sync_existing_fix_ui()
        self._update_sheet_button_label()
        self._reprocess_stage1_file()

    def _reprocess_stage1_file(self):
        if not self.stage1_current_file:
            return
        try:
            chosen = list(self.stage1_selected_sheets) if self.stage1_selected_sheets else None
            excl_set = self.existing_fix_data.waybills if self.existing_fix_data else None
            excl_lbl = self.existing_fix_data.source_label if self.existing_fix_data else ""
            only_new = bool(self.var_only_new.get())
            self._set_status(f"Memproses Tahap 1: {os.path.basename(self.stage1_current_file)}...", 40)
            res = process_stage1_from_file(
                self.stage1_current_file,
                self.config_data,
                sheet_names=chosen,
                existing_waybills=excl_set,
                exclude_source_label=excl_lbl,
                only_new_mode=only_new,
            )
            self._display_stage1_result(res)
            sheet_info = f" ({len(chosen)} sheet)" if chosen and len(chosen) > 1 else ""
            excl_info = f" | {len(res.existing_skipped)} sudah ada dilewati" if excl_set else ""
            self._set_status(
                f"Tahap 1 selesai{sheet_info}: {len(res.valid_waybills)} resi siap tarik{excl_info}.",
                100,
            )
        except Exception as exc:
            self._set_status("Gagal membaca file Tahap 1.", 0)
            messagebox.showerror("Error Membaca File", str(exc))

    def _process_stage1_paste(self):
        txt = self.txt_s1_paste.get("1.0", "end").strip()
        if not txt:
            messagebox.showinfo("Kosong", "Tempelkan (Paste) daftar resi terlebih dahulu di kotak sebelah kiri.")
            return
        self.stage1_current_file = None
        self.stage1_all_sheets = []
        self.stage1_selected_sheets = []
        self._update_sheet_button_label()
        self._refresh_excl_sheet_options()
        self.lbl_s1_file.config(text="Sumber aktif: Paste Manual")
        excl_set = self.existing_fix_data.waybills if self.existing_fix_data else None
        excl_lbl = self.existing_fix_data.source_label if self.existing_fix_data else ""
        res = process_stage1_from_text(
            txt,
            self.config_data,
            existing_waybills=excl_set,
            exclude_source_label=excl_lbl,
            only_new_mode=bool(self.var_only_new.get()),
        )
        self._display_stage1_result(res)
        self._set_status(f"Paste diproses: {len(res.valid_waybills)} resi siap dicopy.", 100)

    def _clear_stage1(self):
        self.txt_s1_paste.delete("1.0", "end")
        self.stage1_result = None
        self.stage1_current_file = None
        self.stage1_all_sheets = []
        self.stage1_selected_sheets = []
        self._update_sheet_button_label()
        self._refresh_excl_sheet_options()
        self.lbl_s1_file.config(text="Tarik & lepas file Excel hasil scan ke sini, atau pilih file / paste di bawah.")
        self.s1_kpi_total.config(text="0")
        self.s1_kpi_existing.config(text="0")
        self.s1_kpi_valid.config(text="0")
        self.s1_kpi_dups.config(text="0")
        self.s1_kpi_noise.config(text="0")
        for w in self.s1_batch_inner.winfo_children():
            w.destroy()
        self._set_status("Data Tahap 1 dibersihkan.", 0)

    def _display_stage1_result(self, res: Stage1Result):
        self.stage1_result = res
        noise_cnt = sum(1 for a in res.anomalies if a.category.startswith("Noise"))
        dup_removed = sum(cnt - 1 for _, cnt, _ in res.duplicates)

        self.s1_kpi_total.config(text=_fmt_num(res.total_scanned))
        self.s1_kpi_existing.config(text=_fmt_num(len(res.existing_skipped)))
        self.s1_kpi_valid.config(text=_fmt_num(len(res.valid_waybills)))
        self.s1_kpi_dups.config(text=_fmt_num(dup_removed))
        self.s1_kpi_noise.config(text=_fmt_num(noise_cnt))

        for w in self.s1_batch_inner.winfo_children():
            w.destroy()

        b_status_size = int(self.config_data.get("batch_status_terupdate", 1000))
        b_sampai_size = int(self.config_data.get("batch_scan_sampai", 500))
        b_deliv_size = int(self.config_data.get("batch_monitoring_delivery", 200))

        # Active exclusion notice banner
        if res.exclude_source_label:
            mode_txt = (
                f"Fokus Resi Baru Saja ({_fmt_num(len(res.new_waybills))} baru siap tarik, {_fmt_num(len(res.existing_skipped))} sudah ada dilewati)"
                if res.only_new_mode
                else f"Mode Semua Resi ({_fmt_num(len(res.all_valid_waybills))} total: {_fmt_num(len(res.new_waybills))} baru + {_fmt_num(len(res.existing_skipped))} sudah ada)"
            )
            banner = tk.Frame(self.s1_batch_inner, bg="#F3E8FF", highlightbackground="#C084FC", highlightthickness=1)
            banner.pack(fill="x", pady=(0, 8))
            tk.Label(
                banner,
                text=f"Pembanding Aktif [{res.exclude_source_label}]  —  {mode_txt}",
                bg="#F3E8FF",
                fg="#581C87",
                font=("Segoe UI", 8, "bold"),
                anchor="w",
                padx=8,
                pady=5,
            ).pack(fill="x")

        # Per-sheet summary strip (always helpful when checking 1 or multiple sheets)
        if res.sheet_stats:
            st_card = tk.Frame(self.s1_batch_inner, bg="#F8FAFC", highlightbackground="#CBD5E1", highlightthickness=1)
            st_card.pack(fill="x", pady=(0, 10))
            title_st = (
                f"Ringkasan Sheet Dipilih ({len(res.sheet_stats)} sheet digabung, deduplikasi lintas sheet):"
                if len(res.sheet_stats) > 1
                else f"Sheet Aktif: {res.sheet_stats[0]['sheet']}"
            )
            tk.Label(
                st_card,
                text=title_st,
                bg="#F8FAFC",
                fg=TEXT_DARK,
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            ).pack(fill="x", padx=8, pady=(6, 3))
            for st in res.sheet_stats:
                if res.exclude_source_label:
                    line = (
                        f"  • {st['sheet']}  —  Scan: {_fmt_num(st['scanned'])}  |  "
                        f"Sudah Ada: {_fmt_num(st.get('skipped_existing', 0))}  |  "
                        f"Baru: {_fmt_num(st.get('new_added', 0))}  |  "
                        f"Dup: {_fmt_num(st['dups'])}  |  Noise: {_fmt_num(st['noise'])}"
                    )
                else:
                    line = (
                        f"  • {st['sheet']}  —  Scan: {_fmt_num(st['scanned'])}  |  "
                        f"Valid Unik Masuk: {_fmt_num(st['valid_added'])}  |  "
                        f"Duplikat: {_fmt_num(st['dups'])}  |  Noise: {_fmt_num(st['noise'])}"
                    )
                tk.Label(
                    st_card,
                    text=line,
                    bg="#F8FAFC",
                    fg="#334155",
                    font=("Segoe UI", 8),
                    anchor="w",
                ).pack(fill="x", padx=8, pady=1)
            tk.Frame(st_card, bg="#F8FAFC", height=4).pack()

        if not res.valid_waybills:
            empty_msg = (
                f"Semua {_fmt_num(len(res.existing_skipped))} resi valid sudah ada di {res.exclude_source_label} — tidak ada resi baru yang perlu ditarik!"
                if res.exclude_source_label and res.existing_skipped and res.only_new_mode
                else "Tidak ada resi valid yang ditemukan. Cek pengaturan filter resi atau pilihan sheet."
            )
            tk.Label(
                self.s1_batch_inner,
                text=empty_msg,
                bg=BG_CARD,
                fg=SUCCESS if (res.exclude_source_label and res.existing_skipped) else DANGER,
                font=("Segoe UI", 9, "bold"),
                wraplength=560,
                justify="left",
            ).pack(anchor="w", pady=10)
            return

        # Section 0: Batch Cek Status Ter-update (per 1000)
        tk.Label(
            self.s1_batch_inner,
            text=f"Batch Cek Status Ter-update (per {_fmt_num(b_status_size)} resi) — klik tombol untuk langsung Copy:",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(4, 6))

        grid_st = tk.Frame(self.s1_batch_inner, bg=BG_CARD)
        grid_st.pack(fill="x", pady=(0, 12))
        for i, batch in enumerate(res.batches_status_terupdate):
            start_n = i * b_status_size + 1
            end_n = start_n + len(batch) - 1
            lbl_text = f"Copy Status Batch {i+1} ({start_n}-{end_n})"
            btn = self._make_button(grid_st, lbl_text, None, bg="#6D28D9", padx=12, pady=6, font_size=9)
            btn.config(command=lambda b=batch, b_btn=btn, idx=i + 1: self._copy_batch(b, b_btn, f"Status Batch {idx}"))
            btn.grid(row=i // 3, column=i % 3, padx=4, pady=4, sticky="ew")
        for c in range(3):
            grid_st.grid_columnconfigure(c, weight=1)

        # Section A: Batch Scan Sampai (per 500)
        tk.Label(
            self.s1_batch_inner,
            text=f"Batch Cek Scan Sampai (per {b_sampai_size} resi) — klik tombol untuk langsung Copy:",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(4, 6))

        grid_s = tk.Frame(self.s1_batch_inner, bg=BG_CARD)
        grid_s.pack(fill="x", pady=(0, 12))
        for i, batch in enumerate(res.batches_sampai):
            start_n = i * b_sampai_size + 1
            end_n = start_n + len(batch) - 1
            lbl_text = f"Copy Sampai Batch {i+1} ({start_n}-{end_n})"
            btn = self._make_button(grid_s, lbl_text, None, bg="#1D4ED8", padx=12, pady=6, font_size=9)
            btn.config(command=lambda b=batch, b_btn=btn, idx=i + 1: self._copy_batch(b, b_btn, f"Sampai Batch {idx}"))
            btn.grid(row=i // 3, column=i % 3, padx=4, pady=4, sticky="ew")
        for c in range(3):
            grid_s.grid_columnconfigure(c, weight=1)

        # Section B: Batch Monitoring Delivery (per 200)
        tk.Label(
            self.s1_batch_inner,
            text=f"Batch Cek Monitoring Delivery (per {b_deliv_size} resi) — klik tombol untuk langsung Copy:",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(4, 6))

        grid_d = tk.Frame(self.s1_batch_inner, bg=BG_CARD)
        grid_d.pack(fill="x", pady=(0, 12))
        for i, batch in enumerate(res.batches_delivery):
            start_n = i * b_deliv_size + 1
            end_n = start_n + len(batch) - 1
            lbl_text = f"Copy Delivery Batch {i+1} ({start_n}-{end_n})"
            btn = self._make_button(grid_d, lbl_text, None, bg="#0F766E", padx=12, pady=6, font_size=9)
            btn.config(command=lambda b=batch, b_btn=btn, idx=i + 1: self._copy_batch(b, b_btn, f"Delivery Batch {idx}"))
            btn.grid(row=i // 3, column=i % 3, padx=4, pady=4, sticky="ew")
        for c in range(3):
            grid_d.grid_columnconfigure(c, weight=1)

        # Noise Preview Box if any noise found
        noise_items = [a for a in res.anomalies if a.category.startswith("Noise")]
        if noise_items:
            tk.Label(
                self.s1_batch_inner,
                text=f"Data Salah Scan / Noise yang Disaring ({len(noise_items)} item):",
                bg=BG_CARD,
                fg=DANGER,
                font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w", pady=(6, 4))
            for a in noise_items[:12]:
                tk.Label(
                    self.s1_batch_inner,
                    text=f"  • {a.value}  —  {a.detail}  [{a.source}]",
                    bg="#FEF2F2",
                    fg="#991B1B",
                    font=("Segoe UI", 8),
                    anchor="w",
                    padx=6,
                    pady=2,
                ).pack(fill="x", pady=1)
            if len(noise_items) > 12:
                tk.Label(
                    self.s1_batch_inner,
                    text=f"  ... dan {len(noise_items) - 12} item lainnya (lihat lengkap di export/Log Anomali).",
                    bg=BG_CARD,
                    fg=TEXT_MUTED,
                    font=("Segoe UI", 8, "italic"),
                ).pack(anchor="w")

    def _copy_batch(self, items: List[str], btn: tk.Button, label: str):
        text = "\n".join(items)
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()
        btn.config(bg=SUCCESS, text=f"✓ {label} Tersalin ({len(items)})")
        self._set_status(f"{label} ({len(items)} resi) disalin ke clipboard — siap Ctrl+V ke sistem.", 100)

    def _copy_all_stage1(self):
        if not self.stage1_result or not self.stage1_result.valid_waybills:
            messagebox.showinfo("Belum Ada Data", "Proses data Tahap 1 terlebih dahulu.")
            return
        items = self.stage1_result.valid_waybills
        self.clipboard_clear()
        self.clipboard_append("\n".join(items))
        self.update()
        self._set_status(f"Semua {len(items)} resi valid disalin ke clipboard.", 100)

    def _preview_stage1_excel(self):
        if not self.stage1_result or not self.stage1_result.valid_waybills:
            messagebox.showinfo("Belum Ada Data", "Proses data Tahap 1 terlebih dahulu.")
            return
        try:
            tmp_path = create_temp_preview_path("PREVIEW_BATCH_TAHAP1")
            export_stage1_batches_excel(self.stage1_result, tmp_path)
            os.startfile(tmp_path)
            self._set_status(f"Membuka preview langsung di Excel: {os.path.basename(tmp_path)}", 100)
        except Exception as exc:
            messagebox.showerror("Gagal Preview Excel", str(exc))

    def _export_stage1_excel(self):
        if not self.stage1_result or not self.stage1_result.valid_waybills:
            messagebox.showinfo("Belum Ada Data", "Proses data Tahap 1 terlebih dahulu.")
            return
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        init_dir = self.config_data.get("last_export_dir") or os.path.expanduser("~")
        out_path = filedialog.asksaveasfilename(
            title="Simpan Daftar Batch Tahap 1",
            initialdir=init_dir,
            initialfile=f"BATCH_SCAN_BERSIH_{stamp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            export_stage1_batches_excel(self.stage1_result, out_path)
            self.config_data["last_export_dir"] = os.path.dirname(out_path)
            save_config(self.config_data)
            self._set_status(f"Batch Tahap 1 tersimpan di: {out_path}", 100)
            if messagebox.askyesno("Berhasil Disimpan", f"File berhasil disimpan:\n{out_path}\n\nBuka file sekarang?"):
                os.startfile(out_path)
        except Exception as exc:
            messagebox.showerror("Gagal Export", str(exc))

    # =========================================================================
    # TAB 2: TAHAP 2 — GABUNG & VALIDASI RAW -> FIX DATA
    # =========================================================================
    def _build_tab2(self):
        # Top drop & controls card
        top = tk.Frame(self.tab2, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        top.pack(fill="x", pady=(8, 8))

        drop_bar = tk.Frame(top, bg=BG_DROP, highlightbackground=BORDER_DROP, highlightthickness=1)
        drop_bar.pack(fill="x", padx=12, pady=10)

        left_txt = tk.Frame(drop_bar, bg=BG_DROP)
        left_txt.pack(side="left", padx=12, pady=10, fill="x", expand=True)
        tk.Label(
            left_txt,
            text="Tahap 2: Gabung Banyak File Monitor Delivery + Monitor Sampai Otomatis",
            bg=BG_DROP,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            left_txt,
            text="Tarik & lepas semua file Excel raw (atau langsung 1 folder) ke jendela ini. Aplikasi otomatis bedakan Delivery vs Sampai.",
            bg=BG_DROP,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        btns = tk.Frame(drop_bar, bg=BG_DROP)
        btns.pack(side="right", padx=12, pady=8)
        self._make_button(btns, "+ Tambah File", self._browse_stage2_files, bg=PRIMARY, padx=12).pack(side="left", padx=3)
        self._make_button(btns, "+ Tambah Folder", self._browse_stage2_folder, bg="#0284C7", padx=12).pack(side="left", padx=3)
        self._make_button(btns, "Hapus Terpilih", self._remove_selected_stage2, bg="#64748B", padx=10).pack(side="left", padx=3)
        self._make_button(btns, "Kosongkan", self._clear_stage2_files, bg=DANGER, padx=10).pack(side="left", padx=3)

        # File Queue List
        queue_frame = tk.Frame(top, bg=BG_CARD)
        queue_frame.pack(fill="x", padx=12, pady=(0, 8))

        cols_q = ("file", "type", "path")
        self.tree_queue = ttk.Treeview(queue_frame, columns=cols_q, show="headings", height=5)
        self.tree_queue.heading("file", text="Nama File")
        self.tree_queue.heading("type", text="Tipe (Auto-Deteksi)")
        self.tree_queue.heading("path", text="Lokasi File")
        self.tree_queue.column("file", width=360)
        self.tree_queue.column("type", width=180, anchor="center")
        self.tree_queue.column("path", width=520)
        sb_q = ttk.Scrollbar(queue_frame, orient="vertical", command=self.tree_queue.yview)
        self.tree_queue.configure(yscrollcommand=sb_q.set)
        self.tree_queue.pack(side="left", fill="x", expand=True)
        sb_q.pack(side="right", fill="y")

        # Existing DATA FIKS Merge / New-Only Bar on Tab 2
        s2_ex_bar = tk.Frame(top, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        s2_ex_bar.pack(fill="x", padx=12, pady=(0, 8))

        tk.Label(
            s2_ex_bar,
            text="Mode DATA FIKS Lama:",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(10, 6), pady=6)

        self.var_s2_merge_mode = tk.StringVar(value="merge")
        tk.Radiobutton(
            s2_ex_bar,
            text="Gabung DATA FIKS Lama + Baru (keterangan manual tetap utuh)",
            variable=self.var_s2_merge_mode,
            value="merge",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            activebackground="#F8FAFC",
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 8))
        tk.Radiobutton(
            s2_ex_bar,
            text="Export Hanya Data Baru (siap copy-paste)",
            variable=self.var_s2_merge_mode,
            value="new_only",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            activebackground="#F8FAFC",
            font=("Segoe UI", 8),
        ).pack(side="left", padx=(0, 10))

        self._make_button(
            s2_ex_bar,
            "📂 Pilih DATA FIKS Lama",
            self._browse_existing_fix_file,
            bg="#475569",
            padx=8,
            pady=3,
            font_size=8,
        ).pack(side="left", padx=(0, 6), pady=5)
        self._make_button(
            s2_ex_bar,
            "✕",
            self._clear_existing_fix,
            bg="#94A3B8",
            padx=6,
            pady=3,
            font_size=8,
        ).pack(side="left", padx=(0, 8), pady=5)

        self.lbl_s2_existing = tk.Label(
            s2_ex_bar,
            text="Belum ada DATA FIKS lama dipilih (opsional)",
            bg="#F8FAFC",
            fg=TEXT_MUTED,
            font=("Segoe UI", 8, "italic"),
        )
        self.lbl_s2_existing.pack(side="right", padx=10)

        # Process & Export Action Bar
        act_bar = tk.Frame(top, bg=BG_CARD)
        act_bar.pack(fill="x", padx=12, pady=(2, 12))

        self.btn_run_s2 = self._make_button(
            act_bar, "▶  Proses Gabung & Validasi", self._run_stage2_async, bg=PRIMARY, padx=16, pady=9, font_size=10
        )
        self.btn_run_s2.pack(side="left", padx=(0, 8))

        self.btn_preview_s2 = self._make_button(
            act_bar, "👁  Preview Langsung di Excel", self._preview_stage2_excel, bg="#7C3AED", padx=16, pady=9, font_size=10
        )
        self.btn_preview_s2.pack(side="left", padx=(0, 8))

        self.btn_export_s2 = self._make_button(
            act_bar, "💾  Export Excel (.xlsx)", self._export_stage2_excel, bg=SUCCESS, padx=16, pady=9, font_size=10
        )
        self.btn_export_s2.pack(side="left", padx=(0, 8))

        self.var_open_after = tk.BooleanVar(value=True)
        tk.Checkbutton(
            act_bar,
            text="Langsung buka Excel setelah export",
            variable=self.var_open_after,
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9),
            activebackground=BG_CARD,
        ).pack(side="left", padx=6)

        self.lbl_s2_quick = tk.Label(
            act_bar,
            text="Antrean: 0 file",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_s2_quick.pack(side="right")

        # Bottom Preview Card (FIX DATA live table + filter)
        prev_card = tk.Frame(self.tab2, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        prev_card.pack(fill="both", expand=True)

        filt_bar = tk.Frame(prev_card, bg=BG_CARD)
        filt_bar.pack(fill="x", padx=12, pady=(10, 6))

        tk.Label(
            filt_bar,
            text="Pratinjau FIX DATA",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        tk.Label(filt_bar, text="   Filter Status:", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(14, 4))
        self.var_prev_status = tk.StringVar(value="Semua")
        cmb_st = ttk.Combobox(
            filt_bar,
            textvariable=self.var_prev_status,
            values=["Semua", "STUCK", "Perhatian", "Aman", "Belum Scan Sampai"],
            width=18,
            state="readonly",
        )
        cmb_st.pack(side="left", padx=(0, 10))
        cmb_st.bind("<<ComboboxSelected>>", lambda _e: self._refresh_preview_table())

        tk.Label(filt_bar, text="Cari Waybill / Sprinter / Penerima:", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(6, 4))
        self.var_prev_search = tk.StringVar(value="")
        ent_s = ttk.Entry(filt_bar, textvariable=self.var_prev_search, width=26)
        ent_s.pack(side="left")
        ent_s.bind("<KeyRelease>", lambda _e: self._refresh_preview_table())

        self.lbl_prev_count = tk.Label(filt_bar, text="0 baris", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9))
        self.lbl_prev_count.pack(side="right")

        # Quick Copy Batch Status Ter-update (per 1000) directly from FIX DATA
        self.s2_status_batch_bar = tk.Frame(prev_card, bg="#F5F3FF", highlightbackground="#DDD6FE", highlightthickness=1)
        self.s2_status_batch_bar.pack(fill="x", padx=12, pady=(0, 6))
        tk.Label(
            self.s2_status_batch_bar,
            text="Copy Batch Status Ter-update (per 1.000) dari FIX DATA:",
            bg="#F5F3FF",
            fg="#5B21B6",
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(8, 6), pady=4)
        self.s2_status_batch_btns = tk.Frame(self.s2_status_batch_bar, bg="#F5F3FF")
        self.s2_status_batch_btns.pack(side="left", fill="x", expand=True, pady=3)
        tk.Label(
            self.s2_status_batch_btns,
            text="(Proses Tahap 2 untuk memunculkan tombol Copy Batch per 1.000)",
            bg="#F5F3FF",
            fg=TEXT_MUTED,
            font=("Segoe UI", 8, "italic"),
        ).pack(side="left")

        tbl_wrap = tk.Frame(prev_card, bg=BG_CARD)
        tbl_wrap.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        pcols = ("wb", "alasan", "sprinter", "waktu_b", "penerima", "cod", "scan_sampai", "stuck", "ket")
        self.tree_preview = ttk.Treeview(tbl_wrap, columns=pcols, show="headings")
        headers_p = [
            ("wb", "No. Waybill", 130, "w"),
            ("alasan", "Alasan Paket Bermasalah", 220, "w"),
            ("sprinter", "Sprinter Delivery", 155, "w"),
            ("waktu_b", "Waktu Bermasalah", 140, "center"),
            ("penerima", "Penerima", 130, "w"),
            ("cod", "COD (Rp)", 90, "e"),
            ("scan_sampai", "SCAN SAMPAI", 140, "center"),
            ("stuck", "STUCK", 60, "center"),
            ("ket", "KETERANGAN", 125, "center"),
        ]
        for cid, txt, w, anc in headers_p:
            self.tree_preview.heading(cid, text=txt)
            self.tree_preview.column(cid, width=w, anchor=anc)

        self.tree_preview.tag_configure("Aman", background="#F0FDF4", foreground="#166534")
        self.tree_preview.tag_configure("Perhatian", background="#FFFBEB", foreground="#92400E")
        self.tree_preview.tag_configure("STUCK", background="#FEF2F2", foreground="#991B1B")
        self.tree_preview.tag_configure("Belum Scan Sampai", background="#FAF5FF", foreground="#6B21A8")

        sb_py = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.tree_preview.yview)
        sb_px = ttk.Scrollbar(tbl_wrap, orient="horizontal", command=self.tree_preview.xview)
        self.tree_preview.configure(yscrollcommand=sb_py.set, xscrollcommand=sb_px.set)
        self.tree_preview.grid(row=0, column=0, sticky="nsew")
        sb_py.grid(row=0, column=1, sticky="ns")
        sb_px.grid(row=1, column=0, sticky="ew")
        tbl_wrap.grid_rowconfigure(0, weight=1)
        tbl_wrap.grid_columnconfigure(0, weight=1)

    def _browse_stage2_files(self):
        fps = filedialog.askopenfilenames(
            title="Pilih File Excel Raw Monitor Delivery & Monitor Sampai",
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("Semua File", "*.*")],
        )
        if fps:
            self._add_stage2_files(list(fps))

    def _browse_stage2_folder(self):
        d = filedialog.askdirectory(title="Pilih Folder Berisi File Raw Excel")
        if d:
            self._add_stage2_files(expand_input_paths([d]))

    def _add_stage2_files(self, paths: List[str]):
        existing = {p.lower() for p in self.stage2_files}
        added = 0
        for fp in paths:
            if fp.lower() in existing:
                continue
            existing.add(fp.lower())
            self.stage2_files.append(fp)
            ftype = self._quick_detect_file(fp)
            label_type = {
                "delivery": "Monitor Delivery",
                "sampai": "Monitor Sampai",
            }.get(ftype, "Tidak Dikenali")
            self.tree_queue.insert("", "end", values=(os.path.basename(fp), label_type, fp))
            added += 1

        self._update_queue_label()
        self._set_status(f"Ditambahkan {added} file ke antrean Tahap 2 (total {len(self.stage2_files)} file).", 0)

    def _remove_selected_stage2(self):
        sel = self.tree_queue.selection()
        if not sel:
            return
        to_remove = set()
        for item in sel:
            vals = self.tree_queue.item(item, "values")
            if vals and len(vals) >= 3:
                to_remove.add(vals[2].lower())
            self.tree_queue.delete(item)
        self.stage2_files = [p for p in self.stage2_files if p.lower() not in to_remove]
        self._update_queue_label()

    def _clear_stage2_files(self):
        self.stage2_files.clear()
        for item in self.tree_queue.get_children():
            self.tree_queue.delete(item)
        self._update_queue_label()
        self._set_status("Daftar file antrean dikosongkan.", 0)

    def _update_queue_label(self):
        deliv_n = 0
        sampai_n = 0
        for item in self.tree_queue.get_children():
            t = self.tree_queue.item(item, "values")[1]
            if t == "Monitor Delivery":
                deliv_n += 1
            elif t == "Monitor Sampai":
                sampai_n += 1
        self.lbl_s2_quick.config(
            text=f"Antrean: {len(self.stage2_files)} file ({deliv_n} Delivery, {sampai_n} Sampai)"
        )

    def _run_stage2_async(self):
        if self._busy:
            return
        if not self.stage2_files:
            messagebox.showwarning(
                "Belum Ada File",
                "Tambahkan atau tarik (Drag & Drop) file Monitor Delivery dan Monitor Sampai terlebih dahulu.",
            )
            return

        self._busy = True
        self.btn_run_s2.config(state="disabled", text="Memproses...")
        files_copy = list(self.stage2_files)
        cfg_copy = dict(self.config_data)
        s1_copy = self.stage1_result
        ex_copy = self.existing_fix_data
        merge_existing = (self.var_s2_merge_mode.get() == "merge") and (ex_copy is not None)

        def worker():
            try:
                res = process_stage2_merge(
                    files_copy,
                    cfg_copy,
                    stage1_result=s1_copy,
                    progress_callback=lambda m, p: self.after(0, lambda msg=m, pct=p: self._set_status(msg, pct)),
                    existing_fix=ex_copy,
                    merge_with_existing=merge_existing,
                )
                self.after(0, lambda r=res: self._on_stage2_done(r))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_stage2_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_stage2_done(self, res: Stage2Result):
        self._busy = False
        self.btn_run_s2.config(state="normal", text="▶  Proses Gabung & Validasi")
        self.stage2_result = res
        self._refresh_stage2_status_batches()
        self._refresh_preview_table()
        self._refresh_dashboard_tab()
        if self.status_records_map:
            self._recompute_status_sort()

        s = res.summary
        self._set_status(
            f"Selesai! FIX DATA: {s['total_fix']} resi | STUCK: {s['stuck']} | "
            f"Belum Scan: {s['belum_scan']} | Duplikat dibersihkan: {s['delivery_dups_removed'] + s['sampai_dups_removed']}.",
            100,
        )
        ex_summary = ""
        if s.get("existing_source"):
            if s.get("merge_with_existing"):
                ex_summary = (
                    f"• Baris dari DATA FIKS lama dipertahankan: {_fmt_num(s.get('existing_rows_kept', 0))}\n"
                    f"• Baris baru ditambahkan: {_fmt_num(s.get('new_rows_added', 0))}\n"
                )
            else:
                ex_summary = (
                    f"• Mode Hanya Data Baru (dilewati karena sudah ada: {_fmt_num(s.get('overlap_with_existing', 0))})\n"
                )
        messagebox.showinfo(
            "Validasi Selesai",
            f"Data berhasil digabung & divalidasi!\n\n"
            f"• Total FIX DATA unik: {_fmt_num(s['total_fix'])} resi\n"
            f"{ex_summary}"
            f"• Total Scan Sampai unik: {_fmt_num(s['total_sampai'])} resi\n"
            f"• Aman (<= {s['safe_max']} hari): {_fmt_num(s['aman'])}\n"
            f"• Perhatian ({s['safe_max']+1}-{s['warn_max']} hari): {_fmt_num(s['perhatian'])}\n"
            f"• STUCK (>= {s['warn_max']+1} hari): {_fmt_num(s['stuck'])}\n"
            f"• Belum Scan Sampai: {_fmt_num(s['belum_scan'])}\n"
            f"• Duplikat raw dibersihkan: {_fmt_num(s['delivery_dups_removed'] + s['sampai_dups_removed'])}\n"
            f"• Total catatan Log Anomali: {_fmt_num(s['total_anomalies'])}\n\n"
            f"Cek Tab 4 untuk Ringkasan lengkap, klik '👁 Preview Langsung di Excel', atau 'Export Excel'.",
        )

    def _on_stage2_error(self, exc: Exception):
        self._busy = False
        self.btn_run_s2.config(state="normal", text="▶  Proses Gabung & Validasi")
        self._set_status("Terjadi kesalahan saat memproses data.", 0)
        messagebox.showerror("Error Proses Data", str(exc))

    def _refresh_stage2_status_batches(self):
        for w in self.s2_status_batch_btns.winfo_children():
            w.destroy()
        if not self.stage2_result or not self.stage2_result.fix_rows:
            tk.Label(
                self.s2_status_batch_btns,
                text="(Proses Tahap 2 untuk memunculkan tombol Copy Batch per 1.000)",
                bg="#F5F3FF",
                fg=TEXT_MUTED,
                font=("Segoe UI", 8, "italic"),
            ).pack(side="left")
            return
        b_size = int(self.config_data.get("batch_status_terupdate", 1000))
        wbs = [r["No. Waybill"] for r in self.stage2_result.fix_rows]
        batches = chunk_list(wbs, b_size)
        for i, batch in enumerate(batches):
            start_n = i * b_size + 1
            end_n = start_n + len(batch) - 1
            lbl_text = f"Copy Status Batch {i+1} ({start_n}-{end_n})"
            btn = self._make_button(
                self.s2_status_batch_btns, lbl_text, None, bg="#6D28D9", padx=10, pady=3, font_size=8
            )
            btn.config(command=lambda b=batch, b_btn=btn, idx=i + 1: self._copy_batch(b, b_btn, f"FIX Status Batch {idx}"))
            btn.pack(side="left", padx=3)

    def _refresh_preview_table(self):
        for item in self.tree_preview.get_children():
            self.tree_preview.delete(item)
        if not self.stage2_result:
            self.lbl_prev_count.config(text="0 baris")
            return

        st_filter = self.var_prev_status.get()
        q = self.var_prev_search.get().strip().lower()
        shown = 0
        for rec in self.stage2_result.fix_rows:
            ket = rec["KETERANGAN"]
            auto_st = rec.get("__auto_status__", ket)
            if st_filter != "Semua" and ket != st_filter and auto_st != st_filter:
                continue
            if q:
                hay = f"{rec['No. Waybill']} {rec['Sprinter Delivery']} {rec['Penerima']} {rec['Alasan Paket Bermasalah']} {ket}".lower()
                if q not in hay:
                    continue
            dt_b = rec["Waktu Paket Bermasalah"].strftime("%Y-%m-%d %H:%M") if rec["Waktu Paket Bermasalah"] else ""
            dt_s = rec["SCAN SAMPAI"].strftime("%Y-%m-%d %H:%M") if rec["SCAN SAMPAI"] else ""
            stuck_txt = str(rec["STUCK"]) if rec["STUCK"] is not None else "-"
            self.tree_preview.insert(
                "",
                "end",
                values=(
                    rec["No. Waybill"],
                    rec["Alasan Paket Bermasalah"],
                    rec["Sprinter Delivery"],
                    dt_b,
                    rec["Penerima"],
                    _fmt_num(rec["COD"]),
                    dt_s,
                    stuck_txt,
                    ket,
                ),
                tags=(auto_st,),
            )
            shown += 1

        self.lbl_prev_count.config(text=f"Menampilkan {_fmt_num(shown)} dari {_fmt_num(len(self.stage2_result.fix_rows))} baris")

    def _preview_stage2_excel(self):
        if not self.stage2_result or not self.stage2_result.fix_rows:
            messagebox.showwarning("Belum Ada Hasil", "Jalankan 'Proses Gabung & Validasi' terlebih dahulu.")
            return
        try:
            self._set_status("Menyiapkan preview langsung di Microsoft Excel...", 60)
            tmp_path = create_temp_preview_path("PREVIEW_FIX_DATA")
            export_stage2_excel(self.stage2_result, tmp_path, self.config_data)
            os.startfile(tmp_path)
            self._set_status(f"Preview Excel dibuka langsung: {os.path.basename(tmp_path)}", 100)
        except Exception as exc:
            self._set_status("Gagal membuka preview Excel.", 0)
            messagebox.showerror("Gagal Preview Excel", str(exc))

    def _export_stage2_excel(self):
        if not self.stage2_result or not self.stage2_result.fix_rows:
            messagebox.showwarning("Belum Ada Hasil", "Jalankan 'Proses Gabung & Validasi' terlebih dahulu.")
            return

        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        init_dir = self.config_data.get("last_export_dir") or os.path.expanduser("~")
        out_path = filedialog.asksaveasfilename(
            title="Simpan File Excel FIX DATA Multi-Sheet",
            initialdir=init_dir,
            initialfile=f"FIX_DATA_VALID_{stamp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            self._set_status("Menyusun file Excel multi-sheet (FIX DATA, SCAN SAMPAI, RINGKASAN, LOG ANOMALI)...", 60)
            export_stage2_excel(self.stage2_result, out_path, self.config_data)
            self.config_data["last_export_dir"] = os.path.dirname(out_path)
            save_config(self.config_data)
            self._set_status(f"Export berhasil: {out_path}", 100)
            if self.var_open_after.get():
                os.startfile(out_path)
            else:
                messagebox.showinfo("Export Berhasil", f"File Excel tersimpan di:\n{out_path}")
        except PermissionError:
            self._set_status("Gagal menyimpan: file sedang dibuka di Excel.", 0)
            messagebox.showerror(
                "File Sedang Dibuka",
                "Tidak bisa menimpa file karena sedang terbuka di Microsoft Excel.\n"
                "Tutup file tersebut atau simpan dengan nama baru.",
            )
        except Exception as exc:
            self._set_status("Gagal export Excel.", 0)
            messagebox.showerror("Gagal Export", str(exc))

    # =========================================================================
    # TAB 3 (NEW): PEMILAHAN STATUS TER-UPDATE (DP SCAN / STATION SCAN + FIX DATA)
    # =========================================================================
    def _build_tab_status(self):
        top = tk.Frame(self.tab_status, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        top.pack(fill="x", pady=(8, 8))

        # Row 1: Drop / File Picker for Status Ter-update + FIX DATA source
        drop_bar = tk.Frame(top, bg=BG_DROP, highlightbackground=BORDER_DROP, highlightthickness=1)
        drop_bar.pack(fill="x", padx=12, pady=(10, 8))

        ltxt = tk.Frame(drop_bar, bg=BG_DROP)
        ltxt.pack(side="left", padx=12, pady=8, fill="x", expand=True)
        tk.Label(
            ltxt,
            text="Tahap 3: Pemilahan Status Ter-update (Resi + Station Scan / DP Scan + Alasan & Keterangan FIX DATA)",
            bg=BG_DROP,
            fg=TEXT_DARK,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x")
        self.lbl_st_files = tk.Label(
            ltxt,
            text="Tarik & lepas file 'Pencarian Status Ter-update' ke sini (atau pilih file). Otomatis dicocokkan dengan FIX DATA.",
            bg=BG_DROP,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.lbl_st_files.pack(fill="x", pady=(2, 0))

        rbtns = tk.Frame(drop_bar, bg=BG_DROP)
        rbtns.pack(side="right", padx=12, pady=8)
        self._make_button(rbtns, "+ File Status Ter-update", self._browse_status_files, bg=PRIMARY, padx=11).pack(side="left", padx=3)
        self._make_button(rbtns, "📂 Pilih File FIX DATA", self._browse_status_fix_file, bg="#0284C7", padx=11).pack(side="left", padx=3)
        self._make_button(rbtns, "Bersihkan", self._clear_status_tab, bg="#64748B", padx=9).pack(side="left", padx=3)

        # Row 2: FIX DATA Source status strip
        src_bar = tk.Frame(top, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        src_bar.pack(fill="x", padx=12, pady=(0, 8))

        tk.Label(src_bar, text="Sumber FIX DATA:", bg="#F8FAFC", fg=TEXT_DARK, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(10, 6), pady=5)
        self.var_st_fix_mode = tk.StringVar(value="auto")
        for val, lbl in [
            ("auto", "Otomatis (Hasil Tahap 2 / DATA FIKS Aktif)"),
            ("custom", "File FIX DATA Khusus Tab 3"),
        ]:
            tk.Radiobutton(
                src_bar,
                text=lbl,
                variable=self.var_st_fix_mode,
                value=val,
                command=self._recompute_status_sort,
                bg="#F8FAFC",
                fg=TEXT_DARK,
                activebackground="#F8FAFC",
                font=("Segoe UI", 8),
            ).pack(side="left", padx=(0, 8))

        self.lbl_st_fix_src = tk.Label(
            src_bar,
            text="Belum ada sumber FIX DATA",
            bg="#F8FAFC",
            fg=PURPLE,
            font=("Segoe UI", 8, "bold"),
        )
        self.lbl_st_fix_src.pack(side="right", padx=10)

        # Row 3: Multi-Checklist Filter & Sort Bar
        fbar = tk.Frame(top, bg=BG_CARD)
        fbar.pack(fill="x", padx=12, pady=(0, 10))

        self.btn_flt_station = self._make_filter_btn(fbar, "Station Scan: Semua ▾", lambda: self._open_status_filter_popup("station"))
        self.btn_flt_station.pack(side="left", padx=(0, 6))

        self.btn_flt_jenis = self._make_filter_btn(fbar, "Jenis Scan: Semua ▾", lambda: self._open_status_filter_popup("jenis"))
        self.btn_flt_jenis.pack(side="left", padx=(0, 6))

        self.btn_flt_alasan = self._make_filter_btn(fbar, "Alasan Bermasalah: Semua ▾", lambda: self._open_status_filter_popup("alasan"))
        self.btn_flt_alasan.pack(side="left", padx=(0, 6))

        self.btn_flt_ket = self._make_filter_btn(fbar, "Keterangan FIX: Semua ▾", lambda: self._open_status_filter_popup("ket"))
        self.btn_flt_ket.pack(side="left", padx=(0, 8))

        tk.Label(fbar, text="Urut:", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 8)).pack(side="left", padx=(2, 3))
        self.var_st_sort = tk.StringVar(value="Station → Keterangan")
        cmb_sort = ttk.Combobox(
            fbar,
            textvariable=self.var_st_sort,
            values=[
                "Station → Keterangan",
                "Keterangan → Station",
                "Alasan → Station",
                "Waktu Scan Terbaru",
                "STUCK Terlama",
                "No. Waybill",
            ],
            width=20,
            state="readonly",
        )
        cmb_sort.pack(side="left", padx=(0, 6))
        cmb_sort.bind("<<ComboboxSelected>>", lambda _e: self._apply_status_filters())

        self.var_st_search = tk.StringVar(value="")
        ent_st_q = ttk.Entry(fbar, textvariable=self.var_st_search, width=18)
        ent_st_q.pack(side="left", padx=(0, 6))
        ent_st_q.bind("<KeyRelease>", lambda _e: self._apply_status_filters())

        self._make_button(fbar, "↺ Reset", self._reset_status_filters, bg="#64748B", padx=8, pady=4, font_size=8).pack(side="left")

        # Main Preview + KPI Card
        main_card = tk.Frame(self.tab_status, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        main_card.pack(fill="both", expand=True)

        # Mini KPI Strip
        st_kpi_bar = tk.Frame(main_card, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        st_kpi_bar.pack(fill="x", padx=12, pady=(10, 6))
        self.lbl_st_kpi = tk.Label(
            st_kpi_bar,
            text="Belum ada data. Drop atau pilih file 'Pencarian Status Ter-update' untuk memulai pemilahan.",
            bg="#F8FAFC",
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            padx=10,
            pady=6,
        )
        self.lbl_st_kpi.pack(fill="x")

        # Treeview
        tw = tk.Frame(main_card, bg=BG_CARD)
        tw.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        scols = ("wb", "station", "jenis", "waktu", "alasan", "sprinter", "stuck", "ket", "cocok")
        self.tree_status = ttk.Treeview(tw, columns=scols, show="headings")
        for cid, txt, w, anc in [
            ("wb", "No. Waybill", 130, "w"),
            ("station", "Station Scan (DP)", 135, "w"),
            ("jenis", "Jenis Scan", 155, "w"),
            ("waktu", "Waktu Scan", 135, "center"),
            ("alasan", "Alasan Paket Bermasalah", 215, "w"),
            ("sprinter", "Sprinter Delivery", 145, "w"),
            ("stuck", "STUCK", 55, "center"),
            ("ket", "Keterangan FIX DATA", 195, "w"),
            ("cocok", "Status Cocok", 115, "center"),
        ]:
            self.tree_status.heading(cid, text=txt)
            self.tree_status.column(cid, width=w, anchor=anc)

        self.tree_status.tag_configure("matched", background="#FFFFFF", foreground=TEXT_DARK)
        self.tree_status.tag_configure("unmatched", background="#FEF2F2", foreground="#991B1B")

        sb_sy = ttk.Scrollbar(tw, orient="vertical", command=self.tree_status.yview)
        sb_sx = ttk.Scrollbar(tw, orient="horizontal", command=self.tree_status.xview)
        self.tree_status.configure(yscrollcommand=sb_sy.set, xscrollcommand=sb_sx.set)
        self.tree_status.grid(row=0, column=0, sticky="nsew")
        sb_sy.grid(row=0, column=1, sticky="ns")
        sb_sx.grid(row=1, column=0, sticky="ew")
        tw.grid_rowconfigure(0, weight=1)
        tw.grid_columnconfigure(0, weight=1)

        # Bottom Action Bar (Mode Output + Preview Langsung di Excel + Export + Copy Resi)
        bot = tk.Frame(main_card, bg=BG_CARD)
        bot.pack(fill="x", padx=12, pady=(2, 12))

        tk.Label(bot, text="Format Excel:", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        self.var_st_export_mode = tk.StringVar(value="Pisah Sheet per Station Scan")
        ttk.Combobox(
            bot,
            textvariable=self.var_st_export_mode,
            values=[
                "1 Sheet (Sesuai Filter Aktif)",
                "Pisah Sheet per Station Scan",
                "Pisah Sheet per Keterangan FIX DATA",
            ],
            width=30,
            state="readonly",
        ).pack(side="left", padx=(0, 10))

        self._make_button(bot, "👁  Preview Langsung di Excel", self._preview_status_excel, bg="#7C3AED", padx=14, pady=8, font_size=9).pack(side="left", padx=(0, 8))
        self._make_button(bot, "💾  Export Excel (.xlsx)", self._export_status_excel, bg=SUCCESS, padx=14, pady=8, font_size=9).pack(side="left", padx=(0, 8))
        self._make_button(bot, "📋 Copy Resi Hasil Filter", self._copy_status_waybills, bg="#0284C7", padx=12, pady=8, font_size=9).pack(side="left")

    def _make_filter_btn(self, parent, text: str, command) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg="#FFFFFF",
            fg=TEXT_DARK,
            activebackground="#EFF6FF",
            activeforeground=TEXT_DARK,
            relief="solid",
            bd=1,
            cursor="hand2",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=4,
        )

    def _browse_status_files(self):
        fps = filedialog.askopenfilenames(
            title="Pilih File Excel 'Pencarian Status Ter-update'",
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("Semua File", "*.*")],
        )
        if fps:
            self._load_status_update_files(list(fps), append=False)

    def _load_status_update_files(self, paths: List[str], append: bool = False):
        try:
            if append:
                existing = {p.lower() for p in self.status_files_list}
                for p in paths:
                    if p.lower() not in existing:
                        self.status_files_list.append(p)
            else:
                self.status_files_list = list(paths)

            self._set_status(f"Membaca {len(self.status_files_list)} file Status Ter-update...", 40)
            loaded_meta, records = load_status_update_files(self.status_files_list, self.config_data)
            if not records:
                messagebox.showwarning(
                    "Format Tidak Cocok",
                    "Tidak ditemukan header 'No. Waybill' + 'Station Scan / Jenis Scan' pada file yang dipilih.",
                )
                return

            self.status_loaded_meta = loaded_meta
            self.status_records_map = records
            # Reset active filters when loading fresh status file
            self.status_filter_station = None
            self.status_filter_jenis = None
            self.status_filter_alasan = None
            self.status_filter_ket = None

            names_txt = ", ".join(f"{n} ({_fmt_num(c)})" for n, c in loaded_meta)
            self.lbl_st_files.config(text=f"File Status aktif ({_fmt_num(len(records))} resi unik): {names_txt}")
            self._recompute_status_sort()
            self._set_status(f"Pemilahan Status siap: {_fmt_num(len(records))} resi dimuat.", 100)
        except Exception as exc:
            self._set_status("Gagal membaca file Status Ter-update.", 0)
            messagebox.showerror("Error Membaca Status Ter-update", str(exc))

    def _browse_status_fix_file(self):
        fp = filedialog.askopenfilename(
            title="Pilih File Excel FIX DATA / DATA FIKS",
            filetypes=[("Excel / CSV", "*.xlsx *.csv"), ("Semua File", "*.*")],
        )
        if fp:
            self._load_status_fix_file(fp)

    def _load_status_fix_file(self, fp: str):
        chosen_sheet = None
        if fp.lower().endswith(".xlsx"):
            sheets = list_excel_sheets(fp)
            if len(sheets) > 1:
                chosen_sheet = self._prompt_single_sheet(fp, sheets)
                if chosen_sheet is None:
                    return
            elif sheets:
                chosen_sheet = sheets[0]
        try:
            self._set_status(f"Memuat FIX DATA untuk Pemilahan Status: {os.path.basename(fp)}...", 40)
            self.status_custom_fix_data = load_existing_fix_data(fp, self.config_data, sheet_name=chosen_sheet)
            self.var_st_fix_mode.set("custom")
            self._recompute_status_sort()
            self._set_status(
                f"FIX DATA dimuat untuk Pemilahan Status: {_fmt_num(len(self.status_custom_fix_data.waybills))} resi.",
                100,
            )
        except Exception as exc:
            messagebox.showerror("Gagal Memuat FIX DATA", str(exc))

    def _get_active_status_fix_map(self):
        mode = self.var_st_fix_mode.get()
        if mode == "custom" and self.status_custom_fix_data is not None:
            return self.status_custom_fix_data.records, self.status_custom_fix_data.source_label
        # Auto mode: prefer Tab 2 result, fallback to existing DATA FIKS loaded in Tab 1/2, fallback to custom
        if self.stage2_result and self.stage2_result.fix_rows:
            mp = {r["No. Waybill"]: r for r in self.stage2_result.fix_rows}
            return mp, f"Hasil Tahap 2 ({_fmt_num(len(mp))} resi)"
        if self.existing_fix_data and self.existing_fix_data.records:
            return self.existing_fix_data.records, f"{self.existing_fix_data.source_label} ({_fmt_num(len(self.existing_fix_data.records))} resi)"
        if self.status_custom_fix_data and self.status_custom_fix_data.records:
            return self.status_custom_fix_data.records, self.status_custom_fix_data.source_label
        return {}, "(Belum ada sumber FIX DATA — pilih file FIX DATA atau proses Tahap 2)"

    def _recompute_status_sort(self):
        fix_map, fix_lbl = self._get_active_status_fix_map()
        if hasattr(self, "lbl_st_fix_src"):
            self.lbl_st_fix_src.config(text=fix_lbl)
        if not self.status_records_map:
            return
        self.status_result = process_status_sorting(
            self.status_loaded_meta,
            self.status_records_map,
            fix_map,
            fix_lbl,
            self.config_data,
        )
        self._apply_status_filters()

    def _open_status_filter_popup(self, kind: str):
        if not self.status_result or not self.status_result.rows:
            messagebox.showinfo("Belum Ada Data", "Muat file 'Pencarian Status Ter-update' terlebih dahulu.")
            return

        cfg_map = {
            "station": ("Filter Station Scan (DP Scan)", self.status_result.station_counts, "status_filter_station"),
            "jenis": ("Filter Jenis Scan", self.status_result.jenis_scan_counts, "status_filter_jenis"),
            "alasan": ("Filter Alasan Paket Bermasalah", self.status_result.alasan_counts, "status_filter_alasan"),
            "ket": ("Filter Keterangan FIX DATA", self.status_result.keterangan_counts, "status_filter_ket"),
        }
        title, counts_dict, attr_name = cfg_map[kind]
        options = list(counts_dict.items())
        cur_sel = getattr(self, attr_name)

        pop = tk.Toplevel(self)
        pop.title(title)
        pop.configure(bg=BG_CARD)
        pop.resizable(False, False)
        pop.transient(self)
        pop.grab_set()

        list_h = min(280, max(100, len(options) * 28 + 12))
        pop.geometry(f"390x{list_h + 125}")

        tk.Label(pop, text=title, bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=14, pady=(12, 6))

        vars_map = {}
        qbar = tk.Frame(pop, bg=BG_CARD)
        qbar.pack(fill="x", padx=14, pady=(0, 6))
        self._make_button(qbar, "✓ Pilih Semua", lambda: [v.set(True) for v in vars_map.values()], bg="#E2E8F0", fg=TEXT_DARK, padx=8, pady=3, font_size=8).pack(side="left", padx=(0, 6))
        self._make_button(qbar, "✕ Kosongkan", lambda: [v.set(False) for v in vars_map.values()], bg="#E2E8F0", fg=TEXT_DARK, padx=8, pady=3, font_size=8).pack(side="left")

        outer = tk.Frame(pop, bg="#F8FAFC", highlightbackground=BORDER_CARD, highlightthickness=1)
        outer.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        cvs = tk.Canvas(outer, bg="#F8FAFC", highlightthickness=0, height=list_h)
        sb = ttk.Scrollbar(outer, orient="vertical", command=cvs.yview)
        inner = tk.Frame(cvs, bg="#F8FAFC")
        inner.bind("<Configure>", lambda _e: cvs.configure(scrollregion=cvs.bbox("all")))
        cvs.create_window((0, 0), window=inner, anchor="nw")
        cvs.configure(yscrollcommand=sb.set)
        cvs.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        for val, cnt in options:
            checked = True if cur_sel is None else (val in cur_sel)
            var = tk.BooleanVar(value=checked)
            vars_map[val] = var
            tk.Checkbutton(
                inner,
                text=f"{val}  ({_fmt_num(cnt)})",
                variable=var,
                bg="#F8FAFC",
                fg=TEXT_DARK,
                activebackground="#EFF6FF",
                font=("Segoe UI", 9),
                anchor="w",
                padx=8,
                pady=2,
            ).pack(fill="x", anchor="w")

        def apply():
            picked = {val for val, var in vars_map.items() if var.get()}
            if not picked:
                messagebox.showwarning("Kosong", "Pilih minimal 1 item filter.", parent=pop)
                return
            setattr(self, attr_name, None if len(picked) == len(vars_map) else picked)
            pop.destroy()
            self._apply_status_filters()

        fbar = tk.Frame(pop, bg=BG_CARD)
        fbar.pack(fill="x", padx=14, pady=(0, 12))
        self._make_button(fbar, "✓ Terapkan Filter", apply, bg=PRIMARY, padx=12, pady=6).pack(side="right")
        self._make_button(fbar, "Batal", pop.destroy, bg="#64748B", padx=12, pady=6).pack(side="right", padx=(0, 8))

    def _update_status_filter_buttons(self):
        def _lbl(base: str, sel: Optional[set]) -> str:
            if sel is None:
                return f"{base}: Semua ▾"
            if len(sel) == 1:
                v = next(iter(sel))
                v_short = v if len(v) <= 14 else v[:12] + "…"
                return f"{base}: {v_short} ▾"
            return f"{base} ({len(sel)} dipilih) ▾"

        self.btn_flt_station.config(
            text=_lbl("Station Scan", self.status_filter_station),
            bg="#DBEAFE" if self.status_filter_station is not None else "#FFFFFF",
        )
        self.btn_flt_jenis.config(
            text=_lbl("Jenis Scan", self.status_filter_jenis),
            bg="#DBEAFE" if self.status_filter_jenis is not None else "#FFFFFF",
        )
        self.btn_flt_alasan.config(
            text=_lbl("Alasan", self.status_filter_alasan),
            bg="#DBEAFE" if self.status_filter_alasan is not None else "#FFFFFF",
        )
        self.btn_flt_ket.config(
            text=_lbl("Keterangan FIX", self.status_filter_ket),
            bg="#DBEAFE" if self.status_filter_ket is not None else "#FFFFFF",
        )

    def _reset_status_filters(self):
        self.status_filter_station = None
        self.status_filter_jenis = None
        self.status_filter_alasan = None
        self.status_filter_ket = None
        self.var_st_search.set("")
        self.var_st_sort.set("Station → Keterangan")
        self._apply_status_filters()

    def _apply_status_filters(self):
        self._update_status_filter_buttons()
        for item in self.tree_status.get_children():
            self.tree_status.delete(item)
        if not self.status_result:
            self.status_filtered_rows = []
            return

        q = self.var_st_search.get().strip().lower()
        rows = []
        for r in self.status_result.rows:
            if self.status_filter_station is not None and r["Station Scan"] not in self.status_filter_station:
                continue
            if self.status_filter_jenis is not None and r["Jenis Scan"] not in self.status_filter_jenis:
                continue
            if self.status_filter_alasan is not None and r["Alasan Paket Bermasalah"] not in self.status_filter_alasan:
                continue
            if self.status_filter_ket is not None and r["Keterangan FIX DATA"] not in self.status_filter_ket:
                continue
            if q:
                hay = f"{r['No. Waybill']} {r['Station Scan']} {r['Jenis Scan']} {r['Alasan Paket Bermasalah']} {r['Sprinter Delivery']} {r['Keterangan FIX DATA']}".lower()
                if q not in hay:
                    continue
            rows.append(r)

        sort_mode = self.var_st_sort.get()
        if sort_mode == "Station → Keterangan":
            rows.sort(key=lambda r: (r["Station Scan"], r["Keterangan FIX DATA"], r["No. Waybill"]))
        elif sort_mode == "Keterangan → Station":
            rows.sort(key=lambda r: (r["Keterangan FIX DATA"], r["Station Scan"], r["No. Waybill"]))
        elif sort_mode == "Alasan → Station":
            rows.sort(key=lambda r: (r["Alasan Paket Bermasalah"], r["Station Scan"], r["No. Waybill"]))
        elif sort_mode == "Waktu Scan Terbaru":
            rows.sort(key=lambda r: (r["Waktu Scan"] or datetime.datetime.min), reverse=True)
        elif sort_mode == "STUCK Terlama":
            rows.sort(key=lambda r: (r["STUCK"] if r["STUCK"] is not None else -1), reverse=True)
        else:
            rows.sort(key=lambda r: r["No. Waybill"])

        self.status_filtered_rows = rows

        from collections import Counter
        st_sub = Counter(r["Station Scan"] for r in rows)
        top_st = " | ".join(f"{k}: {_fmt_num(v)}" for k, v in st_sub.most_common(4))
        matched_sub = sum(1 for r in rows if r["Status Cocok"] == "Cocok FIX DATA")
        self.lbl_st_kpi.config(
            text=f"Ditampilkan: {_fmt_num(len(rows))} / {_fmt_num(len(self.status_result.rows))} resi   •   "
            f"Cocok FIX DATA: {_fmt_num(matched_sub)}   •   {top_st}"
        )

        for r in rows:
            dt_txt = r["Waktu Scan"].strftime("%Y-%m-%d %H:%M") if r["Waktu Scan"] else ""
            stk_txt = str(r["STUCK"]) if r["STUCK"] is not None else "-"
            tag = "matched" if r["Status Cocok"] == "Cocok FIX DATA" else "unmatched"
            self.tree_status.insert(
                "",
                "end",
                values=(
                    r["No. Waybill"],
                    r["Station Scan"],
                    r["Jenis Scan"],
                    dt_txt,
                    r["Alasan Paket Bermasalah"],
                    r["Sprinter Delivery"],
                    stk_txt,
                    r["Keterangan FIX DATA"],
                    r["Status Cocok"],
                ),
                tags=(tag,),
            )

    def _get_status_export_mode_key(self) -> str:
        val = self.var_st_export_mode.get()
        if "Station Scan" in val:
            return "split_station"
        if "Keterangan" in val:
            return "split_keterangan"
        return "filtered_single"

    def _preview_status_excel(self):
        if not self.status_filtered_rows:
            messagebox.showwarning("Belum Ada Data", "Muat file Status Ter-update atau longgarkan filter terlebih dahulu.")
            return
        try:
            mode_key = self._get_status_export_mode_key()
            tmp_path = create_temp_preview_path("PREVIEW_PEMILAHAN_STATUS")
            src_info = f"FIX DATA: {self.status_result.fix_source_label}" if self.status_result else ""
            export_status_sort_excel(self.status_filtered_rows, tmp_path, split_mode=mode_key, source_info=src_info)
            os.startfile(tmp_path)
            self._set_status(f"Membuka preview Pemilahan Status langsung di Excel ({len(self.status_filtered_rows)} resi).", 100)
        except Exception as exc:
            messagebox.showerror("Gagal Preview Excel", str(exc))

    def _export_status_excel(self):
        if not self.status_filtered_rows:
            messagebox.showwarning("Belum Ada Data", "Muat file Status Ter-update atau longgarkan filter terlebih dahulu.")
            return
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        init_dir = self.config_data.get("last_export_dir") or os.path.expanduser("~")
        out_path = filedialog.asksaveasfilename(
            title="Simpan Excel Hasil Pemilahan Status Ter-update",
            initialdir=init_dir,
            initialfile=f"PEMILAHAN_STATUS_DP_{stamp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            mode_key = self._get_status_export_mode_key()
            src_info = f"FIX DATA: {self.status_result.fix_source_label}" if self.status_result else ""
            export_status_sort_excel(self.status_filtered_rows, out_path, split_mode=mode_key, source_info=src_info)
            self.config_data["last_export_dir"] = os.path.dirname(out_path)
            save_config(self.config_data)
            self._set_status(f"Hasil Pemilahan Status tersimpan: {out_path}", 100)
            if messagebox.askyesno("Berhasil Disimpan", f"File berhasil disimpan:\n{out_path}\n\nBuka file di Excel sekarang?"):
                os.startfile(out_path)
        except Exception as exc:
            messagebox.showerror("Gagal Export", str(exc))

    def _copy_status_waybills(self):
        if not self.status_filtered_rows:
            messagebox.showinfo("Kosong", "Tidak ada resi yang tampil untuk dicopy.")
            return
        wbs = [r["No. Waybill"] for r in self.status_filtered_rows]
        self.clipboard_clear()
        self.clipboard_append("\n".join(wbs))
        self.update()
        self._set_status(f"{_fmt_num(len(wbs))} resi hasil pemilahan disalin ke clipboard.", 100)

    def _clear_status_tab(self):
        self.status_files_list.clear()
        self.status_loaded_meta = []
        self.status_records_map = {}
        self.status_custom_fix_data = None
        self.status_result = None
        self.status_filtered_rows = []
        self.status_filter_station = None
        self.status_filter_jenis = None
        self.status_filter_alasan = None
        self.status_filter_ket = None
        self.lbl_st_files.config(
            text="Tarik & lepas file 'Pencarian Status Ter-update' ke sini (atau pilih file). Otomatis dicocokkan dengan FIX DATA."
        )
        self.lbl_st_kpi.config(text="Belum ada data. Drop atau pilih file 'Pencarian Status Ter-update' untuk memulai pemilahan.")
        self._update_status_filter_buttons()
        for item in self.tree_status.get_children():
            self.tree_status.delete(item)
        self._set_status("Tab Pemilahan Status dibersihkan.", 0)

    # =========================================================================
    # TAB 4: RINGKASAN & LOG ANOMALI
    # =========================================================================
    def _build_tab3(self):
        # KPI Cards Strip
        kpi_wrap = tk.Frame(self.tab3, bg=BG_APP)
        kpi_wrap.pack(fill="x", pady=(8, 8))

        self.d_kpi_fix = self._create_kpi_card(kpi_wrap, "Total FIX DATA", "0", "#0F172A")
        self.d_kpi_aman = self._create_kpi_card(kpi_wrap, "Aman", "0", SUCCESS)
        self.d_kpi_warn = self._create_kpi_card(kpi_wrap, "Perhatian", "0", WARNING)
        self.d_kpi_stuck = self._create_kpi_card(kpi_wrap, "STUCK", "0", DANGER)
        self.d_kpi_noscan = self._create_kpi_card(kpi_wrap, "Belum Scan Sampai", "0", PURPLE)
        self.d_kpi_cod = self._create_kpi_card(kpi_wrap, "Total COD (Rp)", "0", PRIMARY)

        # Action toolbar
        tb = tk.Frame(self.tab3, bg=BG_APP)
        tb.pack(fill="x", pady=(0, 6))
        self._make_button(tb, "👁 Preview Langsung di Excel", self._preview_stage2_excel, bg="#7C3AED", padx=12).pack(side="left", padx=(0, 8))
        self._make_button(tb, "📋 Copy Ringkasan Laporan", self._copy_summary_text, bg="#0284C7", padx=12).pack(side="left", padx=(0, 8))
        self._make_button(tb, "💾 Export Excel Multi-Sheet (.xlsx)", self._export_stage2_excel, bg=SUCCESS, padx=12).pack(side="left")
        self.lbl_dash_meta = tk.Label(tb, text="Belum ada data diproses.", bg=BG_APP, fg=TEXT_MUTED, font=("Segoe UI", 9))
        self.lbl_dash_meta.pack(side="right")

        # Sub-notebook for Reason, Sprinter, Anomaly Log
        sub_nb = ttk.Notebook(self.tab3)
        sub_nb.pack(fill="both", expand=True)

        tab_reason = tk.Frame(sub_nb, bg=BG_CARD)
        tab_sprinter = tk.Frame(sub_nb, bg=BG_CARD)
        tab_anom = tk.Frame(sub_nb, bg=BG_CARD)

        sub_nb.add(tab_reason, text="  Per Alasan Bermasalah  ")
        sub_nb.add(tab_sprinter, text="  Per Sprinter Delivery  ")
        sub_nb.add(tab_anom, text="  Log Anomali & Duplikat  ")

        # Reason Treeview
        self.tree_reason = ttk.Treeview(tab_reason, columns=("alasan", "jumlah", "persen", "cod"), show="headings")
        for c, t, w, a in [
            ("alasan", "Alasan Paket Bermasalah", 460, "w"),
            ("jumlah", "Jumlah Resi", 130, "e"),
            ("persen", "Persentase", 120, "e"),
            ("cod", "Total COD (Rp)", 180, "e"),
        ]:
            self.tree_reason.heading(c, text=t)
            self.tree_reason.column(c, width=w, anchor=a)
        sb_r = ttk.Scrollbar(tab_reason, orient="vertical", command=self.tree_reason.yview)
        self.tree_reason.configure(yscrollcommand=sb_r.set)
        self.tree_reason.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        sb_r.pack(side="right", fill="y", padx=(0, 8), pady=8)

        # Sprinter Treeview
        self.tree_sprinter = ttk.Treeview(tab_sprinter, columns=("sprinter", "jumlah", "stuck", "cod"), show="headings")
        for c, t, w, a in [
            ("sprinter", "Sprinter Delivery", 380, "w"),
            ("jumlah", "Total Bermasalah", 150, "e"),
            ("stuck", "Jumlah STUCK", 130, "e"),
            ("cod", "Total COD (Rp)", 180, "e"),
        ]:
            self.tree_sprinter.heading(c, text=t)
            self.tree_sprinter.column(c, width=w, anchor=a)
        sb_sp = ttk.Scrollbar(tab_sprinter, orient="vertical", command=self.tree_sprinter.yview)
        self.tree_sprinter.configure(yscrollcommand=sb_sp.set)
        self.tree_sprinter.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        sb_sp.pack(side="right", fill="y", padx=(0, 8), pady=8)

        # Anomaly Log with Category Filter
        anom_top = tk.Frame(tab_anom, bg=BG_CARD)
        anom_top.pack(fill="x", padx=10, pady=(8, 4))
        tk.Label(anom_top, text="Filter Kategori Anomali:", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        self.var_anom_cat = tk.StringVar(value="Semua")
        self.cmb_anom_cat = ttk.Combobox(anom_top, textvariable=self.var_anom_cat, width=32, state="readonly")
        self.cmb_anom_cat.pack(side="left")
        self.cmb_anom_cat.bind("<<ComboboxSelected>>", lambda _e: self._refresh_anomaly_table())
        self.lbl_anom_count = tk.Label(anom_top, text="0 catatan", bg=BG_CARD, fg=DANGER, font=("Segoe UI", 9, "bold"))
        self.lbl_anom_count.pack(side="right")

        anom_wrap = tk.Frame(tab_anom, bg=BG_CARD)
        anom_wrap.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.tree_anom = ttk.Treeview(anom_wrap, columns=("cat", "val", "src", "detail"), show="headings")
        for c, t, w, a in [
            ("cat", "Kategori Anomali", 210, "w"),
            ("val", "No. Waybill / Nilai", 170, "w"),
            ("src", "Sumber", 240, "w"),
            ("detail", "Detail Keterangan", 440, "w"),
        ]:
            self.tree_anom.heading(c, text=t)
            self.tree_anom.column(c, width=w, anchor=a)
        sb_a = ttk.Scrollbar(anom_wrap, orient="vertical", command=self.tree_anom.yview)
        self.tree_anom.configure(yscrollcommand=sb_a.set)
        self.tree_anom.pack(side="left", fill="both", expand=True)
        sb_a.pack(side="right", fill="y")

    def _refresh_dashboard_tab(self):
        if not self.stage2_result:
            return
        res = self.stage2_result
        s = res.summary
        self.d_kpi_fix.config(text=_fmt_num(s["total_fix"]))
        self.d_kpi_aman.config(text=_fmt_num(s["aman"]))
        self.d_kpi_warn.config(text=_fmt_num(s["perhatian"]))
        self.d_kpi_stuck.config(text=_fmt_num(s["stuck"]))
        self.d_kpi_noscan.config(text=_fmt_num(s["belum_scan"]))
        self.d_kpi_cod.config(text=_fmt_num(s["total_cod"]))

        self.lbl_dash_meta.config(
            text=f"Diproses: {res.processed_at.strftime('%Y-%m-%d %H:%M:%S')} | "
            f"{len(res.delivery_files)} file Delivery, {len(res.sampai_files)} file Sampai | "
            f"{s['total_sprinter']} Sprinter"
        )

        for item in self.tree_reason.get_children():
            self.tree_reason.delete(item)
        for r in res.reason_stats:
            self.tree_reason.insert(
                "",
                "end",
                values=(r["alasan"], _fmt_num(r["jumlah"]), f"{r['persen']:.1f}%", _fmt_num(r["cod"])),
            )

        for item in self.tree_sprinter.get_children():
            self.tree_sprinter.delete(item)
        for sp in res.sprinter_stats:
            self.tree_sprinter.insert(
                "",
                "end",
                values=(sp["sprinter"], _fmt_num(sp["jumlah"]), _fmt_num(sp["stuck"]), _fmt_num(sp["cod"])),
            )

        cats = sorted({a.category for a in res.anomalies})
        self.cmb_anom_cat["values"] = ["Semua"] + cats
        self.var_anom_cat.set("Semua")
        self._refresh_anomaly_table()

    def _refresh_anomaly_table(self):
        for item in self.tree_anom.get_children():
            self.tree_anom.delete(item)
        if not self.stage2_result:
            return
        cat = self.var_anom_cat.get()
        cnt = 0
        for a in self.stage2_result.anomalies:
            if cat != "Semua" and a.category != cat:
                continue
            self.tree_anom.insert("", "end", values=(a.category, a.value, a.source, a.detail))
            cnt += 1
        self.lbl_anom_count.config(text=f"{_fmt_num(cnt)} catatan")

    def _copy_summary_text(self):
        if not self.stage2_result:
            messagebox.showinfo("Belum Ada Data", "Jalankan proses Tahap 2 terlebih dahulu.")
            return
        res = self.stage2_result
        s = res.summary
        lines = [
            f"*RINGKASAN VALIDASI DATA DELIVERY ({res.processed_at.strftime('%d/%m/%Y %H:%M')})*",
            f"• Total FIX DATA: {_fmt_num(s['total_fix'])} resi",
            f"• Aman (<= {s['safe_max']} hr): {_fmt_num(s['aman'])}",
            f"• Perhatian ({s['safe_max']+1}-{s['warn_max']} hr): {_fmt_num(s['perhatian'])}",
            f"• STUCK (>= {s['warn_max']+1} hr): {_fmt_num(s['stuck'])}",
            f"• Belum Scan Sampai: {_fmt_num(s['belum_scan'])}",
            f"• Total COD: Rp {_fmt_num(s['total_cod'])}",
            "",
            "*Top Alasan Paket Bermasalah:*",
        ]
        for r in res.reason_stats[:5]:
            lines.append(f"- {r['alasan']}: {_fmt_num(r['jumlah'])} ({r['persen']:.1f}%)")
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self.update()
        self._set_status("Ringkasan laporan disalin ke clipboard (siap tempel ke WhatsApp).", 100)

    # =========================================================================
    # TAB 4: PENGATURAN
    # =========================================================================
    def _build_tab4(self):
        card = tk.Frame(self.tab4, bg=BG_CARD, highlightbackground=BORDER_CARD, highlightthickness=1)
        card.pack(fill="both", expand=True, pady=8)

        inner = tk.Frame(card, bg=BG_CARD)
        inner.pack(fill="both", expand=True, padx=24, pady=18)

        # Section 1: STUCK & KETERANGAN
        tk.Label(
            inner,
            text="1. Aturan Rumus STUCK (TODAY+1 dari Scan Sampai) & KETERANGAN",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

        tk.Label(inner, text="Batas Maksimal Hari 'Aman' (<=):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=1, column=0, sticky="w", pady=4)
        self.var_cfg_safe = tk.StringVar(value=str(self.config_data["stuck_safe_max"]))
        ttk.Entry(inner, textvariable=self.var_cfg_safe, width=10).grid(row=1, column=1, sticky="w", padx=10, pady=4)

        tk.Label(inner, text="Batas Maksimal Hari 'Perhatian' (di atas ini = STUCK):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=2, column=0, sticky="w", pady=4)
        self.var_cfg_warn = tk.StringVar(value=str(self.config_data["stuck_warn_max"]))
        ttk.Entry(inner, textvariable=self.var_cfg_warn, width=10).grid(row=2, column=1, sticky="w", padx=10, pady=4)

        self.lbl_formula_preview = tk.Label(
            inner,
            text="",
            bg="#F8FAFC",
            fg="#1E3A8A",
            font=("Consolas", 9),
            justify="left",
            anchor="w",
            padx=10,
            pady=8,
            relief="solid",
            bd=1,
        )
        self.lbl_formula_preview.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(6, 16))
        self._update_formula_preview()

        # Section 2: Batch Size
        tk.Label(
            inner,
            text="2. Ukuran Batch Penarikan Data",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(0, 8))

        tk.Label(inner, text="Batch Cek Status Ter-update (default 1000):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=5, column=0, sticky="w", pady=4)
        self.var_cfg_b1000 = tk.StringVar(value=str(self.config_data.get("batch_status_terupdate", 1000)))
        ttk.Entry(inner, textvariable=self.var_cfg_b1000, width=10).grid(row=5, column=1, sticky="w", padx=10, pady=4)

        tk.Label(inner, text="Batch Cek Scan Sampai (default 500):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=6, column=0, sticky="w", pady=4)
        self.var_cfg_b500 = tk.StringVar(value=str(self.config_data["batch_scan_sampai"]))
        ttk.Entry(inner, textvariable=self.var_cfg_b500, width=10).grid(row=6, column=1, sticky="w", padx=10, pady=4)

        tk.Label(inner, text="Batch Cek Monitoring Delivery (default 200):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=7, column=0, sticky="w", pady=4)
        self.var_cfg_b200 = tk.StringVar(value=str(self.config_data["batch_monitoring_delivery"]))
        ttk.Entry(inner, textvariable=self.var_cfg_b200, width=10).grid(row=7, column=1, sticky="w", padx=10, pady=4)

        # Section 3: Filter Cerdas Tahap 1
        tk.Label(
            inner,
            text="3. Filter Cerdas Salah Scan / Noise (Tahap 1)",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=8, column=0, columnspan=3, sticky="w", pady=(14, 8))

        self.var_cfg_filter = tk.BooleanVar(value=bool(self.config_data["enable_smart_filter"]))
        tk.Checkbutton(
            inner,
            text="Aktifkan Filter Cerdas (tolak URL, teks tanpa angka, kode '-', dan notasi ilmiah e+)",
            variable=self.var_cfg_filter,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
        ).grid(row=9, column=0, columnspan=3, sticky="w", pady=4)

        tk.Label(inner, text="Prefix Resi yang Diterima (pisah koma):", bg=BG_CARD, fg=TEXT_MUTED).grid(row=10, column=0, sticky="w", pady=4)
        self.var_cfg_prefixes = tk.StringVar(value=", ".join(self.config_data["allowed_prefixes"]))
        ttk.Entry(inner, textvariable=self.var_cfg_prefixes, width=32).grid(row=10, column=1, columnspan=2, sticky="w", padx=10, pady=4)

        self.var_cfg_num_ok = tk.BooleanVar(value=bool(self.config_data["allow_numeric_waybill"]))
        tk.Checkbutton(
            inner,
            text="Terima Resi Angka Murni (contoh: 1369689826)",
            variable=self.var_cfg_num_ok,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
        ).grid(row=11, column=0, columnspan=3, sticky="w", pady=4)

        num_range = tk.Frame(inner, bg=BG_CARD)
        num_range.grid(row=12, column=0, columnspan=3, sticky="w", pady=4)
        tk.Label(num_range, text="Panjang digit resi angka: Min", bg=BG_CARD, fg=TEXT_MUTED).pack(side="left")
        self.var_cfg_nmin = tk.StringVar(value=str(self.config_data["numeric_min_digits"]))
        ttk.Entry(num_range, textvariable=self.var_cfg_nmin, width=6).pack(side="left", padx=6)
        tk.Label(num_range, text="s.d. Max", bg=BG_CARD, fg=TEXT_MUTED).pack(side="left")
        self.var_cfg_nmax = tk.StringVar(value=str(self.config_data["numeric_max_digits"]))
        ttk.Entry(num_range, textvariable=self.var_cfg_nmax, width=6).pack(side="left", padx=6)
        tk.Label(num_range, text="digit", bg=BG_CARD, fg=TEXT_MUTED).pack(side="left")

        # Section 4: Auto Update GitHub
        tk.Label(
            inner,
            text=f"4. Update Otomatis GitHub (Versi Saat Ini: v{APP_VERSION})",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=13, column=0, columnspan=3, sticky="w", pady=(16, 6))

        self.var_cfg_auto_upd = tk.BooleanVar(value=bool(self.config_data.get("auto_update", True)))
        tk.Checkbutton(
            inner,
            text=f"Otomatis cek, download & timpa aplikasi terbaru dari GitHub ({GITHUB_OWNER}/{GITHUB_REPO}) saat dibuka",
            variable=self.var_cfg_auto_upd,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
        ).grid(row=14, column=0, columnspan=3, sticky="w", pady=4)

        # Save / Reset Buttons
        btn_cfg = tk.Frame(inner, bg=BG_CARD)
        btn_cfg.grid(row=15, column=0, columnspan=3, sticky="w", pady=(18, 0))
        self._make_button(btn_cfg, "💾 Simpan Pengaturan", self._save_settings, bg=SUCCESS, padx=16, pady=8).pack(side="left", padx=(0, 10))
        self._make_button(btn_cfg, "↺ Reset Default", self._reset_settings, bg="#64748B", padx=14, pady=8).pack(side="left", padx=(0, 10))
        self._make_button(btn_cfg, "↻ Cek Update Sekarang", lambda: self._check_updates_async(manual=True), bg=PRIMARY, padx=14, pady=8).pack(side="left")

        inner.grid_columnconfigure(2, weight=1)

    def _update_formula_preview(self):
        try:
            s_max = int(self.var_cfg_safe.get())
            w_max = int(self.var_cfg_warn.get())
        except Exception:
            s_max, w_max = 2, 4
        txt = (
            f"Rumus Excel Aktif pada FIX DATA:\n"
            f"  SCAN SAMPAI (G2) : =IFERROR(INDEX('SCAN SAMPAI'!$B:$B,MATCH(A2,'SCAN SAMPAI'!$A:$A,0)),\"\")\n"
            f"  STUCK       (H2) : =IF(G2=\"\",\"\",(TODAY()+1)-INT(G2))\n"
            f"  KETERANGAN  (I2) : =IF(G2=\"\",\"Belum Scan Sampai\",IF(H2<={s_max},\"Aman\",IF(H2<={w_max},\"Perhatian\",\"STUCK\")))"
        )
        self.lbl_formula_preview.config(text=txt)

    def _save_settings(self):
        try:
            safe_max = int(self.var_cfg_safe.get().strip())
            warn_max = int(self.var_cfg_warn.get().strip())
            b1000 = int(self.var_cfg_b1000.get().strip())
            b500 = int(self.var_cfg_b500.get().strip())
            b200 = int(self.var_cfg_b200.get().strip())
            nmin = int(self.var_cfg_nmin.get().strip())
            nmax = int(self.var_cfg_nmax.get().strip())
            if safe_max < 0 or warn_max < safe_max:
                raise ValueError("Batas hari 'Perhatian' harus >= batas hari 'Aman'.")
            if b1000 < 1 or b500 < 1 or b200 < 1:
                raise ValueError("Ukuran batch minimal 1.")
            if nmin < 1 or nmax < nmin:
                raise ValueError("Rentang digit resi angka tidak valid.")
        except Exception as exc:
            messagebox.showerror("Input Tidak Valid", str(exc))
            return

        prefixes = [p.strip().upper() for p in self.var_cfg_prefixes.get().split(",") if p.strip()]
        self.config_data.update(
            {
                "stuck_safe_max": safe_max,
                "stuck_warn_max": warn_max,
                "batch_status_terupdate": b1000,
                "batch_scan_sampai": b500,
                "batch_monitoring_delivery": b200,
                "enable_smart_filter": bool(self.var_cfg_filter.get()),
                "allowed_prefixes": prefixes,
                "allow_numeric_waybill": bool(self.var_cfg_num_ok.get()),
                "numeric_min_digits": nmin,
                "numeric_max_digits": nmax,
                "auto_update": bool(self.var_cfg_auto_upd.get()),
            }
        )
        save_config(self.config_data)
        self._update_formula_preview()
        self._refresh_stage2_status_batches()
        self._set_status("Pengaturan tersimpan.", 100)
        messagebox.showinfo("Tersimpan", "Pengaturan berhasil disimpan dan langsung berlaku untuk proses berikutnya.")

    def _reset_settings(self):
        self.config_data = dict(DEFAULT_CONFIG)
        save_config(self.config_data)
        self.var_cfg_safe.set(str(self.config_data["stuck_safe_max"]))
        self.var_cfg_warn.set(str(self.config_data["stuck_warn_max"]))
        self.var_cfg_b1000.set(str(self.config_data["batch_status_terupdate"]))
        self.var_cfg_b500.set(str(self.config_data["batch_scan_sampai"]))
        self.var_cfg_b200.set(str(self.config_data["batch_monitoring_delivery"]))
        self.var_cfg_filter.set(bool(self.config_data["enable_smart_filter"]))
        self.var_cfg_prefixes.set(", ".join(self.config_data["allowed_prefixes"]))
        self.var_cfg_num_ok.set(bool(self.config_data["allow_numeric_waybill"]))
        self.var_cfg_nmin.set(str(self.config_data["numeric_min_digits"]))
        self.var_cfg_nmax.set(str(self.config_data["numeric_max_digits"]))
        self.var_cfg_auto_upd.set(bool(self.config_data.get("auto_update", True)))
        self._update_formula_preview()
        self._refresh_stage2_status_batches()
        self._set_status("Pengaturan dikembalikan ke default.", 100)

    # =========================================================================
    # GITHUB AUTO-UPDATER
    # =========================================================================
    def _check_updates_async(self, manual: bool = False):
        if self._updating:
            return
        self._updating = True
        try:
            self.lbl_update_status.config(text="  Mengecek update...  ", bg="#1E293B", fg="#FDE68A")
            if manual:
                self.btn_check_update.config(state="disabled")
                self._set_status("Mengecek versi terbaru di GitHub...", 20)
        except Exception:
            pass

        def worker():
            info = check_for_updates(APP_VERSION)
            self.after(0, lambda i=info, m=manual: self._on_update_checked(i, m))

        threading.Thread(target=worker, daemon=True).start()

    def _on_update_checked(self, info: UpdateInfo, manual: bool):
        try:
            self.btn_check_update.config(state="normal")
        except Exception:
            pass

        if info.error:
            self._updating = False
            self.lbl_update_status.config(text=f"  v{APP_VERSION} • Offline  ", bg="#1E293B", fg="#94A3B8")
            if manual:
                self._set_status("Gagal mengecek update GitHub.", 0)
                messagebox.showwarning(
                    "Gagal Cek Update",
                    f"Tidak dapat memeriksa pembaruan dari GitHub.\n\nDetail: {info.error}",
                )
            return

        if not info.has_update:
            self._updating = False
            self.lbl_update_status.config(text=f"  v{APP_VERSION} • Terbaru ✓  ", bg="#065F46", fg="#D1FAE5")
            if manual:
                self._set_status(f"{APP_NAME} v{APP_VERSION} sudah versi terbaru.", 100)
                messagebox.showinfo(
                    "Sudah Versi Terbaru",
                    f"{APP_NAME} v{APP_VERSION} sudah menggunakan versi paling baru di GitHub.",
                )
            return

        # Newer version found!
        self.lbl_update_status.config(
            text=f"  Update v{info.latest_version} tersedia!  ",
            bg="#B45309",
            fg="#FEF3C7",
        )
        if not is_running_as_exe():
            self._updating = False
            self._set_status(f"Versi baru v{info.latest_version} tersedia di GitHub (mode source .py).", 100)
            if manual:
                messagebox.showinfo(
                    "Update Tersedia (Mode Source)",
                    f"Versi baru v{info.latest_version} tersedia di GitHub (saat ini v{info.current_version}).\n\n"
                    f"Catatan: {info.notes or '-'}\n\n"
                    "Karena aplikasi dijalankan dari source (.py), lakukan 'git pull' atau jalankan versi .exe untuk auto-replace otomatis.",
                )
            return

        # Running as standalone EXE -> Auto-download & self-replace!
        self._start_auto_download_update(info)

    def _start_auto_download_update(self, info: UpdateInfo):
        dlg = tk.Toplevel(self)
        dlg.title(f"Memperbarui {APP_NAME}")
        dlg.geometry("460x190")
        dlg.resizable(False, False)
        dlg.configure(bg=BG_CARD)
        dlg.transient(self)
        dlg.grab_set()
        dlg.protocol("WM_DELETE_WINDOW", lambda: None)

        tk.Label(
            dlg,
            text=f"Update Otomatis: v{info.current_version}  →  v{info.latest_version}",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", padx=18, pady=(16, 4))

        notes_txt = info.notes if info.notes else "Mengunduh versi terbaru dari GitHub..."
        tk.Label(
            dlg,
            text=notes_txt,
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            wraplength=420,
            justify="left",
        ).pack(anchor="w", padx=18, pady=(0, 10))

        pb = ttk.Progressbar(dlg, mode="determinate", length=420)
        pb.pack(padx=18, pady=(0, 6))

        lbl_prog = tk.Label(
            dlg,
            text="Menghubungkan ke GitHub...",
            bg=BG_CARD,
            fg=PRIMARY,
            font=("Segoe UI", 9, "bold"),
        )
        lbl_prog.pack(anchor="w", padx=18)

        def on_progress(done: int, total: int):
            def ui_upd():
                if not dlg.winfo_exists():
                    return
                if total > 0:
                    pct = (done / total) * 100.0
                    pb["value"] = pct
                    lbl_prog.config(
                        text=f"Mengunduh: {done / 1048576:.2f} MB / {total / 1048576:.2f} MB ({pct:.0f}%)"
                    )
                else:
                    lbl_prog.config(text=f"Mengunduh: {done / 1048576:.2f} MB...")
            self.after(0, ui_upd)

        def dl_worker():
            try:
                new_path = download_update_exe(
                    info.download_url,
                    expected_sha256=info.sha256,
                    progress_callback=on_progress,
                )
                self.after(0, lambda p=new_path: self._apply_downloaded_update(dlg, lbl_prog, p, info.latest_version))
            except Exception as exc:
                self._log_error("Auto-Update Download Error", traceback.format_exc())
                self.after(0, lambda e=exc: self._on_update_failed(dlg, e))

        threading.Thread(target=dl_worker, daemon=True).start()

    def _apply_downloaded_update(self, dlg: tk.Toplevel, lbl_prog: tk.Label, new_path: str, latest_ver: str):
        try:
            if dlg.winfo_exists():
                lbl_prog.config(
                    text=f"Verifikasi selesai! Memasang v{latest_ver} & memulai ulang...",
                    fg=SUCCESS,
                )
                dlg.update_idletasks()
            launch_self_replace_and_restart(new_path)
            self.after(450, self._exit_for_update)
        except Exception as exc:
            self._on_update_failed(dlg, exc)

    def _exit_for_update(self):
        try:
            self.destroy()
        except Exception:
            pass
        os._exit(0)

    def _on_update_failed(self, dlg: tk.Toplevel, exc: Exception):
        self._updating = False
        try:
            if dlg.winfo_exists():
                dlg.destroy()
        except Exception:
            pass
        self.lbl_update_status.config(text=f"  v{APP_VERSION} • Update Gagal  ", bg="#991B1B", fg="#FEE2E2")
        self._set_status("Gagal mengunduh update otomatis.", 0)
        messagebox.showerror(
            "Update Gagal",
            f"Gagal mengunduh atau memasang update terbaru:\n\n{exc}\n\nAplikasi tetap dapat digunakan seperti biasa.",
        )


def run_app():
    app = JnTAutoDataApp()
    app.mainloop()
