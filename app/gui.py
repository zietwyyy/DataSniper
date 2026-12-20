# -*- coding: utf-8 -*-
"""
DataSniper GUI - Giao diện đồ họa hiện đại, dễ sử dụng dành cho Sale.
Tính năng:
- Chọn Tỉnh/Thành phố & Quận/Huyện (1 hoặc nhiều quận cùng lúc)
- Chống trùng SĐT xuyên ngày (chỉ xuất khách mới) + tự động gộp master_leads.xlsx
- Theo dõi trực tiếp, tự lưu tạm sau mỗi từ khóa, tạm dừng giải Captcha
"""

from __future__ import annotations

import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional, Set

import customtkinter as ctk

from fb_scraper import MAX_PAGES, scrape_facebook_via_google
from gmaps_scraper import MAX_RESULTS, scrape_google_maps
from updater import check_for_update, download_and_apply_update, get_local_version, restart_app
from locations import (
    ALL_PROVINCE_LABEL,
    NO_LOCATION_LABEL,
    build_search_queries,
    get_districts_for_province,
    get_province_choices,
)
from utils import (
    DEFAULT_KEYWORDS_FILE,
    OUTPUT_DIR,
    clean_and_dedupe_leads,
    clear_imported_phones,
    export_leads,
    find_latest_excel,
    find_master_excel,
    import_customer_files,
    load_existing_phones,
    load_imported_phones,
    make_session_stem,
    merge_into_master,
    open_path_in_os,
    save_keywords,
)

# Bảng màu hiện đại (Slate Dark + Electric Blue + Emerald)
BG_APP = "#0B1120"
BG_SIDEBAR = "#111827"
BG_CARD = "#1E293B"
BG_INPUT = "#0F172A"
BORDER_COLOR = "#334155"
PRIMARY = "#3B82F6"
PRIMARY_HOVER = "#2563EB"
SUCCESS = "#10B981"
SUCCESS_HOVER = "#059669"
WARNING = "#F59E0B"
WARNING_HOVER = "#D97706"
DANGER = "#EF4444"
DANGER_HOVER = "#DC2626"
TEXT_MAIN = "#F8FAFC"
TEXT_MUTED = "#94A3B8"


class MultiDistrictDialog(ctk.CTkToplevel):
    """Cửa sổ popup cho phép tích chọn nhiều quận/huyện cùng lúc."""

    def __init__(self, parent: ctk.CTk, province: str, districts: List[str], preselected: List[str]) -> None:
        super().__init__(parent)
        self.title(f"Chọn quận / huyện — {province}")
        self.geometry("460x520")
        self.configure(fg_color=BG_APP)
        self.transient(parent)
        self.grab_set()

        self.result: Optional[List[str]] = None
        self.check_vars: dict[str, tk.BooleanVar] = {}
        pre_set = set(preselected)

        ctk.CTkLabel(
            self,
            text=f"Chọn khu vực cần cào tại {province}",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color=TEXT_MAIN,
        ).pack(anchor="w", padx=20, pady=(18, 4))

        ctk.CTkLabel(
            self,
            text="Không chọn mục nào = cào chung toàn tỉnh / thành phố.",
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=20, pady=(0, 10))

        # Thanh nút chọn nhanh
        top_btns = ctk.CTkFrame(self, fg_color="transparent")
        top_btns.pack(fill="x", padx=20, pady=(0, 8))
        ctk.CTkButton(
            top_btns,
            text="Chọn tất cả",
            height=28,
            width=105,
            fg_color=BG_CARD,
            hover_color="#334155",
            command=self._select_all,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            top_btns,
            text="Bỏ chọn hết",
            height=28,
            width=105,
            fg_color=BG_CARD,
            hover_color="#334155",
            command=self._clear_all,
        ).pack(side="left")

        scroll = ctk.CTkScrollableFrame(self, fg_color=BG_CARD, corner_radius=10, border_width=1, border_color=BORDER_COLOR)
        scroll.pack(fill="both", expand=True, padx=20, pady=(0, 14))

        for dist in districts:
            var = tk.BooleanVar(value=dist in pre_set)
            self.check_vars[dist] = var
            cb = ctk.CTkCheckBox(
                scroll,
                text=dist,
                variable=var,
                font=ctk.CTkFont(size=13),
                text_color=TEXT_MAIN,
                fg_color=PRIMARY,
                hover_color=PRIMARY_HOVER,
            )
            cb.pack(anchor="w", padx=12, pady=5)

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=20, pady=(0, 16))
        ctk.CTkButton(
            bottom,
            text="Hủy",
            height=36,
            width=90,
            fg_color=BG_CARD,
            hover_color="#334155",
            command=self.destroy,
        ).pack(side="right")
        ctk.CTkButton(
            bottom,
            text="✓  Áp dụng",
            height=36,
            width=130,
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._apply,
        ).pack(side="right", padx=(0, 10))

    def _select_all(self) -> None:
        for v in self.check_vars.values():
            v.set(True)

    def _clear_all(self) -> None:
        for v in self.check_vars.values():
            v.set(False)

    def _apply(self) -> None:
        self.result = [name for name, var in self.check_vars.items() if var.get()]
        self.destroy()


class DataSniperGUI(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("DataSniper • Công cụ tìm khách hàng tiềm năng (Google Maps & Facebook)")
        self.geometry("1260x760")
        self.minsize(1060, 680)
        self.configure(fg_color=BG_APP)

        # Gắn icon STRONG DATA cho cửa sổ & thanh Taskbar nếu có icon.ico
        try:
            ico_file = DEFAULT_KEYWORDS_FILE.parent / "icon.ico"
            if ico_file.exists():
                self.iconbitmap(str(ico_file))
        except Exception:
            pass

        # Trạng thái nền
        self.ui_queue: queue.Queue = queue.Queue()
        self.stop_event = threading.Event()
        self.captcha_resume_event = threading.Event()
        self.worker_thread: Optional[threading.Thread] = None
        self.raw_leads: List[dict] = []
        self.existing_phones_cache: Set[str] = set()
        self.active_skip_phones: Set[str] = set()
        self.latest_xlsx = None
        self.session_stem: Optional[str] = None
        self.is_running = False

        # Biến cấu hình (mặc định Google Maps - ổn định và chính xác nhất)
        self.source_var = tk.StringVar(value="gmaps")
        self.max_results_var = tk.IntVar(value=MAX_RESULTS)
        self.max_pages_var = tk.IntVar(value=MAX_PAGES)
        self.show_browser_var = tk.BooleanVar(value=True)
        self.enrich_fb_var = tk.BooleanVar(value=True)
        self.filter_province_var = tk.BooleanVar(value=True)
        self.skip_existing_var = tk.BooleanVar(value=True)
        self.update_master_var = tk.BooleanVar(value=True)

        # Biến chọn địa điểm
        self.province_var = tk.StringVar(value=NO_LOCATION_LABEL)
        self.district_var = tk.StringVar(value=ALL_PROVINCE_LABEL)
        self.selected_districts: List[str] = []

        self._build_layout()
        self._load_keywords_to_editor()
        self._refresh_existing_phone_count()
        self._configure_treeview_style()
        self._update_query_preview()

        self.after(120, self._poll_ui_queue)
        self.after(1800, lambda: self._start_update_check(manual=False))
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------- GIAO DIỆN -------------------------
    def _build_layout(self) -> None:
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_area()

    def _build_sidebar(self) -> None:
        sidebar = ctk.CTkScrollableFrame(
            self,
            width=285,
            corner_radius=0,
            fg_color=BG_SIDEBAR,
            scrollbar_button_color="#334155",
            scrollbar_button_hover_color="#475569",
        )
        sidebar.grid(row=0, column=0, sticky="nsew")

        # Logo & Brand (gọn gàng để vừa khít mọi màn hình laptop)
        brand_frame = ctk.CTkFrame(sidebar, fg_color="transparent")
        brand_frame.pack(fill="x", padx=18, pady=(12, 8))

        title_row = ctk.CTkFrame(brand_frame, fg_color="transparent")
        title_row.pack(fill="x")
        ctk.CTkLabel(
            title_row,
            text="🎯 DataSniper",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=TEXT_MAIN,
        ).pack(side="left")
        ctk.CTkLabel(
            title_row,
            text=f" v{get_local_version()} ",
            font=ctk.CTkFont(size=10, weight="bold"),
            fg_color="#1E293B",
            text_color="#38BDF8",
            corner_radius=6,
            height=20,
        ).pack(side="right", pady=(4, 0))
        ctk.CTkLabel(
            brand_frame,
            text="Cào Sale Leads sạch → Excel tự động",
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
        ).pack(anchor="w")

        self._divider(sidebar)

        # Nguồn dữ liệu
        ctk.CTkLabel(
            sidebar,
            text="NGUỒN DỮ LIỆU",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=20, pady=(6, 4))

        source_card = ctk.CTkFrame(sidebar, fg_color=BG_CARD, corner_radius=10, border_width=1, border_color=BORDER_COLOR)
        source_card.pack(fill="x", padx=16)

        sources = [
            ("Google Maps (Khuyên dùng)", "gmaps"),
            ("Facebook (qua Google)", "fb"),
            ("Cả hai nguồn", "all"),
        ]
        for idx, (label, val) in enumerate(sources):
            ctk.CTkRadioButton(
                source_card,
                text=label,
                variable=self.source_var,
                value=val,
                font=ctk.CTkFont(size=12),
                text_color=TEXT_MAIN,
                fg_color=PRIMARY,
                hover_color=PRIMARY_HOVER,
            ).pack(anchor="w", padx=12, pady=(8 if idx == 0 else 4, 8 if idx == len(sources) - 1 else 4))

        # Chống trùng xuyên ngày
        ctk.CTkLabel(
            sidebar,
            text="CHỐNG TRÙNG XUYÊN NGÀY",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=20, pady=(9, 4))

        dedupe_card = ctk.CTkFrame(sidebar, fg_color=BG_CARD, corner_radius=10, border_width=1, border_color=BORDER_COLOR)
        dedupe_card.pack(fill="x", padx=16)

        ctk.CTkSwitch(
            dedupe_card,
            text="Chỉ lấy SĐT mới (bỏ cũ)",
            variable=self.skip_existing_var,
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MAIN,
            progress_color=SUCCESS,
        ).pack(anchor="w", padx=12, pady=(8, 4))

        ctk.CTkSwitch(
            dedupe_card,
            text="Gộp vào file tổng (CRM)",
            variable=self.update_master_var,
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MAIN,
            progress_color=PRIMARY,
        ).pack(anchor="w", padx=12, pady=(2, 4))

        self.existing_lbl = ctk.CTkLabel(
            dedupe_card,
            text="Đã ghi nhớ: 0 SĐT cũ",
            font=ctk.CTkFont(size=11),
            text_color=SUCCESS,
            justify="left",
        )
        self.existing_lbl.pack(anchor="w", padx=12, pady=(0, 4))

        imp_row = ctk.CTkFrame(dedupe_card, fg_color="transparent")
        imp_row.pack(fill="x", padx=10, pady=(0, 8))

        ctk.CTkButton(
            imp_row,
            text="📥 Nạp file Excel/CSV cũ",
            height=28,
            corner_radius=8,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=TEXT_MAIN,
            command=self._import_old_customer_files,
        ).pack(side="left", fill="x", expand=True, padx=(0, 5))

        ctk.CTkButton(
            imp_row,
            text="Xóa",
            height=28,
            width=44,
            corner_radius=8,
            fg_color=BG_INPUT,
            hover_color="#7F1D1D",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
            command=self._clear_imported_blacklist,
        ).pack(side="right")

        # Cấu hình thu thập
        ctk.CTkLabel(
            sidebar,
            text="CẤU HÌNH THU THẬP",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=20, pady=(9, 4))

        cfg_card = ctk.CTkFrame(sidebar, fg_color=BG_CARD, corner_radius=10, border_width=1, border_color=BORDER_COLOR)
        cfg_card.pack(fill="x", padx=16)

        row1 = ctk.CTkFrame(cfg_card, fg_color="transparent")
        row1.pack(fill="x", padx=12, pady=(8, 1))
        ctk.CTkLabel(row1, text="Google Maps / từ khóa:", font=ctk.CTkFont(size=11), text_color=TEXT_MAIN).pack(side="left")
        self.gmaps_val_lbl = ctk.CTkLabel(
            row1, text=f"{MAX_RESULTS} quán", font=ctk.CTkFont(size=11, weight="bold"), text_color=SUCCESS
        )
        self.gmaps_val_lbl.pack(side="right")

        ctk.CTkSlider(
            cfg_card,
            from_=10,
            to=120,
            number_of_steps=22,
            height=16,
            variable=self.max_results_var,
            command=lambda v: self.gmaps_val_lbl.configure(text=f"{int(round(v))} quán"),
            progress_color=PRIMARY,
            button_color=TEXT_MAIN,
        ).pack(fill="x", padx=12, pady=(1, 5))

        row2 = ctk.CTkFrame(cfg_card, fg_color="transparent")
        row2.pack(fill="x", padx=12, pady=(1, 1))
        ctk.CTkLabel(row2, text="Facebook (trang Google):", font=ctk.CTkFont(size=11), text_color=TEXT_MAIN).pack(side="left")
        self.fb_val_lbl = ctk.CTkLabel(
            row2, text=f"{MAX_PAGES} trang", font=ctk.CTkFont(size=11, weight="bold"), text_color="#60A5FA"
        )
        self.fb_val_lbl.pack(side="right")

        ctk.CTkSlider(
            cfg_card,
            from_=1,
            to=10,
            number_of_steps=9,
            height=16,
            variable=self.max_pages_var,
            command=lambda v: self.fb_val_lbl.configure(text=f"{int(round(v))} trang"),
            progress_color=PRIMARY,
            button_color=TEXT_MAIN,
        ).pack(fill="x", padx=12, pady=(1, 6))

        ctk.CTkSwitch(
            cfg_card,
            text="Hiện trình duyệt theo dõi",
            variable=self.show_browser_var,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MAIN,
            progress_color=SUCCESS,
        ).pack(anchor="w", padx=12, pady=(0, 4))

        ctk.CTkSwitch(
            cfg_card,
            text="Lọc đúng khu vực đã chọn",
            variable=self.filter_province_var,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MAIN,
            progress_color=SUCCESS,
        ).pack(anchor="w", padx=12, pady=(0, 4))

        ctk.CTkSwitch(
            cfg_card,
            text="Mở Fanpage lấy ĐC & link gốc",
            variable=self.enrich_fb_var,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MAIN,
            progress_color=PRIMARY,
        ).pack(anchor="w", padx=12, pady=(0, 9))

        # Nút thao tác nhanh ở đáy sidebar (nằm trong ScrollableFrame nên không bao giờ bị cắt mất)
        bottom = ctk.CTkFrame(sidebar, fg_color="transparent")
        bottom.pack(fill="x", padx=16, pady=(12, 14))

        ctk.CTkButton(
            bottom,
            text="📂 Mở thư mục output/",
            height=30,
            corner_radius=8,
            fg_color=BG_CARD,
            hover_color="#293548",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MAIN,
            command=self._open_output_dir,
        ).pack(fill="x", pady=(0, 5))

        ctk.CTkButton(
            bottom,
            text="🗂️ Mở file tổng (CRM)",
            height=30,
            corner_radius=8,
            fg_color="#1D4ED8",
            hover_color="#1E40AF",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#FFFFFF",
            command=self._open_master_excel,
        ).pack(fill="x", pady=(0, 5))

        ctk.CTkButton(
            bottom,
            text="📊 Mở file Excel mới nhất",
            height=30,
            corner_radius=8,
            fg_color=SUCCESS,
            hover_color=SUCCESS_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#FFFFFF",
            command=self._open_latest_excel,
        ).pack(fill="x", pady=(0, 5))

        self.update_btn = ctk.CTkButton(
            bottom,
            text="🔄 Kiểm tra cập nhật",
            height=26,
            corner_radius=8,
            fg_color="transparent",
            hover_color="#1E293B",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
            command=lambda: self._start_update_check(manual=True),
        )
        self.update_btn.pack(fill="x")

    def _build_main_area(self) -> None:
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, sticky="nsew", padx=22, pady=16)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(4, weight=1)

        # 1. Header bar
        header = ctk.CTkFrame(main, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="Bảng điều khiển thu thập khách hàng",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color=TEXT_MAIN,
        ).grid(row=0, column=0, sticky="w")

        self.update_top_btn = ctk.CTkButton(
            header,
            text="🔄 Cập nhật",
            width=102,
            height=28,
            corner_radius=99,
            fg_color=BG_CARD,
            hover_color="#334155",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#93C5FD",
            command=lambda: self._start_update_check(manual=True),
        )
        self.update_top_btn.grid(row=0, column=1, sticky="e", padx=(0, 8))

        self.status_badge = ctk.CTkLabel(
            header,
            text="  ● Sẵn sàng  ",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#1E293B",
            text_color=SUCCESS,
            corner_radius=99,
            height=30,
        )
        self.status_badge.grid(row=0, column=2, sticky="e")

        # 2. KPI Cards
        kpi_row = ctk.CTkFrame(main, fg_color="transparent")
        kpi_row.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        for col in range(4):
            kpi_row.grid_columnconfigure(col, weight=1)

        self.kpi_raw = self._make_kpi_card(kpi_row, 0, "Tổng thu thập (thô)", "0", TEXT_MAIN)
        self.kpi_existing = self._make_kpi_card(kpi_row, 1, "Bỏ qua (trùng ngày cũ)", "0", WARNING)
        self.kpi_clean = self._make_kpi_card(kpi_row, 2, "SĐT MỚI (sạch)", "0", SUCCESS)
        self.kpi_split = self._make_kpi_card(kpi_row, 3, "Google Maps / Facebook", "0 / 0", "#A78BFA")

        # 3. Card chọn khu vực + nhập từ khóa ngành nghề
        kw_card = ctk.CTkFrame(main, fg_color=BG_CARD, corner_radius=12, border_width=1, border_color=BORDER_COLOR)
        kw_card.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        kw_card.grid_columnconfigure(0, weight=1)

        # Hàng chọn Tỉnh/TP & Quận/Huyện
        loc_bar = ctk.CTkFrame(kw_card, fg_color=BG_INPUT, corner_radius=10, border_width=1, border_color=BORDER_COLOR)
        loc_bar.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 8))

        ctk.CTkLabel(
            loc_bar,
            text="📍 Khu vực:",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=TEXT_MAIN,
        ).pack(side="left", padx=(12, 8), pady=8)

        self.province_menu = ctk.CTkOptionMenu(
            loc_bar,
            variable=self.province_var,
            values=get_province_choices(),
            width=255,
            height=32,
            fg_color=BG_CARD,
            button_color=PRIMARY,
            button_hover_color=PRIMARY_HOVER,
            dropdown_fg_color=BG_CARD,
            command=self._on_province_changed,
        )
        self.province_menu.pack(side="left", padx=(0, 10), pady=8)

        self.district_menu = ctk.CTkOptionMenu(
            loc_bar,
            variable=self.district_var,
            values=[ALL_PROVINCE_LABEL],
            width=180,
            height=32,
            fg_color=BG_CARD,
            button_color="#475569",
            button_hover_color="#64748B",
            dropdown_fg_color=BG_CARD,
            state="disabled",
            command=self._on_district_changed,
        )
        self.district_menu.pack(side="left", padx=(0, 10), pady=8)

        self.multi_dist_btn = ctk.CTkButton(
            loc_bar,
            text="Chọn nhiều quận...",
            height=32,
            width=140,
            corner_radius=8,
            fg_color="#334155",
            hover_color="#475569",
            state="disabled",
            command=self._open_multi_district_dialog,
        )
        self.multi_dist_btn.pack(side="left", pady=8)

        self.dist_badge = ctk.CTkLabel(
            loc_bar,
            text="",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#38BDF8",
        )
        self.dist_badge.pack(side="right", padx=12)

        # Header từ khóa
        kw_header = ctk.CTkFrame(kw_card, fg_color="transparent")
        kw_header.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 4))
        kw_header.grid_columnconfigure(0, weight=1)

        self.kw_title_lbl = ctk.CTkLabel(
            kw_header,
            text="Ngành nghề / Từ khóa (mỗi dòng 1 dòng • keywords.txt)",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=TEXT_MAIN,
        )
        self.kw_title_lbl.grid(row=0, column=0, sticky="w")

        ctk.CTkButton(
            kw_header,
            text="Tải lại",
            width=70,
            height=26,
            corner_radius=8,
            fg_color=BG_INPUT,
            hover_color="#293548",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=12),
            command=self._load_keywords_to_editor,
        ).grid(row=0, column=1, padx=(0, 8))

        ctk.CTkButton(
            kw_header,
            text="Lưu từ khóa",
            width=94,
            height=26,
            corner_radius=8,
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._save_keywords_from_editor,
        ).grid(row=0, column=2)

        self.kw_textbox = ctk.CTkTextbox(
            kw_card,
            height=92,
            fg_color=BG_INPUT,
            text_color=TEXT_MAIN,
            font=ctk.CTkFont(family="Consolas", size=13),
            border_width=1,
            border_color=BORDER_COLOR,
            corner_radius=8,
        )
        self.kw_textbox.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 6))
        self.kw_textbox.bind("<KeyRelease>", lambda _e: self._update_query_preview())

        self.preview_lbl = ctk.CTkLabel(
            kw_card,
            text="",
            font=ctk.CTkFont(size=11),
            text_color="#93C5FD",
            anchor="w",
            justify="left",
        )
        self.preview_lbl.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 10))

        # 4. Action buttons row
        action_bar = ctk.CTkFrame(main, fg_color="transparent")
        action_bar.grid(row=3, column=0, sticky="ew", pady=(0, 10))

        self.start_btn = ctk.CTkButton(
            action_bar,
            text="▶  Bắt đầu cào dữ liệu",
            height=42,
            width=220,
            corner_radius=10,
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._start_scraping,
        )
        self.start_btn.pack(side="left", padx=(0, 10))

        self.stop_btn = ctk.CTkButton(
            action_bar,
            text="■  Dừng lại",
            height=42,
            width=116,
            corner_radius=10,
            fg_color=DANGER,
            hover_color=DANGER_HOVER,
            font=ctk.CTkFont(size=13, weight="bold"),
            state="disabled",
            command=self._stop_scraping,
        )
        self.stop_btn.pack(side="left", padx=(0, 10))

        self.copy_phones_btn = ctk.CTkButton(
            action_bar,
            text="📋 Copy SĐT",
            height=42,
            width=128,
            corner_radius=10,
            fg_color=BG_CARD,
            hover_color="#334155",
            border_width=1,
            border_color=BORDER_COLOR,
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color=TEXT_MAIN,
            command=self._copy_all_phones,
        )
        self.copy_phones_btn.pack(side="left", padx=(0, 10))

        self.captcha_btn = ctk.CTkButton(
            action_bar,
            text="✓  Đã giải Captcha — Tiếp tục",
            height=42,
            width=240,
            corner_radius=10,
            fg_color=WARNING,
            hover_color=WARNING_HOVER,
            text_color="#0F172A",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._resume_after_captcha,
        )

        self.file_info_lbl = ctk.CTkLabel(
            action_bar,
            text="",
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MUTED,
        )
        self.file_info_lbl.pack(side="right", padx=6)

        # 5. Tabs: Bảng kết quả trực tiếp & Nhật ký hoạt động
        self.tabs = ctk.CTkTabview(
            main,
            fg_color=BG_CARD,
            segmented_button_fg_color=BG_INPUT,
            segmented_button_selected_color=PRIMARY,
            segmented_button_selected_hover_color=PRIMARY_HOVER,
            corner_radius=12,
            border_width=1,
            border_color=BORDER_COLOR,
        )
        self.tabs.grid(row=4, column=0, sticky="nsew")

        tab_data = self.tabs.add("Dữ liệu MỚI trực tiếp")
        tab_log = self.tabs.add("Nhật ký hoạt động")

        tab_data.grid_columnconfigure(0, weight=1)
        tab_data.grid_rowconfigure(0, weight=1)

        columns = ("name", "phone", "address", "source", "link")
        self.tree = ttk.Treeview(tab_data, columns=columns, show="headings", style="Dark.Treeview")
        self.tree.heading("name", text="Tên cửa hàng")
        self.tree.heading("phone", text="SĐT")
        self.tree.heading("address", text="Địa chỉ")
        self.tree.heading("source", text="Nguồn")
        self.tree.heading("link", text="Link nguồn")

        self.tree.column("name", width=230, anchor="w")
        self.tree.column("phone", width=115, anchor="center")
        self.tree.column("address", width=260, anchor="w")
        self.tree.column("source", width=110, anchor="center")
        self.tree.column("link", width=200, anchor="w")

        vsb = ttk.Scrollbar(tab_data, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(4, 0), pady=4)
        vsb.grid(row=0, column=1, sticky="ns", pady=4, padx=(0, 4))
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        tab_log.grid_columnconfigure(0, weight=1)
        tab_log.grid_rowconfigure(0, weight=1)
        self.log_box = ctk.CTkTextbox(
            tab_log,
            fg_color=BG_INPUT,
            text_color=TEXT_MAIN,
            font=ctk.CTkFont(family="Consolas", size=12),
            corner_radius=8,
            wrap="word",
        )
        self.log_box.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        self.log_box.configure(state="disabled")
        self._append_log(
            "Mẹo: Chọn Tỉnh/TP → Quận/Huyện ở khung trên rồi chỉ cần nhập ngành nghề (VD: quán bida, tiệm nail, spa)!",
            "info",
        )

    def _make_kpi_card(self, parent, col: int, title: str, value: str, value_color: str) -> ctk.CTkLabel:
        card = ctk.CTkFrame(parent, fg_color=BG_CARD, corner_radius=12, border_width=1, border_color=BORDER_COLOR)
        pad_r = 0 if col == 3 else 10
        card.grid(row=0, column=col, sticky="ew", padx=(0, pad_r))

        ctk.CTkLabel(
            card,
            text=title,
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=14, pady=(10, 2))

        val_lbl = ctk.CTkLabel(
            card,
            text=value,
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=value_color,
        )
        val_lbl.pack(anchor="w", padx=14, pady=(0, 10))
        return val_lbl

    def _divider(self, parent) -> None:
        ctk.CTkFrame(parent, height=1, fg_color=BORDER_COLOR).pack(fill="x", padx=18, pady=4)

    def _configure_treeview_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Dark.Treeview",
            background=BG_INPUT,
            foreground=TEXT_MAIN,
            fieldbackground=BG_INPUT,
            rowheight=28,
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Dark.Treeview.Heading",
            background="#1E293B",
            foreground=TEXT_MAIN,
            relief="flat",
            padding=(6, 7),
            font=("Segoe UI", 10, "bold"),
        )
        style.map("Dark.Treeview", background=[("selected", "#1D4ED8")], foreground=[("selected", "#FFFFFF")])
        style.map("Dark.Treeview.Heading", background=[("active", "#334155")])

    # ------------------------- CHỌN ĐỊA ĐIỂM -------------------------
    def _on_province_changed(self, province: str) -> None:
        self.selected_districts = []
        if not province or province == NO_LOCATION_LABEL:
            self.district_menu.configure(values=[ALL_PROVINCE_LABEL], state="disabled")
            self.district_var.set(ALL_PROVINCE_LABEL)
            self.multi_dist_btn.configure(state="disabled")
            self.dist_badge.configure(text="")
        else:
            districts = get_districts_for_province(province)
            self.district_menu.configure(values=[ALL_PROVINCE_LABEL] + districts, state="normal")
            self.district_var.set(ALL_PROVINCE_LABEL)
            self.multi_dist_btn.configure(state="normal" if districts else "disabled")
            self.dist_badge.configure(text="Cả tỉnh/TP")
        self._update_query_preview()

    def _on_district_changed(self, district: str) -> None:
        if not district or district == ALL_PROVINCE_LABEL:
            self.selected_districts = []
            self.dist_badge.configure(text="Cả tỉnh/TP")
        else:
            self.selected_districts = [district]
            self.dist_badge.configure(text=f"1 khu vực: {district}")
        self._update_query_preview()

    def _open_multi_district_dialog(self) -> None:
        province = self.province_var.get()
        districts = get_districts_for_province(province)
        if not districts:
            return
        dialog = MultiDistrictDialog(self, province, districts, self.selected_districts)
        self.wait_window(dialog)
        if dialog.result is not None:
            self.selected_districts = dialog.result
            if not self.selected_districts:
                self.district_var.set(ALL_PROVINCE_LABEL)
                self.dist_badge.configure(text="Cả tỉnh/TP")
            elif len(self.selected_districts) == 1:
                self.district_var.set(self.selected_districts[0])
                self.dist_badge.configure(text=f"1 khu vực: {self.selected_districts[0]}")
            else:
                self.district_var.set(f"({len(self.selected_districts)} quận/huyện)")
                self.dist_badge.configure(text=f"Đã chọn {len(self.selected_districts)} quận/huyện")
            self._update_query_preview()

    def _get_effective_queries(self) -> List[str]:
        base_kws = self._parse_editor_keywords()
        province = self.province_var.get()
        return build_search_queries(base_kws, province, self.selected_districts)

    def _update_query_preview(self) -> None:
        queries = self._get_effective_queries()
        count = len(queries)
        if count == 0:
            self.preview_lbl.configure(text="→ Chưa có từ khóa hợp lệ.")
            return
        sample = "  •  ".join(queries[:4])
        if count > 4:
            sample += f"  •  ... (+{count - 4} lượt nữa)"
        self.preview_lbl.configure(text=f"→ Sẽ cào {count} lượt tìm:  {sample}")
        self.kw_title_lbl.configure(text=f"Ngành nghề / Từ khóa ({len(self._parse_editor_keywords())} dòng → {count} lượt tìm)")

    # ------------------------- TỪ KHÓA & TIỆN ÍCH -------------------------
    def _load_keywords_to_editor(self) -> None:
        if DEFAULT_KEYWORDS_FILE.exists():
            text = DEFAULT_KEYWORDS_FILE.read_text(encoding="utf-8-sig")
        else:
            text = "quán bida\nquán cafe\ntiệm nail\n"
        self.kw_textbox.delete("1.0", "end")
        self.kw_textbox.insert("1.0", text)
        self._update_query_preview()

    def _save_keywords_from_editor(self) -> None:
        content = self.kw_textbox.get("1.0", "end")
        save_keywords(content, DEFAULT_KEYWORDS_FILE)
        self._update_query_preview()
        self._append_log(f"Đã lưu {len(self._parse_editor_keywords())} từ khóa vào keywords.txt.", "success")

    def _parse_editor_keywords(self) -> List[str]:
        raw = self.kw_textbox.get("1.0", "end")
        kws: List[str] = []
        seen = set()
        for line in raw.splitlines():
            kw = line.strip()
            if not kw or kw.startswith("#"):
                continue
            if kw.lower() not in seen:
                seen.add(kw.lower())
                kws.append(kw)
        return kws

    def _refresh_existing_phone_count(self) -> None:
        try:
            self.existing_phones_cache = load_existing_phones(OUTPUT_DIR)
            imported_cnt = len(load_imported_phones(OUTPUT_DIR))
            total_cnt = len(self.existing_phones_cache)
            if imported_cnt > 0:
                self.existing_lbl.configure(text=f"Đã nhớ: {total_cnt} SĐT ({imported_cnt} từ file nạp)")
            else:
                self.existing_lbl.configure(text=f"Đã nhớ: {total_cnt} SĐT cũ")
        except Exception:
            self.existing_phones_cache = set()
            self.existing_lbl.configure(text="Đã nhớ: 0 SĐT cũ")

    def _import_old_customer_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Chọn file Excel/CSV khách hàng cũ (có thể chọn nhiều file)",
            filetypes=[
                ("Excel & CSV", "*.xlsx *.xlsm *.csv"),
                ("Excel files", "*.xlsx *.xlsm"),
                ("CSV files", "*.csv"),
                ("Tất cả file", "*.*"),
            ],
        )
        if not paths:
            return
        try:
            report = import_customer_files(paths, output_dir=OUTPUT_DIR)
            self._refresh_existing_phone_count()
            lines = []
            for f in report["files"]:
                cols = ", ".join(f["matched_columns"][:3]) if f["matched_columns"] else "không nhận diện được cột SĐT"
                lines.append(f"• {f['file']}: tìm thấy {f['found_count']} SĐT (+{f['added_new']} mới) [{cols}]")
            summary = "\n".join(lines)
            self._append_log(
                f"Đã nạp {len(paths)} file khách hàng cũ: +{report['added_new']} SĐT mới "
                f"(tổng danh sách nạp: {report['total_imported']} SĐT).",
                "success",
            )
            messagebox.showinfo(
                "Đã nạp tệp khách hàng cũ!",
                f"{summary}\n\n"
                f"• SĐT mới thêm vào danh sách tránh trùng: {report['added_new']}\n"
                f"• Tổng SĐT đang ghi nhớ từ file nạp: {report['total_imported']}\n\n"
                f"Từ giờ khi cào, tool sẽ tự động BỎ QUA toàn bộ SĐT này!",
            )
        except Exception as exc:
            self._append_log(f"Lỗi khi nạp file khách hàng cũ: {exc}", "error")
            messagebox.showerror("Lỗi đọc file", f"Không thể nạp file đã chọn:\n{exc}")

    def _clear_imported_blacklist(self) -> None:
        imported_cnt = len(load_imported_phones(OUTPUT_DIR))
        if imported_cnt == 0:
            messagebox.showinfo("Trống", "Chưa có SĐT nào được nạp từ file ngoài.")
            return
        if messagebox.askyesno(
            "Xác nhận xóa",
            f"Bạn có chắc muốn xóa {imported_cnt} SĐT đã nạp từ file ngoài không?\n"
            "(Các file leads_*.xlsx và master_leads.xlsx trong output/ vẫn được giữ nguyên.)",
        ):
            clear_imported_phones(OUTPUT_DIR)
            self._refresh_existing_phone_count()
            self._append_log("Đã xóa danh sách SĐT nạp từ file ngoài.", "warning")

    def _open_output_dir(self) -> None:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        open_path_in_os(OUTPUT_DIR)

    def _open_master_excel(self) -> None:
        master = find_master_excel(OUTPUT_DIR)
        if master and master.exists():
            open_path_in_os(master)
        else:
            messagebox.showinfo(
                "Chưa có file tổng",
                "Chưa có file master_leads.xlsx. Hãy bật 'Gộp vào file tổng (master)' và chạy 1 lần nhé!",
            )

    def _open_latest_excel(self) -> None:
        target = self.latest_xlsx or find_latest_excel(OUTPUT_DIR)
        if target and target.exists():
            open_path_in_os(target)
        else:
            messagebox.showinfo("Chưa có file", "Chưa tìm thấy file Excel nào trong thư mục output/.")

    # ------------------------- AUTO-UPDATE (GITHUB) -------------------------
    def _start_update_check(self, manual: bool = False) -> None:
        if manual:
            self.update_btn.configure(text="Đang kiểm tra...", state="disabled")
            self.update_top_btn.configure(text="Đang kiểm tra...", state="disabled")

        def _worker() -> None:
            info = check_for_update()
            self.ui_queue.put(("update_check", manual, info))

        threading.Thread(target=_worker, daemon=True).start()

    def _handle_update_check_result(self, manual: bool, info: dict) -> None:
        self.update_btn.configure(text="🔄 Kiểm tra cập nhật", state="normal")
        self.update_top_btn.configure(text="🔄 Cập nhật", state="normal")
        if not info.get("ok"):
            if manual:
                messagebox.showinfo(
                    "Kiểm tra cập nhật",
                    f"{info.get('error', 'Không thể kết nối GitHub.')}\n\n"
                    f"Phiên bản hiện tại: v{info.get('local_version')}\n"
                    f"Repo: https://github.com/{info.get('repo')}",
                )
            return

        if not info.get("has_update"):
            if manual:
                messagebox.showinfo(
                    "Đã mới nhất!",
                    f"Bạn đang dùng phiên bản mới nhất: v{info.get('local_version')}.",
                )
            return

        local_v = info.get("local_version")
        remote_v = info.get("remote_version")
        changelog = info.get("changelog") or "(Không có ghi chú thay đổi)"
        self._append_log(f"Phát hiện bản cập nhật mới: v{local_v} → v{remote_v}!", "info")

        if messagebox.askyesno(
            "Có bản cập nhật mới!",
            f"Đã có phiên bản DataSniper v{remote_v} (hiện tại: v{local_v})!\n\n"
            f"Thay đổi:\n{changelog}\n\n"
            f"• Chỉ cập nhật code trong app/.\n"
            f"• GIỮ NGUYÊN 100% file Excel, CRM & từ khóa của bạn.\n\n"
            f"Bạn có muốn cập nhật ngay bây giờ không?",
        ):
            self._apply_update_now(info.get("repo"), info.get("branch"))

    def _apply_update_now(self, repo: str, branch: str) -> None:
        self.update_btn.configure(text="Đang tải bản mới...", state="disabled")
        self._set_status("Đang cập nhật...", "#38BDF8")

        def _worker() -> None:
            try:
                res = download_and_apply_update(repo=repo, branch=branch)
                self.ui_queue.put(("update_done", True, res))
            except Exception as exc:
                self.ui_queue.put(("update_done", False, str(exc)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_tree_double_click(self, _event) -> None:
        selected = self.tree.selection()
        if not selected:
            return
        values = self.tree.item(selected[0], "values")
        if len(values) >= 5 and str(values[4]).startswith("http"):
            import webbrowser

            webbrowser.open(str(values[4]))

    def _set_status(self, text: str, color: str) -> None:
        self.status_badge.configure(text=f"  ● {text}  ", text_color=color)

    def _append_log(self, msg: str, level: str = "info") -> None:
        prefixes = {"info": "ℹ️", "success": "✅", "warning": "⚠️", "error": "❌", "muted": "·"}
        prefix = prefixes.get(level, "•")
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"{prefix} {msg}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _get_active_province_filter(self) -> tuple[Optional[str], List[str], List[str]]:
        if not self.filter_province_var.get():
            return None, [], []
        prov = self.province_var.get()
        if not prov or prov == NO_LOCATION_LABEL:
            return None, [], []
        return prov, get_districts_for_province(prov), list(self.selected_districts)

    def _copy_all_phones(self) -> None:
        skip_set = self.active_skip_phones if self.skip_existing_var.get() else None
        clean_leads, _ = clean_and_dedupe_leads(self.raw_leads, skip_phones=skip_set)
        f_prov, f_dists, f_strict = self._get_active_province_filter()
        if f_prov:
            from utils import address_matches_province

            clean_leads = [
                r for r in clean_leads
                if address_matches_province(r.get("Địa chỉ", ""), f_prov, f_dists, strict_districts=f_strict)
            ]
        phones = [r["SĐT"] for r in clean_leads if r.get("SĐT")]
        if not phones:
            messagebox.showinfo("Chưa có SĐT", "Hiện chưa có SĐT mới nào trên bảng để copy.")
            return
        self.clipboard_clear()
        self.clipboard_append("\n".join(phones))
        self.update()
        orig_text = self.copy_phones_btn.cget("text")
        self.copy_phones_btn.configure(text=f"✓ Đã copy {len(phones)}", fg_color=SUCCESS)
        self._append_log(f"Đã copy {len(phones)} SĐT vào bộ nhớ tạm (Clipboard).", "success")
        self.after(1800, lambda: self.copy_phones_btn.configure(text=orig_text, fg_color=BG_CARD))

    def _refresh_kpis_and_table(self) -> None:
        skip_set = self.active_skip_phones if self.skip_existing_var.get() else None
        clean_leads, stats = clean_and_dedupe_leads(self.raw_leads, skip_phones=skip_set)
        f_prov, f_dists, f_strict = self._get_active_province_filter()
        if f_prov:
            from utils import address_matches_province

            clean_leads = [
                r for r in clean_leads
                if address_matches_province(r.get("Địa chỉ", ""), f_prov, f_dists, strict_districts=f_strict)
            ]
            stats["final_count"] = len(clean_leads)
            stats["gmaps_count"] = sum(1 for r in clean_leads if r["Nguồn"] == "Google Maps")
            stats["fb_count"] = sum(1 for r in clean_leads if r["Nguồn"] == "Facebook")

        self.kpi_raw.configure(text=str(stats["total_raw"]))
        self.kpi_existing.configure(text=str(stats["dropped_existing"]))
        self.kpi_clean.configure(text=str(stats["final_count"]))
        self.kpi_split.configure(text=f"{stats['gmaps_count']} / {stats['fb_count']}")

        for item in self.tree.get_children():
            self.tree.delete(item)
        for row in clean_leads[-300:]:
            self.tree.insert(
                "",
                "end",
                values=(
                    row["Tên cửa hàng"],
                    row["SĐT"],
                    row["Địa chỉ"],
                    row["Nguồn"],
                    row["Link nguồn"],
                ),
            )

    # ------------------------- ĐIỀU KHIỂN SCRAPER -------------------------
    def _start_scraping(self) -> None:
        if self.is_running:
            return

        queries = self._get_effective_queries()
        if not queries:
            messagebox.showwarning("Thiếu từ khóa", "Vui lòng nhập ít nhất 1 từ khóa tìm kiếm (mỗi dòng 1 dòng).")
            return

        save_keywords(self.kw_textbox.get("1.0", "end"), DEFAULT_KEYWORDS_FILE)

        skip_existing = bool(self.skip_existing_var.get())
        update_master = bool(self.update_master_var.get())
        self.active_skip_phones = load_existing_phones(OUTPUT_DIR) if skip_existing else set()
        self._refresh_existing_phone_count()

        self.raw_leads = []
        self.session_stem = make_session_stem("leads")
        self.stop_event.clear()
        self.captcha_resume_event.clear()
        self.is_running = True

        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.captcha_btn.pack_forget()
        self.file_info_lbl.configure(text=f"Đang ghi tạm → output/{self.session_stem}.xlsx")
        self._set_status("Đang chạy...", "#38BDF8")
        self._refresh_kpis_and_table()

        if skip_existing and self.active_skip_phones:
            self._append_log(
                f"Đã bật chống trùng xuyên ngày: sẽ bỏ qua {len(self.active_skip_phones)} SĐT đã có trong output/.",
                "info",
            )
        self._append_log(f"Bắt đầu cào {len(queries)} lượt tìm kiếm (nguồn: {self.source_var.get()})...", "info")

        # Xóa log phiên cũ để dễ chẩn đoán nếu gặp sự cố
        try:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            (OUTPUT_DIR / "last_run.log").write_text(
                f"=== DataSniper Run: {self.session_stem} | source={self.source_var.get()} | queries={queries} ===\n",
                encoding="utf-8",
            )
        except Exception:
            pass

        source_mode = self.source_var.get()
        max_results = int(round(self.max_results_var.get()))
        max_pages = int(round(self.max_pages_var.get()))
        headless = not self.show_browser_var.get()
        enrich_fb = bool(self.enrich_fb_var.get())
        filter_prov, filter_dists, filter_strict = self._get_active_province_filter()

        self.worker_thread = threading.Thread(
            target=self._run_worker,
            args=(
                source_mode,
                queries,
                max_results,
                max_pages,
                headless,
                enrich_fb,
                self.session_stem,
                skip_existing,
                update_master,
                set(self.active_skip_phones),
                filter_prov,
                filter_dists,
                filter_strict,
            ),
            daemon=True,
        )
        self.worker_thread.start()

    def _stop_scraping(self) -> None:
        if not self.is_running:
            return
        self.stop_event.set()
        self.captcha_resume_event.set()
        self._set_status("Đang dừng...", WARNING)
        self._append_log("Đang gửi lệnh dừng an toàn, sẽ lưu toàn bộ dữ liệu đã thu...", "warning")

    def _resume_after_captcha(self) -> None:
        self.captcha_resume_event.set()
        self.captcha_btn.pack_forget()
        self._set_status("Đang chạy...", "#38BDF8")
        self._append_log("Tiếp tục chạy sau khi xác nhận giải Captcha.", "info")

    def _run_worker(
        self,
        source_mode: str,
        keywords: List[str],
        max_results: int,
        max_pages: int,
        headless: bool,
        enrich_fb: bool,
        session_stem: str,
        skip_existing: bool,
        update_master: bool,
        skip_phones_snapshot: Set[str],
        filter_province: Optional[str],
        filter_districts: List[str],
        filter_strict_districts: List[str],
    ) -> None:
        skip_set = skip_phones_snapshot if skip_existing else None

        def q_log(msg: str, level: str = "info") -> None:
            self.ui_queue.put(("log", msg, level))
            try:
                with (OUTPUT_DIR / "last_run.log").open("a", encoding="utf-8") as lf:
                    lf.write(f"[{level.upper()}] {msg}\n")
            except Exception:
                pass

        def q_lead(lead: dict) -> None:
            self.raw_leads.append(lead)
            self.ui_queue.put(("lead", None))

        def q_autosave(_kw: str, _kw_leads: List[dict]) -> None:
            if not self.raw_leads:
                return
            try:
                xlsx_p, _csv_p, st = export_leads(
                    self.raw_leads,
                    session_stem=session_stem,
                    skip_phones=skip_set,
                    filter_province=filter_province,
                    filter_districts=filter_districts,
                    filter_strict_districts=filter_strict_districts,
                )
                self.latest_xlsx = xlsx_p
                q_log(
                    f"[Auto-save] Đã lưu tạm {st['final_count']} SĐT MỚI "
                    f"(bỏ {st['dropped_existing']} trùng cũ) → {xlsx_p.name}",
                    "muted",
                )
            except Exception as exc:
                q_log(f"[Auto-save] Lỗi lưu tạm: {exc}", "warning")

        def q_captcha(reason: str) -> None:
            self.captcha_resume_event.clear()
            self.ui_queue.put(("captcha", reason))
            while not self.captcha_resume_event.is_set() and not self.stop_event.is_set():
                self.captcha_resume_event.wait(timeout=0.3)

        try:
            if source_mode in ("gmaps", "all") and not self.stop_event.is_set():
                scrape_google_maps(
                    keywords=keywords,
                    max_results=max_results,
                    headless=headless,
                    log_callback=q_log,
                    on_lead=q_lead,
                    on_keyword_done=q_autosave,
                    captcha_callback=q_captcha,
                    stop_event=self.stop_event,
                )

            if source_mode in ("fb", "all") and not self.stop_event.is_set():
                scrape_facebook_via_google(
                    keywords=keywords,
                    max_pages=max_pages,
                    headless=headless,
                    enrich_fb_pages=enrich_fb,
                    log_callback=q_log,
                    on_lead=q_lead,
                    on_keyword_done=q_autosave,
                    on_enrich_update=lambda: self.ui_queue.put(("lead", None)),
                    captcha_callback=q_captcha,
                    stop_event=self.stop_event,
                )

            xlsx_p, csv_p, stats = export_leads(
                self.raw_leads,
                session_stem=session_stem,
                skip_phones=skip_set,
                filter_province=filter_province,
                filter_districts=filter_districts,
                filter_strict_districts=filter_strict_districts,
            )
            self.latest_xlsx = xlsx_p

            master_info = None
            if update_master:
                try:
                    m_xlsx, _m_csv, m_stats, m_added = merge_into_master(
                        self.raw_leads,
                        output_dir=OUTPUT_DIR,
                        exclude_stem=session_stem,
                        filter_province=filter_province,
                        filter_districts=filter_districts,
                        filter_strict_districts=filter_strict_districts,
                    )
                    master_info = (m_xlsx, m_stats["final_count"], m_added)
                except PermissionError:
                    q_log(
                        "Không ghi được master_leads.xlsx vì file đang mở trong Excel. "
                        "Hãy đóng file rồi chạy lại hoặc copy từ file ngày hôm nay.",
                        "warning",
                    )
                except Exception as exc:
                    q_log(f"Lỗi khi gộp vào master_leads.xlsx: {exc}", "warning")

            self.ui_queue.put(("done", xlsx_p, csv_p, stats, master_info))
        except Exception as exc:
            self.ui_queue.put(("error", str(exc)))

    def _poll_ui_queue(self) -> None:
        need_refresh = False
        try:
            while True:
                item = self.ui_queue.get_nowait()
                kind = item[0]

                if kind == "log":
                    self._append_log(item[1], item[2])
                elif kind == "update_check":
                    self._handle_update_check_result(item[1], item[2])
                elif kind == "update_done":
                    ok, payload = item[1], item[2]
                    self.update_btn.configure(text="🔄 Kiểm tra cập nhật", state="normal")
                    self.update_top_btn.configure(text="🔄 Cập nhật", state="normal")
                    if ok:
                        new_v = payload.get("new_version", "")
                        cnt = len(payload.get("updated_files", []))
                        self._set_status(f"Đã cập nhật v{new_v}", SUCCESS)
                        self._append_log(f"Đã cập nhật xong {cnt} file lên v{new_v}!", "success")
                        if messagebox.askyesno(
                            "Cập nhật thành công!",
                            f"DataSniper đã được cập nhật lên phiên bản v{new_v} ({cnt} file)!\n"
                            "Dữ liệu Excel & từ khóa của bạn được giữ nguyên.\n\n"
                            "Bạn có muốn khởi động lại ứng dụng ngay để áp dụng?",
                        ):
                            restart_app()
                            self.destroy()
                            return
                    else:
                        self._set_status("Lỗi cập nhật", DANGER)
                        self._append_log(f"Lỗi cập nhật: {payload}", "error")
                        messagebox.showerror("Lỗi cập nhật", f"Không thể cập nhật:\n{payload}")
                elif kind == "lead":
                    need_refresh = True
                elif kind == "captcha":
                    reason = item[1]
                    self._set_status("Chờ giải Captcha!", WARNING)
                    self._append_log(
                        f"CAPTCHA: {reason} Hãy giải trên cửa sổ trình duyệt rồi bấm 'Đã giải Captcha — Tiếp tục'.",
                        "warning",
                    )
                    self.captcha_btn.pack(side="left", padx=(0, 10))
                elif kind == "done":
                    xlsx_p, csv_p, stats, master_info = item[1], item[2], item[3], item[4]
                    self.is_running = False
                    self.start_btn.configure(state="normal")
                    self.stop_btn.configure(state="disabled")
                    self.captcha_btn.pack_forget()
                    need_refresh = True
                    self._refresh_existing_phone_count()

                    status_txt = "Đã dừng & lưu" if self.stop_event.is_set() else "Hoàn tất!"
                    self._set_status(status_txt, SUCCESS)
                    self.file_info_lbl.configure(text=f"✓ Đã xuất: output/{xlsx_p.name}")

                    master_msg = ""
                    if master_info:
                        m_xlsx, m_total, m_added = master_info
                        master_msg = f"\n• File tổng ({m_xlsx.name}): {m_total} SĐT (+{m_added} mới)"
                        self._append_log(
                            f"Đã gộp vào file tổng {m_xlsx.name}: tổng {m_total} SĐT sạch (+{m_added} mới).",
                            "success",
                        )

                    self._append_log(
                        f"Hoàn tất! File hôm nay có {stats['final_count']} SĐT MỚI "
                        f"(bỏ {stats['dropped_existing']} trùng cũ) → {xlsx_p.name}",
                        "success",
                    )
                    messagebox.showinfo(
                        "Hoàn tất!",
                        f"Đã thu thập và làm sạch xong!\n\n"
                        f"• SĐT MỚI xuất hôm nay: {stats['final_count']}\n"
                        f"  - Google Maps: {stats['gmaps_count']}\n"
                        f"  - Facebook: {stats['fb_count']}\n"
                        f"• Bỏ qua (trùng ngày cũ): {stats['dropped_existing']}\n"
                        f"• Lọc sai khu vực: {stats.get('dropped_wrong_province', 0)}\n"
                        f"• Bỏ qua (không SĐT): {stats['dropped_no_phone']}\n"
                        f"• Trùng trong lần chạy: {stats['dropped_duplicates']}"
                        f"{master_msg}\n"
                        f"  (File tổng có sẵn cột Ngày cào, Trạng thái gọi dropdown & Ghi chú)\n\n"
                        f"File ngày: {xlsx_p}\nFile CSV: {csv_p}",
                    )
                elif kind == "error":
                    self.is_running = False
                    self.start_btn.configure(state="normal")
                    self.stop_btn.configure(state="disabled")
                    self.captcha_btn.pack_forget()
                    self._set_status("Có lỗi xảy ra", DANGER)
                    self._append_log(f"Lỗi nghiêm trọng: {item[1]}", "error")
                    messagebox.showerror("Lỗi", f"Đã xảy ra lỗi:\n{item[1]}")
        except queue.Empty:
            pass

        if need_refresh:
            self._refresh_kpis_and_table()

        self.after(120, self._poll_ui_queue)

    def _on_close(self) -> None:
        if self.is_running:
            if not messagebox.askyesno("Đang chạy", "Tool đang cào dữ liệu. Bạn có chắc muốn dừng và thoát không?"):
                return
            self.stop_event.set()
            self.captcha_resume_event.set()
        self.destroy()


def launch_gui() -> None:
    app = DataSniperGUI()
    app.mainloop()


if __name__ == "__main__":
    launch_gui()
