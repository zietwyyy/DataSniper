# -*- coding: utf-8 -*-
"""
DataSniper - File chạy chính (CLI đẹp mắt với menu chọn nguồn)
Menu:
  1. Google Maps
  2. Facebook (qua Google)
  3. Cả hai (Google Maps + Facebook)
  4. Mở giao diện đồ họa (GUI hiện đại)
  0. Thoát
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List

# Đảm bảo hiển thị tiếng Việt mượt trên Windows CMD / PowerShell
for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from fb_scraper import MAX_PAGES, scrape_facebook_via_google
from gmaps_scraper import MAX_RESULTS, scrape_google_maps
from utils import (
    DEFAULT_KEYWORDS_FILE,
    OUTPUT_DIR,
    export_leads,
    import_customer_files,
    load_existing_phones,
    load_keywords,
    make_session_stem,
    merge_into_master,
    open_path_in_os,
)

try:
    from rich.console import Console
    from rich.panel import Panel
    from rich.table import Table
    from rich import box

    HAS_RICH = True
    console = Console()
except ImportError:
    HAS_RICH = False
    console = None


def _print_banner() -> None:
    banner = (
        " ____        _        ____        _\n"
        "|  _ \\  __ _| |_ __ _/ ___| _ __ (_)_ __   ___ _ __\n"
        "| | | |/ _` | __/ _` \\___ \\| '_ \\| | '_ \\ / _ \\ '__|\n"
        "| |_| | (_| | || (_| |___) | | | | | |_) |  __/ |\n"
        "|____/ \\__,_|\\__\\__,_|____/|_| |_|_| .__/ \\___|_|\n"
        "                                   |_|"
    )
    if HAS_RICH:
        console.print(
            Panel(
                f"[bold cyan]{banner}[/bold cyan]\n"
                "[bold white]Công cụ cào Sale Leads từ Google Maps & Facebook → Excel sạch[/bold white]",
                border_style="bright_blue",
                box=box.ROUNDED,
                padding=(1, 2),
            )
        )
    else:
        print("=" * 68)
        print("  DATASNIPER - Cào Sale Leads (Google Maps & Facebook -> Excel)")
        print("=" * 68)


def _log_cli(msg: str, level: str = "info") -> None:
    if not HAS_RICH:
        print(f"[{level.upper()}] {msg}")
        return
    styles = {
        "info": "cyan",
        "success": "bold green",
        "warning": "bold yellow",
        "error": "bold red",
        "muted": "dim",
    }
    style = styles.get(level, "white")
    console.print(f"[{style}]{msg}[/{style}]")


def _wait_captcha_cli(reason: str) -> None:
    if HAS_RICH:
        console.print(
            Panel(
                f"[bold yellow]{reason}[/bold yellow]\n\n"
                "Hãy tự giải Captcha trên cửa sổ trình duyệt Chromium đang mở.\n"
                "Sau khi thấy trang kết quả Google hiện lại, quay lại đây và bấm [bold white]ENTER[/bold white].",
                title="[bold red]PHÁT HIỆN CAPTCHA[/bold red]",
                border_style="yellow",
            )
        )
    else:
        print(f"\n[CAPTCHA] {reason}")
    input(">>> Nhấn ENTER để tiếp tục chạy: ")


def _show_keywords_preview(keywords: List[str]) -> None:
    if not keywords:
        _log_cli(
            f"Chưa có từ khóa nào trong {DEFAULT_KEYWORDS_FILE}. Hãy mở file đó và thêm mỗi dòng 1 từ khóa.",
            "warning",
        )
        return

    if HAS_RICH:
        table = Table(
            title=f"Danh sách từ khóa ({len(keywords)} từ khóa từ keywords.txt)",
            box=box.SIMPLE_HEAVY,
            header_style="bold magenta",
        )
        table.add_column("#", width=4, justify="right")
        table.add_column("Từ khóa tìm kiếm", style="white")
        for idx, kw in enumerate(keywords, start=1):
            table.add_row(str(idx), kw)
        console.print(table)
    else:
        print(f"\nTừ khóa ({len(keywords)}):")
        for idx, kw in enumerate(keywords, start=1):
            print(f"  {idx}. {kw}")


def _show_summary(
    xlsx_path: Path,
    csv_path: Path,
    stats: dict,
    master_info: tuple | None = None,
) -> None:
    if HAS_RICH:
        table = Table(title="TỔNG KẾT KẾT QUẢ CÀO", box=box.ROUNDED, border_style="green")
        table.add_column("Chỉ số", style="bold white")
        table.add_column("Giá trị", justify="right", style="bold cyan")
        table.add_row("Tổng bản ghi thu thập (thô)", str(stats["total_raw"]))
        table.add_row("Bỏ qua (không có SĐT hợp lệ)", str(stats["dropped_no_phone"]))
        table.add_row("Bỏ qua (trùng ngày cũ)", str(stats.get("dropped_existing", 0)))
        table.add_row("Đã xóa trùng SĐT (trong lần chạy)", str(stats["dropped_duplicates"]))
        table.add_row("Tổng khách hàng MỚI đã lưu", f"[bold green]{stats['final_count']}[/bold green]")
        table.add_row("  • Từ Google Maps", str(stats["gmaps_count"]))
        table.add_row("  • Từ Facebook", str(stats["fb_count"]))
        console.print()
        console.print(table)
        body = (
            f"[bold green]Excel ngày:[/bold green] {xlsx_path}\n"
            f"[bold blue]CSV ngày  :[/bold blue] {csv_path}"
        )
        if master_info:
            m_xlsx, m_total, m_added = master_info
            body += f"\n[bold magenta]File tổng :[/bold magenta] {m_xlsx} ({m_total} SĐT, +{m_added} mới)"
        console.print(Panel(body, title="ĐÃ XUẤT FILE THÀNH CÔNG", border_style="green"))
    else:
        print("\n=== TỔNG KẾT ===")
        print(f"Tổng thô         : {stats['total_raw']}")
        print(f"Bỏ (không SĐT)   : {stats['dropped_no_phone']}")
        print(f"Bỏ (trùng cũ)    : {stats.get('dropped_existing', 0)}")
        print(f"Xóa trùng SĐT    : {stats['dropped_duplicates']}")
        print(f"Khách hàng MỚI   : {stats['final_count']} (GMaps: {stats['gmaps_count']}, FB: {stats['fb_count']})")
        print(f"File Excel ngày  : {xlsx_path}")
        print(f"File CSV ngày    : {csv_path}")
        if master_info:
            m_xlsx, m_total, m_added = master_info
            print(f"File tổng        : {m_xlsx} ({m_total} SĐT, +{m_added} mới)")


def run_scraping(
    source_mode: str,
    keywords: List[str],
    max_results: int = MAX_RESULTS,
    max_pages: int = MAX_PAGES,
    headless: bool = False,
    skip_existing: bool = True,
    update_master: bool = True,
    enrich_fb_pages: bool = True,
) -> None:
    if not keywords:
        _log_cli("Không có từ khóa để chạy. Dừng.", "error")
        return

    session_stem = make_session_stem("leads")
    skip_phones = load_existing_phones(OUTPUT_DIR) if skip_existing else None
    if skip_phones:
        _log_cli(f"Chống trùng xuyên ngày: đang ghi nhớ {len(skip_phones)} SĐT cũ trong output/.", "info")

    collected_leads: List[dict] = []

    def auto_save(keyword: str, _kw_leads: List[dict]) -> None:
        if not collected_leads:
            return
        try:
            xlsx_p, _csv_p, st = export_leads(
                collected_leads, session_stem=session_stem, skip_phones=skip_phones
            )
            _log_cli(
                f"  [Auto-save] Đã lưu tạm {st['final_count']} SĐT MỚI "
                f"(bỏ {st['dropped_existing']} trùng cũ) → {xlsx_p.name}",
                "muted",
            )
        except Exception as exc:
            _log_cli(f"  [Auto-save] Lỗi lưu tạm: {exc}", "warning")

    def on_lead(lead: dict) -> None:
        collected_leads.append(lead)

    try:
        if source_mode in ("gmaps", "all"):
            scrape_google_maps(
                keywords=keywords,
                max_results=max_results,
                headless=headless,
                log_callback=_log_cli,
                on_lead=on_lead,
                on_keyword_done=auto_save,
                captcha_callback=_wait_captcha_cli,
            )

        if source_mode in ("fb", "all"):
            scrape_facebook_via_google(
                keywords=keywords,
                max_pages=max_pages,
                headless=headless,
                enrich_fb_pages=enrich_fb_pages,
                log_callback=_log_cli,
                on_lead=on_lead,
                on_keyword_done=auto_save,
                captcha_callback=_wait_captcha_cli,
            )
    except KeyboardInterrupt:
        _log_cli("\nBạn đã bấm Ctrl+C. Đang lưu toàn bộ dữ liệu đã cào được...", "warning")

    xlsx_path, csv_path, stats = export_leads(
        collected_leads, session_stem=session_stem, skip_phones=skip_phones
    )
    master_info = None
    if update_master:
        try:
            m_xlsx, _m_csv, m_stats, m_added = merge_into_master(
                collected_leads, output_dir=OUTPUT_DIR, exclude_stem=session_stem
            )
            master_info = (m_xlsx, m_stats["final_count"], m_added)
        except PermissionError:
            _log_cli("Không thể ghi master_leads.xlsx (đang mở trong Excel).", "warning")
        except Exception as exc:
            _log_cli(f"Lỗi khi gộp file tổng: {exc}", "warning")

    _show_summary(xlsx_path, csv_path, stats, master_info=master_info)

    try:
        ans = input("\nBạn có muốn mở thư mục output/ ngay bây giờ không? (y/n): ").strip().lower()
        if ans in ("y", "yes", "c", "co", "có"):
            open_path_in_os(OUTPUT_DIR)
    except Exception:
        pass


def interactive_menu() -> None:
    _print_banner()
    keywords = load_keywords(DEFAULT_KEYWORDS_FILE)
    _show_keywords_preview(keywords)

    while True:
        if HAS_RICH:
            menu_text = (
                "[bold cyan]1.[/bold cyan] Google Maps\n"
                "[bold cyan]2.[/bold cyan] Facebook (qua Google - không cần đăng nhập)\n"
                "[bold cyan]3.[/bold cyan] Cả hai (Google Maps + Facebook)\n"
                "[bold green]4.[/bold green] Mở giao diện đồ họa (GUI đẹp mắt)\n"
                "[bold yellow]5.[/bold yellow] Mở thư mục output/\n"
                "[bold red]0.[/bold red] Thoát"
            )
            console.print(Panel(menu_text, title="[bold white]CHỌN NGUỒN CÀO DỮ LIỆU[/bold white]", border_style="cyan"))
        else:
            print("\n--- CHỌN NGUỒN CÀO ---")
            print("1. Google Maps")
            print("2. Facebook (qua Google)")
            print("3. Cả hai")
            print("4. Mở giao diện đồ họa (GUI)")
            print("5. Mở thư mục output/")
            print("0. Thoát")

        choice = input("Nhập lựa chọn của bạn (0-5): ").strip()

        if choice == "0":
            _log_cli("Tạm biệt! Chúc bạn chốt thật nhiều deal!", "success")
            break
        elif choice == "1":
            keywords = load_keywords(DEFAULT_KEYWORDS_FILE)
            run_scraping("gmaps", keywords, max_results=MAX_RESULTS, max_pages=MAX_PAGES)
        elif choice == "2":
            keywords = load_keywords(DEFAULT_KEYWORDS_FILE)
            run_scraping("fb", keywords, max_results=MAX_RESULTS, max_pages=MAX_PAGES)
        elif choice == "3":
            keywords = load_keywords(DEFAULT_KEYWORDS_FILE)
            run_scraping("all", keywords, max_results=MAX_RESULTS, max_pages=MAX_PAGES)
        elif choice == "4":
            try:
                from gui import launch_gui

                launch_gui()
            except Exception as exc:
                _log_cli(f"Không mở được GUI: {exc}", "error")
            break
        elif choice == "5":
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            open_path_in_os(OUTPUT_DIR)
        else:
            _log_cli("Lựa chọn không hợp lệ, vui lòng nhập số từ 0 đến 5.", "warning")


def main() -> None:
    parser = argparse.ArgumentParser(description="DataSniper - Tool cào Sale Leads từ Google Maps & Facebook")
    parser.add_argument("--source", choices=["gmaps", "fb", "all"], help="Chạy nhanh không qua menu")
    parser.add_argument("--max-results", type=int, default=MAX_RESULTS, help="Số kết quả tối đa/từ khóa (Google Maps)")
    parser.add_argument("--max-pages", type=int, default=MAX_PAGES, help="Số trang Google/từ khóa (Facebook)")
    parser.add_argument("--headless", action="store_true", help="Chạy ẩn trình duyệt")
    parser.add_argument("--include-existing", action="store_true", help="Lấy cả SĐT đã từng cào ở các file cũ")
    parser.add_argument("--no-master", action="store_true", help="Không gộp vào file tổng master_leads.xlsx")
    parser.add_argument("--no-fb-enrich", action="store_true", help="Không mở trực tiếp Fanpage để bổ sung địa chỉ")
    parser.add_argument("--import-file", nargs="+", help="Nạp 1 hoặc nhiều file Excel/CSV cũ để tránh trùng SĐT")
    parser.add_argument("--gui", action="store_true", help="Mở thẳng giao diện đồ họa (GUI)")
    args = parser.parse_args()

    if args.import_file:
        report = import_customer_files(args.import_file, output_dir=OUTPUT_DIR)
        _log_cli(
            f"Đã nạp {len(args.import_file)} file: tìm thấy {report['total_found']} SĐT, "
            f"+{report['added_new']} mới (tổng danh sách nạp: {report['total_imported']}).",
            "success",
        )
        if not args.source and not args.gui:
            return

    if args.gui:
        from gui import launch_gui

        launch_gui()
        return

    if args.source:
        _print_banner()
        keywords = load_keywords(DEFAULT_KEYWORDS_FILE)
        _show_keywords_preview(keywords)
        run_scraping(
            args.source,
            keywords,
            max_results=args.max_results,
            max_pages=args.max_pages,
            headless=args.headless,
            skip_existing=not args.include_existing,
            update_master=not args.no_master,
            enrich_fb_pages=not args.no_fb_enrich,
        )
    else:
        interactive_menu()


if __name__ == "__main__":
    main()
