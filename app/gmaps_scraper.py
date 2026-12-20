# -*- coding: utf-8 -*-
"""
Module cào dữ liệu khách hàng từ Google Maps bằng Playwright.
- Mở trình duyệt Chromium (headless=False để dễ theo dõi)
- Đọc từng từ khóa, tự cuộn danh sách kết quả bên trái đến khi hết hoặc đạt MAX_RESULTS
- Click vào từng địa điểm để bóc tách: Tên cửa hàng, SĐT, Địa chỉ, Link Google Maps
- Độ trễ ngẫu nhiên 1.5s - 3.0s giữa các thao tác để hạn chế bị chặn
"""

from __future__ import annotations

import random
import re
import threading
import time
from typing import Callable, List, Optional
from urllib.parse import quote_plus

from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError, sync_playwright

from utils import normalize_vn_phone, pick_best_vn_phone

# ========================= CẤU HÌNH DỄ CHỈNH =========================
MAX_RESULTS = 60       # Số kết quả tối đa mỗi từ khóa
HEADLESS = False       # False = hiện cửa sổ trình duyệt để theo dõi
DELAY_MIN = 1.5        # Độ trễ tối thiểu (giây)
DELAY_MAX = 3.0        # Độ trễ tối đa (giây)
MAX_STALE_SCROLLS = 5  # Số lần cuộn liên tiếp không có kết quả mới thì dừng
# =====================================================================

LogCallback = Callable[[str, str], None]
LeadCallback = Callable[[dict], None]
KeywordDoneCallback = Callable[[str, List[dict]], None]
CaptchaCallback = Callable[[str], None]


def _default_log(msg: str, level: str = "info") -> None:
    print(f"[{level.upper()}] {msg}")


def _default_captcha_wait(reason: str) -> None:
    print("\n" + "=" * 60)
    print(f"[CẢNH BÁO] {reason}")
    print("Vui lòng tự xử lý trên cửa sổ trình duyệt rồi quay lại đây...")
    input(">>> Nhấn ENTER để tiếp tục chạy: ")
    print("=" * 60 + "\n")


def _human_delay(min_s: float = DELAY_MIN, max_s: float = DELAY_MAX) -> None:
    time.sleep(random.uniform(min_s, max_s))


def _check_stopped(stop_event: Optional[threading.Event]) -> bool:
    return bool(stop_event and stop_event.is_set())


def _is_captcha_page(page: Page) -> bool:
    try:
        url = (page.url or "").lower()
        if "/sorry/" in url:
            return True
        cap_form = page.locator("form#captcha-form").first
        try:
            if cap_form.count() > 0 and cap_form.is_visible(timeout=500):
                return True
        except Exception:
            pass
        if page.locator("div[role='feed'], h1.DUwDvf").count() > 0:
            return False
        recap = page.locator("iframe[src*='recaptcha']").first
        try:
            if recap.count() > 0 and recap.is_visible(timeout=500):
                return True
        except Exception:
            pass
        body_text = (page.locator("body").inner_text(timeout=1500) or "").lower()
        markers = ("unusual traffic", "lưu lượng truy cập bất thường", "i'm not a robot")
        return any(m in body_text for m in markers)
    except Exception:
        return False


def _handle_google_consent(page: Page) -> None:
    """Tự động đóng màn hình đồng ý cookie của Google nếu xuất hiện."""
    try:
        selectors = [
            "button:has-text('Chấp nhận tất cả')",
            "button:has-text('Tôi đồng ý')",
            "button:has-text('Accept all')",
            "button:has-text('Reject all')",
            "form[action*='consent'] button",
        ]
        for sel in selectors:
            btn = page.locator(sel).first
            if btn.count() > 0 and btn.is_visible(timeout=800):
                btn.click(timeout=2000)
                time.sleep(1.0)
                break
    except Exception:
        pass


def _clean_label_prefix(text: str, prefixes: tuple[str, ...]) -> str:
    cleaned = re.sub(r"\s+", " ", (text or "")).strip()
    for p in prefixes:
        if cleaned.lower().startswith(p.lower()):
            cleaned = cleaned[len(p):].strip()
    return cleaned.strip(" :\u200b\u00a0")


def _extract_place_details(page: Page, fallback_url: str = "") -> dict:
    """Bóc tách Tên cửa hàng, SĐT, Địa chỉ, Link Google Maps từ panel chi tiết."""
    name = ""
    phone = ""
    address = ""
    maps_url = fallback_url

    # 1. Tên cửa hàng
    for sel in ("h1.DUwDvf", "h1.fontHeadlineLarge", "div[role='main'] h1"):
        try:
            loc = page.locator(sel).first
            if loc.count() > 0:
                val = (loc.inner_text(timeout=2500) or "").strip()
                if val and val.lower() not in ("kết quả", "results"):
                    name = re.sub(r"\s+", " ", val)
                    break
        except Exception:
            continue

    # 2. Số điện thoại
    phone_candidates: List[str] = []
    for sel in (
        "button[data-item-id^='phone:tel:']",
        "a[href^='tel:']",
        "button[aria-label^='Số điện thoại:']",
        "button[aria-label^='Phone:']",
    ):
        try:
            items = page.locator(sel)
            count = min(items.count(), 3)
            for i in range(count):
                el = items.nth(i)
                data_id = el.get_attribute("data-item-id") or ""
                href = el.get_attribute("href") or ""
                aria = el.get_attribute("aria-label") or ""
                inner = ""
                try:
                    inner = el.inner_text(timeout=1000) or ""
                except Exception:
                    pass

                for raw in (
                    data_id.replace("phone:tel:", ""),
                    href.replace("tel:", ""),
                    aria,
                    inner,
                ):
                    if raw:
                        phone_candidates.append(raw)
        except Exception:
            continue

    for raw in phone_candidates:
        norm = normalize_vn_phone(raw)
        if not norm:
            norm = pick_best_vn_phone(raw)
        if norm:
            phone = norm
            break

    # 3. Địa chỉ
    for sel in (
        "button[data-item-id='address']",
        "button[aria-label^='Địa chỉ:']",
        "button[aria-label^='Address:']",
    ):
        try:
            loc = page.locator(sel).first
            if loc.count() > 0:
                aria = loc.get_attribute("aria-label") or ""
                inner = ""
                try:
                    inner = loc.inner_text(timeout=1000) or ""
                except Exception:
                    pass
                candidate = aria if aria else inner
                address = _clean_label_prefix(candidate, ("Địa chỉ:", "Address:", ""))
                # Bỏ ký tự icon material ở đầu nếu có
                address = re.sub(r"^[\ue000-\uf8ff\s]+", "", address).strip()
                if address:
                    break
        except Exception:
            continue

    # 4. Link Google Maps của địa điểm
    try:
        curr_url = page.url or ""
        if "/maps/place/" in curr_url:
            maps_url = curr_url
    except Exception:
        pass

    return {
        "Tên cửa hàng": name,
        "SĐT": phone,
        "Địa chỉ": address,
        "Nguồn": "Google Maps",
        "Link nguồn": maps_url,
    }


def _scroll_and_collect_links(
    page: Page,
    max_results: int,
    log: LogCallback,
    stop_event: Optional[threading.Event] = None,
) -> List[str]:
    """Cuộn panel kết quả bên trái và thu thập danh sách URL địa điểm."""
    collected: List[str] = []
    seen = set()
    stale_count = 0

    try:
        page.wait_for_selector("div[role='feed'], a[href*='/maps/place/']", timeout=12000)
    except PlaywrightTimeoutError:
        # Trường hợp tìm kiếm ra thẳng 1 địa điểm duy nhất
        if "/maps/place/" in (page.url or ""):
            return [page.url]
        return []

    while len(collected) < max_results and not _check_stopped(stop_event):
        if _is_captcha_page(page):
            break

        prev_count = len(collected)
        try:
            anchors = page.locator("div[role='feed'] a[href*='/maps/place/']")
            count = anchors.count()
            if count == 0:
                anchors = page.locator("a[href*='/maps/place/']")
                count = anchors.count()

            for i in range(count):
                if len(collected) >= max_results:
                    break
                try:
                    href = anchors.nth(i).get_attribute("href") or ""
                    if not href or "/maps/place/" not in href:
                        continue
                    # Dùng phần trước dấu '?' để nhận diện trùng URL tốt hơn
                    base_key = href.split("?")[0]
                    if base_key not in seen:
                        seen.add(base_key)
                        collected.append(href)
                except Exception:
                    continue
        except Exception:
            pass

        if len(collected) >= max_results:
            break

        # Kiểm tra đã cuộn hết danh sách chưa
        try:
            feed = page.locator("div[role='feed']").first
            if feed.count() == 0:
                break
            feed_text = (feed.inner_text(timeout=2000) or "").lower()
            end_markers = (
                "bạn đã đến cuối danh sách",
                "you've reached the end of the list",
            )
            if any(marker in feed_text for marker in end_markers):
                log(f"  Đã cuộn đến cuối danh sách ({len(collected)} địa điểm).", "info")
                break

            # Cuộn xuống đáy danh sách bên trái
            feed.evaluate("el => el.scrollBy(0, el.scrollHeight)")
        except Exception:
            try:
                page.mouse.wheel(0, 2500)
            except Exception:
                pass

        time.sleep(random.uniform(1.3, 2.2))

        if len(collected) == prev_count:
            stale_count += 1
            if stale_count >= MAX_STALE_SCROLLS:
                log(f"  Không thấy thêm kết quả mới sau {MAX_STALE_SCROLLS} lần cuộn.", "info")
                break
        else:
            stale_count = 0

    return collected[:max_results]


def scrape_google_maps(
    keywords: List[str],
    max_results: int = MAX_RESULTS,
    headless: bool = HEADLESS,
    delay_min: float = DELAY_MIN,
    delay_max: float = DELAY_MAX,
    log_callback: Optional[LogCallback] = None,
    on_lead: Optional[LeadCallback] = None,
    on_keyword_done: Optional[KeywordDoneCallback] = None,
    captcha_callback: Optional[CaptchaCallback] = None,
    stop_event: Optional[threading.Event] = None,
) -> List[dict]:
    """
    Hàm chính cào Google Maps cho danh sách từ khóa.
    Trả về danh sách dict lead thô (sẽ được utils.clean_and_dedupe_leads làm sạch).
    """
    log = log_callback or _default_log
    wait_captcha = captcha_callback or _default_captcha_wait
    all_leads: List[dict] = []

    if not keywords:
        log("Không có từ khóa nào để cào Google Maps.", "warning")
        return all_leads

    log(f"Khởi động Google Maps Scraper (tối đa {max_results} kết quả/từ khóa)...", "info")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=headless,
            args=["--disable-blink-features=AutomationControlled", "--start-maximized"],
        )
        context = browser.new_context(
            locale="vi-VN",
            viewport=None if not headless else {"width": 1366, "height": 860},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        try:
            # Mở Google Maps lần đầu
            try:
                page.goto("https://www.google.com/maps?hl=vi", wait_until="domcontentloaded", timeout=30000)
                _handle_google_consent(page)
                _human_delay(1.0, 2.0)
            except Exception as exc:
                log(f"Cảnh báo khi mở trang chủ Google Maps: {exc}", "warning")

            for kw_idx, keyword in enumerate(keywords, start=1):
                if _check_stopped(stop_event):
                    log("Đã dừng theo yêu cầu người dùng.", "warning")
                    break

                log(f"[GMaps {kw_idx}/{len(keywords)}] Đang tìm: '{keyword}'", "info")
                kw_leads: List[dict] = []

                try:
                    search_url = f"https://www.google.com/maps/search/{quote_plus(keyword)}?hl=vi"
                    page.goto(search_url, wait_until="domcontentloaded", timeout=30000)
                    _handle_google_consent(page)
                    _human_delay(delay_min, delay_max)

                    if _is_captcha_page(page):
                        wait_captcha("Google Maps yêu cầu xác minh Captcha.")
                        page.goto(search_url, wait_until="domcontentloaded", timeout=30000)
                        _human_delay(1.5, 2.5)

                    # Kiểm tra trường hợp Google Maps mở thẳng 1 địa điểm duy nhất
                    place_urls = _scroll_and_collect_links(page, max_results, log, stop_event)

                    if not place_urls:
                        if "/maps/place/" in (page.url or ""):
                            place_urls = [page.url]
                        else:
                            log(f"  Không tìm thấy địa điểm nào cho '{keyword}'.", "warning")
                            if on_keyword_done:
                                on_keyword_done(keyword, kw_leads)
                            continue

                    log(f"  Thu thập được {len(place_urls)} link. Bắt đầu bóc tách chi tiết...", "info")

                    for idx, place_url in enumerate(place_urls, start=1):
                        if _check_stopped(stop_event):
                            log("Đã dừng khi đang bóc tách địa điểm.", "warning")
                            break

                        try:
                            # Ưu tiên click trực tiếp link trên feed; nếu lỗi thì mở URL trực tiếp
                            clicked = False
                            try:
                                base_part = place_url.split("?")[0]
                                target_link = page.locator(f"div[role='feed'] a[href^='{base_part}']").first
                                if target_link.count() > 0:
                                    target_link.scroll_into_view_if_needed(timeout=2000)
                                    target_link.click(timeout=3500)
                                    clicked = True
                            except Exception:
                                clicked = False

                            if not clicked:
                                page.goto(place_url, wait_until="domcontentloaded", timeout=20000)

                            _human_delay(delay_min, delay_max)

                            if _is_captcha_page(page):
                                wait_captcha("Google Maps yêu cầu xác minh Captcha.")
                                page.goto(place_url, wait_until="domcontentloaded", timeout=20000)
                                _human_delay(1.5, 2.5)

                            # Chờ tiêu đề chi tiết xuất hiện
                            try:
                                page.wait_for_selector("h1.DUwDvf, h1.fontHeadlineLarge", timeout=6000)
                            except PlaywrightTimeoutError:
                                pass

                            lead = _extract_place_details(page, fallback_url=place_url)
                            if lead["Tên cửa hàng"] or lead["SĐT"]:
                                kw_leads.append(lead)
                                all_leads.append(lead)
                                if on_lead:
                                    on_lead(lead)
                                phone_display = lead["SĐT"] if lead["SĐT"] else "Không có SĐT"
                                log(
                                    f"  [{idx}/{len(place_urls)}] {lead['Tên cửa hàng'] or 'N/A'} | {phone_display}",
                                    "success" if lead["SĐT"] else "muted",
                                )
                            else:
                                log(f"  [{idx}/{len(place_urls)}] Bỏ qua (không đọc được thông tin).", "muted")
                        except Exception as item_exc:
                            log(f"  [{idx}/{len(place_urls)}] Lỗi đọc địa điểm (bỏ qua): {item_exc}", "warning")
                            continue

                except Exception as kw_exc:
                    log(f"  Lỗi với từ khóa '{keyword}': {kw_exc}", "error")

                log(
                    f"[GMaps] Xong '{keyword}': thu {len(kw_leads)} địa điểm "
                    f"({sum(1 for x in kw_leads if x['SĐT'])} có SĐT).",
                    "info",
                )
                if on_keyword_done:
                    on_keyword_done(keyword, kw_leads)

                if kw_idx < len(keywords) and not _check_stopped(stop_event):
                    _human_delay(2.0, 3.5)

        finally:
            try:
                context.close()
                browser.close()
            except Exception:
                pass

    return all_leads
