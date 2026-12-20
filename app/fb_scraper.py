# -*- coding: utf-8 -*-
"""
Module cào dữ liệu Fanpage Facebook an toàn (không cần đăng nhập nick FB).
- Tìm kiếm trên Google với cú pháp: site:facebook.com "<từ khóa>"
- Duyệt 3 - 5 trang kết quả (mặc định 5 trang, dễ chỉnh ở đầu file)
- Dùng Regex bóc tách SĐT Việt Nam và địa chỉ (nếu có) từ tiêu đề / snippet
- Nếu Google hiện Captcha: tạm dừng, thông báo người dùng tự giải trên trình duyệt
  rồi bấm Enter (hoặc nút Tiếp tục trên GUI) để chạy tiếp.
"""

from __future__ import annotations

import random
import re
import threading
import time
from typing import Callable, List, Optional
from urllib.parse import parse_qs, quote_plus, urlparse

from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError, sync_playwright

from utils import extract_address_from_snippet, pick_best_vn_phone

# ========================= CẤU HÌNH DỄ CHỈNH =========================
MAX_PAGES = 5          # Số trang Google tối đa cho mỗi từ khóa (khuyên dùng 3 - 5)
HEADLESS = False       # False = hiện cửa sổ trình duyệt để tự giải Captcha nếu gặp
DELAY_MIN = 2.0        # Độ trễ tối thiểu giữa các trang (giây)
DELAY_MAX = 4.0        # Độ trễ tối đa giữa các trang (giây)
ENRICH_FB_PAGES = True # True = tự mở Fanpage lấy địa chỉ ở hộp Intro & link gốc facebook.com
# =====================================================================

LogCallback = Callable[[str, str], None]
LeadCallback = Callable[[dict], None]
KeywordDoneCallback = Callable[[str, List[dict]], None]
CaptchaCallback = Callable[[str], None]

# Các đường dẫn hệ thống của Facebook không phải Fanpage khách hàng
_IGNORED_FB_PATHS = (
    "/login",
    "/help",
    "/policies",
    "/privacy",
    "/terms",
    "/sharer",
    "/dialog",
    "/recover",
    "/r.php",
    "/reg",
    "/directory",
    "/checkpoint",
    "/legal",
    "/business/help",
)


def _default_log(msg: str, level: str = "info") -> None:
    print(f"[{level.upper()}] {msg}")


def _default_captcha_wait(reason: str) -> None:
    print("\n" + "=" * 62)
    print(f"[CAPTCHA] {reason}")
    print("Hãy tự giải Captcha trên cửa sổ trình duyệt Chromium đang mở.")
    input(">>> Sau khi giải xong và thấy kết quả Google, nhấn ENTER để chạy tiếp: ")
    print("=" * 62 + "\n")


def _human_delay(min_s: float = DELAY_MIN, max_s: float = DELAY_MAX) -> None:
    time.sleep(random.uniform(min_s, max_s))


def _check_stopped(stop_event: Optional[threading.Event]) -> bool:
    return bool(stop_event and stop_event.is_set())


def _handle_google_consent(page: Page) -> None:
    try:
        selectors = [
            "button:has-text('Chấp nhận tất cả')",
            "button:has-text('Tôi đồng ý')",
            "button:has-text('Accept all')",
            "button:has-text('Reject all')",
            "button#L2AGLb",
        ]
        for sel in selectors:
            btn = page.locator(sel).first
            if btn.count() > 0 and btn.is_visible(timeout=800):
                btn.click(timeout=2000)
                time.sleep(1.0)
                break
    except Exception:
        pass


def _is_google_captcha(page: Page, log: Optional[LogCallback] = None) -> bool:
    """
    Chỉ trả về True khi Google thực sự chặn bằng trang Captcha (tránh báo nhầm
    khi Google giữ iframe reCAPTCHA ẩn/badge sau khi đã giải xong và hiện kết quả).
    """
    try:
        # Nếu ĐÃ CÓ kết quả tìm kiếm thật trên màn hình và không còn ở /sorry/ -> qua Captcha!
        url = (page.url or "").lower()
        if "/sorry/" in url or "sorry/index" in url:
            if log:
                log(f"  [Captcha check] URL còn ở /sorry/: {url[:90]}", "muted")
            return True

        try:
            if page.locator("div#search h3, div#rso h3").count() > 0:
                return False
        except Exception:
            pass

        cap_form = page.locator("form#captcha-form").first
        try:
            if cap_form.count() > 0 and cap_form.is_visible(timeout=500):
                if log:
                    log("  [Captcha check] Thấy form#captcha-form hiển thị.", "muted")
                return True
        except Exception:
            pass

        recap = page.locator("iframe[src*='recaptcha']").first
        try:
            if recap.count() > 0 and recap.is_visible(timeout=500):
                if log:
                    log("  [Captcha check] Thấy iframe recaptcha hiển thị.", "muted")
                return True
        except Exception:
            pass

        body_text = (page.locator("body").inner_text(timeout=1500) or "").lower()
        markers = (
            "unusual traffic",
            "lưu lượng truy cập bất thường",
            "không phải người máy",
            "i'm not a robot",
            "our systems have detected",
            "hệ thống của chúng tôi đã phát hiện",
        )
        for m in markers:
            if m in body_text:
                if log:
                    log(f"  [Captcha check] Thấy cảnh báo text: '{m}'", "muted")
                return True
        return False
    except Exception:
        return False


def _unwrap_google_url(href: str) -> str:
    """Giải mã URL chuyển hướng Google (/url?, google.com/url, google.com.vn/url, translate...)."""
    if not href:
        return ""
    try:
        parsed = urlparse(href)
        host = (parsed.netloc or "").lower()
        path = (parsed.path or "").lower()
        if path in ("/url", "/goto", "/translate") or ("google." in host and path.startswith(("/url", "/goto", "/translate"))):
            qs = parse_qs(parsed.query)
            for key in ("q", "url", "u", "dest"):
                vals = qs.get(key)
                if vals and vals[0] and ("facebook.com" in vals[0] or "fb.com" in vals[0]):
                    return vals[0]
            for key in ("q", "url", "u"):
                vals = qs.get(key)
                if vals and vals[0] and vals[0].lower().startswith(("http://", "https://")):
                    return vals[0]
        # Trường hợp link bất kỳ chứa tham số url=/q=/u= trỏ về facebook.com
        if "facebook.com" not in host and "fb.com" not in host and parsed.query:
            qs = parse_qs(parsed.query)
            for key in ("q", "url", "u"):
                vals = qs.get(key)
                if vals and vals[0] and ("facebook.com" in vals[0] or "fb.com" in vals[0]):
                    return vals[0]
    except Exception:
        pass
    return href


def _is_valid_fb_page_url(url: str) -> bool:
    if not url:
        return False
    try:
        parsed = urlparse(url)
        host = (parsed.netloc or "").lower()
        path = (parsed.path or "").lower()
        if "facebook.com" not in host and "fb.com" not in host:
            return False
        if not path or path == "/":
            return False
        for bad in _IGNORED_FB_PATHS:
            if path.startswith(bad):
                return False
        return True
    except Exception:
        return False


def _clean_fanpage_title(raw_title: str) -> str:
    """Làm sạch tiêu đề kết quả Google để lấy tên Fanpage gọn gàng."""
    title = re.sub(r"\s+", " ", (raw_title or "")).strip()
    # Bỏ số thông báo ở đầu như "(3) "
    title = re.sub(r"^\(\d+\+?\)\s*", "", title)
    # Bỏ hậu tố "| Facebook", "- Facebook", "'s post"...
    title = re.sub(r"\s*[|\-–—•·]\s*Facebook\s*$", "", title, flags=re.IGNORECASE)
    title = re.sub(r"\s*\|\s*[^|]*Facebook.*$", "", title, flags=re.IGNORECASE)
    title = re.sub(r"\s*[-–—]\s*Trang chủ.*$", "", title, flags=re.IGNORECASE)
    title = re.sub(r"'s\s+post\s*$", "", title, flags=re.IGNORECASE)
    return title.strip(" -|–—•·.")


_GENERIC_POST_TITLES = (
    "other posts",
    "các bài viết khác",
    "more results",
    "xem thêm",
    "bài viết",
    "facebook",
    "trang chủ",
)

# Các từ khóa nhận diện hội nhóm / tuyển dụng / chợ mua bán / hỏi đáp (KHÔNG phải Fanpage cửa hàng)
_JUNK_GROUP_NAME_RE = re.compile(
    r"(?:\bviệc\s*làm\b|\btuyển\s*dụng\b|\btìm\s*việc\b|\bthanh\s*lý\b|\btrao\s*đổi\b|"
    r"\bmua\s*bán\b|\brao\s*vặt\b|\bchợ\s+[^|]{2,}|\bgiao\s*lưu\b|\bhọc\s*hỏi\b|"
    r"\bchia\s*sẻ\s*kinh\s*nghiệm\b|\bkcn\b|\btâm\s*sự\b|\bcộng\s*đồng\b|"
    r"\bquán\s+.{0,15}\s+đẹp\b|\breview\s+|\bđịa\s*điểm\s+|\bcó\s+quán\s+.+\s+nào\b|"
    r"\bcho\s+(?:e|em|mình)\s+hỏi\b|\bai\s+biết\b|\bbài\s*học\s+sau\b)",
    re.IGNORECASE,
)

_CAPTION_HINT_RE = re.compile(
    r"(?:^cho\s+(?:e|em|mình)\s+hỏi|^lưu\s+lại|^ai\s+biết|^có\s+anh\s+em\s+nào|"
    r"^review\s+|^hôm\s+nay|^mời\s+bạn|^ghé\s+ngay|^ra\s+mắt\s+sản\s+phẩm|nơi\s+mỗi\s+đường)",
    re.IGNORECASE,
)


def _is_junk_fb_lead(title: str, page_name: str, url: str) -> bool:
    """Loại bỏ hội nhóm việc làm, chợ mua bán, thanh lý đồ cũ, hỏi đáp... để chỉ giữ Fanpage quán thật."""
    low_url = (url or "").lower()
    if "/groups/" in low_url or "/marketplace/" in low_url:
        return True

    combined = f"{title} {page_name}".strip()
    if _JUNK_GROUP_NAME_RE.search(combined):
        return True

    return False


def _extract_page_name_from_cite(cite_text: str, full_text: str) -> str:
    """Lấy tên Fanpage thật từ nhãn 'Facebook · <Tên Page>' trên Google."""
    for source in (cite_text, "\n".join((full_text or "").splitlines()[:3])):
        if not source:
            continue
        m = re.search(r"Facebook\s*[·•›]\s*([^\n›|]+)", source, flags=re.IGNORECASE)
        if m:
            candidate = _clean_fanpage_title(m.group(1))
            if candidate and candidate.lower() not in _GENERIC_POST_TITLES and len(candidate) >= 3:
                return candidate
    return ""


def _pick_best_fb_title(raw_title: str, cite_text: str, full_text: str) -> str:
    """Ưu tiên tên Fanpage thật thay vì caption bài viết / 'Other posts'."""
    cleaned_h3 = _clean_fanpage_title(raw_title)
    page_name = _extract_page_name_from_cite(cite_text, full_text)

    if not cleaned_h3 or cleaned_h3.lower() in _GENERIC_POST_TITLES:
        return page_name or cleaned_h3

    is_caption = (
        len(cleaned_h3) > 48
        or bool(_CAPTION_HINT_RE.search(cleaned_h3))
        or cleaned_h3.endswith("...")
        or (":" in cleaned_h3[:35] and len(cleaned_h3) > 35)
    )
    if is_caption and page_name:
        return page_name

    if len(cleaned_h3) < 4 and page_name:
        return page_name

    return cleaned_h3


def _is_google_goto_url(url: str) -> bool:
    if not url:
        return False
    try:
        parsed = urlparse(url)
        host = (parsed.netloc or "").lower()
        path = (parsed.path or "").lower()
        return "google." in host and path.startswith("/goto")
    except Exception:
        return False


def _is_facebook_card(item: dict, unwrapped_url: str) -> bool:
    """
    Xác định kết quả có thực sự thuộc Facebook hay không,
    hỗ trợ cả trường hợp Google 2026 mã hóa href thành google.com/goto?url=CAES...
    """
    if _is_valid_fb_page_url(unwrapped_url):
        return True

    if _is_google_goto_url(unwrapped_url) or _is_google_goto_url(item.get("href", "")):
        raw_title = (item.get("title") or "").lower()
        cite_text = (item.get("cite_text") or "").lower()
        full_text = (item.get("full_text") or "").lower()
        head_lines = "\n".join(full_text.splitlines()[:4])
        # Loại trừ rõ các trang không phải Facebook (Wiktionary, YouTube, TikTok...)
        if any(bad in cite_text for bad in ("wiktionary", "wikipedia", "youtube", "tiktok", "instagram", "shopee", "lazada")):
            return False
        if "facebook" in cite_text or "fb.com" in cite_text:
            return True
        if "facebook" in head_lines or "facebook" in raw_title:
            return True
    return False


def _extract_serp_leads(page: Page, log: Optional[LogCallback] = None) -> List[dict]:
    """
    Bóc tách danh sách Fanpage/bài viết Facebook từ 1 trang kết quả Google.
    Hỗ trợ cả link facebook.com trực tiếp lẫn link mã hóa mới google.com/goto?url=CAES...
    """
    results: List[dict] = []
    seen_keys = set()

    try:
        raw_items = page.evaluate(
            """() => {
                function bestCard(startEl, fallbackText) {
                    let card = startEl;
                    let bestText = fallbackText || '';
                    for (let step = 0; step < 9; step++) {
                        if (!card.parentElement) break;
                        const parent = card.parentElement;
                        if (parent.id === 'rso' || parent.id === 'search' || parent.tagName === 'BODY') break;
                        if (parent.querySelectorAll('h3').length > 1) break;
                        const pText = (parent.innerText || '').trim();
                        if (pText.length > 2200) break;
                        card = parent;
                        if (pText.length > bestText.length) {
                            bestText = pText;
                        }
                    }
                    const citeEl = card.querySelector('cite, span.VuuXrf, div.TbwUpd');
                    const citeText = citeEl ? (citeEl.innerText || '').trim() : '';
                    // Tìm xem trong card có link facebook.com gốc không (trường hợp h3 là /goto)
                    const fbA = card.querySelector('a[href*="facebook.com"], a[href*="fb.com"]');
                    let directFb = '';
                    if (fbA) {
                        const fh = fbA.getAttribute('href') || fbA.href || '';
                        if (!fh.includes('/search?') && !fh.includes('ServiceLogin') && !fh.includes('accounts.google')) {
                            directFb = fh;
                        }
                    }
                    return { bestText, citeText, directFb };
                }

                function scan(root) {
                    const out = [];
                    const seenEl = new Set();

                    // Cách 1: Duyệt từng thẻ h3 (kết quả chính trên Google)
                    const headings = root.querySelectorAll('h3');
                    for (const h3 of headings) {
                        let a = h3.closest('a[href]');
                        if (!a && h3.parentElement) {
                            a = h3.parentElement.querySelector('a[href]');
                        }
                        if (!a) {
                            let node = h3.parentElement;
                            for (let s = 0; s < 4 && node; s++) {
                                const foundA = node.querySelector('a[href*="facebook.com"], a[href*="fb.com"], a[href*="/goto"], a[href*="/url?"]');
                                if (foundA) { a = foundA; break; }
                                node = node.parentElement;
                            }
                        }
                        if (!a) continue;
                        seenEl.add(a);
                        const rawAttr = a.getAttribute('href') || '';
                        const resolved = a.href || rawAttr;
                        const titleText = (h3.innerText || '').trim();
                        const info = bestCard(h3, titleText);
                        out.push({
                            href: rawAttr.startsWith('http') ? rawAttr : resolved,
                            raw_attr: rawAttr,
                            direct_fb: info.directFb,
                            cite_text: info.citeText,
                            title: titleText,
                            has_h3: true,
                            full_text: info.bestText
                        });
                    }

                    // Cách 2: Dự phòng duyệt mọi thẻ a[href] chứa facebook.com / fb.com
                    const anchors = root.querySelectorAll('a[href]');
                    for (const a of anchors) {
                        if (seenEl.has(a)) continue;
                        const rawAttr = a.getAttribute('href') || '';
                        const resolved = a.href || rawAttr;
                        const check = (rawAttr + ' ' + resolved).toLowerCase();
                        if (check.includes('accounts.google') || check.includes('/search?') || check.includes('travel/flights') || check.includes('google.com/finance')) continue;
                        if (!check.includes('facebook.com') && !check.includes('fb.com')) continue;

                        const titleText = (a.innerText || '').trim();
                        if (!titleText || titleText.length < 3) continue;
                        const info = bestCard(a, titleText);
                        out.push({
                            href: rawAttr.startsWith('http') ? rawAttr : resolved,
                            raw_attr: rawAttr,
                            direct_fb: info.directFb,
                            cite_text: info.citeText,
                            title: titleText,
                            has_h3: false,
                            full_text: info.bestText
                        });
                    }
                    return out;
                }

                const primary = document.querySelector('div#rso') || document.querySelector('div#search');
                let items = primary ? scan(primary) : [];
                if (items.length === 0) {
                    items = scan(document.body);
                }
                return items;
            }"""
        )
    except Exception as exc:
        if log:
            log(f"  [Lỗi JS đọc trang Google]: {exc}", "error")
        raw_items = []

    raw_items.sort(key=lambda x: (0 if x.get("has_h3") else 1))

    for item in raw_items:
        try:
            direct_fb = _unwrap_google_url(item.get("direct_fb", ""))
            primary_url = _unwrap_google_url(item.get("href", ""))
            if not primary_url:
                primary_url = _unwrap_google_url(item.get("raw_attr", ""))

            # Ưu tiên URL facebook.com gốc nếu tìm thấy trong cùng card
            if _is_valid_fb_page_url(direct_fb):
                url = direct_fb
            else:
                url = primary_url

            if not _is_facebook_card(item, url):
                continue

            # Nếu là link google.com/goto?url=CAES... thì PHẢI giữ nguyên query để không bị gộp trùng hết về 1 link!
            if _is_google_goto_url(url):
                dedupe_key = url.lower()
            else:
                dedupe_key = url.split("?")[0].rstrip("/").lower()

            if dedupe_key in seen_keys:
                continue
            seen_keys.add(dedupe_key)

            raw_title = (item.get("title") or "").strip()
            cite_text = (item.get("cite_text") or "").strip()
            full_text = (item.get("full_text") or "").strip()
            page_name = _extract_page_name_from_cite(cite_text, full_text)
            title = _pick_best_fb_title(raw_title, cite_text, full_text)

            # Bỏ qua kết quả rác kiểu "Other posts", nhóm tuyển dụng, chợ mua bán, thanh lý...
            if title.lower() in _GENERIC_POST_TITLES:
                continue
            if _is_junk_fb_lead(title, page_name, url):
                continue

            phone = pick_best_vn_phone(f"{raw_title} {full_text}")
            snippet_only = full_text.replace(raw_title, " ", 1)
            address = extract_address_from_snippet(snippet_only)

            results.append(
                {
                    "Tên cửa hàng": title,
                    "SĐT": phone,
                    "Địa chỉ": address,
                    "Nguồn": "Facebook",
                    "Link nguồn": url,
                }
            )
        except Exception:
            continue

    if not results and raw_items and log:
        samples = [
            f"{(it.get('title') or '')[:28]} | cite={(it.get('cite_text') or '')[:25]} -> {(it.get('href') or '')[:65]}"
            for it in raw_items[:4]
        ]
        log(f"  [Chẩn đoán lọc URL] Có {len(raw_items)} mục thô nhưng bị lọc hết. Mẫu: {samples}", "warning")

    return results


_FB_INTRO_NOISE_RE = re.compile(
    r"^(?:intro|giới\s*thiệu|page\b|trang\b|always\s*open|luôn\s*mở\s*cửa|"
    r"open\s*now|đang\s*mở\s*cửa|closed\s*now|đã\s*đóng\s*cửa|not\s*yet\s*rated|"
    r"chưa\s*đánh\s*giá|see\s*all|xem\s*tất\s*cả|posts?|about|reels?|photos?|"
    r"followers?|following|người\s*theo\s*dõi|lượt\s*thích|price\s*range|mức\s*giá)",
    re.IGNORECASE,
)

_FB_ADDR_HINT_RE = re.compile(
    r"(?:vietnam|việt\s*nam|da\s*nang|đà\s*nẵng|ho\s*chi\s*minh|hồ\s*chí\s*minh|hcm|"
    r"ha\s*noi|hà\s*nội|can\s*tho|cần\s*thơ|hai\s*phong|hải\s*phòng|vung\s*tau|vũng\s*tàu|"
    r"ba\s*ria|bà\s*rịa|hue|huế|binh\s*duong|bình\s*dương|dong\s*nai|đồng\s*nai|"
    r"nha\s*trang|da\s*lat|đà\s*lạt|ward|district|phường|quận|huyện|đường|phố|số\s+\d|street|,)",
    re.IGNORECASE,
)


def _clean_fb_canonical_url(url: str) -> str:
    """Làm gọn URL facebook.com, bỏ tracking query rác như ?__cft__... / ?mibextid=..."""
    if not url:
        return ""
    try:
        parsed = urlparse(url)
        host = (parsed.netloc or "").lower()
        if "facebook.com" not in host and "fb.com" not in host:
            return url
        clean_path = parsed.path or "/"
        # Giữ tham số id= nếu là profile.php?id=...
        if "profile.php" in clean_path.lower():
            qs = parse_qs(parsed.query)
            pid = qs.get("id")
            if pid:
                return f"https://www.facebook.com/profile.php?id={pid[0]}"
        return f"https://www.facebook.com{clean_path}"
    except Exception:
        return url


def _extract_intro_info_from_text(body_text: str) -> tuple[str, str]:
    """
    Bóc tách (địa_chỉ, SĐT) từ nội dung hộp Intro / Giới thiệu công khai của Fanpage Facebook.
    """
    if not body_text:
        return "", ""

    lines = [re.sub(r"\s+", " ", ln).strip() for ln in body_text.splitlines()]
    lines = [ln for ln in lines if ln]

    # Khoanh vùng sau tiêu đề "Intro" / "Giới thiệu" để tránh bắt nhầm bài viết thường
    intro_lines: List[str] = []
    for i, ln in enumerate(lines):
        if ln.lower() in ("intro", "giới thiệu"):
            intro_lines = lines[i + 1 : i + 25]
            break

    if not intro_lines:
        return "", ""

    addr = ""
    phone = ""
    for ln in intro_lines:
        low = ln.lower()
        # Dừng nếu đã trượt sang khu vực ảnh/bài viết bên cạnh
        if low in ("photos", "ảnh", "posts", "bài viết", "featured", "đáng chú ý", "see all photos"):
            break
        if _FB_INTRO_NOISE_RE.search(ln):
            continue

        # Bắt SĐT trong hộp Intro
        if not phone:
            cand_phone = pick_best_vn_phone(ln)
            if cand_phone and re.fullmatch(r"[\d\s.\-+()]+", ln.replace("Tel:", "").replace("tel:", "").strip()):
                phone = cand_phone
                continue

        # Bắt địa chỉ trong hộp Intro (VD: "11 Trần Thị Lí, Da Nang, Vietnam")
        if not addr and len(ln) >= 10 and len(ln) <= 140:
            if "@" in ln or ln.startswith("http") or "www." in low:
                continue
            if re.search(r"\d", ln) and _FB_ADDR_HINT_RE.search(ln) and "," in ln:
                # Loại bỏ nếu chỉ là số điện thoại
                if not re.fullmatch(r"[\d\s.\-+()]+", ln):
                    addr = ln.strip(" .,-•·")

    return addr, phone


def _dismiss_fb_login_modal(fb_page: Page) -> None:
    """Đóng popup nhắc đăng nhập che màn hình (nếu nút Close hiển thị)."""
    for sel in (
        "div[role='dialog'] div[aria-label='Close']",
        "div[role='dialog'] div[aria-label='Đóng']",
        "div[aria-label='Close']",
        "div[aria-label='Đóng']",
    ):
        try:
            btn = fb_page.locator(sel).first
            if btn.count() > 0 and btn.is_visible(timeout=600):
                btn.click(timeout=1500)
                time.sleep(0.5)
                break
        except Exception:
            continue


def _enrich_fb_leads_from_pages(
    context,
    leads: List[dict],
    log: LogCallback,
    on_updated: Optional[Callable[[], None]] = None,
    stop_event: Optional[threading.Event] = None,
) -> None:
    """
    Với các lead Facebook có SĐT nhưng thiếu Địa chỉ (hoặc còn link google.com/goto),
    tự động mở Fanpage công khai (không đăng nhập) để lấy:
    - Link gốc https://www.facebook.com/...
    - Địa chỉ trong hộp Intro / Giới thiệu
    - SĐT mới nhất trên hộp Intro (nếu có)
    """
    targets = [
        ld for ld in leads
        if ld.get("SĐT") and (not ld.get("Địa chỉ") or _is_google_goto_url(ld.get("Link nguồn", "")))
    ]
    if not targets:
        return

    log(f"[FB Intro] Đang mở {len(targets)} Fanpage để bổ sung địa chỉ & link gốc...", "info")
    fb_page = context.new_page()
    try:
        for idx, lead in enumerate(targets, start=1):
            if _check_stopped(stop_event):
                log("Đã dừng bổ sung Fanpage theo yêu cầu.", "warning")
                break

            src_url = lead.get("Link nguồn", "")
            if not src_url.startswith("http"):
                continue

            try:
                fb_page.goto(src_url, wait_until="domcontentloaded", timeout=22000)
                time.sleep(random.uniform(2.0, 3.2))

                curr_url = (fb_page.url or "").strip()
                low_url = curr_url.lower()
                if any(blk in low_url for blk in ("/login", "/checkpoint", "/recover")):
                    log(f"  [{idx}/{len(targets)}] Bỏ qua (Facebook yêu cầu đăng nhập): {lead['Tên cửa hàng'][:35]}", "muted")
                    continue

                if "facebook.com" in low_url or "fb.com" in low_url:
                    clean_url = _clean_fb_canonical_url(curr_url)
                    if clean_url:
                        lead["Link nguồn"] = clean_url

                _dismiss_fb_login_modal(fb_page)
                time.sleep(0.5)

                # Chỉ đọc phần Intro nếu trang vẫn còn đang hiển thị nội dung Fanpage
                body_text = ""
                try:
                    body_text = fb_page.locator("body").inner_text(timeout=4000) or ""
                except Exception:
                    body_text = ""

                intro_addr, intro_phone = _extract_intro_info_from_text(body_text)

                # Fallback từ thẻ meta description nếu Intro không khớp
                if not intro_addr:
                    try:
                        meta_desc = fb_page.locator("meta[name='description']").first.get_attribute("content") or ""
                        intro_addr = extract_address_from_snippet(meta_desc)
                    except Exception:
                        pass

                updates = []
                if intro_addr and not lead.get("Địa chỉ"):
                    lead["Địa chỉ"] = intro_addr
                    updates.append(f"ĐC: {intro_addr[:42]}")
                if intro_phone and intro_phone != lead.get("SĐT"):
                    old_p = lead["SĐT"]
                    lead["SĐT"] = intro_phone
                    updates.append(f"SĐT: {old_p}→{intro_phone}")
                if updates:
                    log(
                        f"  [{idx}/{len(targets)}] ✓ {lead['Tên cửa hàng'][:30]} | {' | '.join(updates)}",
                        "success",
                    )
                else:
                    log(
                        f"  [{idx}/{len(targets)}] Đã cập nhật link gốc: {lead['Tên cửa hàng'][:35]}",
                        "muted",
                    )
                if on_updated:
                    on_updated()
            except Exception as exc:
                log(f"  [{idx}/{len(targets)}] Lỗi mở Fanpage (bỏ qua): {str(exc)[:80]}", "warning")
                continue

            if idx < len(targets) and not _check_stopped(stop_event):
                _human_delay(1.5, 2.8)
    finally:
        try:
            fb_page.close()
        except Exception:
            pass


def scrape_facebook_via_google(
    keywords: List[str],
    max_pages: int = MAX_PAGES,
    headless: bool = HEADLESS,
    delay_min: float = DELAY_MIN,
    delay_max: float = DELAY_MAX,
    enrich_fb_pages: bool = ENRICH_FB_PAGES,
    log_callback: Optional[LogCallback] = None,
    on_lead: Optional[LeadCallback] = None,
    on_keyword_done: Optional[KeywordDoneCallback] = None,
    on_enrich_update: Optional[Callable[[], None]] = None,
    captcha_callback: Optional[CaptchaCallback] = None,
    stop_event: Optional[threading.Event] = None,
) -> List[dict]:
    """
    Hàm chính cào Fanpage Facebook thông qua Google Search (không cần login FB).
    """
    log = log_callback or _default_log
    wait_captcha = captcha_callback or _default_captcha_wait
    all_leads: List[dict] = []

    if not keywords:
        log("Không có từ khóa nào để cào Facebook.", "warning")
        return all_leads

    log(f"Khởi động Facebook Scraper (qua Google, tối đa {max_pages} trang/từ khóa)...", "info")

    profile_dir = __import__("pathlib").Path(__file__).resolve().parent / "browser_profile"

    with sync_playwright() as p:
        browser = None
        context = None
        try:
            # Dùng profile cố định để giữ cookie Google giữa các lần chạy (giảm hỏi lại Captcha)
            profile_dir.mkdir(parents=True, exist_ok=True)
            context = p.chromium.launch_persistent_context(
                user_data_dir=str(profile_dir),
                headless=headless,
                locale="vi-VN",
                viewport=None if not headless else {"width": 1366, "height": 860},
                args=["--disable-blink-features=AutomationControlled", "--start-maximized"],
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/131.0.0.0 Safari/537.36"
                ),
            )
        except Exception:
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
        page = context.pages[0] if context.pages else context.new_page()

        try:
            for kw_idx, keyword in enumerate(keywords, start=1):
                if _check_stopped(stop_event):
                    log("Đã dừng theo yêu cầu người dùng.", "warning")
                    break

                query = f"site:facebook.com {keyword} -inurl:groups -inurl:watch -inurl:gaming"
                log(f"[FB {kw_idx}/{len(keywords)}] Đang tìm: {query}", "info")
                kw_leads: List[dict] = []

                try:
                    search_url = f"https://www.google.com/search?q={quote_plus(query)}&hl=vi&gl=vn"
                    page.goto(search_url, wait_until="domcontentloaded", timeout=30000)
                    _handle_google_consent(page)
                    _human_delay(delay_min, delay_max)

                    for page_num in range(1, max_pages + 1):
                        if _check_stopped(stop_event):
                            log("Đã dừng theo yêu cầu người dùng.", "warning")
                            break

                        # Kiểm tra Captcha (sau khi người dùng bấm Tiếp tục sẽ đợi redirect tối đa 6s)
                        while _is_google_captcha(page, log=log) and not _check_stopped(stop_event):
                            log(f"  Phát hiện Google Captcha ở trang {page_num}!", "warning")
                            wait_captcha(
                                f"Google hiện Captcha khi tìm '{keyword}' (trang {page_num})."
                            )
                            if _check_stopped(stop_event):
                                break
                            log("  Đang kiểm tra kết quả sau khi giải Captcha...", "muted")
                            # Chờ Google redirect xong từ /sorry/ về trang kết quả tìm kiếm
                            try:
                                page.wait_for_selector("div#search h3, div#rso h3", timeout=6000)
                            except PlaywrightTimeoutError:
                                pass
                            time.sleep(0.8)

                        if _check_stopped(stop_event):
                            break

                        try:
                            page.wait_for_selector("div#search h3, div#rso h3", timeout=7000)
                        except PlaywrightTimeoutError:
                            # Kiểm tra lại xem có phải captcha vừa xuất hiện muộn không
                            if _is_google_captcha(page):
                                continue
                            # Fallback: chờ ít nhất khung #search/#rso
                            try:
                                page.wait_for_selector("div#search, div#rso", timeout=3000)
                            except PlaywrightTimeoutError:
                                log(f"  Trang {page_num}: không thấy khung kết quả Google.", "warning")
                                break

                        page_leads = _extract_serp_leads(page, log=log)
                        with_phone = sum(1 for item in page_leads if item["SĐT"])
                        log(
                            f"  Trang {page_num}/{max_pages}: tìm thấy {len(page_leads)} Fanpage "
                            f"({with_phone} có SĐT).",
                            "info",
                        )
                        if len(page_leads) == 0:
                            try:
                                diag = page.evaluate(
                                    """() => ({
                                        url: location.href,
                                        title: document.title,
                                        has_search: !!document.querySelector('#search'),
                                        has_rso: !!document.querySelector('#rso'),
                                        h3_count: document.querySelectorAll('h3').length,
                                        total_a: document.querySelectorAll('a[href]').length,
                                        fb_a: Array.from(document.querySelectorAll('a[href]')).filter(a => (a.href||'').includes('facebook.com')).length
                                    })"""
                                )
                                log(
                                    f"  [Chẩn đoán FB] title='{diag['title'][:50]}' | #search={diag['has_search']} "
                                    f"#rso={diag['has_rso']} | h3={diag['h3_count']} | "
                                    f"link_fb={diag['fb_a']}/{diag['total_a']}",
                                    "warning",
                                )
                            except Exception:
                                pass

                        for lead in page_leads:
                            kw_leads.append(lead)
                            all_leads.append(lead)
                            if on_lead:
                                on_lead(lead)
                            if lead["SĐT"]:
                                log(
                                    f"    + {lead['Tên cửa hàng'][:45]} | {lead['SĐT']}",
                                    "success",
                                )

                        if page_num >= max_pages:
                            break

                        # Chuyển sang trang kết quả tiếp theo
                        next_btn = page.locator("a#pnnext").first
                        if next_btn.count() > 0 and next_btn.is_visible(timeout=2000):
                            try:
                                next_btn.click(timeout=5000)
                                page.wait_for_load_state("domcontentloaded", timeout=15000)
                                _human_delay(delay_min, delay_max)
                            except Exception:
                                next_url = f"{search_url}&start={page_num * 10}"
                                page.goto(next_url, wait_until="domcontentloaded", timeout=25000)
                                _human_delay(delay_min, delay_max)
                        else:
                            log("  Đã hết trang kết quả Google cho từ khóa này.", "info")
                            break

                except Exception as kw_exc:
                    log(f"  Lỗi với từ khóa '{keyword}': {kw_exc}", "error")

                log(
                    f"[FB] Xong '{keyword}': thu {len(kw_leads)} Fanpage "
                    f"({sum(1 for x in kw_leads if x['SĐT'])} có SĐT).",
                    "info",
                )
                if on_keyword_done:
                    on_keyword_done(keyword, kw_leads)

                if kw_idx < len(keywords) and not _check_stopped(stop_event):
                    _human_delay(2.5, 4.5)

            if enrich_fb_pages and all_leads and not _check_stopped(stop_event):
                _enrich_fb_leads_from_pages(
                    context,
                    all_leads,
                    log=log,
                    on_updated=on_enrich_update,
                    stop_event=stop_event,
                )

        finally:
            try:
                if context is not None:
                    context.close()
                if browser is not None:
                    browser.close()
            except Exception:
                pass

    return all_leads
