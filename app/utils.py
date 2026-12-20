# -*- coding: utf-8 -*-
"""
DataSniper - Tiện ích xử lý dữ liệu:
- Chuẩn hóa và trích xuất số điện thoại Việt Nam
- Trích xuất địa chỉ cơ bản từ mô tả Google (Facebook snippet)
- Lọc rác, xóa trùng lặp theo SĐT (giữ dòng đầy đủ thông tin hơn)
- Xuất file Excel (.xlsx) định dạng đẹp (cột SĐT dạng Text) & CSV (utf-8-sig)
- Auto-save sau mỗi từ khóa
"""

from __future__ import annotations

import os
import re
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Iterable, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT_COLUMNS = ["Tên cửa hàng", "SĐT", "Địa chỉ", "Nguồn", "Link nguồn"]
MASTER_COLUMNS = [
    "Tên cửa hàng",
    "SĐT",
    "Địa chỉ",
    "Nguồn",
    "Link nguồn",
    "Ngày cào",
    "Trạng thái gọi",
    "Ghi chú",
]
CALL_STATUS_OPTIONS = ["Chưa gọi", "Đã gọi", "Hẹn lại", "Chốt", "Không nhu cầu"]
DEFAULT_CALL_STATUS = "Chưa gọi"
BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent if BASE_DIR.name.lower() == "app" else BASE_DIR
OUTPUT_DIR = ROOT_DIR / "output"
DEFAULT_KEYWORDS_FILE = BASE_DIR / "keywords.txt"
MASTER_STEM = "master_leads"
IMPORTED_BLACKLIST_NAME = "imported_blacklist.csv"

# Regex tìm ứng viên số điện thoại Việt Nam trong văn bản tự do
# Hỗ trợ định dạng: 0901 234 567, 090.123.4567, 090-123-4567, +84 90 123 4567,
# 84901234567, (028) 3823 4567, 028.3823.4567...
_VN_PHONE_CANDIDATE_RE = re.compile(
    r"(?<!\d)"
    r"(?:(?:\+|00)?84[\s.\-()]?0?|0)"
    r"(?:\(?\d{1,3}\)?[\s.\-]?)"
    r"(?:\d[\s.\-]?){6,9}\d"
    r"(?!\d)"
)

# Regex kiểm tra SĐT Việt Nam sau khi đã làm sạch về chỉ chữ số bắt đầu bằng 0
_VALID_MOBILE_RE = re.compile(r"^0[35789]\d{8}$")
_VALID_LANDLINE_RE = re.compile(r"^02\d{8,9}$")


def normalize_vn_phone(raw_phone: str) -> Optional[str]:
    """
    Chuẩn hóa SĐT Việt Nam:
    - Xóa khoảng trắng, dấu chấm, gạch ngang, ngoặc đơn...
    - Đổi +84 / 0084 / 84 ở đầu thành 0 (xử lý cả trường hợp +840...)
    - Chỉ giữ:
        * Di động 10 số bắt đầu bằng 03, 05, 07, 08, 09
        * Số bàn bắt đầu bằng 02 (10 hoặc 11 số)
    Trả về chuỗi SĐT chuẩn (ví dụ '0901234567') hoặc None nếu không hợp lệ.
    """
    if not raw_phone:
        return None

    text = str(raw_phone).strip()
    if text.lower().startswith("tel:"):
        text = text[4:].strip()

    # Giữ lại dấu + ở đầu để nhận diện +84, loại bỏ các ký tự phân tách khác
    has_plus = text.startswith("+")
    digits = re.sub(r"\D", "", text)
    if not digits:
        return None

    if has_plus and digits.startswith("84"):
        digits = "0" + digits[2:]
    elif digits.startswith("0084"):
        digits = "0" + digits[4:]
    elif digits.startswith("84") and len(digits) in (11, 12, 13):
        digits = "0" + digits[2:]

    # Xử lý trường hợp hiếm gặp như "+84 090..." -> "0090..."
    if digits.startswith("00"):
        digits = "0" + digits.lstrip("0")

    # Loại bỏ các chuỗi số lặp vô nghĩa như 0999999999 hoặc 0200000000
    if len(set(digits[2:])) <= 1:
        return None

    if _VALID_MOBILE_RE.match(digits) or _VALID_LANDLINE_RE.match(digits):
        return digits

    return None


def extract_vn_phones(text: str) -> List[str]:
    """Trích xuất tất cả SĐT Việt Nam hợp lệ xuất hiện trong một đoạn văn bản."""
    if not text:
        return []

    found: List[str] = []
    seen = set()

    # Chuẩn hóa ký tự khoảng trắng đặc biệt (nbsp, narrow nbsp, etc.)
    cleaned_text = re.sub(r"[\u00a0\u200b\u202f\u2009]", " ", str(text))

    for match in _VN_PHONE_CANDIDATE_RE.finditer(cleaned_text):
        candidate = match.group(0)
        normalized = normalize_vn_phone(candidate)
        if normalized and normalized not in seen:
            seen.add(normalized)
            found.append(normalized)

    return found


def pick_best_vn_phone(text: str) -> str:
    """
    Chọn SĐT tốt nhất từ đoạn văn bản (ưu tiên SĐT di động 10 số hơn số bàn).
    Trả về chuỗi rỗng nếu không tìm thấy.
    """
    phones = extract_vn_phones(text)
    if not phones:
        return ""
    for phone in phones:
        if _VALID_MOBILE_RE.match(phone):
            return phone
    return phones[0]


# Các mẫu nhận diện địa chỉ Việt Nam trong snippet Google
_ADDR_LABEL_RE = re.compile(
    r"(?:Địa\s*chỉ|Đ/c|ĐC|Address|Add|CS\s*1|CN\s*1|Cơ\s*sở\s*1|Showroom)"
    r"\s*[:\-–.]\s*([^|\n•·]{8,160})",
    re.IGNORECASE,
)
_ADDR_INLINE_RE = re.compile(
    r"((?:\d+[A-Za-z0-9/\-]*\s+)?(?:đường\s+|phố\s+|hẻm\s+|ngõ\s+|số\s+|lô\s+|tầng\s+)?"
    r"(?:[^.,;|\n•·]{2,45},\s*){1,3}"
    r"(?:P\.|Phường|Xã|TT\.|Thị\s*trấn|Q\.|Quận|H\.|Huyện|TP\.|Tỉnh|Bình\s*Thạnh|Gò\s*Vấp|"
    r"Thủ\s*Đức|Tân\s*Bình|Tân\s*Phú|Phú\s*Nhuận|Bình\s*Tân|Hà\s*Nội|Đà\s*Nẵng|TP\.?\s*HCM|"
    r"Hồ\s*Chí\s*Minh|Cần\s*Thơ|Ninh\s*Kiều|Hải\s*Phòng|Hồng\s*Bàng|Bà\s*Rịa|Vũng\s*Tàu|"
    r"Phú\s*Mỹ|Huế|Hải\s*Châu|Biên\s*Hòa|Thủ\s*Dầu\s*Một|Nha\s*Trang|Đà\s*Lạt)"
    r"[^|\n•·]{0,90})",
    re.IGNORECASE,
)

# Các cụm tên tỉnh/TP phổ biến để cắt bỏ chữ rác dính ở cuối (VD: "Cần Thơ Ứ..." -> "Cần Thơ")
_KNOWN_END_CITY_RE = re.compile(
    r"^(.*?\b(?:TP\.?\s*HCM|Hồ\s*Chí\s*Minh|TP\.?\s*Hồ\s*Chí\s*Minh|Hà\s*Nội|Đà\s*Nẵng|"
    r"Cần\s*Thơ|Hải\s*Phòng|Bà\s*Rịa\s*[-–]\s*Vũng\s*Tàu|TP\.?\s*Bà\s*Rịa|Vũng\s*Tàu|"
    r"Bình\s*Dương|Đồng\s*Nai|Khánh\s*Hòa|Nha\s*Trang|Lâm\s*Đồng|Đà\s*Lạt|TP\.?\s*Huế|"
    r"Thừa\s*Thiên\s*Huế|Bắc\s*Ninh|Nghệ\s*An|Thanh\s*Hóa|Quảng\s*Ninh|Quảng\s*Nam|"
    r"Long\s*An|Tây\s*Ninh|Tiền\s*Giang|An\s*Giang|Kiên\s*Giang|Đắk\s*Lắk|Việt\s*Nam))\b",
    re.IGNORECASE,
)

_ADDR_CUT_RE = re.compile(
    r"\s*(?:\b(?:Hotline|SĐT|SDT|LH|Liên\s*hệ|Tel|Phone|Email|Open|Giờ\s*mở\s*cửa|Website|"
    r"Zalo|Page|Inbox|Booking|Đặt\s*bàn|Tuyển\s*dụng|Ứng\s*tuyển|Follow|Tiktok|Instagram|"
    r"Facebook|Đánh\s*giá|Lượt\s*thích|Quảng\s*bá|Mở\s*cửa|Chuyên|Nhận)\b"
    r"|người\s*theo\s*dõi|bày\s*tỏ\s*cảm\s*xúc|lượt\s*thích|followers?|likes?"
    r"|☎️|☎|📞|📍|🌐|⏰|✨|⭐|★|▶|\d[.,]\d\s*\(\d+\)|\d[.,]\d\s*★|\.{2,}|…)",
    re.IGNORECASE,
)

_ADDR_MARKER_CHECK_RE = re.compile(
    r"(?:đường|phố|hẻm|ngõ|số\s+\d|lô\s+|tầng\s+|P\.|Phường|Q\.|Quận|H\.|Huyện|Xã|TP\.|Tỉnh|"
    r"Cần\s*Thơ|Ninh\s*Kiều|Đà\s*Nẵng|Hải\s*Châu|Hà\s*Nội|HCM|Hồ\s*Chí\s*Minh|"
    r"Bà\s*Rịa|Vũng\s*Tàu|Hải\s*Phòng|Bình\s*Dương|Đồng\s*Nai|Huế|,)",
    re.IGNORECASE,
)


def extract_address_from_snippet(text: str) -> str:
    """
    Bóc tách địa chỉ sạch từ snippet Google (chặt chẽ: thiếu/rác/cụt -> để trống
    thay vì đưa dữ liệu bẩn như SĐT hay rating 4,9(480) vào cột Địa chỉ).
    """
    if not text:
        return ""

    # Loại bỏ dấu chấm lửng không gian thừa & tách xuống dòng thành phân cách rõ
    snippet = re.sub(r"[\u00a0\u200b\u202f]", " ", str(text))
    snippet = re.sub(r"\s+", " ", snippet).strip()

    # Loại bỏ đánh giá sao Google kiểu "4,9(480)" hoặc "5.0 (12)" trước khi match
    snippet = re.sub(r"\b[1-5][.,]\d\s*\(\s*[\d.,]+\s*\)", " | ", snippet)
    snippet = re.sub(r"\b[1-5][.,]\d\s*★", " | ", snippet)

    # Loại bỏ metadata header của Google/Facebook (VD: ">1,1 N người theo dõi", "5 ngày trước", "Facebook · ...")
    snippet = re.sub(
        r">?\s*[\d.,]+\s*(?:[NnKkMm]|tr|triệu)?\s*"
        r"(?:người\s*theo\s*dõi|lượt\s*thích|lượt\s*bày\s*tỏ\s*cảm\s*xúc|followers?|likes?)",
        " | ",
        snippet,
        flags=re.IGNORECASE,
    )
    snippet = re.sub(r"\b\d+\s*(?:phút|giờ|ngày|tuần|tháng|năm)\s*trước\b", " | ", snippet, flags=re.IGNORECASE)
    snippet = re.sub(r"\bFacebook\s*[·•›]\s*", " | ", snippet, flags=re.IGNORECASE)
    # Tách ranh giới '>' thừa hay dính sau tên Page Facebook trên Google
    snippet = snippet.replace(">", " | ")

    match = _ADDR_LABEL_RE.search(snippet)
    if match:
        addr = match.group(1)
    else:
        match = _ADDR_INLINE_RE.search(snippet)
        addr = match.group(1) if match else ""

    if not addr:
        return ""

    # Cắt bỏ mọi thông tin liên hệ / đánh giá / ký tự cụt dính phía sau
    addr = _ADDR_CUT_RE.split(addr, maxsplit=1)[0]

    # Bỏ tiền tố tên quán dính trước dấu ':' kiểu "Bricks Billiards: 55 Hùng Vương, ..."
    addr = re.sub(r"^[^,]{2,45}:\s+(?=\d|số\s|đường\s|phố\s|lô\s|hẻm\s|ngõ\s)", "", addr, flags=re.IGNORECASE)

    # Xóa số điện thoại VN nếu lỡ dính ở đầu/cuối chuỗi địa chỉ
    addr = re.sub(r"^(?:(?:\+?84|0)[\d.\-\s]{8,12})\s+", "", addr)
    addr = re.sub(r"\s+(?:(?:\+?84|0)[\d.\-\s]{8,12})$", "", addr)

    # Bỏ phần rác cụt sau tên tỉnh/TP (VD: "Trần Hoàng Na mới, Ninh Kiều, Cần Thơ Ứ" -> "...Cần Thơ")
    city_match = _KNOWN_END_CITY_RE.match(addr.strip())
    if city_match:
        tail = addr.strip()[city_match.end():].strip()
        # Nếu phần đuôi không chứa mã bưu chính/Việt Nam mà là chữ lẻ/rác -> cắt bỏ
        if tail and not re.match(r"^(?:,?\s*\d{5,6}|,?\s*Việt\s*Nam)", tail, flags=re.IGNORECASE):
            addr = city_match.group(1)

    addr = addr.strip(" .,-–•·|;:")

    # Kiểm tra chất lượng nghiêm ngặt: thà để trống còn hơn lưu rác!
    if len(addr) < 10 or len(addr.split()) < 2:
        return ""
    if re.fullmatch(r"[\d\s.\-+()]+", addr):
        return ""
    # Nếu còn sót dấu hiệu rác (người theo dõi, số sao, dãy SĐT...) -> loại bỏ
    if re.search(r"người\s*theo\s*dõi|lượt\s*thích|bày\s*tỏ\s*cảm\s*xúc|followers?|likes?", addr, flags=re.IGNORECASE):
        return ""
    if re.search(r"(?<!\d)0[235789][\d.\-\s]{7,10}\d(?!\d)", addr):
        return ""
    # Nếu chứa phần còn sót của rating/số sao
    if re.search(r"\b[1-5][.,]\d\s*\(", addr):
        return ""
    # Phải có ít nhất dấu hiệu địa chỉ thực sự
    if not _ADDR_MARKER_CHECK_RE.search(addr):
        return ""

    # Cắt chữ lẻ cụt ở cuối (1 chữ cái đơn lẻ như " Đ" hoặc " Ứ")
    addr = re.sub(r"\s+[A-Za-zÀ-ỹ]$", "", addr).strip(" .,-–•·|;:")

    return addr[:150]


def load_keywords(filepath: Optional[Path | str] = None) -> List[str]:
    """Đọc danh sách từ khóa từ keywords.txt, bỏ dòng trống, comment (#) và trùng lặp."""
    path = Path(filepath) if filepath else DEFAULT_KEYWORDS_FILE
    if not path.exists():
        return []

    keywords: List[str] = []
    seen = set()
    content = path.read_text(encoding="utf-8-sig")
    for line in content.splitlines():
        kw = line.strip()
        if not kw or kw.startswith("#"):
            continue
        key = kw.lower()
        if key not in seen:
            seen.add(key)
            keywords.append(kw)
    return keywords


def save_keywords(keywords_text: str, filepath: Optional[Path | str] = None) -> Path:
    """Lưu nội dung keywords.txt với mã hóa UTF-8."""
    path = Path(filepath) if filepath else DEFAULT_KEYWORDS_FILE
    path.write_text(keywords_text.strip() + "\n", encoding="utf-8")
    return path


def _lead_completeness_score(record: dict) -> Tuple[int, int, int, int]:
    """
    Chấm điểm độ đầy đủ của 1 dòng dữ liệu để khi trùng SĐT
    sẽ ưu tiên giữ dòng nhiều thông tin hơn.
    """
    name = str(record.get("Tên cửa hàng", "") or "").strip()
    addr = str(record.get("Địa chỉ", "") or "").strip()
    link = str(record.get("Link nguồn", "") or "").strip()
    source = str(record.get("Nguồn", "") or "").strip()

    has_addr = 1 if addr else 0
    has_name = 1 if name else 0
    prefer_gmaps = 1 if source == "Google Maps" else 0
    total_len = len(name) + len(addr) + len(link)
    return (has_addr, has_name, prefer_gmaps, total_len)


def clean_and_dedupe_leads(
    raw_leads: Iterable[dict],
    skip_phones: Optional[set[str]] = None,
) -> Tuple[List[dict], dict]:
    """
    Làm sạch danh sách lead:
    1. Chuẩn hóa SĐT Việt Nam
    2. Bỏ qua các cửa hàng không có SĐT hợp lệ
    3. Xóa trùng theo SĐT (giữ dòng đầy đủ thông tin hơn)
    4. Nếu truyền skip_phones: bỏ qua các SĐT đã từng cào ở những ngày trước
    Trả về: (danh_sách_sạch, thống_kê)
    """
    raw_list = list(raw_leads)
    stats = {
        "total_raw": len(raw_list),
        "dropped_no_phone": 0,
        "dropped_duplicates": 0,
        "dropped_existing": 0,
        "final_count": 0,
        "gmaps_count": 0,
        "fb_count": 0,
    }

    existing_set = skip_phones or set()
    by_phone: dict[str, dict] = {}
    order: List[str] = []

    for item in raw_list:
        if not isinstance(item, dict):
            stats["dropped_no_phone"] += 1
            continue

        raw_phone = str(item.get("SĐT", "") or "").strip()
        phone = normalize_vn_phone(raw_phone)
        if not phone:
            # Phòng hờ trường hợp raw_phone chứa cả chữ như "Tel: 090..."
            phone = pick_best_vn_phone(raw_phone)

        if not phone:
            stats["dropped_no_phone"] += 1
            continue

        cleaned = {
            "Tên cửa hàng": re.sub(r"\s+", " ", str(item.get("Tên cửa hàng", "") or "")).strip(),
            "SĐT": phone,
            "Địa chỉ": re.sub(r"\s+", " ", str(item.get("Địa chỉ", "") or "")).strip(),
            "Nguồn": str(item.get("Nguồn", "") or "").strip(),
            "Link nguồn": str(item.get("Link nguồn", "") or "").strip(),
        }
        # Bảo toàn các cột CRM nếu dữ liệu đọc từ master_leads.xlsx
        for crm_col in ("Ngày cào", "Trạng thái gọi", "Ghi chú"):
            if crm_col in item and item.get(crm_col) is not None:
                cleaned[crm_col] = str(item.get(crm_col) or "").strip()

        if phone in existing_set:
            stats["dropped_existing"] += 1
            continue

        if phone not in by_phone:
            by_phone[phone] = cleaned
            order.append(phone)
        else:
            stats["dropped_duplicates"] += 1
            existing = by_phone[phone]
            # Giữ dòng đầy đủ thông tin hơn; nếu chỉ thiếu 1 trường thì bổ sung luôn
            if _lead_completeness_score(cleaned) > _lead_completeness_score(existing):
                merged = dict(cleaned)
                for col in ("Tên cửa hàng", "Địa chỉ", "Link nguồn"):
                    if not merged[col] and existing[col]:
                        merged[col] = existing[col]
                by_phone[phone] = merged
            else:
                for col in ("Tên cửa hàng", "Địa chỉ", "Link nguồn"):
                    if not existing[col] and cleaned[col]:
                        existing[col] = cleaned[col]

    final_leads = [by_phone[p] for p in order]
    stats["final_count"] = len(final_leads)
    stats["gmaps_count"] = sum(1 for r in final_leads if r["Nguồn"] == "Google Maps")
    stats["fb_count"] = sum(1 for r in final_leads if r["Nguồn"] == "Facebook")
    return final_leads, stats


def make_session_stem(prefix: str = "leads") -> str:
    """Tạo tên file gốc theo thời gian: leads_YYYYMMDD_HHMMSS."""
    return f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"


def _strip_accents(text: str) -> str:
    """Bỏ dấu tiếng Việt để so sánh tên tỉnh/quận không phân biệt dấu."""
    if not text:
        return ""
    s = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).lower()


_PROVINCE_ALIASES: dict[str, tuple[str, ...]] = {
    "tp. ho chi minh": ("ho chi minh", "hcm", "sai gon", "tphcm", "thu duc"),
    "ha noi": ("ha noi", "hanoi", "hn"),
    "da nang": ("da nang", "danang"),
    "ba ria - vung tau": ("ba ria", "vung tau", "phu my"),
    "thua thien hue": ("thua thien hue", "hue"),
    "can tho": ("can tho",),
    "hai phong": ("hai phong",),
}


def _token_matches_addr(norm_addr: str, token: str) -> bool:
    """So khớp token có ranh giới từ (tránh 'quan 1' khớp nhầm 'quan 10/11/12')."""
    if not token:
        return False
    # Nếu token có dấu phẩy/cấu trúc đặc biệt như ', sai gon,' -> so khớp chuỗi trực tiếp
    if "," in token:
        return token in norm_addr
    pattern = r"(?<![a-z0-9])" + re.escape(token) + r"(?![a-z0-9])"
    return bool(re.search(pattern, norm_addr))


def _expand_district_tokens(district: str) -> Set[str]:
    """Tạo tập từ khóa nhận diện 1 quận/huyện (gồm cả tên phường mới 2025/2026)."""
    tokens: Set[str] = set()
    nd = _strip_accents(district).strip()
    if nd:
        tokens.add(nd)
        no_tp = nd.replace("tp. ", "").strip()
        if no_tp:
            tokens.add(no_tp)
        # Hỗ trợ viết tắt "q.1", "q1", "district 1" cho các Quận đánh số
        m = re.fullmatch(r"quan\s+(\d+)", no_tp)
        if m:
            num = m.group(1)
            tokens.update({f"quan {num}", f"q.{num}", f"q. {num}", f"q{num}", f"district {num}"})

    try:
        from locations import DISTRICT_WARD_ALIASES

        for key, vals in DISTRICT_WARD_ALIASES.items():
            if _strip_accents(key).strip() == nd:
                tokens.update(_strip_accents(v).strip() for v in vals if v)
                break
    except Exception:
        pass
    return tokens


def address_matches_province(
    address: str,
    province: str,
    districts: Optional[List[str]] = None,
    strict_districts: Optional[List[str]] = None,
) -> bool:
    """
    Kiểm tra địa chỉ có nằm đúng khu vực đã chọn hay không (không phân biệt dấu).
    - Nếu địa chỉ trống -> giữ lại (tránh mất SĐT Facebook thiếu địa chỉ).
    - Nếu chọn quận/huyện cụ thể (strict_districts): BẮT BUỘC khớp đúng quận/huyện
      (hoặc tên phường mới 2025/2026 của quận đó), và loại bỏ quận lân cận như Bình Thạnh/Q3!
    - Nếu chọn cả tỉnh/TP: chỉ cần khớp tỉnh/TP hoặc bất kỳ quận/huyện nào của tỉnh đó.
    """
    if not province or not address or not address.strip():
        return True

    norm_addr = _strip_accents(address)
    norm_prov = _strip_accents(province).replace("tp. ", "").strip()

    # 1. Nếu có chọn quận/huyện cụ thể -> lọc chặt đúng quận!
    active_dists = [d.strip() for d in (strict_districts or []) if d and d.strip()]
    if active_dists:
        allowed_tokens: Set[str] = set()
        for d in active_dists:
            allowed_tokens.update(_expand_district_tokens(d))

        selected_norm_set = {_strip_accents(d).strip() for d in active_dists}
        forbidden_tokens: Set[str] = set()
        for other_d in (districts or []):
            if _strip_accents(other_d).strip() not in selected_norm_set:
                forbidden_tokens.update(_expand_district_tokens(other_d))
        forbidden_tokens -= allowed_tokens

        # Kiểm tra khớp quận đã chọn trước, nhưng nếu dính rõ tên quận khác (không dính tên quận chọn) -> loại ngay
        matched_allowed = any(_token_matches_addr(norm_addr, tok) for tok in allowed_tokens)
        matched_forbidden = any(_token_matches_addr(norm_addr, tok) for tok in forbidden_tokens)

        if matched_forbidden and not matched_allowed:
            return False
        if matched_allowed:
            # Nếu cũng khớp tên phường trùng hiếm gặp nhưng rõ ràng có tên quận khác (VD "Bình Thạnh") -> ưu tiên kiểm tra tên quận gốc
            other_district_core = {
                _strip_accents(od).replace("tp. ", "").strip()
                for od in (districts or [])
                if _strip_accents(od).strip() not in selected_norm_set
            }
            sel_district_core = {_strip_accents(sd).replace("tp. ", "").strip() for sd in active_dists}
            if any(_token_matches_addr(norm_addr, core) for core in other_district_core if core) and not any(
                _token_matches_addr(norm_addr, core) for core in sel_district_core if core
            ):
                return False
            return True
        return False

    # 2. Nếu chọn cả tỉnh/TP -> kiểm tra tỉnh/bí danh/quận thuộc tỉnh
    candidates = set()
    if norm_prov:
        candidates.add(norm_prov)
    for key, aliases in _PROVINCE_ALIASES.items():
        if key == _strip_accents(province) or norm_prov in key:
            candidates.update(aliases)

    if districts:
        for d in districts:
            nd = _strip_accents(d).replace("tp. ", "").strip()
            if len(nd) >= 3:
                candidates.add(nd)

    return any(_token_matches_addr(norm_addr, tok) for tok in candidates if tok)


def _style_excel_workbook(xlsx_path: Path, is_master: bool = False) -> None:
    """Định dạng file Excel chuyên nghiệp, giữ nguyên cột SĐT dạng Text."""
    wb = load_workbook(xlsx_path)
    ws = wb.active
    ws.title = "Master Leads" if is_master else "Sale Leads"
    cols = MASTER_COLUMNS if is_master else OUTPUT_COLUMNS

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    crm_header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    body_font = Font(name="Calibri", size=10.5, color="0F172A")
    phone_font = Font(name="Calibri", size=10.5, bold=True, color="0F766E")
    link_font = Font(name="Calibri", size=10, color="2563EB", underline="single")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    gmaps_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fb_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")

    status_styles = {
        "Chưa gọi": ("F1F5F9", "475569"),
        "Đã gọi": ("DBEAFE", "1D4ED8"),
        "Hẹn lại": ("FEF3C7", "B45309"),
        "Chốt": ("DCFCE7", "166534"),
        "Không nhu cầu": ("FEE2E2", "B91C1C"),
    }

    thin_side = Side(border_style="thin", color="E2E8F0")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Header
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = crm_header_fill if col_idx >= 6 else header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # Body
    max_row = ws.max_row
    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 22
        is_even = row_idx % 2 == 0

        for col_idx in range(1, len(cols) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=False)

            if is_even:
                cell.fill = zebra_fill

            # Cột 2: SĐT -> Bắt buộc dạng Text để không mất số 0 ở đầu
            if col_idx == 2:
                val = "" if cell.value is None else str(cell.value).strip()
                cell.value = val
                cell.number_format = "@"
                cell.data_type = "s"
                cell.font = phone_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # Cột 4: Nguồn -> Badge màu nhẹ dễ phân biệt
            elif col_idx == 4:
                val = str(cell.value or "")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if val == "Google Maps":
                    cell.fill = gmaps_fill
                    cell.font = Font(name="Calibri", size=10, bold=True, color="166534")
                elif val == "Facebook":
                    cell.fill = fb_fill
                    cell.font = Font(name="Calibri", size=10, bold=True, color="1D4ED8")

            # Cột 5: Link nguồn -> Hyperlink bấm mở trực tiếp
            elif col_idx == 5:
                url = str(cell.value or "").strip()
                if url.startswith("http"):
                    cell.hyperlink = url
                    cell.font = link_font

            # Cột 6: Ngày cào
            elif is_master and col_idx == 6:
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # Cột 7: Trạng thái gọi -> Badge màu CRM
            elif is_master and col_idx == 7:
                st_val = str(cell.value or DEFAULT_CALL_STATUS).strip() or DEFAULT_CALL_STATUS
                cell.value = st_val
                cell.alignment = Alignment(horizontal="center", vertical="center")
                bg, fg = status_styles.get(st_val, ("F1F5F9", "475569"))
                cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                cell.font = Font(name="Calibri", size=10, bold=True, color=fg)

    # Dropdown chọn nhanh trạng thái gọi trong master_leads.xlsx
    if is_master:
        formula = '"' + ",".join(CALL_STATUS_OPTIONS) + '"'
        dv = DataValidation(type="list", formula1=formula, allow_blank=False)
        dv.promptTitle = "Trạng thái gọi"
        dv.prompt = "Chọn trạng thái chăm sóc khách hàng"
        ws.add_data_validation(dv)
        last_dv_row = max(max_row + 50, 200)
        dv.add(f"G2:G{last_dv_row}")

    # Tự động căn độ rộng cột vừa vặn
    col_widths = {
        1: 34,  # Tên cửa hàng
        2: 15,  # SĐT
        3: 46,  # Địa chỉ
        4: 15,  # Nguồn
        5: 40,  # Link nguồn
        6: 14,  # Ngày cào
        7: 16,  # Trạng thái gọi
        8: 32,  # Ghi chú
    }
    for col_idx in range(1, len(cols) + 1):
        min_w = col_widths.get(col_idx, 16)
        col_letter = get_column_letter(col_idx)
        max_len = len(str(cols[col_idx - 1]))
        for row_idx in range(2, min(max_row + 1, 500)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 4, 65))

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(max_row, 1)}"
    wb.save(xlsx_path)


def _extract_date_from_filename(xlsx_path: Path) -> str:
    m = re.search(r"(\d{4})(\d{2})(\d{2})", xlsx_path.stem)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return datetime.now().strftime("%Y-%m-%d")


def _read_leads_from_excel(xlsx_path: Path) -> List[dict]:
    """Đọc dữ liệu lead từ 1 file Excel hiện có (giữ nguyên các cột CRM nếu có)."""
    rows: List[dict] = []
    wb = None
    fallback_date = _extract_date_from_filename(xlsx_path)
    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
        ws = wb.active
        iter_rows = ws.iter_rows(values_only=True)
        headers = next(iter_rows, None)
        if not headers:
            return rows

        header_map = {str(h).strip(): idx for idx, h in enumerate(headers) if h is not None}
        if "SĐT" not in header_map:
            return rows

        for r in iter_rows:
            if not r:
                continue

            def _get(col_name: str) -> str:
                idx = header_map.get(col_name)
                if idx is None or idx >= len(r) or r[idx] is None:
                    return ""
                return str(r[idx]).strip()

            raw_phone = _get("SĐT")
            if not raw_phone:
                continue
            rows.append(
                {
                    "Tên cửa hàng": _get("Tên cửa hàng"),
                    "SĐT": raw_phone,
                    "Địa chỉ": _get("Địa chỉ"),
                    "Nguồn": _get("Nguồn"),
                    "Link nguồn": _get("Link nguồn"),
                    "Ngày cào": _get("Ngày cào") or fallback_date,
                    "Trạng thái gọi": _get("Trạng thái gọi") or DEFAULT_CALL_STATUS,
                    "Ghi chú": _get("Ghi chú"),
                }
            )
    except Exception:
        return rows
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass
    return rows


def load_existing_leads_and_phones(
    output_dir: Optional[Path | str] = None,
    exclude_stem: Optional[str] = None,
) -> Tuple[List[dict], set[str]]:
    """
    Quét master_leads.xlsx và toàn bộ file leads_*.xlsx đã có trong output/
    để lấy danh sách khách hàng cũ + tập SĐT đã chuẩn hóa.
    """
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    if not out_dir.exists():
        return [], set()

    files: List[Path] = []
    master_file = out_dir / f"{MASTER_STEM}.xlsx"
    if master_file.exists():
        files.append(master_file)

    daily_files = sorted(out_dir.glob("leads_*.xlsx"), key=lambda p: p.stat().st_mtime)
    for f in daily_files:
        if exclude_stem and f.stem == exclude_stem:
            continue
        files.append(f)

    all_rows: List[dict] = []
    for f in files:
        all_rows.extend(_read_leads_from_excel(f))

    clean_existing, _ = clean_and_dedupe_leads(all_rows)
    phone_set = {r["SĐT"] for r in clean_existing if r.get("SĐT")}
    return clean_existing, phone_set


# Các tên cột SĐT phổ biến trong file Excel/CSV của sale
_PHONE_HEADER_KEYWORDS = (
    "sđt",
    "sdt",
    "số điện thoại",
    "so dien thoai",
    "điện thoại",
    "dien thoai",
    "phone",
    "tel",
    "hotline",
    "mobile",
    "zalo",
    "số đt",
    "so dt",
    "di động",
    "di dong",
)


def _normalize_excel_cell_to_phones(val) -> List[str]:
    """
    Trích xuất SĐT Việt Nam hợp lệ từ 1 ô Excel/CSV bất kỳ.
    Xử lý cả trường hợp Excel tự làm mất số 0 đầu (VD: 901234567 hoặc 901234567.0).
    """
    if val is None:
        return []

    if isinstance(val, bool):
        return []

    # Nếu Excel lưu dạng số (mất số 0 ở đầu)
    if isinstance(val, (int, float)):
        if isinstance(val, float) and not val.is_integer():
            return []
        raw_num = str(int(val))
        candidates = [raw_num]
        if len(raw_num) in (9, 10) and not raw_num.startswith("0"):
            candidates.insert(0, "0" + raw_num)
        for cand in candidates:
            norm = normalize_vn_phone(cand)
            if norm:
                return [norm]
        return []

    text = str(val).strip()
    if not text:
        return []

    # Xử lý chuỗi dạng "901234567.0" hoặc "901234567" (mất số 0 đầu)
    stripped_float = re.sub(r"\.0$", "", text)
    if re.fullmatch(r"\d{9,10}", stripped_float) and not stripped_float.startswith("0"):
        norm = normalize_vn_phone("0" + stripped_float)
        if norm:
            return [norm]

    norm_direct = normalize_vn_phone(stripped_float)
    if norm_direct:
        return [norm_direct]

    return extract_vn_phones(text)


def _is_phone_header(header_val) -> bool:
    if header_val is None:
        return False
    h = re.sub(r"\s+", " ", str(header_val).strip().lower())
    if not h:
        return False
    return any(kw in h for kw in _PHONE_HEADER_KEYWORDS)


def extract_phones_from_any_file(file_path: Path | str) -> Tuple[Set[str], dict]:
    """
    Đọc thông minh SĐT từ bất kỳ file Excel (.xlsx/.xlsm) hoặc CSV (.csv) nào của đồng nghiệp:
    - Quét tất cả các sheet (nếu là file Excel nhiều sheet như Tháng 1, Tháng 2...)
    - Tự nhận diện cột SĐT theo tên cột (SĐT, Phone, Hotline, Điện thoại, Zalo...)
    - Nếu không có tiêu đề chuẩn, tự dò nội dung từng cột để tìm cột chứa SĐT
    - Khôi phục số 0 đầu nếu Excel đã lưu dạng số (901234567 -> 0901234567)
    """
    path = Path(file_path)
    suffix = path.suffix.lower()
    phones: Set[str] = set()
    info = {"file": path.name, "sheets_scanned": 0, "matched_columns": [], "found_count": 0}

    def _scan_table_rows(rows: List[tuple], sheet_label: str) -> None:
        if not rows:
            return
        # Tìm dòng tiêu đề trong 5 dòng đầu (nhiều file Excel để tiêu đề ở dòng 2-3)
        header_row_idx = None
        phone_cols: List[int] = []
        for idx, r in enumerate(rows[:5]):
            cols = [c_idx for c_idx, cell in enumerate(r) if _is_phone_header(cell)]
            if cols:
                header_row_idx = idx
                phone_cols = cols
                break

        if phone_cols and header_row_idx is not None:
            for c_idx in phone_cols:
                hdr = str(rows[header_row_idx][c_idx] or "").strip()
                info["matched_columns"].append(f"{sheet_label}:{hdr}")
            for r in rows[header_row_idx + 1 :]:
                for c_idx in phone_cols:
                    if c_idx < len(r):
                        phones.update(_normalize_excel_cell_to_phones(r[c_idx]))
        else:
            # Fallback: tự quét toàn bộ cột xem cột nào thực sự chứa SĐT Việt Nam
            col_hits: dict[int, Set[str]] = {}
            for r in rows:
                for c_idx, cell in enumerate(r):
                    extracted = _normalize_excel_cell_to_phones(cell)
                    if extracted:
                        col_hits.setdefault(c_idx, set()).update(extracted)
            for c_idx, found_set in col_hits.items():
                if found_set:
                    info["matched_columns"].append(f"{sheet_label}:Cột {c_idx + 1}")
                    phones.update(found_set)

    if suffix in (".xlsx", ".xlsm"):
        wb = None
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                rows = [tuple(r) for r in ws.iter_rows(values_only=True) if r and any(x is not None for x in r)]
                if rows:
                    info["sheets_scanned"] += 1
                    _scan_table_rows(rows, sheet_name)
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
    elif suffix == ".csv":
        import csv

        raw_text = None
        for enc in ("utf-8-sig", "utf-8", "cp1258", "cp1252", "latin-1"):
            try:
                raw_text = path.read_text(encoding=enc)
                break
            except Exception:
                continue
        if raw_text is not None:
            info["sheets_scanned"] = 1
            # Tự nhận diện dấu phân cách ',' hoặc ';'
            sample = raw_text[:2048]
            delimiter = ";" if sample.count(";") > sample.count(",") else ","
            reader = csv.reader(raw_text.splitlines(), delimiter=delimiter)
            rows = [tuple(r) for r in reader if r and any(str(x).strip() for x in r)]
            _scan_table_rows(rows, "CSV")
    else:
        raise ValueError(f"Định dạng chưa hỗ trợ: {suffix}. Vui lòng chọn file .xlsx, .xlsm hoặc .csv.")

    info["found_count"] = len(phones)
    return phones, info


def load_imported_phones(output_dir: Optional[Path | str] = None) -> Set[str]:
    """Đọc danh sách SĐT đã được đồng nghiệp nạp từ file Excel/CSV cũ."""
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    bl_path = out_dir / IMPORTED_BLACKLIST_NAME
    if not bl_path.exists():
        return set()

    phones: Set[str] = set()
    try:
        import csv

        with bl_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            for row in reader:
                if not row:
                    continue
                first = str(row[0]).strip()
                if first.upper() in ("SĐT", "SDT", "PHONE"):
                    continue
                norm = normalize_vn_phone(first)
                if norm:
                    phones.add(norm)
    except Exception:
        return set()
    return phones


def import_customer_files(
    file_paths: Iterable[Path | str],
    output_dir: Optional[Path | str] = None,
) -> dict:
    """
    Nạp 1 hoặc nhiều file Excel/CSV khách hàng cũ vào output/imported_blacklist.csv.
    Trả về thống kê chi tiết để hiển thị cho người dùng.
    """
    import csv

    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    bl_path = out_dir / IMPORTED_BLACKLIST_NAME

    existing_map: dict[str, str] = {}
    if bl_path.exists():
        try:
            with bl_path.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f)
                for row in reader:
                    if not row:
                        continue
                    norm = normalize_vn_phone(row[0])
                    if norm:
                        src = row[1].strip() if len(row) > 1 else ""
                        existing_map.setdefault(norm, src)
        except Exception:
            pass

    before_count = len(existing_map)
    total_found_in_files = 0
    file_reports: List[dict] = []

    for fp in file_paths:
        p = Path(fp)
        found, info = extract_phones_from_any_file(p)
        total_found_in_files += len(found)
        new_from_file = 0
        for phone in found:
            if phone not in existing_map:
                existing_map[phone] = p.name
                new_from_file += 1
        info["added_new"] = new_from_file
        file_reports.append(info)

    with bl_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["SĐT", "File nguồn"])
        for phone in sorted(existing_map.keys()):
            writer.writerow([phone, existing_map[phone]])

    return {
        "blacklist_path": bl_path,
        "files": file_reports,
        "total_found": total_found_in_files,
        "added_new": len(existing_map) - before_count,
        "total_imported": len(existing_map),
    }


def clear_imported_phones(output_dir: Optional[Path | str] = None) -> None:
    """Xóa toàn bộ danh sách SĐT đã nạp từ file ngoài."""
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    bl_path = out_dir / IMPORTED_BLACKLIST_NAME
    if bl_path.exists():
        bl_path.unlink()


def load_existing_phones(
    output_dir: Optional[Path | str] = None,
    exclude_stem: Optional[str] = None,
) -> set[str]:
    """
    Trả về TẤT CẢ SĐT cũ cần tránh trùng:
    - master_leads.xlsx
    - Các file leads_*.xlsx trước đó
    - Các SĐT đồng nghiệp đã nạp từ file Excel/CSV riêng (imported_blacklist.csv)
    """
    _, phones = load_existing_leads_and_phones(output_dir=output_dir, exclude_stem=exclude_stem)
    imported = load_imported_phones(output_dir=output_dir)
    return phones | imported


def _write_clean_leads_files(
    clean_leads: List[dict],
    xlsx_path: Path,
    csv_path: Path,
    is_master: bool = False,
) -> None:
    cols = MASTER_COLUMNS if is_master else OUTPUT_COLUMNS
    rows = []
    today = datetime.now().strftime("%Y-%m-%d")
    for r in clean_leads:
        item = {
            "Tên cửa hàng": r.get("Tên cửa hàng", ""),
            "SĐT": str(r.get("SĐT", "")),
            "Địa chỉ": r.get("Địa chỉ", ""),
            "Nguồn": r.get("Nguồn", ""),
            "Link nguồn": r.get("Link nguồn", ""),
        }
        if is_master:
            item["Ngày cào"] = r.get("Ngày cào") or today
            item["Trạng thái gọi"] = r.get("Trạng thái gọi") or DEFAULT_CALL_STATUS
            item["Ghi chú"] = r.get("Ghi chú") or ""
        rows.append(item)

    df = pd.DataFrame(rows, columns=cols)
    df["SĐT"] = df["SĐT"].astype(str)
    df.to_excel(xlsx_path, index=False, engine="openpyxl")
    try:
        _style_excel_workbook(xlsx_path, is_master=is_master)
    except Exception:
        pass
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")


def export_leads(
    raw_leads: Iterable[dict],
    session_stem: Optional[str] = None,
    output_dir: Optional[Path | str] = None,
    skip_phones: Optional[set[str]] = None,
    filter_province: Optional[str] = None,
    filter_districts: Optional[List[str]] = None,
    filter_strict_districts: Optional[List[str]] = None,
) -> Tuple[Path, Path, dict]:
    """
    Làm sạch, lọc trùng (bỏ qua skip_phones nếu bật chống trùng xuyên ngày,
    và lọc đúng tỉnh/TP hoặc quận/huyện đã chọn), sau đó xuất ra `.xlsx` và `.csv` (utf-8-sig).
    """
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    stem = session_stem or make_session_stem()
    xlsx_path = out_dir / f"{stem}.xlsx"
    csv_path = out_dir / f"{stem}.csv"

    clean_leads, stats = clean_and_dedupe_leads(raw_leads, skip_phones=skip_phones)
    stats["dropped_wrong_province"] = 0
    if filter_province:
        kept = [
            r for r in clean_leads
            if address_matches_province(
                r.get("Địa chỉ", ""),
                filter_province,
                filter_districts,
                strict_districts=filter_strict_districts,
            )
        ]
        stats["dropped_wrong_province"] = len(clean_leads) - len(kept)
        clean_leads = kept
        stats["final_count"] = len(clean_leads)
        stats["gmaps_count"] = sum(1 for r in clean_leads if r["Nguồn"] == "Google Maps")
        stats["fb_count"] = sum(1 for r in clean_leads if r["Nguồn"] == "Facebook")

    _write_clean_leads_files(clean_leads, xlsx_path, csv_path, is_master=False)
    return xlsx_path, csv_path, stats


def merge_into_master(
    new_leads: Iterable[dict],
    output_dir: Optional[Path | str] = None,
    exclude_stem: Optional[str] = None,
    filter_province: Optional[str] = None,
    filter_districts: Optional[List[str]] = None,
    filter_strict_districts: Optional[List[str]] = None,
) -> Tuple[Path, Path, dict, int]:
    """
    Gộp dữ liệu mới vào file tổng `output/master_leads.xlsx` (+ `.csv`) dạng Mini CRM
    (có thêm Ngày cào, Trạng thái gọi dạng dropdown, Ghi chú).
    BẢO TOÀN 100% Trạng thái gọi / Ghi chú / Ngày cào của các khách hàng cũ!
    """
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    existing_leads, existing_phones = load_existing_leads_and_phones(
        output_dir=out_dir, exclude_stem=exclude_stem
    )
    # Lưu lại metadata CRM của từng SĐT cũ để không bao giờ bị ghi đè
    crm_map: dict[str, dict] = {}
    for row in existing_leads:
        p = row.get("SĐT", "")
        if p:
            crm_map[p] = {
                "Ngày cào": row.get("Ngày cào", ""),
                "Trạng thái gọi": row.get("Trạng thái gọi", DEFAULT_CALL_STATUS) or DEFAULT_CALL_STATUS,
                "Ghi chú": row.get("Ghi chú", ""),
            }

    filtered_new = list(new_leads)
    if filter_province:
        filtered_new = [
            r for r in filtered_new
            if address_matches_province(
                r.get("Địa chỉ", ""),
                filter_province,
                filter_districts,
                strict_districts=filter_strict_districts,
            )
        ]

    combined = list(existing_leads) + filtered_new
    merged_clean, master_stats = clean_and_dedupe_leads(combined)
    today = datetime.now().strftime("%Y-%m-%d")
    for row in merged_clean:
        p = row.get("SĐT", "")
        if p in crm_map:
            row["Ngày cào"] = crm_map[p]["Ngày cào"] or today
            row["Trạng thái gọi"] = crm_map[p]["Trạng thái gọi"] or DEFAULT_CALL_STATUS
            row["Ghi chú"] = crm_map[p]["Ghi chú"]
        else:
            row["Ngày cào"] = today
            row["Trạng thái gọi"] = DEFAULT_CALL_STATUS
            row["Ghi chú"] = ""

    added_count = max(0, len(merged_clean) - len(existing_phones))

    master_xlsx = out_dir / f"{MASTER_STEM}.xlsx"
    master_csv = out_dir / f"{MASTER_STEM}.csv"
    _write_clean_leads_files(merged_clean, master_xlsx, master_csv, is_master=True)
    return master_xlsx, master_csv, master_stats, added_count


def find_master_excel(output_dir: Optional[Path | str] = None) -> Optional[Path]:
    """Tìm file tổng master_leads.xlsx nếu đã tồn tại."""
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    master_file = out_dir / f"{MASTER_STEM}.xlsx"
    return master_file if master_file.exists() else None


def find_latest_excel(output_dir: Optional[Path | str] = None) -> Optional[Path]:
    """Tìm file leads_*.xlsx mới nhất trong thư mục output/."""
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    if not out_dir.exists():
        return None
    files = sorted(out_dir.glob("leads_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None


def open_path_in_os(path: Path | str) -> None:
    """Mở file hoặc thư mục bằng ứng dụng mặc định của Windows."""
    target = str(Path(path).resolve())
    if os.name == "nt":
        os.startfile(target)  # type: ignore[attr-defined]
