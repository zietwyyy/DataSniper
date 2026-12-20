# -*- coding: utf-8 -*-
"""
Danh sách Tỉnh/Thành phố và Quận/Huyện phổ biến tại Việt Nam cho DataSniper.
Giúp người làm sale chọn nhanh địa điểm thay vì phải gõ lặp lại từng quận/huyện.
"""

from __future__ import annotations

from typing import Dict, List, Optional

NO_LOCATION_LABEL = "— Không ghép (dùng nguyên từ khóa) —"
ALL_PROVINCE_LABEL = "Cả tỉnh / thành phố"

# Các thành phố / tỉnh có nhu cầu sale cao được đặt lên đầu danh sách
PROVINCE_DISTRICTS: Dict[str, List[str]] = {
    "TP. Hồ Chí Minh": [
        "Quận 1",
        "Quận 3",
        "Quận 4",
        "Quận 5",
        "Quận 6",
        "Quận 7",
        "Quận 8",
        "Quận 10",
        "Quận 11",
        "Quận 12",
        "Bình Thạnh",
        "Gò Vấp",
        "Phú Nhuận",
        "Tân Bình",
        "Tân Phú",
        "Bình Tân",
        "TP. Thủ Đức",
        "Hóc Môn",
        "Bình Chánh",
        "Nhà Bè",
        "Củ Chi",
        "Cần Giờ",
    ],
    "Hà Nội": [
        "Ba Đình",
        "Hoàn Kiếm",
        "Đống Đa",
        "Hai Bà Trưng",
        "Cầu Giấy",
        "Thanh Xuân",
        "Tây Hồ",
        "Hoàng Mai",
        "Long Biên",
        "Nam Từ Liêm",
        "Bắc Từ Liêm",
        "Hà Đông",
        "Sơn Tây",
        "Đông Anh",
        "Gia Lâm",
        "Thanh Trì",
        "Hoài Đức",
        "Sóc Sơn",
    ],
    "Đà Nẵng": [
        "Hải Châu",
        "Thanh Khê",
        "Sơn Trà",
        "Ngũ Hành Sơn",
        "Liên Chiểu",
        "Cẩm Lệ",
        "Hòa Vang",
    ],
    "Bình Dương": [
        "Thủ Dầu Một",
        "Thuận An",
        "Dĩ An",
        "Tân Uyên",
        "Bến Cát",
        "Bàu Bàng",
        "Phú Giáo",
        "Dầu Tiếng",
    ],
    "Đồng Nai": [
        "Biên Hòa",
        "Long Khánh",
        "Long Thành",
        "Nhơn Trạch",
        "Trảng Bom",
        "Vĩnh Cửu",
        "Xuân Lộc",
        "Định Quán",
    ],
    "Cần Thơ": [
        "Ninh Kiều",
        "Bình Thủy",
        "Cái Răng",
        "Ô Môn",
        "Thốt Nốt",
        "Phong Điền",
    ],
    "Hải Phòng": [
        "Hồng Bàng",
        "Ngô Quyền",
        "Lê Chân",
        "Hải An",
        "Kiến An",
        "Đồ Sơn",
        "Dương Kinh",
        "Thủy Nguyên",
        "An Dương",
    ],
    "Khánh Hòa": ["Nha Trang", "Cam Ranh", "Ninh Hòa", "Diên Khánh", "Cam Lâm"],
    "Bà Rịa - Vũng Tàu": ["Vũng Tàu", "Bà Rịa", "Phú Mỹ", "Long Điền", "Đất Đỏ", "Xuyên Mộc"],
    "Lâm Đồng": ["Đà Lạt", "Bảo Lộc", "Đức Trọng", "Di Linh", "Lâm Hà"],
    "Thừa Thiên Huế": ["TP. Huế", "Hương Thủy", "Hương Trà", "Phú Vang"],
    "Quảng Ninh": ["Hạ Long", "Cẩm Phả", "Uông Bí", "Móng Cái", "Đông Triều", "Quảng Yên"],
    "Bắc Ninh": ["TP. Bắc Ninh", "Từ Sơn", "Yên Phong", "Quế Võ", "Tiên Du", "Thuận Thành"],
    "Nghệ An": ["TP. Vinh", "Cửa Lò", "Hoàng Mai", "Thái Hòa", "Diễn Châu"],
    "Thanh Hóa": ["TP. Thanh Hóa", "Sầm Sơn", "Bỉm Sơn", "Nghi Sơn"],
    "Quảng Nam": ["Hội An", "Tam Kỳ", "Điện Bàn", "Duy Xuyên", "Thăng Bình"],
    "Bình Định": ["Quy Nhơn", "An Nhơn", "Hoài Nhơn", "Tuy Phước"],
    "Long An": ["Tân An", "Đức Hòa", "Bến Lức", "Cần Giuộc", "Cần Đước"],
    "Tây Ninh": ["TP. Tây Ninh", "Hòa Thành", "Trảng Bàng", "Gò Dầu"],
    "Tiền Giang": ["Mỹ Tho", "Gò Công", "Cai Lậy", "Châu Thành"],
    "An Giang": ["Long Xuyên", "Châu Đốc", "Tân Châu", "Thoại Sơn"],
    "Kiên Giang": ["Rạch Giá", "Phú Quốc", "Hà Tiên", "Kiên Lương"],
    "Đắk Lắk": ["Buôn Ma Thuột", "Buôn Hồ", "Krông Pắc", "Cư M'gar"],
    "Gia Lai": ["Pleiku", "An Khê", "Ayun Pa"],
    "Bình Thuận": ["Phan Thiết", "La Gi", "Hàm Thuận Nam", "Tuy Phong"],
    "Phú Yên": ["Tuy Hòa", "Sông Cầu", "Đông Hòa"],
    "Bình Phước": ["Đồng Xoài", "Phước Long", "Bình Long", "Chơn Thành"],
    "Vĩnh Long": ["TP. Vĩnh Long", "Bình Minh", "Long Hồ"],
    "Đồng Tháp": ["Cao Lãnh", "Sa Đéc", "Hồng Ngự"],
    "Bến Tre": ["TP. Bến Tre", "Châu Thành", "Bình Đại"],
    "Sóc Trăng": ["TP. Sóc Trăng", "Vĩnh Châu", "Ngã Năm"],
    "Cà Mau": ["TP. Cà Mau", "Năm Căn", "Cái Nước"],
    "Bạc Liêu": ["TP. Bạc Liêu", "Giá Rai"],
    "Hậu Giang": ["Vị Thanh", "Ngã Bảy", "Long Mỹ"],
    "Trà Vinh": ["TP. Trà Vinh", "Duyên Hải"],
    "Ninh Thuận": ["Phan Rang - Tháp Chàm", "Ninh Hải", "Ninh Phước"],
    "Quảng Ngãi": ["TP. Quảng Ngãi", "Đức Phổ", "Bình Sơn"],
    "Quảng Bình": ["Đồng Hới", "Ba Đồn"],
    "Quảng Trị": ["Đông Hà", "Quảng Trị"],
    "Hà Tĩnh": ["TP. Hà Tĩnh", "Hồng Lĩnh", "Kỳ Anh"],
    "Hải Dương": ["TP. Hải Dương", "Chí Linh", "Kinh Môn"],
    "Hưng Yên": ["TP. Hưng Yên", "Mỹ Hào", "Văn Giang"],
    "Thái Nguyên": ["TP. Thái Nguyên", "Sông Công", "Phổ Yên"],
    "Vĩnh Phúc": ["Vĩnh Yên", "Phúc Yên"],
    "Nam Định": ["TP. Nam Định"],
    "Thái Bình": ["TP. Thái Bình"],
    "Ninh Bình": ["TP. Ninh Bình", "Tam Điệp"],
    "Hà Nam": ["Phủ Lý", "Duy Tiên"],
    "Bắc Giang": ["TP. Bắc Giang", "Việt Yên", "Hiệp Hòa"],
    "Phú Thọ": ["Việt Trì", "Phú Thọ"],
    "Lào Cai": ["TP. Lào Cai", "Sa Pa"],
    "Yên Bái": ["TP. Yên Bái", "Nghĩa Lộ"],
    "Tuyên Quang": ["TP. Tuyên Quang"],
    "Lạng Sơn": ["TP. Lạng Sơn"],
    "Cao Bằng": ["TP. Cao Bằng"],
    "Bắc Kạn": ["TP. Bắc Kạn"],
    "Hà Giang": ["TP. Hà Giang"],
    "Sơn La": ["TP. Sơn La", "Mộc Châu"],
    "Điện Biên": ["TP. Điện Biên Phủ"],
    "Lai Châu": ["TP. Lai Châu"],
    "Hòa Bình": ["TP. Hòa Bình"],
    "Kon Tum": ["TP. Kon Tum"],
    "Đắk Nông": ["Gia Nghĩa"],
}


def get_province_choices() -> List[str]:
    """Danh sách lựa chọn cho dropdown Tỉnh/Thành phố."""
    return [NO_LOCATION_LABEL] + list(PROVINCE_DISTRICTS.keys())


def get_districts_for_province(province: str) -> List[str]:
    """Trả về danh sách Quận/Huyện tương ứng với tỉnh/thành đã chọn."""
    if not province or province == NO_LOCATION_LABEL:
        return []
    return list(PROVINCE_DISTRICTS.get(province, []))


# Ánh xạ các tên phường mới (Google Maps 2025/2026 bỏ ghi tên Quận cũ ở TP.HCM / Đà Nẵng / Hải Phòng...)
# Giúp lọc đúng quận ngay cả khi Google Maps chỉ ghi tên phường như "Cầu Ông Lãnh", "Sài Gòn", "Xuân Hòa", "Thạnh Mỹ Tây".
DISTRICT_WARD_ALIASES: Dict[str, List[str]] = {
    # TP. Hồ Chí Minh
    "Quận 1": [
        "quan 1", "q.1", "q. 1", "q1", "district 1",
        "ben nghe", "ben thanh", "tan dinh", "da kao", "cau ong lanh",
        "co giang", "cau kho", "nguyen thai binh", "nguyen cu trinh",
        "pham ngu lao", "phuong sai gon", ", sai gon,", "sai gon, ho chi minh",
    ],
    "Quận 3": [
        "quan 3", "q.3", "q. 3", "q3", "district 3",
        "xuan hoa", "ban co", "nhieu loc", "vo thi sau",
    ],
    "Quận 4": [
        "quan 4", "q.4", "q. 4", "q4", "district 4",
        "xom chieu", "khanh hoi", "vinh hoi",
    ],
    "Quận 5": [
        "quan 5", "q.5", "q. 5", "q5", "district 5",
        "cho quan", "an dong", "cho lon",
    ],
    "Quận 6": [
        "quan 6", "q.6", "q. 6", "q6", "district 6",
        "binh tay", "binh tien", "binh phu", "phu lam",
    ],
    "Quận 7": [
        "quan 7", "q.7", "q. 7", "q7", "district 7",
        "tan thuan", "phu thuan", "tan my", "tan hung", "phu my hung",
    ],
    "Quận 8": [
        "quan 8", "q.8", "q. 8", "q8", "district 8",
        "chanh hung", "binh dong", "phu dinh",
    ],
    "Quận 10": [
        "quan 10", "q.10", "q. 10", "q10", "district 10",
        "vuon lai", "dien hong", "hoa hung",
    ],
    "Quận 11": [
        "quan 11", "q.11", "q. 11", "q11", "district 11",
        "minh phung", "binh thoi", "hoa binh", "phu tho",
    ],
    "Quận 12": [
        "quan 12", "q.12", "q. 12", "q12", "district 12",
        "dong hung thuan", "trung my tay", "tan thoi hiep", "thoi an", "an phu dong",
    ],
    "Bình Thạnh": [
        "binh thanh", "gia dinh", "binh thanh", "thanh my tay", "binh loi trung", "binh quoi",
    ],
    "Gò Vấp": [
        "go vap", "hanh thong", "an nhon", "thong tay hoi", "an hoi dong", "an hoi tay",
    ],
    "Phú Nhuận": [
        "phu nhuan", "duc nhuan", "cau kieu",
    ],
    "Tân Bình": [
        "tan binh", "tan son hoa", "tan son nhat", "tan hoa", "bay hien", "tan son",
    ],
    "Tân Phú": [
        "tan phu", "tay thanh", "tan son nhi", "phu tho hoa", "tan phu", "phu thanh",
    ],
    "Bình Tân": [
        "binh tan", "an lac", "binh hung hoa", "binh tri dong", "tan tao",
    ],
    "TP. Thủ Đức": [
        "thu duc", "hiep binh", "tam binh", "linh xuan", "tang nhon phu",
        "long binh", "long phuoc", "long truong", "cat lai", "binh trung",
        "phuoc long", "an khanh", "thao dien", "an phu",
    ],
    # Đà Nẵng
    "Hải Châu": [
        "hai chau", "hoa cuong", "thanh binh", "thuan phuoc", "thach thang",
        "phuoc ninh", "binh hien", "hoa thuan", "hai chau 1", "hai chau 2",
    ],
    "Ngũ Hành Sơn": [
        "ngu hanh son", "my an", "khue my", "hoa hai", "hoa quy",
    ],
    "Sơn Trà": [
        "son tra", "an hai", "man thai", "tho quang", "nai hien dong", "phuoc my",
    ],
    "Thanh Khê": [
        "thanh khe", "an khe", "hoa khe", "chinh gian", "thac gian", "xuan ha", "tam thuan",
    ],
    # Hải Phòng
    "Hồng Bàng": [
        "hong bang", "ha ly", "hoang van thu", "so dau", "thuong ly", "hung vuong", "trai chuoi",
    ],
}


def build_search_queries(
    base_keywords: List[str],
    province: Optional[str] = None,
    selected_districts: Optional[List[str]] = None,
) -> List[str]:
    """
    Ghép danh sách từ khóa gốc (ngành nghề) với Tỉnh/TP và Quận/Huyện đã chọn.
    - Nếu province rỗng hoặc là NO_LOCATION_LABEL: giữ nguyên từ khóa gốc.
    - Nếu không chọn quận/huyện cụ thể (hoặc chọn 'Cả tỉnh / thành phố'):
      ghép '<từ khóa> <Tỉnh/TP>'.
    - Nếu có chọn 1 hoặc nhiều quận/huyện:
      ghép '<từ khóa> <Quận/Huyện> <Tỉnh/TP>'.
    """
    cleaned_base = [kw.strip() for kw in base_keywords if kw and kw.strip()]
    if not cleaned_base:
        return []

    prov = (province or "").strip()
    if not prov or prov == NO_LOCATION_LABEL:
        return list(dict.fromkeys(cleaned_base))

    # Chuẩn hóa tên tỉnh ngắn gọn dễ ra kết quả trên Maps/Google
    prov_short = prov.replace("TP. ", "") if prov == "TP. Hồ Chí Minh" else prov

    districts = [
        d.strip()
        for d in (selected_districts or [])
        if d and d.strip() and d.strip() != ALL_PROVINCE_LABEL
    ]

    queries: List[str] = []
    seen = set()

    for base in cleaned_base:
        if not districts:
            candidates = [f"{base} {prov_short}"]
        else:
            candidates = []
            for dist in districts:
                d_clean = dist.replace("TP. ", "").strip().lower()
                p_clean = prov_short.replace("TP. ", "").strip().lower()
                # Tránh lặp tên như "TP. Huế Thừa Thiên Huế" hoặc "TP. Bắc Ninh Bắc Ninh"
                if d_clean and (d_clean in p_clean or p_clean in d_clean):
                    candidates.append(f"{base} {dist}")
                else:
                    candidates.append(f"{base} {dist} {prov_short}")

        for q in candidates:
            q_norm = " ".join(q.split())
            key = q_norm.lower()
            if key not in seen:
                seen.add(key)
                queries.append(q_norm)

    return queries
