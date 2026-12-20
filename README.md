# 🎯 DataSniper — Công cụ cào Sale Leads (Google Maps & Facebook)

## Cách sử dụng nhanh (dành cho mọi người, không cần rành kỹ thuật)
1. **Giải nén** cả thư mục `DataSniper` ra Desktop (chuột phải vào file `.zip` → *Extract All...*).
2. **Nhấp đúp `DataSniper.exe`** (logo **STRONG DATA**).
   - *Lần đầu mở trên máy mới:* cửa sổ sẽ tự cài đặt thư viện & trình duyệt (~1–2 phút, chỉ cần chờ xong là giao diện tự bật lên).
   - *Nếu máy chưa có Python 3:* tool sẽ báo rõ và mở trang tải `python.org` — khi cài nhớ tick ô **`Add python.exe to PATH`** rồi bấm *Install Now*.
   - *Từ lần thứ 2 trở đi:* mở thẳng tức thì, không hiện màn hình đen!
3. *(Tùy chọn cho người đã có sẵn data cũ):* bấm **`📥 Nạp file Excel/CSV cũ`** ở cột bên trái → chọn file khách hàng trước đó (nhận nhiều sheet, mọi tên cột `SĐT`/`Phone`/`Hotline`/`Zalo`..., tự khôi phục số `0` đầu) → tool sẽ **tự tránh lặp lại** toàn bộ SĐT cũ khi cào!
4. Chọn **Tỉnh/TP → Quận/Huyện**, nhập ngành nghề (VD: `quán bida`, `quán cafe`, `tiệm nail`), rồi bấm **`▶ Bắt đầu cào dữ liệu`**.

## Nơi lưu kết quả
Tất cả file xuất ra nằm ngay trong thư mục **`output/`**:
- `leads_YYYYMMDD_HHMMSS.xlsx` (và `.csv`) — **chỉ chứa SĐT MỚI** của từng lần chạy (5 cột gốc, giữ nguyên số `0` đầu).
- `master_leads.xlsx` — **file tổng Mini CRM (8 cột)** gộp mọi ngày không trùng SĐT, có sẵn `Ngày cào`, `Trạng thái gọi` (dropdown: *Chưa gọi / Đã gọi / Hẹn lại / Chốt / Không nhu cầu*) và `Ghi chú` — gộp ngày mới **không bao giờ ghi đè** ghi chú cũ!

## Cách gửi cho đồng nghiệp
Chỉ cần gửi file **`DataSniper_Share.zip`** ngoài Desktop (không chứa `venv/`, `output/` hay dữ liệu cá nhân).
