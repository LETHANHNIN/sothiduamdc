# Hệ Thống Quản Lý Thi Đua Trực Tuyến — Trường THPT Mỹ Đức C

Phiên bản **v40** (nâng từ v39).

## Thay đổi ở v40
- **Điểm sổ đầu bài** (`diem_sdb`): tài khoản NHAP_LIEU chỉ sửa/xóa được ô do NHAP_LIEU nhập trong 48 giờ; ô do ADMIN nhập hoặc quá hạn bị khóa (giao diện + RLS + trigger).
- **Bỏ cột `nhat_ky.nguoi_ghi`** (code không dùng, client có thể ghi giả); thông tin người nhập nằm ở `nguoi_nhap` do máy chủ điền.
- **Tab 6 (GVCN)**: NHAP_LIEU chỉ ghi được mục `gvcn` và chỉ đổi họ tên / điểm nhập tay / điểm thưởng; không thêm-bớt GVCN, không đổi lớp.
- **Nhật ký hệ thống** (`nhat_ky_he_thong`, chỉ ADMIN xem): trigger tự lưu mọi lần sửa/xóa ở các bảng chính, kể cả khi gọi API trực tiếp.
- **Lịch sử xóa**: giờ + người xóa do máy chủ ghi; NHAP_LIEU không ghi được lịch sử xóa giả.
- Giao diện: khi máy chủ từ chối một thay đổi thì báo rõ, tải lại dữ liệu đúng và không thử lại vô hạn.

## Cài đặt Supabase
Xem `supabase/README.md` (thứ tự chạy các file SQL, cách kiểm tra).
