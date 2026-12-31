# TASKS

## Chờ chủ dự án
- [ ] Trả lời Q1–Q11 và M1–M7 trong docs/PRD.md
- [ ] Gửi chương trình huấn luyện từng nhóm (nội dung, số giờ, phần ghép được)
- [ ] Gửi biểu mẫu nhóm 4, SCC
- [ ] Mở hồ sơ app tạo bằng Excel, in thử trên phôi

## Loại hồ sơ tùy chọn (docs/HO_SO_TUY_CHON.md)
- [x] Xác nhận H1–H4 (31/12/2026)
- [ ] Gửi mẫu thật (quyết định, sổ cấp số) khi có
- [x] C1 Cấu hình loại hồ sơ (`sst/loai_ho_so.py`), bộ điền `{BIEN}` (`sst/dien_bien.py`)
- [x] C2 Sổ cấp số, đánh số (`sst/so_cap.py`)
- [ ] C3 Nhận loại mới từ file nhập, chia ngày, Làm nhanh
- [ ] C4 Màn hình "Loại hồ sơ"

## Giai đoạn 1
- [ ] T1.1 Fixture giả lập (sổ, file thẻ, file nhập) đánh dấu MOCK DATA; test không đọc `mau/` thật
- [ ] T1.2 Thử cài Rust, MSVC Build Tools, WebView2 trên máy này
- [ ] T1.3 Tách kiểu dữ liệu và quy tắc vào `domain`
- [ ] T1.4 Cấu hình quy định có phiên bản và ngày hiệu lực
- [x] T1.6 Giữ CCCD đầy đủ: bỏ cắt 4 số, ghi vào cột CCCD của sổ, sửa test
- [ ] T1.7 Bổ sung ngày lễ 2026 vào cấu hình
- [x] T1.8 Đọc/ghi sổ chung 2027 nhóm 1, 2, 5, 6; 12 QĐ mẫu 2027 trỏ sang sổ mới
- [x] T1.9 Liên kết thẻ an toàn trong 12 QĐ mẫu 2027 trỏ `THE AT 2027/0 THE AT mẫu.xlsx`
- [ ] T1.10 Mở bằng Excel: sổ 2027 (add-in SST), QĐ tạo ra, sheet In
- [ ] T1.5 Sửa `chay_thu.bat`, `build.bat` (đang gọi `py -3.12`, không chạy)

## Giai đoạn 2–7
Xem docs/ROADMAP.md; chia nhỏ khi bắt đầu giai đoạn.

## Đã xong
- [x] Tạo lại hồ sơ: sao lưu, ghi đè, giữ số
- [x] Đối chiếu sổ ghi tay theo giá trị ngày
- [x] Chạy thử một hồ sơ NĐ44 thật trên bản sao
- [x] Bộ tài liệu thiết kế
