# Loại hồ sơ tùy chọn

Cho phép khai thêm loại hồ sơ ngoài NĐ44, NĐ25, NĐ62, SCC mà không sửa code. Bốn loại cũ giữ nguyên.

## Đã chốt (31/12/2026)

| Nội dung | Quyết định |
|---|---|
| Phạm vi | Loại hồ sơ mới, không phải file kèm theo của 4 loại cũ |
| File mẫu | Chỉ `.xlsx`, chỗ điền ghi `{BIEN}` ngay trong ô |
| Đầu ra | File quyết định theo công ty; sổ cấp số cộng dồn. Chưa làm file thẻ, file in chứng nhận |
| Khai báo | Màn hình "Loại hồ sơ" trong app, có nút kiểm tra thử bằng dữ liệu giả |
| Quy tắc | Giờ, thời hạn, cấp gì; điều kiện áp dụng; cách tách file; đánh số riêng |
| Đánh số | Người dùng khai dạng số; mỗi năm lại từ 1; số lớn nhất trong sổ Excel là nguồn đúng |
| Nguồn biến tự đặt | Nhập khi tạo hồ sơ; lưu theo công ty; cột trong file nhập; giá trị cố định |
| Mẫu thật | Chưa có: làm khung trước với mẫu giả ghi rõ MOCK DATA |

Thay cho đề xuất M6 trong PRD (để loại mới sau giai đoạn 6).

## Thiết kế đề xuất

### Một loại hồ sơ gồm

- Mã (dùng trong cột Nghị định của file nhập) và tên hiển thị.
- Danh sách nhóm; mỗi nhóm có số giờ, số năm hiệu lực, cấp gì (chỉ là chữ ghi vào hồ sơ).
- Mẫu quyết định, mẫu sổ cấp số.
- Điều kiện áp dụng: theo nhóm, lần đầu/định kỳ, công ty.
- Cách tách: một file cho công ty, mỗi lớp một file hoặc sheet, mỗi học viên một file.
- Dạng số, ví dụ `{STT}/{MA}/{NAM}`.
- Biến tự đặt: tên, nguồn, bắt buộc hay không.

Cấu hình lưu ở `loai_ho_so.json` cạnh `cau_hinh.json`. File này và giá trị theo công ty là dữ liệu thật: gitignore.

### Biến

- Biến có sẵn: tên, địa chỉ công ty, số GCT, số và ngày quyết định, giảng viên, ngày học, tổng số học viên; họ tên, ngày sinh, giới tính, chức vụ, CCCD, đơn vị, số cấp, thời hạn.
- Dòng có biến học viên được nhân theo danh sách, giữ định dạng và chiều cao dòng.
- Mẫu có biến chưa khai, hoặc biến bắt buộc còn trống: báo lỗi, chưa ghi gì.
- App ghi giá trị, không tạo công thức hay liên kết giữa các file.

### Soạn mẫu

- Tên biến viết đúng như đã khai, chữ in không dấu: `{HO_TEN}`. Biến lạ: app báo sheet, ô và không tạo file.
- Các dòng có biến học viên trên một sheet phải liền nhau; cả khối được lặp cho từng người.
- Công thức, ô gộp, vùng in và hình nằm dưới khối được dời xuống; `SUM` trên dòng học viên được kéo dài.
- Không ghi biến ở đầu trang, chân trang, hộp chữ; khối học viên không nằm trong bảng (Table); ô gộp không vắt qua khối.
- Ô chỉ có một biến: số giữ dạng số; ngày ghi chữ `dd/mm/yyyy`.

### Sổ cấp số

- Mỗi loại, mỗi năm một file `So cap so <mã>.<năm>.xlsx`, tạo từ mẫu sổ (`sst/so_cap.py`). Vị trí cột đọc từ dòng `{BIEN}` của mẫu.
- Mẫu sổ có đúng một dòng học viên, ngay dưới dòng tiêu đề; bên dưới không có chữ hay công thức.
- Ô chỉ chứa một biến, bắt buộc: `{SO_CAP}`, `{HO_TEN}`, `{NGAY_SINH}`, `{NGAY_HOC}`, `{SO_QD}`, `{TEN_CONG_TY}` hoặc `{DON_VI}`; thêm `{NHOM}` nếu loại có từ hai nhóm.
- Đầu sổ chỉ dùng `{NAM}`, `{MA}`, `{TEN_LOAI}` và biến cố định.
- Số mới = số lớn nhất + 1. Có số không đúng dạng đã khai thì dừng, không đoán.
- Đã có dòng trùng họ tên, ngày sinh, ngày học, công ty, nhóm: dùng lại số, không ghi thêm.
- Tạo lại hồ sơ giữ số cũ, kể cả khi sửa đúng một thông tin (cùng số quyết định và công ty).
- Ghi qua `sst/xlsx_va.py` và `sst/an_toan.py`: sổ và quyết định cùng ghi được hoặc cùng không.

### Chỗ code phải mở

Danh sách loại đang viết cứng ở `co_ban.NGHI_DINH`, `doc_file._nghi_dinh`, `kiem_tra`, `chon_nhom`, `lam_nhanh.TEN_ND`, `phien`, `tinh_gio`, `giang_vien`. Loại mới đi đường dựng riêng (đọc cấu hình), không thêm nhánh vào `_qd44`…`_qdscc`.

## Chốt thêm (31/12/2026)

| # | Câu hỏi | Đã chốt |
|---|---|---|
| H1 | Một chuỗi số cho cả loại hay riêng từng nhóm? | Chọn được khi khai loại |
| H2 | File của loại mới lưu ở đâu? | Thư mục `HO SO <tên loại>` cạnh `HO SO HUAN LUYEN`, chia theo tháng |
| H3 | Số và ngày quyết định | Nhập tay mỗi hồ sơ, như 4 loại cũ |
| H4 | Loại mới có ghép giờ pháp luật với loại khác không? | Không ghép |

## Thứ tự làm

1. Cấu hình loại hồ sơ và bộ điền `{BIEN}` (mẫu MOCK DATA, có test).
2. Sổ cấp số và đánh số.
3. Nhận loại mới từ file nhập, chia ngày, "Làm nhanh".
4. Màn hình "Loại hồ sơ".
