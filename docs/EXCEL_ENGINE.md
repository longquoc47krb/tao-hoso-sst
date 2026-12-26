# Excel Engine

## Đọc

openpyxl `data_only=True`; `.xls` qua xlrd. Dữ liệu sổ làm tay không đồng nhất: ngày có thể là số Excel, ngày, hoặc chữ nhiều kiểu (`14/12, 15/12 và 19/12/2026`); năm sinh có thể là số năm hoặc ngày. Luôn chuẩn hóa trước khi so (`doc_ngay_sinh`, `doc_cac_ngay`).

## Ghi

Vá trực tiếp XML trong file xlsx (`sst/xlsx_va.py`), giữ kiểu ô, merge, hình, công thức, thiết lập in. Không mở rồi lưu lại file biểu mẫu bằng openpyxl.

An toàn (`sst/an_toan.py`): file đang mở → dừng; nội dung đã đổi so với lúc chuẩn bị → dừng; file mới không được đè file có sẵn; sao lưu vào `SAO LUU APP/`; ghi qua file tạm rồi `os.replace`; đọc lại; lỗi thì khôi phục.

## Xác định vùng dữ liệu

- Kiểm tra tiêu đề đúng cột trước khi ghi; sai thì dừng.
- Dòng cuối = dòng cuối có dữ liệu ở cột họ tên; không tính dòng tổng cộng hay chữ ký.
- Dòng đích phải trống; dòng mới sao kiểu từ dòng dữ liệu cuối.

## Việc cần làm

| Việc | Ghi chú |
|---|---|
| Journal cho commit nhiều file | Chống tắt máy giữa chừng |
| Test dòng tổng cộng, merged cell trong vùng dữ liệu | Chưa có |
| Thử ghi trên thư mục Google Drive đang đồng bộ | Khóa file của Drive chưa được kiểm chứng |
| CSV, mapping cột | Chưa có |
| Xem trước dạng bảng trong UI; PDF qua Excel COM (tùy chọn) | |
| Kiểm tra mở bằng Excel và in trên phôi | Chưa làm |
