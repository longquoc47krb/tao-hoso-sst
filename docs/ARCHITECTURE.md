# Kiến trúc

## Khuyến nghị

Giữ lõi Python `sst/` đang chạy, tách thành các lớp rõ ràng, rồi mới thay giao diện bằng Tauri. Không viết lại phần Excel: phần này đã đối chiếu khớp với hồ sơ thật.

```
React + TS + Tailwind + shadcn/ui + Zustand + Zod   (ui/)
        │  lệnh Tauri
Tauri v2 (vỏ mỏng: hộp thoại file, khởi chạy sidecar)
        │  JSON-RPC qua stdin/stdout, không mở cổng mạng
Python sidecar: API (Pydantic) → dịch vụ → domain
        ├─ excel/   (xlsx_va hiện có)
        ├─ numbering/, scheduling/ (CP-SAT), templates/
        └─ db/      (SQLite)
```

Rủi ro trên máy hiện tại: thiếu `C:\Windows\Installer` nên cài đặt MSI lỗi 1632. Tauri cần Rust, MSVC Build Tools, WebView2; phải thử cài trước khi cam kết (TASKS T1.2). Phương án dự phòng: giữ Tkinter, vẫn làm toàn bộ lớp dịch vụ, SQLite, lịch mới.

## Quyết định kỹ thuật

| Việc | Chọn | Lý do |
|---|---|---|
| Đọc Excel | openpyxl (`data_only`), xlrd cho `.xls` | Đang dùng |
| Ghi Excel | `sst/xlsx_va.py` vá trực tiếp XML | openpyxl ghi lại file làm mất một số thành phần biểu mẫu |
| pywin32/COM | Chỉ dùng cho xem trước PDF/in nếu cần | Phụ thuộc máy có Excel |
| Word | Chưa đưa vào | Chưa có biểu mẫu Word nào được dùng |
| Lịch | OR-Tools CP-SAT | Theo yêu cầu |
| AI API | Không dùng | Offline, riêng tư |

## Cấu trúc thư mục đề xuất

```
backend/sst/
  api/          # JSON-RPC, mô hình Pydantic
  domain/       # kiểu dữ liệu, quy tắc (không đọc/ghi file)
  importing/    # đọc danh sách, mapping cột
  numbering/
  scheduling/
  excel/        # xlsx_va, ghi an toàn
  documents/    # quyết định, sổ, thẻ, chứng nhận
  templates/
  db/           # schema, migration, repository
  services/     # trình tự preview → commit
ui/src/         # pages/, wizard/, components/, stores/, api/
ui/src-tauri/
config/         # quy định theo phiên bản (không chứa tên người)
tests/          # chỉ dữ liệu giả lập
docs/
```

Chuyển dần: mỗi lần dời một module, giữ test chạy được, app Tkinter vẫn dùng được cho tới khi giao diện mới thay đủ chức năng.

## Luật phụ thuộc

`domain` không import gì ở tầng ngoài. Giao diện không tự tính số hay giờ học. Chỉ `services` được gọi ghi file.
