# Workflow

## Wizard 7 bước

| Bước | Việc | Chặn khi |
|---|---|---|
| 1 Import | Chọn file/sheet, nhận dòng tiêu đề, ghép cột (nhớ lại), chuẩn hóa, sửa trực tiếp, thống kê; giữ dữ liệu gốc | Thiếu trường bắt buộc theo loại hồ sơ |
| 2 Loại hồ sơ | Chọn NĐ44/25/62/SCC, nhóm, số GCT, thời gian, địa điểm, công ty; đề xuất phân loại để xác nhận | Người chưa phân loại |
| 3 Giảng viên | Chọn người đã dạy; ma trận giảng viên – nội dung – nhóm; cảnh báo | Lớp chưa có giảng viên |
| 4 Trùng và lịch | Trùng bản ghi / nhiều lớp; đối chiếu lịch; xác nhận buổi | Còn buổi chưa CONFIRMED, thiếu giờ |
| 5 Chứng nhận, thẻ | Xác định file đích, tính số dự kiến, phát hiện đã cấp | Không xác định được file hoặc quy tắc số |
| 6 Sổ theo dõi | Dựng từ đúng bộ số ở bước 5 | — |
| 7 Xem trước, xuất | Danh sách file tạo mới/cập nhật, lỗi, cảnh báo | Lỗi đỏ |

Trước bước "Xác nhận" không file gốc nào bị đổi và số hiển thị chỉ là dự kiến.

## Trạng thái hồ sơ

```mermaid
stateDiagram-v2
  [*] --> Draft
  Draft --> Validated: kiểm tra đạt
  Validated --> Preview
  Preview --> Draft: sửa
  Preview --> Committing: xác nhận
  Committing --> Completed
  Committing --> Failed: đã khôi phục
  Failed --> Draft
  Completed --> Amended: sửa, giữ số
  Amended --> Committing
  Draft --> Cancelled
```

## Trình tự commit

1. Khóa hồ sơ (một tiến trình app).
2. Kiểm tra lại dữ liệu.
3. So hash file đích với lúc xem trước; khác thì dừng, xem trước lại.
4. Đọc lại số cuối, kiểm tra trùng.
5. Ghi journal; sao lưu.
6. Ghi từng file qua file tạm, đọc lại so khớp.
7. Đối chiếu số giữa sổ, file theo dõi, file thẻ.
8. Lưu lịch sử, đóng journal.

Lỗi ở bước 6–7: khôi phục tất cả. App bị tắt giữa chừng: lần mở sau đọc journal dở và đề nghị khôi phục (phần này chưa có trong code).

## Idempotency

Một đăng ký (người, công ty, ngày học, nội dung) đã có trong sổ thì không thêm dòng, không cấp số mới. So ngày theo giá trị, không theo cách viết. Hồ sơ đã tồn tại: cho mở hoặc sửa.
