# Numbering Engine

## Quy tắc đang dùng (từ code, đã khớp một hồ sơ NĐ44 thật)

| Loại | Dạng hiển thị | Phạm vi chuỗi số |
|---|---|---|
| Chứng nhận NĐ44 | `{số}/N{nhóm}/{năm}` | Mỗi nhóm (file 2026 hoặc sheet 2027), mỗi năm, từ 1 |
| Thẻ an toàn NĐ44 nhóm 3 | `{số}/{năm}/TATLĐ` | Mỗi file thẻ công ty, mỗi năm |
| Chứng nhận NĐ25 | `{số}/N{nhóm}-NĐ25/{năm}` | File NĐ25, mỗi năm (chung giữa các nhóm) **[cần xác nhận]** |
| Thẻ điện NĐ62 | `{số}/{năm}/HLATMN/TATĐ` | Mỗi file thẻ công ty, mỗi năm |
| SCC | `{số}/{năm}-CNSCC` | File SCC, mỗi năm **[cần xác nhận]** |
| Quyết định | `{stt:02}-{tháng:02}/QĐ-CNKQHL` | Người dùng nhập; do một người cấp |

Số kế tiếp = số ở **dòng cuối** cùng năm + 1; năm mới từ 1. Nếu dòng cuối không phải số lớn nhất thì cảnh báo. Gặp số đã dùng thì bỏ qua và báo. Không lấp số khuyết. Không dùng STT làm số.

## Thiết kế tách rời

```
SequenceRule { scope: sheet | file | company | shared(tên), pattern, padding,
               reset: yearly | never, start }
peek(rule, rows, year) -> (số dự kiến, cảnh báo)   # xem trước, không giữ chỗ
allocate(...)                                      # chỉ trong commit, đọc lại file
```

Placeholder của `pattern`: `{seq}`, `{year}`, `{group}`, `{company_code}`, `{month}`; padding kiểu `{seq:04}`. Phần phân tích số đọc được tiền tố, hậu tố, padding từ dữ liệu cũ; không khớp `pattern` thì dừng và hỏi, không đoán.

Chuyển năm: `reset` cấu hình theo chuỗi (hiện tại `yearly`).
