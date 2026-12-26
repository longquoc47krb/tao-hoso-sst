# Template

Mục tiêu: thêm biểu mẫu mà không sửa code.

## Cấu hình một template

```json
{
  "name": "So theo doi NĐ44 (MOCK DATA)",
  "type": "ND44", "groups": [1, 2, 5, 6], "version": "1", "effective_from": "2026-01-01",
  "path": "TEMPLATES/mock.xlsx", "sheet": "Data", "header_row": 4, "first_data_row": 5,
  "columns": {"A": "CERTIFICATE_NUMBER", "B": "STUDENT_NAME", "D": "STUDENT_DOB"},
  "cells": {"B2": "COMPANY_NAME"},
  "copy_row": {"style_from": "last", "formulas": true, "height": true},
  "numbering": "cert_nd44", "file_name": "…{COMPANY_NAME}.xlsx", "output_dir": "…",
  "print": {"keep": true}
}
```

Placeholder: COMPANY_NAME, COMPANY_ADDRESS, TAX_CODE, GCT_NUMBER, TRAINING_START_DATE, TRAINING_END_DATE, INSTRUCTOR_NAME, STUDENT_NAME, STUDENT_DOB, STUDENT_GROUP, CERTIFICATE_NUMBER, SAFETY_CARD_NUMBER, TOTAL_STUDENTS.

## Mapping thật hiện có (dùng làm cấu hình khởi tạo)

Lấy từ `sst/ghi_du_lieu.py` (`TIEU_DE`, `VI_TRI`).

| Loại | Sheet | Dòng tiêu đề / dữ liệu đầu | Cột |
|---|---|---|---|
| CN NĐ44 | Thong tin cap chung Nhan | 4 / 5 | A số, B họ tên, C giới tính, D sinh, E chức vụ, F CCCD, G đơn vị, H ngày HL, I thời hạn, J ngày ký, K quốc tịch, L ngày HL ngắn |
| CN NĐ25 | Thong tin cap chung Nhan | 4 / 5 | A–H như trên, I ngày ký, J phụ trách, K ngày làm, L quốc tịch |
| SCC | Thong tin cap chung Nhan | 2 / 4 | A số, B họ tên, C sinh, D CCCD, E chức vụ, F MSNV, G công ty, H ngày HL, I thời hạn, J ngày ký |
| Thẻ NĐ44 | Thong tin cap the | 3 / 16 | A số, B họ tên, C sinh, D chức vụ, E nội dung, F đơn vị, G ngày HL, H thời hạn, I ngày ký, J ngày HL ngắn, K ngày cấp |
| Thẻ NĐ62 | Thong tin cap the | 3 / 18 | A số, B họ tên, C công việc, D công ty, E bậc, F cấp ngày, G ngày cấp, H năm sinh |

## Sổ chứng nhận 2027 (nhóm 1, 2, 5, 6)

File `Theo doi cap chung nhan 2027 - Nhom 1 2 5 6.xlsx`; sheet `Huong dan`, `Theo doi N1/N2/N5/N6`, `In`.

- Tiêu đề dòng 4; theo sheet hướng dẫn, nhập từ **dòng 6** (2026: dòng 5). Số CC từ 1, riêng từng nhóm.
- Cột: A–L như sổ 2026; thêm M ngày ký (dạng ngày), N MSNV, P người phụ trách, Q ngày làm.
- Cột I, L, M do add-in SST v3.1 tự tính khi gõ tay. App ghi thẳng giá trị; cần thử mở bằng Excel có add-in.
- Cột F (CMND) định dạng `000000000`: ghi CCCD dạng chữ để giữ đủ số.
- Sheet `In`: E32 chọn nhóm, E33 số CC, E36 mẫu (nhóm 2), E37 kết quả. Dùng được thay cho việc app tự dựng file in (cần xác nhận).

## Màn hình

Xem trước lưới ô, bấm ô để gán trường, kiểm tra thử bằng dữ liệu giả, lưu thành phiên bản mới. Không ghi đè template.
