# PRD — Safety Training Manager (STM)

Ngày lập: 26/12/2026. Trạng thái: bản nháp, chờ chủ dự án duyệt mục 6 và 7. M2, M5, Q3 đã chốt ngày 26/12/2026.

## 1. Mục tiêu

Lập hồ sơ **sau** huấn luyện (ATVSLĐ NĐ44, hóa chất NĐ25, điện NĐ62, SCC): đọc danh sách học viên, đối chiếu lịch đã diễn ra, cấp số chứng nhận/thẻ, tạo quyết định, sổ theo dõi, thẻ, chứng nhận. Giao diện tiếng Việt, chạy offline trên Windows, 1 người dùng, 1 máy.

Ngoài phạm vi: đăng ký khóa học, đặt lịch giảng viên, nhắc lịch, lịch tương lai.

## 2. Hiện trạng (app SST-HoSo trong repo)

| Yêu cầu | Đã có | Còn thiếu |
|---|---|---|
| Import danh sách | XLSX, XLS; 3 dạng file | CSV, ghép cột tự chọn, nhớ mapping, sửa trực tiếp trên bảng |
| Nhóm NĐ44, NĐ25, NĐ62, SCC | Có | Cấu hình có phiên bản và ngày hiệu lực (mới có cho căn cứ SCC) |
| Giảng viên | Danh sách tên, người dùng chọn tay | Hồ sơ năng lực, phạm vi giảng dạy, thời hạn |
| Cấp số, ghi sổ, ghi thẻ | Có; chống ghi trùng; sao lưu và khôi phục | Cấu hình quy tắc đánh số, nhật ký khi app bị tắt giữa chừng |
| Quyết định, sổ, thẻ, chứng nhận | Có | Xem trước đầy đủ trên giao diện |
| Lịch | Xếp **từ hôm nay trở đi**; nhập buổi đã học | Đổi sang hồi cứu (xem SCHEDULING_ENGINE.md) |
| Template Manager | Vị trí cột viết trong code | Cấu hình ngoài code |
| Database, audit log | File JSON lịch sử | SQLite |

## 3. Module

Dashboard; Tạo hồ sơ (wizard 7 bước); Hồ sơ; Học viên; Công ty; Giảng viên; Nội dung huấn luyện; Lịch đối chiếu; Chứng nhận; Thẻ an toàn; Template; Thư mục dữ liệu; Lịch sử và backup; Cài đặt.

## 4. Yêu cầu phi chức năng

- Không ghi đè file khi file đã đổi, đang mở trong Excel, hoặc không chắc đúng file.
- Không tự tạo thông tin tham gia, kết quả, chữ ký, thời gian học.
- App không gửi dữ liệu học viên ra ngoài. CCCD lưu và hiển thị đầy đủ, không che (chốt 26/12/2026); không ghi vào log.
- UI: sidebar, stepper 7 bước, bảng thao tác bằng bàn phím, sáng/tối, navy–xanh dương–trắng; trạng thái xanh lá/vàng/đỏ/xám kèm chữ (không chỉ dùng màu).

## 5. Tiêu chí nghiệm thu

1. Lập lại một hồ sơ thật trên bản sao cho kết quả khớp bản làm tay (đã đạt với một hồ sơ NĐ44 nhóm 2 + 3, ngày 26/12/2026; chưa mở và in thử bằng Excel).
2. Xử lý lại hồ sơ đã có không cấp số mới.
3. Số trong sổ khớp 100% với file theo dõi và file thẻ.
4. Lỗi giữa chừng khi ghi: mọi file về trạng thái cũ.

## 6. Mâu thuẫn giữa yêu cầu mới và điều đã chốt trước

Tài liệu này tạm lấy cột "Đề xuất". Cần chủ dự án xác nhận.

| # | Đã chốt / đang chạy | Yêu cầu mới | Đề xuất |
|---|---|---|---|
| M1 | Luôn ghép 8 giờ pháp luật, gồm nhóm 1, 2, 3, 5 | Ưu tiên học riêng; ghép nhóm 1, 2, 5, 6; không tự ghép nhóm 3 với các nhóm này | Theo yêu cầu mới, có tùy chọn |
| M2 | Bỏ qua Chủ nhật, ngày lễ khi đề xuất ngày | Không tự loại T7, CN, lễ | **Đã chốt: loại Chủ nhật và ngày lễ** (thứ Bảy vẫn tính) |
| M3 | Xếp sớm nhất có thể, từ hôm nay | Chỉ dùng khoảng thời gian quá khứ đã xác nhận | Theo yêu cầu mới |
| M4 | File riêng cho mỗi nhóm: `Theo doi cap chung nhan nhom {n}.{năm}.xlsx`, sheet `Thong tin cap chung Nhan` | Một file chung, sheet N1/N2/N5/N6 | **Năm 2027: một file chung, sheet `Theo doi N1/N2/N5/N6`** (2026 vẫn là file riêng từng nhóm). App đã đọc và ghi được (26/12/2026) |
| M5 | Chỉ giữ 4 số cuối CCCD | Có trường CCCD, nhận diện người theo CCCD | **Đã chốt: giữ đầy đủ số, không ẩn.** Code đã đổi (26/12/2026) |
| M6 | Cần thêm hàng hóa nguy hiểm, đào tạo nghề | Không nhắc tới | Để sau giai đoạn 6, khi có mẫu |
| M7 | Đề xuất ngày ưu tiên ghép (Mode C bản bổ sung 1: tận dụng ghép xếp thứ 2) | Bản sau: học riêng trước | Theo bản sau |

## 7. Yêu cầu chưa xác định

- **Q1.** Công nghệ: chuyển hẳn sang Tauri + React, hay giữ giao diện Tkinter và nâng cấp dần? (ARCHITECTURE.md)
- **Q2.** M1–M5 ở trên.
- **Q3.** Đã chốt: lưu CCCD đầy đủ, không ẩn. Còn mở: danh sách ngày Tết, Giỗ Tổ và nghỉ bù năm 2026 (cấu hình đang trống).
- **Q4.** Đã chốt: nhóm 4 không có sổ cấp số riêng; sổ trong file quyết định tra VLOOKUP về file danh sách gốc (01/01/2027).
- **Q5.** NĐ25: nhóm có chuỗi số riêng hay chung một chuỗi trong file.
- **Q6.** SCC: biểu mẫu và quy trình đầy đủ, chuỗi số.
- **Q7.** Chương trình từng nhóm: danh sách nội dung, số giờ, nội dung nào ghép được (đặc biệt chuyên đề nhóm 3).
- **Q8.** "Số GCT" là gì so với số quyết định hiện nay, đặt ở đâu trên biểu mẫu.
- **Q9.** Mã số thuế, địa chỉ công ty lấy từ đâu; có in lên hồ sơ nào.
- **Q10.** Quy tắc hủy số và cấp lại.
- **Q11.** Đã có bản ký TT 58/2026 chưa.
