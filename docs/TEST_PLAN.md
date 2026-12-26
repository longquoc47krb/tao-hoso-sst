# Kế hoạch kiểm thử

Chỉ dùng dữ liệu giả lập trong repository (repo công khai).

## Hiện trạng

`pytest`: 59 đạt, 6 lỗi (26/12/2026). Lỗi chủ yếu do test cần sổ giả trong `mau/` (đang là sổ thật) và thiếu `file_nhap/`, cấu hình giảng viên không có chuyên môn. Việc đầu tiên: sinh fixture giả lập để cả bộ chạy độc lập với dữ liệu thật.

## Ca kiểm thử yêu cầu

"Có" = đã có test tương ứng ít nhất một phần.

| # | Ca | Hiện có |
|---|---|---|
| 1 | Import nhiều nhóm | Có |
| 2–3 | Trùng hoàn toàn; trùng họ tên | Có |
| 4 | Một người nhiều nhóm | Có |
| 5 | Một GCT nhiều loại hồ sơ | Có |
| 6–7 | Giảng viên trùng lịch; không đủ điều kiện | 6 có, 7 chưa |
| 8 | Không có lịch hợp lệ | Một phần |
| 9–10 | Công ty chưa có/đã có file thẻ | Có (tên gần giống) |
| 11–12 | Số không liên tục; tiền tố, hậu tố | Một phần |
| 13–15 | Dòng tổng cộng; merged; công thức | 15 một phần |
| 16–17 | File đang mở; đổi sau xem trước | 16 có |
| 18 | Xử lý lại hồ sơ xong | Có, gồm sổ ghi tay |
| 19–20 | Lỗi giữa chừng; khôi phục | Chưa |
| 21 | Đối chiếu số sổ với file cấp | Chưa |
| 22 | Năm mới | Có |

## Ghép lớp

Bốn nhóm học chung pháp luật; một người hai nhóm và cả bốn nhóm (một attendance, nhiều liên kết); một giảng viên dạy lớp ghép; phần chung thiếu giờ cho một nhóm; phần riêng trùng lịch; vắng buổi chung; tách một nhóm; chứng nhận riêng từng nhóm chỉ khi đủ chương trình.

## Lịch thích ứng và hồi cứu

Đủ ngày → nhóm 3 học riêng hết; thiếu ngày → ghép pháp luật; thiếu nữa → ghép chuyên đề; còn ngày trống thì không được ghép; chuyên đề không tương thích; ba lớp tương thích một phần; giảng viên chỉ đủ một số chuyên đề; khóa ngày; INFEASIBLE kèm nguyên nhân; đổi Mode A → C; buổi CONFIRMED/LOCKED không đổi; PROPOSED không vào hồ sơ; ngày tương lai bị từ chối; không đề xuất vào CN/lễ; buổi nhập vào CN/lễ được giữ và cảnh báo; CCCD đầy đủ giữ số 0 đầu và không xuất hiện trong log.
