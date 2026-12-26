# Lập lịch đối chiếu (hồi cứu)

Gộp ba bản yêu cầu: ghép lớp, xếp lịch thích ứng, lập lịch hồi cứu. Khi khác nhau, bản hồi cứu thắng, trừ điều chủ dự án đã chốt sau đó.

## 1. Nguyên tắc

- Lớp đã học. App chỉ đề xuất phân bổ cho phần **chưa xác định**; đề xuất không phải lịch đã diễn ra.
- Chỉ dùng ngày và khung giờ người dùng xác nhận; ngày kết thúc ≤ hôm nay.
- Loại Chủ nhật và ngày lễ khỏi đề xuất (thứ Bảy vẫn tính). Buổi nhập vào các ngày đó: cảnh báo, không tự sửa.
- Không tự thêm ngày, giảm giờ, đổi giảng viên, sửa ngày để hết xung đột.
- Đơn vị lập lịch là **buổi (session)**, không phải nhóm. Một buổi có nhiều lớp và nhiều module.

## 2. Trạng thái buổi

| Trạng thái | Nghĩa | Engine được đổi | Dùng tạo hồ sơ |
|---|---|---|---|
| IMPORTED | Từ dữ liệu có sẵn | Không | Không (phải xác nhận) |
| PROPOSED | App đề xuất | Có | Không |
| NEEDS_REVIEW | Thiếu thông tin | Có, phần còn thiếu | Không |
| CONFIRMED | Người dùng xác nhận đúng thực tế | Không | Có |
| LOCKED | Đã khóa | Không | Có |
| CONFLICT | Có xung đột | Không tự sửa | Không |

```
IMPORTED ─┬→ NEEDS_REVIEW → CONFIRMED → LOCKED
PROPOSED ─┘        ↕
                CONFLICT
```
Mở khóa hoặc sửa buổi CONFIRMED là thao tác thủ công, ghi audit.

## 3. Nội dung và ghép

`category`: GENERAL_LAW, GENERAL_SAFETY, SPECIALIZED_TOPIC, JOB_SPECIFIC, PRACTICAL, ASSESSMENT.
`sharing_policy`: ALLOWED, CONDITIONAL, FORBIDDEN (thay cho SHARED/CONDITIONAL/EXCLUSIVE của bản đầu). Mặc định FORBIDDEN. Tên giống nhau không có nghĩa là ghép được; phải có trong ma trận tương thích.

- Nhóm 1, 2, 5, 6: ghép một ngày pháp luật.
- Nhóm 3: chia lớp theo nội dung, công ty, dữ liệu lớp thật. Có thể học riêng, chung 1–2 ngày pháp luật, chung 1 ngày chuyên đề tương thích, hoặc kết hợp.
- Buổi chuyên đề ghép chia module; lớp chỉ được tính giờ của module áp dụng cho mình.

## 4. Thời lượng

- Giờ thực tế của một người = hợp các buổi họ dự, mỗi buổi tính một lần.
- Giờ được công nhận cho mỗi đăng ký = tổng module áp dụng cho lớp đó. Một giờ pháp luật chung có thể được công nhận cho nhiều chương trình nếu quy tắc cho phép, nhưng không làm tăng giờ thực tế.
- `session_attendance` duy nhất theo (buổi, người); liên kết tới nhiều đăng ký.

Ví dụ thật đã gặp: người học N2 và N3 trong các ngày chồng nhau cần 72 giờ trong khi các ngày ghi nhận chỉ đủ 64 giờ. Kết quả đúng là cảnh báo để đối chiếu, không phải tự xếp lại.

## 5. Mô hình CP-SAT

Khe thời gian: chia mỗi khung xác nhận thành ô 30 phút.
Biến: `x[m,t]` module m bắt đầu tại ô t; `y[m,g]` giảng viên g dạy m; `z[S,m]` lớp S dự module m (khi ghép, nhiều lớp chung một m).

Ràng buộc cứng: buổi CONFIRMED/LOCKED cố định; người học và giảng viên không chồng giờ (NoOverlap); đủ giờ từng nội dung; đủ nội dung đặc thù; chỉ ghép nội dung tương thích; giảng viên thuộc danh sách đã dạy đợt này và đúng phạm vi; ≤ 8 giờ/người/ngày; ≤ 6 lớp, ≤ 120 người/buổi ghép.

Tối ưu theo thứ tự từ điển (giải xong tầng trên thì cố định giá trị rồi giải tầng dưới, không dùng trọng số cộng dồn).

| Tầng | Mode A — học riêng (mặc định) | Mode B — cân bằng | Mode C — gọn ngày |
|---|---|---|---|
| 1 | Ít ghép chuyên đề | Ít ghép chuyên đề khác nhau | Ít ngày |
| 2 | Ít ghép pháp luật | Ít (ngày + buổi giảng + lớp ghép) | Ít buổi giảng |
| 3 | Ít cặp lớp chung ngày | Ít cặp lớp chung ngày | Ít chờ |
| 4 | Ít chờ, ít đổi giảng viên, ít chia nhỏ | Ít chờ, ít đổi giảng viên | Ít đổi giảng viên |

Mode A cho đúng thứ tự: riêng khác ngày → riêng cùng ngày khác giờ → ghép pháp luật → ghép chuyên đề → kết hợp. Còn ngày trống mà vẫn ghép là lỗi thuật toán (có test).

Lưu ý: Mode B trộn tổng ở tầng 2; hệ số cụ thể cần chủ dự án duyệt trên ví dụ thật.

## 6. Không tìm được phương án

Trả `INFEASIBLE`. Dùng assumption literals của CP-SAT để nêu nhóm ràng buộc xung đột (thiếu ngày, trùng học viên, không có giảng viên đúng phạm vi…) và đề nghị người dùng bổ sung dữ liệu.

## 7. Giải thích

Mỗi lớp ghép/tách kèm mã lý do và câu tiếng Việt, ví dụ: `SEPARATE_ENOUGH_DAYS`, `MERGED_LAW_TIME_LIMIT`, `INCOMPATIBLE_TOPIC`, `SHARED_STUDENT`, `NO_QUALIFIED_INSTRUCTOR`, `USER_LOCKED`. Lưu trong `training_schedules.explanation_json`.

## 8. Giao diện

Timeline/lịch; nút Ghép, Tách, Đề xuất; khóa buổi; đánh dấu ngày có học; lọc nội dung chung; tùy chọn (ưu tiên học riêng, cho ghép pháp luật, cho ghép chuyên đề, cho nhiều lớp cùng ngày, giới hạn số lớp ghép). Tối đa 3 phương án, mỗi phương án nêu số ngày, số lớp riêng/ghép, số ngày chung, số giảng viên, số xung đột, mức đáp ứng, lý do. Thẻ buổi ghép hiện nhãn nhóm, số người thực, số lượt đăng ký. Đề xuất và đã xác nhận khác nhau bằng cả nhãn chữ và màu.

## 9. Khác với code hiện tại

`sst/xep_lich.py` chỉ xếp từ hôm nay trở đi, luôn ghép khi bật, ghép pháp luật cho nhóm 1, 2, 3, 5 và tự chọn giảng viên theo chuyên môn. Tất cả đều trái mục 1–3, nên phần này viết mới; `sst/tinh_gio.py` (tính giờ, người vắng) dùng lại được.
