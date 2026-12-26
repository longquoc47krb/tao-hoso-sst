# Quy tắc nghiệp vụ

Nhãn: **[chốt]** đã xác nhận; **[code]** app đang làm vậy; **[?]** chưa xác nhận, không được suy đoán.
Các con số trong `cau_hinh.mau.json` chưa được kiểm tra với văn bản gốc.

## Chương trình

| NĐ44 nhóm | Giờ lần đầu | Hạn (năm) | Đầu ra |
|---|---|---|---|
| 1 | 16 | 2 | Giấy chứng nhận |
| 2 | 48 | 2 | Giấy chứng nhận |
| 3 | 24 | 2 | Thẻ an toàn |
| 4 | 16 | 1 | Ghi sổ theo dõi, không tự cấp số |
| 5 | 16 | 2 | Giấy chứng nhận |
| 6 | 4 | 2 | Giấy chứng nhận |

- Định kỳ NĐ44 bằng một nửa giờ. **[chốt]**
- Giờ NĐ25, NĐ62, SCC: theo cấu hình. **[code]**
- Tối đa 8 giờ/ngày/người; khung 7:30–11:30, 13:00–17:00. **[chốt]**
- Một buổi ghép tối đa 6 lớp, 120 người. **[chốt]**

## Định tuyến file

| Hồ sơ | File đích |
|---|---|
| NĐ44 nhóm 1, 2, 5, 6 (từ 2027) | `HO SO HUAN LUYEN/Theo doi cap chung nhan 2027 - Nhom 1 2 5 6.xlsx`, sheet `Theo doi N{n}` |
| NĐ44 nhóm 1, 2, 5, 6 (2026) | `HO SO HUAN LUYEN/Theo doi cap chung nhan nhom {n}.2026.xlsx` |
| NĐ44 nhóm 3 | `HO SO HUAN LUYEN/THE AT {năm}/THE AT {công ty}.xlsx` |
| NĐ25 | `HO SO NĐ25/Theo doi cap chung nhan ND25…xlsx` |
| NĐ62 | `HO SO DIEN NĐ62/TH ATD/THE ATD NĐ62 {công ty}.xlsx` |
| SCC | `HO SO SO CAP CUU/Theo doi cap chung nhan SCC…xlsx` |

Tên công ty gần giống file đã có (tương đồng ≥ 0,8 sau khi bỏ loại hình doanh nghiệp): bắt người dùng chọn, không tự tạo file mới. **[code]**

## Học viên

- Trùng bản ghi (cùng người, cùng lớp): hợp nhất sau khi xác nhận.
- Một người nhiều lớp: hợp lệ, không xóa.
- Nhận diện: số CCCD, mã nhân viên, họ tên, ngày sinh, công ty. Chỉ trùng họ tên: cảnh báo, người dùng quyết.
- CCCD/hộ chiếu: giữ đầy đủ, không che, ghi vào cột CCCD của hồ sơ; giữ dạng chữ để không mất số 0 đầu. Không ghi vào log, không đưa vào repo. **[chốt]**
- Ngày học: không đề xuất vào Chủ nhật, ngày lễ. Dữ liệu nhập có ngày đó thì cảnh báo, không tự sửa. **[chốt]**

## Giảng viên

- Người dùng chọn tay. **[chốt]** App không tự bổ sung hay thay người.
- App cảnh báo (không chặn): ngoài phạm vi đã xác nhận, hồ sơ năng lực hết hạn, trùng giờ.
- Không suy ra đủ điều kiện chỉ từ tên bằng cấp.

## Ghép lớp

- Nhóm 1, 2, 5, 6 NĐ44 được học chung một ngày pháp luật.
- Nhóm 3: xem SCHEDULING_ENGINE.md mục 3.
- Không mở rộng sang nhóm 4, NĐ25, NĐ62, SCC khi chưa có quy tắc. **[?]**
- Nhiều công ty học chung là thường xuyên. **[chốt]**
- Tham gia phần chung không đủ để được cấp chứng nhận.

## Cấp chứng nhận

Chỉ cấp khi: buổi học đã xác nhận, đủ thời lượng từng nội dung, có kết quả. Kết quả mặc định "Đạt" **[chốt]**, hiển thị để người dùng sửa trước khi ghi. Coi như học đủ, chỉ ghi khi có người vắng. **[chốt]**

## Sửa hồ sơ đã lập

Giữ số cũ, sao lưu rồi ghi đè. **[chốt, code]** Số đã hủy không dùng lại. Số bị khuyết không tự lấp.
