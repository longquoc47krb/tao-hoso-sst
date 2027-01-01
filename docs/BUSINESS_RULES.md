# Quy tắc nghiệp vụ

Nhãn: **[chốt]** đã xác nhận; **[code]** app đang làm vậy; **[?]** chưa xác nhận, không được suy đoán.
Các con số trong `cau_hinh.mau.json` chưa được kiểm tra với văn bản gốc.

## Chương trình

| NĐ44 nhóm | Giờ lần đầu | Hạn (năm) | Đầu ra |
|---|---|---|---|
| 1 | 16 | 2 | Giấy chứng nhận |
| 2 | 48 | 2 | Giấy chứng nhận |
| 3 | 24 | 2 | Thẻ an toàn |
| 4 | 16 | 1 | Điền thẳng vào sổ trong file quyết định; không cấp số, không ghi file nào khác **[chốt]** |
| 5 | 16 | 2 | Giấy chứng nhận |
| 6 | 4 | 2 | Giấy chứng nhận |

- Định kỳ NĐ44 bằng một nửa giờ. **[chốt]**
- Giờ NĐ25, NĐ62, SCC: theo cấu hình. **[code]**
- Tối đa 8 giờ/ngày/người; khung 7:30–11:30, 13:00–17:00. **[chốt]**
- Một buổi ghép tối đa 6 lớp, 120 người. **[chốt]**
- Lớp trên 120 học viên: app đề xuất tách đều theo thứ tự danh sách, mỗi lớp không quá 120; người dùng bấm mới tách. Sửa được sĩ số từng lớp, tối đa 180 người một lớp. **[chốt 01/01/2027]** Lớp đã có buổi học thì không tự tách. Trong file quyết định, mỗi lớp tách (cột "Tách từ lớp" ở sheet LỚP HỌC) có sheet sổ riêng.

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
- Nhận diện: số CCCD, mã nhân viên, họ tên, ngày sinh, công ty. Chỉ trùng họ tên mà khác năm sinh: không tính là trùng.
- CCCD/hộ chiếu: giữ đầy đủ, không che, ghi vào cột CCCD của hồ sơ; giữ dạng chữ để không mất số 0 đầu. Không ghi vào log, không đưa vào repo. **[chốt]**
- Ngày học: không đề xuất vào Chủ nhật, ngày lễ. Dữ liệu nhập có ngày đó thì cảnh báo, không tự sửa. **[chốt]**
- Cột Ngày huấn luyện viết gọn: từ 3 ngày học liền nhau thành khoảng trong cùng tháng, nghỉ Chủ nhật ở giữa vẫn tính liền (19,21,22,23,24,25/12/2026 → 19-25/12/2026). Khoảng viết bằng `-` không tính Chủ nhật ở giữa. Ngày lễ ở giữa thì không gộp. **[chốt 30/12/2026]**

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

## Cách ghi dữ liệu (chốt 27/12/2026)

- Tên công ty luôn viết hoa.
- Ngày sinh luôn ghi dạng chữ: đủ ngày thì dd/mm/yyyy, chỉ có năm thì giữ năm.
- Nội dung nhóm 3 chọn trong danh sách hoặc nhập tay.
- Họ tên viết hoa chữ cái đầu mỗi từ.
- Cột Thời hạn trong sổ chứng nhận NĐ44 nhóm 1, 2, 5, 6 ghi đến đúng ngày ký của năm hết hạn: ký 02/10/2026, hạn 2 năm → `Từ ngày 02/10/2026 đến ngày 02/10/2028`. **[chốt 30/12/2026]**
- Ghi thêm đợt mới vào file theo dõi chứng nhận hoặc file thẻ: chừa một hàng trống tô đen ngăn với dữ liệu cũ. Thẻ nhóm 3 nhiều nội dung: học viên cùng nội dung nằm liền nhau, số liền nhau, giữa hai nội dung có một hàng trống tô xám. Tạo lại hồ sơ cũ thì không thêm hàng.
- Ngày quyết định: app đề xuất một ngày chung cho mọi loại hồ sơ của công ty trong file, là hôm sau ngày học cuối cùng của tất cả các lớp; gặp Chủ nhật hoặc ngày lễ thì lấy ngày làm việc kế tiếp. Sửa tay được, nhưng không nhận Chủ nhật, ngày lễ. **[chốt 27/12/2026]**
- Số quyết định: mỗi loại hồ sơ một dãy, đếm lại từ 1 mỗi tháng. App quét tên file `QĐ <số>-<tháng>` trong thư mục loại hồ sơ đó và đề xuất số nối tiếp của tháng; không lấp số khuyết. Số cách dãy hơn 10 (ví dụ 59 rồi 100) coi là số đứng riêng, app bỏ qua và báo ra. Sửa tay được. **[chốt 27/12/2026]**
- Kiểm tra trùng học viên: chỉ báo, không tự gộp, không chặn tạo hồ sơ. Trùng là cùng CẢ họ tên và năm sinh. **[chốt 27/12/2026]**
- Một học viên ở hai lớp trùng ngày: báo ngay khi nhập ngày và tô cam trên lịch; chỉ nhắc, không chặn.
- File thẻ (nhóm 3, điện): app nhận dạng theo tên công ty và hiện ra; chọn tay được. Có file tên gần giống thì người dùng phải chọn, hoặc xác nhận tạo file mới.
- File quyết định: app chỉ điền nội dung, giữ nguyên định dạng của file mẫu (phông chữ, độ rộng cột, chiều cao hàng, xuống dòng, khoảng cách giữa bảng và dòng ký tên). Chữ dài hơn ô thì app báo, không tự sửa. **[chốt 01/01/2027]**
- Nhóm 4: sổ theo dõi tra VLOOKUP về file danh sách gốc của khách (họ tên, năm sinh, công việc, nơi làm việc), khóa là STT của danh sách đó, nằm ở cột ẩn. Ô nào dữ liệu trong app khác file gốc, hoặc danh sách không có STT dùng được, thì ghi thẳng và báo. File gốc phải nằm cạnh file nhập. **[chốt 01/01/2027]**
- Danh sách có MSNV: người dùng đánh dấu được để thêm cột MSNV vào các sổ theo dõi trong file quyết định (mọi loại hồ sơ), nằm giữa cột STT và cột Họ tên. Sổ không ai có MSNV thì không thêm. **[chốt 01/01/2027]**
- Sổ thẻ nhóm 3 trong file quyết định NĐ44: mặc định mỗi nội dung một sheet. Từ hai nội dung trở lên, người dùng đánh dấu được để gộp chung vào sheet `So theo doi Cap The (Nhieu ND)`, có cột Đối tượng huấn luyện cho từng người. Lớp tách vẫn có sheet riêng. **[chốt 01/01/2027]**
- File mẫu quyết định lấy ở thư mục gốc của từng loại hồ sơ (cấu trúc 2027), dùng cho mọi tháng; không có thì tìm trong thư mục tháng (cấu trúc 2026). Mẫu thẻ: `THE AT <năm>/0 THE AT mẫu.xlsx`, `TH ATD/THE ATD NĐ62 MAU.xlsx`.
- Xuất hồ sơ: chỉ sổ theo dõi (file quyết định, một bản còn VLOOKUP); cập nhật file theo dõi chứng nhận và file thẻ của công ty tại chỗ. Mặc định lưu vào thư mục tháng, người dùng chọn được thư mục khác cho từng loại hồ sơ. Cột số dùng để tra VLOOKUP trong sổ được ẩn. Không xuất file in thẻ, file in chứng nhận riêng. **[chốt 27/12/2026]**
- Thẻ nhóm 3 có ba sheet `IN 1 dòng`, `IN 2 dòng`, `IN 3 dòng` ngay trong file `THE AT <công ty>`; file đã có thì thêm vào, giữ sheet in cũ; theo số dòng của nội dung huấn luyện, đều có hàng MSNV (để trống thì dồn dòng). MSNV nằm ở cột P của file thẻ; cột L là người phụ trách.
