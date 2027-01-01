# CLAUDE.md

App Windows lập hồ sơ **sau** huấn luyện an toàn (NĐ44, NĐ25, NĐ62, SCC). Trả lời và viết giao diện bằng tiếng Việt.

## Lệnh

- Chạy: `.venv\Scripts\pythonw app.py`
- Test: `.venv/Scripts/python -m pytest -q` (khoảng 6 phút)
- Đóng gói: `.venv/Scripts/python -m PyInstaller --noconfirm --onefile --windowed --name SST-HoSo --icon bieu_tuong/app.ico --add-data "bieu_tuong;bieu_tuong" --add-data "cau_hinh.json;." --add-data "phong_chu;phong_chu" app.py`
- File nguồn dùng CRLF.

## Bắt buộc

- Repo **công khai**: không commit dữ liệu thật, tên học viên, tên giảng viên, file Excel/Word. `mau/`, `cau_hinh.json` là dữ liệu thật, đã gitignore.
- CCCD giữ đầy đủ, không che trong dữ liệu và hồ sơ (chốt 26/12/2026); không ghi vào log, không commit.
- Không đề xuất ngày học vào Chủ nhật, ngày lễ.
- Không ghi vào Drive khi thử nghiệm; dùng bản sao.
- Không bịa thông tin tham gia, kết quả, ngày học; không suy đoán quy tắc nghiệp vụ. Chưa có mẫu thật thì dùng mẫu giả, ghi rõ MOCK DATA.
- Ghi Excel qua `sst/xlsx_va.py` và `sst/an_toan.py`, không lưu lại biểu mẫu bằng openpyxl.
- Số đã cấp: file Excel là nguồn đúng.

## Tài liệu

`docs/PRD.md` (hiện trạng, câu hỏi mở — đọc trước), ARCHITECTURE, BUSINESS_RULES, SCHEDULING_ENGINE, WORKFLOW, EXCEL_ENGINE, NUMBERING_ENGINE, TEMPLATE_SPEC, DATABASE_SCHEMA, TEST_PLAN, ROADMAP; `TASKS.md`.
