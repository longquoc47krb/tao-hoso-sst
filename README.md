# tao-hoso-sst — Safety Training Manager

App Windows lập hồ sơ sau huấn luyện ATVSLĐ (NĐ44), hóa chất (NĐ25), điện (NĐ62) và sơ cấp cứu: quyết định, sổ theo dõi, thẻ an toàn, chứng nhận.

## Chạy

Cần Python 3.12.

    python -m venv .venv
    .venv\Scripts\pip install -r requirements.txt
    copy cau_hinh.mau.json cau_hinh.json
    .venv\Scripts\pythonw app.py

## Tài liệu

Bắt đầu từ [docs/PRD.md](docs/PRD.md). Lộ trình: [docs/ROADMAP.md](docs/ROADMAP.md). Việc đang làm: [TASKS.md](TASKS.md).

Trạng thái: app Tkinter đang chạy; thiết kế STM trong `docs/` chưa được triển khai.
