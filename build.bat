@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === Dong goi SST-HoSo.exe (can Python 3.12 va mang o lan dau) ===
py -3.12 -V >nul 2>&1 || (echo Chua co Python 3.12. Tai tai python.org roi chay lai. & pause & exit /b 1)
py -3.12 -m venv .venv || goto loi
.venv\Scripts\python -m pip install -q -r requirements.txt pyinstaller || goto loi
.venv\Scripts\python -m PyInstaller --noconfirm --onefile --windowed --name SST-HoSo --icon bieu_tuong/app.ico --add-data "bieu_tuong;bieu_tuong" --add-data "cau_hinh.json;." --add-data "phong_chu;phong_chu" app.py || goto loi
copy /y cau_hinh.json dist\ >nul
echo.
echo XONG: dist\SST-HoSo.exe
pause
exit /b 0
:loi
echo LOI: chup man hinh nay gui lai.
pause
exit /b 1
