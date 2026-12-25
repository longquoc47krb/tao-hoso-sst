"""Ghi file an toàn (mục 4.5): kiểm tra đang mở, sao lưu, ghi, đọc lại, khôi phục."""
import os
import shutil
import sys
from datetime import datetime

THU_MUC_SAO_LUU = "SAO LUU APP"


class DangMo(Exception):
    pass


def dang_mo(p):
    """File có đang bị chương trình khác (Excel) giữ không."""
    if not os.path.exists(p):
        return False
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.CreateFileW.restype = wintypes.HANDLE
        k.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                  wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        k.CloseHandle.argtypes = [wintypes.HANDLE]
        h = k.CreateFileW(p, 0xC0000000, 0, None, 3, 0x80, None)     # không chia sẻ
        if h == wintypes.HANDLE(-1).value:
            return True
        k.CloseHandle(h)
        return False
    return os.path.exists(os.path.join(os.path.dirname(p), "~$" + os.path.basename(p)))


def _viet(p, du_lieu):
    tam = p + ".apptmp"
    with open(tam, "wb") as f:
        f.write(du_lieu)
    os.replace(tam, p)


def ghi_nhieu_file(viec, kiem_tra_lai):
    """viec: [(đường dẫn, nội dung mới, nội dung đã đọc lúc chuẩn bị hoặc None nếu là file mới)].
    kiem_tra_lai(đường dẫn, byte đọc lại) ném lỗi nếu không khớp. Lỗi bất kỳ: khôi phục tất cả."""
    mo = [os.path.basename(p) for p, _, _ in viec if dang_mo(p)]
    if mo:
        raise DangMo("Đang mở trong Excel: " + ", ".join(mo) + ". Đóng lại rồi thử lại; chưa file nào bị đổi.")
    for p, _, cu in viec:
        if cu is None:
            if os.path.exists(p):
                raise FileExistsError(f"Đã có file {os.path.basename(p)}, không ghi đè.")
        else:
            with open(p, "rb") as f:
                if f.read() != cu:
                    raise RuntimeError(f"{os.path.basename(p)} vừa bị người khác sửa. Bấm làm lại để đọc số mới.")
    dau = datetime.now().strftime("%Y%m%d-%H%M%S")
    sao_luu, da_ghi = {}, []
    for p, _, cu in viec:
        if cu is not None:
            d = os.path.join(os.path.dirname(p), THU_MUC_SAO_LUU)
            os.makedirs(d, exist_ok=True)
            goc, duoi = os.path.splitext(os.path.basename(p))
            sao_luu[p] = os.path.join(d, f"{goc} {dau}{duoi}")
            shutil.copy2(p, sao_luu[p])
    try:
        for p, moi, _ in viec:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            da_ghi.append(p)
            _viet(p, moi)
            with open(p, "rb") as f:
                kiem_tra_lai(p, f.read())
    except BaseException:
        for p in da_ghi:
            if p in sao_luu:
                shutil.copy2(sao_luu[p], p)
            elif os.path.exists(p):
                os.remove(p)
        raise
    return sao_luu
