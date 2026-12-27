"""Quét số quyết định đã dùng theo tên file trong thư mục từng loại hồ sơ. Chỉ đọc tên, không mở file."""
import os
import re

from .co_ban import khoa
from .ghi_du_lieu import thu_muc_nghi_dinh

CACH = 10                   # thiếu từ 10 số liền nhau trở lên thì số phía sau là số đứng riêng (ví dụ 59 rồi 100)


def tach_so(ten):
    """'QĐ-01- 12 CÔNG TY...' -> (1, 12): số quyết định, tháng. File mẫu (số 00) và tên khác dạng: None."""
    m = re.match(r"qd[\s\-_.]*(\d+)(?:\.\d+)?\s*-\s*(\d{1,2})(?!\d)", khoa(ten))
    if not m or not int(m[1]) or not 1 <= int(m[2]) <= 12:
        return None
    return int(m[1]), int(m[2])


def _loai(ten):
    k = khoa(ten)
    return "SCC" if re.search(r"\bscc\b", k) else next((n for n in ("25", "62") if re.search(rf"\bnd ?{n}\b", k)), "44")


def quet(goc, nd, them=None):
    """{tháng: {số đã dùng}} trong thư mục loại hồ sơ này và các thư mục con trực tiếp (thư mục tháng).
    them: thư mục lưu riêng người dùng chọn; nơi đó có thể lẫn nhiều loại nên lọc theo tên file."""
    d = thu_muc_nghi_dinh(goc, nd)
    kq = {}

    def doc(thu_muc, loc):
        con = []
        with os.scandir(thu_muc) as ds:
            for f in ds:
                if f.is_dir():
                    if not khoa(f.name).startswith(("the at", "th atd", "sao luu")):
                        con.append(f.path)
                elif not f.name.startswith("~$") and (x := tach_so(f.name)) and (not loc or _loai(f.name) == nd):
                    kq.setdefault(x[1], set()).add(x[0])
        return con
    for c in doc(d, False):
        doc(c, False)
    if them and os.path.isdir(them):
        doc(them, True)
    return kq


def so_tiep(da_dung):
    """(số tiếp theo, [số đứng riêng đã bỏ qua]). Nối sau số cuối của dãy, không lấp số khuyết."""
    cuoi, ds = 0, sorted(da_dung)
    for i, s in enumerate(ds):
        if s - cuoi > CACH:
            return cuoi + 1, ds[i:]
        cuoi = s
    return cuoi + 1, []
