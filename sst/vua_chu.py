"""Chữ trong các dòng danh sách không bị mất khi xem và in: dài quá thì xuống dòng và tăng chiều cao dòng;
một từ dài hơn cả cột thì nới cột. Chỉ tăng, không thu hẹp kích thước đang có."""
import ctypes
import math
import re
from functools import lru_cache

from .co_ban import chuan
from .xlsx_va import chu_cot, q, so_cot

DIEM_ANH = 7          # một đơn vị bề rộng cột
LE = 6                # lề trong ô (điểm ảnh)


@lru_cache(maxsize=4096)
def do_chu(s, co, dam):
    """Bề rộng (điểm ảnh, 96 dpi) của chữ Times New Roman cỡ co."""
    gdi = ctypes.windll.gdi32
    for f in (gdi.CreateCompatibleDC, gdi.CreateFontW, gdi.SelectObject):
        f.restype = ctypes.c_void_p
    dc = ctypes.c_void_p(gdi.CreateCompatibleDC(None))
    font = ctypes.c_void_p(gdi.CreateFontW(-round(co * 960 / 72), 0, 0, 0, 700 if dam else 400,
                                           0, 0, 0, 1, 0, 0, 0, 0, "Times New Roman"))
    cu = ctypes.c_void_p(gdi.SelectObject(dc, font))
    try:
        kt = (ctypes.c_long * 2)()
        gdi.GetTextExtentPoint32W(dc, ctypes.c_wchar_p(s), len(s), kt)
        return kt[0] / 10
    finally:
        gdi.SelectObject(dc, cu)
        gdi.DeleteObject(font)
        gdi.DeleteDC(dc)


def so_dong(chu, rong, co, dam):
    tong = 0
    for doan in chu.split("\n"):
        dong, dang = 1, ""
        for tu in doan.split():
            thu = f"{dang} {tu}".strip()
            if dang and do_chu(thu, co, dam) > rong:
                dong, thu = dong + 1, tu
            dang = thu
        tong += dong
    return tong


def _phong(st, kieu):
    """(cỡ, đậm) của một style ô."""
    xf = st.find(q("cellXfs"))[int(kieu or 0)]
    f = st.find(q("fonts"))[int(xf.get("fontId") or 0)]
    sz = f.find(q("sz"))
    return float(sz.get("val")) if sz is not None else 11, f.find(q("b")) is not None


def _cot(sh):
    """{số cột: phần tử <col>}, tách dải chung để sửa riêng được từng cột."""
    cols = sh.goc.find(q("cols"))
    kq = {}
    for c in list(cols) if cols is not None else ():
        for n in range(int(c.get("min")), min(int(c.get("max")), 60) + 1):
            kq[n] = c
    return kq


def _noi_cot(sh, n, rong):
    sh.an_cot(chu_cot(n))                       # an_cot tách riêng cột này ra khỏi dải
    c = _cot(sh)[n]
    del c.attrib["hidden"]
    c.set("width", str(round(rong, 2)))
    c.set("customWidth", "1")


def chu_bi_che(so, ten, cac_dong):
    """['cột Đối tượng huấn luyện (5 dòng)']: các cột có chữ không hiện hết trong ô. Chỉ đo, không sửa.
    cac_dong: dòng tiêu đề rồi các dòng danh sách."""
    sh, st, dem = so.sheet(ten), so.cay("xl/styles.xml"), {}
    cot = _cot(sh)
    gop = {re.match(r"[A-Z]+\d+", m.get("ref"))[0] for m in sh.goc.iter(q("mergeCell"))}
    for r in cac_dong[1:]:
        for c, o in sh._o(r).items():
            n, v = so_cot(c), sh.gia_tri(r, c)
            if not isinstance(v, str) or not v.strip() or n not in cot or cot[n].get("hidden") == "1" or f"{c}{r}" in gop:
                continue
            co, dam = _phong(st, o.get("s"))
            al = st.find(q("cellXfs"))[int(o.get("s") or 0)].find(q("alignment"))
            al = al.attrib if al is not None else {}
            rong, cao = float(cot[n].get("width")) * DIEM_ANH - 2, sh.hang[r].get("ht")
            if al.get("shrinkToFit") == "1":
                che = False
            elif al.get("wrapText") == "1":         # dòng chưa đặt chiều cao thì Excel tự giãn khi mở
                che = max(do_chu(t, co, dam) for t in v.split()) > rong or bool(
                    cao and sh.hang[r].get("customHeight") == "1" and so_dong(v, rong, co, dam) * co * 1.15 > float(cao) + 1)
            else:
                che = do_chu(v, co, dam) > rong
            if che:
                dem[c] = dem.get(c, 0) + 1
    return [f"cột {chuan(sh.gia_tri(cac_dong[0], c)) or c} ({k} dòng)" for c, k in dem.items()]


def vua_chu(so, ten, cac_dong):
    sh = so.sheet(ten)
    st = so.cay("xl/styles.xml")
    mac_dinh = sh.goc.find(q("sheetFormatPr"))
    rong_md = float((mac_dinh.get("defaultColWidth") if mac_dinh is not None else None) or 9.14)
    cao_md = float((mac_dinh.get("defaultRowHeight") if mac_dinh is not None else None) or 15)
    gop, bo = {}, set()                         # ô đầu -> (số cột, số cột cuối); ô nằm trong vùng gộp
    for m in sh.goc.iter(q("mergeCell")):
        (c1, r1), (c2, r2) = (re.match(r"([A-Z]+)(\d+)", x).groups() for x in m.get("ref").split(":"))
        a, b = so_cot(c1), so_cot(c2)
        bo |= {(r, c) for r in range(int(r1), int(r2) + 1) for c in range(a, b + 1)}
        if r1 == r2:                            # gộp dọc: không đụng
            bo.discard((int(r1), a))
            gop[(int(r1), a)] = b
    moi_kieu = {}
    for r in cac_dong:
        if r not in sh.hang:
            continue
        can = 0
        for chu_c, o in sh._o(r).items():
            n = so_cot(chu_c)
            v = sh.gia_tri(r, chu_c)
            cot = _cot(sh)
            if (r, n) in bo or not isinstance(v, str) or not v.strip() or (
                    n in cot and cot[n].get("hidden") == "1"):
                continue
            co, dam = _phong(st, o.get("s"))
            rong_cot = lambda k: float(cot[k].get("width")) if k in cot else rong_md
            rong = sum(rong_cot(k) for k in range(n, gop.get((r, n), n) + 1)) * DIEM_ANH - LE
            tu_dai = max(do_chu(t, co, dam) for t in v.split())
            if tu_dai > rong:
                _noi_cot(sh, n, rong_cot(n) + (tu_dai - rong) / DIEM_ANH + 0.3)
                rong = tu_dai
            dong = so_dong(v, rong, co, dam)
            if dong > 1:
                k = o.get("s")
                if k not in moi_kieu:
                    moi_kieu[k] = _xuong_dong(so, st, k)
                o.set("s", moi_kieu[k])
                can = max(can, math.ceil(dong * co * 1.38 + 3))
        hang = sh.hang[r]
        if can > float(hang.get("ht") or cao_md):
            hang.set("ht", str(can))
            hang.set("customHeight", "1")


def _xuong_dong(so, st, kieu):
    """Bản sao style có tự xuống dòng, giữ canh lề đang có."""
    xfs = st.find(q("cellXfs"))
    al = xfs[int(kieu or 0)].find(q("alignment"))
    if al is not None and al.get("wrapText") == "1":
        return kieu
    moi = so.kieu_moi(kieu)
    xf = xfs[int(moi)]
    al = xf.find(q("alignment"))
    if al is None:
        al = xf.makeelement(q("alignment"))
        xf.insert(0, al)
    al.attrib.pop("shrinkToFit", None)
    al.set("wrapText", "1")
    al.set("vertical", al.get("vertical") or "center")
    xf.set("applyAlignment", "1")
    return moi
