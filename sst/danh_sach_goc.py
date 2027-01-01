"""Nhóm 4: sổ theo dõi tra VLOOKUP về file danh sách gốc của khách. Chỉ đọc file gốc."""
import os
import re
from datetime import date, datetime

from .chon_nhom import _dong_du_lieu, doan_cot, doan_dong_tieu_de, doc_luoi, goi_y, tieu_de_cot
from .co_ban import chu_ngay_sinh, ct_ngay_sinh, doc_ngay_sinh, khoa
from .xlsx_va import chu_cot


def tim_nguon(file_nhap):
    """File danh sách gốc mà file nhập được tạo từ đó, nằm cùng thư mục. None nếu không thấy."""
    import openpyxl
    thu_muc, ten = os.path.split(os.path.abspath(file_nhap))
    wb = openpyxl.load_workbook(file_nhap, read_only=True)
    ghi = wb.properties.identifier
    wb.close()
    ung_vien = [ghi] if ghi else []
    if m := re.match(r"(.+) - file nhap( \d+)?$", os.path.splitext(ten)[0]):        # file nhập tạo trước khi app ghi tên gốc
        goc = m[1]
        while goc:
            ung_vien += [goc + ".xlsx", goc + ".xls"]
            goc = goc.rpartition(" - ")[0]
    return next((p for x in ung_vien if os.path.isfile(p := os.path.join(thu_muc, x))), None)


def _khoa_dong(luoi, td, r, c_dau):
    """(cột, giá trị) dùng làm khóa VLOOKUP của dòng r: cột STT nằm bên trái và số không lặp trong cột."""
    for c in range(c_dau):
        if khoa(td[c]).split(" / ")[-1].strip(" .") not in ("stt", "so tt", "so thu tu", "tt"):
            continue
        v = luoi[r][c]
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        if v in (None, "") or isinstance(v, (bool, date)):
            continue
        if sum(type(x) in ((int, float) if isinstance(v, int) else (type(v),)) and x == v
               for h in luoi for x in h[c:c + 1]) == 1:
            return c, v
    return None


def tra_danh_sach(nguon, ds):
    """ds: [học viên]. Trả [(sheet, khóa, {trường: hàm(ô tham chiếu, số liên kết) -> công thức}, [trường khác file gốc])]
    hoặc None cho người không tra được. Trường: ten, ns, cv, dv. Chỉ trả công thức khi kết quả đúng bằng dữ liệu app đang có."""
    nguoi = {}
    for sheet, luoi in doc_luoi(nguon).items():
        dong = doan_dong_tieu_de(luoi)
        td = tieu_de_cot(luoi, dong)
        cot = doan_cot(td)
        if "ten" not in cot:
            continue
        for r, v, hang in _dong_du_lieu(luoi, dong, cot):
            nguoi.setdefault(khoa(v("ten")), []).append((sheet, luoi, td, cot, r - 1, v))
    kq = []
    for h in ds:
        co = [x for x in nguoi.get(khoa(h.ho_ten), ())
              if not h.ngay_sinh or doc_ngay_sinh(x[5]("ns")) in (None, h.ngay_sinh)]
        co.sort(key=lambda x: (goi_y(x[0]) != "ATVSLĐ nhóm 4", doc_ngay_sinh(x[5]("ns")) != h.ngay_sinh))
        ra = None
        for sheet, luoi, td, cot, r, v in co:
            if not (k := _khoa_dong(luoi, td, r, cot["ten"])):
                continue
            ct, khac = {}, []
            for truong, muon in (("ten", h.ho_ten), ("ns", chu_ngay_sinh(h.ngay_sinh)), ("cv", h.chuc_vu), ("dv", h.don_vi)):
                c, tho = cot.get(truong), v(truong)
                if c is None or c <= k[0] or tho in (None, ""):
                    continue                        # danh sách không có: app lấy từ nơi khác (vd đơn vị = tên công ty)
                boc = _boc(truong, tho, muon)
                if boc is None:
                    khac.append(truong)
                else:
                    ct[truong] = _cong_thuc(sheet, k[0], c, boc)
            if ct:
                ra = (sheet, k[1], ct, khac)
                break
        kq.append(ra)
    return kq


def _boc(truong, tho, muon):
    """Hàm bọc quanh VLOOKUP để ra đúng chữ `muon` từ ô gốc `tho`; None nếu không ra được."""
    if truong == "ns":
        if isinstance(tho, (date, datetime)):
            ra = f"{tho:%d/%m/%Y}"
        elif isinstance(tho, (int, float)):
            ra = str(int(tho)) if float(tho).is_integer() and len(str(int(tho))) <= 4 else None
        else:
            ra = tho
        return ct_ngay_sinh if ra == muon else None
    if not isinstance(tho, str):
        return None
    gon = re.sub(" +", " ", tho.strip(" "))
    for ra, boc in ((tho, lambda o: o), (gon, lambda o: f"TRIM({o})"), (gon.title(), lambda o: f"PROPER(TRIM({o}))")):
        if ra == muon:
            return boc
    return None


def _cong_thuc(sheet, c_khoa, c, boc):
    ten = sheet.replace("'", "''")
    vung = f"${chu_cot(c_khoa + 1)}:${chu_cot(c + 1)}"
    return lambda o, k: boc(f"VLOOKUP({o},'[{k}]{ten}'!{vung},{c - c_khoa + 1},FALSE)")
