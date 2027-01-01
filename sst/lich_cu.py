"""Chép ngày học và giảng viên từ file quyết định cũ, cho học viên học cùng đợt. Chỉ đọc."""
import re
import openpyxl
from .co_ban import chuan, doc_cac_ngay, khoa


def _sau_hai_cham(v):
    return chuan(v).split(":", 1)[1].strip() if ":" in chuan(v) else ""


def _dong_nhan(ws, tu):
    """Phần sau dấu ':' của dòng đầu trang có chứa `tu`."""
    for r in range(1, 10):
        if tu in khoa(ws.cell(r, 1).value):
            return _sau_hai_cham(ws.cell(r, 1).value)
    return ""


def doc_lich_cu(duong_dan):
    """[{nd, nhom, noi_dung, doi_tuong, ngay: (ngày,...), gv: [tên], sheet, thu}], đã bỏ dòng trùng.
    thu: số cuối tên sheet ('Nhóm 4-2' là 2), để ghép lớp tách theo đúng thứ tự."""
    wb = openpyxl.load_workbook(duong_dan, data_only=True)
    kq = []

    def them(ws, nd, ngay, nhom=0, noi_dung="", doi_tuong="", chung=False):
        try:
            ds = doc_cac_ngay(ngay)
        except (ValueError, TypeError):
            return
        if not ds or None in ds:
            return
        gv = [g.strip() for g in _dong_nhan(ws, "giang vien huan luyen").split(",") if g.strip()]
        if chung and len(gv) > 1:           # sổ gộp nhiều nội dung: không biết ai dạy nội dung nào
            gv = []
        m = {"nd": nd, "nhom": nhom, "noi_dung": noi_dung, "doi_tuong": doi_tuong, "ngay": tuple(ds), "gv": gv,
             "sheet": ws.title, "thu": int(so[1]) if (so := re.search(r"(\d+)\)?\s*$", ws.title)) else 1}
        if m not in kq:
            kq.append(m)

    for ws in wb:
        ten = khoa(ws.title)
        msnv = next((c.column for r in ws.iter_rows(min_row=5, max_row=11) for c in r if khoa(c.value) == "msnv"), None)
        if msnv:                            # sổ có thêm cột MSNV: bỏ đi cho các cột về vị trí thường
            ws.delete_cols(msnv)
        if khoa(ws["C6"].value).startswith("ho va ten"):            # nhóm 4: cột ẩn chứa STT của danh sách gốc
            ws.delete_cols(2)
        if tach := re.match(r"nhom (\d)-\d+$", ten):       # sheet của lớp tách: cùng mẫu với sổ gốc
            ten = {"3": "so theo doi cap the", "4": "so theo doi - nhom 4"}.get(tach[1], "so theo doi cap chung nhan")
        dong = range(7, ws.max_row + 1)
        if ten.startswith("so theo doi cap chung nhan"):
            nhom = 0
            for r in dong:
                dau = re.match(r"nhom (\d)", khoa(ws.cell(r, 2).value))
                if dau:
                    nhom = int(dau[1])
                elif nhom and ws.cell(r, 4).value:
                    them(ws, "44", ws.cell(r, 8).value, nhom)
        elif ten.startswith("so theo doi cap the") and khoa(ws["G7"].value).startswith("doi tuong huan luyen"):
            dt = [(r, chuan(ws.cell(r, 7).value)) for r in dong if r > 7 and ws.cell(r, 4).value]
            dt = [(r, x.split("-", 1)[1].strip()) for r, x in dt if re.match(r"nhom 3\s*-", khoa(x))]
            for r, noi_dung in dt:
                them(ws, "44", ws.cell(r, 10).value, 3, noi_dung, chung=len({khoa(x) for _, x in dt}) > 1)
        elif ten.startswith(("so theo doi cap the", "n3 - ")):
            nhom3 = re.search(r"nhom 3\s*-\s*", khoa(ws["A6"].value))
            for r in dong:
                if not ws.cell(r, 4).value:
                    continue
                if nhom3:
                    them(ws, "44", ws.cell(r, 9).value, 3, chuan(ws["A6"].value).split("-", 1)[1].strip())
                else:
                    them(ws, "62", ws.cell(r, 7).value)
        elif ten.startswith("so theo doi - nhom 4"):
            for r in dong:
                if ws.cell(r, 2).value:
                    them(ws, "44", ws.cell(r, 6).value, 4)
        elif m := re.match(r"danh sach n(\d)", ten):
            them(ws, "25", _dong_nhan(ws, "thoi gian huan luyen"), int(m[1]))
        elif ten.startswith("so theo doi - scc"):
            them(ws, "SCC", _dong_nhan(ws, "thoi gian"),
                 doi_tuong="Lực lượng sơ cứu" if "luc luong" in khoa(ws["A5"].value) else "Người lao động")
    return kq


def _trung(lop, m):
    if lop.nghi_dinh != m["nd"]:
        return False
    if m["nd"] in ("44", "25") and lop.nhom != m["nhom"]:
        return False
    if m["nd"] == "44" and m["nhom"] == 3:
        return khoa(lop.noi_dung) == khoa(m["noi_dung"])
    if m["nd"] == "SCC" and lop.doi_tuong_scc:
        return lop.doi_tuong_scc == m["doi_tuong"]
    return True


def _chep(chep, ghi_chu, l, co):
    gv = list(dict.fromkeys(g for m in co for g in m["gv"]))
    if len(gv) > 3:
        ghi_chu.append(f"{l.ma}: hồ sơ cũ ghi hơn 3 giảng viên, chỉ chép ngày.")
        gv = []
    chep[l.ma] = (list(co[0]["ngay"]), gv)


def ghep(lop_hoc, cu):
    """({mã lớp: (ngày, giảng viên)}, [ghi chú lớp không chép được]).
    Lớp tách: sheet thứ k của hồ sơ cũ ứng với lớp tách thứ k, khi số sheet bằng số lớp. Còn lại không đoán."""
    chep, ghi_chu, tach = {}, [], {}
    for l in lop_hoc:
        co = [m for m in cu if _trung(l, m)]
        if not co:
            ghi_chu.append(f"{l.ma}: hồ sơ cũ không có lớp tương ứng.")
        elif len({m["ngay"] for m in co}) == 1:
            _chep(chep, ghi_chu, l, co)
        elif l.tach:
            khoa_lop = (l.nghi_dinh, l.nhom, khoa(l.noi_dung), l.loai, l.doi_tuong_scc)
            tach.setdefault(khoa_lop, []).append((l, co))
        else:
            ghi_chu.append(f"{l.ma}: hồ sơ cũ có nhiều đợt ngày khác nhau. Nếu hồ sơ cũ tách lớp, "
                           "hãy bấm Tách lớp theo đề xuất rồi chép lại.")
    for ds in tach.values():
        ds.sort(key=lambda x: (len(x[0].ma), x[0].ma))
        sheets = {}
        for m in sorted(ds[0][1], key=lambda m: m["thu"]):
            sheets.setdefault(m["sheet"], []).append(m)
        if len(sheets) != len(ds) or any(len({m["ngay"] for m in v}) > 1 for v in sheets.values()):
            ghi_chu += [f"{l.ma}: hồ sơ cũ có {len(sheets)} sheet, đang có {len(ds)} lớp tách, hãy tự chọn ngày."
                        for l, _ in ds]
            continue
        for (l, _), co in zip(ds, sheets.values()):
            _chep(chep, ghi_chu, l, co)
    return chep, ghi_chu
