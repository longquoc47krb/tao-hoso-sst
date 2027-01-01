import openpyxl
import pytest

from sst import chon_nhom as C
from sst import phien as P
from sst.doc_file import doc_file
from sst.ten_cong_ty import tach_cong_ty


def _file(tmp_path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for ten, hang in sheets.items():
        ws = wb.create_sheet(ten)
        for r in hang:
            ws.append(r)
    p = str(tmp_path / "ds.xlsx")
    wb.save(p)
    return p


def _lap(p, **kw):
    luoi = C.doc_luoi(p)
    ch = {t: C.doan_cau_hinh(t, l) for t, l in luoi.items()}
    return C.lap_bo(luoi, ch, duong_dan=p, **kw)[0]


def test_nhieu_cong_ty_trong_mot_sheet(tmp_path):
    p = _file(tmp_path, {"Nhóm 4": [["STT", "Họ và tên", "Đơn vị", "Công ty"],
                                    [1, "Người Một", "Kho", "Công ty TNHH Giả A"],
                                    [2, "Người Hai", "Xưởng", "Công ty CP Giả B"],
                                    [3, "Người Một", "Kho", "Công ty CP Giả B"]]})
    cac = tach_cong_ty(_lap(p))
    assert [(t, len(b.hoc_vien)) for t, b in cac] == [("CÔNG TY CP GIẢ B", 2), ("CÔNG TY TNHH GIẢ A", 1)]
    assert cac[1][1].hoc_vien[0].don_vi == "Kho"
    dich = str(tmp_path / "a.xlsx")
    P.tao_file_noi_bo(p, dich, bo=cac[1][1])
    bo = doc_file(dich)
    assert bo.cong_ty == "CÔNG TY TNHH GIẢ A" and [h.ho_ten for h in bo.hoc_vien] == ["Người Một"]


def test_moi_sheet_mot_cong_ty(tmp_path):
    hang = lambda ten: [["STT", "Họ và tên"], [1, ten]]
    p = _file(tmp_path, {"Nhóm 4 A": [["1. Tên công ty: Công ty TNHH Giả A"], ["2. Địa chỉ: 1 đường Giả"]] + hang("Người Một"),
                         "Nhóm 4 B": [["DANH SÁCH CÔNG TY CỔ PHẦN GIẢ B"]] + hang("Người Hai")})
    cac = tach_cong_ty(_lap(p))
    assert len(cac) == 2 and all(len(b.hoc_vien) == 1 and len(b.lop) == 1 for _, b in cac)
    a = next(b for t, b in cac if "GIẢ A" in t)
    assert a.dia_chi == "1 đường Giả" and a.hoc_vien[0].don_vi == a.cong_ty


def test_ten_sheet_la_cong_ty_va_thieu_cong_ty(tmp_path):
    p = _file(tmp_path, {"GIẢ C": [["Họ và tên"], ["Người Một"]], "ABC": [["Họ và tên"], ["Người Hai"]]})
    luoi = C.doc_luoi(p)
    ch = {t: dict(C.doan_cau_hinh(t, l), nhom="ATVSLĐ nhóm 4") for t, l in luoi.items()}
    assert tach_cong_ty(C.lap_bo(luoi, ch)[0]) == []          # không tự đoán tên sheet là công ty
    assert len(tach_cong_ty(C.lap_bo(luoi, ch, moi_sheet=True)[0])) == 2
    p = _file(tmp_path, {"Nhóm 4": [["Họ và tên", "Công ty"], ["Người Một", "A"], ["Người Hai", "B"], ["Người Ba", None]]})
    with pytest.raises(ValueError, match="không ghi công ty"):
        tach_cong_ty(_lap(p))
