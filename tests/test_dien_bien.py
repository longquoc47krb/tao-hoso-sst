"""Bộ điền {BIEN} và cấu hình loại hồ sơ. Mẫu dựng trong test: MOCK DATA."""
import io
import os
import tempfile
import unittest
from datetime import date

import openpyxl
from openpyxl.styles import Font

from sst import loai_ho_so
from sst.dien_bien import LoiMau, bien_trong_mau, dien


def _byte(wb):
    ra = io.BytesIO()
    wb.save(ra)
    return ra.getvalue()


def _mau():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sach"
    ws["A1"] = "MOCK DATA - Công ty: {TEN_CONG_TY} (GCT {SO_GCT})"
    ws["A1"].font = Font(bold=True)
    ws.merge_cells("A1:E1")
    ws.append(["STT", "Họ tên", "Ngày sinh", "Số", "Giờ"])
    ws.append(["{STT}", "{HO_TEN}", "{NGAY_SINH}", "Số: {SO_CAP}", 16])
    ws["B3"].font = Font(italic=True)
    ws["F3"] = "=E3*2"
    ws["A4"] = "Tổng"
    ws["E4"] = "=SUM(E3:E3)"
    ws["A6"] = "Người ký: {NGUOI_KY}"
    ws.merge_cells("A6:C6")
    ws.row_dimensions[3].height = 30
    ws.print_area = "A1:F6"
    wb.create_sheet("Tong hop")["A1"] = "='Danch sach'!E4".replace("Danch", "Danh")
    return _byte(wb)


HV = [{"STT": i, "HO_TEN": f"Học Viên {i}", "NGAY_SINH": date(1990, 1, i), "SO_CAP": f"{i}/MOCK"}
      for i in range(1, 4)]
CHUNG = {"TEN_CONG_TY": "CÔNG TY MẪU", "SO_GCT": "", "NGUOI_KY": "Người Ký Mẫu"}


def _doc(b):
    return openpyxl.load_workbook(io.BytesIO(b))


class DienBien(unittest.TestCase):
    def test_nhan_dong_hoc_vien_va_doi_phan_duoi(self):
        wb = _doc(dien(_mau(), CHUNG, HV))
        ws = wb["Danh sach"]
        assert ws["A1"].value == "MOCK DATA - Công ty: CÔNG TY MẪU (GCT )"
        assert [ws.cell(r, 1).value for r in (3, 4, 5)] == [1, 2, 3]
        assert [ws.cell(r, 2).value for r in (3, 4, 5)] == ["Học Viên 1", "Học Viên 2", "Học Viên 3"]
        assert ws["C4"].value == "02/01/1990" and ws["D5"].value == "Số: 3/MOCK"
        assert ws["B5"].font.italic and ws["A1"].font.bold
        assert ws.row_dimensions[5].height >= 30
        assert [ws[f"F{r}"].value for r in (3, 4, 5)] == ["=E3*2", "=E4*2", "=E5*2"]
        assert ws["E6"].value == "=SUM(E3:E5)"
        assert ws["A8"].value == "Người ký: Người Ký Mẫu"
        assert {str(m) for m in ws.merged_cells.ranges} >= {"A1:E1", "A8:C8"}
        assert ws.print_area.endswith("$A$1:$F$8")
        assert wb["Tong hop"]["A1"].value == "='Danh sach'!E6"


    def test_ten_sheet_co_dau_phay_va_dong_tieu_de_in(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "N1, N2"
        ws["A2"] = "{HO_TEN}"
        ws.print_title_rows = "1:1"
        ws.print_area = "A1:B3"
        ws = _doc(dien(_byte(wb), {}, HV))["N1, N2"]
        self.assertTrue(ws.print_area.endswith("$A$1:$B$5"))
        self.assertEqual(ws.print_title_rows, "$1:$1")

    def test_mot_hoc_vien_giu_nguyen_vi_tri(self):
        ws = _doc(dien(_mau(), CHUNG, HV[:1]))["Danh sach"]
        assert ws["B3"].value == "Học Viên 1" and ws["E4"].value == "=SUM(E3:E3)"
        assert ws["A6"].value == "Người ký: Người Ký Mẫu"


    def test_gia_tri_co_dau_ngoac_khong_bi_dien_lai(self):
        ws = _doc(dien(_mau(), {**CHUNG, "TEN_CONG_TY": "A {SO_GCT} B", "SO_GCT": "7"}, HV[:1]))["Danh sach"]
        assert ws["A1"].value == "MOCK DATA - Công ty: A {SO_GCT} B (GCT 7)"


    def test_bien_la_bao_loi(self):
        thieu = {k: v for k, v in CHUNG.items() if k != "NGUOI_KY"}
        with self.assertRaisesRegex(LoiMau, r"A6.*\{NGUOI_KY\}"):
            dien(_mau(), thieu, HV)


    def test_khong_co_hoc_vien_bao_loi(self):
        with self.assertRaisesRegex(LoiMau, "không có học viên"):
            dien(_mau(), CHUNG, [], bien_hv=HV[0])


    def test_dong_hoc_vien_roi_nhau_va_o_gop_vat_qua(self):
        wb = openpyxl.Workbook()
        wb.active["A1"], wb.active["A3"] = "{HO_TEN}", "{HO_TEN}"
        with self.assertRaisesRegex(LoiMau, "liền nhau"):
            dien(_byte(wb), {}, HV)
        wb = openpyxl.Workbook()
        wb.active["B2"] = "{HO_TEN}"
        wb.active.merge_cells("A1:A2")
        with self.assertRaisesRegex(LoiMau, "vắt qua"):
            dien(_byte(wb), {}, HV)


    def test_bien_o_dau_trang_bao_loi(self):
        wb = openpyxl.Workbook()
        wb.active["A1"] = "x"
        wb.active.oddHeader.center.text = "{TEN_CONG_TY}"
        with self.assertRaisesRegex(LoiMau, "ngoài ô"):
            dien(_byte(wb), CHUNG)


    def test_bien_trong_mau(self):
        assert bien_trong_mau(_mau()) == {"TEN_CONG_TY", "SO_GCT", "NGUOI_KY", "STT", "HO_TEN", "NGAY_SINH", "SO_CAP"}


def _loai():
    return {"ten": "Loại mẫu (MOCK DATA)", "nhom": {"A": {"gio": 8, "han_nam": 2, "cap": "Giấy chứng nhận"}},
            "mau_qd": "qd.xlsx", "mau_so": "so.xlsx", "dang_so": "{STT}/MOCK/{NAM}", "chuoi_so": "loai",
            "tach": "cong_ty", "ap_dung": {"nhom": ["A"], "loai": ["Lần đầu"]},
            "bien": [{"ten": "DIA_DIEM", "nguon": "nhap", "bat_buoc": True},
                     {"ten": "MST", "nguon": "cong_ty"},
                     {"ten": "TRUNG_TAM", "nguon": "co_dinh", "gia_tri": "Trung tâm mẫu"},
                     {"ten": "QUE_QUAN", "nguon": "cot", "cot": "Quê quán", "bat_buoc": True}]}


class CauHinh(unittest.TestCase):
    def test_cau_hinh_luu_va_doc(self):
        thu_muc = tempfile.TemporaryDirectory()
        self.addCleanup(thu_muc.cleanup)
        p = os.path.join(thu_muc.name, "loai_ho_so.json")
        assert loai_ho_so.doc(p) == {"loai": {}, "theo_cong_ty": {}}
        d = {"loai": {"MOCK": _loai()}, "theo_cong_ty": {}}
        loai_ho_so.luu(p, d)
        assert loai_ho_so.doc(p) == d


    def test_cau_hinh_sai(self):
        l = dict(_loai(), chuoi_so="nhom", dang_so="{STT}", bien=[{"ten": "HO_TEN", "nguon": "nhap"}])
        loi = " | ".join(loai_ho_so.kiem("44", l))
        assert "mã gồm" in loi and "{NHOM}" in loi and "trùng tên" in loi


    def test_ap_dung_va_bien_bon_nguon(self):
        l = _loai()
        assert loai_ho_so.ap_dung(l, "A", "Lần đầu", "x") and not loai_ho_so.ap_dung(l, "A", "Định kỳ", "x")
        chung, rieng, thieu = loai_ho_so.gia_tri_bien(
            l, {"DIA_DIEM": "Phòng 1"}, {"MST": "000"}, [{"quê quán": "Nơi A"}, {}])
        assert chung == {"DIA_DIEM": "Phòng 1", "MST": "000", "TRUNG_TAM": "Trung tâm mẫu"}
        assert rieng == [{"QUE_QUAN": "Nơi A"}, {"QUE_QUAN": ""}]
        assert thieu == ["QUE_QUAN: học viên thứ 2"]
