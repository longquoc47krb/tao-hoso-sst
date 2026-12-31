"""Sổ cấp số của loại hồ sơ tùy chọn. Mẫu dựng trong test: MOCK DATA."""
import io
import os
import tempfile
import unittest

import openpyxl
from openpyxl.styles import Font

from sst.an_toan import ghi_nhieu_file
from sst.dien_bien import LoiMau
from sst.so_cap import chuan_bi, duong_dan_so, kiem_lai

COT = ["{SO_CAP}", "{HO_TEN}", "{NGAY_SINH}", "{TEN_CONG_TY}", "{NGAY_HOC}", "{NHOM}", "{SO_QD}", "Đạt",
       None]


def _mau(cot=COT):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "So"
    ws["A1"] = "MOCK DATA - SỔ {TEN_LOAI} NĂM {NAM}"
    ws.append(["Số", "Họ tên", "Sinh", "Công ty", "Ngày học", "Nhóm", "QĐ", "Kết quả", "Độ dài tên"])
    ws.append(cot)
    ws["I3"] = "=LEN(B3)"
    ws["B3"].font = Font(italic=True)
    ws.row_dimensions[3].height = 28
    ws.print_area = "A1:I3"
    ra = io.BytesIO()
    wb.save(ra)
    return ra.getvalue()


def _loai(**k):
    return {"ten": "Loại mẫu", "nhom": {"A": {}, "B": {}}, "dang_so": "{STT}/{NHOM}-MOCK/{NAM}",
            "chuoi_so": "loai", **k}


def _hv(ten, nhom="A", sinh="01/01/1990", cty="CÔNG TY MẪU", qd="01-01/MOCK"):
    return {"HO_TEN": ten, "NGAY_SINH": sinh, "TEN_CONG_TY": cty, "NGAY_HOC": "04,05/01/2027",
            "NHOM": nhom, "SO_QD": qd}


class SoCap(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.goc = os.path.join(d.name, "HO SO HUAN LUYEN")
        os.mkdir(self.goc)
        self.p = duong_dan_so(self.goc, "MOCK", _loai(), 2027)

    def lap(self, hoc_vien, loai=None, **k):
        kh = chuan_bi(self.p, k.pop("mau", _mau()), "MOCK", loai or _loai(), 2027, hoc_vien, **k)
        ghi_nhieu_file(kh.viec, lambda p, b: kiem_lai(kh, b))
        return kh

    def sheet(self):
        return openpyxl.load_workbook(self.p)["So"]

    def so(self, kh):
        return [x["SO_CAP"] for x in kh.so]

    def test_tao_so_moi_va_ghi_them(self):
        kh = self.lap([_hv("Người Một"), _hv("Người Hai", "B")])
        self.assertEqual(self.so(kh), ["1/A-MOCK/2027", "2/B-MOCK/2027"])
        kh = self.lap([_hv("Người Ba", cty="CÔNG TY KHÁC")])
        self.assertEqual(self.so(kh), ["3/A-MOCK/2027"])
        ws = self.sheet()
        self.assertEqual(ws["A1"].value, "MOCK DATA - SỔ Loại mẫu NĂM 2027")
        self.assertEqual([ws.cell(r, 2).value for r in (3, 4, 5)], ["Người Một", "Người Hai", "Người Ba"])
        self.assertEqual([ws[f"H{r}"].value for r in (3, 4, 5)], ["Đạt"] * 3)
        self.assertEqual(ws["I5"].value, "=LEN(B5)")
        self.assertTrue(ws["B5"].font.italic)
        self.assertGreaterEqual(ws.row_dimensions[5].height, 28)
        self.assertTrue(ws.print_area.endswith("$A$1:$I$5"))

    def test_lap_lai_khong_cap_so_moi(self):
        self.lap([_hv("Người Một")])
        kh = chuan_bi(self.p, _mau(), "MOCK", _loai(), 2027, [_hv("người một")])
        self.assertEqual((self.so(kh), kh.so[0]["da_co"], kh.viec), (["1/A-MOCK/2027"], True, []))

    def test_tao_lai_sua_ten_giu_so(self):
        self.lap([_hv("Người Mai"), _hv("Người Hai")])
        kh = self.lap([_hv("Người Một"), _hv("Người Hai")], tao_lai=True)
        self.assertEqual(self.so(kh), ["1/A-MOCK/2027", "2/A-MOCK/2027"])
        self.assertIn("được sửa lại", " ".join(kh.canh_bao))
        ws = self.sheet()
        self.assertEqual((ws["B3"].value, ws.max_row), ("Người Một", 4))

    def test_chuoi_rieng_tung_nhom_va_so_bat_dau(self):
        loai = _loai(chuoi_so="nhom")
        kh = self.lap([_hv("Một"), _hv("Hai", "B"), _hv("Ba")], loai, so_bat_dau={"B": 7})
        self.assertEqual(self.so(kh), ["1/A-MOCK/2027", "7/B-MOCK/2027", "2/A-MOCK/2027"])
        kh = self.lap([_hv("Bốn", "B")], loai, so_bat_dau={"B": 7})
        self.assertEqual(self.so(kh), ["8/B-MOCK/2027"])
        self.assertIn("đã có người", " ".join(kh.canh_bao))

    def test_so_go_tay_la_nguon_dung(self):
        self.lap([_hv("Một")])
        wb = openpyxl.load_workbook(self.p)
        wb["So"]["A4"] = "40/A-MOCK/2027"               # số giữ chỗ, chưa có tên
        wb.save(self.p)
        self.assertEqual(self.so(self.lap([_hv("Hai")])), ["41/A-MOCK/2027"])
        self.assertEqual(self.sheet()["B5"].value, "Hai")
        wb = openpyxl.load_workbook(self.p)
        wb["So"]["A4"] = "bốn mươi"
        wb.save(self.p)
        with self.assertRaisesRegex(ValueError, "không đúng dạng"):
            self.lap([_hv("Ba")])

    def test_tieu_de_khac_mau_thi_dung(self):
        self.lap([_hv("Một")])
        wb = openpyxl.load_workbook(self.p)
        wb["So"].insert_cols(2)
        wb.save(self.p)
        with self.assertRaisesRegex(ValueError, "tiêu đề"):
            self.lap([_hv("Hai")])

    def test_mau_thieu_cot_va_bien_chua_khai(self):
        with self.assertRaisesRegex(LoiMau, "SO_QD"):
            self.lap([_hv("Một")], mau=_mau([c if c != "{SO_QD}" else None for c in COT]))
        with self.assertRaisesRegex(LoiMau, "QUE_QUAN"):
            self.lap([_hv("Một")], mau=_mau(COT[:7] + ["{QUE_QUAN}"]))

    def test_trung_dong_va_nhom_la(self):
        with self.assertRaisesRegex(ValueError, "giống hệt"):
            self.lap([_hv("Một"), _hv("Một")])
        with self.assertRaisesRegex(ValueError, "chưa khai"):
            self.lap([_hv("Một", "C")])
        self.assertFalse(os.path.exists(self.p))

    def test_doi_ten_loai_van_dung_so_cu(self):
        self.lap([_hv("Một")])
        self.assertEqual(duong_dan_so(self.goc, "MOCK", _loai(ten="Tên mới"), 2027), self.p)
        self.assertNotEqual(duong_dan_so(self.goc, "MOCK", _loai(), 2028), self.p)


if __name__ == "__main__":
    unittest.main()
