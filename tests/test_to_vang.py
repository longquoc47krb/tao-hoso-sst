"""Dòng thiếu thông tin được tô vàng. MOCK DATA."""
import io
import unittest

import openpyxl

from sst.dien_bien import dien
from sst.xlsx_va import So


def _vang(ws, o):
    return ws[o].fill.fill_type == "solid" and ws[o].fill.fgColor.rgb == "FFFFFF00"


def _byte(wb):
    r = io.BytesIO()
    wb.save(r)
    return r.getvalue()


class ToVang(unittest.TestCase):
    def test_mau_dien_bien(self):
        wb = openpyxl.Workbook()
        wb.active.append(["Họ tên", "Sinh"])
        wb.active.append(["{HO_TEN}", "{NGAY_SINH}"])
        ra = dien(_byte(wb), {}, [{"HO_TEN": "Đủ", "NGAY_SINH": 1990}, {"HO_TEN": "Thiếu", "NGAY_SINH": None}])
        ws = openpyxl.load_workbook(io.BytesIO(ra)).active
        self.assertEqual([_vang(ws, o) for o in ("A2", "B2", "A3", "B3")], [False, False, True, True])

    def test_cot_an_thi_khong_tinh(self):
        wb = openpyxl.Workbook()
        wb.active.append(["Họ tên", "Sinh"])
        wb.active.append(["{HO_TEN}", "{NGAY_SINH}"])
        wb.active.column_dimensions["B"].hidden = True
        ra = dien(_byte(wb), {}, [{"HO_TEN": "Thiếu", "NGAY_SINH": None}])
        self.assertFalse(_vang(openpyxl.load_workbook(io.BytesIO(ra)).active, "A2"))

    def test_bo_mau_khi_da_du(self):
        so = So(_byte(openpyxl.Workbook()))
        ten = next(iter(so.sheets))
        so.to_dong(ten, 2, "C", True)
        so = So(so.luu())
        so.to_dong(ten, 2, "C", False)
        ws = openpyxl.load_workbook(io.BytesIO(so.luu())).active
        self.assertFalse(any(_vang(ws, o) for o in ("A2", "B2", "C2")))


if __name__ == "__main__":
    unittest.main()
