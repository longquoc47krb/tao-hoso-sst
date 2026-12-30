"""MOCK DATA: quyết định cũ giả, chỉ có các ô mà lich_cu đọc."""
import os
import tempfile
import unittest
from datetime import date

import openpyxl

from sst.co_ban import LopHoc
from sst.lich_cu import doc_lich_cu, ghep


class LichCu(unittest.TestCase):
    def test_doc_va_ghep(self):
        wb = openpyxl.Workbook()
        cn = wb.active
        cn.title = "So theo doi cap chung nhan"
        cn["A5"] = "3. Giảng viên huấn luyện : GV A, GV B"
        cn["B8"], cn["D9"], cn["H9"] = "Nhóm 1 : Người làm công tác quản lý", "Người 1", "14,15/12/2026"
        the = wb.create_sheet("So theo doi Cap The")
        the["A5"], the["A6"] = "3. Giảng viên huấn luyện :  GV C", "4. Đối tượng huấn luyện : Nhóm 3 - Hàn"
        the["D9"], the["I9"] = "Người 2", "16-18/12/2026"
        the["D10"], the["I10"] = "Người 3", "21/12/2026"
        tep = os.path.join(tempfile.mkdtemp(), "qd.xlsx")
        wb.save(tep)
        lop = [LopHoc("N1", "44", 1, ""), LopHoc("N3-01", "44", 3, "Hàn"), LopHoc("N2", "44", 2, "")]
        chep, ghi_chu = ghep(lop, doc_lich_cu(tep))
        self.assertEqual(chep, {"N1": ([date(2026, 12, 14), date(2026, 12, 15)], ["GV A", "GV B"])})
        self.assertEqual(len(ghi_chu), 2)       # N3 có hai đợt khác ngày, N2 không có: không đoán

    def test_lop_tach(self):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for k, ngay in ((2, "16/12/2026"), (1, "14/12/2026"), (3, "18/12/2026")):
            ws = wb.create_sheet(f"Nhóm 4-{k}")
            ws["A4"], ws["B8"], ws["F8"] = f"3. Giảng viên huấn luyện : GV {k}", "Người", ngay
        tep = os.path.join(tempfile.mkdtemp(), "qd.xlsx")
        wb.save(tep)
        lop = [LopHoc(f"N4-0{k}", "44", 4, "", tach="N4-01") for k in (1, 2, 3)]
        chep, ghi_chu = ghep(lop, doc_lich_cu(tep))
        self.assertEqual(ghi_chu, [])
        self.assertEqual({ma: (ngay[0].day, gv) for ma, (ngay, gv) in chep.items()},
                         {"N4-01": (14, ["GV 1"]), "N4-02": (16, ["GV 2"]), "N4-03": (18, ["GV 3"])})
        self.assertEqual(ghep(lop[:2], doc_lich_cu(tep))[0], {})       # lệch số lớp: không đoán
