"""Chỉ có năm sinh thì vẫn phải giữ được. MOCK DATA."""
import os
import tempfile
import unittest
from datetime import date

import openpyxl

from sst.co_ban import doc_ngay_sinh
from sst.doc_file import doc_file


class NamSinh(unittest.TestCase):
    def test_cac_cach_ghi(self):
        for v in (1990, 1990.0, "1990", "'1990", "Năm 1990", "Năm sinh: 1990", "SN 1990", "1990."):
            self.assertEqual(doc_ngay_sinh(v), 1990, v)
        self.assertEqual(doc_ngay_sinh(" 12 / 05 / 1990 "), date(1990, 5, 12))
        for v in ("12/5/90", "05/1990", "90", "không rõ", "", None):
            self.assertIsNone(doc_ngay_sinh(v), v)

    def test_danh_sach_mot_sheet(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Họ và tên", "Năm sinh", "Nội dung huấn luyện"])
        ws.append(["Người Một", 1990, "Nhóm 1"])
        ws.append(["Người Hai", "Năm 1988", "Nhóm 1"])
        ws.append(["Người Ba", "12/5/90", "Nhóm 1"])
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "mock.xlsx")
            wb.save(p)
            bo = doc_file(p, "CÔNG TY MẪU")
        self.assertEqual([h.ngay_sinh for h in bo.hoc_vien], [1990, 1988, None])
        self.assertTrue(any("12/5/90" in x.thong_bao for x in bo.loi))


if __name__ == "__main__":
    unittest.main()
