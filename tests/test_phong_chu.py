"""Mọi file app ghi ra dùng Times New Roman. MOCK DATA."""
import os
import tempfile
import unittest

import openpyxl
from openpyxl.styles import Font

from sst.xlsx_va import doi_phong_file


class PhongChu(unittest.TestCase):
    def test_doi_font_giu_dinh_dang(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "mock.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"], ws["A2"], ws["A3"], ws["A4"] = "mặc định", "đậm", "Arial", "bảng mã cũ"
            ws["A2"].font = Font(bold=True, size=14)
            ws["A3"].font = Font(name="Arial")
            ws["A4"].font = Font(name=".VnTime")
            ws["B1"] = '="Số: "&A1&"/N1/2026"'
            ws.oddHeader.center.text = "tiêu đề"
            ws.oddHeader.center.font = "Arial,Bold"
            wb.save(p)
            doi_phong_file(p)
            ws = openpyxl.load_workbook(p).active
            self.assertEqual(ws["B1"].value, '="Số: "&A1&"/N1/2026"')
            self.assertEqual([ws[f"A{r}"].font.name for r in (1, 2, 3, 4)],
                             ["Times New Roman"] * 3 + [".VnTime"])
            self.assertEqual((ws["A2"].font.bold, ws["A2"].font.size), (True, 14))
            self.assertEqual(ws.oddHeader.center.font, "Times New Roman,Bold")


if __name__ == "__main__":
    unittest.main()
