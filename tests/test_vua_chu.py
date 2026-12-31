"""Chữ dài trong danh sách được xuống dòng, không mất chữ. MOCK DATA."""
import io
import unittest

import openpyxl

from sst.dien_bien import dien


class VuaChu(unittest.TestCase):
    def test_xuong_dong_va_noi_cot(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Công việc", "Mã"])
        ws.append(["{CHUC_VU}", "{MA_SO}"])
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 5
        r = io.BytesIO()
        wb.save(r)
        dai = "Công nhân vận hành thiết bị nâng và xe nâng hàng tại kho nguyên liệu"
        ra = dien(r.getvalue(), {}, [{"CHUC_VU": dai, "MA_SO": "MOCK-000000000001"},
                                     {"CHUC_VU": "Thợ", "MA_SO": "1"}])
        ws = openpyxl.load_workbook(io.BytesIO(ra)).active
        self.assertTrue(ws["A2"].alignment.wrap_text)
        self.assertGreater(ws.row_dimensions[2].height, 40)
        self.assertFalse(ws["A3"].alignment.wrap_text)
        self.assertIsNone(ws.row_dimensions[3].height)
        self.assertGreater(ws.column_dimensions["B"].width, 15)
        self.assertEqual(ws.column_dimensions["A"].width, 12)


if __name__ == "__main__":
    unittest.main()
