"""Nhóm 4 tra VLOOKUP về file danh sách gốc. MOCK DATA."""
import os, sys, tempfile, unittest
from datetime import date, datetime
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import openpyxl
from sst.co_ban import HocVien
from sst.danh_sach_goc import tim_nguon, tra_danh_sach


class DanhSachGoc(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.TemporaryDirectory()
        self.p = os.path.join(self.tam.name, "Khach.xlsx")

    def tearDown(self):
        self.tam.cleanup()

    def ghi(self, hang, sheet="Nhóm 4", tieu_de=("STT", "Họ và tên", "Ngày sinh", "Chức vụ", "Đơn vị")):
        wb = openpyxl.Workbook()
        wb.active.title = sheet
        wb.active.append(["DANH SÁCH"])
        wb.active.append(list(tieu_de))
        for h in hang:
            wb.active.append(list(h))
        wb.save(self.p)

    def tra(self, *hv):
        return [x and (x[1], {k: f("B8", 3) for k, f in x[2].items()}, x[3]) for x in tra_danh_sach(self.p, list(hv))]

    def test_cong_thuc(self):
        self.ghi([(1, "Người Một", "01/02/1990", "Thợ", None), (2, "NGƯỜI  HAI ", datetime(1988, 3, 4), "Thợ", "Kho A"),
                  (3, "Người Ba", 1985, "Thợ", "Kho B")], "Khách 'A' - nhóm 4")
        v = lambda n: f"VLOOKUP(B8,'[3]Khách ''A'' - nhóm 4'!$A:${'ABCDE'[n - 1]},{n},FALSE)"
        mot, hai, ba = self.tra(HocVien(1, "Người Một", date(1990, 2, 1), chuc_vu="Thợ", don_vi="CTY"),
                                HocVien(2, "Người Hai", date(1988, 3, 4), chuc_vu="Thợ hàn", don_vi="Kho A"),
                                HocVien(3, "Người Ba", 1985, chuc_vu="Thợ", don_vi="Kho B"))
        self.assertEqual((mot[0], mot[1]["ten"], mot[1]["cv"], mot[2]), (1, v(2), v(4), []))
        self.assertNotIn("dv", mot[1])                          # danh sách để trống: app lấy tên công ty
        self.assertEqual((hai[0], hai[1]["ten"], hai[1]["dv"]), (2, f"PROPER(TRIM({v(2)}))", v(5)))
        self.assertEqual((hai[2], "cv" in hai[1]), (["cv"], False))    # đã sửa trong app: không kéo dữ liệu cũ về
        self.assertIn(v(3), ba[1]["ns"])

    def test_khong_co_khoa_thi_khong_tra(self):
        hv = HocVien(1, "Người Một", 1990, chuc_vu="Thợ")
        self.ghi([(1, "Người Một", 1990, "Thợ", None), (1, "Người Hai", 1991, "Thợ", None)])
        self.assertEqual(self.tra(hv), [None])                  # STT trùng
        self.ghi([(None, "Người Một", 1990, "Thợ", None)])
        self.assertEqual(self.tra(hv), [None])
        self.ghi([(1, "Người Một", 1970, "Thợ", None)])
        self.assertEqual(self.tra(hv), [None])                  # cùng tên, khác năm sinh: người khác
        self.ghi([("Người Một", 1990, "Thợ")], tieu_de=("Họ và tên", "Ngày sinh", "Chức vụ"))
        self.assertEqual(self.tra(hv), [None])

    def test_tim_nguon(self):
        self.ghi([(1, "Người Một", 1990, "Thợ", None)])
        for ten, ghi in (("Khach - file nhap.xlsx", None), ("Khach - file nhap 2.xlsx", None),
                         ("Khach - CTY - B - file nhap.xlsx", None), ("doi ten.xlsx", "Khach.xlsx")):
            p = os.path.join(self.tam.name, ten)
            wb = openpyxl.Workbook()
            wb.properties.identifier = ghi
            wb.save(p)
            self.assertTrue(os.path.samefile(tim_nguon(p), self.p), ten)
        openpyxl.Workbook().save(p := os.path.join(self.tam.name, "tu dien.xlsx"))
        self.assertIsNone(tim_nguon(p))


if __name__ == "__main__":
    unittest.main()
