import os, sys, tempfile, unittest
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from sst.so_qd import quet, so_tiep, tach_so


class SoQuyetDinh(unittest.TestCase):
    def test_tach_so(self):
        for ten, kq in {"QĐ-01- 12 CÔNG TY A.xlsx": (1, 12), "QD 02- 09 ND25 - CTY.xlsx": (2, 9),
                        "QĐ-03 - 11 NĐ62 CTY.xlsx": (3, 11), "QĐ 04-12-SCC CTY.xlsx": (4, 12),
                        "QĐ-100-08 CTY.xlsx": (100, 8), "QĐ-05.1-04 CTY.xlsx": (5, 4),
                        "QĐ-00- 12 MẪU.xlsx": None, "QĐ-XX- 11 CTY.xlsx": None, "QD MỞ LỚP - MẪU.xlsx": None,
                        "QĐ-07- 2026 CTY.xlsx": None, "Bảng kê 01-12.xlsx": None}.items():
            self.assertEqual(tach_so(ten), kq, ten)

    def test_so_tiep(self):
        self.assertEqual(so_tiep(set()), (1, []))
        self.assertEqual(so_tiep({1, 2, 5}), (6, []))                # không lấp số khuyết
        self.assertEqual(so_tiep({*range(1, 60), 100}), (60, [100]))  # số nhảy cóc không kéo dãy lên 101

    def test_quet_dung_thu_muc(self):
        with tempfile.TemporaryDirectory() as nam:
            for p in ("HO SO HUAN LUYEN/HO SO HL THEO DOI THANG 12/QĐ-07- 12 CTY.xlsx",
                      "HO SO HUAN LUYEN/HO SO HL THEO DOI THANG 12/~$QĐ-90- 12 CTY.xlsx",
                      "HO SO HUAN LUYEN/HO SO HL THEO DOI THANG 11/QĐ-30- 11 CTY.xlsx",
                      "HO SO HUAN LUYEN/THE AT 2027/QĐ-80- 12 CTY.xlsx",
                      "HO SO NĐ25/SO THEO DOI THANG 12/QD 02- 12 ND25 - CTY.xlsx",
                      "rieng/QĐ-08- 12 CTY.xlsx", "rieng/QĐ 05-12-SCC CTY.xlsx", "rieng/QĐ-06- 12 NĐ62 CTY.xlsx"):
                os.makedirs(os.path.dirname(os.path.join(nam, p)), exist_ok=True)
                open(os.path.join(nam, p), "w").close()
            goc = os.path.join(nam, "HO SO HUAN LUYEN")
            self.assertEqual(quet(goc, "44"), {12: {7}, 11: {30}})
            self.assertEqual(quet(goc, "44", os.path.join(nam, "rieng")), {12: {7, 8}, 11: {30}})
            self.assertEqual(quet(goc, "25", os.path.join(nam, "rieng")), {12: {2}})


if __name__ == "__main__":
    unittest.main()
