import os, sys, tempfile, unittest
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from sst.quyet_dinh import TEN_MAU, THANG, file_mau
from sst.ghi_du_lieu import THU_MUC


class FileMau(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.TemporaryDirectory()
        self.nam = self.tam.name
        for d in THU_MUC.values():
            os.makedirs(os.path.join(self.nam, d))
        self.goc = os.path.join(self.nam, THU_MUC["44"])

    def tearDown(self):
        self.tam.cleanup()

    def tep(self, *p):
        p = os.path.join(self.nam, *p)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        open(p, "w").close()
        return p

    def test_mau_o_thu_muc_goc(self):
        for nd in THU_MUC:
            with self.assertRaises(FileNotFoundError):
                file_mau(self.goc, nd, 1)
            self.tep(THU_MUC[nd], THANG[nd].format(t="12"), TEN_MAU[nd].replace("01-SCC", "12-SCC"))
            dung = self.tep(THU_MUC[nd], TEN_MAU[nd])
            for thang in (1, 12):                            # mẫu ở gốc được ưu tiên, dùng cho mọi tháng
                self.assertTrue(os.path.samefile(file_mau(self.goc, nd, thang), dung), nd)

    def test_mau_trong_thu_muc_thang(self):                  # cấu trúc năm 2026
        for nd, ten in (("44", "QĐ-00- {t} MẪU.xlsx"), ("SCC", "QĐ 00-{t}-SCC MAU.xlsx")):
            p = {t: self.tep(THU_MUC[nd], THANG[nd].format(t=t), ten.format(t=t)) for t in ("03", "12")}
            self.assertTrue(os.path.samefile(file_mau(self.goc, nd, 3), p["03"]))
            self.assertTrue(os.path.samefile(file_mau(self.goc, nd, 5), p["12"]))


if __name__ == "__main__":
    unittest.main()
