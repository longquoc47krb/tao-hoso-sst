import io, os, shutil, sys, tempfile, unittest, zipfile, re, html
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
from datetime import date
from test_ghi import du_lieu, CFG, MAU
from sst.tao_ho_so import tao_ho_so
from sst.xlsx_va import So, q


@unittest.skipUnless(os.path.isdir(os.path.join(MAU, "HO SO HUAN LUYEN")), "không có thư mục mau")
class FileIn(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        nam = os.path.join(self.tam, "HỒ SƠ NĂM 2026")
        shutil.copytree(MAU, nam)
        self.goc = os.path.join(nam, "HO SO HUAN LUYEN")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def tao(self, nd, bo=None):
        kq = tao_ho_so(self.goc, bo or du_lieu(), nd, CFG, os.path.join(self.tam, "kq"))
        p = kq["file_in"][0]
        with zipfile.ZipFile(p) as z:
            s = "".join(html.unescape(z.read(n).decode("utf8", "ignore")) for n in z.namelist() if n.endswith((".xml", ".rels")))
        for cam in ("Tên 10", "DA LIỄU", "NIGICO", "MÊ KÔNG", "Trần Thanh Dân", "externalLink", "[1]!"):
            self.assertNotIn(cam, s)
        so = So(open(p, "rb").read())            # openpyxl tốn quá nhiều bộ nhớ với file thẻ điện
        ct = []
        for ten in so.sheets:
            if ten == "Thong tin cap the":
                continue
            for c in so.sheet(ten).data.iter(q("c")):
                f = c.find(q("f"))
                if f is not None and f.text:
                    ct.append(f.text)
        for f in ct:
            self.assertEqual(f.count("VLOOKUP("), f.count(",FALSE)"), f)
        return so, ct

    def test_the_44(self):
        bo = du_lieu()
        for h in bo.hoc_vien:
            h.msnv = ""
        wb, ct = self.tao("44", bo)
        self.assertEqual(list(wb.sheets), ["Bìa (ccty) (2)", "IN 1 dong ", "Thong tin cap the"])
        so = wb.sheet("Bìa (ccty) (2)").gia_tri(7, "F")
        self.assertEqual(wb.sheet("Thong tin cap the").gia_tri(16, "A"), so)
        self.assertIn("'Bìa (ccty) (2)'!F7", ct)

    def test_the_44_msnv(self):
        bo = du_lieu()
        bo.hoc_vien[0].msnv = "007"
        wb, _ = self.tao("44", bo)
        self.assertEqual(list(wb.sheets)[1], "IN 1 dong  msnv")
        self.assertEqual(wb.sheet("Thong tin cap the").gia_tri(16, "L"), "007")

    def test_the_62(self):
        wb, ct = self.tao("62")
        self.assertEqual(list(wb.sheets), ["mat truoc", "IN 1 dong ", "Thong tin cap the"])
        self.assertIn("'mat truoc'!F1", ct)
        self.assertTrue(any("/2026/HLATMN" in f for f in ct))

    def test_chung_nhan(self):
        for nd in ("44", "25", "SCC"):
            kq = tao_ho_so(self.goc, du_lieu(), nd, CFG, os.path.join(self.tam, "cn" + nd))
            muc = [m for m in kq["muc"] if m.loai in ("cn44", "cn25", "scc")]
            tep = [p for p in kq["file_in"] if os.path.basename(p).startswith("CHUNG NHAN")]
            self.assertEqual(bool(muc), bool(tep), (nd, kq["canh_bao"]))
            trang = []
            for p in tep:
                so = So(open(p, "rb").read())
                self.assertEqual(list(so.sheets)[-1], "Thong tin cap chung Nhan")
                for ten in list(so.sheets)[:-1]:
                    trang.append(ten)
                    for c in so.sheet(ten).data.iter(q("c")):
                        f = c.find(q("f"))
                        if f is not None and f.text and "VLOOKUP" in f.text:
                            self.assertEqual(f.text.count("VLOOKUP("), f.text.count(",FALSE)"), f.text)
                            self.assertNotIn("[", f.text)
                with zipfile.ZipFile(p) as z:
                    self.assertFalse([n for n in z.namelist() if "externalLink" in n or "thumbnail" in n])
            self.assertEqual(sorted(trang), sorted(f"CN {m.so}" for m in muc))

    def test_mau_scc_theo_file_nhap(self):
        from sst.file_in import _mau_cn
        from sst.ghi_du_lieu import cac_muc, file_theo_doi
        so = So(open(file_theo_doi(self.goc, "SCC"), "rb").read())
        m = cac_muc(du_lieu(), "SCC")[0]
        for chon, ten in (("Ban đầu", "(2)"), ("Nâng cao", "(SCC NC)"), ("Ban đầu có nội dung huấn luyện", "NDHL)")):
            m.lop.mau_scc = chon
            self.assertIn(ten, _mau_cn(so, m))


if __name__ == "__main__":
    unittest.main()
