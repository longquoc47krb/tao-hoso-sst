import os, re, shutil, sys, tempfile, unittest, zipfile, io
from datetime import date, datetime, time
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import openpyxl
from sst.co_ban import BoDuLieu, HocVien, LopHoc, tai_cau_hinh
from sst import ghi_du_lieu as g
from sst.an_toan import DangMo
from sst.xlsx_va import So

CFG = tai_cau_hinh()
# Cần thư mục 'mau' của dự án (file theo dõi giả số cuối 100 và file mẫu đã làm sạch)
MAU = os.environ.get("SST_MAU") or os.path.join(os.path.dirname(__file__), "..", "mau")


def du_lieu(cong_ty="CÔNG TY TNHH THỬ NGHIỆM XYZ", ky=date(2026, 12, 22)):
    lop = [LopHoc("N1", "44", 1, ngay=[date(2026, 12, 14), date(2026, 12, 15)], giang_vien=["GV A"]),
           LopHoc("N3-01", "44", 3, "KTAT làm việc trên cao", [date(2026, 12, 7)], giang_vien=["GV A"]),
           LopHoc("N3-02", "44", 3, "KTAT hàn, cắt kim loại", [date(2026, 12, 8)], giang_vien=["GV A"]),
           LopHoc("HC1", "25", 1, ngay=[date(2026, 12, 9)], giang_vien=["GV B"]),
           LopHoc("DIEN-01", "62", 0, ngay=[date(2026, 12, 10)], giang_vien=["GV B"]),
           LopHoc("SCC-01", "SCC", 0, ngay=[date(2026, 12, 11)], giang_vien=["GV C"], doi_tuong_scc="Người lao động")]
    hv = HocVien(1, "Người Thử Một", date(1990, 5, 6), "Nam", chuc_vu="Thợ", don_vi=cong_ty, msnv="007",
                 lop=[l.ma for l in lop], bac_dien="3/5")
    hv2 = HocVien(2, "Người Thử Hai", 1988, "Nữ", chuc_vu="Thợ", don_vi=cong_ty, lop=["N1", "N3-01"])
    return BoDuLieu(cong_ty=cong_ty, lop=lop, hoc_vien=[hv, hv2],
                    so_qd={nd: (1, ky) for nd in ("44", "25", "62", "SCC")})


class DoiChieu(unittest.TestCase):
    """So một dòng sổ làm tay với hồ sơ; không cần thư mục mau."""

    class Sheet:
        def __init__(self, **o):
            self.o = o

        def gia_tri(self, r, c):
            return self.o.get(c)

    V = {"B": "Người Thử Một", "D": date(1990, 5, 6), "G": "CTY XYZ",
         "H": "14,15,19/12/2026", "J": "TP.Hồ Chí Minh, Ngày 22 tháng 12 năm 2026"}
    M = g.Muc(None, None, [], date(2026, 12, 22), "cn44")

    def trung(self, **khac):
        return g._trung(self.Sheet(**{**self.V, **khac}), 1, self.M, self.V)

    def test_cach_viet_khac_van_khop(self):
        for sinh in (32999, 32999.0, "06/05/1990", "6/5/1990"):
            self.assertTrue(self.trung(D=sinh), sinh)
        for ngay in ("14/12, 15/12 và 19/12/2026", "14, 15 và 19/12/2026"):
            self.assertTrue(self.trung(H=ngay), ngay)
        self.assertTrue(g._khop(self.Sheet(D=1988), 1, "cn44", "D", {"D": 1988}))
        self.assertTrue(g._khop(self.Sheet(D="1988"), 1, "cn44", "D", {"D": 1988}))

    def test_khac_nguoi_khac_ngay_khong_khop(self):
        self.assertFalse(self.trung(D="07/05/1990"))
        self.assertFalse(self.trung(D=None))
        self.assertFalse(self.trung(H="14,15/12/2026"))
        self.assertFalse(self.trung(H="không rõ"))
        self.assertFalse(self.trung(B="Người Thử Hai"))

    def test_ngay_ky(self):
        ky = g._ngay_ky(self.V["J"])
        for x in (date(2026, 12, 22), 46378, "22/12/2026", "TP. Hồ Chí Minh, ngày 22 tháng 12 năm 2026"):
            self.assertEqual(g._ngay_ky(x), ky, x)


@unittest.skipUnless(os.path.isdir(os.path.join(MAU, "HO SO HUAN LUYEN")), "không có thư mục mau")
class Ghi(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        nam = os.path.join(self.tam, "HỒ SƠ NĂM 2026")
        shutil.copytree(MAU, nam)
        self.goc = os.path.join(nam, "HO SO HUAN LUYEN")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def chay(self, bo, nd, **kw):
        kh = g.chuan_bi(self.goc, bo, nd, CFG, **kw)
        g.thuc_hien(kh)
        return kh

    def test_so_va_tao_lai(self):
        kh = self.chay(du_lieu(), "44")
        cn = [m.so for m in kh.muc if m.loai == "cn44"]
        the = [m.so_ghi for m in kh.muc if m.loai == "the44"]
        self.assertEqual(cn, [101, 102])
        self.assertEqual(the, ["1/2026/TATLĐ", "2/2026/TATLĐ", "3/2026/TATLĐ"])
        p = g.file_theo_doi(self.goc, "44", 1)
        ws = openpyxl.load_workbook(p)["Thong tin cap chung Nhan"]
        self.assertEqual([ws["A8"].value, ws["B8"].value, ws["F8"].value], [101, "Người Thử Một", None])
        self.assertEqual(ws["I8"].value, "Từ ngày 22/12/2026 đến ngày 22/12/2028")
        lan2 = self.chay(du_lieu(), "44")
        self.assertEqual(lan2.viec, [])
        self.assertEqual([m.so for m in lan2.muc], [m.so for m in kh.muc])

    def test_so_ghi_tay_khong_cap_trung(self):
        lan1 = self.chay(du_lieu(), "44")
        p = g.file_theo_doi(self.goc, "44", 1)
        with open(p, "rb") as f:
            so = So(f.read())
        sh = so.sheet(g.TRANG_TINH)
        r = sh.dong_cuoi("B", 5) - 1                             # dòng của Người Thử Một
        sh.ghi(r, "D", "06/05/1990", sh.kieu(r, "D"))            # ngày sinh gõ dạng chữ
        sh.ghi(r, "H", "14/12 và 15/12/2026", sh.kieu(r, "H"))   # ngày học viết kiểu khác
        with open(p, "wb") as f:
            f.write(so.luu())
        lan2 = self.chay(du_lieu(), "44")
        self.assertEqual(lan2.viec, [])
        self.assertEqual([m.so for m in lan2.muc], [m.so for m in lan1.muc])

    def so_chung_gia(self):
        """Sổ chung 2027 (MOCK DATA): mỗi nhóm một sheet, tiêu đề dòng 4, nhập từ dòng 6."""
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        tieu = ["Số CC", "Họ và Tên", "Nam/Nữ", "Năm Sinh", "Chức Vụ", "CMND", "Đơn vị Công Tác", "NGÀY HL",
                "Thời hạn", "Ngày Kí", "QUỐC TỊCH", "NGÀY HL (in)", "NGÀY KÝ", "MSNV", None,
                "NGƯỜI PHỤ TRÁCH", "NGÀY LÀM"]
        for n in (1, 2, 5, 6):
            ws = wb.create_sheet(f"Theo doi N{n}")
            for c, v in enumerate(tieu, 1):
                ws.cell(4, c, v)
        p = os.path.join(self.goc, "Theo doi cap chung nhan 2027 - Nhom 1 2 5 6.xlsx")
        wb.save(p)
        return p

    def test_so_chung_2027(self):
        p = self.so_chung_gia()
        bo = du_lieu(ky=date(2027, 1, 5))
        bo.lop.append(LopHoc("N2", "44", 2, ngay=[date(2026, 12, 16)], giang_vien=["GV A"]))
        bo.hoc_vien[0].lop.append("N2")
        bo.hoc_vien[0].cccd = "001234567890"
        kh = g.chuan_bi(self.goc, bo, "44", CFG)
        self.assertEqual(sum(v[0] == p for v in kh.viec), 1)         # một file, ghi một lần
        g.thuc_hien(kh)
        wb = openpyxl.load_workbook(p)
        n1, n2 = wb["Theo doi N1"], wb["Theo doi N2"]
        self.assertEqual([n1["A6"].value, n1["A7"].value, n2["A6"].value], [1, 2, 1])
        self.assertEqual([n1["B6"].value, n2["B6"].value], ["Người Thử Một"] * 2)
        self.assertEqual([n1["F6"].value, n2["F6"].value, n1["F7"].value], ["001234567890"] * 2 + [None])
        self.assertEqual(n1["N6"].value, "007")
        self.assertNotIn(p, [v[0] for v in g.chuan_bi(self.goc, bo, "44", CFG).viec])   # chạy lại: không thêm

    def test_chon_file_theo_doi(self):
        goc_p = self.so_chung_gia()
        chon = os.path.join(self.tam, "so toi chon.xlsx")            # tên khác chuẩn, nhận theo sheet
        shutil.move(goc_p, chon)
        bo = du_lieu(ky=date(2027, 1, 5))
        bo.lop = [l for l in bo.lop if l.ma == "N1"]
        for h in bo.hoc_vien:
            h.lop = ["N1"]
        kh = self.chay_voi(bo, chon)
        self.assertEqual([v[0] for v in kh.viec], [chon])
        self.assertEqual([m.so for m in kh.muc], [1, 2])

    def test_chon_file_sai_nhom(self):
        sai = os.path.join(self.tam, "Theo doi cap chung nhan nhom 2.2026.xlsx")
        with self.assertRaises(ValueError):
            g.file_theo_doi(self.goc, "44", 1, [sai])

    def chay_voi(self, bo, file_so):
        kh = g.chuan_bi(self.goc, bo, "44", dict(CFG, chon_so=[file_so]))
        g.thuc_hien(kh)
        return kh

    def test_thay_lien_ket_hai_lan(self):
        wb = openpyxl.Workbook()
        b = io.BytesIO()
        wb.save(b)
        du_lieu_ = b.getvalue()
        for trang in ("Một", ["Hai", "Ba"]):                 # lần hai thay trên file đã có liên kết của app
            so = So(du_lieu_)
            so.dat_lien_ket([("../so.xlsx", trang)])
            du_lieu_ = so.luu()
        with zipfile.ZipFile(io.BytesIO(du_lieu_)) as z:
            self.assertEqual(re.findall(rb'sheetName val="([^"]*)"', z.read("xl/externalLinks/appLink1.xml")),
                             [b"Hai", b"Ba"])
        openpyxl.load_workbook(io.BytesIO(du_lieu_))         # mở được: không thiếu phần nào

    def test_ba_nghi_dinh_con_lai(self):
        self.assertEqual([m.so_ghi for m in self.chay(du_lieu(), "25").muc], ["101/N1-NĐ25/2026"])
        self.assertEqual([m.so_ghi for m in self.chay(du_lieu(), "SCC").muc], ["101/2026-CNSCC"])
        kh = self.chay(du_lieu(), "62")
        self.assertEqual([m.so_ghi for m in kh.muc], ["1/2026/HLATMN/TATĐ"])
        ws = openpyxl.load_workbook(kh.viec[0][0], read_only=True)["Thong tin cap the"]
        self.assertEqual([ws["B18"].value, ws["E18"].value, ws["B16"].value], ["Người Thử Một", "3/5", None])

    def test_nam_2027_tu_1(self):
        kh = self.chay(du_lieu(ky=date(2027, 1, 5)), "25")
        self.assertEqual(kh.muc[0].so, 1)

    def test_giu_hinh_va_cong_thuc(self):
        p = g.file_theo_doi(self.goc, "44", 1)
        truoc = zipfile.ZipFile(p)
        ten = set(truoc.namelist())
        khac = {n: truoc.read(n) for n in ten if n.startswith("xl/worksheets/")}
        truoc.close()
        kh = self.chay(du_lieu(), "44")
        sau = zipfile.ZipFile(p)
        self.assertEqual(set(sau.namelist()), ten - ({"xl/calcChain.xml"} - set(sau.namelist())))
        self.assertEqual(sum(sau.read(n) != b for n, b in khac.items()), 1)
        self.assertTrue(os.listdir(os.path.join(self.goc, "SAO LUU APP")))

    def test_file_dang_mo(self):
        p = g.file_theo_doi(self.goc, "44", 1)
        with open(p, "rb") as f:
            truoc = f.read()
        kh = g.chuan_bi(self.goc, du_lieu(), "44", CFG)
        khoa_file = os.path.join(os.path.dirname(p), "~$" + os.path.basename(p))
        excel = None
        if sys.platform == "win32":
            excel = open(p, "rb")
        else:
            open(khoa_file, "w").close()
        with self.assertRaises(DangMo):
            g.thuc_hien(kh)
        if excel:
            excel.close()
        with open(p, "rb") as f:
            self.assertEqual(f.read(), truoc)
        self.assertFalse(any(os.path.exists(v[0]) for v in kh.viec if v[2] is None))

    def test_cong_ty_ten_gan_giong(self):
        self.chay(du_lieu(), "44")
        with self.assertRaises(g.CanChon):
            g.chuan_bi(self.goc, du_lieu("Công ty Thử Nghiệm XY"), "44", CFG)

    def test_thoi_han(self):
        ky = date(2026, 10, 2)
        self.assertEqual(g.thoi_han(ky, 2, cung_ngay=True), "Từ ngày 02/10/2026 đến ngày 02/10/2028")
        self.assertEqual(g.thoi_han(ky, 2), "Từ ngày 02/10/2026 đến ngày 01/10/2028")
        self.assertEqual(g.thoi_han(date(2028, 2, 29), 2, cung_ngay=True), "Từ ngày 29/02/2028 đến ngày 28/02/2030")

    def test_dang_ngay(self):
        d = lambda *x: [date(2026, 12, i) for i in x]
        self.assertEqual(g.ngay_dai(d(14, 15, 16)), "14/12/2026 đến 16/12/2026")
        self.assertEqual(g.ngay_ngan(d(14, 15, 16)), "14-16/12/2026")
        self.assertEqual(g.ngay_dai(d(14, 15, 17)), "14,15,17/12/2026")
        for ds, chu in ((d(19, 21, 22, 23, 24, 25), "19-25/12/2026"),       # 20/12 là Chủ nhật
                        (d(19, 21), "19,21/12/2026"),
                        (d(14, 15, 16, 18, 22, 23), "14-16,18,22,23/12/2026"),
                        (d(19, 20, 21), "19,20,21/12/2026")):               # có học Chủ nhật
            self.assertEqual(g.ngay_ngan(ds), chu)
            self.assertEqual(g.doc_cac_ngay(chu), ds)
        self.assertEqual(g.doc_cac_ngay("19/12/2026 đến 21/12/2026"), d(19, 20, 21))

class CongThucChung(unittest.TestCase):
    def test_ghi_de_o_goc(self):
        from sst.xlsx_va import So
        wb = openpyxl.Workbook()
        wb.active.title = "S"
        for r in (1, 2, 3):
            wb.active[f"B{r}"] = "x"
        b = io.BytesIO(); wb.save(b)
        so = So(b.getvalue())
        sh = so.sheet("S")
        sh.ghi(1, "A", cong_thuc="PROPER(B1)")
        sh.ghi(2, "A", cong_thuc="x"); sh.ghi(3, "A", cong_thuc="x")
        f = lambda r: sh._o(r)["A"].find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f")
        f(1).set("t", "shared"); f(1).set("si", "0"); f(1).set("ref", "A1:A3")
        for r in (2, 3):
            f(r).set("t", "shared"); f(r).set("si", "0"); f(r).text = None
        sh.ghi(1, "A", "mới")
        ws = openpyxl.load_workbook(io.BytesIO(so.luu()))["S"]
        self.assertEqual([ws["A1"].value, ws["A2"].value, ws["A3"].value], ["mới", "=PROPER(B2)", "=PROPER(B3)"])


if __name__ == "__main__":
    unittest.main()
