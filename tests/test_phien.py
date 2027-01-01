import json, os, shutil, sys, tempfile, unittest
from datetime import date, datetime, time, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import openpyxl
from sst.co_ban import tai_cau_hinh
from sst.mau_nhap import noi_bo, khach
from sst import phien as P

CFG = tai_cau_hinh()
MAU = os.environ.get("SST_MAU", os.path.join(os.path.dirname(__file__), "..", "mau"))
KHUNG = [(time(7, 30), time(11, 30)), (time(13, 0), time(17, 0))]
TEN = "Người Giả Định"


class TachLop(unittest.TestCase):
    """MOCK DATA."""
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        self.tep = os.path.join(self.tam, "nhap.xlsx")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def _phien(self, so_nguoi):
        wb = noi_bo([], ["GV A"])
        lh, hv = wb["LỚP HỌC"], wb["HỌC VIÊN"]
        wb["CÔNG TY"]["B4"] = "CÔNG TY TNHH GIẢ"
        for c, v in {"A": "N1", "B": 1, "F": "14,15/12/2026", "H": "GV A", "M": "Định kỳ"}.items():
            lh[c + "6"] = v
        for i in range(so_nguoi):
            for c, v in {"B": f"Người Giả {i}", "C": "Nam", "D": "02/01/1990", "G": "Công nhân", "J": "N1"}.items():
                hv[f"{c}{6 + i}"] = v
        wb.save(self.tep)
        return P.Phien(self.tam, self.tep, CFG, os.path.join(self.tam, "ls.json"))

    def test_dung_120_thi_khong_tach(self):
        self.assertEqual(self._phien(120).de_xuat_tach(), [])

    def test_tach_deu_va_ghi_vao_file(self):
        p = self._phien(241)
        self.assertEqual([(m, len(n)) for m, n in p.de_xuat_tach()[0][1]],
                         [("N1", 81), ("N1-01", 80), ("N1-02", 80)])
        self.assertEqual(p.tach_lop(), {"N1-01": "N1", "N1-02": "N1"})
        self.assertEqual([sum(l.ma in h.lop for h in p.bo.hoc_vien) for l in p.bo.lop], [81, 80, 80])
        self.assertEqual({(l.nhom, l.loai, tuple(l.ngay), tuple(l.giang_vien)) for l in p.bo.lop},
                         {(1, "Định kỳ", (date(2026, 12, 14), date(2026, 12, 15)), ("GV A",))})
        self.assertEqual({l.tach for l in p.bo.lop}, {"N1"})
        self.assertEqual(p.de_xuat_tach(), [])

    def test_lop_da_co_buoi_hoc_thi_khong_tu_tach(self):
        p = self._phien(121)
        p.them_buoi(["N1"], date(2026, 12, 14), time(7, 30), time(11, 30), "GV A")
        p.sua_lich = False
        with self.assertRaises(ValueError):
            p.tach_lop()


@unittest.skipUnless(os.path.isdir(os.path.join(MAU, "HO SO HUAN LUYEN")), "không có thư mục mau")
class LuongGiaoDien(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        nam = os.path.join(self.tam, "HỒ SƠ NĂM 2026")
        shutil.copytree(MAU, nam)
        self.goc = os.path.join(nam, "HO SO HUAN LUYEN")
        self.tep = os.path.join(self.tam, "nhap.xlsx")
        wb = noi_bo(["Hàn"], ["GV A"])
        ct, lh, hv = wb["CÔNG TY"], wb["LỚP HỌC"], wb["HỌC VIÊN"]
        ct["B4"] = "CÔNG TY TNHH GIẢ"
        lh["A6"], lh["B6"], lh["H6"] = "N1", 1, "GV A"
        for c, v in {"B": TEN, "C": "Nam", "D": datetime(1990, 1, 2), "G": "Quản lý", "J": "N1"}.items():
            hv[c + "6"] = v
        wb.save(self.tep)
        self.ls = os.path.join(self.tam, "lich_su.json")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def test_chia_lich_xac_nhan_tao_ho_so(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        luc = datetime(2026, 12, 1, 8)
        moi, chua = p.xep(date(2026, 12, 7), date(2026, 12, 20), KHUNG, luc=luc)
        self.assertEqual((sum(b.so_gio for b in moi), chua), (16, []))
        self.assertFalse(p.kiem_tra(luc)[0])              # lịch chưa lưu
        p.luu_lich()
        self.assertEqual(len(p.bo.buoi), len(moi))        # đóng mở lại vẫn còn
        self.assertEqual({b.trang_thai for b in p.bo.buoi}, {"Dự kiến"})
        b = p.bo.buoi[0]
        with self.assertRaises(ValueError):               # chưa kết thúc
            p.sua_buoi(b, b.ngay, b.tu, b.den, 0, "GV A", [], "Đã học", luc=luc)
        for i in range(len(p.bo.buoi)):
            b = p.bo.buoi[i]
            p.sua_buoi(b, b.ngay, b.tu, b.den, 0, "GV A", [], "Đã học", luc=datetime(2026, 12, 21))
            p.luu_lich()
        p.luu_thong_tin({"phu_trach": "PT"}, {"44": (77, date(2026, 12, 22))}, {})
        self.assertEqual(p.bo.so_qd["44"], (77, date(2026, 12, 22)))
        ok, ds = p.kiem_tra(datetime(2026, 12, 22))
        self.assertTrue(ok, [str(x) for x in ds])
        muc, _ = p.xem_truoc("44")
        self.assertEqual(len(muc), 1)
        p.tao("44", os.path.join(self.tam, "kq"))
        chu = open(self.ls, encoding="utf-8").read()
        self.assertNotIn(TEN, chu)                        # lịch sử không lưu học viên
        self.assertEqual(len(P.doc_lich_su(self.ls)["bo"]), 1)
        P.bo_khoi_danh_sach(self.ls, 0)
        self.assertEqual(P.doc_lich_su(self.ls)["bo"], [])

    def test_ho_so_lay_giang_vien_tu_buoi_da_hoc(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        p.bo.lop[0].giang_vien = []
        p.xep(date(2026, 12, 7), date(2026, 12, 20), KHUNG, luc=datetime(2026, 12, 1, 8),
              giang_vien=[{"ten": "GV Tự Phân", "chuyen_mon": ["nv"]}])
        for b in p.bo.buoi:
            b.trang_thai = "Đã học"
        p.bo.so_qd["44"] = (99, date(2026, 12, 22))
        thay = []
        goc_tao, P.tao_ho_so = P.tao_ho_so, lambda g, bo, *a: thay.append(bo.lop[0].giang_vien[:]) or {"muc": [], "da_ghi": []}
        try:
            p.kiem_tra = lambda luc=None: (True, [])
            p.tao("44", None)
        finally:
            P.tao_ho_so = goc_tao
        self.assertEqual((thay, p.bo.lop[0].giang_vien), ([["GV Tự Phân"]], []))

    def test_luu_ngay_va_giang_vien(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        p.luu_thong_tin({}, {}, {"N1": ("14,15/12/2026", date(2026, 12, 22), ["GV B", "GV C"], None, None)})
        l = p.bo.lop[0]
        self.assertEqual((l.ngay, l.ngay_ky, l.giang_vien),
                         ([date(2026, 12, 14), date(2026, 12, 15)], date(2026, 12, 22), ["GV B", "GV C"]))

    def test_khong_xep_lop_da_hoc(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        p.luu_thong_tin({}, {}, {"N1": ("14,15/12/2026", None, ["GV A"], None, None)})
        moi, chua = p.xep(date(2026, 12, 28), date(2027, 1, 20), KHUNG, luc=datetime(2026, 12, 24))
        self.assertEqual((moi, chua), ([], []))

    def test_xep_lai_chi_doi_buoi_chua_hoc(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        p.xep(date(2026, 12, 7), date(2026, 12, 20), KHUNG, luc=datetime(2026, 12, 1, 8))
        p.luu_lich()
        da_qua = [(b.ngay, b.tu) for b in p.bo.buoi if b.ngay <= date(2026, 12, 7)]
        luc = datetime(2026, 12, 7, 23)
        moi, chua = p.xep(date(2026, 12, 1), date(2027, 1, 20), KHUNG, luc=luc, xep_lai=True)
        con = [b for b in p.bo.buoi if b.trang_thai != "Hủy"]
        self.assertEqual([(b.ngay, b.tu) for b in con if b.ngay <= luc.date()], da_qua)
        self.assertTrue(moi and all(datetime.combine(b.ngay, b.tu) > luc for b in moi))
        self.assertEqual((sum(b.so_gio for b in con if b.ngay > luc.date()), chua), (sum(b.so_gio for b in moi), []))
        p.luu_lich()
        self.assertEqual(len([b for b in p.bo.buoi if b.trang_thai != "Hủy"]), len(con))

    def _dong(self, *o):
        return [P.doc_dong_da_hoc(i, *d) for i, d in enumerate(o, 1)]

    def test_nhap_buoi_da_hoc(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        luc = datetime(2026, 12, 25, 9)
        kq = p.nhap_da_hoc(self._dong(("14,15/12/2026", "07:30-11:30, 13:00-17:00", "n1", "GV A")), luc)
        self.assertEqual([(b.ngay.day, b.tu.hour, b.trang_thai) for b in p.bo.buoi],
                         [(14, 7, "Đã học"), (14, 13, "Đã học"), (15, 7, "Đã học"), (15, 13, "Đã học")])
        self.assertEqual((len(kq), p.thieu(luc), p.sua_lich), (1, [], False))

    def test_nhap_thieu_gio_khong_tu_them_ngay(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        luc = datetime(2026, 12, 25, 9)
        kq = p.nhap_da_hoc(self._dong(("21/12/2026", "07:30-11:30, 13:00-17:00", "N1", "GV A")), luc)
        self.assertEqual({b.ngay for b in p.bo.buoi}, {date(2026, 12, 21)})
        self.assertIn("nhiều nhất 8 giờ", kq[-1])
        self.assertFalse(p.kiem_tra(luc)[0])
        moi, chua = p.xep(date(2026, 12, 1), date(2027, 1, 20), KHUNG, luc=luc)
        self.assertEqual((sum(b.so_gio for b in moi), chua), (8, []))
        self.assertTrue(all(datetime.combine(b.ngay, b.tu) > luc for b in moi))

    def test_nhap_da_hoc_loi_thi_khong_ghi(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        luc = datetime(2026, 12, 25, 9)
        dung = ("21/12/2026", "07:30-11:30", "N1", "GV A")
        for sai in ([dung, ("21/12/2026", "10:00-12:00", "N1", "GV B")],       # học viên trùng giờ
                    [("25/12/2026", "07:30-11:30", "N1", "GV A")],              # chưa kết thúc
                    [("21/12/2026", "07:30-11:30", "N9", "GV A")],              # mã lớp sai
                    [dung + ("7",)]):                                           # STT vắng sai
            with self.assertRaises(ValueError):
                p.nhap_da_hoc(self._dong(*sai), luc)
            self.assertEqual((p.bo.buoi, p.sua_lich), ([], False))
        goc_ghi, P.ghi_nhieu_file = P.ghi_nhieu_file, lambda *a: (_ for _ in ()).throw(OSError("đang mở"))
        try:
            with self.assertRaises(OSError):
                p.nhap_da_hoc(self._dong(dung), luc)
        finally:
            P.ghi_nhieu_file = goc_ghi
        self.assertEqual((p.bo.buoi, p.sua_lich), ([], False))
        for o in (("", "07:30-11:30"), ("21/12/2026", ""), ("21/12/2026", "11:30-07:30")):
            with self.assertRaises(ValueError):
                self._dong(o + ("N1", "GV A"))

    def test_doi_lop_cua_buoi(self):
        p = P.Phien(self.goc, self.tep, CFG, self.ls)
        b = p.them_buoi(["N1"], date(2026, 12, 21), time(7, 30), time(11, 30), "GV A")
        with self.assertRaises(ValueError):
            p.sua_buoi(b, b.ngay, b.tu, b.den, 0, "GV A", [], "Dự kiến", lop=["N9"])
        self.assertEqual(b.lop, ["N1"])

    def test_tu_danh_sach_khach(self):
        wb = khach(["Hàn"])
        wb["THÔNG TIN"]["B4"] = "CÔNG TY TNHH GIẢ"
        ws = wb["Nhóm 1"]
        for c, v in enumerate([1, TEN, "Nam", "1990", "Quản lý", "007", "001234567890"], 1):
            ws.cell(5, c, v)
        nguon, dich = os.path.join(self.tam, "ds.xlsx"), os.path.join(self.tam, "nb.xlsx")
        wb.save(nguon)
        P.tao_file_noi_bo(nguon, dich)
        p = P.Phien(self.goc, dich, CFG, self.ls)
        h = p.bo.hoc_vien[0]
        self.assertEqual((h.ho_ten, h.ngay_sinh, h.msnv, h.cccd, h.lop), (TEN, 1990, "007", "001234567890", ["N1-01"]))
        self.assertIn("001234567890", str([[c.value for c in r] for r in openpyxl.load_workbook(dich)["HỌC VIÊN"]]))


if __name__ == "__main__":
    unittest.main()


class GhepVaPhanCong(unittest.TestCase):
    def bo(self):
        from sst.co_ban import BoDuLieu, LopHoc, HocVien
        bo = BoDuLieu()
        bo.cong_ty, bo.gio_chung = "CTY GIẢ", 8
        bo.lop = [LopHoc("N1", "44", 1, "", []), LopHoc("N3-01", "44", 3, "KTAT hàn cắt", []),
                  LopHoc("N3-02", "44", 3, "KTAT xe nâng", [])]
        bo.hoc_vien = [HocVien(i + 1, ho_ten=f"HV {i}", lop=l)
                       for i, l in enumerate((["N1"], ["N3-01"], ["N3-02"]))]
        return bo

    def test_ghep_phap_luat_va_chuyen_mon(self):
        from sst.xep_lich import xep_lich
        from sst.giang_vien import danh_sach
        from sst.tinh_gio import kiem_tra_buoi
        bo, gv = self.bo(), danh_sach(CFG)
        chon = [g for g in gv if g["khu_vuc"] in ("nam", "tay")]
        ban = {chon[0]["ten"]: [date(2027, 1, 4)]}
        luc = datetime(2027, 1, 1)
        moi, chua = xep_lich(bo, CFG, luc, date(2027, 1, 4), date(2027, 1, 30), KHUNG, ghep_phap_luat=True,
                             giang_vien=chon, ngay_ban=ban, so_phong=1)
        self.assertEqual(chua, [])
        dau = sorted(moi, key=lambda b: (b.ngay, b.tu))[:2]
        self.assertEqual([sorted(b.lop) for b in dau], [["N1", "N3-01", "N3-02"]] * 2)
        mon = {g["ten"]: g["chuyen_mon"] for g in gv}
        self.assertTrue(all("pl" in mon[b.giang_vien] for b in dau))
        self.assertTrue(all("n3tn" in mon[b.giang_vien] for b in moi if b.lop == ["N3-02"]))
        self.assertFalse([b for b in moi if b.giang_vien == chon[0]["ten"] and b.ngay == date(2027, 1, 4)])
        self.assertEqual(len({(b.ngay, b.tu) for b in moi}), len(moi))        # một phòng
        bo.buoi = moi
        self.assertFalse([x for x in kiem_tra_buoi(bo, CFG, luc) if x.muc == "loi"])

    def test_nguoi_hoc_hai_nhom_khong_ghep_chung(self):
        from sst.xep_lich import xep_lich
        from sst.giang_vien import danh_sach
        bo = self.bo()
        bo.hoc_vien[0].lop = ["N1", "N3-01"]
        moi, _ = xep_lich(bo, CFG, datetime(2027, 1, 1), date(2027, 1, 4), date(2027, 2, 27), KHUNG,
                          ghep_phap_luat=True, giang_vien=danh_sach(CFG))
        self.assertFalse([b for b in moi if {"N1", "N3-01"} <= set(b.lop)])

    def test_mot_lop_moi_ngay(self):
        from sst.xep_lich import xep_lich
        from sst.giang_vien import danh_sach
        bo = self.bo()
        bo.hoc_vien[0].lop = ["N1", "N3-01"]
        for tuy in (False, True):
            moi, chua = xep_lich(bo, CFG, datetime(2027, 1, 1), date(2027, 1, 4), date(2027, 2, 27), KHUNG,
                                 giang_vien=danh_sach(CFG), mot_lop_ngay=tuy)
            self.assertEqual(chua, [])
            if tuy:
                ngay = lambda m: {b.ngay for b in moi if m in b.lop}
                self.assertFalse(ngay("N1") & ngay("N3-01"))

    def test_nhap_nhieu_lop_phan_chung_nhom3_tinh_mot_lan(self):
        p = P.Phien.__new__(P.Phien)
        p.bo, p.cfg, p.sua_lich = self.bo(), CFG, False
        p.lich_khac, p.luu_lich = lambda: [], lambda: None
        gio, luc = "07:30-11:30, 13:00-17:00", datetime(2026, 12, 25)
        p.bo.lop[2].giang_vien = ["GV A"]
        kq = p.nhap_da_hoc([P.doc_dong_da_hoc(1, "14/12/2026", gio, "N3-01, N3-02", "GV A"),
                       P.doc_dong_da_hoc(2, "15-16/12/2026", gio, "N3-01", "GV A"),
                       P.doc_dong_da_hoc(3, "15-16/12/2026", gio, "N3-02", "GV B")], luc)
        self.assertEqual({lp.ma for _, lp, _, _ in p.thieu(luc)} & {"N3-01", "N3-02"}, set())
        self.assertEqual({b.ngay.day for b in p.bo.buoi}, {14, 15, 16})
        self.assertTrue([x for x in kq if "N3-02" in x and "GV A, GV B" in x])
        with self.assertRaises(ValueError):          # GV B đang dạy N3-02 cùng giờ
            p.nhap_da_hoc([P.doc_dong_da_hoc(1, "16/12/2026", gio, "N1", "GV B")], luc)

    def test_canh_bao_trung_ngay_lop_chi_ghi_ngay(self):
        from sst.tinh_gio import kiem_tra_trung_ngay
        bo = self.bo()
        bo.hoc_vien[0].lop = ["N1", "N3-01"]
        d = [date(2026, 12, 14), date(2026, 12, 15)]
        for l in bo.lop[:2]:
            l.ngay, l.giang_vien = list(d), ["GV A"]
        tb = [x.thong_bao for x in kiem_tra_trung_ngay(bo, CFG)]
        self.assertEqual(len(tb), 2, tb)
        self.assertIn("Tổng cần 40 giờ", tb[0])
        self.assertIn("GV A", tb[1])
        bo.lop[1].ngay = [date(2026, 12, 16)]
        self.assertEqual(kiem_tra_trung_ngay(bo, CFG), [])
