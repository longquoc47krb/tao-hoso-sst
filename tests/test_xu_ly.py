import os, sys, tempfile, unittest
from datetime import date, datetime, time
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import openpyxl
from sst.co_ban import (BoDuLieu, HocVien, LopHoc, BuoiHoc, doc_cccd, doc_cac_ngay, tai_cau_hinh)
from sst.tinh_gio import hoc_vien_chung, ngay_quyet_dinh, gio_can, thieu_gio, kiem_tra_buoi, co_the_tao_ho_so
from sst.kiem_tra import kiem_tra_du_lieu
from sst.xep_lich import xep_lich
from sst.cap_so import so_ke_tiep, so_quyet_dinh, gan_so, dang_ghi
from sst.doc_file import doc_file
from sst import lich_su

CFG = tai_cau_hinh()
NAY = datetime(2026, 12, 24, 6, 0)


def lop(ma, nd="44", nhom=3, gv=("GV A",), **kw):
    return LopHoc(ma, nd, nhom, kw.pop("noi_dung", "x" if nhom == 3 else ""), giang_vien=list(gv), **kw)


def nguoi(stt, *ma, **kw):
    return HocVien(stt, kw.pop("ten", f"Người {stt}"), date(1990, 1, stt), "Nam", chuc_vu="CN", lop=list(ma), **kw)


def buoi(ngay, ma, gio=8, gv="GV A", tt="Đã học", tu=8, **kw):
    return BuoiHoc(date(2026, 12, ngay), time(tu), time(tu + gio), lop=list(ma), giang_vien=gv, trang_thai=tt, **kw)


def bo(lops, hvs, buois=(), **kw):
    kw.setdefault("phu_trach", "Phụ trách mẫu")
    return BoDuLieu(cong_ty=kw.pop("cong_ty", "CTY A"), lop=list(lops), hoc_vien=list(hvs), buoi=list(buois), **kw)


def loi(ds):
    return [str(x) for x in ds if x.muc == "loi"]


class HocVienChung(unittest.TestCase):
    def test_nguoi_o_nhieu_lop(self):
        sinh = date(1990, 1, 2)
        bo = BoDuLieu(lop=[LopHoc(m) for m in ("N1", "N3-01", "SCC-01")],
                      hoc_vien=[HocVien(1, "Người Thử A", sinh, lop=["SCC-01", "N1"]),
                                HocVien(2, "người thử a", 1990, lop=["N3-01"]),           # hai dòng, cùng tên và năm sinh
                                HocVien(3, "Người Thử A", date(1991, 1, 2), lop=["N3-01"])])
        self.assertEqual(hoc_vien_chung(bo), {("N1", "N3-01"): ["Người Thử A"], ("N1", "SCC-01"): ["Người Thử A"],
                                              ("N3-01", "SCC-01"): ["Người Thử A"]})


class NgayQuyetDinh(unittest.TestCase):
    def test_hom_sau_ngay_hoc_cuoi(self):
        cfg = {"ngay_le_co_dinh": ["01/01", "30/04", "01/05", "02/09"], "ngay_le_them": {"2027": ["03/05/2027"]}}
        for hoc, qd in (([date(2026, 12, 16), date(2026, 12, 14)], date(2026, 12, 17)),
                        ([date(2026, 12, 19)], date(2026, 12, 21)),          # Thứ bảy: bỏ Chủ nhật
                        ([date(2026, 12, 31)], date(2027, 1, 2)),            # bỏ Tết dương lịch
                        ([date(2027, 4, 29)], date(2027, 5, 4))):            # 30/4, 1/5, CN, nghỉ bù
            self.assertEqual(ngay_quyet_dinh(hoc, cfg), qd)


class Ngay(unittest.TestCase):
    def test_cac_dang(self):
        d = lambda *a: [date(2026, *x) for x in a]
        self.assertEqual(doc_cac_ngay("14,15,17/12/2026"), d((12, 14), (12, 15), (12, 17)))
        self.assertEqual(doc_cac_ngay("30/11,01/12/2026"), d((11, 30), (12, 1)))
        self.assertEqual(doc_cac_ngay("14-16/12/2026"), d((12, 14), (12, 15), (12, 16)))
        self.assertEqual(doc_cac_ngay("29, 30/11 và 02/12/2026"), d((11, 29), (11, 30), (12, 2)))
        self.assertEqual(doc_cac_ngay("31/12,02/01/2027"), [date(2026, 12, 31), date(2027, 1, 2)])
        self.assertIsNone(doc_cac_ngay("32/12/2026"))
        self.assertIsNone(doc_cac_ngay("tuần sau"))

    def test_cccd_giu_day_du(self):
        self.assertEqual(doc_cccd("079 090 001234"), "079090001234")
        self.assertEqual(doc_cccd("0012.345.678"), "0012345678")
        self.assertEqual(doc_cccd(79090001234), "079090001234")    # ô dạng số mất số 0 đầu
        self.assertEqual(doc_cccd(1234567890.0), "001234567890")
        self.assertEqual(doc_cccd("B1234567"), "B1234567")
        self.assertEqual(doc_cccd(None), "")


class Gio(unittest.TestCase):
    def _ba_noi_dung(self, rieng):
        ls = [lop(f"N3-0{i}") for i in (1, 2, 3)]
        bs = [buoi(1, ["N3-01", "N3-02", "N3-03"])]
        ngay = 2
        for i in (1, 2, 3):
            for g in rieng:
                bs.append(buoi(ngay, [f"N3-0{i}"], g)); ngay += 1
        return bo(ls, [nguoi(1, "N3-01", "N3-02", "N3-03")], bs)

    def test_chung_8_rieng_16(self):
        self.assertEqual(thieu_gio(self._ba_noi_dung((8, 8)), CFG, NAY), [])
        t = thieu_gio(self._ba_noi_dung((8, 7)), CFG, NAY)
        self.assertEqual([x[3] - x[2] for x in t], [1, 1, 1])

    def test_chung_vuot_muc_khong_tinh(self):
        b = bo([lop("N3-01"), lop("N3-02")], [nguoi(1, "N3-01", "N3-02")],
               [buoi(1, ["N3-01", "N3-02"]), buoi(2, ["N3-01", "N3-02"]), buoi(3, ["N3-01"]), buoi(4, ["N3-02"])])
        self.assertEqual([x[2] for x in thieu_gio(b, CFG, NAY)], [16, 16])

    def test_bang_gio(self):
        can = lambda *a, **k: gio_can(lop(*a, **k), CFG)
        self.assertEqual(can("HC1", "25", 1), 8)
        self.assertEqual(can("HC1", "25", 1, loai="Định kỳ"), 4)
        self.assertEqual(can("HC1", "25", 1, loai="Huấn luyện lại"), 8)
        self.assertEqual(can("DIEN-01", "62", 0), 24)
        self.assertEqual(can("DIEN-01", "62", 0, loai="Định kỳ"), 8)
        self.assertEqual(can("SCC-01", "SCC", 0, doi_tuong_scc="Người lao động"), 4)
        self.assertEqual(can("SCC-01", "SCC", 0, doi_tuong_scc="Lực lượng sơ cứu", loai="Huấn luyện lại"), 8)
        self.assertEqual(can("N2", nhom=2, loai="Định kỳ"), 24)

    def test_nguoi_vang(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6"), nguoi(2, "N6")], [buoi(1, ["N6"], 4, vang={2})])
        self.assertEqual([x[0].stt for x in thieu_gio(b, CFG, NAY)], [2])

    def test_phut_nghi(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(1, ["N6"], 4, nghi=15)])
        self.assertEqual(len(thieu_gio(b, CFG, NAY)), 1)


class Trung(unittest.TestCase):
    def test_trung_hoc_vien_va_gv(self):
        b = bo([lop("N1", nhom=1), lop("N2", nhom=2, gv=("GV B",))], [nguoi(1, "N1", "N2")],
               [buoi(1, ["N1"]), buoi(1, ["N2"], gv="GV B")])
        ds = kiem_tra_buoi(b, CFG, NAY)
        self.assertEqual(loi(ds), [])                                       # chỉ nhắc, không chặn
        self.assertTrue(any("Người 1 trùng giờ" in str(x) for x in ds))
        b = bo([lop("N1", nhom=1)], [nguoi(1, "N1")], [buoi(1, ["N1"]), buoi(1, ["N1"], gv="GV B")])
        self.assertTrue(any("Lớp N1 có hai buổi trùng giờ" in s for s in loi(kiem_tra_buoi(b, CFG, NAY))))
        b = bo([lop("N1", nhom=1), lop("N2", nhom=2)], [nguoi(1, "N1"), nguoi(2, "N2")],
               [buoi(1, ["N1"]), buoi(1, ["N2"])])
        self.assertTrue(any("Giảng viên" in s for s in loi(kiem_tra_buoi(b, CFG, NAY))))

    def test_hai_cong_ty_hoc_chung(self):
        khac = [dict(cong_ty="CTY B", giang_vien="gv a", ngay=date(2026, 12, 1), tu=time(8), den=time(16))]
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(1, ["N6"], 4)])
        self.assertTrue(loi(kiem_tra_buoi(b, CFG, NAY, khac)))
        b.buoi[0].hoc_chung = "CTY B"
        self.assertEqual(loi(kiem_tra_buoi(b, CFG, NAY, khac)), [])

    def test_mot_buoi_khong_tinh_hai_nhom(self):
        b = bo([lop("N1", nhom=1), lop("N2", nhom=2)], [nguoi(1, "N1", "N2")], [buoi(1, ["N1", "N2"])])
        self.assertTrue(loi(kiem_tra_buoi(b, CFG, NAY)))

    def test_buoi_chua_ket_thuc(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(25, ["N6"], 4)])
        duoc, ds = co_the_tao_ho_so(b, CFG, NAY)
        self.assertFalse(duoc)
        self.assertTrue(any("chưa kết thúc" in s for s in loi(ds)))

    def test_chi_du_kien_thi_khoa(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(28, ["N6"], 4, tt="Dự kiến")])
        self.assertFalse(co_the_tao_ho_so(b, CFG, NAY)[0])

    def test_thieu_phu_trach_thi_khoa(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(1, ["N6"], 4)], phu_trach="")
        duoc, ds = co_the_tao_ho_so(b, CFG, NAY)
        self.assertFalse(duoc)
        self.assertEqual(loi(ds), ["Chưa nhập người phụ trách."])

    def test_du_gio_thi_mo(self):
        b = bo([lop("N6", nhom=6)], [nguoi(1, "N6")], [buoi(1, ["N6"], 4)])
        self.assertTrue(co_the_tao_ho_so(b, CFG, NAY)[0])


class XepLich(unittest.TestCase):
    def test_bu_16_gio_tu_hom_nay(self):
        b = bo([lop("N3-01")], [nguoi(1, "N3-01")], [buoi(1, ["N3-01"])])
        moi, chua = xep_lich(b, CFG, NAY, date(2026, 12, 1), date(2027, 1, 10))
        self.assertEqual(chua, [])
        self.assertEqual(sum(x.so_gio for x in moi), 16)
        self.assertTrue(all(x.ngay >= NAY.date() and x.trang_thai == "Dự kiến" and x.ngay.weekday() != 6 for x in moi))
        self.assertEqual(len(b.buoi), 1)

    def test_phan_chung_truoc(self):
        b = bo([lop("N3-01"), lop("N3-02")], [nguoi(1, "N3-01", "N3-02")])
        moi, chua = xep_lich(b, CFG, NAY, date(2026, 12, 28), date(2027, 1, 30))
        self.assertEqual(chua, [])
        self.assertEqual(sum(x.so_gio for x in moi), 8 + 16 + 16)
        self.assertEqual(set(moi[0].lop), {"N3-01", "N3-02"})
        b.buoi = moi
        self.assertEqual(loi(kiem_tra_buoi(b, CFG, NAY)), [])
        self.assertEqual(thieu_gio(b, CFG, datetime(2027, 3, 1), tinh_du_kien=False) != [], True)

    def test_ne_gv_da_giu_cho(self):
        khac = [dict(cong_ty="CTY B", giang_vien="GV A", ngay=date(2026, 12, 28), tu=time(7, 30), den=time(17))]
        b = bo([lop("HC1", "25", 1)], [nguoi(1, "HC1")])
        moi, _ = xep_lich(b, CFG, NAY, date(2026, 12, 28), date(2026, 12, 30), lich_khac=khac)
        self.assertEqual({x.ngay.day for x in moi}, {29})

    def test_khong_du_cho(self):
        b = bo([lop("N2", nhom=2)], [nguoi(1, "N2")])
        moi, chua = xep_lich(b, CFG, NAY, date(2026, 12, 28), date(2026, 12, 29))
        self.assertEqual(chua[0][:2], ("N2", 32))


class CapSo(unittest.TestCase):
    def test_so(self):
        self.assertEqual(so_ke_tiep([(99, 2026), (100, 2026)], 2026)[0], 101)
        self.assertEqual(so_ke_tiep([(100, 2026)], 2027)[0], 1)
        self.assertEqual(so_ke_tiep([], 2027)[0], 1)
        self.assertTrue(so_ke_tiep([(120, 2026), (100, 2026)], 2026)[1])
        self.assertEqual(so_quyet_dinh(2, date(2026, 12, 3)), "02-12/QĐ-CNKQHL")
        self.assertEqual(dang_ghi(5, "cn25", 2026, 3), "5/N3-NĐ25/2026")

    def test_tao_lai_dung_so_cu(self):
        kq, _ = gan_so(["a", "b"], {}, 101, {99, 100})
        self.assertEqual(kq, {"a": 101, "b": 102})
        self.assertEqual(gan_so(["a", "b"], kq, 103, {99, 100, 101, 102})[0], kq)


class KiemTra(unittest.TestCase):
    def test_thieu_thong_tin(self):
        h = nguoi(1, "DIEN-01")
        b = bo([lop("DIEN-01", "62", 0), lop("SCC-01", "SCC", 0)], [h])
        s = " ".join(loi(kiem_tra_du_lieu(b).loi))
        for can in ("bậc an toàn", "Đối tượng SCC", "SCC-01 chưa có học viên"):
            self.assertIn(can, s)

    def test_trung_nguoi(self):
        a, c = nguoi(1, "N1", ten="An"), nguoi(1, "N1", ten="an")
        b = bo([lop("N1", nhom=1)], [a, c])
        ds = kiem_tra_du_lieu(b).loi
        self.assertTrue(any("trùng" in str(x) and x.muc == "canhbao" for x in ds))      # nhắc, không chặn
        self.assertFalse(any("trùng" in s for s in loi(ds)))


class DocFile(unittest.TestCase):
    def test_lich_su_khong_luu_hoc_vien(self):
        p = os.path.join(tempfile.mkdtemp(), "ls.json")
        lich_su.luu_lich(p, bo([], [nguoi(1, ten="Tên Riêng")], [buoi(1, ["N6"], 4)]))
        with open(p, encoding="utf-8") as f:
            self.assertNotIn("Tên Riêng", f.read())
        self.assertEqual(lich_su.lich_giang_vien(p)[0]["tu"], time(8))

    def test_noi_bo(self):
        wb = openpyxl.Workbook()
        ct = wb.active; ct.title = "CÔNG TY"
        ct["B4"], ct["B6"], ct["B7"] = "CTY VÍ DỤ", 1, datetime(2026, 12, 20)
        ct["B9"] = "Phụ trách mẫu"
        lh = wb.create_sheet("LỚP HỌC")
        lh.append([]); 
        for c, v in enumerate(["N6", 6, None, None, None, None, None, "GV A"], 1):
            lh.cell(6, c, v)
        hv = wb.create_sheet("HỌC VIÊN")
        for c, v in enumerate([None, "Người Giả", "Nam", "01/01/1990", "079090001234", None, "CN"], 1):
            hv.cell(6, c, v)
        hv.cell(6, 10, "N6")
        bh = wb.create_sheet("BUỔI HỌC")
        for c, v in enumerate(["01/12/2026", "08:00", "12:00", None, "N6", None, None, None, "GV A"], 1):
            bh.cell(6, c, v)
        p = os.path.join(tempfile.mkdtemp(), "nhập thử.xlsx"); wb.save(p)
        b = kiem_tra_du_lieu(doc_file(p, luc=NAY))
        self.assertEqual(b.hoc_vien[0].cccd, "079090001234")
        duoc, ds = co_the_tao_ho_so(b, CFG, NAY)
        self.assertTrue(duoc, loi(ds))

    def test_file_mau_tu_tao(self):
        sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "cong_cu"))
        from tao_mau import tao
        d = tempfile.mkdtemp(); tao(d)
        doc = lambda f: kiem_tra_du_lieu(doc_file(os.path.join(d, f), luc=NAY))
        b = doc("Du_lieu_gia_nhap_noi_bo.xlsx")
        self.assertEqual((len(b.lop), len(b.hoc_vien), sorted(b.so_qd)), (5, 6, ["25", "44", "62", "SCC"]))
        duoc, ds = co_the_tao_ho_so(b, CFG, NAY)
        self.assertTrue(duoc, loi(ds))
        for f in ("Mau_nhap_ho_so_huan_luyen_SST.xlsx", "Mau_danh_sach_hoc_vien_SST_co_MSNV.xlsx"):
            self.assertEqual(doc_file(os.path.join(d, f)).hoc_vien, [])

    def test_mau_nd44_cua_sst(self):
        d = os.path.join(os.path.dirname(__file__), "..", "file_nhap")
        b = kiem_tra_du_lieu(doc_file(os.path.join(d, "Du_lieu_gia_MAU_DS_ND44.xlsx"), luc=NAY))
        self.assertEqual(b.cong_ty, "CÔNG TY TNHH VÍ DỤ ABC")
        self.assertEqual((len(b.lop), len(b.hoc_vien)), (4, 3))
        self.assertEqual(b.hoc_vien[0].cccd[-4:], "1234")
        self.assertEqual(b.hoc_vien[1].ngay_sinh, 1989)
        self.assertTrue(any("Không đạt" in str(x) for x in b.loi))
        self.assertTrue(all("giảng viên" in s for s in loi(b.loi)), loi(b.loi))
        trong = doc_file(os.path.join(d, "MAU_DS_NĐ44.xls"))
        self.assertEqual((trong.hoc_vien, trong.cong_ty), ([], ""))


if __name__ == "__main__":
    unittest.main()
