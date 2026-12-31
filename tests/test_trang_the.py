import os, re, shutil, sys, tempfile, unittest
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
from datetime import date, timedelta
from test_ghi import du_lieu, CFG, MAU
from sst.co_ban import HocVien, LopHoc
from sst.tao_ho_so import tao_ho_so
from sst.trang_the import so_dong
from sst.xlsx_va import So, q

BA_TRANG = ["IN 1 dòng", "IN 2 dòng", "IN 3 dòng"]
BA_MSNV = [f"{t} MSNV" for t in BA_TRANG]


def _khong_msnv():
    bo = du_lieu()
    for h in bo.hoc_vien:
        h.msnv = ""
    return bo


@unittest.skipUnless(os.path.isdir(os.path.join(MAU, "HO SO HUAN LUYEN")), "không có thư mục mau")
class TrangThe(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        nam = os.path.join(self.tam, "HỒ SƠ NĂM 2026")
        shutil.copytree(MAU, nam)
        self.goc = os.path.join(nam, "HO SO HUAN LUYEN")
        self.kq = os.path.join(self.tam, "kq")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def tao(self, bo):
        kq = tao_ho_so(self.goc, bo, "44", CFG, self.kq)
        p = next(x for x in kq["da_ghi"] if "THE AT" in os.path.basename(x))
        return p, So(open(p, "rb").read()), min(m.so for m in kq["muc"] if m.loai == "the44"), kq

    def test_file_moi(self):
        bo = du_lieu()
        for h in bo.hoc_vien:
            h.msnv = "007"
        _, so, dau, kq = self.tao(bo)
        self.assertEqual([n for n in so.sheets if n.startswith("IN")], BA_TRANG + BA_MSNV)
        self.assertIn("MSNV", kq["canh_bao"][0] + " ".join(kq["canh_bao"]))
        self.assertFalse(any('"MSNV: "' in (so.sheet(t)._o(7)["B"].findtext(q("f")) or "") for t in BA_TRANG))
        self.assertEqual(len(os.listdir(self.kq)), 1)                          # chỉ xuất sổ theo dõi
        self.assertEqual(so.sheet("Bìa (ccty) (2)").gia_tri(7, "F"), dau)
        self.assertEqual(so.sheet("Thong tin cap the").gia_tri(16, "P"), "007")
        for n, ten in [*enumerate(BA_MSNV, 1)]:    # có hàng MSNV; hàng nội dung đủ cao; ba hàng thẻ khớp bìa; vừa một trang
            sh = so.sheet(ten)
            ct = lambda r, c: sh._o(r)[c].findtext(q("f"))
            self.assertIn('"MSNV: "', ct(7, "B"))
            self.assertEqual([ct(r, "F") for r in (6, 8, 9, 26, 46)], ["'Bìa (ccty) (2)'!F7", "F6+1", "F8+1", "F9+1", "F29+1"])
            self.assertTrue(all(f.count("VLOOKUP(") == f.count(",FALSE)") for r in range(6, 20) for c in "BCD"
                                if c in sh._o(r) and (f := ct(r, c))))
            cao = lambda a, b: sum(float(sh.hang[r].get("ht")) for r in range(a, b))
            self.assertGreaterEqual(cao(11, 12), 12.75 * n)
            self.assertAlmostEqual(cao(6, 26), 280.5, delta=0.2)
            self.assertAlmostEqual(cao(26, 46), 279, delta=0.2)
            self.assertLess(cao(1, 60), 809)

    def test_cong_viec_sat_da_hoan_thanh(self):
        """Không có MSNV: hàng trống nằm trên họ tên; trang in kiểu cũ được sửa lại."""
        from sst.trang_the import can_trang_in, dung_trang_in
        _, so, dau, _ = self.tao(_khong_msnv())
        ct = lambda r: so.sheet("IN 1 dòng")._o(r)["B"].findtext(q("f"))
        self.assertIn("Công Việc", ct(9))
        self.assertNotIn('""', ct(9).split(",")[-1])
        self.assertFalse(can_trang_in(so, dau))
        sh = so.sheet("IN 1 dòng")
        sh.ghi(6, "B", None, sh.kieu(6, "B"), '"Họ và Tên : "&F6')          # giả lập trang cũ
        self.assertTrue(can_trang_in(so, dau))
        dung_trang_in(so, dau, False)
        self.assertEqual(ct(6), '""')
        self.assertIn("Họ và Tên", ct(7))
        self.assertNotIn("IN 1 dòng MSNV", so.sheets)                        # không có MSNV thì không tạo
        self.assertFalse(can_trang_in(so, dau))

    def test_them_trang_msnv_sau(self):
        """File thẻ đã có ba trang thường, đợt sau mới có MSNV: thêm ba trang MSNV, không đè sheet nào."""
        _, so, _, _ = self.tao(_khong_msnv())
        truoc = list(so.sheets)
        self.assertNotIn("IN 1 dòng MSNV", truoc)
        bo = du_lieu()
        for l in bo.lop:
            l.ngay = [d + timedelta(7) for d in l.ngay]
        for h in bo.hoc_vien:
            h.msnv = "007"
        bo.so_qd = {k: (n + 50, d + timedelta(7)) for k, (n, d) in bo.so_qd.items()}
        p, so, _, _ = self.tao(bo)
        self.assertEqual(sorted(so.sheets), sorted(truoc + BA_MSNV))
        self.assertEqual(len(set(so.sheets.values())), len(so.sheets))
        self.assertIn('"MSNV: "', so.sheet("IN 2 dòng MSNV")._o(7)["B"].findtext(q("f")))

    def test_file_da_co(self):
        bo = du_lieu()
        d = os.path.join(self.goc, "THE AT 2026")
        mau = next(f for f in os.listdir(d) if f.startswith("0 THE AT"))
        shutil.copy(os.path.join(d, mau), os.path.join(d, f"THE AT {bo.cong_ty}.xlsx"))      # file cũ, chưa có trang mới
        p, so, dau, _ = self.tao(bo)
        ten = [n for n in so.sheets if n.startswith("IN")]
        self.assertEqual(ten[:3], BA_TRANG)
        self.assertIn("IN  2 dongMSNV", ten)                                   # trang in cũ còn nguyên
        self.assertEqual(so.sheet("Bìa (ccty) (2)").gia_tri(7, "F"), dau)
        so.xoa_sheet("IN 1 dòng")                # học viên đã có đủ trong file: vẫn thêm trang in còn thiếu
        so.xoa_sheet("IN 2 dòng")
        so.xoa_sheet("IN 3 dòng")
        with open(p, "wb") as f:
            f.write(so.luu())
        bo.so_qd["44"] = (77, bo.so_qd["44"][1])
        _, lai, _, kq = self.tao(bo)
        self.assertIn("IN 2 dòng", lai.sheets)
        self.assertTrue(all(m.da_co for m in kq["muc"] if m.loai == "the44"))
        so.xoa_sheet("Bìa (ccty) (2)")
        from sst.trang_the import dung_trang_in
        self.assertIn("khác mẫu", dung_trang_in(so, 1, False))

    def test_hang_ngan_cach(self):
        """Đen ngăn đợt mới với dữ liệu cũ; xám ngăn các nội dung thẻ nhóm 3, kể cả khi lớp xếp xen kẽ."""
        def bang(so):
            sh, st = so.sheet("Thong tin cap the"), so.cay("xl/styles.xml")
            def nen(r, c):
                xf = st.find(q("cellXfs"))[int(sh.kieu(r, c) or 0)]
                mau = st.find(q("fills"))[int(xf.get("fillId"))].find(f".//{q('fgColor')}")
                return {"FF000000": "ĐEN", "FFBFBFBF": "XÁM"}.get(mau.get("rgb") if mau is not None else None)
            kq = []
            for r in range(16, sh.dong_cuoi("B", 16) + 1):
                if sh.gia_tri(r, "B"):
                    self.assertIsNone(nen(r, "B"))
                    kq.append((sh.gia_tri(r, "A"), sh.gia_tri(r, "E").split(" - ")[1]))
                else:
                    self.assertEqual(len({nen(r, c) for c in "ABEOP"}), 1)
                    kq.append(nen(r, "B"))
            return kq

        def dot(tre):
            bo = du_lieu()
            bo.lop.append(LopHoc("N3-03", "44", 3, bo.lop[1].noi_dung, [date(2026, 12, 9)], giang_vien=["GV A"]))
            bo.hoc_vien.append(HocVien(3, "Người Thử Ba", 1991, "Nam", chuc_vu="Thợ", don_vi=bo.cong_ty, lop=["N3-03"]))
            for l in bo.lop:
                l.ngay = [d + timedelta(tre) for d in l.ngay]
            bo.so_qd = {k: (n + tre, d + timedelta(tre)) for k, (n, d) in bo.so_qd.items()}
            return bo
        a, b = "KTAT làm việc trên cao", "KTAT hàn, cắt kim loại"
        dau = [(1, a), (2, a), (3, a), "XÁM", (4, b)]
        self.assertEqual(bang(self.tao(dot(0))[1]), dau)
        self.assertEqual(bang(self.tao(dot(7))[1]), dau + ["ĐEN", (5, a), (6, a), (7, a), "XÁM", (8, b)])

    def test_hoc_lai_dot_sau(self):
        """Cùng người học đợt sau (khác ngày học): thêm dòng, số mới; dòng đợt trước giữ nguyên."""
        for nd in ("44", "25", "62", "SCC"):
            bo = du_lieu()
            lan1 = tao_ho_so(self.goc, bo, nd, CFG, self.kq)
            so1 = {(m.loai, m.lop.ma, m.hv.ho_ten): m.so for m in lan1["muc"]}
            sau = du_lieu()
            for l in sau.lop:
                l.ngay = [d + timedelta(7) for d in l.ngay]
                l.ngay_ky = l.ngay_ky and l.ngay_ky + timedelta(7)
            for b in sau.buoi:
                b.ngay += timedelta(7)
            sau.so_qd = {k: (n + 50, d + timedelta(7)) for k, (n, d) in sau.so_qd.items()}
            lan2 = tao_ho_so(self.goc, sau, nd, CFG, self.kq)
            for m in lan2["muc"]:
                self.assertFalse(m.da_co, nd)
                self.assertGreater(m.so, so1[m.loai, m.lop.ma, m.hv.ho_ten], nd)
            lap = tao_ho_so(self.goc, sau, nd, CFG, os.path.join(self.tam, "kq2"))      # chạy lại đúng đợt đó: không ghi trùng
            self.assertTrue(all(m.da_co for m in lap["muc"]), nd)


def test_so_dong():                                                            # khớp bản in thật từ Excel
    dai = "Nhóm 3 - KTAT vận hành thiết bị nâng, làm việc trên cao"
    assert [so_dong(x) for x in ("Nhóm 3 - KTAT VH máy", dai, dai + ", hàn cắt kim loại và làm việc trong không gian "
                                 "hạn chế")] == [1, 2, 3]
