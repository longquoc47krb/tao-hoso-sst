import io, os, re, shutil, sys, tempfile, unittest, zipfile, html
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
import openpyxl
from test_ghi import du_lieu, CFG, MAU
from sst.co_ban import LopHoc, HocVien, doc_cac_ngay
from sst.ghi_du_lieu import ngay_nhom3
from sst.quyet_dinh import dung_quyet_dinh, ten_sheet_the
from sst.tao_ho_so import tao_ho_so
from datetime import date

CTY_MAU = ["CÔNG NGHIỆP THÔNG", "NGUYÊN THÀNH HƯNG", "SHINING STAR", "UPGAIN", "PUKU", "DA LIỄU", "Thạnh Đông"]


def chu(p):
    with zipfile.ZipFile(p) as z:
        return "".join(html.unescape(z.read(n).decode("utf8", "ignore")) for n in z.namelist() if n.endswith((".xml", ".rels")))


def o(ws):
    return {c.value for r in ws.iter_rows() for c in r if c.value is not None}


@unittest.skipUnless(os.path.isdir(os.path.join(MAU, "HO SO HUAN LUYEN")), "không có thư mục mau")
class QuyetDinh(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.mkdtemp()
        nam = os.path.join(self.tam, "HỒ SƠ NĂM 2026")
        shutil.copytree(MAU, nam)
        self.goc = os.path.join(nam, "HO SO HUAN LUYEN")

    def tearDown(self):
        shutil.rmtree(self.tam)

    def tao(self, nd, bo=None, **kw):
        kq = tao_ho_so(self.goc, bo or du_lieu(), nd, CFG, os.path.join(self.tam, "kq"), **kw)
        p, ban_sao = kq["da_ghi"][-1], os.path.join(self.tam, "gia_tri.xlsx")
        self.assertEqual(os.path.dirname(p), os.path.join(self.tam, "kq"))
        the = next((x for x in kq["da_ghi"] if "THE AT" in os.path.basename(x)), None)
        with open(ban_sao, "wb") as f:
            f.write(dung_quyet_dinh(self.goc, bo or du_lieu(), nd, kq["muc"],
                                    dict(CFG, chon_can_cu_scc=kw.get("chon_can_cu_scc")), the, chi_gia_tri=True)[1])
        for f in (p, ban_sao):
            s = chu(f)
            for ten in CTY_MAU:
                self.assertNotIn(ten.lower(), s.lower(), f"còn dữ liệu mẫu trong {os.path.basename(f)}")
            self.assertNotRegex(s, r"file:///|My%20Drive|sheetDataSet")
            self.assertNotRegex(s, r"</rPr><t[^>]*(/>|></t>)", "đoạn chữ rỗng: Excel không mở được file")
        self.assertNotIn("externalLink", " ".join(zipfile.ZipFile(ban_sao).namelist()))
        wb = openpyxl.load_workbook(p)
        lk = [l.file_link.Target for l in wb._external_links]
        for t in lk:                                            # liên kết tương đối, trỏ đúng file trong bản sao
            from urllib.parse import unquote
            self.assertTrue(os.path.exists(os.path.normpath(os.path.join(os.path.dirname(p), unquote(t)))), t)
        for ws in wb:                                           # cột số để tra VLOOKUP phải ẩn, cột tên vẫn hiện
            khoa_ = {m for r in ws.iter_rows() for c in r if isinstance(c.value, str)
                     for m in re.findall(r"VLOOKUP\(([A-Z]+)\d", c.value)}
            for k in khoa_:
                self.assertTrue(ws.column_dimensions[k].hidden, f"{ws.title}: cột {k}")
                self.assertFalse(ws.column_dimensions[chr(ord(k) - 1)].hidden)
                self.assertFalse(ws.column_dimensions[chr(ord(k) + 1)].hidden)
        return p, wb, openpyxl.load_workbook(ban_sao)

    def test_44(self):
        bo = du_lieu()
        bo.lop.append(LopHoc("N4-01", "44", 4, ngay=[date(2026, 12, 9)], giang_vien=["GV A"]))
        bo.hoc_vien[1].lop.append("N4-01")
        p, wb, gt = self.tao("44", bo)
        self.assertEqual(os.path.basename(p), "QĐ-01- 12 CÔNG TY TNHH THỬ NGHIỆM XYZ.xlsx")
        self.assertEqual(wb.sheetnames, ["trang bia", "trang bia (2)", "Quyết Định", "So theo doi Cap Chung nhan (3)",
                                         "N3 - Làm việc trên cao", "N3 - Hàn, cắt kim loại", "So theo doi - Nhom 4 ",
                                         "GHI CHÚ"])
        cn = wb["So theo doi Cap Chung nhan (3)"]
        self.assertEqual((cn["C9"].value, cn["C10"].value), (101, 102))
        self.assertIn("VLOOKUP(C9,", cn["D9"].value)
        v = gt["So theo doi Cap Chung nhan (3)"]
        self.assertEqual([v["D9"].value, v["D10"].value, v["E10"].value, v["J9"].value],
                         ["Người Thử Một", "Người Thử Hai", "1988", "101/N1/2026"])
        self.assertIn("Số: 01-12/QĐ-CNKQHL", gt["Quyết Định"]["A2"].value)
        self.assertIn("học viên của CÔNG TY TNHH THỬ NGHIỆM XYZ đã", gt["Quyết Định"]["A7"].value)
        self.assertIn("Người Thử Hai", o(gt["N3 - Làm việc trên cao"]))
        self.assertNotIn("Người Thử Hai", o(gt["N3 - Hàn, cắt kim loại"]))

    def test_ngay_nhom_3(self):
        d = lambda *ng: [date(2026, 12, x) for x in ng]
        self.assertEqual(ngay_nhom3(d(23, 24, 26)), "23,24 và 26/12/2026")
        self.assertEqual(ngay_nhom3(d(23, 24)), "23,24/12/2026")
        self.assertEqual(ngay_nhom3(d(23, 24, 25)), "23-25/12/2026")
        self.assertEqual(ngay_nhom3([date(2026, 11, 28), date(2026, 11, 30), date(2026, 12, 2)]),
                         "28,30/11/2026 và 02/12/2026")
        self.assertEqual(doc_cac_ngay("23,24 và 26/12/2026"), d(23, 24, 26))

    def test_ten_sheet_the(self):
        self.assertEqual(ten_sheet_the("KTAT làm việc trên cao", []), "N3 - Làm việc trên cao")
        dai = "KTAT làm việc trong không gian hạn chế"
        ten = ten_sheet_the(dai, [])
        self.assertEqual(ten, "N3 - Làm việc trong không gian")
        self.assertEqual(ten_sheet_the(dai, [ten]), "N3 - Làm việc trong không (2)")
        self.assertEqual(ten_sheet_the("Hàn/cắt: [bồn]", []), "N3 - Hàn cắt bồn")

    def test_lop_tach_moi_lop_mot_sheet(self):
        for nd in ("44", "25", "62", "SCC"):
            bo = du_lieu()
            goc = next(l for l in bo.lop if l.nghi_dinh == nd and l.nhom != 3)
            moi = LopHoc(goc.ma + "-09", nd, goc.nhom, ngay=list(goc.ngay), giang_vien=list(goc.giang_vien),
                         loai=goc.loai, doi_tuong_scc=goc.doi_tuong_scc, tach=goc.ma)
            goc.tach = goc.ma
            bo.lop.append(moi)
            nguoi = [h for h in bo.hoc_vien if goc.ma in h.lop]
            self.assertGreaterEqual(len(nguoi), 1, nd)
            them = HocVien(len(bo.hoc_vien) + 1, "Người Thử Tách", nguoi[0].ngay_sinh, nguoi[0].gioi_tinh,
                           chuc_vu="CN", don_vi=bo.cong_ty, lop=[moi.ma], bac_dien=nguoi[0].bac_dien)
            bo.hoc_vien.append(them)
            _, wb, gt = self.tao(nd, bo)
            duoi = {goc.ma: f"Nhóm {goc.nhom}-1", moi.ma: f"Nhóm {goc.nhom}-2"} if nd == "44" else {}
            rieng = {ma: [n for n in gt.sheetnames if n == duoi.get(ma) or n.endswith(" " + ma)]
                     for ma in (goc.ma, moi.ma)}
            self.assertEqual([len(x) for x in rieng.values()], [1, 1], (nd, gt.sheetnames))
            self.assertIn("Người Thử Tách", o(gt[rieng[moi.ma][0]]))
            self.assertNotIn("Người Thử Tách", o(gt[rieng[goc.ma][0]]))
            if nd == "62":
                self.assertEqual(wb["Quyết Định"]["D8"].value.count("MAX("), 2)
            shutil.rmtree(self.tam)
            self.setUp()

    def test_25(self):
        _, wb, gt = self.tao("25")
        self.assertEqual([n for n in wb.sheetnames if n.startswith("Danh")], ["Danh Sach N1"])
        self.assertEqual(len(wb.sheetnames), 5)
        self.assertEqual(gt["Danh Sach N1"]["C12"].value, "Người Thử Một")
        self.assertIsNone(gt["Danh Sach N1"]["C13"].value)

    def test_62(self):
        _, wb, gt = self.tao("62")
        s = gt["So theo doi Cap The"]
        self.assertEqual([s["D8"].value, s["K8"].value, s["I8"].value], ["Người Thử Một", "3/5", "1/2026/HLATMN/TATĐ"])
        self.assertIn("của 1 học viên của CÔNG TY TNHH THỬ NGHIỆM XYZ", gt["Quyết Định"]["A8"].value)
        self.assertIn("10/12/2026", gt["Quyết Định"]["A8"].value)

    def test_scc(self):
        _, wb, gt = self.tao("SCC")
        self.assertEqual(len([n for n in wb.sheetnames if "SCC" in n]), 1)
        self.assertEqual(gt["So theo doi - SCC (2)"]["C8"].value, "Người Thử Một")
        self.assertEqual(gt["trang bia"]["A4"].value, "CÔNG TY TNHH THỬ NGHIỆM XYZ")

    def test_scc_can_cu(self):
        from sst.quyet_dinh import can_cu_scc, CanChonCanCu
        self.assertEqual(can_cu_scc([date(2027, 1, 14)], CFG)["ma"], "TT19")
        self.assertEqual(can_cu_scc([date(2027, 1, 15)], CFG)["ma"], "TT58")
        with self.assertRaises(CanChonCanCu):
            can_cu_scc([date(2027, 1, 14), date(2027, 1, 15)], CFG)
        self.assertEqual(can_cu_scc([date(2027, 1, 14), date(2027, 1, 15)], CFG, "TT19")["ma"], "TT19")
        _, _, gt = self.tao("SCC")
        a5 = gt["Quyết Định"]["A5"].value
        self.assertLess(a5.index("19/2016/TT-BYT"), a5.index("Căn cứ vào Giấy chứng nhận"))
        self.assertNotIn("58/2026", a5)

    def test_vung_in_toi_dong_cuoi_co_noi_dung(self):
        wb = self.tao("44")[1]
        ds = [ws for ws in wb if ws.title.lower().startswith(("so theo doi", "nhóm"))]
        self.assertTrue(ds)
        for ws in ds:
            cuoi = max(c.row for r in ws.iter_rows() for c in r if str(c.value or "").strip())
            gop = max((m.max_row for m in ws.merged_cells.ranges if m.start_cell.value), default=0)
            self.assertTrue(ws.print_area.endswith(f"${max(cuoi, gop)}"), (ws.title, ws.print_area))

    def test_khong_ghi_de(self):
        self.tao("25")
        with self.assertRaises(FileExistsError):
            tao_ho_so(self.goc, du_lieu(), "25", CFG, os.path.join(self.tam, "kq"))

    def _tao_lai_giu_so(self, nd):
        lan1 = tao_ho_so(self.goc, du_lieu(), nd, CFG)
        sua = du_lieu()
        sua.hoc_vien[0].ho_ten = "Người Thử Sửa"                  # sửa tên
        lan2 = tao_ho_so(self.goc, sua, nd, CFG, tao_lai=True)
        self.assertEqual([m.so for m in lan2["muc"]], [m.so for m in lan1["muc"]], nd)
        qd = lan2["da_ghi"][-1]
        luu = os.listdir(os.path.join(os.path.dirname(qd), "SAO LUU APP"))
        self.assertTrue(any(f.startswith(os.path.splitext(os.path.basename(qd))[0]) for f in luu), nd)
        so = lan2["da_ghi"][0]
        ten = o(openpyxl.load_workbook(so, data_only=True)[
            "Thong tin cap the" if nd == "62" or "THE AT" in so else "Thong tin cap chung Nhan"])
        self.assertIn("Người Thử Sửa", ten, nd)

    def test_tao_lai_giu_so_44(self):
        self._tao_lai_giu_so("44")

    def test_tao_lai_giu_so_25(self):
        self._tao_lai_giu_so("25")

    def test_tao_lai_giu_so_62(self):
        self._tao_lai_giu_so("62")

    def test_tao_lai_giu_so_scc(self):
        self._tao_lai_giu_so("SCC")

    def test_tao_lai_khong_de_nguoi_khac(self):
        lan1 = tao_ho_so(self.goc, du_lieu(), "25", CFG)
        khac = du_lieu()                                             # thay hẳn người khác: khác tên lẫn ngày sinh
        khac.hoc_vien[0].ho_ten, khac.hoc_vien[0].ngay_sinh = "Người Hoàn Toàn Khác", date(1975, 1, 2)
        lan2 = tao_ho_so(self.goc, khac, "25", CFG, tao_lai=True)
        self.assertEqual(lan2["muc"][0].so, lan1["muc"][0].so + 1)
        self.assertTrue(any("không khớp ai" in c for c in lan2["canh_bao"]))


if __name__ == "__main__":
    unittest.main()
