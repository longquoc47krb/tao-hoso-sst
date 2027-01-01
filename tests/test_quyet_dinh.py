import io, os, re, shutil, sys, tempfile, unittest, zipfile, html
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
import openpyxl
from test_ghi import du_lieu, CFG, MAU
from sst.co_ban import LopHoc, HocVien, doc_cac_ngay, khoa
from sst.ghi_du_lieu import ngay_nhom3
from sst.lich_cu import doc_lich_cu, ghep
from sst.quyet_dinh import SHEET_GOP, dung_quyet_dinh, file_mau, ten_sheet_the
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
                                    dict(CFG, chon_can_cu_scc=kw.get("chon_can_cu_scc"),
                                         gop_nhom3=kw.get("gop_nhom3"), cot_msnv=kw.get("cot_msnv")), the, chi_gia_tri=True)[1])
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

    def test_giu_dinh_dang_mau(self):
        """Chỉ điền nội dung: phông, cột, chiều cao hàng như mẫu; dòng ký tên cách bảng đúng như mẫu."""
        def ky_ten(ws):
            return next(r for r in range(8, ws.max_row + 1) for c in ws[r] if khoa(c.value).startswith(
                ("thu truong", "don vi huan luyen", "xac nhan")))

        def cot(ws):
            return {i: round(c.width, 2) for c in ws.column_dimensions.values() for i in range(c.min, min(c.max, 11) + 1)}

        def dem(ws, r):                              # số hàng trống, không kẻ khung, ngay trên dòng ký tên
            n = 0
            while not any(c.value not in (None, "") or c.border.left.style or c.border.bottom.style for c in ws[r - 1 - n]):
                n += 1
            return n, [ws.row_dimensions[r - 1 - i].height for i in range(n)]
        for nd, mau_ten, ra_ten, dau in (("44", "So theo doi Cap Chung nhan (3)", "So theo doi Cap Chung nhan (3)", 9),
                                         ("44", "So theo doi Cap The", "N3 - Hàn, cắt kim loại", 9),
                                         ("25", "Danh Sach N1", "Danh Sach N1", 12),
                                         ("62", "So theo doi Cap The", "So theo doi Cap The", 8), ("SCC", None, None, 8)):
            mau = openpyxl.load_workbook(file_mau(self.goc, nd, 12))
            bo = du_lieu()
            bo.hoc_vien[0].chuc_vu = "Công nhân vận hành thiết bị nâng và xe nâng hàng tại kho nguyên liệu"
            kq = tao_ho_so(self.goc, bo, nd, CFG, os.path.join(self.tam, "kq", ra_ten or nd))
            wb = openpyxl.load_workbook(kq["da_ghi"][-1])
            scc = lambda w: next(n for n in w.sheetnames if khoa(n).startswith("so theo doi - scc"))
            a, b = mau[mau_ten or scc(mau)], wb[ra_ten or scc(wb)]
            self.assertEqual(dem(b, ky_ten(b)), dem(a, ky_ten(a)), nd)
            ca, cb = cot(a), cot(b)
            self.assertEqual({k: v for k, v in cb.items() if k in ca}, ca, nd)
            self.assertEqual(b.row_dimensions[dau].height, a.row_dimensions[dau].height, nd)
            for c in a[dau][:10]:                    # cột K của NĐ62 (Bậc an toàn) do app thêm
                moi = b.cell(dau, c.column)
                self.assertEqual((moi.font.name, moi.font.sz, moi.alignment.wrap_text),
                                 (c.font.name, c.font.sz, c.alignment.wrap_text), (nd, c.coordinate))

    def test_cot_msnv(self):
        self._mau_gop(SHEET_GOP)
        bo = du_lieu()
        bo.lop.append(LopHoc("N4-01", "44", 4, ngay=[date(2026, 12, 9)], giang_vien=["GV A"]))
        bo.hoc_vien[0].lop.append("N4-01")
        thuong = {nd: self.tao(nd, bo)[2] for nd in ("44", "25", "62", "SCC")}
        for gop in (False, True):
            for nd in ("44", "25", "62", "SCC"):
                shutil.rmtree(os.path.join(self.tam, "kq"))
                p, wb, gt = self.tao(nd, bo, cot_msnv=True, gop_nhom3=gop, tao_lai=True)
                so = [ws for ws in gt if khoa(ws.title).startswith(("so theo", "danh sach", "n3 -"))]
                self.assertTrue(so)
                for ws in so:
                    dau = next(c for r in ws.iter_rows(max_row=12) for c in r if c.value == "MSNV")
                    r, k = dau.row, dau.column
                    self.assertTrue(khoa(ws.cell(r, k + 1).value).startswith("ho va ten"), ws.title)
                    trai = [c for c in range(1, k) if not ws.column_dimensions[chr(64 + c)].hidden]
                    self.assertEqual(ws.cell(r, trai[-1]).value, "STT", ws.title)
                    nguoi = {ws.cell(x, k + 1).value: ws.cell(x, k).value for x in range(r + 1, ws.max_row + 1)}
                    self.assertEqual(nguoi["Người Thử Một"], "007", ws.title)          # giữ số 0 đầu
                    self.assertIsNone(nguoi.get("Người Thử Hai"))
                    if not gop:                            # bỏ cột MSNV đi thì giống hệt sổ thường
                        ws.delete_cols(k)
                        cu = thuong[nd][ws.title]
                        self.assertEqual([[c.value for c in h] for h in ws.iter_rows(max_row=30, max_col=12)],
                                         [[c.value for c in h] for h in cu.iter_rows(max_row=30, max_col=12)], ws.title)
                lop = [l for l in bo.lop if l.nghi_dinh == nd]
                self.assertEqual({m: x[0] for m, x in ghep(lop, doc_lich_cu(p))[0].items()}, {l.ma: l.ngay for l in lop})
        for h in bo.hoc_vien:
            h.msnv = ""
        shutil.rmtree(os.path.join(self.tam, "kq"))
        _, wb, _ = self.tao("62", bo, cot_msnv=True, tao_lai=True)       # không ai có MSNV thì không thêm cột
        self.assertNotIn("MSNV", o(wb["So theo doi Cap The"]))

    def _mau_gop(self, ten):
        """Mẫu NĐ44 ở thư mục gốc, thêm sổ thẻ nhiều nội dung như mẫu 2027 (MOCK DATA)."""
        nguon = file_mau(self.goc, "44", 12)
        wb = openpyxl.load_workbook(nguon)
        ws = wb.create_sheet(ten, wb.sheetnames.index("So theo doi Cap The") + 1)
        ws["A1"], ws["A3"] = "SỔ THEO DÕI CẤP THẺ AN TOÀN\nNĂM  2027", "1. Đơn vị tổ chức huấn luyện : CŨ"
        ws["A5"], ws["A6"] = "3. Giảng viên huấn luyện :  CŨ", "4. Danh sách học viên : "
        for c, v in zip("BDEFGHIJK", ("STT", "Họ và Tên", "Năm Sinh", "Chức vụ", " Đối tượng huấn luyện",
                                      "Ngày cấp thẻ", "Số Thẻ", "Ngày huấn luyện ", "Chữ kí")):
            ws[c + "7"] = v
        for r in range(8, 20):
            ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = r - 7, r - 7, "CŨ"
        ws["D20"] = "THỦ TRƯỞNG ĐƠN VỊ"
        wb.save(os.path.join(self.goc, "QĐ-00- 00 MẪU.xlsx"))

    def test_gop_noi_dung_nhom_3(self):
        with self.assertRaisesRegex(ValueError, "Nhieu ND"):        # mẫu 2026 không có sheet gộp: báo, không ghi
            tao_ho_so(self.goc, du_lieu(), "44", CFG, os.path.join(self.tam, "kq"), gop_nhom3=True)
        self.assertFalse(os.path.exists(os.path.join(self.tam, "kq")))
        self._mau_gop("So theo doi Cap The (4)")                    # mẫu chưa đổi tên sheet vẫn nhận ra
        p, wb, gt = self.tao("44", gop_nhom3=True)
        self.assertEqual([n for n in wb.sheetnames if "The" in n or n.startswith("N3")], [SHEET_GOP])
        v, ct = gt[SHEET_GOP], wb[SHEET_GOP]
        self.assertEqual([[v[f"{c}{r}"].value for c in "BDGJ"] for r in (8, 9, 10)], [
            [1, "Người Thử Một", "Nhóm 3 - KTAT làm việc trên cao", "07/12/2026"],
            [2, "Người Thử Hai", "Nhóm 3 - KTAT làm việc trên cao", "07/12/2026"],
            [3, "Người Thử Một", "Nhóm 3 - KTAT hàn, cắt kim loại", "08/12/2026"]])
        self.assertRegex(ct["G10"].value, r"VLOOKUP\(C10,.*,5,FALSE\)")
        self.assertRegex(v["I10"].value, r"^\d+/2026/TATLĐ$")
        self.assertNotIn("CŨ", o(v))
        lop = [l for l in du_lieu().lop if l.nhom == 3]
        chep, _ = ghep(lop, doc_lich_cu(p))                         # chép lịch từ quyết định có sổ gộp
        self.assertEqual(chep, {l.ma: (l.ngay, l.giang_vien) for l in lop})

    def test_khong_gop_thi_bo_sheet_gop(self):
        self._mau_gop(SHEET_GOP)
        _, wb, _ = self.tao("44")
        self.assertEqual([n for n in wb.sheetnames if "The" in n or n.startswith("N3")],
                         ["N3 - Làm việc trên cao", "N3 - Hàn, cắt kim loại"])

    def test_gop_nhung_lop_tach_van_rieng(self):
        self._mau_gop(SHEET_GOP)
        bo = du_lieu()
        bo.lop.append(LopHoc("N3-03", "44", 3, "KTAT vận hành máy", [date(2026, 12, 12)], giang_vien=["GV A"],
                             tach="N3-03"))
        bo.hoc_vien[1].lop.append("N3-03")
        _, wb, gt = self.tao("44", bo, gop_nhom3=True)
        self.assertEqual([n for n in wb.sheetnames if "The" in n or n.startswith("N3")].count(SHEET_GOP), 1)
        self.assertNotIn("Nhóm 3 - KTAT vận hành máy", o(gt[SHEET_GOP]))
        self.assertIn("N3 - Vận hành máy", wb.sheetnames)

    def test_nhom_4_tra_danh_sach_goc(self):
        nguon = os.path.join(self.tam, "Danh sach khach.xlsx")
        ds = openpyxl.Workbook()
        ds.active.title = "Nhóm 4"
        for h in (["STT", "Họ và tên", "Ngày sinh", "Chức vụ"], [5, "NGƯỜI THỬ MỘT", "06/05/1990", "Thợ"],
                  [7, "Người Thử Hai", 1988, "Phụ bếp"]):
            ds.active.append(h)
        ds.save(nguon)
        bo = du_lieu()
        bo.lop = [LopHoc("N4-01", "44", 4, ngay=[date(2026, 12, 9)], giang_vien=["GV A"])]
        for h in bo.hoc_vien:
            h.lop = ["N4-01"]
        for msnv in (False, True):
            kq = tao_ho_so(self.goc, bo, "44", CFG, os.path.join(self.tam, f"kq{msnv}"), nguon_ds=nguon, cot_msnv=msnv)
            p = kq["da_ghi"][-1]
            ws = next(w for w in openpyxl.load_workbook(p) if "Nhom 4" in w.title)
            gt = next(w for w in openpyxl.load_workbook(p, data_only=True) if "Nhom 4" in w.title)
            self.assertTrue(ws.column_dimensions["B"].hidden)
            self.assertEqual([ws["B7"].value, ws["B8"].value], [5, 7])
            if msnv:
                self.assertEqual([ws["C6"].value, ws["C7"].value], ["MSNV", "007"])
                ws.delete_cols(3)
                gt.delete_cols(3)
            self.assertRegex(ws["C7"].value, r"^=PROPER\(TRIM\(VLOOKUP\(B7,'\[\d\]Nhóm 4'!\$A:\$B,2,FALSE\)\)\)$")
            self.assertRegex(ws["E7"].value, r"^=VLOOKUP\(B7,")
            self.assertEqual(ws["E8"].value, "Thợ")              # khác danh sách gốc: ghi thẳng
            self.assertEqual([gt[c + "7"].value for c in "ABCDEFGH"],
                             [1, 5, "Người Thử Một", "06/05/1990", "Thợ", bo.cong_ty, "09/12/2026", "Đạt"])
            self.assertEqual(len([c for c in kq["canh_bao"] if "khác file danh sách gốc" in c and "Người Thử Hai" in c]), 1)
            self.assertEqual(ghep(bo.lop, doc_lich_cu(p))[0], {"N4-01": ([date(2026, 12, 9)], ["GV A"])})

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
        self.assertEqual(khoa(gt["Danh Sach N1"]["C13"].value), "don vi huan luyen")     # ký tên sát bảng như mẫu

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
