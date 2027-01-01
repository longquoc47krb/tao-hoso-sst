"""Phần xử lý cho giao diện: một phiên làm việc với một file nhập nội bộ. Không dùng tkinter."""
import io
import json
import os
import re
from datetime import date, datetime, time

import openpyxl

from .an_toan import ghi_nhieu_file
from .co_ban import BuoiHoc, chuan, doc_cac_ngay, doc_gio, khoa, chu_cong_ty, chu_ngay_sinh
from .doc_file import doc_file
from .ghi_du_lieu import cac_muc, chuan_bi, file_the, file_theo_doi, _so, trang_theo_doi, vi_tri
from .danh_sach_goc import tim_nguon
from .mau_nhap import TOI_DA_LOP, TOI_DA_NGUOI
from .lich_su import lich_giang_vien, luu_lich
from .quyet_dinh import duong_dan_qd
from .tao_ho_so import tao_ho_so
from .tinh_gio import co_the_tao_ho_so, gio_can, gio_hoc_vien, kiem_tra_buoi, thieu_gio
from .xep_lich import xep_lich
from .xlsx_va import So, doi_phong_file

COT_LOP = (5, 6, 7, 8, 14, 15)
CHU = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
O_CONG_TY = {"cong_ty": 4, "gct": 5, "phu_trach": 9, "gio_chung": 10, "dia_chi": 12}
O_QD = {"44": (6, 7), "25": (14, 15), "62": (16, 17), "SCC": (18, 19)}


def thu_muc_du_lieu():
    d = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "SST-HoSo")
    os.makedirs(d, exist_ok=True)
    return d


def la_noi_bo(duong_dan):
    if str(duong_dan).lower().endswith(".xls"):
        return False
    wb = openpyxl.load_workbook(duong_dan, read_only=True)
    ten = {khoa(n) for n in wb.sheetnames}
    wb.close()
    return {"cong ty", "lop hoc", "hoc vien"} <= ten


def _phan_so(t):
    return (t.hour * 60 + t.minute) / 1440


def doc_dong_da_hoc(so, ngay, gio, lop, giang_vien, vang=""):
    """Một dòng của hộp Nhập buổi đã học -> ([ngày], [(từ, đến)], [mã lớp], giảng viên, {STT vắng})."""
    cac = doc_cac_ngay(ngay)
    if not cac:
        raise ValueError(f"Dòng {so}: ngày học trống hoặc sai. Ví dụ 14,15,17/12/2026")
    khung = []
    for k in re.split(r"[,;]", chuan(gio).replace("–", "-")):
        dau = [doc_gio(x) for x in k.split("-")]
        if len(dau) != 2 or not all(dau) or dau[1] <= dau[0]:
            raise ValueError(f"Dòng {so}: giờ học trống hoặc sai. Ví dụ 07:30-11:30, 13:00-17:00")
        khung.append(tuple(dau))
    ma = list(dict.fromkeys(x.strip().upper() for x in re.split(r"[,;]", lop) if x.strip()))
    if not chuan(giang_vien):
        raise ValueError(f"Dòng {so}: thiếu giảng viên.")
    if re.search(r"[^\d,;\s]", vang):
        raise ValueError(f"Dòng {so}: STT vắng chỉ ghi số, ví dụ 2,5")
    return cac, khung, ma, chuan(giang_vien), {int(x) for x in re.findall(r"\d+", vang)}


def chia_si_so(chu, tong, toi_da=180):
    """Sĩ số người dùng gõ -> [sĩ số từng lớp]. '150, 150, 177' chia đúng như gõ; một số 'N' là chia đều, mỗi lớp
    không quá N."""
    so = [p for p in re.split(r"[,;+\s]+", chuan(chu)) if p]
    if not so or not all(p.isdigit() and int(p) > 0 for p in so):
        raise ValueError(f"Sĩ số '{chu}' không đọc được. Ví dụ: 150, 150, 100")
    so = [int(p) for p in so]
    if max(so) > toi_da:
        raise ValueError(f"Mỗi lớp tối đa {toi_da} người, đang gõ {max(so)}.")
    if len(so) == 1:
        k = -(-tong // so[0])
        moi, du = divmod(tong, k)
        return [moi + (i < du) for i in range(k)]
    if sum(so) != tong:
        raise ValueError(f"Tổng các lớp là {sum(so)}, danh sách có {tong} người.")
    return so


class Phien:
    def __init__(self, goc, file_nhap, cfg, lich_su=None):
        self.goc, self.file_nhap, self.cfg = goc, file_nhap, cfg
        self.lich_su = lich_su or os.path.join(thu_muc_du_lieu(), "lich_su.json")
        self.nap()

    # ---------- đọc ----------
    def nap(self):
        self.bo = doc_file(self.file_nhap)
        self.sua_lich = False

    def lich_khac(self):
        return lich_giang_vien(self.lich_su)

    def kiem_tra(self, luc=None):
        """(được tạo hồ sơ, danh sách lỗi và cảnh báo)."""
        if self.sua_lich:
            ok, ds = co_the_tao_ho_so(self.bo, self.cfg, luc or datetime.now(), self.lich_khac())
            return False, ds
        return co_the_tao_ho_so(self.bo, self.cfg, luc or datetime.now(), self.lich_khac())

    def bang_lop(self, luc=None):
        """[(lớp, số người, giờ cần, giờ đã học thấp nhất)]."""
        luc = luc or datetime.now()
        kq = []
        for l in self.bo.lop:
            nguoi = [h for h in self.bo.hoc_vien if l.ma in h.lop]
            gio = [gio_hoc_vien(self.bo, h, luc).get(l.ma, 0) for h in nguoi]
            kq.append((l, len(nguoi), gio_can(l, self.cfg), min(gio, default=0)))
        return kq

    def thieu(self, luc=None):
        return thieu_gio(self.bo, self.cfg, luc or datetime.now())

    def nghi_dinh_co(self):
        return [n for n in ("44", "25", "62", "SCC") if any(l.nghi_dinh == n for l in self.bo.lop)]

    # ---------- tách lớp ----------
    def de_xuat_tach(self, chia=None):
        """Lớp quá sĩ số: [(lớp, [(mã, [học viên])])]. Chia theo thứ tự danh sách; phần đầu giữ mã cũ.
        chia: {mã lớp: sĩ số người dùng gõ}; lớp không có trong đó thì chia đều theo sĩ số chuẩn."""
        toi_da = self.cfg.get("si_so_ly_thuyet", 120)
        da_dung, kq = {l.ma for l in self.bo.lop}, []
        for l in self.bo.lop:
            nguoi = [h for h in self.bo.hoc_vien if l.ma in h.lop]
            if len(nguoi) <= toi_da:
                continue
            si_so = chia_si_so((chia or {}).get(l.ma) or toi_da, len(nguoi), self.cfg.get("si_so_toi_da", 180))
            goc = {"44": f"N{l.nhom}", "25": f"HC{l.nhom}", "62": "DIEN", "SCC": "SCC"}[l.nghi_dinh]
            phan, dau = [], 0
            for i, n_nguoi in enumerate(si_so):
                ma = l.ma
                if i:
                    n = 1
                    while (ma := f"{goc}-{n:02d}") in da_dung:
                        n += 1
                    da_dung.add(ma)
                cuoi = dau + n_nguoi
                phan.append((ma, nguoi[dau:cuoi]))
                dau = cuoi
            kq.append((l, phan))
        return kq

    def tach_lop(self, chia=None):
        """Ghi đề xuất tách vào file nhập: thêm dòng ở LỚP HỌC (chép dòng lớp gốc), đổi mã lớp ở HỌC VIÊN.
        Trả {mã mới: mã lớp gốc}."""
        ds = [(l, phan) for l, phan in self.de_xuat_tach(chia) if len(phan) > 1]
        if not ds:
            return {}
        if self.sua_lich:
            raise ValueError("Lịch đang sửa chưa lưu. Bấm Lưu lịch trước.")
        co_buoi = [l.ma for l, _ in ds if any(l.ma in b.lop for b in self.bo.buoi)]
        if co_buoi:
            raise ValueError(f"Lớp {', '.join(co_buoi)} đã có buổi ở sheet BUỔI HỌC, app không biết ai học buổi nào. "
                             "Hãy tách trong file nhập.")
        if len(self.bo.lop) + sum(len(phan) - 1 for _, phan in ds) > TOI_DA_LOP:
            raise ValueError(f"Tách xong sẽ quá {TOI_DA_LOP} lớp. Hãy tách file.")
        goc = {ma: l.ma for l, phan in ds for ma, _ in phan[1:]}

        def sua(so, sheet):
            lh, hv = sheet("lop hoc"), sheet("hoc vien")
            dong = lh.dong_cuoi("A", 6) + 1
            cot = next(c for c in CHU[16:] if khoa(lh.gia_tri(4, c)) in ("", "tach tu lop"))
            lh.ghi(4, cot, "Tách từ lớp", lh.kieu(4, "P"))
            for l, phan in ds:
                lh.ghi(l.dong, cot, l.tach or l.ma, lh.kieu(l.dong, "A"))
                for ma, nguoi in phan[1:]:
                    for c in CHU:       # chép cả dấu "Tách từ lớp" vừa ghi ở dòng gốc
                        v = ma if c == "A" else lh.gia_tri(l.dong, c)
                        if v is not None:
                            lh.ghi(dong, c, v, lh.kieu(l.dong, c))
                    dong += 1
                    for h in nguoi:
                        for c in "JKLMNO":
                            if chuan(hv.gia_tri(h.dong, c)).upper() == l.ma:
                                hv.ghi(h.dong, c, ma, hv.kieu(h.dong, c))
        self._ghi_file_nhap(sua)
        self.nap()
        return goc

    # ---------- lịch ----------
    def xep(self, tu, den, khung, ngay_nghi=(), luc=None, xep_lai=False, **tuy_chon):
        """xep_lai: hủy các buổi Dự kiến chưa bắt đầu rồi xếp lại. Buổi đã qua giữ nguyên."""
        luc = luc or datetime.now()
        if xep_lai:
            for b in self.bo.buoi:
                if b.trang_thai == "Dự kiến" and datetime.combine(b.ngay, b.tu) > luc:
                    b.trang_thai, self.sua_lich = "Hủy", True
        moi, chua = xep_lich(self.bo, self.cfg, luc, tu, den, khung, ngay_nghi, self.lich_khac(), **tuy_chon)
        self.bo.buoi.extend(moi)
        self.sua_lich |= bool(moi)
        return moi, chua

    def sua_buoi(self, buoi, ngay, tu, den, nghi, giang_vien, vang, trang_thai, luc=None, lop=None):
        """lop: danh sách mã lớp mới của buổi; None là giữ nguyên."""
        luc = luc or datetime.now()
        lop = buoi.lop if lop is None or list(lop) == buoi.lop else self._kiem_lop(lop)
        if set(vang) - self._nguoi(lop):
            raise ValueError("Có STT vắng không thuộc buổi này.")
        if den <= tu:
            raise ValueError("Giờ kết thúc phải sau giờ bắt đầu.")
        if trang_thai == "Đã học" and datetime.combine(ngay, den) > luc:
            raise ValueError("Buổi chưa kết thúc, chưa được xác nhận Đã học.")
        if not giang_vien.strip():
            raise ValueError("Buổi học phải có giảng viên.")
        buoi.ngay, buoi.tu, buoi.den, buoi.nghi, buoi.lop = ngay, tu, den, int(nghi or 0), list(lop)
        buoi.giang_vien, buoi.vang, buoi.trang_thai = chuan(giang_vien), set(vang), trang_thai
        self.sua_lich = True

    def _kiem_lop(self, lop):
        lop = list(dict.fromkeys(lop))
        if not lop or len(lop) > 6 or any(not self.bo.tim_lop(m) for m in lop):
            raise ValueError(f"Mã lớp không đúng: {', '.join(lop) or '(trống)'} (một buổi từ 1 đến 6 lớp).")
        return lop

    def _nguoi(self, lop):
        return {h.stt for h in self.bo.hoc_vien if set(h.lop) & set(lop)}

    def nhap_da_hoc(self, dong, luc=None):
        """Ghi các buổi ĐÃ học đúng như người dùng nhập rồi lưu file. dong: kết quả doc_dong_da_hoc.
        Có một lỗi (trùng giờ, ngày chưa tới...) thì không ghi buổi nào. Trả các dòng thông báo."""
        luc = luc or datetime.now()
        moi = []
        for ngay, khung, lop, gv, vang in dong:
            lop = self._kiem_lop(lop)
            if vang - self._nguoi(lop):
                raise ValueError(f"STT vắng {', '.join(map(str, sorted(vang - self._nguoi(lop))))} "
                                 f"không thuộc lớp {', '.join(lop)}.")
            for n in ngay:
                for tu, den in khung:
                    b = BuoiHoc(n, tu, den, lop=list(lop), giang_vien=gv, vang=set(vang), trang_thai="Đã học")
                    if not b.da_ket_thuc(luc):
                        raise ValueError(f"Buổi {n:%d/%m/%Y} {tu:%H:%M}-{den:%H:%M} chưa kết thúc. "
                                         "Chỉ nhập buổi đã học xong.")
                    moi.append(b)
        khac, cu, dang_sua = self.lich_khac(), self.bo.buoi, self.sua_lich
        truoc = {x.thong_bao for x in kiem_tra_buoi(self.bo, self.cfg, luc, khac)}
        ma = {m for b in moi for m in b.lop}
        try:
            self.bo.buoi = cu + moi
            sau = [x for x in kiem_tra_buoi(self.bo, self.cfg, luc, khac) if x.thong_bao not in truoc]
            loi = list(dict.fromkeys(x.thong_bao for x in sau if x.muc == "loi"))
            if loi:
                them = f"\n… và {len(loi) - 12} lỗi nữa" if len(loi) > 12 else ""
                raise ValueError("\n".join(loi[:12]) + them + "\n\nSửa lại dòng nhập. Nếu trùng với buổi Dự kiến cũ "
                                 "không diễn ra thì đổi Trạng thái buổi đó thành Hủy ở sheet BUỔI HỌC của file nhập.")
            self.luu_lich()
        except Exception:
            # chưa ghi được (vd file đang mở trong Excel): trả lịch về như trước khi nhập
            self.bo.buoi, self.sua_lich = cu, dang_sua
            raise
        chu = [f"Đã ghi {len(moi)} buổi đã học vào file."]
        chu += [x.thong_bao for x in sau if x.muc != "loi"]
        for l in self.bo.lop:
            if l.ma not in ma:
                continue
            ngay = sorted({b.ngay for b in self.bo.buoi if l.ma in b.lop and b.trang_thai == "Đã học"})
            if l.ngay and l.ngay != ngay:
                chu.append(f"Lớp {l.ma}: ngày ở sheet LỚP HỌC khác các buổi đã nhập; hồ sơ lấy theo buổi học.")
            day = {khoa(b.giang_vien): b.giang_vien for b in self.bo.buoi
                   if l.ma in b.lop and b.trang_thai == "Đã học"}
            if l.giang_vien and set(day) != {khoa(g) for g in l.giang_vien}:
                chu.append(f"Lớp {l.ma}: hồ sơ sẽ ghi giảng viên {', '.join(l.giang_vien)}, còn các buổi đã học do "
                           f"{', '.join(day.values())} dạy. Hãy sửa ô Giảng viên của lớp cho khớp.")
            thieu = [(can - co, h) for h, lp, co, can in self.thieu(luc) if lp.ma == l.ma]
            if thieu:
                chu.append(f"Lớp {l.ma}: {len(thieu)} người còn thiếu, nhiều nhất {max(t for t, _ in thieu):g} giờ. "
                           "Lớp học bù xong thì nhập thêm buổi đó.")
        return chu

    def them_buoi(self, lop, ngay, tu, den, giang_vien):
        b = BuoiHoc(ngay, tu, den, lop=list(lop), giang_vien=chuan(giang_vien))
        self.bo.buoi.append(b)
        self.sua_lich = True
        return b

    # ---------- ghi vào file nhập ----------
    def _ghi_file_nhap(self, sua):
        with open(self.file_nhap, "rb") as f:
            cu = f.read()
        so = So(cu)
        ten = {khoa(n): n for n in so.sheets}
        sua(so, lambda k: so.sheet(ten[k]))
        so.tinh_lai_khi_mo()
        ghi_nhieu_file([(self.file_nhap, so.luu(), cu)], lambda p, b: So(b))

    def luu_lich(self):
        def sua(so, sheet):
            sh = sheet("buoi hoc")
            if "trang thai" not in khoa(sh.gia_tri(4, "P")):
                sh.ghi(4, "P", "Trạng thái", sh.kieu(4, "O"))
            kieu = {c: sh.kieu(6, c) for c in CHU[:16]}
            ngay = so.kieu_moi(kieu["A"], "dd/mm/yyyy")
            gio = so.kieu_moi(kieu["B"], "hh:mm")
            dong = max([sh.dong_cuoi("A", 6)] + [b.dong for b in self.bo.buoi]) + 1
            for b in self.bo.buoi:
                if not b.dong:
                    b.dong, dong = dong, dong + 1
                lop = dict(zip(COT_LOP, b.lop))
                v = {"A": (b.ngay, ngay), "B": (_phan_so(b.tu), gio), "C": (_phan_so(b.den), gio),
                     "D": (b.nghi or None, kieu["D"]), "I": (b.giang_vien, kieu["I"]),
                     "J": (",".join(map(str, sorted(b.vang))), kieu["J"]), "P": (b.trang_thai, kieu["P"])}
                for c in COT_LOP:
                    v[CHU[c - 1]] = (lop.get(c), kieu[CHU[c - 1]])
                for c, (gt, k) in v.items():
                    sh.ghi(b.dong, c, gt, k)
        self._ghi_file_nhap(sua)
        luu_lich(self.lich_su, self.bo)
        self.nap()

    def luu_thong_tin(self, cong_ty, so_qd, lop):
        """cong_ty: {khóa O_CONG_TY: giá trị}; so_qd: {nđ: (số, ngày)};
        lop: {mã: (ngày học dạng chữ, ngày ký, [giảng viên], đối tượng SCC, mẫu SCC[, loại huấn luyện[, nội dung]])}."""
        def sua(so, sheet):
            ct, lh = sheet("cong ty"), sheet("lop hoc")
            for k, v in cong_ty.items():
                v = chu_cong_ty(v) if k == "cong_ty" else v
                ct.ghi(O_CONG_TY[k], "B", v, ct.kieu(O_CONG_TY[k], "B"))
            for nd, (stt, ngay) in so_qd.items():
                r1, r2 = O_QD[nd]
                ct.ghi(r1, "B", stt, ct.kieu(r1, "B"))
                ct.ghi(r2, "B", ngay, so.kieu_moi(ct.kieu(r2, "B"), "dd/mm/yyyy"))
            for r in range(6, lh.dong_cuoi("A", 6) + 1):
                ma = chuan(lh.gia_tri(r, "A")).upper()
                if ma not in lop:
                    continue
                chu, ky, gv, dt, mau, *them = lop[ma]
                for c, g in zip("MC", them):          # loại huấn luyện, nội dung nhóm 3
                    if g:
                        lh.ghi(r, c, g, lh.kieu(r, c))
                if chu is not None:
                    lh.ghi(r, "D", None, lh.kieu(r, "D"))
                    lh.ghi(r, "E", None, lh.kieu(r, "E"))
                    lh.ghi(r, "F", chu, lh.kieu(r, "F"))
                lh.ghi(r, "G", ky, so.kieu_moi(lh.kieu(r, "G"), "dd/mm/yyyy"))
                for c, g in zip("HIJ", list(gv) + [None] * 3):
                    lh.ghi(r, c, g, lh.kieu(r, c))
                for tieu, gt in (("doi tuong", dt), ("mau chung nhan", mau)):
                    cot = next((c for c in CHU if tieu in khoa(lh.gia_tri(4, c))), None)
                    if cot and gt:
                        lh.ghi(r, cot, gt, lh.kieu(r, cot))
        if self.sua_lich:
            raise ValueError("Lịch đang sửa chưa lưu. Bấm Lưu lịch trước.")
        self._ghi_file_nhap(sua)
        self.nap()

    # ---------- số, hồ sơ ----------
    def so_cuoi(self):
        """[(file theo dõi, số ở dòng cuối)] để người dùng đối chiếu."""
        kq = []
        for nd, nhom in (("44", 1), ("44", 2), ("44", 5), ("44", 6), ("25", 0), ("SCC", 0)):
            try:
                p = file_theo_doi(self.goc, nd, nhom)
                so = So(open(p, "rb").read())
                sh = so.sheet(trang_theo_doi(p, nhom))
                dau = vi_tri({"44": "cn44", "25": "cn25", "SCC": "scc"}[nd], p)[0]
                r = sh.dong_cuoi("B", dau)
                kq.append((f"{os.path.basename(p)} {trang_theo_doi(p, nhom)}" if nd == "44" else os.path.basename(p), _so(sh.gia_tri(r, "A")) if r >= dau else 0))
            except Exception as e:
                kq.append((f"{nd} {nhom or ''}".strip(), f"không đọc được: {e}"))
        return kq

    def da_co_qd(self, nd, thu_muc=None):
        """File quyết định của bộ này đã có: tạo nữa nghĩa là tạo lại."""
        return nd in self.bo.so_qd and all(self.bo.so_qd[nd]) and os.path.exists(
            duong_dan_qd(self.goc, self.bo, nd, thu_muc))

    def xem_truoc(self, nd, so_bat_dau=None, file_the_=None, file_so=None, thu_muc=None):
        kh = chuan_bi(self.goc, self.bo, nd, dict(self.cfg, chon_so=file_so), so_bat_dau, file_the_,
                      tao_lai=self.da_co_qd(nd, thu_muc))
        return kh.muc, kh.canh_bao

    def tao(self, nd, thu_muc_luu, so_bat_dau=None, file_the_=None, can_cu=None, tao_lai=False,
            file_so=None, gop_nhom3=False, cot_msnv=False):
        ok, ds = self.kiem_tra()
        if not ok:
            raise ValueError("Còn lỗi chưa sửa:\n" + "\n".join(str(x) for x in ds if x.muc == "loi")[:1500])
        # lớp không ghi giảng viên: hồ sơ lấy người đã dạy theo các buổi Đã học
        muon = [l for l in self.bo.lop if not l.giang_vien]
        for l in muon:
            l.giang_vien = list(dict.fromkeys(b.giang_vien for b in self.bo.buoi
                                              if l.ma in b.lop and b.trang_thai == "Đã học" and b.giang_vien))
        try:
            kq = tao_ho_so(self.goc, self.bo, nd, self.cfg, thu_muc_luu, so_bat_dau, file_the_, can_cu,
                           tao_lai, file_so, gop_nhom3, cot_msnv,
                           tim_nguon(self.file_nhap) if nd == "44" else None)
            self._ghi_lich_su(nd, kq)
        finally:
            for l in muon:
                l.giang_vien = []
        return kq

    def _ghi_lich_su(self, nd, kq):
        d = doc_lich_su(self.lich_su)
        stt, ngay = self.bo.so_qd[nd]
        day = {}
        for m in kq["muc"]:
            day.setdefault(f"{m.loai}{m.lop.nhom or ''}", []).append(m.so)
        d.setdefault("bo", []).append({
            "luc": f"{datetime.now():%d/%m/%Y %H:%M}", "cong_ty": self.bo.cong_ty, "nghi_dinh": nd,
            "quyet_dinh": f"{stt} ngày {ngay:%d/%m/%Y}",
            "so": {k: f"{min(v)}-{max(v)}" for k, v in day.items()},
            "giang_vien": sorted({g for m in kq["muc"] for g in m.lop.giang_vien}),
            "file": kq["da_ghi"]})
        _viet_json(self.lich_su, d)
        luu_lich(self.lich_su, self.bo)


def doc_lich_su(p):
    if not os.path.exists(p):
        return {"buoi": [], "so_qd": [], "bo": []}
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def bo_khoi_danh_sach(p, i):
    d = doc_lich_su(p)
    del d["bo"][i]
    _viet_json(p, d)


def _viet_json(p, d):
    with open(p + ".tmp", "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(p + ".tmp", p)


def tao_file_noi_bo(nguon, dich, noi_dung=(), giang_vien=(), cong_ty="", bo=None):
    """Từ danh sách khách điền, tạo file nhập nội bộ điền sẵn học viên và lớp."""
    from .mau_nhap import noi_bo, NOI_DUNG
    bo = bo or doc_file(nguon, cong_ty)
    nd = list(dict.fromkeys(list(noi_dung or NOI_DUNG) + [l.noi_dung for l in bo.lop if l.noi_dung]))
    wb = noi_bo(nd, list(giang_vien))
    ct, lh, hv = wb["CÔNG TY"], wb["LỚP HỌC"], wb["HỌC VIÊN"]
    ct["B4"], ct["B12"] = bo.cong_ty, bo.dia_chi
    if len(bo.lop) > TOI_DA_LOP or len(bo.hoc_vien) > TOI_DA_NGUOI:
        raise ValueError(f"Danh sách có {len(bo.lop)} lớp, {len(bo.hoc_vien)} người, vượt giới hạn "
                         f"{TOI_DA_LOP} lớp, {TOI_DA_NGUOI} người. Hãy tách file.")
    for r, l in enumerate(bo.lop, 6):
        for c, v in ((1, l.ma), (2, l.nhom or None), (3, l.noi_dung or None), (13, l.loai),
                     (14, l.nghi_dinh), (15, l.doi_tuong_scc or None)):
            lh.cell(r, c, v)
    for r, h in enumerate(bo.hoc_vien, 6):
        if len(h.lop) > 6:
            raise ValueError(f"{h.ho_ten} học quá 6 lớp.")
        for c, v in ((2, h.ho_ten), (3, h.gioi_tinh), (4, chu_ngay_sinh(h.ngay_sinh) or None), (5, h.cccd or None), (6, h.quoc_tich),
                     (7, h.chuc_vu), (8, h.don_vi), (9, h.msnv), (18, h.bac_dien or None), (19, h.vi_tri or None)):
            hv.cell(r, c, v)
        hv.cell(r, 4).number_format = "@"
        for i, ma in enumerate(h.lop):
            hv.cell(r, 10 + i, ma)
    if os.path.exists(dich):
        raise FileExistsError(f"Đã có {os.path.basename(dich)}.")
    wb.properties.identifier = os.path.basename(nguon)          # để tìm lại file gốc, file nhập nằm cạnh nó
    wb.save(dich)
    doi_phong_file(dich)
    return bo


def xuat_lich(bo, duong_dan):
    """File 'Lịch dự kiến' gửi khách và giảng viên. Không có CCCD, không tính là đã học."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lịch dự kiến"
    ws.append([f"LỊCH DỰ KIẾN - {bo.cong_ty}"])
    ws.append(["Lịch chưa phải xác nhận đã học."])
    ws.append([])
    ws.append(["Ngày", "Từ", "Đến", "Lớp", "Nội dung", "Giảng viên"])
    for b in sorted(bo.buoi, key=lambda b: (b.ngay, b.tu)):
        if b.trang_thai == "Dự kiến":
            lop = [bo.tim_lop(m) for m in b.lop]
            nd = "Phần chung" if len(b.lop) > 1 else (lop[0].noi_dung if lop and lop[0] else "")
            ws.append([f"{b.ngay:%d/%m/%Y}", f"{b.tu:%H:%M}", f"{b.den:%H:%M}", ", ".join(b.lop), nd, b.giang_vien])
    for c, w in zip("ABCDEF", (13, 8, 8, 22, 40, 24)):
        ws.column_dimensions[c].width = w
    ws["A1"].font = openpyxl.styles.Font(bold=True, size=14)
    for o in ws[4]:
        o.font = openpyxl.styles.Font(bold=True)
    wb.save(duong_dan)
    doi_phong_file(duong_dan)
