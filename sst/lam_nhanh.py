"""Trang Làm nhanh theo một luồng: nhập file, phân loại, đối chiếu lịch đã học, chứng nhận và thẻ, ghi sổ và xuất."""
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .chon_ngay import chon_vao, rut_gon
from .co_ban import chu_cong_ty, chu_ngay_sinh, chuan, doc_cac_ngay, doc_ngay
from .ghi_du_lieu import THE_MOI, THU_MUC, nhan_dang_the
from .kiem_tra import tim_trung
from .lich_cu import doc_lich_cu, ghep
from .lich_xem import MO, NAVY, NHAT, KhungCuon
from .o_goi_y import HopDanhMuc, OGoiY
from .quyet_dinh import THANG, CanChonCanCu
from .so_qd import quet, so_tiep
from .tinh_gio import hoc_vien_chung, la_ngay_nghi, ngay_quyet_dinh, vai_ten

TEN_ND = {"44": "ATVSLĐ (NĐ 44)", "25": "Hóa chất (NĐ 25)", "62": "An toàn điện (NĐ 62)", "SCC": "Sơ cấp cứu"}


def _ngay(d):
    return f"{d:%d/%m/%Y}" if d else ""


class LamNhanh(ttk.Frame):
    def __init__(self, cha, app):
        super().__init__(cha)
        self.app = app
        self.tep = None            # file đang hiện trên trang
        self.hang, self.qd, self.the, self.so_chon = [], {}, {}, {}
        self.san_sang = False
        self.hien_file = False      # mở phần chọn file theo dõi, file thẻ
        duoi = self.duoi = ttk.Frame(self, padding=(20, 10))     # thanh nút luôn thấy, hiện khi đã mở file
        app._nut(duoi, "Kiểm tra, xem số", self.kiem, True)
        self.n_tao = app._nut(duoi, "Ghi sổ và xuất hồ sơ", self.tao, True)
        self.l_tt = ttk.Label(duoi, text="")
        self.l_tt.pack(side="left", padx=8)
        khung = KhungCuon(self)
        khung.pack(fill="both", expand=True)
        self.cuon = khung
        than = ttk.Frame(khung.trong, padding=(20, 14))
        than.pack(fill="x")
        self._tieu_de(than, "1. Nhập danh sách")
        h = ttk.Frame(than)
        h.pack(fill="x")
        ttk.Button(h, text="Chọn file học viên", style="Tai.TButton",
                   command=lambda: app.thu(self.chon_va_mo)).pack(side="left")
        l_file = ttk.Label(h, text="")
        l_file.pack(side="left", padx=12)
        ttk.Button(h, text="Chọn cách chia nhóm…", style="Chu.TButton",
                   command=lambda: app.thu(app.chon_nhom)).pack(side="right")
        h = ttk.Frame(than)
        h.pack(fill="x", pady=(8, 0))
        l_goc = ttk.Label(h, foreground=MO)
        l_goc.pack(side="left")
        ttk.Button(h, text="Đổi thư mục…", style="Chu.TButton",
                   command=lambda: app.thu(self.chon_goc_va_mo)).pack(side="left", padx=8)

        def ghi_ten(*_):
            tep, goc = app.v_file.get(), app.v_goc.get()
            l_file.config(text=os.path.basename(tep) or "Chưa chọn file.", foreground=NAVY if tep else MO)
            l_goc.config(text=f"Thư mục hồ sơ: {os.path.normpath(goc)}" if goc else "Chưa chọn thư mục HO SO HUAN LUYEN.")
        app.v_file.trace_add("write", ghi_ten)
        app.v_goc.trace_add("write", ghi_ten)
        ghi_ten()

        f = self.phan = ttk.Frame(than)          # hiện khi đã mở file
        h = self._tieu_de(f, "2. Phân loại")
        ttk.Button(h, text="Kiểm tra trùng lặp học viên", style="Chu.TButton",
                   command=lambda: app.thu(self.xem_trung)).pack(side="right")
        self.l_loai = ttk.Label(f, justify="left")
        self.l_loai.pack(anchor="w")
        self.khung_tach = tk.Frame(f, bg="#FFF1D6", padx=14, pady=8)   # hiện khi có lớp quá sĩ số
        self.l_tach = tk.Label(self.khung_tach, bg="#FFF1D6", fg="#8A1010", justify="left", wraplength=880)
        self.l_tach.pack(anchor="w")
        self.khung_si_so = tk.Frame(self.khung_tach, bg="#FFF1D6")
        self.khung_si_so.pack(anchor="w", fill="x", pady=4)
        self.si_so = {}             # mã lớp -> ô gõ sĩ số
        ttk.Button(self.khung_tach, text="Tách lớp theo sĩ số trên", style="Nho.TButton",
                   command=lambda: app.thu(self.tach_lop)).pack(anchor="w")
        h = self._tieu_de(f, "3. Đối chiếu lịch đã học")
        ttk.Button(h, text="Nhập buổi đã học…", style="Chu.TButton",
                   command=lambda: app.thu(self.nhap_buoi)).pack(side="right")
        ttk.Button(h, text="Chép lịch từ quyết định cũ…", style="Chu.TButton",
                   command=lambda: app.thu(self.chep_lich)).pack(side="right", padx=8)
        h = ttk.Frame(f)
        h.pack(fill="x", pady=(0, 8))
        ttk.Label(h, text="Công ty").pack(side="left")
        self.v_cty = tk.StringVar()
        ttk.Entry(h, textvariable=self.v_cty, width=60).pack(side="left", padx=8)
        ttk.Label(h, text="Số GCT").pack(side="left", padx=(12, 0))
        self.v_gct = tk.StringVar()
        self.v_gct.trace_add("write", lambda *_: self._cu())
        ttk.Entry(h, textvariable=self.v_gct, width=22).pack(side="left", padx=8)
        h = ttk.Frame(f)
        h.pack(fill="x", pady=(0, 8))
        ttk.Label(h, text="Địa chỉ công ty (in vào sổ theo dõi NĐ25)").pack(side="left")
        self.v_dc = tk.StringVar()
        self.v_dc.trace_add("write", lambda *_: self._cu())
        ttk.Entry(h, textvariable=self.v_dc, width=80).pack(side="left", padx=8)
        h = ttk.Frame(f)
        h.pack(fill="x", pady=(0, 8))
        ttk.Label(h, text="Người phụ trách").pack(side="left")
        self.v_pt = tk.StringVar()
        self.v_pt.trace_add("write", lambda *_: self._cu())
        OGoiY(h, self.v_pt, lambda: app.dm.lay("phu_trach"), 1, lambda x: app.dm.them("phu_trach", x), 34).pack(
            side="left", padx=8)
        ttk.Button(h, text="Sửa danh sách giảng viên, nội dung, người phụ trách…", style="Chu.TButton",
                   command=lambda: app.thu(self.sua_danh_muc)).pack(side="right")
        self.bang = ttk.Frame(f)
        self.bang.pack(fill="x")
        self.l_trung = tk.Label(f, bg="#FFF1D6", fg="#8A1010", justify="left", anchor="w", padx=14, pady=8,
                                wraplength=1060)       # học viên học hai lớp trùng ngày, hiện ngay khi nhập ngày
        self._tieu_de(f, "4. Chứng nhận và thẻ an toàn")
        self.khung_qd = ttk.Frame(f)
        self.khung_qd.pack(fill="x")
        self.khung_the = ttk.Frame(f)             # file thẻ app nhận dạng được: nhóm 3, điện
        self.khung_the.pack(fill="x")
        self.nd_the, self.cty_the, self.hen_the = {}, None, None
        self.n_file = ttk.Button(f, style="Chu.TButton", command=self.an_hien_file)
        self.n_file.pack(anchor="w", pady=(6, 0))
        self.khung_file = ttk.Frame(f)
        h = self._tieu_de(f, "5. Nơi lưu file quyết định, sổ theo dõi")
        self.n_chung = ttk.Button(h, text="Lưu tất cả vào một thư mục…", style="Chu.TButton",
                                  command=lambda: app.thu(lambda: self.chon_kq(self.nghi_dinh())))
        self.khung_kq = ttk.Frame(f)
        self.khung_kq.pack(fill="x")
        self.v_gop = tk.BooleanVar(value=bool(app._doc_cai_dat().get("gop_nhom3")))     # nhớ lựa chọn lần trước
        self.o_gop = ttk.Checkbutton(f, text="Gộp các nội dung nhóm 3 vào một sheet sổ theo dõi cấp thẻ",
                                     variable=self.v_gop,
                                     command=lambda: app._luu_cai_dat(gop_nhom3=self.v_gop.get()))
        self.v_msnv = tk.BooleanVar(value=bool(app._doc_cai_dat().get("cot_msnv")))
        self.o_msnv = ttk.Checkbutton(f, text="Thêm cột MSNV vào sổ theo dõi, giữa cột STT và cột Họ tên",
                                      variable=self.v_msnv,
                                      command=lambda: app._luu_cai_dat(cot_msnv=self.v_msnv.get()))
        self.goi_ngay, self.goi_so, self.o_goi = "", {}, None      # đề xuất: ngày chung, số từng loại
        self.da_dung, self.o_so, self.goc_quet, self.luot_quet = {}, {}, None, 0   # số đã dùng, quét từ thư mục
        self.v_ngay_qd = tk.StringVar()                            # một ngày cho mọi loại hồ sơ của công ty
        self.v_ngay_qd.trace_add("write", lambda *_: self._doi_ngay())
        self.bao = tk.Label(f, bg="#FFF1D6", fg="#8A1010", justify="left", anchor="w", padx=14, pady=10,
                            wraplength=1060)
        self.hop_so = ttk.Frame(f)                # hiện sau khi Kiểm tra
        ttk.Label(self.hop_so, text="Số sẽ cấp", font=(app.f, 13, "bold")).pack(anchor="w", pady=(8, 4))
        from .giao_dien import Bang
        self.b_so = Bang(self.hop_so, (("Số sẽ ghi", 170), ("Họ và tên", 240), ("Lớp", 90), ("Ngày học", 300),
                                       ("Ngày ký", 110), ("Ghi chú", 180)), 8)
        self.b_so.pack(fill="x")
        def viet_hoa(*_):          # tên công ty luôn viết hoa
            s = self.v_cty.get()
            if s != s.upper():
                self.v_cty.set(s.upper())
            self._cu()
            self._hen_nhan_dang()
        self.v_cty.trace_add("write", viet_hoa)
        self._cu()

    def _tieu_de(self, cha, chu):
        h = ttk.Frame(cha)
        h.pack(fill="x", pady=(14, 4))
        ttk.Label(h, text=chu, font=(self.app.f, 14, "bold")).pack(side="left")
        return h

    def chon_va_mo(self):
        cu = self.app.v_file.get()
        self.app.v_file.set("")
        self.app.chon_file()
        if not self.app.v_file.get():          # bấm Hủy trong hộp chọn file
            self.app.v_file.set(cu)
        elif os.path.isdir(self.app.v_goc.get().strip()):
            self.app.mo()

    def chon_goc_va_mo(self):
        cu = self.app.v_goc.get()
        self.app.chon_goc()
        if self.app.v_goc.get() != cu and os.path.isfile(self.app.v_file.get().strip()):
            self.app.mo()

    def an_hien_file(self):
        self.hien_file = not self.hien_file
        self._doi_file_ghi()

    def chon_kq(self, nds):
        d = filedialog.askdirectory(
            parent=self, title="Thư mục lưu quyết định " + (TEN_ND[nds[0]] if len(nds) == 1 else "các loại hồ sơ"),
            initialdir=self.app.noi_luu.get(nds[0]) or self.app.v_goc.get() or None)
        if d:
            self.dat_kq(nds, os.path.normpath(d))

    def dat_kq(self, nds, d):
        """d trống: về thư mục tháng."""
        for nd in nds:
            if d:
                self.app.noi_luu[nd] = d
            else:
                self.app.noi_luu.pop(nd, None)
        self._ve_kq()
        self._quet_so()
        self._cu()

    def _hien_gop(self):
        """Ô gộp chỉ hiện khi nhóm 3 có từ hai nội dung."""
        if len({chuan(v.get()).lower() for v in self.noi_dung.values()} - {""}) > 1:
            self.o_gop.pack(anchor="w", pady=(6, 0), after=self.khung_kq)
        else:
            self.o_gop.pack_forget()

    def _ten_noi_luu(self, nd):
        ngay = doc_ngay(self.v_ngay_qd.get())
        return self.app.noi_luu.get(nd) or os.path.join(
            THU_MUC[nd], THANG[nd].format(t=f"{ngay.month:02d}" if ngay else "…"))

    def _ve_kq(self):
        """Mỗi loại hồ sơ một dòng: thư mục sẽ lưu quyết định."""
        for w in self.khung_kq.winfo_children():
            w.destroy()
        nds = self.nghi_dinh() if self.app.phien else []
        if len(nds) > 1:
            self.n_chung.pack(side="right")
        else:
            self.n_chung.pack_forget()
        for r, nd in enumerate(nds):
            rieng = nd in self.app.noi_luu
            ttk.Label(self.khung_kq, text=TEN_ND[nd]).grid(row=r, column=0, sticky="w", pady=3)
            ttk.Button(self.khung_kq, text="Chọn thư mục…", style="Nho.TButton",
                       command=lambda n=nd: self.app.thu(lambda: self.chon_kq([n]))).grid(row=r, column=1, padx=8, pady=3)
            ttk.Label(self.khung_kq, text=self._ten_noi_luu(nd) + ("" if rieng else "  (mặc định)"), wraplength=640,
                      foreground=NAVY if rieng else MO).grid(row=r, column=2, sticky="w")
            if rieng:
                ttk.Button(self.khung_kq, text="Về mặc định", style="Chu.TButton",
                           command=lambda n=nd: self.dat_kq([n], "")).grid(row=r, column=3, padx=8)

    def nghi_dinh(self):
        return [n for n in TEN_ND if any(l.nghi_dinh == n for l in self.app.phien.bo.lop)]

    # ---------- hiện dữ liệu ----------
    def ve(self):
        p = self.app.phien
        if not p:
            return
        if not self.phan.winfo_manager():
            self.phan.pack(fill="x")
            self.duoi.pack(side="bottom", fill="x", before=self.cuon)
        moi_file = self.tep != p.file_nhap
        self.tep = p.file_nhap
        bo = p.bo
        self.v_cty.set(bo.cong_ty)
        self.v_gct.set(bo.gct)
        self.v_dc.set(bo.dia_chi)
        self.v_pt.set(bo.phu_trach)
        for w in self.bang.winfo_children():
            w.destroy()
        for c, (chu, rong) in enumerate((("Lớp", 0), ("Nội dung", 2), ("Số người", 0), ("Huấn luyện", 0),
                                         ("Ngày đã học", 3), ("Giảng viên (tối đa 3)", 2))):
            tk.Label(self.bang, text=chu, bg=NHAT, fg=NAVY, anchor="w", padx=8, pady=6).grid(
                row=0, column=c, sticky="we")
            self.bang.columnconfigure(c, weight=rong)
        self.hang, self.loai, self.noi_dung = [], {}, {}
        dm = self.app.dm
        for r, l in enumerate(bo.lop, 1):
            co_buoi = any(l.ma in b.lop for b in bo.buoi)
            vn = tk.StringVar(value="theo sheet BUỔI HỌC" if co_buoi else rut_gon(l.ngay))
            vg = tk.StringVar(value=", ".join(l.giang_vien))
            for c, chu in enumerate((l.ma, l.noi_dung or l.doi_tuong_scc or TEN_ND[l.nghi_dinh],
                                     sum(l.ma in h.lop for h in bo.hoc_vien))):
                if c == 1 and l.nghi_dinh == "44" and l.nhom == 3:      # nội dung nhóm 3: chọn hoặc gõ tay
                    nd = self.noi_dung[l.ma] = tk.StringVar(value=l.noi_dung)
                    nd.trace_add("write", lambda *_: (self._hien_gop(), self._cu()))
                    OGoiY(self.bang, nd, lambda: dm.lay("noi_dung"), 1, lambda x: dm.them("noi_dung", x), 22).grid(
                        row=r, column=c, sticky="we", padx=4, pady=3)
                else:
                    ttk.Label(self.bang, text=chu, wraplength=200).grid(row=r, column=c, sticky="w", padx=8, pady=3)
            self._o_loai(r, l)
            h = ttk.Frame(self.bang)
            h.grid(row=r, column=4, sticky="we", padx=4, pady=3)
            ttk.Button(h, text="Lịch", style="Nho.TButton", state="disabled" if co_buoi else "normal",
                       command=lambda v=vn, m=l.ma: self.app.thu(
                           lambda: chon_vao(self, self.app.cfg, v, ban=self._ngay_ban(m)))).pack(side="right")
            ttk.Entry(h, textvariable=vn, width=22, state="disabled" if co_buoi else "normal").pack(
                side="left", fill="x", expand=True, padx=(0, 4))
            OGoiY(self.bang, vg, self.app._giang_vien, 3, lambda x: dm.them("giang_vien", x), 22).grid(
                row=r, column=5, sticky="we", padx=4, pady=3)
            vg.trace_add("write", lambda *_: self._cu())
            vn.trace_add("write", lambda *_: (self._bao_trung_ngay(), self._de_xuat_ngay(), self._cu()))
            self.hang.append((l, co_buoi, vn, vg))
        self._hien_gop()
        if any(h.msnv for h in bo.hoc_vien):        # danh sách không có MSNV thì không hỏi
            self.o_msnv.pack(anchor="w", pady=(6, 0), after=self.khung_kq)
        else:
            self.o_msnv.pack_forget()
        self.hv_chung = hoc_vien_chung(bo)
        self._bao_trung_ngay()
        if moi_file:
            self.the, self.so_chon, self.hien_file, self.cty_the = {}, {}, False, None
            self.goi_ngay, self.goi_so, self.qd, self.o_goi = "", {}, {}, None
            self.v_ngay_qd.set(_ngay(next((n for _, n in bo.so_qd.values() if n), None)))
        for w in self.khung_qd.winfo_children():
            w.destroy()
        ttk.Label(self.khung_qd, text="Ngày quyết định").grid(row=0, column=0, sticky="w", pady=3)
        h = ttk.Frame(self.khung_qd)
        h.grid(row=0, column=1, sticky="w", padx=8)
        ttk.Entry(h, textvariable=self.v_ngay_qd, width=14).pack(side="left")
        ttk.Button(h, text="Lịch", style="Nho.TButton", command=lambda: self.app.thu(
            lambda: chon_vao(self, self.app.cfg, self.v_ngay_qd, nhieu=False))).pack(side="left", padx=4)
        self.o_goi = ttk.Frame(h)
        self.o_goi.pack(side="left", padx=8)
        cu_qd = {} if moi_file else {k: v.get() for k, v in self.qd.items()}
        self.qd, self.o_so = {}, {}
        for r, nd in enumerate(self.nghi_dinh(), 1):
            stt = (bo.so_qd.get(nd) or ("", None))[0]
            v = self.qd[nd] = tk.StringVar(value=str(stt or cu_qd.get(nd, "")))
            ttk.Label(self.khung_qd, text=f"Số quyết định {TEN_ND[nd]}").grid(row=r, column=0, sticky="w", pady=3)
            h = ttk.Frame(self.khung_qd)
            h.grid(row=r, column=1, sticky="w", padx=8, pady=3)
            ttk.Entry(h, textvariable=v, width=14).pack(side="left")
            self.o_so[nd] = ttk.Label(h, wraplength=640)
            self.o_so[nd].pack(side="left", padx=12)
            v.trace_add("write", lambda *_, x=nd: (self._ve_goi_so(x), self._cu()))
        if moi_file or self.goc_quet != p.goc:
            self._quet_so()
        self._de_xuat_ngay()
        self._doi_file_ghi()
        self._hen_nhan_dang(1)
        self._ve_kq()
        self._ve_loai()
        self._goi_y()
        self._cu()

    def _o_loai(self, r, l):
        """Hai ô đánh dấu Lần đầu / Định kỳ, mỗi lớp chỉ một."""
        v = self.loai[l.ma] = tk.StringVar(value=l.loai)
        h = ttk.Frame(self.bang)
        h.grid(row=r, column=3, sticky="w", padx=4)
        o = {}

        def bam(loai):
            v.set(loai)
            for k, b in o.items():
                b.set(k == loai)
            self._cu()
        for loai in ("Lần đầu", "Định kỳ"):
            o[loai] = tk.BooleanVar(value=l.loai == loai)
            ttk.Checkbutton(h, text=loai, variable=o[loai], command=lambda x=loai: bam(x)).pack(side="left", padx=4)

    def _ve_loai(self):
        bo, dong = self.app.phien.bo, []
        for nd in self.nghi_dinh():
            ma = {l.ma for l in bo.lop if l.nghi_dinh == nd}
            dong.append(f"{TEN_ND[nd]}: {len(ma)} lớp, {sum(bool(ma & set(h.lop)) for h in bo.hoc_vien)} người")
        self.l_loai.config(text="\n".join(dong))
        self._ve_tach()

    def _ve_tach(self):
        ds = self.app.phien.de_xuat_tach()
        for w in self.khung_si_so.winfo_children():
            w.destroy()
        self.si_so = {}
        if not ds:
            self.khung_tach.pack_forget()
            return
        chuan_, tran = self.app.cfg.get("si_so_ly_thuyet", 120), self.app.cfg.get("si_so_toi_da", 180)
        self.l_tach.config(text=f"Lớp quá {chuan_} học viên. Sửa sĩ số từng lớp nếu cần (tối đa {tran} người/lớp), "
                                "ví dụ 150, 150, 100. Gõ một số (như 150) để app chia đều.")
        for r, (l, phan) in enumerate(ds):
            v = self.si_so[l.ma] = tk.StringVar(value=", ".join(str(len(n)) for _, n in phan))
            tk.Label(self.khung_si_so, text=f"{l.ma} ({sum(len(n) for _, n in phan)} người):", bg="#FFF1D6").grid(
                row=r, column=0, sticky="w", pady=2)
            ttk.Entry(self.khung_si_so, textvariable=v, width=48).grid(row=r, column=1, sticky="w", padx=8, pady=2)
        self.khung_tach.pack(fill="x", pady=(6, 0), after=self.l_loai)

    def tach_lop(self):
        """Hỏi rồi tách; ngày, giảng viên đang gõ dở được giữ và chép sang lớp mới."""
        p = self.app.can_phien()
        chia = {ma: v.get() for ma, v in self.si_so.items()}
        ds = [(l, phan) for l, phan in p.de_xuat_tach(chia) if len(phan) > 1]
        if not ds:
            raise ValueError("Theo sĩ số đang gõ thì không lớp nào cần tách.")
        chuan_ = self.app.cfg.get("si_so_ly_thuyet", 120)
        hoi = "\n".join(f"• {l.ma}: " + ", ".join(f"{ma} {len(n)} người" for ma, n in phan) for l, phan in ds)
        if any(len(n) > chuan_ for _, phan in p.de_xuat_tach(chia) for _, n in phan):
            hoi += (f"\n\nLưu ý: có lớp trên {chuan_} người. Phụ lục IV Nghị định 44/2016 quy định lớp lý thuyết "
                    f"không quá {chuan_} người.")
        if not messagebox.askyesno("Tách lớp", f"{hoi}\n\nGhi vào {os.path.basename(p.file_nhap)}? "
                                   "Lớp mới chép ngày học, giảng viên của lớp gốc; kiểm tra lại sau khi tách. "
                                   "Trong file quyết định, mỗi lớp tách có sheet riêng.",
                                   parent=self):
            return
        o = (self.v_cty, self.v_gct, self.v_pt, self.v_dc)
        chung = [v.get() for v in o]
        cu = {l.ma: (vn.get(), vg.get(), self.loai[l.ma].get(), self.noi_dung.get(l.ma) and self.noi_dung[l.ma].get())
              for l, _, vn, vg in self.hang}
        goc = p.tach_lop(chia)
        self.app.lam_moi()
        for v, x in zip(o, chung):
            v.set(x)
        for r, (l, co_buoi, vn, vg) in enumerate(self.hang, 1):
            ngay, gv, loai, nd = cu[goc.get(l.ma, l.ma)]
            if not co_buoi:
                vn.set(ngay)
            vg.set(gv)
            if nd is not None:
                self.noi_dung[l.ma].set(nd)
            if loai != l.loai:          # ô đánh dấu chưa lưu
                l.loai = loai
                for w in self.bang.grid_slaves(row=r, column=3):
                    w.destroy()
                self._o_loai(r, l)

    # ---------- file thẻ an toàn (nhóm 3, điện) ----------
    def _hen_nhan_dang(self, cho=500):
        """Chờ gõ xong tên công ty rồi tìm file thẻ ở luồng riêng (thư mục có thể nằm trên Drive)."""
        if self.hen_the:
            self.after_cancel(self.hen_the)
        self.hen_the = self.after(cho, self._nhan_dang)

    def _nhan_dang(self):
        self.hen_the = None
        p = self.app.phien
        nds = [nd for nd in ("44", "62") if p and any(
            l.nghi_dinh == nd and (nd == "62" or l.nhom == 3) for l in p.bo.lop)]
        if not nds:
            self.nd_the = {}
            self._ve_the()
            return
        cty = chu_cong_ty(self.v_cty.get())
        if self.cty_the not in (None, cty):       # đổi công ty thì file chọn tay của công ty cũ không còn đúng
            self.the.clear()
        self.cty_the, kq = cty, []

        def tim():
            ra = {}
            for nd in nds:
                try:
                    ra[nd] = nhan_dang_the(p.goc, nd, cty) if cty else ("loi", "Nhập tên công ty để tìm file thẻ.", [])
                except Exception as e:
                    ra[nd] = ("loi", str(e), [])
            kq.append(ra)

        def cho():
            if not kq:
                self.after(80, cho)
            elif cty == self.cty_the and p is self.app.phien:
                self.nd_the = kq[0]
                self._ve_the()
        threading.Thread(target=tim, daemon=True).start()
        cho()

    def _ve_the(self):
        for w in self.khung_the.winfo_children():
            w.destroy()
        self.khung_the.configure(height=1)
        for r, nd in enumerate(self.nd_the):
            self._dong_the(r, nd)

    def _dong_the(self, r, nd):
        tt, p, ds = self.nd_the[nd]
        tay, moi = self.the.get(nd), "Tạo file thẻ mới cho công ty này"
        theo_ten = {os.path.basename(f): f for f in ds}
        if tay and tay != THE_MOI:
            theo_ten.setdefault(os.path.basename(tay), tay)
        ttk.Label(self.khung_the, text=f"File thẻ an toàn {'nhóm 3' if nd == '44' else 'điện'}").grid(
            row=r, column=0, sticky="w", pady=3)
        file_ = tay or (p if tt == "co" else THE_MOI if tt == "moi" else "")
        v = tk.StringVar(value=moi if file_ == THE_MOI else os.path.basename(file_))
        cb = ttk.Combobox(self.khung_the, textvariable=v, state="readonly", width=48,
                          values=list(theo_ten) + ([] if tt == "co" else [moi]))
        cb.grid(row=r, column=1, padx=8)
        cb.bind("<MouseWheel>", lambda e: "break")

        def dat(f):
            if f is None or (tt == "co" and f == p):
                self.the.pop(nd, None)
            else:
                self.the[nd] = f
            self._cu()
            self._ve_the()
        cb.bind("<<ComboboxSelected>>", lambda e: dat(THE_MOI if v.get() == moi else theo_ten[v.get()]))
        ttk.Button(self.khung_the, text="Chọn file…", style="Nho.TButton",
                   command=lambda: self.app.thu(lambda: self.chon_file_ghi(nd, "the"))).grid(row=r, column=2)
        h = ttk.Frame(self.khung_the)
        h.grid(row=r, column=3, sticky="w", padx=8)
        if tay:
            chu, mau = "đã chọn tay", NAVY
            ttk.Button(h, text="Tự nhận dạng lại", style="Chu.TButton", command=lambda: dat(None)).pack(
                side="right", padx=8)
        else:
            chu, mau = {"co": ("tự nhận dạng theo tên công ty", MO), "moi": ("chưa có file, app sẽ tạo từ mẫu", MO),
                        "gan": ("có file tên gần giống, hãy chọn", "#B3261E"), "loi": (p, "#B3261E")}[tt]
        ttk.Label(h, text=chu, foreground=mau, wraplength=320).pack(side="left")

    def _ve_file(self):
        """Chọn file theo dõi cho từng loại hồ sơ; để trống thì app tự tìm."""
        bo, r = self.app.phien.bo, 0
        for nd in self.nghi_dinh():
            nhom = {l.nhom for l in bo.lop if l.nghi_dinh == nd}
            if nd == "62" or (nd == "44" and not nhom & {1, 2, 5, 6}):
                continue
            ds = self.so_chon.get(nd, [])
            ttk.Label(self.khung_file, text=f"File theo dõi cấp chứng nhận {TEN_ND[nd]}").grid(
                row=r, column=0, sticky="w", pady=3)
            h = ttk.Frame(self.khung_file)
            h.grid(row=r, column=1, sticky="w", padx=8, pady=3)
            self.app._nut(h, "Chọn…", lambda n=nd: self.chon_file_ghi(n, "so"))
            if ds:
                self.app._nut(h, "Bỏ chọn", lambda n=nd: self.bo_file_ghi(n))
            ttk.Label(h, text=", ".join(os.path.basename(x) for x in ds) or "app tự tìm",
                      foreground=NAVY if ds else MO, wraplength=640).pack(side="left")
            r += 1

    def chon_file_ghi(self, nd, kieu):
        dau = self.app.v_goc.get().strip()
        tuy = dict(parent=self, filetypes=[("Excel", "*.xlsx")], initialdir=dau if os.path.isdir(dau) else None)
        if kieu == "so":
            ds = filedialog.askopenfilenames(title=f"File theo dõi {TEN_ND[nd]} (chọn được nhiều file)", **tuy)
            if not ds:
                return
            self.so_chon[nd] = [os.path.normpath(x) for x in ds]
        else:
            f = filedialog.askopenfilename(title=f"File thẻ an toàn {TEN_ND[nd]} của công ty", **tuy)
            if not f:
                return
            self.the[nd] = os.path.normpath(f)
            self._ve_the()
        self._doi_file_ghi()

    def bo_file_ghi(self, nd):
        self.so_chon.pop(nd, None)
        self._doi_file_ghi()

    def _doi_file_ghi(self):
        """Vẽ lại phần chọn file; đã chọn file thì luôn mở ra cho thấy."""
        for w in self.khung_file.winfo_children():
            w.destroy()
        mo = self.hien_file or bool(self.so_chon)
        self.n_file.config(text=("▾ " if mo else "▸ ") + "File theo dõi cấp chứng nhận"
                                + ("" if mo else " (app tự tìm)"))
        if mo:
            self._ve_file()
            self.khung_file.pack(fill="x", after=self.n_file)
        else:
            self.khung_file.pack_forget()
        self._cu()

    def _ngay_cua_lop(self):
        """{mã lớp: [ngày học đang ghi trên trang]}; rỗng khi chưa nhập hoặc gõ dở."""
        return {l.ma: [b.ngay for b in self.app.phien.bo.buoi if l.ma in b.lop and b.trang_thai != "Hủy"]
                if co_buoi else doc_cac_ngay(vn.get()) or [] for l, co_buoi, vn, _ in self.hang}

    def _ngay_cuoi(self):
        """Ngày học cuối cùng của tất cả các lớp; None khi còn lớp chưa có ngày."""
        ds = self._ngay_cua_lop().values()
        return max(map(max, ds)) if ds and all(ds) else None

    def _bao_trung_ngay(self):
        """Báo ngay khi một học viên có hai lớp cùng ngày. Chỉ nhắc: học hai buổi khác giờ trong ngày là được."""
        ngay, dong = self._ngay_cua_lop(), []
        for (a, b), ten in self.hv_chung.items():
            chung = set(ngay.get(a, ())) & set(ngay.get(b, ()))
            if chung:
                dong.append(f"• {vai_ten(ten)}: lớp {a} và {b} cùng ngày {rut_gon(chung)}")
        if dong:
            self.l_trung.config(text="Học viên trùng ngày học giữa các lớp (chỉ nhắc, vẫn tạo được hồ sơ):\n"
                                + "\n".join(dong[:8]) + (f"\n… và {len(dong) - 8} trường hợp khác" if len(dong) > 8 else ""))
            self.l_trung.pack(fill="x", pady=(8, 0), after=self.bang)
        else:
            self.l_trung.pack_forget()

    def _ngay_ban(self, ma):
        """{ngày: 'ai học lớp nào'}: những ngày học viên của lớp này đã có lớp khác, để tô trên lịch."""
        ngay, ban = self._ngay_cua_lop(), {}
        for cap, ten in self.hv_chung.items():
            if ma in cap:
                khac = cap[1] if cap[0] == ma else cap[0]
                for d in set(ngay.get(khac, ())):
                    ban.setdefault(d, []).append(f"{vai_ten(ten, 2)} học lớp {khac}")
        return {d: "; ".join(x) for d, x in ban.items()}

    def _de_xuat_ngay(self):
        """Đề xuất ngày quyết định theo ngày học. Ngày người dùng tự gõ, hoặc có sẵn trong file, thì giữ."""
        cuoi, cu, dang = self._ngay_cuoi(), self.goi_ngay, self.v_ngay_qd.get()
        self.goi_ngay = _ngay(ngay_quyet_dinh([cuoi], self.app.cfg)) if cuoi else ""
        if dang.strip() in ("", cu) and dang != self.goi_ngay:
            self.v_ngay_qd.set(self.goi_ngay)     # ô đổi thì _doi_ngay vẽ lại lời nhắc
        else:
            self._doi_ngay()

    def _doi_ngay(self):
        if self.o_goi:                            # chưa có khi đang mở file mới
            self._ve_goi_ngay()
            self._goi_y()
            self._ve_kq()
        self._cu()

    def _ve_goi_ngay(self):
        h, goi = self.o_goi, self.goi_ngay
        for w in h.winfo_children():
            w.destroy()
        h.configure(width=1)
        d = doc_ngay(self.v_ngay_qd.get())
        nghi = la_ngay_nghi(d, self.app.cfg) if d else ""
        if nghi:
            ttk.Label(h, text=f"{nghi}, không dùng được", foreground="#B3261E").pack(side="left")
        elif not goi:
            ttk.Label(h, text="nhập đủ ngày học để app đề xuất ngày", foreground=MO).pack(side="left")
        elif d and _ngay(d) == goi:
            ttk.Label(h, text=f"app đề xuất, ngày học cuối là {_ngay(self._ngay_cuoi())}", foreground=MO).pack(
                side="left")
        nam = re.search(r"\b(20\d\d)$", os.path.basename(os.path.dirname(os.path.normpath(self.app.phien.goc))))
        if d and nam and int(nam[1]) != d.year:
            ttk.Label(h, text=f"Thư mục hồ sơ đang chọn là năm {nam[1]}", foreground="#B3261E").pack(
                side="left", padx=(8, 0))
        if goi and (not d or _ngay(d) != goi):
            ttk.Button(h, text=f"Dùng ngày đề xuất {goi}", style="Chu.TButton",
                       command=lambda: self.v_ngay_qd.set(goi)).pack(side="left", padx=(8 if nghi else 0, 0))

    def _quet_so(self):
        """Đọc số quyết định đã dùng trong thư mục từng loại, ở luồng riêng vì thư mục có thể nằm trên Drive."""
        p = self.app.phien
        if not p:
            return
        self.goc_quet, self.da_dung = p.goc, {}
        self.luot_quet += 1
        luot, nds, noi_luu, kq = self.luot_quet, self.nghi_dinh(), dict(self.app.noi_luu), []

        def tim():
            ra = {}
            for nd in nds:
                try:
                    ra[nd] = quet(p.goc, nd, noi_luu.get(nd))
                except OSError as e:
                    ra[nd] = str(e)
            kq.append(ra)

        def cho():
            if luot != self.luot_quet:
                return
            if not kq:
                self.after(80, cho)
                return
            self.da_dung = kq[0]
            self._goi_y()
        threading.Thread(target=tim, daemon=True).start()
        cho()

    def _goi_y(self):
        """Đề xuất số quyết định nối tiếp trong tháng của từng loại hồ sơ. Số người dùng tự gõ thì giữ."""
        if not self.app.phien:
            return
        d = doc_ngay(self.v_ngay_qd.get())
        for nd, v in self.qd.items():
            ds = self.da_dung.get(nd)
            if v.get().strip() in ("", self.goi_so.get(nd, "")):
                moi = self.goi_so[nd] = str(so_tiep(ds.get(d.month, ()))[0]) if d and isinstance(ds, dict) else ""
                if v.get() != moi:
                    v.set(moi)
            self._ve_goi_so(nd)

    def _ve_goi_so(self, nd):
        d, ds, so = doc_ngay(self.v_ngay_qd.get()), self.da_dung.get(nd), self.qd[nd].get().strip()
        mau = MO
        if ds is None:
            chu = "đang quét số đã dùng…"
        elif isinstance(ds, str):
            chu, mau = f"không quét được số đã dùng, hãy tự nhập: {ds}", "#B3261E"
        elif not d:
            chu = ""
        else:
            dung = ds.get(d.month, set())
            tiep, rieng = so_tiep(dung)
            chu = f"tháng {d.month:02d} đã dùng đến số {tiep - 1:02d}" if tiep > 1 else f"tháng {d.month:02d} chưa có số nào"
            if rieng:
                chu += f"; bỏ qua số đứng riêng {', '.join(map(str, rieng))}"
            trong_file = (self.app.phien.bo.so_qd.get(nd) or (None, None))
            cua_bo = trong_file[0] and str(trong_file[0]) == so and trong_file[1] and trong_file[1].month == d.month
            if so.isdigit() and int(so) in dung and not cua_bo:
                chu, mau = f"số {int(so):02d} đã dùng trong tháng {d.month:02d}, số tiếp theo là {tiep:02d}", "#B3261E"
        self.o_so[nd].config(text=chu, foreground=mau)

    def _cu(self):
        """Sửa bất cứ ô nào thì phải kiểm tra lại mới tạo được."""
        self.san_sang = False
        if hasattr(self, "n_tao"):
            self.n_tao.state(["disabled"])
            self.l_tt.config(text="Bấm Kiểm tra, xem số trước khi ghi.")
            self.b_so.dat([])
            self.hop_so.pack_forget()

    def _bao(self, dong):
        if dong:
            self.bao.config(text="\n".join(dong))
            self.bao.pack(fill="x", pady=(10, 0), **({"before": self.hop_so} if self.hop_so.winfo_manager() else {}))
        else:
            self.bao.pack_forget()

    def _cuon_toi_ket_qua(self):
        o = next((w for w in (self.bao, self.hop_so) if w.winfo_manager()), None)
        if o:
            self.update_idletasks()
            t = self.cuon.trong
            self.cuon.cv.yview_moveto(max(0, o.winfo_rooty() - t.winfo_rooty() - 8) / max(1, t.winfo_height()))

    def xem_trung(self):
        """Bảng học viên nghi trùng; người dùng tự quyết định và sửa trong file nhập."""
        p = self.app.can_phien()
        ds = tim_trung(p.bo)
        if not ds:
            messagebox.showinfo("Kiểm tra trùng lặp", f"Không thấy ai trùng trong {len(p.bo.hoc_vien)} học viên.",
                                parent=self)
            return
        from .giao_dien import Bang
        w = tk.Toplevel(self)
        w.title(f"Nghi trùng: {len(ds)} nhóm")
        w.geometry("1080x480")
        w.transient(self.app)
        ttk.Label(w, padding=(12, 10), wraplength=1040, foreground=MO,
                  text="Chỉ để nhắc, vẫn tạo được hồ sơ. Khác năm sinh thì không tính là trùng. App không tự gộp. Nếu "
                       f"trùng, sửa sheet HỌC VIÊN trong {os.path.basename(p.file_nhap)}, lưu, đóng Excel rồi chọn "
                       "lại file.").pack(anchor="w")
        b = Bang(w, (("Lý do", 260), ("Dòng", 60), ("Họ và tên", 220), ("Ngày sinh", 100), ("CCCD", 130),
                     ("MSNV", 90), ("Lớp", 190)), 14)
        b.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        b.dat([((ly if i == 0 else "", h.dong, h.ho_ten, chu_ngay_sinh(h.ngay_sinh), h.cccd, h.msnv,
                 ", ".join(h.lop)), "loi" if chac else "canhbao") for ly, chac, ng in ds for i, h in enumerate(ng)])
        w.bind("<Escape>", lambda e: w.destroy())
        self.hop_trung = w

    def sua_danh_muc(self):
        h = HopDanhMuc(self, self.app.dm)
        h.wait_visibility()
        h.grab_set()

    def chep_lich(self):
        """Điền ngày học, giảng viên từ quyết định cũ cho lớp học cùng đợt. Chưa lưu đến khi Kiểm tra."""
        tep = filedialog.askopenfilename(parent=self, title="Chọn file quyết định cũ (học cùng đợt)",
                                         filetypes=[("Excel", "*.xlsx")])
        if not tep:
            return
        chep, ghi_chu = ghep([l for l, co_buoi, _, _ in self.hang if not co_buoi], doc_lich_cu(tep))
        if not chep:
            raise ValueError("Không chép được lớp nào.\n" + "\n".join(ghi_chu[:15]))
        dong = [f"{ma}: {rut_gon(ngay)}" + (f" ({', '.join(gv)})" if gv else "") for ma, (ngay, gv) in chep.items()]
        if len(dong) > 15:
            dong = dong[:15] + [f"… và {len(dong) - 15} lớp nữa"]
        if ghi_chu:
            dong += ["", "Không chép:"] + ghi_chu[:10]
        if not messagebox.askyesno(
                "Chép lịch", "Chỉ chép khi học viên đã thật sự học cùng đợt với hồ sơ cũ.\n\n"
                             + "\n".join(dong) + "\n\nĐiền vào bảng lớp?", parent=self):
            return
        for l, _, vn, vg in self.hang:
            if l.ma in chep:
                ngay, gv = chep[l.ma]
                vn.set(rut_gon(ngay))
                if gv:
                    vg.set(", ".join(gv))
        self.l_tt.config(text=f"Đã điền {len(chep)} lớp. Dò lại rồi bấm Kiểm tra.")

    def nhap_buoi(self):
        """Mở hộp nhập buổi đã học, điền sẵn ngày đang gõ; ô khác đang gõ dở thì giữ lại."""
        self.app.can_phien()
        cty, gct, pt, dc = self.v_cty.get(), self.v_gct.get(), self.v_pt.get(), self.v_dc.get()
        cu = {l.ma: (co_buoi, vn.get(), vg.get()) for l, co_buoi, vn, vg in self.hang}
        cu_loai = {ma: v.get() for ma, v in self.loai.items()}
        cu_nd = {ma: v.get() for ma, v in self.noi_dung.items()}
        kq = self.app.nhap_da_hoc([(n, ma, g.split(",")[0].strip()) for ma, (co, n, g) in cu.items()
                                   if not co and n.strip()])
        if not kq:
            return
        self.v_cty.set(cty)
        self.v_gct.set(gct)
        self.v_pt.set(pt)
        self.v_dc.set(dc)
        for l, co_buoi, vn, vg in self.hang:
            if not co_buoi:
                vn.set(cu[l.ma][1])
            vg.set(cu[l.ma][2])
        for ma, v in self.noi_dung.items():
            v.set(cu_nd.get(ma, v.get()))
        # ô đánh dấu vừa bấm nhưng chưa lưu thì giữ lại
        for r, l in enumerate(self.app.phien.bo.lop, 1):
            if cu_loai.get(l.ma, l.loai) != l.loai:
                l.loai = cu_loai[l.ma]
                for w in self.bang.grid_slaves(row=r, column=3):
                    w.destroy()
                self._o_loai(r, l)
        self._bao(kq)

    # ---------- kiểm tra, tạo ----------
    def _thu_thap(self):
        p = self.app.can_phien()
        ngay_qd = doc_ngay(self.v_ngay_qd.get())
        if not ngay_qd:
            raise ValueError("Nhập Ngày quyết định dạng ngày/tháng/năm.")
        if nghi := la_ngay_nghi(ngay_qd, self.app.cfg):
            raise ValueError(f"Ngày quyết định {_ngay(ngay_qd)} là {nghi}. Chọn ngày khác.")
        so_qd = {}
        for nd, v in self.qd.items():
            if not v.get().strip().isdigit():
                raise ValueError(f"Nhập số quyết định {TEN_ND[nd]} (số thứ tự, ví dụ 25).")
            so_qd[nd] = (int(v.get()), ngay_qd)
        lop = {}
        for l, co_buoi, vn, vg in self.hang:
            # ô không sửa thì giữ nguyên ngày trong file (kể cả cột Từ ngày, Đến ngày)
            ngay = None if co_buoi or doc_cac_ngay(vn.get()) == sorted(l.ngay) else vn.get().strip()
            if ngay and not doc_cac_ngay(ngay):
                raise ValueError(f"Lớp {l.ma}: ngày học sai. Ví dụ 14,15,17/12/2026")
            gv = [chuan(x) for x in vg.get().split(",") if x.strip()]
            if len(gv) > 3:
                raise ValueError(f"Lớp {l.ma}: tối đa 3 giảng viên.")
            lop[l.ma] = (ngay, l.ngay_ky, gv, None, None, self.loai[l.ma].get(),
                        chuan(self.noi_dung[l.ma].get()) if l.ma in self.noi_dung else None)
        cty = chu_cong_ty(self.v_cty.get())
        if not cty:
            raise ValueError("Nhập tên công ty.")
        thong_tin = {"cong_ty": cty, "gct": chuan(self.v_gct.get()), "phu_trach": chuan(self.v_pt.get()),
                     "dia_chi": chuan(self.v_dc.get())}
        self.goi_so = {}          # số đã đem kiểm tra thì giữ, không tự nhảy sau khi tạo hồ sơ
        return p, thong_tin, so_qd, lop

    def kiem(self):
        p, ct, so_qd, lop = self._thu_thap()
        # gõ dở tên rồi rời ô thì nhắc, tránh in tên thiếu vào hồ sơ
        dm = self.app.dm
        la = [f"Lớp {ma}: giảng viên “{g}” chưa có trong danh sách, kiểm tra lại tên."
              for ma, x in lop.items() for g in x[2] if not dm.co("giang_vien", g)]
        nds, the, so_chon = self.nghi_dinh(), dict(self.the), dict(self.so_chon)
        noi_luu = dict(self.app.noi_luu)

        def viec():
            p.luu_thong_tin(ct, so_qd, lop)
            ok, ds = p.kiem_tra()
            muc, cb = [], []
            if ok:
                for nd in nds:
                    try:
                        m, c = p.xem_truoc(nd, None, the.get(nd), so_chon.get(nd), noi_luu.get(nd))
                    except Exception as e:
                        if getattr(e, "ung_vien", None):
                            return "the", nd, str(e)
                        raise
                    muc += m
                    cb += c
            return "xong", ok, ds, muc, cb

        def xong(kq):
            self.app.lam_moi()
            if kq[0] == "the":
                self._bao([kq[2], f"Chọn file ở dòng File thẻ an toàn {'nhóm 3' if kq[1] == '44' else 'điện'}, hoặc "
                                  "chọn Tạo file thẻ mới."])
                self._cuon_toi_ket_qua()
                return
            _, ok, ds, muc, cb = kq
            self._bao([("Lỗi: " if x.muc == "loi" else "Lưu ý: ") + x.thong_bao
                       for x in sorted(ds, key=lambda x: x.muc != "loi")] + [f"Lưu ý: {c}" for c in la + cb] +
                      [f"Lưu ý: {ds_[0].ho_ten} ghi ở {len(ds_)} dòng ({', '.join(str(h.dong) for h in ds_)}), cùng họ tên "
                       "và năm sinh. Nếu là một người thì gộp về một dòng."
                       for ly, _, ds_ in tim_trung(p.bo) if ly == "Cùng họ tên và năm sinh"])
            self.b_so.dat([((m.so_ghi, m.hv.ho_ten, m.lop.ma, ", ".join(_ngay(d) for d in m.ngay), _ngay(m.ky),
                             "đã có trong file, giữ số cũ" if m.da_co else ""), "") for m in muc])
            if muc:
                self.hop_so.pack(fill="x")
            self.san_sang = ok
            if ok:
                self.n_tao.state(["!disabled"])
            self.l_tt.config(text="Dò lại số, tên, ngày rồi bấm Ghi sổ và xuất hồ sơ." if ok else "Còn lỗi phải sửa.")
            self._cuon_toi_ket_qua()
        self.app.nen("Đang kiểm tra", viec, xong)

    def tao(self):
        p = self.app.can_phien()
        if not self.san_sang:
            raise ValueError("Bấm Kiểm tra trước.")
        self._lai = {n for n in self.nghi_dinh() if p.da_co_qd(n, self.app.noi_luu.get(n))}
        nds = self.nghi_dinh()
        nhom = {l.nhom for l in p.bo.lop if l.nghi_dinh == "44"}
        viec = [f"Quyết định {TEN_ND[n]} lưu vào: {self._ten_noi_luu(n)}" for n in nds]
        if nhom & {1, 2, 5, 6} or {"25", "SCC"} & set(nds):
            viec.append("Cập nhật file theo dõi cấp chứng nhận")
        if 3 in nhom or "62" in nds:
            viec.append("Cập nhật file thẻ an toàn của công ty")
        hoi = f"Hồ sơ {', '.join(TEN_ND[n] for n in nds)} của {p.bo.cong_ty}:\n\n" + "\n".join(f"• {x}" for x in viec)
        if self._lai:
            hoi += f"\n\nĐÃ CÓ hồ sơ {', '.join(TEN_ND[n] for n in self._lai)}: sẽ TẠO LẠI, sửa sổ theo dữ liệu " \
                   "mới, giữ số cũ. File cũ được sao lưu rồi ghi đè."
        if not messagebox.askyesno("Tạo hồ sơ", hoi, parent=self):
            return
        self._chay(self.nghi_dinh(), {}, [])

    def _chay(self, con_lai, can_cu, da):
        p = self.app.phien
        noi_luu, the, so_chon = dict(self.app.noi_luu), dict(self.the), dict(self.so_chon)
        gop, msnv = self.v_gop.get(), self.v_msnv.get()

        def viec():
            for i, nd in enumerate(con_lai):
                try:
                    da.append((nd, p.tao(nd, noi_luu.get(nd), None, the.get(nd), can_cu.get(nd),
                                        nd in self._lai, so_chon.get(nd), gop, msnv)))
                except CanChonCanCu as e:
                    return con_lai[i:], e, None
                except Exception as e:
                    return con_lai[i:], None, e
            return [], None, None

        def xong(kq):
            con, hoi, loi = kq
            if hoi is not None:
                from .giao_dien import HopThoai
                h = HopThoai(self.app, "Chọn căn cứ pháp lý sơ cấp cứu",
                             [("ma", str(hoi)[:80], "", [x["ma"] for x in self.app.cfg["can_cu_scc"]])], "Tạo hồ sơ")
                if h.kq and h.kq["ma"]:
                    self._chay(con, dict(can_cu, **{con[0]: h.kq["ma"]}), da)
                    return
                loi = "Chưa chọn căn cứ pháp lý."
            self.app.lam_moi()
            self._ket_qua(da, con, loi)
        self.app.nen("Đang tạo hồ sơ", viec, xong)

    def _ket_qua(self, da, con, loi):
        chu = []
        for nd, kq in da:
            chu += [f"ĐÃ TẠO {TEN_ND[nd]}:"] + [f"  • {x}" for x in kq["da_ghi"]] + \
                   [f"  ! {x}" for x in kq["canh_bao"]]
        if loi:
            chu += ["", f"CHƯA TẠO {', '.join(TEN_ND[n] for n in con)}: {loi}"]
        if da:
            chu += ["", "Việc còn lại: mở sổ theo dõi bấm Update; in thử; ký, đóng dấu."]
        if da:
            self._quet_so()
        self._bao(chu)
        self._cuon_toi_ket_qua()
        self.l_tt.config(text="Đã tạo xong." if not loi else "Chưa tạo đủ.")
