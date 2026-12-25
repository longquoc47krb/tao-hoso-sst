"""Trang Làm nhanh: chọn file, ghi ngày học và giảng viên theo lớp, số quyết định, một nút tạo cho cả bộ."""
import os
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from . import phien as P
from .co_ban import chuan, doc_cac_ngay, doc_ngay
from .lich_xem import MO, NAVY, KhungCuon, KhungTai
from .quyet_dinh import CanChonCanCu

TEN_ND = {"44": "ATVSLĐ (NĐ 44)", "25": "Hóa chất (NĐ 25)", "62": "An toàn điện (NĐ 62)", "SCC": "Sơ cấp cứu"}


def _ngay(d):
    return f"{d:%d/%m/%Y}" if d else ""


def goi_y_so(lich_su, ngay):
    """Số quyết định lớn nhất đã tạo trong tháng đó (theo lịch sử trên máy)."""
    lon = 0
    for b in P.doc_lich_su(lich_su).get("bo", []):
        stt, _, ng = b.get("quyet_dinh", "").partition(" ngày ")
        d = doc_ngay(ng)
        if d and stt.isdigit() and (d.year, d.month) == (ngay.year, ngay.month):
            lon = max(lon, int(stt))
    return lon


class LamNhanh(ttk.Frame):
    def __init__(self, cha, app):
        super().__init__(cha)
        self.app = app
        self.tep = None            # file đang hiện trên trang
        self.hang, self.qd, self.the = [], {}, {}
        self.san_sang = False
        khung = KhungCuon(self)
        khung.pack(fill="both", expand=True)
        self.cuon = khung
        t = khung.trong

        hero = tk.Frame(t, bg=NAVY, padx=20, pady=12)
        hero.pack(fill="x")
        KhungTai(hero, app.v_file, lambda: app.thu(self.chon_va_mo)).pack(fill="x")
        than = ttk.Frame(t, padding=(20, 12))
        than.pack(fill="x")
        h = ttk.Frame(than)
        h.pack(fill="x")
        ttk.Label(h, text="Thư mục HO SO HUAN LUYEN").pack(side="left")
        ttk.Entry(h, textvariable=app.v_goc).pack(side="left", fill="x", expand=True, padx=8)
        app._nut(h, "Chọn…", app.chon_goc)
        app._nut(h, "Mở file", app.mo, True)

        self.phan = ttk.Frame(than)          # hiện khi đã mở file
        self.l_trong = ttk.Label(than, foreground=MO, text="Chọn thư mục của năm một lần, rồi chọn file danh sách "
                                                           "học viên. App tự gom thành lớp.")
        self.l_trong.pack(anchor="w", pady=12)
        f = self.phan
        self._tieu_de(f, "1. Ngày học và giảng viên")
        ttk.Label(f, foreground=MO, text="Ghi đúng ngày lớp đã học thật (14,15,17/12/2026 hoặc 14-16/12/2026). Nhiều "
                                         "giảng viên thì cách nhau bằng dấu phẩy, tối đa 3.").pack(anchor="w")
        h = ttk.Frame(f)
        h.pack(fill="x", pady=8)
        ttk.Label(h, text="Tên công ty").pack(side="left")
        self.v_cty = tk.StringVar()
        ttk.Entry(h, textvariable=self.v_cty, width=60).pack(side="left", padx=8)
        self.bang = ttk.Frame(f)
        self.bang.pack(fill="x")
        h = ttk.Frame(f)
        h.pack(fill="x", pady=(8, 0))
        app._nut(h, "Nhập buổi đã học…", self.nhap_buoi)
        ttk.Label(h, foreground=MO, text="Dùng khi các lớp học tập trung nhiều ngày, học chung buổi hoặc cần tính "
                                         "đủ giờ.").pack(side="left")
        self._tieu_de(f, "2. Quyết định")
        self.khung_qd = ttk.Frame(f)
        self.khung_qd.pack(fill="x")
        self.v_ngay_qd = tk.StringVar()
        self.v_ngay_qd.trace_add("write", lambda *_: (self._goi_y(), self._cu()))
        h = ttk.Frame(f)
        h.pack(fill="x", pady=10)
        app._nut(h, "Kiểm tra", self.kiem, True)
        self.n_tao = app._nut(h, "Tạo hồ sơ", self.tao, True)
        self.l_tt = ttk.Label(h, text="")
        self.l_tt.pack(side="left", padx=8)
        self.bao = tk.Label(f, bg="#FFF1D6", fg="#8A1010", justify="left", anchor="w", padx=14, pady=10,
                            wraplength=1060)
        self.hop_so = ttk.Frame(f)
        self.hop_so.pack(fill="x")
        ttk.Label(self.hop_so, text="Số sẽ cấp", font=(app.f, 13, "bold")).pack(anchor="w", pady=(8, 4))
        from .giao_dien import Bang
        self.b_so = Bang(self.hop_so, (("Số sẽ ghi", 170), ("Họ và tên", 240), ("Lớp", 90), ("Ngày học", 300),
                                       ("Ngày ký", 110), ("Ghi chú", 180)), 8)
        self.b_so.pack(fill="x")
        ttk.Button(self.hop_so, text="Đổi thư mục lưu file in…", command=lambda: app.thu(self.chon_kq)).pack(
            anchor="w", pady=8)
        self.l_kq = ttk.Label(self.hop_so, foreground=MO)
        self.l_kq.pack(anchor="w")
        self.v_cty.trace_add("write", lambda *_: self._cu())
        self._cu()

    def _tieu_de(self, cha, chu):
        ttk.Label(cha, text=chu, font=(self.app.f, 15, "bold")).pack(anchor="w", pady=(10, 4))

    def chon_va_mo(self):
        cu = self.app.v_file.get()
        self.app.chon_file()
        if self.app.v_file.get() != cu and os.path.isdir(self.app.v_goc.get().strip()):
            self.app.mo()

    def chon_kq(self):
        d = filedialog.askdirectory(parent=self, title="Thư mục lưu file in (app tạo thư mục con)")
        if d:
            self.app.v_kq.set(os.path.normpath(d))
            self.l_kq.config(text=f"File in lưu vào: {self.app.v_kq.get()}")

    def nghi_dinh(self):
        return [n for n in TEN_ND if any(l.nghi_dinh == n for l in self.app.phien.bo.lop)]

    # ---------- hiện dữ liệu ----------
    def ve(self):
        p = self.app.phien
        if not p:
            return
        if not self.phan.winfo_ismapped():
            self.l_trong.pack_forget()
            self.phan.pack(fill="x")
        moi_file = self.tep != p.file_nhap
        self.tep = p.file_nhap
        bo = p.bo
        self.v_cty.set(bo.cong_ty)
        for w in self.bang.winfo_children():
            w.destroy()
        for c, (chu, rong) in enumerate((("Lớp", 0), ("Nội dung", 1), ("Số người", 0), ("Các ngày đã học", 2),
                                         ("Giảng viên", 2))):
            tk.Label(self.bang, text=chu, bg=NAVY, fg="white", anchor="w", padx=8, pady=6).grid(
                row=0, column=c, sticky="we")
            self.bang.columnconfigure(c, weight=rong)
        self.hang = []
        ds_gv = self.app._giang_vien()
        for r, l in enumerate(bo.lop, 1):
            co_buoi = any(l.ma in b.lop for b in bo.buoi)
            vn = tk.StringVar(value="theo sheet BUỔI HỌC" if co_buoi else ", ".join(_ngay(d) for d in l.ngay))
            vg = tk.StringVar(value=", ".join(l.giang_vien))
            for c, chu in enumerate((l.ma, l.noi_dung or l.doi_tuong_scc or TEN_ND[l.nghi_dinh],
                                     sum(l.ma in h.lop for h in bo.hoc_vien))):
                ttk.Label(self.bang, text=chu, wraplength=260).grid(row=r, column=c, sticky="w", padx=8, pady=3)
            e = ttk.Entry(self.bang, textvariable=vn, width=28, state="disabled" if co_buoi else "normal")
            e.grid(row=r, column=3, sticky="we", padx=4, pady=3)
            cb = ttk.Combobox(self.bang, textvariable=vg, values=ds_gv, width=30)
            cb.grid(row=r, column=4, sticky="we", padx=4, pady=3)
            # chọn thêm trong danh sách thì nối vào, không thay người đã ghi
            cu = [vg.get()]
            cb.bind("<<ComboboxSelected>>", lambda ev, v=vg, c=cu: v.set(", ".join(dict.fromkeys(
                [x.strip() for x in c[0].split(",") if x.strip()] + [v.get()]))))
            vg.trace_add("write", lambda *_: self._cu())
            vn.trace_add("write", lambda *_: self._cu())
            cb.bind("<Button-1>", lambda ev, v=vg, c=cu: c.__setitem__(0, v.get()), add="+")
            self.hang.append((l, co_buoi, vn, vg))
        if moi_file:
            self.the = {}
            self.v_ngay_qd.set(_ngay(next((n for _, n in bo.so_qd.values() if n), None)))
        for w in self.khung_qd.winfo_children():
            w.destroy()
        ttk.Label(self.khung_qd, text="Ngày quyết định").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(self.khung_qd, textvariable=self.v_ngay_qd, width=14).grid(row=0, column=1, sticky="w", padx=8)
        cu_qd = {} if moi_file else {k: v.get() for k, v in self.qd.items()}
        self.qd = {}
        for r, nd in enumerate(self.nghi_dinh(), 1):
            stt = (bo.so_qd.get(nd) or ("", None))[0]
            v = self.qd[nd] = tk.StringVar(value=str(stt or cu_qd.get(nd, "")))
            ttk.Label(self.khung_qd, text=f"Số quyết định {TEN_ND[nd]}").grid(row=r, column=0, sticky="w", pady=3)
            ttk.Entry(self.khung_qd, textvariable=v, width=14).grid(row=r, column=1, sticky="w", padx=8, pady=3)
            v.trace_add("write", lambda *_: self._cu())
        self.l_kq.config(text=f"File in lưu vào: {self.app.v_kq.get()}")
        self._goi_y()
        self._cu()

    def _goi_y(self):
        d = doc_ngay(self.v_ngay_qd.get())
        if not (d and self.app.phien):
            return
        so = max([goi_y_so(self.app.lich_su, d)] + [int(v.get()) for v in self.qd.values() if v.get().isdigit()])
        for v in self.qd.values():
            if not v.get():
                so += 1
                v.set(str(so))

    def _cu(self):
        """Sửa bất cứ ô nào thì phải kiểm tra lại mới tạo được."""
        self.san_sang = False
        if hasattr(self, "n_tao"):
            self.n_tao.state(["disabled"])
            self.l_tt.config(text="Bấm Kiểm tra trước khi tạo.")
            self.b_so.dat([])

    def _bao(self, dong):
        if dong:
            them = len(dong) - 15
            self.bao.config(text="\n".join(dong[:15] + ([f"… và {them} dòng nữa (bật Hiện các bước chi tiết để xem đủ)."] if them > 0 else [])))
            self.bao.pack(fill="x", pady=(0, 8), before=self.hop_so)
        else:
            self.bao.pack_forget()

    def nhap_buoi(self):
        """Mở hộp nhập buổi đã học, điền sẵn ngày đang gõ; ô khác đang gõ dở thì giữ lại."""
        self.app.can_phien()
        cty = self.v_cty.get()
        cu = {l.ma: (co_buoi, vn.get(), vg.get()) for l, co_buoi, vn, vg in self.hang}
        kq = self.app.nhap_da_hoc([(n, ma, g.split(",")[0].strip()) for ma, (co, n, g) in cu.items()
                                   if not co and n.strip()])
        if not kq:
            return
        self.v_cty.set(cty)
        for l, co_buoi, vn, vg in self.hang:
            if not co_buoi:
                vn.set(cu[l.ma][1])
            vg.set(cu[l.ma][2])
        self._bao(kq)

    # ---------- kiểm tra, tạo ----------
    def _thu_thap(self):
        p = self.app.can_phien()
        ngay_qd = doc_ngay(self.v_ngay_qd.get())
        if not ngay_qd:
            raise ValueError("Nhập Ngày quyết định dạng ngày/tháng/năm.")
        so_qd = {}
        for nd, v in self.qd.items():
            if not v.get().strip().isdigit():
                raise ValueError(f"Nhập số quyết định {TEN_ND[nd]} (số thứ tự, ví dụ 25).")
            so_qd[nd] = (int(v.get()), ngay_qd)
        lop = {}
        for l, co_buoi, vn, vg in self.hang:
            # ô không sửa thì giữ nguyên ngày trong file (kể cả cột Từ ngày, Đến ngày)
            ngay = None if co_buoi or vn.get().strip() == ", ".join(_ngay(d) for d in l.ngay) else vn.get().strip()
            if ngay and not doc_cac_ngay(ngay):
                raise ValueError(f"Lớp {l.ma}: ngày học sai. Ví dụ 14,15,17/12/2026")
            gv = [chuan(x) for x in vg.get().split(",") if x.strip()]
            if len(gv) > 3:
                raise ValueError(f"Lớp {l.ma}: tối đa 3 giảng viên.")
            lop[l.ma] = (ngay, l.ngay_ky, gv, None, None)
        cty = chuan(self.v_cty.get())
        if not cty:
            raise ValueError("Nhập tên công ty.")
        return p, {"cong_ty": cty}, so_qd, lop

    def kiem(self):
        p, ct, so_qd, lop = self._thu_thap()
        nds, the = self.nghi_dinh(), dict(self.the)

        def viec():
            p.luu_thong_tin(ct, so_qd, lop)
            ok, ds = p.kiem_tra()
            muc, cb = [], []
            if ok:
                for nd in nds:
                    try:
                        m, c = p.xem_truoc(nd, None, the.get(nd))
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
                f = filedialog.askopenfilename(parent=self, title=f"Chọn file thẻ của công ty ({TEN_ND[kq[1]]})",
                                               filetypes=[("Excel", "*.xlsx")])
                if not f:
                    self._bao([kq[2]])
                    return
                self.the[kq[1]] = os.path.normpath(f)
                self.kiem()
                return
            _, ok, ds, muc, cb = kq
            self._bao([("Lỗi: " if x.muc == "loi" else "Lưu ý: ") + x.thong_bao
                       for x in sorted(ds, key=lambda x: x.muc != "loi")] + [f"Lưu ý: {c}" for c in cb])
            self.b_so.dat([((m.so_ghi, m.hv.ho_ten, m.lop.ma, ", ".join(_ngay(d) for d in m.ngay), _ngay(m.ky),
                             "đã có trong file, giữ số cũ" if m.da_co else ""), "") for m in muc])
            self.san_sang = ok
            if ok:
                self.n_tao.state(["!disabled"])
            self.l_tt.config(text="Dò lại số, tên, ngày rồi bấm Tạo hồ sơ." if ok else "Còn lỗi phải sửa.")
        self.app.nen("Đang kiểm tra", viec, xong)

    def tao(self):
        p = self.app.can_phien()
        if not self.san_sang:
            raise ValueError("Bấm Kiểm tra trước.")
        self._lai = {n for n in self.nghi_dinh() if p.da_co_qd(n)}
        hoi = f"Ghi hồ sơ {', '.join(TEN_ND[n] for n in self.nghi_dinh())} của {p.bo.cong_ty} vào " \
              "file theo dõi và thư mục tháng?"
        if self._lai:
            hoi += f"\n\nĐÃ CÓ hồ sơ {', '.join(TEN_ND[n] for n in self._lai)}: sẽ TẠO LẠI, sửa sổ theo dữ liệu " \
                   "mới, giữ số cũ. File cũ được sao lưu rồi ghi đè."
        if not messagebox.askyesno("Tạo hồ sơ", hoi, parent=self):
            return
        self._chay(self.nghi_dinh(), {}, [])

    def _chay(self, con_lai, can_cu, da):
        p = self.app.phien
        cty = "".join(c for c in p.bo.cong_ty if c not in '\\/:*?"<>|').strip()[:60]
        goc_kq, the = self.app.v_kq.get().strip(), dict(self.the)

        def viec():
            for i, nd in enumerate(con_lai):
                thu_muc = os.path.join(goc_kq, f"Ho so {nd} {cty} {datetime.now():%d-%m-%Y %H%M%S}")
                try:
                    da.append((nd, p.tao(nd, thu_muc, None, the.get(nd), can_cu.get(nd),
                                        nd in self._lai)))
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
            chu += [f"ĐÃ TẠO {TEN_ND[nd]}:"] + [f"  • {x}" for x in kq["da_ghi"] + kq["file_in"]] + \
                   [f"  ! {x}" for x in kq["canh_bao"]]
        if loi:
            chu += ["", f"CHƯA TẠO {', '.join(TEN_ND[n] for n in con)}: {loi}"]
        if da:
            chu += ["", "Việc còn lại: mở file quyết định bấm Update; điền CCCD vào ô tô vàng; in thử; ký, đóng dấu."]
        self.app.viet("\n".join(chu))     # cũng ghi ở tab Tạo hồ sơ
        self._bao(chu)
        self.bao.config(text="\n".join(chu))
        self.l_tt.config(text="Đã tạo xong." if not loi else "Chưa tạo đủ.")
