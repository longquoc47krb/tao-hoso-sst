"""Giao diện một cửa sổ, đi theo thứ tự 7 bước (mục 5). Đọc ghi file chạy ở luồng riêng."""
import json
import os
import queue
import shutil
import sys
import threading
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

from . import phien as P
from .an_toan import DangMo
from .giang_vien import KHU_VUC, TEN_MON, danh_sach, ten_gv
from .lam_nhanh import LamNhanh
from .nhap_buoi import NhapBuoi
from .lich_xem import MO, NHAT, VIEN, ConSo, KhungCuon, KhungTai, Lich
from .co_ban import chuan, doc_cac_ngay, doc_gio, doc_ngay, tai_cau_hinh
from .quyet_dinh import CanChonCanCu
from .xep_lich import nam_thieu_lich_le

XANH, DAM, NGOC, NAVY = "#0077FF", "#0A5FD1", "#1FBFC4", "#0B2545"
TEN_ND = {"44": "NĐ 44 (ATVSLĐ)", "25": "NĐ 25 (hóa chất)", "62": "NĐ 62 (điện)", "SCC": "Sơ cấp cứu"}


def thu_muc_goc():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def nap_cau_hinh():
    """Ưu tiên cau_hinh.json đặt cạnh file .exe để người dùng sửa được."""
    canh = os.path.join(os.path.dirname(sys.executable if getattr(sys, "frozen", False) else thu_muc_goc() + os.sep),
                        "cau_hinh.json")
    return tai_cau_hinh(canh if os.path.exists(canh) else os.path.join(thu_muc_goc(), "cau_hinh.json"))


def nap_phong_chu(root):
    d = os.path.join(thu_muc_goc(), "phong_chu")
    if sys.platform == "win32" and os.path.isdir(d):
        import ctypes
        for f in os.listdir(d):
            if f.lower().endswith(".ttf"):
                ctypes.windll.gdi32.AddFontResourceExW(os.path.join(d, f), 0x10, 0)
    co = set(tkfont.families(root))
    return next((f for f in ("Be Vietnam Pro", "Segoe UI", "DejaVu Sans") if f in co), "TkDefaultFont")


def ngay_chu(d):
    return f"{d:%d/%m/%Y}" if d else ""


def can_ngay(s, ten):
    d = doc_ngay(s)
    if not d:
        raise ValueError(f"{ten}: nhập dạng ngày/tháng/năm.")
    return d


class Bang(ttk.Frame):
    def __init__(self, cha, cot, cao=10):
        super().__init__(cha)
        self.tv = ttk.Treeview(self, columns=[str(i) for i in range(len(cot))], show="headings", height=cao)
        for i, (ten, rong) in enumerate(cot):
            self.tv.heading(str(i), text=ten)
            self.tv.column(str(i), width=rong, anchor="w")
        sb = ttk.Scrollbar(self, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tv.tag_configure("loi", background="#FDE2E2", foreground="#8A1010")
        self.tv.tag_configure("canhbao", background="#FFF3C4")

    def dat(self, hang):
        """hang: [(giá trị..., nhãn màu hoặc '')]; mã dòng là thứ tự."""
        self.tv.delete(*self.tv.get_children())
        for i, (v, tag) in enumerate(hang):
            self.tv.insert("", "end", iid=str(i), values=v, tags=(tag,) if tag else ())

    def chon(self):
        return [int(i) for i in self.tv.selection()]


class HopThoai(tk.Toplevel):
    """Hộp nhập nhiều ô. o: [(khóa, nhãn, giá trị, lựa chọn hoặc None)]."""

    def __init__(self, cha, tieu_de, o, nut="Đồng ý"):
        super().__init__(cha)
        self.title(tieu_de)
        self.kq, self.bien = None, {}
        self.transient(cha)
        khung = ttk.Frame(self, padding=14)
        khung.pack(fill="both", expand=True)
        for r, (khoa_, nhan, gt, chon) in enumerate(o):
            ttk.Label(khung, text=nhan).grid(row=r, column=0, sticky="w", pady=3, padx=(0, 8))
            b = self.bien[khoa_] = tk.StringVar(value=gt)
            w = ttk.Combobox(khung, textvariable=b, values=chon, width=46) if chon is not None \
                else ttk.Entry(khung, textvariable=b, width=49)
            w.grid(row=r, column=1, sticky="we", pady=3)
        ttk.Button(khung, text=nut, style="Chinh.TButton", command=self._xong).grid(
            row=len(o), column=1, sticky="e", pady=(10, 0))
        self.bind("<Return>", lambda e: self._xong())
        self.bind("<Escape>", lambda e: self.destroy())
        self.wait_visibility()
        self.grab_set()
        self.wait_window()

    def _xong(self):
        self.kq = {k: v.get().strip() for k, v in self.bien.items()}
        self.destroy()


class UngDung(tk.Tk):
    def __init__(self, lich_su=None):
        super().__init__()
        self.cfg = nap_cau_hinh()
        self.phien = None
        self.lich_su = lich_su or os.path.join(P.thu_muc_du_lieu(), "lich_su.json")
        self.cai_dat = os.path.join(os.path.dirname(self.lich_su), "cai_dat.json")
        self.cho = queue.Queue()
        self.ban = False
        self.title("SST - Lập hồ sơ huấn luyện ATVSLĐ")
        self.geometry("1180x720")
        self.minsize(1000, 640)
        self._kieu()
        self._dung()
        self.after(100, self._nhan)

    # ---------- khung ----------
    def _kieu(self):
        f = nap_phong_chu(self)
        for ten in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            tkfont.nametofont(ten).configure(family=f, size=10)
        self.f = f
        s = ttk.Style(self)
        s.theme_use("clam")
        self.configure(bg="white")
        s.configure(".", background="white", foreground=NAVY, bordercolor=VIEN, lightcolor=VIEN, darkcolor=VIEN)
        s.configure("TNotebook", borderwidth=0, tabmargins=(12, 6, 12, 0))
        s.configure("TNotebook.Tab", padding=(14, 8), background="white", foreground=MO, borderwidth=1)
        s.map("TNotebook.Tab", background=[("selected", DAM)], foreground=[("selected", "white")],
              padding=[("selected", (14, 8))], expand=[("selected", (0, 0, 0, 0))])
        s.configure("TButton", padding=(14, 8), background="white", relief="solid")
        s.map("TButton", background=[("disabled", "#F1F4F9"), ("active", NHAT)])
        for kieu, nen in (("Chinh.TButton", DAM), ("Tai.TButton", XANH)):
            s.configure(kieu, background=nen, foreground="white", bordercolor=nen, lightcolor=nen, darkcolor=nen)
            s.map(kieu, background=[("disabled", "#B9C4D4"), ("active", DAM if nen == XANH else "#084FB0")])
        s.configure("TEntry", padding=6, fieldbackground="white")
        s.configure("TCombobox", padding=5, fieldbackground="white")
        s.configure("Nen.TFrame", background=NHAT)
        s.configure("Nen.TLabel", background=NHAT)
        s.configure("Nen.TCheckbutton", background=NHAT)
        s.map("Nen.TCheckbutton", background=[("active", NHAT)])
        s.configure("Treeview", rowheight=30, background="white", fieldbackground="white")
        s.configure("Treeview.Heading", background=NAVY, foreground="white", padding=6, relief="flat")
        s.map("Treeview.Heading", background=[("active", NAVY)])

    def _dung(self):
        dau = tk.Frame(self, bg=NAVY)
        dau.pack(fill="x")
        trai = tk.Frame(dau, bg=NAVY)
        trai.pack(side="left", padx=20, pady=(10, 10))
        tk.Label(trai, text="Lập hồ sơ huấn luyện", bg=NAVY, fg="white",
                 font=(self.f, 20, "bold")).pack(anchor="w")
        tk.Label(trai, text="Huấn luyện An toàn Miền Nam · ATVSLĐ nhóm 1–6, hóa chất NĐ 25, an toàn điện NĐ 62 và "
                            "sơ cấp cứu.", bg=NAVY, fg="#C5D8F2").pack(anchor="w")
        self.trang_thai = tk.Label(dau, text="", bg=NAVY, fg=NGOC, padx=14)
        self.trang_thai.pack(side="right")
        self.so = ttk.Notebook(self)
        self.so.pack(fill="both", expand=True)
        self.trang = []
        for ten in ("1. Chọn file", "2. Kiểm tra", "3. Chia lịch", "4. Xác nhận buổi học", "5. Số và ngày",
                    "6. Tạo hồ sơ", "Bộ đã tạo"):
            t = ttk.Frame(self.so, padding=0 if ten == "3. Chia lịch" else 14)
            self.so.add(t, text=ten)
            self.trang.append(t)
        self._trang_chon(), self._trang_kiem_tra(), self._trang_lich(), self._trang_xac_nhan()
        self._trang_so(), self._trang_tao(), self._trang_bo()
        self.nhanh = LamNhanh(self.so, self)
        self.so.insert(0, self.nhanh, text="Làm nhanh")
        self.v_chi_tiet = tk.BooleanVar(value=self._doc_cai_dat().get("chi_tiet", False))
        tk.Checkbutton(dau, text="Hiện các bước chi tiết (xếp lịch, xác nhận buổi)", variable=self.v_chi_tiet,
                       command=self.an_hien, bg=NAVY, fg="white", selectcolor=NAVY, activebackground=NAVY,
                       activeforeground="white", highlightthickness=0, padx=14).pack(side="right")
        self.an_hien()
        self.so.select(self.nhanh)
        self.lam_moi()

    def an_hien(self):
        hien = self.v_chi_tiet.get()
        self._luu_cai_dat(chi_tiet=hien)
        for t in self.trang[:6]:          # "Bộ đã tạo" luôn hiện
            self.so.add(t) if hien else self.so.hide(t)

    def _nut(self, cha, chu, lenh, chinh=False, **kw):
        b = ttk.Button(cha, text=chu, command=lambda: self.thu(lenh), style="Chinh.TButton" if chinh else "TButton")
        b.pack(side=kw.pop("side", "left"), padx=(0, 8), **kw)
        return b

    def thu(self, lenh):
        """Chạy một lệnh của giao diện, lỗi nào cũng hiện thành thông báo."""
        if self.ban:
            return
        try:
            lenh()
        except Exception as e:
            self.bao_loi(e)

    def bao_loi(self, e):
        td = "File đang mở" if isinstance(e, DangMo) else "Chưa làm được"
        messagebox.showerror(td, str(e) or type(e).__name__, parent=self)

    def nen(self, chu, viec, xong):
        """Chạy viec() ở luồng riêng rồi gọi xong(kết quả) ở luồng giao diện."""
        self.ban = True
        self.trang_thai.config(text=chu + "…")
        self.config(cursor="watch")

        def chay():
            try:
                self.cho.put((xong, viec(), None))
            except Exception as e:
                self.cho.put((xong, None, e))
        threading.Thread(target=chay, daemon=True).start()

    def _nhan(self):
        try:
            xong, kq, loi = self.cho.get_nowait()
        except queue.Empty:
            pass
        else:
            self.ban = False
            self.trang_thai.config(text="")
            self.config(cursor="")
            if isinstance(loi, CanChonCanCu):
                self._chon_can_cu(loi)
            elif loi:
                self.bao_loi(loi)
            else:
                self.thu(lambda: xong(kq))
        self.after(100, self._nhan)

    def can_phien(self):
        if not self.phien:
            raise ValueError("Chưa mở file. Làm bước 1 trước.")
        return self.phien

    # ---------- 1. chọn file ----------
    def _doc_cai_dat(self):
        try:
            with open(self.cai_dat, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return {}

    def _luu_cai_dat(self, **moi):
        cd = dict(self._doc_cai_dat(), **moi)
        with open(self.cai_dat, "w", encoding="utf-8") as f:
            json.dump(cd, f, ensure_ascii=False)

    def _trang_chon(self):
        t = self.trang[0]
        cd = self._doc_cai_dat()
        self.v_goc, self.v_file = tk.StringVar(value=cd.get("goc", "")), tk.StringVar()
        hero = tk.Frame(t, bg=NAVY, padx=16, pady=12)
        hero.grid(row=0, column=0, columnspan=3, sticky="we")
        KhungTai(hero, self.v_file, lambda: self.thu(self.chon_file)).pack(fill="x")
        ttk.Label(t, text="Thư mục HO SO HUAN LUYEN").grid(row=1, column=0, sticky="w", pady=(12, 4))
        ttk.Entry(t, textvariable=self.v_goc).grid(row=1, column=1, sticky="we", padx=8, pady=(12, 4))
        ttk.Button(t, text="Chọn…", command=lambda: self.thu(self.chon_goc)).grid(row=1, column=2, pady=(12, 4))
        f = ttk.Frame(t)
        f.grid(row=2, column=0, columnspan=3, sticky="w", pady=8)
        self._nut(f, "Mở file", self.mo, True)
        self._nut(f, "Tạo file nhập trống…", self.tao_trong)
        ttk.Label(t, text="Số ở dòng cuối của từng file theo dõi:").grid(row=3, column=0, columnspan=3, sticky="w")
        self.b_so_cuoi = Bang(t, (("File theo dõi", 620), ("Số cuối", 300)), 8)
        self.b_so_cuoi.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=4)
        t.columnconfigure(1, weight=1)
        t.rowconfigure(4, weight=1)

    def chon_goc(self):
        d = filedialog.askdirectory(parent=self, title="Chọn thư mục HO SO HUAN LUYEN")
        if d:
            self.v_goc.set(os.path.normpath(d))

    def chon_file(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self.v_file.set(os.path.normpath(p))

    def tao_trong(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                         initialfile="File_nhap_ho_so.xlsx")
        if p:
            from .mau_nhap import noi_bo, NOI_DUNG
            noi_bo(NOI_DUNG, ten_gv(self.cfg)).save(p)
            self.v_file.set(os.path.normpath(p))
            messagebox.showinfo("Đã tạo", "Điền file trong Excel, lưu, đóng lại rồi bấm Mở file.", parent=self)

    def mo(self):
        goc, tep = self.v_goc.get().strip(), self.v_file.get().strip()
        if not os.path.isdir(goc):
            raise ValueError("Chọn thư mục HO SO HUAN LUYEN.")
        if not os.path.isfile(tep):
            raise ValueError("Chọn file Excel.")
        if not P.la_noi_bo(tep):
            dich = os.path.splitext(tep)[0] + " - file nhap.xlsx"
            if os.path.exists(dich):
                if not messagebox.askyesno("Đã có file nhập", f"Đã có {os.path.basename(dich)}. Mở file đó?",
                                           parent=self):
                    return
            else:
                if not messagebox.askyesno(
                        "Danh sách khách", "Đây là danh sách học viên. App sẽ tạo một file nhập bên cạnh để lưu ngày "
                        "học, giảng viên và buổi học.\n\nTạo file?", parent=self):
                    return
                P.tao_file_noi_bo(tep, dich, giang_vien=ten_gv(self.cfg))
            tep = dich
            self.v_file.set(tep)

        def viec():
            p = P.Phien(goc, tep, self.cfg, self.lich_su)
            return p, p.so_cuoi()

        def xong(kq):
            self.phien, so_cuoi = kq
            self._luu_cai_dat(goc=goc)
            self.b_so_cuoi.dat([((a, b), "") for a, b in so_cuoi])
            self.xt = {}
            self.bao_lich("")
            self.lam_moi()
            if self.so.select() != str(self.nhanh):
                self.so.select(self.trang[1])
        self.nen("Đang đọc file", viec, xong)

    # ---------- 2. kiểm tra ----------
    def _trang_kiem_tra(self):
        t = self.trang[1]
        f = ttk.Frame(t)
        f.pack(fill="x", pady=(0, 6))
        self._nut(f, "Đọc lại file", self.doc_lai, True)
        self._nut(f, "Sửa công ty, phụ trách…", self.sua_cong_ty)
        self._nut(f, "Sửa lớp đang chọn…", self.sua_lop)
        self._nut(f, "Giảng viên bộ hồ sơ…", self.chon_giang_vien)
        self._nut(f, "Chuyển sang Chia lịch", lambda: self.so.select(self.trang[2]))
        self.l_cong_ty = ttk.Label(t, text="")
        self.l_cong_ty.pack(anchor="w")
        self.b_lop = Bang(t, (("Lớp", 80), ("Loại hồ sơ", 130), ("Nhóm", 60), ("Nội dung", 260), ("Người", 60),
                              ("Giờ cần", 70), ("Đã học (ít nhất)", 150), ("Giảng viên", 190)), 7)
        self.b_lop.pack(fill="both", expand=True)
        ttk.Label(t, text="Lỗi (đỏ) phải sửa hết mới tạo được hồ sơ. Cảnh báo (vàng) nên đọc.").pack(anchor="w", pady=4)
        self.b_loi = Bang(t, (("Mức", 80), ("Nội dung", 700), ("Vị trí", 110), ("Cách sửa", 240)), 9)
        self.b_loi.pack(fill="both", expand=True)

    def doc_lai(self):
        p = self.can_phien()
        if p.sua_lich and not messagebox.askyesno("Bỏ lịch chưa lưu?", "Đọc lại sẽ bỏ các thay đổi lịch chưa lưu.",
                                                  parent=self):
            return
        self.nen("Đang đọc file", p.nap, lambda _: self.lam_moi())

    def sua_cong_ty(self):
        p = self.can_phien()
        bo = p.bo
        h = HopThoai(self, "Thông tin công ty", [
            ("cong_ty", "Tên công ty", bo.cong_ty, None), ("dia_chi", "Địa chỉ", bo.dia_chi, None),
            ("gct", "Số GCT (có thể trống)", bo.gct, None), ("phu_trach", "Người phụ trách", bo.phu_trach, None),
            ("gio_chung", "Giờ phần chung nhóm 3 (8-16)", f"{bo.gio_chung:g}", None)], "Lưu vào file")
        if h.kq:
            v = dict(h.kq)
            v["gio_chung"] = float(v["gio_chung"].replace(",", ".") or 8)
            if not 8 <= v["gio_chung"] <= 16:
                raise ValueError("Giờ phần chung phải từ 8 đến 16.")
            self.nen("Đang lưu", lambda: p.luu_thong_tin(v, {}, {}), lambda _: self.lam_moi())

    def sua_lop(self):
        p = self.can_phien()
        chon = self.b_lop.chon()
        if not chon:
            raise ValueError("Chọn một lớp trong bảng.")
        l = p.bo.lop[chon[0]]
        co_buoi = any(l.ma in b.lop for b in p.bo.buoi)
        o = [] if co_buoi else [("ngay", "Ngày ĐÃ học (vd 14,15,17/12/2026)",
                                 ", ".join(ngay_chu(d) for d in l.ngay), None)]
        o += [("ky", "Ngày ký (trống = ngày quyết định)", ngay_chu(l.ngay_ky), None)]
        o += [(f"gv{i}", f"Giảng viên {i + 1}", (l.giang_vien + ["", "", ""])[i], self._giang_vien())
              for i in range(3)]
        if l.nghi_dinh == "SCC":
            o += [("dt", "Đối tượng", l.doi_tuong_scc, ["Người lao động", "Lực lượng sơ cứu"]),
                  ("mau", "Mẫu chứng nhận", l.mau_scc, ["Ban đầu", "Ban đầu có nội dung huấn luyện", "Nâng cao"])]
        h = HopThoai(self, f"Lớp {l.ma}", o, "Lưu vào file")
        if not h.kq:
            return
        v = h.kq
        if v.get("ngay") and not doc_cac_ngay(v["ngay"]):
            raise ValueError("Ngày học sai. Ví dụ 14,15,17/12/2026")
        ky = can_ngay(v["ky"], "Ngày ký") if v["ky"] else None
        du_lieu = (None if co_buoi else v["ngay"], ky, [chuan(v[f"gv{i}"]) for i in range(3) if v[f"gv{i}"]],
                   v.get("dt"), v.get("mau"))
        self.nen("Đang lưu", lambda: p.luu_thong_tin({}, {}, {l.ma: du_lieu}), lambda _: self.lam_moi())

    # ---------- 3. chia lịch ----------
    def _trang_lich(self):
        khung = KhungCuon(self.trang[2])
        khung.pack(fill="both", expand=True)
        self.cuon_lich = khung
        t = khung.trong
        dai = ttk.Frame(t, style="Nen.TFrame", padding=(20, 12))
        dai.pack(fill="x")
        mai = date.today() + timedelta(1)
        self.v_lich = {k: tk.StringVar(value=v) for k, v in (
            ("tu", ngay_chu(mai)), ("den", ngay_chu(mai + timedelta(30))), ("s1", "07:30"), ("s2", "11:30"),
            ("c1", "13:00"), ("c2", "17:00"), ("nghi", ""))}
        cd = self._doc_cai_dat()
        self.v_ghep = tk.BooleanVar(value=cd.get("ghep_phap_luat", True))
        self.v_mot_lop = tk.BooleanVar(value=cd.get("mot_lop_ngay", True))
        self.v_phong = tk.StringVar(value=cd.get("so_phong", ""))

        def o(cha, cot, nhan, bien, rong=12):
            f = ttk.Frame(cha, style="Nen.TFrame")
            f.grid(row=0, column=cot, sticky="we", padx=(0, 12))
            ttk.Label(f, text=nhan, style="Nen.TLabel").pack(anchor="w")
            ttk.Entry(f, textvariable=bien, width=rong).pack(fill="x", pady=(2, 0))
            cha.columnconfigure(cot, weight=1)
        h = ttk.Frame(dai, style="Nen.TFrame")
        h.pack(fill="x")
        for i, (k, nhan) in enumerate((("tu", "Từ ngày"), ("den", "Đến ngày"), ("s1", "Sáng từ"), ("s2", "đến"),
                                       ("c1", "Chiều từ"), ("c2", "đến"))):
            o(h, i, nhan, self.v_lich[k], 11 if i < 2 else 7)
        o(h, 6, "Số phòng (trống: tự do)", self.v_phong, 7)
        h = ttk.Frame(dai, style="Nen.TFrame")
        h.pack(fill="x", pady=(8, 0))
        o(h, 0, "Ngày nghỉ thêm (vd 16,17/02/2027)", self.v_lich["nghi"], 24)
        for i, (chu, bien) in enumerate((("Ghép ngày pháp luật nhóm 1, 2, 3, 5", self.v_ghep),
                                         ("Mỗi học viên 1 lớp/ngày", self.v_mot_lop)), 1):
            ttk.Checkbutton(h, text=chu, variable=bien, style="Nen.TCheckbutton").grid(
                row=0, column=i, sticky="s", padx=(0, 14), pady=6)
        b = ttk.Button(h, text="Xếp lịch", style="Chinh.TButton", width=14, command=lambda: self.thu(self.xep_lich))
        b.grid(row=0, column=3, sticky="s")
        h = ttk.Frame(dai, style="Nen.TFrame")
        h.pack(fill="x", pady=(10, 0))
        self._nut(h, "Giảng viên bộ hồ sơ…", self.chon_giang_vien)
        self.l_gv = ttk.Label(h, text="", style="Nen.TLabel")
        self.l_gv.pack(side="left")

        than = ttk.Frame(t, padding=(20, 8, 20, 16))
        than.pack(fill="x")
        self.so_lieu = ConSo(than, self.f)
        self.so_lieu.pack(fill="x")
        self.l_lich = tk.Label(than, text="", bg="#FFF1D6", fg="#B3261E", justify="left", anchor="w",
                               padx=14, pady=10, font=(self.f, 10, "bold"), wraplength=1080)
        h = self.thanh_lich = ttk.Frame(than)
        h.pack(fill="x", pady=(14, 6))
        ttk.Label(h, text="Lịch theo ngày", font=(self.f, 16, "bold")).pack(side="left")
        self._nut(h, "Lưu lịch", self.luu_lich, True, side="right")
        self._nut(h, "Xuất Excel…", self.xuat_lich, side="right")
        self._nut(h, "Thêm buổi…", self.them_buoi, side="right")
        self._nut(h, "Nhập buổi đã học…", self.nhap_da_hoc, side="right")
        self._nut(h, "Xếp lại buổi chưa học", lambda: self.xep_lich(True), side="right")
        h = ttk.Frame(than)
        h.pack(fill="x", pady=(0, 6))
        ttk.Label(h, text="Bấm vào một thẻ để sửa hoặc hủy buổi.", foreground=MO).pack(side="left")
        self.v_xem = tk.StringVar(value="lich")
        for chu, v in (("Bảng theo GV", "gv"), ("Bảng theo ngày", "ngay"), ("Lịch", "lich")):
            ttk.Radiobutton(h, text=chu, value=v, variable=self.v_xem, command=self.lam_moi).pack(side="right", padx=4)
        self.hop_lich = ttk.Frame(than)
        self.hop_lich.pack(fill="x")
        self.lich = Lich(self.hop_lich, self.f, lambda i: self.thu(lambda: self.sua_buoi_so(i)))
        self.hop_bang = ttk.Frame(self.hop_lich)
        self._nut(self.hop_bang, "Sửa / hủy buổi…", lambda: self.sua_buoi(self.b_lich, self.ds_lich), side="top",
                  anchor="w", pady=(0, 6))
        self.b_lich = Bang(self.hop_bang, (("Ngày", 100), ("Giờ", 110), ("Lớp", 220), ("Giảng viên", 220),
                                           ("Số giờ", 70), ("Trạng thái", 100)), 14)
        self.b_lich.pack(fill="both", expand=True)
        ttk.Label(than, text="Các lớp", font=(self.f, 16, "bold")).pack(anchor="w", pady=(18, 6))
        self.b_cac_lop = Bang(than, (("Lớp", 90), ("Nội dung", 380), ("Sĩ số", 60), ("Giảng viên", 300),
                                     ("Ngày học", 220)), 8)
        self.b_cac_lop.pack(fill="x")

    def sua_buoi_so(self, i):
        class MotBuoi:
            def chon(self):
                return [i]
        self.sua_buoi(MotBuoi(), self.ds_lich)

    def bao_lich(self, chu):
        self.l_lich.config(text=chu)
        if chu:
            self.l_lich.pack(fill="x", pady=(10, 0), before=self.thanh_lich)
        else:
            self.l_lich.pack_forget()

    def ve_lich(self):
        p = self.phien
        bo = p.bo if p else None
        self.so_lieu.dat(bo)
        if self.v_xem.get() == "lich":
            self.hop_bang.pack_forget()
            self.lich.pack(fill="x")
            if bo:
                self.lich.dat(bo, self.ds_lich, self.cfg)
        else:
            self.lich.pack_forget()
            self.hop_bang.pack(fill="x")
        hang = []
        for l in (bo.lop if bo else []):
            cua = [b for b in bo.buoi if l.ma in b.lop and b.trang_thai != "Hủy"]
            ngay = sorted({b.ngay for b in cua} or set(l.ngay))
            gv = list(dict.fromkeys(b.giang_vien for b in cua if b.giang_vien)) or l.giang_vien
            hang.append(((l.ma, l.noi_dung or l.doi_tuong_scc or TEN_ND[l.nghi_dinh],
                          sum(l.ma in h.lop for h in bo.hoc_vien), ", ".join(gv),
                          "" if not ngay else ngay_chu(ngay[0]) if len(ngay) == 1 else
                          f"{ngay[0]:%d/%m} – {ngay_chu(ngay[-1])} ({len(ngay)} ngày)"), ""))
        self.b_cac_lop.dat(hang)
        if p:
            self.l_gv.config(text=f"  Đã chọn {len(self._gv_chon()[0])} người cho bộ hồ sơ này.")

    def _khoa_bo(self):
        return os.path.normcase(os.path.abspath(self.phien.file_nhap))

    def _gv_chon(self):
        """Giảng viên đã chọn cho bộ hồ sơ đang mở; bộ chưa chọn thì lấy lần chọn gần nhất."""
        cd = self._doc_cai_dat()
        chon = cd.get("gv_theo_bo", {}).get(self._khoa_bo(), cd.get("gv_chon")) if self.phien else cd.get("gv_chon")
        if chon is None:
            chon = [g["ten"] for g in danh_sach(self.cfg) if g["khu_vuc"] in ("nam", "tay") and g["chuyen_mon"]]
        return chon, cd.get("gv_ban", {})

    def chon_giang_vien(self):
        p = self.can_phien()
        chon, ban = self._gv_chon()
        chon, ban = list(chon), dict(ban)
        ds = danh_sach(self.cfg)
        w = tk.Toplevel(self)
        w.title(f"Giảng viên bộ hồ sơ: {p.bo.cong_ty}")
        w.transient(self)
        ttk.Label(w, text="Bấm để chọn hoặc bỏ chọn giảng viên cho bộ hồ sơ này. Xếp lịch chỉ tự phân người đã chọn, theo chuyên môn,\n"
                  "cho lớp chưa ghi giảng viên. Ngày bận dùng chung cho mọi bộ.",
                  padding=8).pack(anchor="w")
        b = Bang(w, (("Giảng viên", 190), ("Khu vực", 110), ("Chuyên môn", 520), ("Ngày bận", 170)), 18)
        b.pack(fill="both", expand=True, padx=8)
        b.tv.configure(selectmode="none")

        def ve():
            b.dat([((g["ten"], KHU_VUC.get(g["khu_vuc"], g["khu_vuc"]),
                     ", ".join(TEN_MON.get(m, m) for m in g["chuyen_mon"]) or "(chưa có hồ sơ chuyên môn)",
                     ban.get(g["ten"], "")), "") for g in ds])
            b.tv.selection_set([str(i) for i, g in enumerate(ds) if g["ten"] in chon])
        dang = tk.StringVar()

        def bam(e):
            i = b.tv.identify_row(e.y)
            if i:
                b.tv.selection_toggle(i)
                chon[:] = [ds[int(k)]["ten"] for k in b.tv.selection()]
                dang.set(ds[int(i)]["ten"])
                v_ban.set(ban.get(dang.get(), ""))
            return "break"
        b.tv.bind("<Button-1>", bam)
        duoi = ttk.Frame(w, padding=8)
        duoi.pack(fill="x")
        v_ban = tk.StringVar()
        ttk.Label(duoi, textvariable=dang, width=26).pack(side="left")
        ttk.Label(duoi, text="Ngày bận (vd 28/12/2026,05/01/2027)").pack(side="left")
        ttk.Entry(duoi, textvariable=v_ban, width=34).pack(side="left", padx=6)

        def ghi_ban():
            s = v_ban.get().strip()
            if not dang.get():
                raise ValueError("Bấm vào một giảng viên trước.")
            if s and not doc_cac_ngay(s):
                raise ValueError("Ngày bận sai định dạng.")
            ban[dang.get()] = s
            ve()

        def luu():
            theo_bo = self._doc_cai_dat().get("gv_theo_bo", {})
            theo_bo[self._khoa_bo()] = chon
            self._luu_cai_dat(gv_chon=chon, gv_theo_bo=theo_bo, gv_ban={k: v for k, v in ban.items() if v})
            w.destroy()
            self.ve_lich()
            self.gan_cho_lop(chon)
        self._nut(duoi, "Ghi ngày bận", ghi_ban)
        self._nut(duoi, "Lưu", luu, True, side="right")
        ve()
        w.wait_visibility()
        w.grab_set()
        self.hop_gv = w

    def gan_cho_lop(self, chon):
        """Lớp đã nhập ngày học (không xếp lịch) mà chưa có giảng viên: hỏi ghi người vừa chọn."""
        p = self.phien
        lop = [l for l in p.bo.lop if l.ngay and not l.giang_vien and not any(l.ma in b.lop for b in p.bo.buoi)]
        if not (lop and 1 <= len(chon) <= 3) or p.sua_lich:
            return
        if messagebox.askyesno(
                "Ghi giảng viên vào lớp", f"Lớp {', '.join(l.ma for l in lop)} đã có ngày học nhưng chưa ghi giảng "
                f"viên.\nGhi vào file: {', '.join(chon)}?\nChỉ chọn Có nếu đúng những người này đã dạy.", parent=self):
            sua = {l.ma: (None, l.ngay_ky, list(chon), None, None) for l in lop}
            self.nen("Đang lưu", lambda: p.luu_thong_tin({}, {}, sua), lambda _: self.lam_moi())

    def xep_lich(self, xep_lai=False):
        p = self.can_phien()
        v = {k: x.get().strip() for k, x in self.v_lich.items()}
        tu, den = can_ngay(v["tu"], "Từ ngày"), can_ngay(v["den"], "Đến ngày")
        gio = [doc_gio(v[k]) for k in ("s1", "s2", "c1", "c2")]
        if not all(gio) or den < tu:
            raise ValueError("Kiểm tra lại khoảng ngày và khung giờ (hh:mm).")
        khung = [k for k in ((gio[0], gio[1]), (gio[2], gio[3])) if k[1] > k[0]]
        nghi = doc_cac_ngay(v["nghi"]) if v["nghi"] else []
        if nghi is None:
            raise ValueError("Ngày nghỉ thêm sai định dạng.")
        if xep_lai and not messagebox.askyesno(
                "Xếp lại", "Hủy mọi buổi Dự kiến chưa bắt đầu (kể cả buổi đã chỉnh tay) rồi xếp lại trong khoảng "
                "ngày này?\nBuổi đã qua giữ nguyên.", parent=self):
            return
        phong = self.v_phong.get().strip()
        if phong and not (phong.isdigit() and int(phong) > 0):
            raise ValueError("Số phòng là số nguyên dương hoặc để trống.")
        chon, ban = self._gv_chon()
        self._luu_cai_dat(ghep_phap_luat=self.v_ghep.get(), so_phong=phong, mot_lop_ngay=self.v_mot_lop.get())
        moi, chua = p.xep(tu, den, khung, nghi, xep_lai=xep_lai, ghep_phap_luat=self.v_ghep.get(),
                          giang_vien=[g for g in danh_sach(self.cfg) if g["ten"] in chon],
                          ngay_ban={k: doc_cac_ngay(v) for k, v in ban.items()}, so_phong=int(phong or 0),
                          mot_lop_ngay=self.v_mot_lop.get())
        self.lam_moi()
        chu = [f"Đã xếp thêm {len(moi)} buổi dự kiến. Bấm Lưu lịch để ghi vào file." if moi else
               "Không có buổi nào được xếp thêm (lớp đã đủ giờ, đã nhập ngày học, hoặc không còn chỗ trống)."]
        chu += [f"Lớp {m} còn thiếu {g:g} giờ: {ly}." for m, g, ly in chua]
        thieu_le = nam_thieu_lich_le(self.cfg, tu, den)
        if thieu_le:
            chu.append(f"Chưa có lịch Tết, Giỗ Tổ năm {', '.join(map(str, thieu_le))}: nhập vào ô Ngày nghỉ thêm.")
        self.bao_lich("\n".join(chu))

    def nhap_da_hoc(self, san=None):
        """Nhập nhiều buổi đã học trong quá khứ một lần. san: [(ngày, mã lớp, giảng viên)] điền sẵn."""
        p = self.can_phien()
        if p.sua_lich:
            raise ValueError("Lịch đang sửa chưa lưu. Bấm Lưu lịch trước.")
        if san is None:
            san = [(", ".join(ngay_chu(d) for d in l.ngay), l.ma, (l.giang_vien or [""])[0]) for l in p.bo.lop
                   if l.ngay and max(l.ngay) <= date.today() and not any(l.ma in b.lop for b in p.bo.buoi)]
        kq = NhapBuoi(self, p, san).cho()
        if kq:
            self.lam_moi()
            self.bao_lich("\n".join(kq))
        return kq

    def them_buoi(self):
        p = self.can_phien()
        h = HopThoai(self, "Thêm buổi học", [
            ("lop", "Mã lớp (cách nhau dấu phẩy)", "", [l.ma for l in p.bo.lop]),
            ("ngay", "Ngày", "", None), ("tu", "Từ giờ", "07:30", None), ("den", "Đến giờ", "11:30", None),
            ("gv", "Giảng viên", "", self._giang_vien())])
        if not h.kq:
            return
        v = h.kq
        lop = [x.strip().upper() for x in v["lop"].split(",") if x.strip()]
        if not lop or any(not p.bo.tim_lop(m) for m in lop) or len(lop) > 6:
            raise ValueError("Mã lớp không đúng (tối đa 6 lớp).")
        tu, den = doc_gio(v["tu"]), doc_gio(v["den"])
        if not (tu and den and den > tu and v["gv"]):
            raise ValueError("Nhập đủ giờ (hh:mm) và giảng viên.")
        p.them_buoi(lop, can_ngay(v["ngay"], "Ngày"), tu, den, v["gv"])
        self.lam_moi()

    def _giang_vien(self):
        p = self.can_phien()
        # người đã chọn cho bộ này đứng đầu danh sách thả xuống
        return list(dict.fromkeys(self._gv_chon()[0] + ten_gv(self.cfg) + [g for l in p.bo.lop for g in l.giang_vien] +
                                  [b.giang_vien for b in p.bo.buoi if b.giang_vien]))

    def sua_buoi(self, bang, ds, xac_nhan=False):
        p = self.can_phien()
        chon = bang.chon()
        if len(chon) != 1:
            raise ValueError("Chọn đúng một buổi trong bảng.")
        b = ds[chon[0]]
        nguoi = [h for h in p.bo.hoc_vien if set(h.lop) & set(b.lop)]
        o = [("lop", "Lớp cùng dự (cách nhau dấu phẩy)", ", ".join(b.lop), None),
             ("ngay", "Ngày học thực tế" if xac_nhan else "Ngày", ngay_chu(b.ngay), None),
             ("tu", "Từ giờ", f"{b.tu:%H:%M}", None), ("den", "Đến giờ", f"{b.den:%H:%M}", None),
             ("nghi", "Phút nghỉ", str(b.nghi or ""), None), ("gv", "Giảng viên", b.giang_vien, self._giang_vien()),
             ("vang", "STT người vắng (vd 2,5)", ",".join(map(str, sorted(b.vang))), None)]
        if not xac_nhan:
            o.append(("tt", "Trạng thái", b.trang_thai, ["Dự kiến", "Hủy"] +
                      (["Đã học"] if b.trang_thai == "Đã học" else [])))
        ten = "Người trong buổi: " + "; ".join(f"{h.stt}. {h.ho_ten}" for h in nguoi)
        h = HopThoai(self, ten[:150], o, "Đã học" if xac_nhan else "Đồng ý")
        if not h.kq:
            return
        v = h.kq
        tu, den = doc_gio(v["tu"]), doc_gio(v["den"])
        if not (tu and den):
            raise ValueError("Giờ nhập dạng hh:mm.")
        vang = [int(x) for x in v["vang"].replace(";", ",").split(",") if x.strip()]
        p.sua_buoi(b, can_ngay(v["ngay"], "Ngày"), tu, den, v["nghi"] or 0, v["gv"], vang,
                   "Đã học" if xac_nhan else v["tt"],
                   lop=[x.strip().upper() for x in v["lop"].split(",") if x.strip()])
        if xac_nhan:
            self.luu_lich()
        else:
            self.lam_moi()

    def luu_lich(self):
        p = self.can_phien()
        self.nen("Đang lưu lịch", p.luu_lich, lambda _: self.lam_moi())

    def xuat_lich(self):
        p = self.can_phien()
        f = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                         initialfile="Lich du kien.xlsx")
        if f:
            P.xuat_lich(p.bo, f)

    # ---------- 4. xác nhận ----------
    def _trang_xac_nhan(self):
        t = self.trang[3]
        f = ttk.Frame(t)
        f.pack(fill="x", pady=(0, 6))
        self._nut(f, "Mở buổi và xác nhận Đã học…", lambda: self.sua_buoi(self.b_cho, self.ds_cho, True), True)
        ttk.Label(f, text="Chỉ xác nhận được buổi đã kết thúc, từng buổi một.").pack(side="left")
        self.b_cho = Bang(t, (("Ngày", 100), ("Giờ", 110), ("Lớp", 240), ("Giảng viên", 220), ("Tình trạng", 260)), 8)
        self.b_cho.pack(fill="both", expand=True)
        ttk.Label(t, text="Giờ đã học của từng người:").pack(anchor="w", pady=4)
        self.b_gio = Bang(t, (("STT", 50), ("Họ và tên", 260), ("Lớp", 100), ("Đã học / cần", 140),
                              ("Còn thiếu", 100)), 9)
        self.b_gio.pack(fill="both", expand=True)

    # ---------- 5. số và ngày ----------
    def _trang_so(self):
        t = self.trang[4]
        f = ttk.Frame(t)
        f.pack(fill="x")
        self.v_nd = tk.StringVar()
        self.xt = {}            # loại hồ sơ -> (số bắt đầu, file thẻ)
        ttk.Label(f, text="Loại hồ sơ").pack(side="left")
        self.c_nd = ttk.Combobox(f, textvariable=self.v_nd, state="readonly", width=20)
        self.c_nd.pack(side="left", padx=(4, 12))
        self.c_nd.bind("<<ComboboxSelected>>", lambda e: self.thu(self.doi_nd))
        self.v_stt, self.v_ngay_qd, self.v_the = tk.StringVar(), tk.StringVar(), tk.StringVar()
        for nhan, bien, w in (("Số quyết định", self.v_stt, 8), ("Ngày quyết định", self.v_ngay_qd, 12)):
            ttk.Label(f, text=nhan).pack(side="left")
            ttk.Entry(f, textvariable=bien, width=w).pack(side="left", padx=(4, 12))
        self._nut(f, "Lưu số, ngày", self.luu_qd)
        g = ttk.Frame(t)
        g.pack(fill="x", pady=6)
        ttk.Label(g, text="File thẻ của công ty (trống = tự tìm hoặc tạo)").pack(side="left")
        ttk.Entry(g, textvariable=self.v_the, width=70).pack(side="left", padx=6)
        self._nut(g, "Chọn…", self.chon_the)
        ttk.Label(t, text="Số bắt đầu (trống = số cuối trong file cộng 1):").pack(anchor="w")
        self.k_so = ttk.Frame(t)
        self.k_so.pack(fill="x", pady=4)
        self.v_so = {}
        h = ttk.Frame(t)
        h.pack(fill="x", pady=4)
        self._nut(h, "Xem trước số, tên, ngày", self.xem_truoc, True)
        self.b_xt = Bang(t, (("Số sẽ ghi", 170), ("Họ và tên", 240), ("Lớp", 90), ("Ngày học", 260),
                             ("Ngày ký", 110), ("Ghi chú", 200)), 12)
        self.b_xt.pack(fill="both", expand=True)
        self.l_xt = ttk.Label(t, text="", wraplength=1100, foreground="#8A6100")
        self.l_xt.pack(anchor="w")

    def nd(self):
        n = next((k for k, v in TEN_ND.items() if v == self.v_nd.get()), None)
        if not n:
            raise ValueError("Chọn loại hồ sơ ở bước 5.")
        return n

    def doi_nd(self):
        p = self.can_phien()
        nd = self.nd()
        stt, ngay = p.bo.so_qd.get(nd) or ("", None)
        self.v_stt.set(str(stt or ""))
        self.v_ngay_qd.set(ngay_chu(ngay))
        for w in self.k_so.winfo_children():
            w.destroy()
        self.v_so = {}
        loai = []
        for l in p.bo.lop:
            if l.nghi_dinh != nd or (nd == "44" and l.nhom == 4):
                continue
            k = ({"25": "cn25", "62": "the62", "SCC": "scc"}.get(nd) or ("the44" if l.nhom == 3 else "cn44"),
                 l.nhom if nd == "44" and l.nhom != 3 else 0)
            if k not in loai:
                loai.append(k)
        for k in sorted(loai):
            ten = {"cn44": f"Chứng nhận N{k[1]}", "the44": "Thẻ nhóm 3", "cn25": "Chứng nhận hóa chất",
                   "the62": "Thẻ điện", "scc": "Chứng nhận SCC"}[k[0]]
            ttk.Label(self.k_so, text=ten).pack(side="left")
            v = self.v_so[k] = tk.StringVar()
            ttk.Entry(self.k_so, textvariable=v, width=8).pack(side="left", padx=(4, 14))
        self.v_the.set("")
        self.b_xt.dat([])
        self.l_xt.config(text="")

    def chon_the(self):
        f = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx")])
        if f:
            self.v_the.set(os.path.normpath(f))

    def luu_qd(self):
        p, nd = self.can_phien(), self.nd()
        if not self.v_stt.get().strip().isdigit():
            raise ValueError("Số quyết định là số thứ tự, ví dụ 25.")
        qd = {nd: (int(self.v_stt.get()), can_ngay(self.v_ngay_qd.get(), "Ngày quyết định"))}
        self.nen("Đang lưu", lambda: p.luu_thong_tin({}, qd, {}), lambda _: self.lam_moi())

    def _tuy_chon(self):
        bd = {}
        for k, v in self.v_so.items():
            if v.get().strip():
                if not v.get().strip().isdigit() or int(v.get()) < 1:
                    raise ValueError("Số bắt đầu phải là số nguyên dương.")
                bd[k] = int(v.get())
        return bd or None, self.v_the.get().strip() or None

    def _kiem_qd(self, p, nd):
        stt, ngay = p.bo.so_qd.get(nd) or (None, None)
        if str(stt or "") != self.v_stt.get().strip() or ngay_chu(ngay) != ngay_chu(doc_ngay(self.v_ngay_qd.get())):
            raise ValueError("Số hoặc ngày quyết định vừa sửa chưa lưu. Bấm Lưu số, ngày.")
        if not (stt and ngay):
            raise ValueError("Chưa có số và ngày quyết định.")

    def xem_truoc(self):
        p, nd = self.can_phien(), self.nd()
        self._kiem_qd(p, nd)
        bd, the = self._tuy_chon()

        def xong(kq):
            muc, cb = kq
            self.b_xt.dat([((m.so_ghi, m.hv.ho_ten, m.lop.ma, ", ".join(ngay_chu(d) for d in m.ngay), ngay_chu(m.ky),
                             "đã có trong file, giữ số cũ" if m.da_co else ""), "") for m in muc])
            self.l_xt.config(text="\n".join(cb))

        def viec():
            try:
                return p.xem_truoc(nd, bd, the)
            except Exception as e:
                if getattr(e, "ung_vien", None):
                    raise ValueError(f"{e}\nBấm Chọn… ở ô File thẻ để chỉ đúng file.") from e
                raise
        self.nen("Đang tính số", viec, xong)

    # ---------- 6. tạo ----------
    def _trang_tao(self):
        t = self.trang[5]
        self.v_kq = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Downloads"))
        f = ttk.Frame(t)
        f.pack(fill="x")
        ttk.Label(f, text="Thư mục kết quả (app tạo thư mục con mới)").pack(side="left")
        ttk.Entry(f, textvariable=self.v_kq, width=70).pack(side="left", padx=6)
        self._nut(f, "Chọn…", lambda: self.v_kq.set(os.path.normpath(
            filedialog.askdirectory(parent=self) or self.v_kq.get())))
        h = ttk.Frame(t)
        h.pack(fill="x", pady=8)
        self.n_tao = self._nut(h, "Tạo hồ sơ", self.tao, True)
        self.l_tao = ttk.Label(h, text="")
        self.l_tao.pack(side="left")
        self.ra = tk.Text(t, wrap="word", height=20, relief="flat", bg="white", fg=NAVY, padx=10, pady=8)
        self.ra.pack(fill="both", expand=True)
        self.ra.config(state="disabled")

    def viet(self, chu):
        self.ra.config(state="normal")
        self.ra.delete("1.0", "end")
        self.ra.insert("end", chu)
        self.ra.config(state="disabled")

    def tao(self, can_cu=None):
        p, nd = self.can_phien(), self.nd()
        self._kiem_qd(p, nd)
        bd, the = self._tuy_chon()
        cty = "".join(c for c in p.bo.cong_ty if c not in '\\/:*?"<>|').strip()[:60]
        kq_dir = os.path.join(self.v_kq.get().strip(), f"Ho so {nd} {cty} {datetime.now():%d-%m-%Y %H%M%S}")
        lai = p.da_co_qd(nd)
        hoi = (f"Hồ sơ {TEN_ND[nd]} số quyết định này của {p.bo.cong_ty} ĐÃ CÓ.\n\nTạo lại? Sổ được sửa theo dữ "
               "liệu mới, giữ số cũ. File cũ được sao lưu rồi ghi đè.") if lai else \
            f"Ghi hồ sơ {TEN_ND[nd]} của {p.bo.cong_ty} vào file theo dõi và thư mục tháng?"
        if can_cu is None and not messagebox.askyesno("Tạo lại hồ sơ" if lai else "Tạo hồ sơ", hoi, parent=self):
            return

        def xong(kq):
            chu = ["ĐÃ GHI:"] + [f"  • {x}" for x in kq["da_ghi"]]
            chu += ["", "FILE IN:"] + [f"  • {x}" for x in kq["file_in"]]
            chu += ["", "VIỆC BẠN CÒN PHẢI LÀM:",
                    "  1. Mở file quyết định bằng Excel, bấm Update khi được hỏi, xem lại các sổ.",
                    "  2. Điền số CCCD/hộ chiếu vào ô tô vàng của file in chứng nhận (nếu có).",
                    "  3. In thử một trang trên giấy thường, áp lên phôi để kiểm tra lệch.",
                    "  4. Lấy chữ ký, đóng dấu."]
            if kq["canh_bao"]:
                chu += ["", "LƯU Ý:"] + [f"  ! {x}" for x in kq["canh_bao"]]
            self.viet("\n".join(chu))
            self.lam_moi()
        self._can_cu_cho = (nd, kq_dir)
        self.nen("Đang tạo hồ sơ", lambda: p.tao(nd, kq_dir, bd, the, can_cu, lai), xong)

    def _chon_can_cu(self, e):
        ds = self.cfg["can_cu_scc"]
        h = HopThoai(self, "Chọn căn cứ pháp lý sơ cấp cứu",
                     [("ma", str(e)[:80], "", [x["ma"] for x in ds])], "Tạo hồ sơ")
        if h.kq and h.kq["ma"]:
            self.thu(lambda: self.tao(h.kq["ma"]))

    # ---------- 7. bộ đã tạo ----------
    def _trang_bo(self):
        t = self.trang[6]
        f = ttk.Frame(t)
        f.pack(fill="x", pady=(0, 6))
        self._nut(f, "Bỏ khỏi danh sách", self.bo_bo)
        ttk.Label(f, text="Chỉ xóa khỏi danh sách này. KHÔNG gỡ các dòng đã ghi trong file Excel.").pack(side="left")
        self.b_bo = Bang(t, (("Lúc tạo", 130), ("Công ty", 300), ("Loại", 60), ("Quyết định", 140), ("Số đã cấp", 260),
                             ("Giảng viên", 220)), 18)
        self.b_bo.pack(fill="both", expand=True)

    def bo_bo(self):
        chon = self.b_bo.chon()
        if chon and messagebox.askyesno(
                "Bỏ khỏi danh sách", "Chỉ xóa khỏi danh sách trong app. Các dòng đã ghi trong file Excel vẫn còn. "
                "Tiếp tục?", parent=self):
            for i in sorted(chon, reverse=True):
                P.bo_khoi_danh_sach(self.lich_su, i)
            self.lam_moi()

    # ---------- làm mới ----------
    def lam_moi(self):
        self.b_bo.dat([((b["luc"], b["cong_ty"], b["nghi_dinh"], b["quyet_dinh"],
                         "; ".join(f"{k}: {v}" for k, v in b["so"].items()), ", ".join(b["giang_vien"])), "")
                       for b in P.doc_lich_su(self.lich_su).get("bo", [])])
        p = self.phien
        self.nhanh.ve()
        if not p:
            self.n_tao.state(["disabled"])
            self.l_tao.config(text="Chưa mở file.")
            self.ds_lich = []
            self.ve_lich()
            return
        bo, luc = p.bo, datetime.now()
        self.l_cong_ty.config(text=f"{bo.cong_ty}  ·  Phụ trách: {bo.phu_trach or '(chưa có)'}  ·  "
                                   f"Phần chung nhóm 3: {bo.gio_chung:g} giờ")
        self.b_lop.dat([((l.ma, TEN_ND[l.nghi_dinh], l.nhom or "", l.noi_dung or l.doi_tuong_scc, n, f"{can:g}",
                          f"{co:g}" if any(l.ma in b.lop for b in bo.buoi) else
                          ("theo ngày đã nhập" if l.ngay else "0"), ", ".join(l.giang_vien)),
                         "loi" if co + 1e-9 < can and (any(l.ma in b.lop for b in bo.buoi) or not l.ngay) else "")
                        for l, n, can, co in p.bang_lop(luc)])
        ok, ds = p.kiem_tra(luc)
        ds = sorted(ds, key=lambda x: x.muc != "loi")
        self.b_loi.dat([(("Lỗi" if x.muc == "loi" else "Cảnh báo", x.thong_bao,
                          f"{x.sheet} {x.dong or ''}".strip(), x.cach_sua), x.muc) for x in ds])
        gv = self.v_xem.get() == "gv"
        self.ds_lich = sorted(bo.buoi, key=lambda b: ((b.giang_vien,) if gv else ()) + (b.ngay, b.tu))

        def dong(b, cuoi):
            return (ngay_chu(b.ngay), f"{b.tu:%H:%M} - {b.den:%H:%M}", ", ".join(b.lop), b.giang_vien, *cuoi)
        self.b_lich.dat([(dong(b, (f"{b.so_gio:g}", b.trang_thai)), "") for b in self.ds_lich])
        self.ve_lich()
        self.ds_cho = sorted((b for b in bo.buoi if b.trang_thai == "Dự kiến"), key=lambda b: (b.ngay, b.tu))
        self.b_cho.dat([(dong(b, ("Đã qua, chờ xác nhận" if b.da_ket_thuc(luc) else "Chưa kết thúc",)),
                         "canhbao" if b.da_ket_thuc(luc) else "") for b in self.ds_cho])
        from .tinh_gio import gio_can, gio_hoc_vien
        hang = []
        co_buoi = {m for b in bo.buoi for m in b.lop}
        for h in bo.hoc_vien:
            for m, g in gio_hoc_vien(bo, h, luc).items():
                if m in co_buoi:
                    can = gio_can(bo.tim_lop(m), self.cfg)
                    hang.append(((h.stt, h.ho_ten, m, f"{g:g} / {can:g}", f"{max(0, can - g):g}"),
                                 "loi" if g + 1e-9 < can else ""))
        self.b_gio.dat(hang)
        self.c_nd["values"] = [TEN_ND[n] for n in p.nghi_dinh_co()]
        if self.v_nd.get() not in self.c_nd["values"] and self.c_nd["values"]:
            self.v_nd.set(self.c_nd["values"][0])
            self.doi_nd()
        elif self.v_nd.get():
            stt, ngay = bo.so_qd.get(self.nd()) or ("", None)
            self.v_stt.set(str(stt or ""))
            self.v_ngay_qd.set(ngay_chu(ngay))
        so_loi = sum(x.muc == "loi" for x in ds)
        self.n_tao.state(["!disabled"] if ok else ["disabled"])
        self.l_tao.config(text="Sẵn sàng." if ok else "Lịch chưa lưu." if p.sua_lich else
                          f"Còn {so_loi} lỗi, xem bước 2.")


def chay():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    UngDung().mainloop()
