"""Giao diện một cửa sổ: tab Làm nhanh và tab Bộ đã tạo. Đọc ghi file chạy ở luồng riêng."""
import json
import os
import re
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

from . import phien as P
from .an_toan import DangMo
from .chon_ngay import chon_vao
from .chon_nhom import doc_luoi, tu_doc_duoc
from .co_ban import tai_cau_hinh
from .ghi_du_lieu import tim_goc
from .doc_file import doc_file
from .danh_muc import DanhMuc
from .hop_chon_nhom import HopChonNhom
from .ten_cong_ty import tach_cong_ty
from .lam_nhanh import LamNhanh
from .lich_xem import MO, NHAT, VIEN
from .nhap_buoi import NhapBuoi
from .kiem_tra import thieu_thong_tin

XANH, DAM, NGOC, NAVY = "#0077FF", "#0A5FD1", "#1FBFC4", "#0B2545"

def thu_muc_goc():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def dat_icon(root):
    if sys.platform == "win32":
        try:  # default= để hộp thoại con dùng chung icon
            root.iconbitmap(default=os.path.join(thu_muc_goc(), "bieu_tuong", "app.ico"))
        except tk.TclError:
            pass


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
            if khoa_ in ("ngay", "ky"):
                ttk.Button(khung, text="Lịch", style="Nho.TButton", command=lambda b=b, n="ĐÃ học" in nhan:
                           chon_vao(self, cha.cfg, b, n)).grid(row=r, column=2, padx=(4, 0))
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
        self.dm = DanhMuc(os.path.join(os.path.dirname(self.lich_su), "danh_muc.json"), self.cfg)
        self.cho = queue.Queue()
        self.ban = False
        self.title("SST - Lập hồ sơ huấn luyện ATVSLĐ")
        dat_icon(self)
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
        s.configure("Chu.TButton", padding=(2, 2), foreground=DAM, borderwidth=0, relief="flat")
        s.map("Chu.TButton", background=[("active", NHAT)])
        s.configure("Nho.TButton", padding=(6, 4), width=0)
        s.configure("TEntry", padding=6, fieldbackground="white")
        s.configure("TCombobox", padding=5, fieldbackground="white")
        s.map("TCombobox", fieldbackground=[("readonly", "white")], selectbackground=[("readonly", "white")],
              selectforeground=[("readonly", "black")])
        s.configure("Treeview", rowheight=30, background="white", fieldbackground="white")
        s.configure("Treeview.Heading", background=NAVY, foreground="white", padding=6, relief="flat")
        s.map("Treeview.Heading", background=[("active", NAVY)])

    def _dung(self):
        dau = tk.Frame(self, bg=NAVY)
        dau.pack(fill="x")
        tk.Label(dau, text="Lập hồ sơ huấn luyện", bg=NAVY, fg="white",
                 font=(self.f, 14, "bold")).pack(side="left", padx=20, pady=8)
        self.trang_thai = tk.Label(dau, text="", bg=NAVY, fg=NGOC, padx=14)
        self.trang_thai.pack(side="right")
        cd = self._doc_cai_dat()
        self.v_goc, self.v_file = tk.StringVar(value=tim_goc(cd.get("goc")) or cd.get("goc", "")), tk.StringVar()
        self.noi_luu = {}                   # loại hồ sơ -> thư mục lưu quyết định; không có là thư mục tháng
        self.so = ttk.Notebook(self)
        self.so.pack(fill="both", expand=True)
        self.nhanh = LamNhanh(self.so, self)
        self.so.add(self.nhanh, text="Làm nhanh")
        t = ttk.Frame(self.so, padding=14)
        self.so.add(t, text="Bộ đã tạo")
        self._trang_bo(t)
        self.lam_moi()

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
            if loi:
                self.bao_loi(loi)
            else:
                self.thu(lambda: xong(kq))
        self.after(100, self._nhan)

    def can_phien(self):
        if not self.phien:
            raise ValueError("Chưa mở file. Chọn file học viên trước.")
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

    def chon_goc(self):
        d = filedialog.askdirectory(parent=self, title="Chọn thư mục năm hoặc thư mục HO SO HUAN LUYEN")
        if d:
            goc = tim_goc(d)
            if not goc:
                raise ValueError(f"Không thấy thư mục HO SO HUAN LUYEN trong {os.path.normpath(d)}.\n"
                                 "Chọn thư mục năm, ví dụ HỒ SƠ NĂM 2027.")
            self.v_goc.set(goc)

    def chon_file(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self.v_file.set(os.path.normpath(p))

    def mo(self):
        goc, tep = self.v_goc.get().strip(), self.v_file.get().strip()
        goc = tim_goc(goc)
        if not goc:
            raise ValueError("Chọn thư mục năm hoặc thư mục HO SO HUAN LUYEN.")
        self.v_goc.set(goc)
        if not os.path.isfile(tep):
            raise ValueError("Chọn file Excel.")
        if not P.la_noi_bo(tep):
            dich = os.path.splitext(tep)[0] + " - file nhap.xlsx"
            if os.path.exists(dich):
                tra = messagebox.askyesnocancel(
                    "Đã có file nhập", f"Đã có {os.path.basename(dich)}.\n\nCó: mở file đó.\nKhông: đọc lại danh "
                    "sách thành file nhập mới (giữ file cũ).", parent=self)
                if tra is None:
                    return
                if not tra:
                    return self.chon_nhom(tep)
            elif not tu_doc_duoc(doc_luoi(tep)):
                return self.chon_nhom(tep)
            else:
                bo = doc_file(tep)
                loi = [str(x) for x in bo.loi if x.muc == "loi" or "ngày sinh" in x.thong_bao]
                hoi = f"Công ty: {bo.cong_ty or 'chưa nhận ra, nhập ở bước sau'}\n"
                hoi += f"Đọc được {len(bo.hoc_vien)} người, {len(bo.lop)} lớp."
                if loi:
                    hoi += f"\n\nCó {len(loi)} dòng app không đọc được:\n" + "\n".join(loi[:8])
                tra = messagebox.askyesnocancel("Danh sách khách", hoi + "\n\nCó: tạo file nhập.\nKhông: tự chọn "
                                                "cách chia nhóm.", parent=self)
                if tra is None:
                    return
                if not tra:
                    return self.chon_nhom(tep)
                dich = self.tao_nhap(tep, dich, bo)
                if not dich:
                    return
            tep = dich
            self.v_file.set(tep)

        def xong(p):
            self.phien = p
            self._luu_cai_dat(goc=goc)
            self.lam_moi()
            thieu = thieu_thong_tin(p.bo)
            if thieu:
                messagebox.showwarning("File nhập thiếu thông tin", "\n\n".join(thieu) +
                                       f"\n\nBổ sung trong {os.path.basename(tep)} (hoặc trên màn hình) "
                                       "trước khi tạo hồ sơ.", parent=self)
        self.nen("Đang đọc file", lambda: P.Phien(goc, tep, self.cfg, self.lich_su), xong)

    def chon_nhom(self, tep=None):
        """Bảng xác nhận từng sheet của danh sách là loại hồ sơ, nhóm nào."""
        if not os.path.isdir(self.v_goc.get().strip()):
            raise ValueError("Chọn thư mục HO SO HUAN LUYEN trước.")
        if not tep:
            tep = filedialog.askopenfilename(parent=self, title="Danh sách học viên",
                                             filetypes=[("Excel", "*.xlsx *.xls")])
            if not tep:
                return
            tep = os.path.normpath(tep)
        if P.la_noi_bo(tep):
            raise ValueError("Đây là file nhập của app. Chọn file danh sách gốc của khách.")
        h = HopChonNhom(self, tep, os.path.join(os.path.dirname(self.lich_su), "mau_danh_sach.json"))
        self.wait_window(h)
        if not h.kq:
            return
        goc, i = os.path.splitext(tep)[0] + " - file nhap", 1
        dich = goc + ".xlsx"
        while os.path.exists(dich):          # không ghi đè file nhập đã có
            i += 1
            dich = f"{goc} {i}.xlsx"
        dich = self.tao_nhap(tep, dich, h.kq)
        if not dich:
            return
        self.v_file.set(dich)
        self.mo()

    def tao_nhap(self, tep, dich, bo):
        """Tạo file nhập. Danh sách nhiều công ty thì mỗi công ty một file; trả file sẽ mở (None: dừng)."""
        def tao(dich, bo):
            P.tao_file_noi_bo(tep, dich, noi_dung=self.dm.lay("noi_dung"),
                              giang_vien=self.dm.lay("giang_vien"), bo=bo)
            return dich

        cac = tach_cong_ty(bo)
        if not cac:
            return tao(dich, bo)
        ds = "\n".join(f"  {t}: {len(b.hoc_vien)} người" for t, b in cac[:15])
        if len(cac) > 15:
            ds += f"\n  … và {len(cac) - 15} công ty nữa"
        tra = messagebox.askyesnocancel(
            "Nhiều công ty", f"Danh sách có {len(cac)} công ty:\n{ds}\n\nCó: tách mỗi công ty một bộ hồ sơ riêng.\n"
            "Không: gộp chung thành một bộ.", parent=self)
        if tra is None:
            return None
        if not tra:
            return tao(dich, bo)
        tep_ct = []
        for t, b in cac:
            ten = re.sub(r'[\\/:*?"<>|]+', " ", t).strip(" .")[:60]
            goc, i = f"{os.path.splitext(tep)[0]} - {ten} - file nhap", 1
            moi = goc + ".xlsx"
            while os.path.exists(moi):
                i += 1
                moi = f"{goc} {i}.xlsx"
            tep_ct.append(tao(moi, b))
        messagebox.showinfo(
            "Đã tách", f"Đã tạo {len(tep_ct)} file nhập cạnh file danh sách:\n" +
            "\n".join(f"  {os.path.basename(x)}" for x in tep_ct[:15]) +
            ("\n  …" if len(tep_ct) > 15 else "") +
            "\n\nApp đang mở công ty đầu tiên. Làm xong thì chọn file của công ty kế tiếp.", parent=self)
        return tep_ct[0]

    def nhap_da_hoc(self, san=None):
        """Nhập nhiều buổi đã học trong quá khứ một lần. san: [(ngày, mã lớp, giảng viên)] điền sẵn."""
        kq = NhapBuoi(self, self.can_phien(), san or []).cho()
        if kq:
            self.lam_moi()
        return kq

    def _giang_vien(self):
        p = self.can_phien()
        return list(dict.fromkeys(self.dm.lay("giang_vien") + [g for l in p.bo.lop for g in l.giang_vien] +
                                  [b.giang_vien for b in p.bo.buoi if b.giang_vien]))

    # ---------- bộ đã tạo ----------
    def _trang_bo(self, t):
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
        self.nhanh.ve()


def chay():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
            # Không có ID riêng thì taskbar hiện icon của Python
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("SST.HoSo")
        except Exception:
            pass
    UngDung().mainloop()
