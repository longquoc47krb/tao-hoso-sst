"""Chọn ngày trên lịch. Chủ nhật và ngày lễ không chọn được."""
import calendar
import tkinter as tk
from datetime import date
from tkinter import ttk

from .co_ban import doc_cac_ngay
from .lich_xem import MO, NAVY, NHAT

CHON, CAM, DO = "#0A5FD1", "#FFD9A0", "#B3261E"


def rut_gon(ds):
    """[ngày] -> '14,15/12/2026, 04/01/2027' (đọc lại được bằng doc_cac_ngay)."""
    theo_thang = {}
    for d in sorted(set(ds)):
        theo_thang.setdefault((d.year, d.month), []).append(f"{d.day:02d}")
    return ", ".join(f"{','.join(ng)}/{m:02d}/{y}" for (y, m), ng in theo_thang.items())


def la_ngay_nghi(d, cfg):
    return (d.weekday() == 6 or f"{d:%d/%m}" in cfg.get("ngay_le_co_dinh", [])
            or f"{d:%d/%m/%Y}" in cfg.get("ngay_le_them", {}).get(str(d.year), []))


class ChonNgay(tk.Toplevel):
    """self.kq: [ngày] sau khi chọn, None nếu đóng.
    nhieu=True: chọn nhiều ngày học. nhieu=False: một ngày (ngày quyết định, ngày ký)."""

    def __init__(self, cha, cfg, dang=(), nhieu=True, ban=None):
        super().__init__(cha)
        self.cfg, self.nhieu, self.kq = cfg, nhieu, None
        self.ban = ban or {}          # {ngày: lý do}: học viên của lớp này đã học lớp khác; vẫn chọn được
        self.chon = set(dang)
        moc = min(self.chon) if self.chon else date.today()
        self.nam, self.thang = moc.year, moc.month
        self.title("Chọn ngày học" if nhieu else "Chọn ngày")
        self.resizable(False, False)
        self.configure(bg="white")
        self.transient(cha.winfo_toplevel())
        h = ttk.Frame(self, padding=(12, 10, 12, 4))
        h.pack(fill="x")
        ttk.Button(h, text="‹", width=3, command=lambda: self.doi(-1)).pack(side="left")
        ttk.Button(h, text="›", width=3, command=lambda: self.doi(1)).pack(side="right")
        self.l_thang = ttk.Label(h, anchor="center", font=("", 12, "bold"))
        self.l_thang.pack(fill="x", expand=True)
        self.luoi = tk.Frame(self, bg="white", padx=12)
        self.luoi.pack()
        self.l_chon = ttk.Label(self, foreground=MO, wraplength=300, padding=(12, 6))
        if nhieu:
            self.l_chon.pack(anchor="w")
            self.l_ban = ttk.Label(self, foreground=DO, wraplength=300, padding=(12, 0, 12, 6))
            if self.ban:
                self.l_ban.pack(anchor="w")
            h = ttk.Frame(self, padding=(12, 0, 12, 10))
            h.pack(fill="x")
            ttk.Button(h, text="Xong", style="Chinh.TButton", command=self.xong).pack(side="right")
            ttk.Button(h, text="Bỏ hết", command=self.bo_het).pack(side="left")
        self.bind("<Escape>", lambda e: self.destroy())
        self.ve()

    def doi(self, buoc):
        t = self.thang - 1 + buoc
        self.nam, self.thang = self.nam + t // 12, t % 12 + 1
        self.ve()

    def ve(self):
        self.l_thang.config(text=f"Tháng {self.thang}/{self.nam}")
        for w in self.luoi.winfo_children():
            w.destroy()
        for c, thu in enumerate(("T2", "T3", "T4", "T5", "T6", "T7", "CN")):
            tk.Label(self.luoi, text=thu, bg="white", fg=MO).grid(row=0, column=c, pady=2)
        for r, tuan in enumerate(calendar.monthcalendar(self.nam, self.thang), 1):
            for c, so in enumerate(tuan):
                if not so:
                    continue
                d = date(self.nam, self.thang, so)
                dang = d in self.chon
                khoa_ = not dang and la_ngay_nghi(d, self.cfg)
                nut = tk.Button(self.luoi, text=str(so), width=3, relief="flat", bd=0, pady=4,
                          bg=(DO if d in self.ban else CHON) if dang else "white" if khoa_ else CAM if d in self.ban
                          else NHAT, fg="white" if dang else NAVY,
                          disabledforeground="#C3C9D4", state="disabled" if khoa_ else "normal",
                          command=lambda d=d: self.bam(d))
                nut.grid(row=r, column=c, padx=1, pady=1)
        self.l_chon.config(text=f"Đã chọn {len(self.chon)} ngày: {rut_gon(self.chon)}" if self.chon
                           else "Bấm vào các ngày đã học.")
        if self.nhieu and self.ban:
            trung = [f"{d:%d/%m}: {self.ban[d]}" for d in sorted(self.chon) if d in self.ban]
            self.l_ban.config(text="Trùng ngày\n" + "\n".join(trung) if trung
                              else "Ô màu cam: có học viên của lớp này đang học lớp khác.")

    def bam(self, d):
        if not self.nhieu:
            self.chon = {d}
            return self.xong()
        self.chon ^= {d}
        self.ve()

    def bo_het(self):
        self.chon = set()
        self.ve()

    def xong(self):
        self.kq = sorted(self.chon)
        self.destroy()


def chon_vao(cha, cfg, bien, nhieu=True, ban=None):
    """Mở lịch cho một ô ngày và ghi kết quả vào ô."""
    cu = cha.grab_current()
    h = ChonNgay(cha, cfg, doc_cac_ngay(bien.get()) or (), nhieu, ban)
    x, y = cha.winfo_pointerx(), cha.winfo_pointery()
    h.update_idletasks()
    h.geometry(f"+{max(0, min(x - 60, h.winfo_screenwidth() - h.winfo_reqwidth()))}"
               f"+{max(0, min(y - 40, h.winfo_screenheight() - h.winfo_reqheight() - 60))}")
    h.wait_visibility()
    h.grab_set()
    cha.wait_window(h)
    if cu:
        cu.grab_set()
    if h.kq is not None:
        bien.set(rut_gon(h.kq) if nhieu else f"{h.kq[0]:%d/%m/%Y}")
