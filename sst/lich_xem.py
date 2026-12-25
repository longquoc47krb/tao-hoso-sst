"""Phần nhìn giống trang xếp lịch: khung cuộn, lịch 7 cột, bốn con số, khung tải file."""
import tkinter as tk
from datetime import timedelta
from tkinter import ttk

from .tinh_gio import la_ngay_nghi

NAVY, XANH, DAM, NGOC = "#0B2545", "#0077FF", "#0A5FD1", "#1FBFC4"
NHAT, VIEN, MO = "#E9F3FF", "#CBD8EA", "#4B5F7A"
THU = ("T2", "T3", "T4", "T5", "T6", "T7", "CN")
MAU = {"ghep": (NAVY, "white"), "44": (DAM, "white"), "25": (NGOC, NAVY), "SCC": ("#BFDCFF", NAVY),
       "62": ("#A9ECEE", NAVY)}


class KhungCuon(ttk.Frame):
    """Cả trang cuộn dọc như trang web. Nội dung đặt trong .trong"""

    def __init__(self, cha):
        super().__init__(cha)
        self.cv = tk.Canvas(self, bg="white", highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.trong = ttk.Frame(self.cv)
        w = self.cv.create_window(0, 0, window=self.trong, anchor="nw")
        self.trong.bind("<Configure>", lambda e: self.cv.configure(scrollregion=(0, 0, e.width, e.height)))
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(w, width=e.width))
        for su_kien in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind_all(su_kien, self._lan, add="+")

    def _lan(self, e):
        w = e.widget
        if not isinstance(w, tk.Misc) or not str(w).startswith(str(self)) or w.winfo_class() in ("Treeview", "TCombobox"):
            return
        if self.trong.winfo_height() > self.cv.winfo_height():
            self.cv.yview_scroll(-3 if e.num == 4 or e.delta > 0 else 3, "units")


class ConSo(tk.Frame):
    """Bốn con số lớn kèm chú thích."""

    def __init__(self, cha, phong):
        super().__init__(cha, bg="white")
        self.o = []
        for i in range(4):
            f = tk.Frame(self, bg="white")
            f.grid(row=0, column=i, sticky="nw", padx=(0, 16))
            self.columnconfigure(i, weight=1, uniform="so")
            so = tk.Label(f, bg="white", fg=NAVY, font=(phong, 24, "bold"))
            so.pack(anchor="w")
            chu = tk.Label(f, bg="white", fg=MO)
            chu.pack(anchor="w")
            self.o.append((so, chu))

    def dat(self, bo):
        hl = [b for b in bo.buoi if b.trang_thai != "Hủy"] if bo else []
        nguoi = [sum(1 for h in bo.hoc_vien if set(h.lop) & set(b.lop)) for b in hl]
        cuoi = max([b.ngay for b in hl] + [d for l in (bo.lop if bo else []) for d in l.ngay], default=None)
        for (so, chu), (s, c) in zip(self.o, (
                (f"{sum(len(h.lop) > 1 for h in bo.hoc_vien)}/{len(bo.hoc_vien)}" if bo else "–",
                 "học viên học từ 2 lớp"),
                (str(len(hl)) if bo else "–", "buổi học trong lịch"),
                (str(max(nguoi, default=0)) if bo else "–", "người học đông nhất một buổi"),
                (f"{cuoi:%d/%m}" if cuoi else "–", "ngày kết thúc"))):
            so.config(text=s)
            chu.config(text=c)


class Lich(tk.Frame):
    """Lịch tuần T2..CN. Bấm vào một thẻ thì gọi bam(chỉ số buổi trong danh sách đã đưa vào)."""

    def __init__(self, cha, phong, bam):
        super().__init__(cha, bg=VIEN, padx=1, pady=1)
        self.phong, self.bam, self.the = phong, bam, []
        for i in range(7):
            self.columnconfigure(i, weight=1, uniform="ngay")

    def dat(self, bo, ds, cfg):
        for w in self.winfo_children():
            w.destroy()
        self.the = []
        hl = [(i, b) for i, b in enumerate(ds) if b.trang_thai != "Hủy"]
        for c, t in enumerate(THU):
            tk.Label(self, text=t, bg=NAVY, fg="white", anchor="w", padx=8, pady=5,
                     font=(self.phong, 10, "bold")).grid(row=0, column=c, sticky="nsew", padx=(0, 1), pady=(0, 1))
        if not hl:
            tk.Label(self, text="Chưa có buổi học. Chọn khoảng ngày rồi bấm Xếp lịch.", bg="white", fg=MO,
                     pady=30).grid(row=1, column=0, columnspan=7, sticky="nsew")
            return
        ngay_cua = {}
        for _, b in hl:
            ngay_cua.setdefault(tuple(b.lop), set()).add(b.ngay)
        tuan = sorted({b.ngay - timedelta(b.ngay.weekday()) for _, b in hl})
        for r, dau in enumerate(tuan, 1):
            for c in range(7):
                d = dau + timedelta(c)
                nghi = la_ngay_nghi(d, cfg)
                nen = NHAT if nghi else "white"
                o = tk.Frame(self, bg=nen, padx=4, pady=4, height=90)
                o.grid(row=r, column=c, sticky="nsew", padx=(0, 1), pady=(0, 1))
                tk.Label(o, text=f"{THU[c]} {d:%d/%m}" + (" · nghỉ" if nghi else ""), bg=nen, fg=MO,
                         anchor="w").pack(fill="x")
                for i, b in sorted((x for x in hl if x[1].ngay == d), key=lambda x: (x[1].tu, x[1].lop)):
                    self._the(o, i, b, bo, sorted(ngay_cua[tuple(b.lop)]))
                tk.Frame(o, bg=nen, width=1, height=30).pack()

    def _the(self, o, i, b, bo, cac_ngay):
        l = bo.tim_lop(b.lop[0]) if b.lop else None
        nen, chu = MAU["ghep"] if len(b.lop) > 1 else MAU.get(l.nghi_dinh if l else "44", MAU["44"])
        n = sum(1 for h in bo.hoc_vien if set(h.lop) & set(b.lop))
        thu = f", ngày {cac_ngay.index(b.ngay) + 1}/{len(cac_ngay)}" if len(cac_ngay) > 1 else ""
        the = tk.Label(o, bg=nen, fg=chu, justify="left", anchor="w", padx=6, pady=4, cursor="hand2",
                       font=(self.phong, 9), wraplength=130,
                       text=f"{', '.join(b.lop)}\n{n} người{thu}\n{b.tu:%H:%M}-{b.den:%H:%M}"
                            f"{' · đã học' if b.trang_thai == 'Đã học' else ''}\n{b.giang_vien}")
        the.pack(fill="x", pady=2)
        the.bind("<Button-1>", lambda e: self.bam(i))
        the.bind("<Configure>", lambda e: e.widget.config(wraplength=max(60, e.width - 14)))
        self.the.append(the)


class KhungTai(tk.Canvas):
    """Ô viền đứt trên nền xanh đậm: nút Chọn file Excel và tên file đang chọn."""

    def __init__(self, cha, bien, chon):
        super().__init__(cha, bg=NAVY, height=76, highlightthickness=0)
        nut = ttk.Button(self, text="Chọn file Excel", style="Tai.TButton", command=chon)
        nhan = tk.Label(self, bg=NAVY, fg="white", anchor="w")

        def ghi(*_):
            nhan.config(text=bien.get() or "Chưa chọn file (file nhập hoặc danh sách học viên của khách).")
        bien.trace_add("write", ghi)
        ghi()
        a = self.create_window(16, 38, window=nut, anchor="w")
        b = self.create_window(200, 38, window=nhan, anchor="w")

        def ve(e):
            self.delete("vien")
            self.create_rectangle(2, 2, e.width - 3, e.height - 3, outline="#5F87BB", width=2, dash=(6, 4),
                                  tags="vien")
            x = self.bbox(a)[2] + 18
            self.coords(b, x, 38)
            self.itemconfigure(b, width=max(100, e.width - x - 12))
        self.bind("<Configure>", ve)
