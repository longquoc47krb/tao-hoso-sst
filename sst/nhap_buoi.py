"""Hộp nhập các buổi ĐÃ học trong quá khứ: mỗi dòng một đợt học tập trung, nhiều ngày, nhiều lớp.
App chỉ ghi đúng ngày, giờ người dùng nhập; không tự thêm ngày hay dời giờ."""
import tkinter as tk
from tkinter import messagebox, ttk

from .chon_ngay import chon_vao
from .co_ban import chuan
from .lich_xem import MO, NAVY
from .o_goi_y import OGoiY

COT = (("Các ngày đã học", 30), ("Giờ học mỗi ngày", 26), ("Lớp cùng dự", 26), ("Giảng viên", 26),
       ("STT vắng", 9))
HUONG_DAN = ("Mỗi dòng là một đợt học đã diễn ra. Ngày: 14,15,17/12/2026 hoặc 14-16/12/2026. "
             "Giờ: 07:30-11:30, 13:00-17:00. Lớp học chung một buổi thì ghi nhiều mã, cách nhau dấu phẩy "
             "(phần chung nhóm 3: ghi từ 2 mã N3).\nNgày nào khác giờ, khác lớp, khác giảng viên hoặc khác người vắng "
             "thì ghi dòng riêng. Chỉ ghi ngày, giờ đã học thật; thiếu giờ thì xếp lịch học bù.")


class NhapBuoi(tk.Toplevel):
    def __init__(self, app, phien, san=()):
        """san: [(các ngày, mã lớp, giảng viên)] điền sẵn. Kết quả ở .kq (None nếu đóng)."""
        super().__init__(app)
        self.app, self.p, self.kq = app, phien, None
        self.title("Nhập buổi đã học")
        self.transient(app)
        self.configure(bg="white")
        ttk.Label(self, text=HUONG_DAN, foreground=MO, wraplength=1040, padding=(12, 10)).pack(anchor="w")
        self.bang = ttk.Frame(self, padding=(12, 0))
        self.bang.pack(fill="both", expand=True)
        for c, (chu, rong) in enumerate(COT):
            tk.Label(self.bang, text=chu, bg=NAVY, fg="white", anchor="w", padx=8, pady=6).grid(
                row=0, column=c, sticky="we")
            self.bang.columnconfigure(c, weight=rong)
        self.dong = []
        for ngay, lop, gv in list(san)[:15]:
            self.them(ngay, "", lop, gv)
        while len(self.dong) < 3:
            self.them()
        duoi = ttk.Frame(self, padding=12)
        duoi.pack(fill="x")
        ttk.Button(duoi, text="Thêm dòng", command=self.them_dong).pack(side="left")
        ttk.Button(duoi, text="Ghi các buổi đã học", style="Chinh.TButton", command=self.ghi).pack(side="right")
        ttk.Button(duoi, text="Đóng", command=self.destroy).pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())

    def cho(self):
        self.wait_visibility()
        self.grab_set()
        self.wait_window()
        return self.kq

    def them(self, *gia_tri):
        r = len(self.dong) + 1
        bien = [tk.StringVar(value=x) for x in (list(gia_tri) + [""] * 5)[:5]]
        for c, (b, (_, rong)) in enumerate(zip(bien, COT)):
            if c == 2:
                w = ttk.Combobox(self.bang, textvariable=b, values=[l.ma for l in self.p.bo.lop], width=rong)
                cu = [b.get()]
                # chọn trong danh sách thì nối thêm mã, không thay mã đã ghi
                w.bind("<Button-1>", lambda e, b=b, cu=cu: cu.__setitem__(0, b.get()), add="+")
                w.bind("<<ComboboxSelected>>", lambda e, b=b, cu=cu: b.set(", ".join(dict.fromkeys(
                    [x.strip() for x in cu[0].split(",") if x.strip()] + [b.get()]))))
            elif c == 3:
                w = OGoiY(self.bang, b, self.app._giang_vien, 1, lambda x: self.app.dm.them("giang_vien", x), rong)
            elif c == 0:
                w = ttk.Frame(self.bang)
                ttk.Button(w, text="Lịch", style="Nho.TButton",
                           command=lambda b=b: chon_vao(self, self.app.cfg, b)).pack(side="right")
                ttk.Entry(w, textvariable=b, width=rong - 6).pack(side="left", fill="x", expand=True, padx=(0, 4))
            else:
                w = ttk.Entry(self.bang, textvariable=b, width=rong)
            w.grid(row=r, column=c, sticky="we", padx=2, pady=3)
        self.dong.append(bien)

    def them_dong(self):
        # cùng đợt thường cùng khung giờ, lớp, giảng viên; ngày để trống cho người dùng tự ghi
        truoc = next((d for d in reversed(self.dong) if any(b.get().strip() for b in d)), None)
        self.them(*(["", *(b.get() for b in truoc[1:4])] if truoc else []))

    def ghi(self):
        from .phien import doc_dong_da_hoc
        try:
            dong = [doc_dong_da_hoc(i, *(b.get() for b in d)) for i, d in enumerate(self.dong, 1)
                    if any(chuan(b.get()) for b in (d[0], d[1], d[4])) or
                    (chuan(d[2].get()) and chuan(d[3].get()))]
            if not dong:
                raise ValueError("Chưa nhập dòng nào.")
            ngay = sorted({n for d in dong for n in d[0]})
            so = sum(len(d[0]) * len(d[1]) for d in dong)
            if not messagebox.askyesno(
                    "Xác nhận đã học", f"Ghi {so} buổi Đã học trong {len(ngay)} ngày: "
                    f"{', '.join(f'{n:%d/%m/%Y}' for n in ngay)}?\n\nChỉ chọn Có nếu các buổi này đã diễn ra "
                    "đúng ngày, giờ, giảng viên và người dự như đã nhập.", parent=self):
                return
            self.kq = self.p.nhap_da_hoc(dong)
        except Exception as e:
            messagebox.showerror("Chưa ghi buổi nào", str(e) or type(e).__name__, parent=self)
            return
        self.destroy()
