"""Bảng xác nhận: mỗi sheet của danh sách là loại hồ sơ, nhóm nào. Một file có thể gộp nhiều loại."""
import os
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

from . import chon_nhom as C
from .co_ban import chu_cong_ty, chuan
from .ten_cong_ty import tach_cong_ty
from .lich_xem import MO, NAVY, NHAT, KhungCuon

KIEU = {"sheet": "Cả sheet một nhóm", "cot": "Theo cột ghi nhóm", "matran": "Ma trận đánh dấu",
        "bo": "Không lấy sheet này"}
KHONG = "(không có)"
GO_TAY = "ATVSLĐ nhóm 3 – nhập nội dung khác…"


def _chu_cai(c):
    from openpyxl.utils import get_column_letter
    return get_column_letter(c + 1)


class HopChonNhom(tk.Toplevel):
    """self.kq là BoDuLieu sau khi bấm Tiếp tục, None nếu đóng hộp."""

    def __init__(self, app, duong_dan, tep_nho):
        super().__init__(app)
        self.app, self.kq, self.duong_dan = app, None, duong_dan
        self.luoi = C.doc_luoi(duong_dan)
        if not self.luoi:
            self.destroy()
            raise ValueError("File không có dữ liệu.")
        self.tep_nho = tep_nho
        self.ch = C.lay_cau_hinh(tep_nho, self.luoi)
        self.noi_dung = app.dm.lay("noi_dung")
        for ch in self.ch.values():               # nội dung nhóm 3 đọc được từ file hoặc đã nhớ
            for n in [ch["nhom"], *ch["gia_tri"].values(), *ch["danh_dau"].values()]:
                if n.startswith(C.N3) and n != C.N3_THEO_COT and n[len(C.N3):] not in self.noi_dung:
                    self.noi_dung.append(n[len(C.N3):])
        self.lua_chon = [C.BO_QUA] + list(C.cac_nhom(self.noi_dung)) + [GO_TAY]
        self.title(f"Danh sách gồm những gì: {os.path.basename(duong_dan)}")
        self.geometry("1060x740")
        self.transient(app)

        duoi = ttk.Frame(self, padding=(16, 8))
        duoi.pack(side="bottom", fill="x")
        ttk.Button(duoi, text="Tiếp tục", style="Chinh.TButton", command=lambda: app.thu(self.xong)).pack(side="right")
        ttk.Button(duoi, text="Hủy", command=self.destroy).pack(side="right", padx=8)
        ttk.Label(duoi, text="Người không ghi Lần đầu / Định kỳ thì tính là").pack(side="left")
        self.v_moi_sheet = tk.BooleanVar(value=False)
        if len(self.luoi) > 1:
            ttk.Checkbutton(self, text="Mỗi sheet là một công ty (sheet không ghi tên công ty thì lấy tên sheet)",
                            variable=self.v_moi_sheet, padding=(16, 0)).pack(side="bottom", anchor="w")
        self.v_loai = tk.StringVar(value="Lần đầu")
        ttk.Combobox(duoi, textvariable=self.v_loai, values=["Lần đầu", "Định kỳ", "Huấn luyện lại"],
                     state="readonly", width=16).pack(side="left", padx=8)

        dau = ttk.Frame(self, padding=(16, 10))
        dau.pack(fill="x")
        self.v_sheet = tk.StringVar(value=next((k for k, c in self.ch.items() if self.chua_ro(c)),
                                               next((k for k, c in self.ch.items() if c["kieu"] != "bo"),
                                                    next(iter(self.luoi)))))
        kb = KhungCuon(dau)
        kb.cv.configure(height=min(220, 36 + 40 * len(self.luoi)))
        kb.pack(fill="x")
        self.bang = kb.trong
        h = ttk.Frame(dau)
        h.pack(fill="x", pady=(10, 4))
        self.l_sheet = ttk.Label(h, font=(app.f, 11, "bold"))
        self.l_sheet.pack(side="left")
        ttk.Label(h, text="Dòng tiêu đề").pack(side="left", padx=(12, 0))
        self.v_dong = tk.StringVar()
        sp = ttk.Spinbox(h, from_=1, to=30, textvariable=self.v_dong, width=5, command=self.doi_dong)
        sp.pack(side="left", padx=8)
        sp.bind("<Return>", lambda e: self.doi_dong())
        sp.bind("<FocusOut>", lambda e: self.doi_dong())
        self.xem = ttk.Treeview(dau, show="headings", height=4)
        self.xem.pack(fill="x")
        sb = ttk.Scrollbar(dau, orient="horizontal", command=self.xem.xview)
        sb.pack(fill="x")
        self.xem.configure(xscrollcommand=sb.set)

        khung = KhungCuon(self)
        khung.pack(fill="both", expand=True)
        self.than = ttk.Frame(khung.trong, padding=(16, 6))
        self.than.pack(fill="x")
        self.ve()
        self.grab_set()

    # ---------- vẽ ----------
    def doi_dong(self):
        ch = self.ch[self.v_sheet.get()]
        s = self.v_dong.get().strip()
        if s.isdigit() and int(s) >= 1 and int(s) - 1 != ch["dong"]:
            ch["dong"] = int(s) - 1
            luoi = self.luoi[self.v_sheet.get()]
            ch["cot"] = C.doan_cot(C.tieu_de_cot(luoi, ch["dong"]))
            ch["cot_nhom"], ch["danh_dau"] = None, {}
            self.ve()

    @staticmethod
    def chua_ro(ch):
        """Sheet có người mà chưa biết là nhóm nào."""
        if ch["kieu"] == "sheet":
            return ch["nhom"] == C.BO_QUA
        nhan = {"cot": ch["gia_tri"], "matran": ch["danh_dau"]}.get(ch["kieu"])
        return nhan is not None and all(n == C.BO_QUA for n in nhan.values())

    def ve_bang(self):
        """Mỗi sheet một dòng: số người, cách chia, nhóm."""
        for w in self.bang.winfo_children():
            w.destroy()
        for c, (chu, rong) in enumerate((("Sheet", 2), ("Số người", 0), ("Cách chia", 0), ("Loại hồ sơ, nhóm", 3), ("", 0))):
            tk.Label(self.bang, text=chu, bg=NHAT, fg=NAVY, anchor="w", padx=8, pady=5).grid(row=0, column=c, sticky="we")
            self.bang.columnconfigure(c, weight=rong)
        nguoc = {v: k for k, v in KIEU.items()}
        for r, (s, ch) in enumerate(self.ch.items(), 1):
            n = C.so_nguoi(self.luoi[s], ch["dong"], ch["cot"])
            ttk.Label(self.bang, text=s, wraplength=220, font=(self.app.f, 10, "bold") if s == self.v_sheet.get() else None
                      ).grid(row=r, column=0, sticky="w", padx=8, pady=2)
            ttk.Label(self.bang, text=n or "–").grid(row=r, column=1, sticky="w", padx=8)
            vk = tk.StringVar(value=KIEU[ch["kieu"]])
            cb = ttk.Combobox(self.bang, textvariable=vk, values=list(KIEU.values()), state="readonly", width=20)
            cb.grid(row=r, column=2, padx=4)
            cb.bind("<<ComboboxSelected>>", lambda e, s=s, vk=vk: self.doi_kieu(s, nguoc[vk.get()]))
            cb.bind("<MouseWheel>", lambda e: "break")
            if ch["kieu"] == "sheet":
                vn = tk.StringVar(value=ch["nhom"] if ch["nhom"] != C.BO_QUA else "Chưa chọn nhóm")
                cb = ttk.Combobox(self.bang, textvariable=vn, values=self.lua_chon[1:], state="readonly", width=44)
                cb.grid(row=r, column=3, sticky="we", padx=4)
                cb.bind("<<ComboboxSelected>>", lambda e, ch=ch, vn=vn: self.chon_nhom(
                    vn.get(), lambda x: ch.__setitem__("nhom", x)))
                cb.bind("<MouseWheel>", lambda e: "break")
            else:
                nhan = {"cot": ch["gia_tri"], "matran": ch["danh_dau"]}.get(ch["kieu"], {})
                co = list(dict.fromkeys(n for n in nhan.values() if n != C.BO_QUA))
                chu = "" if ch["kieu"] == "bo" else "Chưa chọn nhóm" if not co else \
                    ", ".join(co) if len(co) < 3 else f"{len(co)} nhóm: {', '.join(co[:2])}…"
                ttk.Label(self.bang, text=chu, wraplength=360).grid(row=r, column=3, sticky="w", padx=8)
            ttk.Button(self.bang, text="Chi tiết", style="Nho.TButton", command=lambda s=s: (
                self.v_sheet.set(s), self.ve())).grid(row=r, column=4, padx=4)
            if self.chua_ro(ch):
                tk.Label(self.bang, text="●", fg="#B3261E", bg="white").grid(row=r, column=5, padx=(0, 6))

    def doi_kieu(self, s, kieu):
        self.ch[s]["kieu"] = kieu
        self.v_sheet.set(s)
        self.ve()

    def chon_nhom(self, nhan, ghi):
        """Ghi nhóm vừa chọn; mục 'nhập nội dung khác' thì hỏi nội dung trước."""
        if nhan == GO_TAY:
            nd = chuan(simpledialog.askstring("Nhóm 3", "Nội dung huấn luyện nhóm 3:", parent=self))
            if nd:
                nd = (self.app.dm.them("noi_dung", nd) or [nd])[0]     # nhớ cho lần sau
            nhan = self.them_noi_dung(nd) if nd else None
        if nhan:
            ghi(nhan)
        self.ve()

    def ve(self):
        self.ve_bang()
        sheet = self.v_sheet.get()
        luoi, ch = self.luoi[sheet], self.ch[sheet]
        kieu = ch["kieu"]
        self.l_sheet.config(text=f"Chi tiết sheet {sheet}")
        td = C.tieu_de_cot(luoi, ch["dong"])
        ten = [f"{_chu_cai(c)}: {t or '(trống)'}" for c, t in enumerate(td)]
        self.v_dong.set(str(ch["dong"] + 1))
        cot = [str(c) for c in range(len(td))]
        self.xem.configure(columns=cot)
        for c, t in zip(cot, ten):
            self.xem.heading(c, text=t)
            self.xem.column(c, width=130, stretch=False, anchor="w")
        self.xem.delete(*self.xem.get_children())
        for r in luoi[ch["dong"] + 1:ch["dong"] + 6]:
            self.xem.insert("", "end", values=[chuan(x) for x in r])

        for w in self.than.winfo_children():
            w.destroy()
        r = 0

        def hang(nhan, gia_tri, chon, ghi, dam=False):
            nonlocal r
            ttk.Label(self.than, text=nhan, wraplength=360, font=(self.app.f, 10, "bold") if dam else None).grid(
                row=r, column=0, sticky="w", pady=2, padx=(0, 12))
            v = tk.StringVar(value=gia_tri)
            cb = ttk.Combobox(self.than, textvariable=v, values=chon, state="readonly", width=46)
            cb.grid(row=r, column=1, sticky="w", pady=2)
            cb.bind("<<ComboboxSelected>>", lambda e: self.chon_nhom(v.get(), ghi) if chon is self.lua_chon
                    else ghi(v.get()))
            cb.bind("<MouseWheel>", lambda e: "break")      # lăn chuột không đổi lựa chọn
            r += 1

        def chu(s):
            nonlocal r
            ttk.Label(self.than, text=s, foreground=MO).grid(row=r, column=0, columnspan=2, sticky="w", pady=(10, 2))
            r += 1

        if kieu == "bo":
            chu("Sheet này không đưa vào hồ sơ.")
            return
        if kieu == "cot":
            def doi_cot(x):
                ch["cot_nhom"], ch["gia_tri"] = ten.index(x), {}
                self.ve()
            c = ch["cot_nhom"]
            hang("Cột ghi nhóm", "" if c is None else ten[c], ten, doi_cot, True)
            if c is not None:
                chu("Mỗi giá trị trong cột là nhóm nào:")
                for g in C.cac_gia_tri(luoi, ch["dong"], ch["cot"], c):
                    ch["gia_tri"].setdefault(g, C.goi_y(g))
                    hang(g, ch["gia_tri"][g], self.lua_chon, lambda x, g=g: ch["gia_tri"].__setitem__(g, x))
        elif kieu == "matran":
            chu("Chọn nhóm cho từng cột đánh dấu. Ô không trống (trừ 0, -, không) là có học.")
            dung = set(ch["cot"].values())
            for c, t in enumerate(td):
                if c in dung or not t or t.strip().lower() == "stt":
                    continue
                ch["danh_dau"].setdefault(c, C.goi_y(t))
                hang(ten[c], ch["danh_dau"][c], self.lua_chon, lambda x, c=c: ch["danh_dau"].__setitem__(c, x))

        chu("Cột thông tin học viên:")

        def dat(k, x):
            if x == KHONG:
                ch["cot"].pop(k, None)
            else:
                ch["cot"][k] = ten.index(x)
            self.ve()
        for k, nhan, _ in C.COT:
            c = ch["cot"].get(k)
            hang(nhan, KHONG if c is None else ten[c], [KHONG] + ten, lambda x, k=k: dat(k, x))

    def them_noi_dung(self, nd):
        """Thêm một nội dung nhóm 3 gõ tay vào danh sách chọn; trả nhãn của nó."""
        if nd not in self.noi_dung:
            self.noi_dung.append(nd)
            self.lua_chon = [C.BO_QUA] + list(C.cac_nhom(self.noi_dung)) + [GO_TAY]
        return C.N3 + nd

    # ---------- xong ----------
    def xong(self):
        self.doi_dong()
        bo, bo_qua = C.lap_bo(self.luoi, self.ch, self.v_loai.get(), self.duong_dan, self.v_moi_sheet.get())
        if not bo.hoc_vien:
            raise ValueError("Chưa có ai được xếp vào nhóm. Kiểm tra cột Họ và tên và nhóm đã chọn.")
        chu = [f"Công ty: {chu_cong_ty(bo.cong_ty) or 'chưa nhận ra, nhập ở bước sau'}",
               f"Đọc được {len(bo.hoc_vien)} người:"]
        chu += [f"  {l.ma}{' – ' + l.noi_dung if l.noi_dung else ''} ({l.loai}): "
                f"{sum(l.ma in h.lop for h in bo.hoc_vien)} người" for l in bo.lop]
        if bo_qua:
            chu += ["", f"BỎ QUA {len(bo_qua)} dòng:"]
            chu += [f"  {s} dòng {r}: {t} ({ly})" for s, r, t, ly in bo_qua[:10]]
            if len(bo_qua) > 10:
                chu.append(f"  … và {len(bo_qua) - 10} dòng nữa")
        cac = tach_cong_ty(bo)
        loi = bo.loi
        if cac:
            chu[0] = f"Danh sách có {len(cac)} công ty, mỗi công ty một bộ hồ sơ riêng:"
            chu[1:1] = [f"  {t}: {len(b.hoc_vien)} người" for t, b in cac[:12]] + \
                       ([f"  … và {len(cac) - 12} công ty nữa"] if len(cac) > 12 else []) + [""]
            loi = [x for x in bo.loi if "Tên công ty" not in str(x) and "tên công ty" not in str(x)]
        if loi:
            chu += ["", "XEM LẠI:"] + [f"  {x}" for x in loi[:8]]
            if len(loi) > 8:
                chu.append(f"  … và {len(loi) - 8} mục nữa")
        sot = [f"{s} ({n} người)" for s, ch in self.ch.items() if ch["kieu"] == "bo"
               and (n := C.so_nguoi(self.luoi[s], ch["dong"], ch["cot"]))]
        if sot:
            chu += ["", f"Không lấy sheet: {', '.join(sot)}"]
        if messagebox.askyesno("Đúng chưa?", "\n".join(chu) + "\n\nTạo file nhập?", parent=self):
            self.kq = bo
            C.nho_cau_hinh(self.tep_nho, self.luoi, self.ch)
            self.destroy()
