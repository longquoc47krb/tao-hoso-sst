"""Ô nhập có gợi ý khi gõ (không cần dấu), chọn một hoặc nhiều mục, và hộp sửa danh mục."""
import tkinter as tk
from tkinter import ttk

from .co_ban import chuan, khoa
from .danh_muc import LOAI
from .lich_xem import MO, NAVY, NHAT, VIEN


def loc(ds, go):
    """Các mục có đủ những từ đang gõ, không phân biệt dấu; mục có từ bắt đầu bằng chữ đang gõ đứng trước."""
    tu = khoa(go).split()
    if not tu:
        return list(ds)
    hop = [x for x in ds if all(t in khoa(x) for t in tu)]
    dau = lambda x: all(any(w.startswith(t) for w in khoa(x).split()) for t in tu)
    return sorted(hop, key=lambda x: not dau(x))


class OGoiY(ttk.Frame):
    """nguon(): danh sách gợi ý. toi_da > 1: chọn nhiều, cách nhau dấu phẩy. them(chữ): bổ sung vào danh mục."""

    def __init__(self, cha, bien, nguon, toi_da=1, them=None, width=24):
        super().__init__(cha)
        self.bien, self.nguon, self.toi_da, self.them = bien, nguon, toi_da, them
        self.hop = None
        self.nut = ttk.Button(self, text="▾", style="Nho.TButton", takefocus=False, command=self.bat_tat)
        self.nut.pack(side="right", padx=(2, 0))
        self.o = ttk.Entry(self, textvariable=bien, width=width)
        self.o.pack(side="left", fill="x", expand=True)
        self.o.bind("<KeyRelease>", self._go)
        self.o.bind("<Button-1>", lambda e: self.after_idle(self.mo), add="+")
        self.o.bind("<Down>", lambda e: self._di(1))
        self.o.bind("<Up>", lambda e: self._di(-1))
        self.o.bind("<Return>", self._enter)
        self.o.bind("<Escape>", self._thoat)
        self.o.bind("<FocusOut>", lambda e: self.after(150, self._roi_o))
        self.bind("<Destroy>", lambda e: self.dong() if e.widget is self else None)

    # ---------- chữ trong ô ----------
    def _tach(self):
        """(các mục đã chọn, chữ đang gõ dở)."""
        chu = self.bien.get()
        if self.toi_da == 1:
            return [], "" if self._la_muc(chu) else chuan(chu)
        ds = [chuan(x) for x in chu.split(",")]
        go = "" if self._la_muc(ds[-1]) else ds[-1]
        return list(dict.fromkeys(x for x in (ds[:-1] if go else ds) if x)), go

    def _la_muc(self, x):
        return chuan(x).lower() in {chuan(y).lower() for y in self.nguon()}

    def _dat(self, chu):
        self.bien.set(chu)
        self.o.icursor("end")
        self.o.xview_moveto(1)

    # ---------- bảng gợi ý ----------
    def bat_tat(self):
        if self.hop:
            self.dong()
        else:
            self.o.focus_set()
            self.mo()

    def mo(self):
        if not self.hop:
            self.dau = self._tach()[0]
            self.hop = tk.Toplevel(self, bg=VIEN)
            self.hop.overrideredirect(True)
            self.hop.attributes("-topmost", True)
            k = tk.Frame(self.hop, bg="white")
            k.pack(fill="both", expand=True, padx=1, pady=1)
            self.chan = tk.Label(k, bg=NHAT, fg=MO, anchor="w", padx=8, pady=3)
            self.chan.pack(side="bottom", fill="x")
            sb = ttk.Scrollbar(k, orient="vertical")
            self.ds = tk.Listbox(k, activestyle="none", bd=0, highlightthickness=0, fg=NAVY, height=8,
                                 selectbackground=NHAT, selectforeground=NAVY, exportselection=False,
                                 yscrollcommand=sb.set)
            sb.config(command=self.ds.yview)
            sb.pack(side="right", fill="y")
            self.ds.pack(side="left", fill="both", expand=True)
            self.ds.bind("<Button-1>", self._bam)
            self.ds.bind("<B1-Motion>", lambda e: "break")
            self.ds.bind("<Motion>", lambda e: self._sang(self.ds.nearest(e.y)))
            self._cho_dung = (self.o.winfo_rootx(), self.o.winfo_rooty())
            self._canh()
        self._dien()

    def dong(self):
        if self.hop:
            self.hop.destroy()
            self.hop = None

    def _canh(self):
        """Trang cuộn, cửa sổ dời chỗ hoặc thu nhỏ thì đóng bảng gợi ý."""
        if not self.hop:
            return
        if not self.o.winfo_viewable() or (self.o.winfo_rootx(), self.o.winfo_rooty()) != self._cho_dung:
            return self.dong()
        self.after(120, self._canh)

    def _dien(self, giu=None):
        chon, go = self._tach()
        nguon = self.nguon()
        co = {chuan(x).lower() for x in nguon}
        # mục đã chọn lúc mở bảng nằm trên đầu; bấm chọn thì thứ tự giữ nguyên, không nhảy dưới con trỏ
        dau = [] if go else self.dau + [x for x in chon if x.lower() not in co and x not in self.dau]
        tren = {x.lower() for x in dau}
        self.muc = dau + [x for x in loc(nguon, go) if chuan(x).lower() not in tren]
        self.moi = go if go and self.them and go.lower() not in co else None
        dang = {x.lower() for x in chon}
        self.ds.delete(0, "end")
        for x in self.muc:
            self.ds.insert("end", x if self.toi_da == 1 else f"{'☑' if chuan(x).lower() in dang else '☐'}  {x}")
        if self.moi:
            self.ds.insert("end", f"＋  Thêm “{self.moi}” vào danh sách")
        self.chan.config(text=(f"Đã chọn {len(chon)}/{self.toi_da}. Gõ không dấu để tìm."
                               if self.toi_da > 1 else "Gõ không dấu để tìm."))
        n = self.ds.size()
        if not n:
            return self.dong()
        self.ds.config(height=min(8, n))
        self._sang(giu if giu is not None else 0 if go else -1)
        self.hop.update_idletasks()
        rong, cao = max(self.winfo_width(), 300), self.hop.winfo_reqheight()
        x, y = self.o.winfo_rootx(), self.o.winfo_rooty() + self.o.winfo_height() + 1
        if y + cao > self.winfo_screenheight() - 50:
            y = self.o.winfo_rooty() - cao - 1
        x = max(0, min(x, self.winfo_screenwidth() - rong))
        self.hop.geometry(f"{rong}x{cao}+{x}+{y}")

    def _sang(self, i):
        self.ds.selection_clear(0, "end")
        if 0 <= i < self.ds.size():
            self.ds.selection_set(i)
            self.ds.see(i)

    # ---------- phím, chuột ----------
    def _go(self, e):
        if e.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right", "Home", "End") or \
                "Shift" in e.keysym or "Control" in e.keysym or "Alt" in e.keysym:
            return
        self.dau = self._tach()[0]
        self.mo()

    def _di(self, buoc):
        if not self.hop:
            self.mo()
        elif self.ds.size():
            dang = self.ds.curselection()
            self._sang((dang[0] + buoc if dang else 0 if buoc > 0 else -1) % self.ds.size())
        return "break"

    def _enter(self, e):
        if self.hop and self.ds.curselection():
            self.lay(self.ds.curselection()[0])
        return "break"

    def _thoat(self, e):
        if self.hop:                       # Esc đóng bảng gợi ý trước, chưa đóng hộp thoại
            self.dong()
            return "break"

    def _bam(self, e):
        self.lay(self.ds.nearest(e.y))
        self.o.focus_force()
        return "break"

    def _roi_o(self):
        if not self.winfo_exists():
            return
        try:
            if self.focus_get() is self.o:
                return
        except KeyError:                   # tiêu điểm nằm ở hộp thoại của Windows
            pass
        if self.hop:
            x, y, h = *self.winfo_pointerxy(), self.hop
            if h.winfo_rootx() <= x < h.winfo_rootx() + h.winfo_width() and \
                    h.winfo_rooty() <= y < h.winfo_rooty() + h.winfo_height():
                return                     # đang kéo thanh cuộn của bảng gợi ý
            self.dong()
        if self.toi_da > 1:
            gon = ", ".join(dict.fromkeys(x for x in map(chuan, self.bien.get().split(",")) if x))
            if gon != self.bien.get():
                self.bien.set(gon)

    def lay(self, i):
        """Chọn dòng thứ i; chọn nhiều thì bấm lần nữa là bỏ chọn."""
        if i < 0 or i >= self.ds.size():
            return
        chon, go = self._tach()
        if i == len(self.muc):
            x = (self.them(self.moi) or [self.moi])[0]
        else:
            x = self.muc[i]
        if self.toi_da == 1:
            self._dat(x)
            return self.dong()
        co = next((y for y in chon if y.lower() == chuan(x).lower()), None)
        if co:
            chon.remove(co)
        elif len(chon) >= self.toi_da:
            self.chan.config(text=f"Tối đa {self.toi_da}, bỏ bớt một mục trước.", fg="#B3261E")
            return
        else:
            chon.append(x)
        self.chan.config(fg=MO)
        self._dat(", ".join(chon) + (", " if chon and len(chon) < self.toi_da else ""))
        if go:
            self.dau = list(chon)
        self._dien(self.muc.index(x) if not go else None)


class HopDanhMuc(tk.Toplevel):
    """Thêm, xóa giảng viên, nội dung nhóm 3, người phụ trách."""

    def __init__(self, cha, dm):
        super().__init__(cha)
        self.dm, self.bang = dm, {}
        self.title("Danh sách dùng để gợi ý")
        self.geometry("620x520")
        self.configure(bg="white")
        self.transient(cha.winfo_toplevel())
        so = ttk.Notebook(self)
        so.pack(fill="both", expand=True)
        for loai, ten in LOAI.items():
            t = ttk.Frame(so, padding=12)
            so.add(t, text=ten)
            h = ttk.Frame(t)
            h.pack(fill="x")
            o = tk.Text(h, height=3, width=10, relief="solid", bd=1, padx=6, pady=4, font="TkDefaultFont")
            o.pack(side="left", fill="x", expand=True)
            ttk.Button(h, text="Thêm", style="Chinh.TButton", command=lambda x=loai: self.them(x)).pack(
                side="left", padx=(8, 0))
            tt = ttk.Label(t, text="Mỗi dòng một mục, dán nhiều dòng được.", foreground=MO)
            tt.pack(anchor="w", pady=(4, 6))
            duoi = ttk.Frame(t)
            duoi.pack(side="bottom", fill="x", pady=(8, 0))
            ttk.Button(duoi, text="Xóa mục đang chọn", command=lambda x=loai: self.xoa(x)).pack(side="left")
            k = ttk.Frame(t)
            k.pack(fill="both", expand=True)
            sb = ttk.Scrollbar(k, orient="vertical")
            b = tk.Listbox(k, selectmode="extended", activestyle="none", relief="solid", bd=1, fg=NAVY,
                           selectbackground=NHAT, selectforeground=NAVY, exportselection=False,
                           yscrollcommand=sb.set)
            sb.config(command=b.yview)
            sb.pack(side="right", fill="y")
            b.pack(side="left", fill="both", expand=True)
            self.bang[loai] = (o, tt, b)
            self.ve(loai)
        self.bind("<Escape>", lambda e: self.destroy())

    def ve(self, loai):
        b = self.bang[loai][2]
        b.delete(0, "end")
        b.insert("end", *self.dm.lay(loai))

    def them(self, loai):
        o, tt, b = self.bang[loai]
        moi = self.dm.them(loai, o.get("1.0", "end"))
        o.delete("1.0", "end")
        self.ve(loai)
        tt.config(text=f"Đã thêm: {'; '.join(moi)}" if moi else "Không có mục mới (để trống hoặc đã có).")
        b.see("end")

    def xoa(self, loai):
        _, tt, b = self.bang[loai]
        ds = [b.get(i) for i in b.curselection()]
        if ds:
            self.dm.xoa(loai, ds)
            self.ve(loai)
        tt.config(text=f"Đã xóa: {'; '.join(ds)}" if ds else "Chưa chọn mục nào.")
