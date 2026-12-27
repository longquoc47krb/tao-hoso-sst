"""Màu dùng chung và khung cuộn."""
import tkinter as tk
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
        if not isinstance(w, tk.Misc) or not str(w).startswith(str(self)) or w.winfo_class() in ("Treeview", "TCombobox", "Listbox"):
            return
        if self.trong.winfo_height() > self.cv.winfo_height():
            self.cv.yview_scroll(-3 if e.num == 4 or e.delta > 0 else 3, "units")
