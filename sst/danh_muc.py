"""Danh mục người dùng tự bổ sung: giảng viên, nội dung nhóm 3, người phụ trách. Lưu trên máy, cạnh lịch sử."""
import json
import os
import re

from .co_ban import chuan
from .giang_vien import ten_gv
from .mau_nhap import NOI_DUNG

LOAI = {"giang_vien": "Giảng viên", "noi_dung": "Nội dung nhóm 3", "phu_trach": "Người phụ trách"}


def tach(loai, chu):
    """Tách phần dán vào: mỗi dòng hoặc dấu ; là một mục; tên người tách thêm theo dấu phẩy."""
    ds = [chuan(x) for x in re.split(r"[\n;]" if loai == "noi_dung" else r"[\n;,]", chu)]
    if loai == "noi_dung":                    # app tự thêm 'Nhóm 3 - ' khi ghi hồ sơ
        ds = [re.sub(r"^nhóm\s*3\s*[-:–]\s*", "", x, flags=re.I) for x in ds]
    return [x for x in ds if x]


class DanhMuc:
    def __init__(self, tep, cfg):
        self.tep = tep
        self.goc = {"giang_vien": ten_gv(cfg), "noi_dung": list(NOI_DUNG), "phu_trach": []}
        self.them_vao, self.an = {}, {}
        if os.path.exists(tep):
            with open(tep, encoding="utf-8") as f:
                d = json.load(f)
            self.them_vao, self.an = d.get("them", {}), d.get("an", {})

    def lay(self, loai):
        an = {chuan(x).lower() for x in self.an.get(loai, [])}
        ra = {}
        for x in self.goc[loai] + self.them_vao.get(loai, []):
            if chuan(x).lower() not in an:
                ra.setdefault(chuan(x).lower(), x)
        return list(ra.values())

    def co(self, loai, ten):
        return chuan(ten).lower() in {chuan(x).lower() for x in self.lay(loai)}

    def them(self, loai, chu):
        """Trả các mục vừa thêm (bỏ mục đã có)."""
        moi = []
        for x in tach(loai, chu):
            if self.co(loai, x):
                continue
            self.an[loai] = [a for a in self.an.get(loai, []) if chuan(a).lower() != x.lower()]
            if not self.co(loai, x):
                self.them_vao.setdefault(loai, []).append(x)
            moi.append(x)
        if moi:
            self._luu()
        return moi

    def xoa(self, loai, ds):
        """Mục tự thêm thì bỏ hẳn; mục có sẵn trong app thì ẩn đi."""
        bo = {chuan(x).lower() for x in ds}
        self.them_vao[loai] = [x for x in self.them_vao.get(loai, []) if chuan(x).lower() not in bo]
        self.an.setdefault(loai, []).extend(x for x in self.goc[loai] if chuan(x).lower() in bo)
        self._luu()

    def _luu(self):
        with open(self.tep + ".tmp", "w", encoding="utf-8") as f:
            json.dump({"them": self.them_vao, "an": self.an}, f, ensure_ascii=False, indent=1)
        os.replace(self.tep + ".tmp", self.tep)
