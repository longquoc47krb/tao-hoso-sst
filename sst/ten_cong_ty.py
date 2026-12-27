"""Nhận diện tên công ty trong danh sách khách gửi. Không chắc thì để trống và nhắc, không tự chọn bừa."""
import os
import re

from .co_ban import chuan, khoa

DAU_TEN = r"\b(?:chi nhanh (?:cong ty|cty)|cong ty|cty|doanh nghiep tu nhan|dntn|hop tac xa|htx)\b"
GIONG_CONG_TY = DAU_TEN + r"|\b(?:chi nhanh|nha may|xi nghiep|benh vien|truong|tap doan|khach san|trung tam)\b"
# đơn vị tổ chức huấn luyện (SST) cũng hay có tên ở đầu danh sách
NOI_HUAN_LUYEN = r"\bsst\b|(?:cong ty|cty|trung tam)(?: tnhh| co phan| cp)?(?: mtv)? huan luyen"
DUOI = r"[\s,;(–-]*\b(?:tham gia|tham du|dang ky|huan luyen|hoc an toan|dia chi|ma so thue|mst|dien thoai|dt|sdt|email|" \
       r"thang \d|nam 20\d\d|ngay \d)\b.*$"
PHAP_LY = r"\b(?:chi nhanh|cong ty|cty|tnhh|co phan|cp|mtv|mot thanh vien|trach nhiem huu han|dntn|doanh nghiep tu nhan|" \
          r"hop tac xa|htx)\b|[\W\d_]"
NHAN = r"(ten )?(cong ty|doanh nghiep|don vi|co so|khach hang)" \
       r"( cong tac| dang ky| hoc vien| su dung lao dong| cu nguoi.*| co nguoi.*)?"


def gon(ten):
    """Khóa so sánh hai cách viết của cùng một tên."""
    return re.sub(r"\W", "", re.sub(r"\bcty\b", "cong ty", khoa(ten)))


def lam_sach(ten):
    ten = chuan(ten)
    m = re.search(DUOI, khoa(ten))
    if m and len(khoa(ten)) == len(ten):
        ten = ten[:m.start()]
    return re.sub(r"^cty\b", "Công ty", ten.strip(" .…-–:,;(\"'“”*"), flags=re.I)


def trong_cau(chu):
    """Tên công ty nằm trong một dòng chữ, ví dụ 'DANH SÁCH HỌC VIÊN CÔNG TY TNHH ABC'."""
    chu = chuan(chu)
    k = khoa(chu)
    m = re.search(DAU_TEN, k)
    if not m or len(k) != len(chu) or "kinh gui" in k or re.search(NOI_HUAN_LUYEN, k):
        return ""
    ten = lam_sach(chu[m.start():])
    return ten if re.sub(PHAP_LY, "", khoa(ten)) else ""


def theo_nhan(hang):
    """Tên ghi sau nhãn 'Tên công ty:', 'Đơn vị:'… trong các dòng đầu sheet, ở bất kỳ cột nào."""
    for r in hang:
        o = list(dict.fromkeys(chuan(x) for x in r if chuan(x)))         # ô gộp lặp lại cùng một chữ
        for i, x in enumerate(o):
            dau, hai_cham, sau = x.partition(":")
            nhan = re.sub(r"^[\d.)\s-]+|\(.*?\)|\*", "", khoa(dau)).strip()
            m = re.fullmatch(NHAN, nhan)
            if not m:
                continue
            ten = lam_sach(sau or (o[i + 1] if i + 1 < len(o) else ""))
            k = khoa(ten)
            ro = m[2] in ("cong ty", "doanh nghiep") and (hai_cham or m[1])
            if k and not re.search(NOI_HUAN_LUYEN, k) and (ro or re.search(GIONG_CONG_TY, k)):
                return ten
    return ""


def _mot_ten(ds):
    """{tên: số lần}; các cách viết giống nhau tính là một."""
    dem, ten = {}, {}
    for x in ds:
        g = gon(x)
        ten.setdefault(g, x)
        dem[g] = dem.get(g, 0) + 1
    return {ten[g]: n for g, n in sorted(dem.items(), key=lambda t: -t[1])}


def doan(bo, dau_sheet, duong_dan=""):
    """Danh sách không ghi 'Tên công ty:' thì tìm ở cột Đơn vị, dòng tiêu đề, rồi tên file."""
    if bo.cong_ty:
        return
    tieu_de = [t for hang in dau_sheet for r in hang for t in dict.fromkeys(map(trong_cau, r)) if t]
    cho = (("cột Đơn vị", [lam_sach(h.don_vi) for h in bo.hoc_vien if re.search(GIONG_CONG_TY, khoa(h.don_vi))]),
           ("dòng tiêu đề", tieu_de),
           ("tên file", [t] if (t := trong_cau(re.sub(r"[_]+", " ", os.path.splitext(os.path.basename(duong_dan))[0])))
            else []))
    for nguon, ds in cho:
        ten = _mot_ten(ds)
        if len(ten) == 1:
            bo.cong_ty = next(iter(ten))
            bo.bao("canhbao", f"Tên công ty '{bo.cong_ty}' lấy từ {nguon}, hãy kiểm tra lại.")
            return
        if ten:
            bo.bao("canhbao", f"Có {len(ten)} tên công ty ở {nguon}: " +
                   "; ".join(f"{t} ({n})" for t, n in list(ten.items())[:4]) + ". Hãy tự nhập tên công ty.")
            return
