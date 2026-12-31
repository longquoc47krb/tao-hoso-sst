"""Cấu hình loại hồ sơ tùy chọn (loai_ho_so.json, không commit) và giá trị các biến tự đặt."""
import json
import os
import re

from .co_ban import LOAI, NGHI_DINH, chuan, khoa

NGUON = {"nhap": "Nhập khi tạo hồ sơ", "cong_ty": "Lưu theo công ty",
         "cot": "Cột trong file nhập", "co_dinh": "Giá trị cố định"}
TACH = {"cong_ty": "Một file cho công ty", "lop": "Mỗi lớp một file",
        "hoc_vien": "Mỗi học viên một file"}
CHUOI_SO = ("loai", "nhom")             # một chuỗi số cho cả loại, hoặc riêng từng nhóm

BIEN_CHUNG = ("TEN_CONG_TY", "DIA_CHI", "SO_GCT", "SO_QD", "NGAY_QD", "GIANG_VIEN",
              "NGAY_HOC", "TONG_HOC_VIEN")
BIEN_HOC_VIEN = ("STT", "HO_TEN", "NGAY_SINH", "GIOI_TINH", "CHUC_VU", "CCCD", "DON_VI",
                 "NHOM", "SO_CAP", "THOI_HAN")


def doc(duong_dan):
    """{'loai': {mã: cấu hình}, 'theo_cong_ty': {khóa công ty: {biến: giá trị}}}."""
    if not os.path.exists(duong_dan):
        return {"loai": {}, "theo_cong_ty": {}}
    with open(duong_dan, encoding="utf-8") as f:
        d = json.load(f)
    d.setdefault("loai", {})
    d.setdefault("theo_cong_ty", {})
    return d


def luu(duong_dan, d):
    loi = [f"{ma}: {x}" for ma, l in d["loai"].items() for x in kiem(ma, l)]
    if loi:
        raise ValueError("\n".join(loi))
    tam = duong_dan + ".apptmp"
    with open(tam, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    os.replace(tam, duong_dan)


def kiem(ma, l):
    """Danh sách lỗi của một loại hồ sơ; trống là dùng được."""
    loi = []
    if not re.fullmatch(r"[A-Z0-9_]{2,12}", ma) or ma in NGHI_DINH:
        loi.append("mã gồm 2-12 chữ in không dấu, số, gạch dưới; không trùng 44, 25, 62, SCC")
    if not chuan(l.get("ten")):
        loi.append("chưa có tên")
    if not l.get("nhom"):
        loi.append("chưa có nhóm nào")
    for ten, n in (l.get("nhom") or {}).items():
        if not (isinstance(n.get("gio"), (int, float)) and n["gio"] > 0):
            loi.append(f"nhóm {ten}: số giờ phải lớn hơn 0")
        if not (isinstance(n.get("han_nam"), int) and n["han_nam"] > 0):
            loi.append(f"nhóm {ten}: số năm hiệu lực phải là số nguyên lớn hơn 0")
        if not chuan(n.get("cap")):
            loi.append(f"nhóm {ten}: chưa ghi cấp gì")
    for k in ("mau_qd", "mau_so"):
        if not str(l.get(k) or "").lower().endswith(".xlsx"):
            loi.append(f"{k}: cần file .xlsx")
    if "{STT}" not in str(l.get("dang_so") or ""):
        loi.append("dạng số phải có {STT}")
    if set(re.findall(r"\{([^{}]*)\}", str(l.get("dang_so") or ""))) - {"STT", "MA", "NAM", "NHOM"}:
        loi.append("dạng số chỉ dùng {STT}, {MA}, {NAM}, {NHOM}")
    if l.get("chuoi_so") not in CHUOI_SO:
        loi.append("chuỗi số: 'loai' hoặc 'nhom'")
    elif l["chuoi_so"] == "nhom" and "{NHOM}" not in str(l.get("dang_so")):
        loi.append("đánh số riêng từng nhóm thì dạng số phải có {NHOM}, nếu không sẽ trùng số")
    if l.get("tach") not in TACH:
        loi.append("cách tách file: " + ", ".join(TACH))
    ap = l.get("ap_dung") or {}
    if set(ap.get("nhom") or ()) - set(l.get("nhom") or ()):
        loi.append("điều kiện áp dụng có nhóm chưa khai")
    if set(ap.get("loai") or ()) - set(LOAI):
        loi.append("điều kiện áp dụng: lần huấn luyện là " + ", ".join(LOAI))
    da_co = set(BIEN_CHUNG) | set(BIEN_HOC_VIEN)
    for b in l.get("bien") or ():
        ten = b.get("ten", "")
        if not re.fullmatch(r"[A-Z][A-Z0-9_]{0,39}", ten):
            loi.append(f"biến '{ten}': chỉ dùng chữ in không dấu, số, gạch dưới")
        elif ten in da_co:
            loi.append(f"biến {ten}: trùng tên")
        da_co.add(ten)
        if b.get("nguon") not in NGUON:
            loi.append(f"biến {ten}: nguồn không hợp lệ")
    return loi


def ap_dung(l, nhom, lan, cong_ty):
    """Lớp nhóm `nhom`, lần huấn luyện `lan` của công ty này có thuộc loại hồ sơ không. Điều kiện trống: mọi giá trị."""
    ap = l.get("ap_dung") or {}
    return ((not ap.get("nhom") or nhom in ap["nhom"]) and (not ap.get("loai") or lan in ap["loai"])
            and (not ap.get("cong_ty") or khoa(cong_ty) in [khoa(x) for x in ap["cong_ty"]]))


def gia_tri_bien(l, nhap=None, theo_cong_ty=None, hoc_vien=()):
    """Gộp biến tự đặt từ bốn nguồn. nhap, theo_cong_ty: {biến: giá trị}; hoc_vien: [{tên cột: giá trị}].
    Trả (chung, [dict biến theo cột của từng người], [mô tả biến bắt buộc còn trống])."""
    nguon = {"nhap": nhap or {}, "cong_ty": theo_cong_ty or {}}
    chung, rieng, thieu = {}, [{} for _ in hoc_vien], []
    for b in l.get("bien") or ():
        ten = b["ten"]
        if b["nguon"] == "cot":
            for i, (h, ra) in enumerate(zip(hoc_vien, rieng), 1):
                ra[ten] = chuan({khoa(k): v for k, v in h.items()}.get(khoa(b.get("cot") or ten)))
                if b.get("bat_buoc") and not ra[ten]:
                    thieu.append(f"{ten}: học viên thứ {i}")
            continue
        v = chuan(b.get("gia_tri") if b["nguon"] == "co_dinh" else nguon[b["nguon"]].get(ten))
        chung[ten] = v
        if b.get("bat_buoc") and not v:
            thieu.append(f"{ten} ({NGUON[b['nguon']]})")
    return chung, rieng, thieu
