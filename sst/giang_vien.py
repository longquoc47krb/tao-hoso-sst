"""Danh sách giảng viên, chuyên môn và ngày bận."""
import re

from .co_ban import khoa

KHU_VUC = {"nam": "Miền Nam", "tay": "Miền Tây", "trung": "Miền Trung", "bac": "Miền Bắc", "": "Chưa rõ khu vực"}
TEN_MON = {"pl": "Pháp luật", "nv": "Nghiệp vụ, cơ bản", "hc": "Hóa chất NĐ 25", "el": "Điện NĐ 62",
           "sc": "Sơ cấp cứu", "n3hc": "N3 hóa chất", "n3d": "N3 điện", "n3ck": "N3 cơ khí, hàn",
           "n3tn": "N3 thiết bị nâng", "n3al": "N3 áp lực", "n3tc": "N3 trên cao", "n3xd": "N3 xây dựng",
           "n3k": "N3 khác"}


def danh_sach(cfg):
    """[{ten, khu_vuc, chuyen_mon}]; chấp nhận cả dạng cũ chỉ có tên."""
    return [{"ten": g, "khu_vuc": "", "chuyen_mon": []} if isinstance(g, str) else g
            for g in cfg.get("giang_vien", [])]


def ten_gv(cfg):
    return [g["ten"] for g in danh_sach(cfg)]


def linh_vuc_nhom3(noi_dung):
    t = khoa(noi_dung)
    for mau, ma in (("hoa chat|phan kim", "n3hc"), ("ap luc|noi hoi|lo hoi|noi dun|nen khi|khi nen|he thong lanh|binh khi", "n3al"),
                    ("xe nang|thang nang|thang may|thiet bi nang|cau truc|cong truc|pa ?lang", "n3tn"),
                    (r"\bhan\b|co khi|mai cat|\bdap\b|cam tay", "n3ck"), (r"\bdien\b", "n3d"),
                    ("tren cao|gian giao", "n3tc"), ("xay dung", "n3xd"), (r"\bmay\b", "n3ck")):
        if re.search(mau, t):
            return ma
    return "n3k"


def linh_vuc(lop):
    if lop.nghi_dinh != "44":
        return {"25": "hc", "62": "el", "SCC": "sc"}[lop.nghi_dinh]
    return linh_vuc_nhom3(lop.noi_dung) if lop.nhom == 3 else "nv"
