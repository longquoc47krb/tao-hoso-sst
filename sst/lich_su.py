"""Lịch sử trên máy: CHỈ tên công ty, số đã cấp, giảng viên và giờ dạy. Không lưu học viên."""
import json
import os
from datetime import date, time


def _doc(p):
    if not os.path.exists(p):
        return {"buoi": [], "so_qd": []}
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def lich_giang_vien(p):
    return [{"cong_ty": b["cong_ty"], "giang_vien": b["giang_vien"], "ngay": date.fromisoformat(b["ngay"]),
             "tu": time.fromisoformat(b["tu"]) if b["tu"] else None,
             "den": time.fromisoformat(b["den"]) if b["den"] else None} for b in _doc(p)["buoi"]]


def luu_lich(p, bo):
    """Thay toàn bộ lịch của công ty này bằng lịch hiện tại (buổi hủy được trả chỗ)."""
    d = _doc(p)
    d["buoi"] = [b for b in d["buoi"] if b["cong_ty"] != bo.cong_ty] + [
        {"cong_ty": bo.cong_ty, "giang_vien": b.giang_vien, "ngay": b.ngay.isoformat(),
         "tu": b.tu.isoformat("minutes"), "den": b.den.isoformat("minutes")}
        for b in bo.buoi if b.trang_thai != "Hủy"]
    tam = p + ".tmp"
    with open(tam, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tam, p)
