"""Kiểm tra dữ liệu nhập (mục 2.3)."""
import re
from .co_ban import khoa_nguoi, khoa, LOAI


def kiem_tra_du_lieu(bo):
    if not bo.cong_ty:
        bo.bao("loi", "Thiếu tên công ty.", "CÔNG TY", 4, "Ghi tên đúng pháp nhân")
    if not 8 <= bo.gio_chung <= 16:
        bo.bao("loi", f"Giờ phần chung nhóm 3 là {bo.gio_chung:g}.", "CÔNG TY", 10, "Nhập từ 8 đến 16 hoặc để trống")
    ma_da_co = set()
    for l in bo.lop:
        o = ("LỚP HỌC", l.dong)
        if l.ma in ma_da_co:
            bo.bao("loi", f"Trùng mã lớp {l.ma}.", *o, "Đặt mã khác")
        ma_da_co.add(l.ma)
        mau = {"44": rf"N{l.nhom}(\D.*)?", "25": rf"HC{l.nhom}(\D.*)?", "62": r"DIEN.*", "SCC": r"SCC.*"}
        if l.nghi_dinh not in mau:
            bo.bao("loi", f"Lớp {l.ma}: Nghị định '{l.nghi_dinh}' không hợp lệ.", *o, "Ghi 44, 25, 62 hoặc SCC")
            continue
        hop_nhom = l.nghi_dinh in ("62", "SCC") or l.nhom in (range(1, 7) if l.nghi_dinh == "44" else range(1, 4))
        if not hop_nhom or not re.fullmatch(mau[l.nghi_dinh], l.ma, re.I):
            bo.bao("loi", f"Mã lớp {l.ma} không khớp nhóm {l.nhom}.", *o, "Ví dụ N1, N3-01, HC2, DIEN-01, SCC-01")
        if l.loai not in LOAI or (l.nghi_dinh == "44" and l.loai == "Huấn luyện lại"):
            bo.bao("loi", f"Lớp {l.ma}: loại huấn luyện '{l.loai}' không dùng được.", *o, "Chọn Lần đầu hoặc Định kỳ")
            l.loai = "Lần đầu"
        if l.nghi_dinh == "44" and l.nhom == 3 and not l.noi_dung:
            bo.bao("loi", f"Lớp {l.ma} thiếu nội dung nhóm 3.", *o, "Ghi cột C")
        if l.nghi_dinh == "SCC" and l.doi_tuong_scc not in ("Người lao động", "Lực lượng sơ cứu"):
            bo.bao("loi", f"Lớp {l.ma} thiếu Đối tượng SCC.", *o, "Ghi Người lao động hoặc Lực lượng sơ cứu")
        if not l.giang_vien and not any(l.ma in b.lop and b.giang_vien for b in bo.buoi):
            bo.bao("loi", f"Lớp {l.ma} thiếu giảng viên.", *o, "Ghi ít nhất một giảng viên")
        if not any(l.ma in h.lop for h in bo.hoc_vien):
            bo.bao("loi", f"Lớp {l.ma} chưa có học viên.", *o, "Gán học viên hoặc xóa lớp")
        ngay = [b.ngay for b in bo.buoi if l.ma in b.lop and b.trang_thai != "Hủy"] or l.ngay
        ky = l.ngay_ky or (bo.so_qd.get(l.nghi_dinh) or (None, None))[1]
        if ngay and ky and ky < max(ngay):
            bo.bao("loi", f"Lớp {l.ma}: ngày ký {ky:%d/%m/%Y} trước ngày học xong.", *o, "Sửa ngày ký")
    # học viên
    da_gap = []
    for h in bo.hoc_vien:
        o = ("HỌC VIÊN", h.dong)
        if not h.ho_ten:
            bo.bao("loi", "Thiếu họ tên.", *o)
        if not h.ngay_sinh:
            bo.bao("loi", f"{h.ho_ten}: ngày sinh trống hoặc sai.", *o, "Ghi ngày/tháng/năm")
        if not h.chuc_vu:
            bo.bao("loi", f"{h.ho_ten}: thiếu chức vụ.", *o)
        if not h.lop:
            bo.bao("loi", f"{h.ho_ten}: chưa chọn lớp.", *o)
        if len(set(h.lop)) != len(h.lop):
            bo.bao("loi", f"{h.ho_ten}: chọn trùng lớp.", *o)
        for m in h.lop:
            l = bo.tim_lop(m)
            if not l:
                bo.bao("loi", f"{h.ho_ten}: mã lớp {m} không có ở sheet LỚP HỌC.", *o)
                continue
            if l.nghi_dinh == "44" and l.nhom in (1, 2, 5, 6) and not h.gioi_tinh:
                bo.bao("loi", f"{h.ho_ten}: thiếu giới tính (cần cho nhóm {l.nhom}).", *o)
            if l.nghi_dinh == "62" and not re.fullmatch(r"[1-5]/5", h.bac_dien):
                bo.bao("loi", f"{h.ho_ten}: thiếu bậc an toàn điện.", *o, "Ghi 1/5 đến 5/5")
        # một người ghi hai dòng: chỉ nhắc, người dùng tự quyết
        k = next((k for k in da_gap if khoa_nguoi(k) == khoa_nguoi(h)), None)
        if k:
            bo.bao("canhbao", f"{h.ho_ten} trùng họ tên và năm sinh với dòng {k.dong}.", *o, "Nếu là một người thì gộp về một dòng")
        da_gap.append(h)
    return bo


# trường của học viên: (tên, thiếu?(người, file có dùng MSNV, người học điện))
TRUONG_HV = (("họ tên", lambda h, m, d: not h.ho_ten), ("ngày sinh", lambda h, m, d: not h.ngay_sinh),
             ("giới tính", lambda h, m, d: not h.gioi_tinh), ("chức vụ", lambda h, m, d: not h.chuc_vu),
             ("số CCCD", lambda h, m, d: not h.cccd), ("MSNV", lambda h, m, d: m and not h.msnv),
             ("lớp/nhóm", lambda h, m, d: not h.lop),
             ("bậc an toàn điện", lambda h, m, d: d and not h.bac_dien))


def thieu_thong_tin(bo, toi_da=6):
    """Các trường còn để trống trong file vừa mở, mỗi trường một dòng, để báo người dùng ngay. Không chặn gì."""
    ra = []
    cong_ty = [ten for ten, v in (("tên công ty", bo.cong_ty), ("địa chỉ", bo.dia_chi), ("số GCT", bo.gct),
                                  ("người phụ trách", bo.phu_trach)) if not v]
    if cong_ty:
        ra.append("Công ty: thiếu " + ", ".join(cong_ty) + ".")

    def liet_ke(ds, chu):
        ten = ", ".join(chu(x) for x in ds[:toi_da])
        return ten + (f" và {len(ds) - toi_da} mục khác" if len(ds) > toi_da else "")

    cua_lop = {l.ma: l for l in bo.lop}
    dien = lambda h: any(m in cua_lop and cua_lop[m].nghi_dinh == "62" for m in h.lop)
    co_msnv = any(h.msnv for h in bo.hoc_vien)
    for ten, thieu in TRUONG_HV:
        ds = [h for h in bo.hoc_vien if thieu(h, co_msnv, dien(h))]
        if ds:
            ra.append(f"Thiếu {ten}: {len(ds)}/{len(bo.hoc_vien)} người - "
                      + liet_ke(ds, lambda h: f"dòng {h.dong} {h.ho_ten}".strip()) + ".")
    for ten, thieu in (("ngày học", lambda l: not l.ngay and not any(l.ma in b.lop for b in bo.buoi)),
                       ("giảng viên", lambda l: not l.giang_vien
                        and not any(l.ma in b.lop and b.giang_vien for b in bo.buoi))):
        ds = [l for l in bo.lop if thieu(l)]
        if ds:
            ra.append(f"Thiếu {ten}: lớp " + liet_ke(ds, lambda l: l.ma) + ".")
    if not bo.hoc_vien:
        ra.append("Không đọc được học viên nào.")
    la = [x for x in bo.loi if x.muc == "loi" or "ngày sinh" in x.thong_bao]
    return ra + [f"Không đọc được: {x}" for x in la[:toi_da]]


def tim_trung(bo):
    """Học viên nghi trùng trong danh sách: [(lý do, chắc chắn?, [học viên])]. Chỉ báo, không tự gộp hay xóa."""
    def nhom(khoa_cua):
        kq = {}
        for h in bo.hoc_vien:
            k = khoa_cua(h)
            if k:
                kq.setdefault(k, []).append(h)
        return [ds for ds in kq.values() if len(ds) > 1]

    ra = []
    ra += [("Cùng số CCCD", True, ds) for ds in nhom(lambda h: h.cccd)]
    ra += [("Cùng họ tên và năm sinh", True, ds) for ds in nhom(lambda h: h.ngay_sinh and khoa_nguoi(h))]
    ra += [("Cùng MSNV", True, ds) for ds in nhom(lambda h: khoa(h.msnv))]
    # cùng một cặp người chỉ báo lý do mạnh nhất
    gap, kq = set(), []
    for ly_do, chac, ds in ra:
        cap = {(id(a), id(b)) for i, a in enumerate(ds) for b in ds[i + 1:]}
        if cap - gap:
            kq.append((ly_do, chac, ds))
        gap |= cap
    return kq
