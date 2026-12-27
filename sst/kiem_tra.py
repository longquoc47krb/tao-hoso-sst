"""Kiểm tra dữ liệu nhập (mục 2.3)."""
import re
from .co_ban import khoa, LOAI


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
        # cùng họ tên + ngày sinh là một người, trừ khi số CCCD khác nhau
        for k in da_gap:
            if khoa(k.ho_ten) == khoa(h.ho_ten) and k.ngay_sinh == h.ngay_sinh \
                    and not (k.cccd and h.cccd and k.cccd != h.cccd):
                bo.bao("loi", f"{h.ho_ten} bị trùng với dòng {k.dong}.", *o, "Gộp về một dòng")
        da_gap.append(h)
    return bo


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
    ra += [("Cùng họ tên và ngày sinh", True, ds)
           for ds in nhom(lambda h: h.ngay_sinh and (khoa(h.ho_ten), h.ngay_sinh))]
    ra += [("Cùng MSNV", True, ds) for ds in nhom(lambda h: khoa(h.msnv))]
    ra += [("Cùng họ tên, khác hoặc thiếu ngày sinh", False, ds) for ds in nhom(lambda h: khoa(h.ho_ten))]
    # cùng một cặp người chỉ báo lý do mạnh nhất
    gap, kq = set(), []
    for ly_do, chac, ds in ra:
        cap = {(id(a), id(b)) for i, a in enumerate(ds) for b in ds[i + 1:]}
        if cap - gap:
            kq.append((ly_do, chac, ds))
        gap |= cap
    return kq
