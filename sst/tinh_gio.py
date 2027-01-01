"""Số giờ cần / đã học, kiểm tra trùng giờ và các giới hạn bắt buộc (mục 3)."""
from collections import defaultdict
from datetime import timedelta
from .co_ban import khoa, khoa_nguoi, Loi


def gio_can(lop, cfg):
    if lop.nghi_dinh == "44":
        g = cfg["nhom_44"][str(lop.nhom)]["gio"]
        return g / 2 if lop.loai == "Định kỳ" else g
    if lop.nghi_dinh == "25":
        return cfg["gio_25"][lop.loai]
    if lop.nghi_dinh == "62":
        return cfg["gio_62"][lop.loai]
    return cfg["gio_scc"][lop.doi_tuong_scc][lop.loai]


def lop_cua_buoi_cho_nguoi(bo, buoi, hv):
    return [m for m in buoi.lop if m in hv.lop]


def la_phan_chung(bo, buoi):
    ds = [bo.tim_lop(m) for m in buoi.lop]
    return sum(1 for l in ds if l and l.nghi_dinh == "44" and l.nhom == 3) >= 2


def gio_hoc_vien(bo, hv, luc, tinh_du_kien=False):
    """{mã lớp: giờ}. Chỉ tính buổi đã kết thúc và Đã học; trừ người vắng và phút nghỉ."""
    rieng, chung = defaultdict(float), defaultdict(float)
    for b in bo.buoi:
        if b.trang_thai == "Hủy" or hv.stt in b.vang:
            continue
        xong = b.trang_thai == "Đã học" and b.da_ket_thuc(luc)
        if not (xong or (tinh_du_kien and b.trang_thai == "Dự kiến" and not b.da_ket_thuc(luc))):
            continue
        dich = chung if la_phan_chung(bo, b) else rieng
        for m in lop_cua_buoi_cho_nguoi(bo, b, hv):
            dich[m] += b.so_gio
    kq = {}
    for m in hv.lop:
        lop = bo.tim_lop(m)
        if not lop:
            continue
        tran = bo.gio_chung * (0.5 if lop.loai == "Định kỳ" else 1)
        kq[m] = rieng[m] + min(chung[m], tran)
    return kq


def thieu_gio(bo, cfg, luc, tinh_du_kien=False):
    """[(học viên, lớp, đã học, cần)] cho từng người còn thiếu (chỉ xét lớp có buổi học)."""
    kq = []
    co_buoi = {m for b in bo.buoi for m in b.lop}
    for hv in bo.hoc_vien:
        gio = gio_hoc_vien(bo, hv, luc, tinh_du_kien)
        for m, g in gio.items():
            lop = bo.tim_lop(m)
            if (m in co_buoi or not lop.ngay) and g + 1e-9 < gio_can(lop, cfg):
                kq.append((hv, lop, g, gio_can(lop, cfg)))
    return kq


def la_ngay_nghi(ngay, cfg, them=()):
    if ngay.weekday() == 6:
        return "Chủ nhật"
    if ngay.strftime("%d/%m") in cfg["ngay_le_co_dinh"]:
        return "ngày lễ"
    if ngay.strftime("%d/%m/%Y") in cfg["ngay_le_them"].get(str(ngay.year), []) or ngay in them:
        return "ngày nghỉ"
    return ""


def ngay_quyet_dinh(ngay_hoc, cfg):
    """Ngày quyết định đề xuất: hôm sau ngày học cuối cùng; gặp Chủ nhật, ngày lễ thì lùi tới ngày làm việc kế tiếp."""
    d = max(ngay_hoc) + timedelta(1)
    while la_ngay_nghi(d, cfg):
        d += timedelta(1)
    return d


def kiem_tra_buoi(bo, cfg, luc, lich_khac=()):
    """Lỗi và cảnh báo của lịch học. lich_khac: các dict {cong_ty, ngay, tu, den, giang_vien}
    lấy từ lịch sử; tu/den = None nếu hồ sơ cũ chỉ ghi ngày."""
    kq = []
    def bao(muc, tb, b=None, sua=""):
        kq.append(Loi(muc, tb, "BUỔI HỌC" if b else "", b.dong if b else 0, sua))

    hieu_luc = [b for b in bo.buoi if b.trang_thai != "Hủy"]
    for b in hieu_luc:
        ngay = f"{b.ngay:%d/%m/%Y} {b.tu:%H:%M}-{b.den:%H:%M}"
        if b.so_gio <= 0:
            bao("loi", f"Buổi {ngay} không có giờ học.", b, "Sửa giờ bắt đầu, kết thúc, phút nghỉ")
        if b.trang_thai == "Đã học" and not b.da_ket_thuc(luc):
            bao("loi", f"Buổi {ngay} chưa kết thúc nhưng ghi Đã học.", b, "Đổi về Dự kiến")
        if b.trang_thai == "Dự kiến" and b.da_ket_thuc(luc):
            bao("canhbao", f"Buổi dự kiến {ngay} đã qua mà chưa xác nhận.", b,
                "Xác nhận, đổi ngày hoặc hủy")
        lop = [bo.tim_lop(m) for m in b.lop]
        for m, l in zip(b.lop, lop):
            if not l:
                bao("loi", f"Mã lớp {m} không có ở sheet LỚP HỌC.", b, "Sửa mã lớp")
        lop = [l for l in lop if l]
        if len({l.nghi_dinh for l in lop}) > 1:
            bao("loi", "Một buổi ghi lớp của nhiều loại hồ sơ.", b, "Tách thành các buổi khác giờ")
        if len(b.lop) > 6:
            bao("loi", "Một buổi ghi tối đa 6 mã lớp.", b)
        for hv in bo.hoc_vien:
            cua = [bo.tim_lop(m) for m in lop_cua_buoi_cho_nguoi(bo, b, hv)]
            if len({l.nhom for l in cua if l}) > 1:
                bao("loi", f"{hv.ho_ten} thuộc hai nhóm cùng ghi trong buổi {ngay}; "
                           "một buổi không tính cho hai nhóm.", b, "Tách buổi theo nhóm")

    def nguoi(b):
        return {h.stt for h in bo.hoc_vien
                if h.stt not in b.vang and set(h.lop) & set(b.lop)}

    ten = {h.stt: h.ho_ten for h in bo.hoc_vien}
    for i, a in enumerate(hieu_luc):
        for b in hieu_luc[i + 1:]:
            if not a.giao(b):
                continue
            ngay = f"{a.ngay:%d/%m/%Y}"
            if khoa(a.giang_vien) and khoa(a.giang_vien) == khoa(b.giang_vien):
                bao("loi", f"Giảng viên {a.giang_vien} trùng giờ ngày {ngay}.", b, "Đổi giờ hoặc giảng viên")
            cung = [m for m in a.lop if m in b.lop]
            if cung:                    # một lớp hai buổi chồng giờ là nhập nhầm, làm sai số giờ đã học
                bao("loi", f"Lớp {', '.join(cung)} có hai buổi trùng giờ ngày {ngay}.", b, "Đổi giờ một buổi")
                continue
            cua_a = {khoa_nguoi(h) for h in bo.hoc_vien if h.stt in nguoi(a)}
            for h in bo.hoc_vien:       # học viên ở hai lớp khác nhau: chỉ nhắc, không chặn tạo hồ sơ
                if h.stt in nguoi(b) and khoa_nguoi(h) in cua_a:
                    bao("canhbao", f"Học viên {h.ho_ten} trùng giờ ngày {ngay}.", b, "Đổi giờ một buổi")

    for b in hieu_luc:
        for k in lich_khac:
            if khoa(k.get("cong_ty")) == khoa(bo.cong_ty) or k["ngay"] != b.ngay \
                    or khoa(k["giang_vien"]) != khoa(b.giang_vien):
                continue
            if khoa(b.hoc_chung) and khoa(b.hoc_chung) == khoa(k["cong_ty"]):
                continue
            if k.get("tu") is None:
                bao("canhbao", f"Giảng viên {b.giang_vien} đã có lớp ngày {b.ngay:%d/%m/%Y} "
                               f"ở {k['cong_ty']} (hồ sơ cũ không ghi giờ).", b)
            elif b.tu < k["den"] and k["tu"] < b.den:
                bao("loi", f"Giảng viên {b.giang_vien} trùng giờ ngày {b.ngay:%d/%m/%Y} "
                           f"với {k['cong_ty']}.", b, "Đổi giờ, hoặc ghi công ty học chung")

    # quá 8 giờ / ngày, Chủ nhật, ngày lễ (chỉ cảnh báo với buổi đã học)
    theo_ngay = defaultdict(float)
    for b in hieu_luc:
        for s in nguoi(b):
            theo_ngay[(ten[s], b.ngay)] += b.so_gio
        theo_ngay[("GV " + b.giang_vien, b.ngay)] += b.so_gio
    for (ai, ng), g in theo_ngay.items():
        if g > cfg["gio_toi_da_ngay"]:
            bao("canhbao", f"{ai} học/dạy {g:g} giờ ngày {ng:%d/%m/%Y}.")
    for ng in sorted({b.ngay for b in hieu_luc}):
        if la_ngay_nghi(ng, cfg):
            bao("canhbao", f"Có buổi học vào {la_ngay_nghi(ng, cfg)} {ng:%d/%m/%Y}.")
    return kq


def hoc_vien_chung(bo):
    """{(mã a, mã b): [họ tên]}: học viên có ở cả hai lớp. Hai dòng cùng họ tên và năm sinh tính là một người."""
    nguoi = {}
    for h in bo.hoc_vien:
        nguoi.setdefault(khoa_nguoi(h), (h.ho_ten, set()))[1].update(h.lop)
    kq, ma = {}, [l.ma for l in bo.lop]
    for ten, lop in nguoi.values():
        cua = [m for m in ma if m in lop]
        for i, a in enumerate(cua):
            for b in cua[i + 1:]:
                kq.setdefault((a, b), []).append(ten)
    return kq


def vai_ten(ds, toi_da=3):
    return ", ".join(ds[:toi_da]) + (f" và {len(ds) - toi_da} người khác" if len(ds) > toi_da else "")


def kiem_tra_trung_ngay(bo, cfg):
    """Lớp chỉ ghi ngày thì không biết giờ: cảnh báo khi một học viên hoặc giảng viên ở hai lớp cùng ngày.
    Hai lớp đều có buổi học thì đã so theo giờ ở kiem_tra_buoi."""
    hieu_luc = [b for b in bo.buoi if b.trang_thai != "Hủy"]
    ngay, gv, chi_ngay = {}, {}, set()
    for l in bo.lop:
        cua = [b for b in hieu_luc if l.ma in b.lop]
        if not cua:
            chi_ngay.add(l.ma)
        ngay[l.ma] = {b.ngay for b in cua} if cua else set(l.ngay)
        gv[l.ma] = {khoa(b.giang_vien): b.giang_vien for b in cua if b.giang_vien} if cua else \
            {khoa(g): g for g in l.giang_vien}

    def chu(ds):
        ds = sorted(ds)
        return ", ".join(f"{d:%d/%m/%Y}" for d in ds[:5]) + (f" (và {len(ds) - 5} ngày khác)" if len(ds) > 5 else "")

    kq, hv_chung = [], hoc_vien_chung(bo)
    ma = [l.ma for l in bo.lop]
    for i, a in enumerate(ma):
        for b in ma[i + 1:]:
            chung = ngay[a] & ngay[b]
            if not chung or not {a, b} & chi_ngay:
                continue
            nguoi = hv_chung.get((a, b))
            if nguoi:
                can = gio_can(bo.tim_lop(a), cfg) + gio_can(bo.tim_lop(b), cfg)
                toi_da = len(ngay[a] | ngay[b]) * cfg["gio_toi_da_ngay"]
                qua = f" Tổng cần {can:g} giờ, vượt {toi_da:g} giờ của các ngày đã ghi." if can > toi_da else ""
                kq.append(Loi("canhbao", f"Học viên {vai_ten(nguoi)} học cả lớp {a} và {b} trong ngày {chu(chung)}.{qua}",
                              "LỚP HỌC", bo.tim_lop(b).dong, "Kiểm tra lại ngày học thực tế"))
            for k in sorted(set(gv[a]) & set(gv[b])):
                kq.append(Loi("canhbao", f"Giảng viên {gv[a][k]} ghi ở cả lớp {a} và {b} ngày {chu(chung)}.",
                              "LỚP HỌC", bo.tim_lop(b).dong, "Đúng nếu học ghép, sai thì sửa ngày hoặc giảng viên"))
    return kq


def kiem_tra_lop_chi_co_ngay(bo, cfg, hom_nay):
    """Lớp không có buổi học: ngày lấy ở LỚP HỌC."""
    kq = []
    co_buoi = {m for b in bo.buoi for m in b.lop}
    for l in bo.lop:
        if l.ma in co_buoi:
            continue
        if not l.ngay:
            kq.append(Loi("loi", f"Lớp {l.ma} chưa có ngày học.", "LỚP HỌC", l.dong,
                          "Nhập ngày đã học hoặc chia lịch"))
        elif max(l.ngay) >= hom_nay:
            kq.append(Loi("loi", f"Lớp {l.ma} có ngày {max(l.ngay):%d/%m/%Y} chưa học xong.",
                          "LỚP HỌC", l.dong, "Nhập thêm buổi đã học"))
        elif len(l.ngay) * cfg["gio_toi_da_ngay"] < gio_can(l, cfg):
            thieu = gio_can(l, cfg) - len(l.ngay) * cfg["gio_toi_da_ngay"]
            kq.append(Loi("canhbao", f"Lớp {l.ma} có {len(l.ngay)} ngày, còn thiếu ít nhất {thieu:g} giờ.",
                          "LỚP HỌC", l.dong, "Kiểm tra lại ngày đã học"))
    return kq


def co_the_tao_ho_so(bo, cfg, luc, lich_khac=()):
    """(được hay không, danh sách lỗi/cảnh báo)."""
    ds = list(bo.loi) + kiem_tra_buoi(bo, cfg, luc, lich_khac) + kiem_tra_lop_chi_co_ngay(bo, cfg, luc.date()) \
        + kiem_tra_trung_ngay(bo, cfg)
    if not bo.phu_trach:
        ds.append(Loi("loi", "Chưa nhập người phụ trách."))
    for hv, lop, co, can in thieu_gio(bo, cfg, luc):
        ds.append(Loi("loi", f"{hv.ho_ten} - lớp {lop.ma}: đã học {co:g}/{can:g} giờ, thiếu {can - co:g} giờ."))
    return not any(x.muc == "loi" for x in ds), ds
