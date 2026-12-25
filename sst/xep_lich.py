"""Chia lịch (mục 3.4). Chỉ xếp từ hôm nay trở đi, không đụng vào buổi đã có."""
from datetime import timedelta, time, datetime
from .co_ban import BuoiHoc, khoa
from .giang_vien import linh_vuc
from .tinh_gio import gio_can, gio_hoc_vien, la_ngay_nghi

KHUNG_MAC_DINH = ((time(7, 30), time(11, 30)), (time(13, 0), time(17, 0)))


def _phut(t):
    return t.hour * 60 + t.minute


def _cong(t, gio):
    p = _phut(t) + round(gio * 60)
    return time(p // 60, p % 60)


def xep_lich(bo, cfg, luc, tu_ngay, den_ngay, khung=KHUNG_MAC_DINH, ngay_nghi=(), lich_khac=(),
             ghep_phap_luat=False, giang_vien=(), ngay_ban=None, so_phong=0, mot_lop_ngay=False):
    """Trả (buổi mới ở trạng thái Dự kiến, [(mã lớp, giờ còn thiếu, lý do)]).
    giang_vien: [{ten, chuyen_mon}] được chọn cho đợt này, dùng cho lớp chưa ghi giảng viên.
    ngay_ban: {tên: [ngày]}. so_phong: số buổi tối đa cùng giờ (0 là không giới hạn).
    mot_lop_ngay: học viên đã có buổi của lớp khác trong ngày thì không xếp thêm lớp này."""
    ban = {khoa(t): set(d) for t, d in (ngay_ban or {}).items()}
    toi_da = cfg.get("si_so_ly_thuyet", 120)
    tu_ngay = max(tu_ngay, luc.date())
    moi = []
    tam = list(bo.buoi)
    goc = bo.buoi
    # lớp đã nhập ngày học thật và không có buổi nào: coi là đã học, không xếp thêm
    da_hoc_theo_ngay = {l.ma for l in bo.lop if l.ngay and max(l.ngay) < luc.date()
                        and not any(l.ma in b.lop for b in goc)}

    def con_thieu():
        bo.buoi = tam
        kq = {}
        for h in bo.hoc_vien:
            gio = gio_hoc_vien(bo, h, luc, tinh_du_kien=True)
            for m, g in gio.items():
                l = bo.tim_lop(m)
                if m in da_hoc_theo_ngay:
                    continue
                kq[m] = max(kq.get(m, 0), gio_can(l, cfg) - g)
        bo.buoi = goc
        return kq

    def hoc_vien_cua(ds):
        return [h for h in bo.hoc_vien if set(h.lop) & set(ds)]

    def theo_chuyen_mon(mon):
        return [g["ten"] for g in giang_vien if mon in g.get("chuyen_mon", [])]

    def thu_xep(ds_lop, so_gio, mon=None):
        """Xếp so_gio cho nhóm lớp ds_lop. Trả số giờ chưa xếp được."""
        ngay = tu_ngay
        lops = [bo.tim_lop(m) for m in ds_lop]
        gvs = list(dict.fromkeys(g for l in lops for g in l.giang_vien))
        if not gvs:
            gvs = theo_chuyen_mon(mon or linh_vuc(lops[0]))
        if not gvs:
            return so_gio
        nguoi = hoc_vien_cua(ds_lop)
        while so_gio > 1e-9 and ngay <= den_ngay:
            if not la_ngay_nghi(ngay, cfg, ngay_nghi):
                for bat_dau, ket_thuc in khung:
                    if so_gio <= 1e-9:
                        break
                    gio = min(so_gio, (_phut(ket_thuc) - _phut(bat_dau)) / 60)
                    het = _cong(bat_dau, gio)
                    if datetime.combine(ngay, bat_dau) <= luc:
                        continue
                    cung_ngay = [b for b in tam if b.ngay == ngay and b.trang_thai != "Hủy"]
                    if so_phong and sum(b.tu < het and bat_dau < b.den for b in cung_ngay) >= so_phong:
                        continue
                    thu = BuoiHoc(ngay, bat_dau, het, lop=list(ds_lop))
                    ten_lop_trung = {m for b in cung_ngay if b.giao(thu) for m in b.lop}
                    if any(set(h.lop) & ten_lop_trung for h in nguoi):
                        continue
                    if mot_lop_ngay and any((set(b.lop) - set(ds_lop)) & set(h.lop)
                                            for b in cung_ngay for h in nguoi):
                        continue
                    if any(sum(b.so_gio for b in cung_ngay if set(b.lop) & set(h.lop)) + gio
                           > cfg["gio_toi_da_ngay"] for h in nguoi):
                        continue
                    ranh = []
                    for gv in gvs:
                        if ngay in ban.get(khoa(gv), ()):
                            continue
                        cua_gv = [b for b in cung_ngay if khoa(b.giang_vien) == khoa(gv)]
                        ngoai = [k for k in lich_khac if k["ngay"] == ngay and khoa(k["giang_vien"]) == khoa(gv)
                                 and khoa(k.get("cong_ty")) != khoa(bo.cong_ty)]
                        if any(b.giao(thu) for b in cua_gv):
                            continue
                        if any(k.get("tu") is None or (bat_dau < k["den"] and k["tu"] < het) for k in ngoai):
                            continue
                        day = sum(b.so_gio for b in cua_gv) + sum(
                            (_phut(k["den"]) - _phut(k["tu"])) / 60 for k in ngoai if k.get("tu"))
                        if day + gio > cfg["gio_toi_da_ngay"]:
                            continue
                        ranh.append(gv)
                    if not ranh:
                        continue
                    tu_phan = not any(l.giang_vien for l in lops)
                    cu = {khoa(b.giang_vien) for b in tam if b.lop == list(ds_lop) and b.trang_thai != "Hủy"}
                    # tự phân theo chuyên môn thì giữ một người cho cả lớp
                    thu.giang_vien = min(ranh, key=lambda g: (tu_phan and khoa(g) not in cu,
                                                             sum(khoa(b.giang_vien) == khoa(g) for b in tam)))
                    tam.append(thu)
                    moi.append(thu)
                    so_gio -= gio
            ngay += timedelta(1)
        return so_gio

    # 0) ghép 8 giờ pháp luật: lớp nhóm 1, 2, 3, 5 lần đầu chưa có buổi nào
    if ghep_phap_luat:
        cum = []                                   # [(mã lớp, học viên)]
        for l in bo.lop:
            if l.nghi_dinh != "44" or l.nhom not in (1, 2, 3, 5) or l.loai != "Lần đầu" \
                    or l.ma in da_hoc_theo_ngay or any(l.ma in b.lop and b.trang_thai != "Hủy" for b in tam):
                continue
            nguoi = {h.stt for h in bo.hoc_vien if l.ma in h.lop}
            # một buổi: tối đa 6 lớp, không quá sĩ số, không ai thuộc hai lớp
            for c in cum:
                if len(c[0]) < 6 and not c[1] & nguoi and len(c[1]) + len(nguoi) <= toi_da:
                    c[0].append(l.ma)
                    c[1].update(nguoi)
                    break
            else:
                cum.append(([l.ma], set(nguoi)))
        for ds, _ in cum:
            if len(ds) > 1:
                thu_xep(ds, 8, "pl")
    # 1) phần chung nhóm 3: học ghép các lớp nhóm 3 cùng loại huấn luyện
    nhom3 = [l for l in bo.lop if l.nghi_dinh == "44" and l.nhom == 3]
    for loai in ("Lần đầu", "Định kỳ"):
        ds = [l.ma for l in nhom3 if l.loai == loai and l.ma not in da_hoc_theo_ngay]
        if len(ds) < 2:
            continue
        for i in range(0, len(ds), 6):
            cum = ds[i:i + 6]
            if len(cum) < 2:
                continue
            tran = bo.gio_chung * (0.5 if loai == "Định kỳ" else 1)
            da_co = max((sum(b.so_gio for b in tam if b.trang_thai != "Hủy"
                             and len(set(b.lop) & set(cum)) >= 2 and m in b.lop) for m in cum), default=0)
            thieu = con_thieu()
            can_xep = min(tran - da_co, max(thieu.get(m, 0) for m in cum))
            if can_xep > 0:
                thu_xep(cum, can_xep, "nv")
    # 2) phần riêng
    for l in bo.lop:
        thieu = con_thieu().get(l.ma, 0)
        if thieu > 1e-9:
            thu_xep([l.ma], thieu)
    chua_du = []
    for m, g in con_thieu().items():
        if g > 1e-9:
            l = bo.tim_lop(m)
            ly_do = "chưa giảng viên được chọn nào có chuyên môn này, hãy chọn thêm hoặc ghi giảng viên cho lớp" \
                if not l.giang_vien and not theo_chuyen_mon(linh_vuc(l)) else \
                f"hết chỗ trống đến {den_ngay:%d/%m/%Y} (trùng lịch, giới hạn giờ/ngày, ngày nghỉ)"
            chua_du.append((m, g, ly_do))
    return moi, chua_du


def nam_thieu_lich_le(cfg, tu_ngay, den_ngay):
    """Năm chưa có lịch Tết, Giỗ Tổ trong cấu hình."""
    return [n for n in range(tu_ngay.year, den_ngay.year + 1)
            if n not in cfg["nam_da_co_lich_tet_gio_to"]]
