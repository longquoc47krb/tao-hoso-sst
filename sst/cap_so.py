"""Cấp số (mục 3.5, 3.6, 3.7). Sang năm mới đánh lại từ 1."""


def so_quyet_dinh(stt, ngay):
    return f"{int(stt):02d}-{ngay.month:02d}/QĐ-CNKQHL"


def so_ke_tiep(da_cap, nam):
    """da_cap: [(số, năm ký)] theo đúng thứ tự dòng trong file theo dõi.
    Trả (số kế tiếp, cảnh báo). Số cuối + 1 trong cùng năm; năm mới bắt đầu từ 1."""
    cung_nam = [s for s, n in da_cap if n == nam]
    if not cung_nam:
        return 1, ""
    cuoi, lon_nhat = cung_nam[-1], max(cung_nam)
    cb = ""
    if lon_nhat != cuoi:
        cb = f"Số dòng cuối là {cuoi} nhưng file đã có số {lon_nhat}. Kiểm tra số bắt đầu."
    return cuoi + 1, cb


def dang_ghi(so, loai, nam, nhom=0):
    return {
        "cn44": f"{so}/N{nhom}/{nam}",
        "the44": f"{so}/{nam}/TATLĐ",
        "cn25": f"{so}/N{nhom}-NĐ25/{nam}",
        "the62": f"{so}/{nam}/HLATMN/TATĐ",
        "scc": f"{so}/{nam}-CNSCC",
    }[loai]


def gan_so(khoa_nguoi, da_co, bat_dau, so_da_dung):
    """Gán số cho từng khóa (người/nội dung). Tạo lại cùng bộ thì dùng lại số cũ.
    Trả ({khóa: số}, cảnh báo)."""
    kq, cb, so = {}, [], bat_dau
    dung = set(so_da_dung)
    for k in khoa_nguoi:
        if k in da_co:
            kq[k] = da_co[k]
            continue
        if so in dung:
            cb.append(f"Số {so} đã có người dùng, bỏ qua.")
            while so in dung:
                so += 1
        kq[k] = so
        dung.add(so)
        so += 1
    moi = [v for k, v in kq.items() if k not in da_co]
    if moi and so_da_dung and min(moi) > max(so_da_dung) + 1:
        cb.append(f"Số bắt đầu {min(moi)} bỏ cách số sau {max(so_da_dung)}.")
    return kq, cb
