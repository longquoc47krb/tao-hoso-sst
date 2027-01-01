"""Đọc file nhập: nội bộ (2.1, 2.4), danh sách khách điền (2.2) và danh sách một sheet ('File mau tao ho so')."""
import re
from datetime import datetime
import openpyxl
from .co_ban import (BoDuLieu, HocVien, LopHoc, BuoiHoc, chuan, khoa, doc_cccd,
                     doc_ngay, doc_ngay_sinh, doc_cac_ngay, doc_gio, bao_ngay_sinh_la,
                     chu_cong_ty, chu_ho_ten)
from .ten_cong_ty import doan, gon, theo_nhan, cong_ty_sheet, cot_cong_ty, cua_nguoi



def doc_file(duong_dan, cong_ty="", luc=None):
    bo = _doc(duong_dan, cong_ty, luc)
    bo.cong_ty = chu_cong_ty(bo.cong_ty)
    for h in bo.hoc_vien:
        h.ho_ten = chu_ho_ten(h.ho_ten)
        if khoa(h.don_vi) == khoa(bo.cong_ty):
            h.don_vi = bo.cong_ty
    for b in bo.buoi:
        b.hoc_chung = chu_cong_ty(b.hoc_chung)
    return bo


def _doc(duong_dan, cong_ty, luc):
    luc = luc or datetime.now()
    if str(duong_dan).lower().endswith(".xls"):
        wb = _mo_xls(duong_dan)
    else:
        wb = openpyxl.load_workbook(duong_dan, data_only=True)
    ten = {khoa(n): n for n in wb.sheetnames}
    if {"cong ty", "lop hoc", "hoc vien"} <= set(ten):
        return _noi_bo(wb, ten, luc)
    if "nhom 1" in ten or "nhom 3" in ten:
        return _khach(wb, ten, str(duong_dan))
    for ws in wb:
        dau = [khoa(c.value) for c in next(ws.iter_rows(max_row=1), [])]
        if "ho va ten" in dau and "noi dung huan luyen" in dau:
            bo = _mot_sheet(ws, dau, cong_ty)
            doan(bo, [], str(duong_dan))
            for h in bo.hoc_vien:
                h.don_vi = h.don_vi or bo.cong_ty
            return bo
    raise ValueError("Không nhận ra loại file. Cần file nhập nội bộ hoặc danh sách có cột "
                     "'Họ và tên', 'Nội dung huấn luyện'.")


def _mo_xls(duong_dan):
    """Đọc .xls (Excel 97-2003) thành workbook trong bộ nhớ, chỉ lấy giá trị."""
    import xlrd
    nguon = xlrd.open_workbook(duong_dan)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sh in nguon.sheets():
        ws = wb.create_sheet(sh.name)
        for r in range(sh.nrows):
            for c in range(min(sh.ncols, 30)):
                o = sh.cell(r, c)
                if o.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    continue
                v = o.value
                if o.ctype == xlrd.XL_CELL_DATE:
                    v = xlrd.xldate_as_datetime(v, nguon.datemode)
                elif o.ctype == xlrd.XL_CELL_NUMBER and v.is_integer():
                    v = int(v)
                ws.cell(r + 1, c + 1, v)
    return wb


def _o(ws, r, c):
    return ws.cell(r, c).value


def _cot(ws, *tu_khoa):
    """Số cột có tiêu đề (dòng 4) chứa từ khóa; 0 nếu không có."""
    for c in range(1, ws.max_column + 1):
        t = khoa(_o(ws, 4, c))
        if t and all(k in t for k in tu_khoa):
            return c
    return 0


def _so(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def _noi_bo(wb, ten, luc):
    bo = BoDuLieu()
    _cong_ty(bo, wb[ten["cong ty"]])
    _lop_hoc(bo, wb[ten["lop hoc"]])
    _hoc_vien(bo, wb[ten["hoc vien"]])
    if "buoi hoc" in ten:
        _buoi_hoc(bo, wb[ten["buoi hoc"]], luc)
    return bo


def _cong_ty(bo, ws):
    bo.cong_ty = chuan(ws["B4"].value)
    bo.gct = chuan(ws["B5"].value)
    bo.phu_trach = chuan(ws["B9"].value)
    if chuan(ws["B10"].value):
        try:
            bo.gio_chung = float(ws["B10"].value)
        except ValueError:
            bo.bao("loi", "Giờ phần chung nhóm 3 không phải số.", "CÔNG TY", 10)
    stt, ngay = _so(ws["B6"].value), doc_ngay(ws["B7"].value)
    if stt and ngay:
        bo.so_qd["44"] = (stt, ngay)
    them = {}
    for r in range(1, ws.max_row + 1):
        nhan = khoa(_o(ws, r, 1))
        if nhan.startswith("dia chi"):
            bo.dia_chi = chuan(_o(ws, r, 2))
        m = re.match(r"(so|ngay).*quyet dinh.*?(nd\s*25|nd\s*62|scc)", nhan)
        if m:
            nd = {"nd25": "25", "nd62": "62", "scc": "SCC"}[m[2].replace(" ", "")]
            them.setdefault(nd, {})[m[1]] = _o(ws, r, 2)
    for nd, v in them.items():
        stt, ngay = _so(v.get("so")), doc_ngay(v.get("ngay"))
        if stt and ngay:
            bo.so_qd[nd] = (stt, ngay)


def _nghi_dinh(v):
    k = khoa(v).replace(" ", "")
    if not k:
        return "44"
    if "scc" in k or "socuu" in k:
        return "SCC"
    m = re.search(r"(44|25|62)", k)
    return m[1] if m else chuan(v)


def _loai(v):
    k = khoa(v)
    if not k or k == "lan dau":
        return "Lần đầu"
    if k == "dinh ky":
        return "Định kỳ"
    if k == "huan luyen lai":
        return "Huấn luyện lại"
    return chuan(v)


def _doi_tuong(v):
    k = khoa(v)
    if "luc luong" in k:
        return "Lực lượng sơ cứu"
    if "nguoi lao dong" in k:
        return "Người lao động"
    return chuan(v)


def _lop_hoc(bo, ws):
    c_nd, c_dt, c_mau = _cot(ws, "nghi dinh"), _cot(ws, "doi tuong"), _cot(ws, "mau chung nhan")
    c_tach = _cot(ws, "tach tu")
    for r in range(6, ws.max_row + 1):
        if not any(chuan(_o(ws, r, c)) for c in range(1, 8)):
            continue
        l = LopHoc(chuan(_o(ws, r, 1)).upper(), dong=r)
        l.nghi_dinh = _nghi_dinh(_o(ws, r, c_nd)) if c_nd else "44"
        l.nhom = _so(_o(ws, r, 2)) or 0
        if not l.nhom and l.nghi_dinh in ("44", "25"):
            bo.bao("loi", f"Lớp {l.ma}: thiếu nhóm.", "LỚP HỌC", r)
            continue
        if l.nghi_dinh == "44" and not 1 <= l.nhom <= 6:
            bo.bao("loi", f"Lớp {l.ma}: nhóm phải từ 1 đến 6.", "LỚP HỌC", r)
            continue
        l.noi_dung = chuan(_o(ws, r, 3))
        tu, den, cac = _o(ws, r, 4), _o(ws, r, 5), _o(ws, r, 6)
        if chuan(cac):
            l.ngay = doc_cac_ngay(cac)
        elif chuan(tu) or chuan(den):
            a, b = doc_ngay(tu), doc_ngay(den)
            l.ngay = None if not (a and b) or b < a else \
                [d for d in doc_cac_ngay(f"{a:%d/%m/%Y}-{b:%d/%m/%Y}") or [] if d.weekday() != 6] or None
        if l.ngay is None:
            bo.bao("loi", f"Lớp {l.ma}: ngày học sai.", "LỚP HỌC", r, "Ví dụ 14,15,17/12/2026")
            l.ngay = []
        l.ngay_ky = doc_ngay(_o(ws, r, 7))
        l.giang_vien = [chuan(_o(ws, r, c)) for c in (8, 9, 10) if chuan(_o(ws, r, c))]
        l.loai = _loai(_o(ws, r, 13))
        if c_dt:
            l.doi_tuong_scc = _doi_tuong(_o(ws, r, c_dt))
        if c_mau and chuan(_o(ws, r, c_mau)):
            l.mau_scc = chuan(_o(ws, r, c_mau))
        if c_tach:
            l.tach = chuan(_o(ws, r, c_tach)).upper()
        bo.lop.append(l)


def _hoc_vien(bo, ws):
    c_bac, c_vt = _cot(ws, "bac"), _cot(ws, "vi tri")
    stt = 0
    for r in range(6, ws.max_row + 1):
        if not any(chuan(_o(ws, r, c)) for c in range(2, 16)):
            continue
        stt += 1
        h = HocVien(stt, chuan(_o(ws, r, 2)), dong=r)
        h.gioi_tinh = chuan(_o(ws, r, 3))
        h.ngay_sinh = doc_ngay_sinh(_o(ws, r, 4))
        bao_ngay_sinh_la(bo, h.ho_ten, _o(ws, r, 4), ws.title, r)
        h.cccd = doc_cccd(_o(ws, r, 5))
        h.quoc_tich = chuan(_o(ws, r, 6)) or "Việt Nam"
        h.chuc_vu = chuan(_o(ws, r, 7))
        h.don_vi = chuan(_o(ws, r, 8)) or bo.cong_ty
        h.msnv = chuan(_o(ws, r, 9))
        h.lop = [chuan(_o(ws, r, c)).upper() for c in range(10, 16) if chuan(_o(ws, r, c))]
        if c_bac:
            h.bac_dien = chuan(_o(ws, r, c_bac))
        if c_vt:
            h.vi_tri = chuan(_o(ws, r, c_vt))
        bo.hoc_vien.append(h)


def _buoi_hoc(bo, ws, luc):
    co_cot_tt = "trang thai" in khoa(_o(ws, 4, 16))
    for r in range(6, ws.max_row + 1):
        if not chuan(_o(ws, r, 1)):
            continue
        ngay, tu, den = doc_ngay(_o(ws, r, 1)), doc_gio(_o(ws, r, 2)), doc_gio(_o(ws, r, 3))
        if not (ngay and tu and den):
            bo.bao("loi", "Ngày hoặc giờ học sai.", "BUỔI HỌC", r, "Ngày dd/mm/yyyy, giờ hh:mm")
            continue
        b = BuoiHoc(ngay, tu, den, nghi=_so(_o(ws, r, 4)) or 0, dong=r)
        b.lop = list(dict.fromkeys(chuan(_o(ws, r, c)).upper() for c in (5, 6, 7, 8, 14, 15)
                                   if chuan(_o(ws, r, c))))
        b.giang_vien = chuan(_o(ws, r, 9))
        if not b.giang_vien:
            bo.bao("loi", "Buổi học thiếu giảng viên.", "BUỔI HỌC", r)
        b.vang = {int(x) for x in re.findall(r"\d+", chuan(_o(ws, r, 10)))}
        b.hoc_chung = chuan(_o(ws, r, 13))
        tt = khoa(_o(ws, r, 16))
        if not co_cot_tt:
            b.trang_thai = "Đã học" if b.da_ket_thuc(luc) else "Dự kiến"
        else:
            b.trang_thai = {"da hoc": "Đã học", "huy": "Hủy"}.get(tt, "Dự kiến")
        bo.buoi.append(b)


def _noi_dung(s):
    """'An toàn hóa chất NĐ 25 - Nhóm 2' -> (nghị định, nhóm, nội dung, loại, đối tượng)."""
    k = khoa(s)
    loai = "Định kỳ" if "dinh ky" in k else "Huấn luyện lại" if "huan luyen lai" in k else "Lần đầu"
    nhom = int(m[1]) if (m := re.search(r"nhom\s*([1-6])", k)) else 0
    phan = [p.strip() for p in chuan(s).split(" - ", 1)]
    if "so cap cuu" in k or "so cuu, cap cuu" in k or re.search(r"\bscc\b", k):
        dt = "Lực lượng sơ cứu" if "luc luong" in k else "Người lao động" if "nguoi lao dong" in k else ""
        return "SCC", 0, "", loai, dt
    if re.search(r"nd\s*62", k):
        return "62", 0, "", loai, ""
    if re.search(r"nd\s*25", k):
        return "25", nhom, "", loai, ""
    if k.startswith("nhom") and nhom:
        nd = phan[1] if len(phan) > 1 and khoa(phan[1]) not in ("lan dau", "dinh ky") else ""
        return "44", nhom, nd, loai, ""
    return None


def _mot_sheet(ws, dau, cong_ty):
    bo = BoDuLieu(cong_ty=chuan(cong_ty))
    cot = lambda *k: next((i for i, t in enumerate(dau) if any(x in t for x in k)), None)
    c = {"ten": cot("ho va ten"), "msnv": cot("msnv"), "ns": cot("ngay sinh", "nam sinh"), "cv": cot("chuc vu"),
         "nd": cot("noi dung"), "nh": cot("ngay hoc"), "gv": cot("giang vien"), "bac": cot("bac"),
         "lt": cot("ly thuyet"), "th": cot("thuc hanh"), "gt": cot("gioi tinh"), "cc": cot("cccd", "cmnd", "ho chieu"),
         "dv": cot("don vi", "cong ty")}
    nguoi, lop, dem = {}, {}, {}
    c_ct = cot_cong_ty(dau)
    for r, dong in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        def v(k):
            return dong[c[k]] if c[k] is not None and c[k] < len(dong) else None
        if not chuan(v("ten")) and not chuan(v("nd")):
            continue
        ten = chuan(v("ten"))
        nd = _noi_dung(v("nd"))
        if not nd:
            bo.bao("loi", f"{ten}: không hiểu nội dung huấn luyện '{chuan(v('nd'))}'.", ws.title, r)
            continue
        ndinh, nhom, noi_dung, loai, dt = nd
        diem = [(x, _so(v(x))) for x in ("lt", "th")]
        if ndinh in ("62", "25"):
            nguong, can = (80, ("lt", "th")) if ndinh == "62" else (50, ("lt",))
            thieu = [x for x, d in diem if x in can and d is None]
            if thieu:
                bo.bao("canhbao", f"{ten}: chưa có điểm, hãy xác nhận đã đạt.", ws.title, r)
            if any(d is not None and d < nguong for x, d in diem if x in can):
                bo.bao("canhbao", f"{ten}: không đạt, không đưa vào hồ sơ.", ws.title, r)
                continue
        ngay = doc_cac_ngay(v("nh"))
        if ngay is None:
            bo.bao("loi", f"{ten}: ngày học sai '{chuan(v('nh'))}'.", ws.title, r, "Ví dụ 14,15,17/12/2026")
            ngay = []
        gv = chuan(v("gv"))
        kl = (ndinh, nhom, khoa(noi_dung), loai, dt, tuple(ngay), khoa(gv))
        if kl not in lop:
            goc = {"44": f"N{nhom}", "25": f"HC{nhom}", "62": "DIEN", "SCC": "SCC"}[ndinh]
            dem[goc] = dem.get(goc, 0) + 1
            ma = f"{goc}-{dem[goc]:02d}"
            lop[kl] = LopHoc(ma, ndinh, nhom, noi_dung, ngay, giang_vien=[gv] if gv else [],
                             loai=loai, doi_tuong_scc=dt, dong=r)
            bo.lop.append(lop[kl])
        ns = doc_ngay_sinh(v("ns"))
        bao_ngay_sinh_la(bo, ten, v("ns"), ws.title, r)
        cccd = doc_cccd(v("cc"))
        cty = cua_nguoi(dong[c_ct] if c_ct is not None and c_ct < len(dong) else "", v("dv"), "")
        kn = (khoa(ten), ns, cccd, gon(cty))
        if kn not in nguoi:
            nguoi[kn] = h = HocVien(len(nguoi) + 1, ten, ns, chuan(v("gt")), cccd, chuc_vu=chuan(v("cv")),
                                    don_vi=chuan(v("dv")) or bo.cong_ty, msnv=chuan(v("msnv")), dong=r, cty=cty)
            bo.hoc_vien.append(h)
        h = nguoi[kn]
        h.bac_dien = h.bac_dien or chuan(v("bac"))
        if lop[kl].ma not in h.lop:
            h.lop.append(lop[kl].ma)
    return bo


def _khach(wb, ten, duong_dan=""):
    """Danh sách khách điền (mục 2.2). Dò cột theo tiêu đề. Ngày học và giảng viên nhập trong app."""
    bo, dau_sheet = BoDuLieu(), []
    if "thong tin" in ten:
        dau_sheet.append(list(wb[ten["thong tin"]].iter_rows(max_row=30, values_only=True)))
        for r in wb[ten["thong tin"]].iter_rows(max_col=2, values_only=True):
            nhan = khoa(r[0])
            if nhan.startswith("ten cong ty"):
                bo.cong_ty = chuan(r[1])
            elif nhan.startswith("dia chi"):
                bo.dia_chi = chuan(r[1])
    nguoi, lop, dem = {}, {}, {}
    for nhom in range(1, 7):
        if f"nhom {nhom}" not in ten:
            continue
        ws = wb[ten[f"nhom {nhom}"]]
        hang = list(ws.iter_rows(values_only=True))
        dau = next((i for i, r in enumerate(hang[:20]) if any("ho va ten" in khoa(x) or khoa(x) == "ho ten" for x in r)), None)
        if dau is None:
            if any(any(chuan(x) for x in r) for r in hang):
                bo.bao("loi", "Không tìm thấy dòng tiêu đề có cột Họ và tên.", ws.title)
            continue
        dau_trang = _dau_trang(hang[:dau])
        dau_sheet.append(hang[:dau])
        td = [khoa(x) for x in hang[dau]]
        c_ct, ct_sheet = cot_cong_ty(td), cong_ty_sheet(dau_trang, hang[:dau])
        if ct_sheet and dau_trang.get("dia_chi"):
            bo.dia_chi_ct.setdefault(gon(ct_sheet), dau_trang["dia_chi"])
        cot = lambda *k: next((i for i, t in enumerate(td) if any(x in t for x in k)), None)
        c = {"ten": cot("ho va ten", "ho ten"), "gt": cot("gioi tinh"), "ns": cot("ngay sinh", "nam sinh"),
             "cv": cot("chuc vu"), "msnv": cot("msnv", "ma so nhan vien"), "cc": cot("cccd", "cmnd", "ho chieu"),
             "dv": cot("don vi", "noi lam viec"), "qt": cot("quoc tich"), "nd": cot("noi dung"),
             "kq": cot("ket qua"), "dk": cot("dinh ky"), "ld": cot("lan dau")}
        for r, dong in enumerate(hang[dau + 1:], dau + 2):
            def v(k):
                return dong[c[k]] if c[k] is not None and c[k] < len(dong) else None
            chan = khoa(" ".join(chuan(x) for x in dong[:3]))
            if "don vi huan luyen" in chan or "dai dien" in chan or "ky ten" in chan:
                break
            hoten = chuan(v("ten"))
            if not hoten or khoa(hoten).startswith("vd:"):
                continue
            if "khong dat" in khoa(v("kq")):
                bo.bao("canhbao", f"{hoten}: Không đạt, không đưa vào hồ sơ.", ws.title, r)
                continue
            dinh_ky, lan_dau = bool(chuan(v("dk"))), bool(chuan(v("ld")))
            if dinh_ky and lan_dau:
                bo.bao("loi", f"{hoten}: đánh dấu cả Định kỳ và Lần đầu.", ws.title, r, "Chỉ giữ một dấu")
            elif not dinh_ky and not lan_dau:
                bo.bao("canhbao", f"{hoten}: không đánh dấu, tính là Lần đầu.", ws.title, r)
            loai = "Định kỳ" if dinh_ky and not lan_dau else "Lần đầu"
            noi_dung = chuan(v("nd")) if nhom == 3 else ""
            kl = (nhom, khoa(noi_dung), loai)
            if kl not in lop:
                dem[nhom] = dem.get(nhom, 0) + 1
                lop[kl] = LopHoc(f"N{nhom}-{dem[nhom]:02d}", "44", nhom, noi_dung, loai=loai, dong=r)
                bo.lop.append(lop[kl])
            ns = doc_ngay_sinh(v("ns"))
            bao_ngay_sinh_la(bo, hoten, v("ns"), ws.title, r)
            cccd = doc_cccd(v("cc"))
            cty = cua_nguoi(dong[c_ct] if c_ct is not None and c_ct < len(dong) else "", v("dv"), ct_sheet)
            if dau_trang:          # chỉ lấy đầu trang của sheet có học viên
                _ghi_cong_ty(bo, dau_trang, ws.title)
                dau_trang = None
            kn = next((k for k in nguoi if k[0] == khoa(hoten) and k[1] == ns
                       and not (k[2] and cccd and k[2] != cccd)
                       and not (nguoi[k].cty and cty and gon(nguoi[k].cty) != gon(cty))), None)
            if kn is None:
                kn = (khoa(hoten), ns, cccd, gon(cty))
                nguoi[kn] = HocVien(len(nguoi) + 1, hoten, ns, chuan(v("gt")), cccd,
                                    chuan(v("qt")) or "Việt Nam", chuan(v("cv")),
                                    chuan(v("dv")) or bo.cong_ty, chuan(v("msnv")), dong=r, cty=cty)
                bo.hoc_vien.append(nguoi[kn])
            if lop[kl].ma not in nguoi[kn].lop:
                nguoi[kn].lop.append(lop[kl].ma)
    doan(bo, dau_sheet, duong_dan)
    for h in bo.hoc_vien:
        h.don_vi = h.don_vi or bo.cong_ty
    return bo


def _dau_trang(hang):
    """Thông tin công ty ghi ở đầu sheet: '1. Tên Công ty: ABC' hoặc giá trị ở ô bên cạnh."""
    kq = {}
    nhan = {"cong_ty": "ten cong ty", "dia_chi": "dia chi", "thoi_gian": "thoi gian huan luyen"}
    for r in hang:
        o = list(dict.fromkeys(chuan(x) for x in r if chuan(x)))      # ô gộp lặp lại cùng một chữ
        if not o:
            continue
        for k, tu in nhan.items():
            dau = khoa(o[0].split(":", 1)[0])
            if tu in dau and "ghi chu" not in dau:
                sau = o[0].split(":", 1)[1].strip() if ":" in o[0] else ""
                kq[k] = (sau or (o[1] if len(o) > 1 else "")).strip(" .…")
    kq["cong_ty"] = kq.get("cong_ty") or theo_nhan(hang)
    return kq


def _ghi_cong_ty(bo, dt, sheet):
    ten = dt.get("cong_ty", "")
    if ten and bo.cong_ty and gon(ten) != gon(bo.cong_ty):
        bo.bao("loi", f"Tên công ty '{ten}' khác với '{bo.cong_ty}'.", sheet, 3, "Ghi thống nhất một tên")
    bo.cong_ty = bo.cong_ty or ten
    bo.dia_chi = bo.dia_chi or dt.get("dia_chi", "")
    if dt.get("thoi_gian"):
        bo.bao("canhbao", f"Khách ghi thời gian huấn luyện '{dt['thoi_gian']}'. "
                          "App không tự lấy; hãy nhập ngày đã học thật.", sheet, 10)
