"""Đọc danh sách học viên theo cách chia nhóm của từng sheet; một file có thể gộp nhiều loại hồ sơ.

Cách chia của mỗi sheet: cả sheet một nhóm ('sheet'), một cột ghi nhóm ('cot'), ma trận đánh dấu ('matran'),
hoặc không lấy ('bo'). Cột và dòng đánh số từ 0.
"""
import hashlib
import json
import re
import openpyxl
from .co_ban import BoDuLieu, HocVien, LopHoc, chu_ho_ten, chuan, khoa, doc_cccd, doc_ngay_sinh, bao_ngay_sinh_la
from .doc_file import _dau_trang, _ghi_cong_ty, _mo_xls, _noi_dung, _so
from .mau_nhap import NOI_DUNG
from .ten_cong_ty import cong_ty_sheet, cot_cong_ty, cua_nguoi, doan, gon, trong_cau

BO_QUA = "— bỏ qua —"
N3_THEO_COT = "ATVSLĐ nhóm 3 – theo cột nội dung"

# các cột thông tin học viên: (khóa, nhãn, từ khóa trong tiêu đề)
COT = (("ten", "Họ và tên *", ("ho va ten", "ho ten")), ("gt", "Giới tính", ("gioi tinh",)),
       ("ns", "Ngày sinh", ("ngay sinh", "nam sinh")), ("cccd", "CCCD / hộ chiếu", ("cccd", "cmnd", "ho chieu")),
       ("cv", "Chức vụ", ("chuc vu",)), ("msnv", "MSNV", ("msnv", "ma so nhan vien", "ma nv")),
       ("dv", "Đơn vị", ("don vi", "noi lam viec", "bo phan")), ("nd", "Nội dung nhóm 3", ("noi dung",)),
       ("qt", "Quốc tịch", ("quoc tich",)), ("bac", "Bậc an toàn điện", ("bac",)),
       ("lt", "Điểm lý thuyết", ("ly thuyet",)), ("th", "Điểm thực hành", ("thuc hanh",)),
       ("ld", "Đánh dấu Lần đầu", ("lan dau",)), ("dk", "Đánh dấu Định kỳ", ("dinh ky",)),
       ("kq", "Kết quả", ("ket qua",)))
N3 = "ATVSLĐ nhóm 3 – "


def cac_nhom(noi_dung=()):
    """Nhãn chọn -> (nghị định, nhóm, nội dung, đối tượng SCC)."""
    nd = list(dict.fromkeys(list(noi_dung) or NOI_DUNG))
    kq = {f"ATVSLĐ nhóm {n}": ("44", n, "", "") for n in (1, 2)}
    kq.update({f"ATVSLĐ nhóm 3 – {x}": ("44", 3, x, "") for x in nd})
    kq[N3_THEO_COT] = ("44", 3, None, "")
    kq.update({f"ATVSLĐ nhóm {n}": ("44", n, "", "") for n in (4, 5, 6)})
    kq.update({f"Hóa chất NĐ 25 – nhóm {n}": ("25", n, "", "") for n in (1, 2, 3)})
    kq["An toàn điện NĐ 62"] = ("62", 0, "", "")
    kq["Sơ cấp cứu – người lao động"] = ("SCC", 0, "", "Người lao động")
    kq["Sơ cấp cứu – lực lượng sơ cứu"] = ("SCC", 0, "", "Lực lượng sơ cứu")
    return kq


def tra_nhom(nhan):
    """Nhãn chọn -> (nghị định, nhóm, nội dung, đối tượng); nội dung nhóm 3 gõ tay cũng nhận."""
    if nhan.startswith(N3) and nhan != N3_THEO_COT:
        return "44", 3, nhan[len(N3):], ""
    return cac_nhom()[nhan]


def goi_y(chu):
    """Nhóm điền sẵn khi tên sheet, giá trị hay tiêu đề đã ghi rõ; không rõ thì để bỏ qua."""
    k = khoa(chu)
    m = re.search(r"nhom\D{0,3}([1-6])(?!\d)", k)
    if "hoa chat" in k or re.search(r"nd\s*25", k):
        return f"Hóa chất NĐ 25 – nhóm {m[1]}" if m and m[1] in "123" else BO_QUA
    if "so cap cuu" in k or re.search(r"\bscc\b", k):
        if "luc luong" in k:
            return "Sơ cấp cứu – lực lượng sơ cứu"
        return "Sơ cấp cứu – người lao động" if "nguoi lao dong" in k else BO_QUA
    if re.search(r"nd\s*62", k):
        return "An toàn điện NĐ 62"
    if m:
        if m[1] != "3":
            return f"ATVSLĐ nhóm {m[1]}"
        nd = _noi_dung(chu)                 # 'Nhóm 3 - KTAT hàn, cắt kim loại'
        return N3 + nd[2] if nd and nd[2] else N3_THEO_COT
    return BO_QUA


def doc_luoi(duong_dan):
    """{tên sheet: [[giá trị]]}; ô gộp được điền giá trị cho mọi ô trong vùng."""
    if str(duong_dan).lower().endswith(".xls"):
        wb = _mo_xls(duong_dan)
    else:
        wb = openpyxl.load_workbook(duong_dan, data_only=True)
    kq = {}
    for ws in wb:
        luoi = [list(r) for r in ws.iter_rows(values_only=True)]
        for v in ws.merged_cells.ranges:
            if v.min_row > len(luoi):
                continue
            gt = luoi[v.min_row - 1][v.min_col - 1]
            for r in range(v.min_row - 1, min(v.max_row, len(luoi))):
                for c in range(v.min_col - 1, min(v.max_col, len(luoi[r]))):
                    luoi[r][c] = gt
        while luoi and not any(chuan(x) for x in luoi[-1]):
            luoi.pop()
        if luoi:
            kq[ws.title] = luoi
    return kq


def doan_dong_tieu_de(luoi):
    """Dòng có ô Họ và tên; tiêu đề gộp nhiều dòng thì lấy dòng cuối. Không thấy thì dòng đầu."""
    for i, r in enumerate(luoi[:30]):
        o = [j for j, x in enumerate(r) if any(t in khoa(x) for t in COT[0][2])]
        if o:
            while i + 1 < len(luoi) and o[0] < len(luoi[i + 1]) and luoi[i + 1][o[0]] == r[o[0]]:
                i += 1
            return i
    return 0


def tieu_de_cot(luoi, dong):
    """Tên từng cột, ghép cả dòng tiêu đề phía trên (vd 'Nhóm / 1')."""
    if not luoi:
        return []
    kq = []
    for c in range(max(len(r) for r in luoi)):
        phan = [chuan(luoi[r][c]) for r in (dong - 1, dong) if 0 <= r < len(luoi) and c < len(luoi[r])]
        kq.append(" / ".join(dict.fromkeys(p for p in phan if p)))
    return kq


def doan_cot(tieu_de):
    kq = {}
    for k, _, tu in COT:
        c = next((i for i, t in enumerate(tieu_de) if any(x in khoa(t) for x in tu)), None)
        if c is not None:
            kq[k] = c
    if "dv" not in kq:                      # cột 'Công ty'; chỉ xét dòng tiêu đề cuối vì phía trên có thể là tên công ty
        c = next((i for i, t in enumerate(tieu_de) if re.fullmatch(
            r"(ten )?(cong ty|cty|doanh nghiep)", khoa(t).split(" / ")[-1].strip(" *"))), None)
        if c is not None:
            kq["dv"] = c
    return kq


def _dong_du_lieu(luoi, dong, cot):
    """(số dòng Excel, hàm lấy ô theo khóa, cả dòng) cho các dòng có họ tên."""
    for r in range(dong + 1, len(luoi)):
        hang = luoi[r]

        def v(k, hang=hang):
            c = cot.get(k)
            return hang[c] if c is not None and c < len(hang) else None
        dau = khoa(" ".join(chuan(x) for x in hang[:3]))
        if "don vi huan luyen" in dau or "dai dien" in dau or "ky ten" in dau:
            break
        ten = chuan(v("ten"))
        if ten and not khoa(ten).startswith("vd:"):
            yield r + 1, v, hang


def cac_gia_tri(luoi, dong, cot, c_nhom):
    """Các giá trị khác nhau trong cột chia nhóm."""
    ds = (chuan(h[c_nhom]) for _, _, h in _dong_du_lieu(luoi, dong, cot) if c_nhom < len(h))
    return list(dict.fromkeys(x for x in ds if x))


def _co_danh_dau(v):
    return khoa(v) not in ("", "0", "-", "khong", "k")


def so_nguoi(luoi, dong, cot):
    return sum(1 for _ in _dong_du_lieu(luoi, dong, cot)) if "ten" in cot else 0


def doan_cau_hinh(ten, luoi):
    """Cách chia đoán được của một sheet. Không rõ nhóm thì để BO_QUA cho người dùng chọn."""
    dong = doan_dong_tieu_de(luoi)
    td = tieu_de_cot(luoi, dong)
    ch = {"kieu": "sheet", "dong": dong, "cot": doan_cot(td), "nhom": goi_y(ten), "cot_nhom": None,
          "gia_tri": {}, "danh_dau": {}}
    if not so_nguoi(luoi, dong, ch["cot"]):
        ch["kieu"] = "bo"
        return ch
    if ch["nhom"] != BO_QUA:
        return ch
    danh_dau = {c: goi_y(t) for c, t in enumerate(td) if c != ch["cot"]["ten"] and goi_y(t) != BO_QUA}
    if len(danh_dau) > 1:
        ch.update(kieu="matran", danh_dau=danh_dau)
        ch["cot"] = {k: c for k, c in ch["cot"].items() if c not in danh_dau}
        return ch
    tot = 0
    for c in range(len(td)):
        if c == ch["cot"]["ten"]:
            continue
        gt = cac_gia_tri(luoi, dong, ch["cot"], c)
        nhan = {g: goi_y(g) for g in gt}
        ro = sum(n != BO_QUA for n in nhan.values())
        if ro > tot and ro * 2 >= len(gt):
            tot = ro
            ch.update(kieu="cot", cot_nhom=c, gia_tri=nhan)
    return ch


def tu_doc_duoc(luoi):
    """Danh sách một sheet có sẵn cột Nội dung huấn luyện: bộ đọc cũ lấy được cả ngày học, giảng viên."""
    co = [l for l in luoi.values() if so_nguoi(l, d := doan_dong_tieu_de(l), doan_cot(tieu_de_cot(l, d)))]
    dau = [khoa(x) for x in co[0][0]] if len(co) == 1 else []
    return "ho va ten" in dau and "noi dung huan luyen" in dau


def _loai(v, ten, mac_dinh):
    """Lần đầu / Định kỳ: theo ô đánh dấu của từng người, rồi theo chữ ghi ở nhóm, rồi mặc định."""
    ld, dk = _co_danh_dau(v("ld")), _co_danh_dau(v("dk"))
    if ld != dk:
        return "Định kỳ" if dk else "Lần đầu"
    return "Định kỳ" if "dinh ky" in khoa(ten) else mac_dinh


def _khong_dat(nd, v):
    diem = {"62": (("lt", "th"), 80), "25": (("lt",), 50)}.get(nd)
    return bool(diem) and any((d := _so(v(k))) is not None and d < diem[1] for k in diem[0])


def lap_bo(luoi, cau_hinh, loai="Lần đầu", duong_dan="", moi_sheet=False):
    """cau_hinh: {sheet: {"kieu": cách chia, "dong": dòng tiêu đề, "cot": {khóa: cột},
                          "nhom": nhãn                                  (kiểu 'sheet'),
                          "cot_nhom": cột, "gia_tri": {giá trị: nhãn}   (kiểu 'cot'),
                          "danh_dau": {cột: nhãn}                       (kiểu 'matran')}}
    moi_sheet: mỗi sheet là một công ty, sheet không ghi tên công ty thì lấy tên sheet.
    Trả (BoDuLieu, [dòng bị bỏ qua: (sheet, số dòng, họ tên, lý do)]). Việc cần xem lại nằm ở bo.loi."""
    bo, bo_qua, lop, dem, dau_sheet = BoDuLieu(), [], {}, {}, []
    for sheet, ch in cau_hinh.items():
        cot, kieu = ch["cot"], ch["kieu"]
        if kieu == "bo":
            if "ten" not in cot:                    # sheet thông tin chung có thể ghi tên công ty
                _ghi_cong_ty(bo, _dau_trang(luoi[sheet][:30]), sheet)
                dau_sheet.append(luoi[sheet][:30])
            continue
        if "ten" not in cot:
            raise ValueError(f"Sheet '{sheet}': chưa chọn cột Họ và tên.")
        if (kieu == "sheet" and ch["nhom"] == BO_QUA) or (kieu == "cot" and ch["cot_nhom"] is None) or \
                (kieu != "sheet" and all(n == BO_QUA for n in ch["gia_tri" if kieu == "cot" else "danh_dau"].values())):
            raise ValueError(f"Sheet '{sheet}' có học viên nhưng chưa chọn nhóm. Chọn nhóm, hoặc đổi Cách chia "
                             "thành Không lấy sheet này.")
        _ghi_cong_ty(bo, _dau_trang(luoi[sheet][:ch["dong"]]), sheet)
        dau_sheet.append(luoi[sheet][:ch["dong"]])
        td = tieu_de_cot(luoi[sheet], ch["dong"])
        c_ct, dt_sheet = cot_cong_ty(td), _dau_trang(luoi[sheet][:ch["dong"]])
        ct_sheet = cong_ty_sheet(dt_sheet, luoi[sheet][:ch["dong"]])
        if moi_sheet:
            ct_sheet = ct_sheet or trong_cau(sheet) or chuan(sheet)
        if ct_sheet and dt_sheet.get("dia_chi"):
            bo.dia_chi_ct.setdefault(gon(ct_sheet), dt_sheet["dia_chi"])
        for r, v, hang in _dong_du_lieu(luoi[sheet], ch["dong"], cot):
            o = lambda c: hang[c] if c < len(hang) else None
            ten = chuan(v("ten"))
            if "khong dat" in khoa(v("kq")):
                bo_qua.append((sheet, r, ten, "Không đạt"))
                continue
            if _co_danh_dau(v("ld")) and _co_danh_dau(v("dk")):
                bo.bao("canhbao", f"{ten}: đánh dấu cả Lần đầu và Định kỳ, tính là {loai}.", sheet, r)
            if kieu == "sheet":
                chon = [(ch["nhom"], sheet)]
            elif kieu == "cot":
                g = chuan(o(ch["cot_nhom"]))
                chon = [(ch["gia_tri"].get(g, BO_QUA), g)]
            else:
                chon = [(n, td[c]) for c, n in ch["danh_dau"].items() if _co_danh_dau(o(c))]
            chon = [(n, chu) for n, chu in chon if n != BO_QUA]
            if not chon:
                bo_qua.append((sheet, r, ten, "chưa có nhóm"))
                continue
            cac_lop = []
            for nhan, chu in chon:
                nd, so, noi, dt = tra_nhom(nhan)
                if noi is None:
                    noi = chuan(v("nd"))
                    if not noi:
                        bo_qua.append((sheet, r, ten, "nhóm 3 chưa có nội dung"))
                        continue
                if _khong_dat(nd, v):
                    bo_qua.append((sheet, r, ten, "điểm không đạt"))
                    continue
                lh = _loai(v, chu, loai)
                k = (nd, so, khoa(noi), dt, lh)
                if k not in lop:
                    goc = {"44": f"N{so}", "25": f"HC{so}", "62": "DIEN", "SCC": "SCC"}[nd]
                    dem[goc] = dem.get(goc, 0) + 1
                    lop[k] = LopHoc(f"{goc}-{dem[goc]:02d}", nd, so, noi, loai=lh, doi_tuong_scc=dt, dong=r)
                cac_lop.append(lop[k])
            if not cac_lop:
                continue
            bao_ngay_sinh_la(bo, ten, v("ns"), sheet, r)
            _them(bo, HocVien(0, chu_ho_ten(ten), doc_ngay_sinh(v("ns")), chuan(v("gt")), doc_cccd(v("cccd")),
                              chuan(v("qt")) or "Việt Nam", chuan(v("cv")), chuan(v("dv")), chuan(v("msnv")),
                              bac_dien=chuan(v("bac")), dong=r,
                              cty=cua_nguoi(o(c_ct) if c_ct is not None else "", v("dv"), ct_sheet)),
                  [l.ma for l in cac_lop], sheet)
    doan(bo, dau_sheet, duong_dan)
    bo.lop = [l for l in lop.values() if any(l.ma in h.lop for h in bo.hoc_vien)]
    return bo, bo_qua


def _them(bo, moi, ma, sheet=""):
    """Người có ở nhiều sheet được gộp thành một học viên nhiều lớp; ô trống lấy bù từ sheet kia.
    Cùng tên trong cùng lớp mà không có ngày sinh, CCCD, MSNV thì coi là hai người."""
    for h in bo.hoc_vien:
        if khoa(h.ho_ten) != khoa(moi.ho_ten):
            continue
        if any(a and b and a != b for a, b in ((h.cccd, moi.cccd), (h.msnv, moi.msnv), (h.ngay_sinh, moi.ngay_sinh))):
            continue
        if h.cty and moi.cty and gon(h.cty) != gon(moi.cty):     # hai công ty: mỗi bên một hồ sơ
            continue
        chac = any(a and a == b for a, b in ((h.cccd, moi.cccd), (h.msnv, moi.msnv), (h.ngay_sinh, moi.ngay_sinh)))
        if not chac:
            if set(ma) & set(h.lop) or h.ngay_sinh or moi.ngay_sinh:
                continue
            bo.bao("canhbao", f"{h.ho_ten}: gộp vì trùng tên, không có ngày sinh hay CCCD để chắc chắn.", sheet, moi.dong)
        h.lop += [m for m in ma if m not in h.lop]
        for k in ("ngay_sinh", "gioi_tinh", "cccd", "chuc_vu", "don_vi", "msnv", "bac_dien"):
            if not getattr(h, k):
                setattr(h, k, getattr(moi, k))
        return
    moi.stt, moi.lop = len(bo.hoc_vien) + 1, list(ma)
    bo.hoc_vien.append(moi)


# ---------- nhớ cách chia theo mẫu file ----------
def _dau_van(ten, luoi, dong):
    """Dấu nhận mẫu: tên sheet và hàng tiêu đề (đã băm, không lưu chữ)."""
    return hashlib.sha1(json.dumps([khoa(ten), dong, [khoa(t) for t in tieu_de_cot(luoi, dong)]]).encode()).hexdigest()


def _doc_nho(tep):
    try:
        with open(tep, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def nho_cau_hinh(tep, luoi, cau_hinh):
    nho = _doc_nho(tep)
    for ten, ch in cau_hinh.items():
        goc = doan_dong_tieu_de(luoi[ten])
        nho[_dau_van(ten, luoi[ten], goc)] = dict(
            ch, gia_tri={g: n for g, n in ch["gia_tri"].items() if n != BO_QUA})     # không lưu giá trị chưa gắn nhóm
    with open(tep, "w", encoding="utf-8") as f:
        json.dump(nho, f, ensure_ascii=False)


def lay_cau_hinh(tep, luoi):
    """{sheet: cấu hình}: cách chia đã nhớ nếu cùng mẫu, không thì đoán."""
    nho, kq = _doc_nho(tep), {}
    for ten, l in luoi.items():
        ch = nho.get(_dau_van(ten, l, doan_dong_tieu_de(l)))
        if ch:
            ch["danh_dau"] = {int(c): n for c, n in ch["danh_dau"].items()}
            if ch["kieu"] == "cot":                 # giá trị mới chưa gặp thì đoán, không rõ để trống
                ch["gia_tri"] = {g: ch["gia_tri"].get(g, goi_y(g))
                                 for g in cac_gia_tri(l, ch["dong"], ch["cot"], ch["cot_nhom"])}
        moi = doan_cau_hinh(ten, l)
        if ch and ch["kieu"] == "bo" and moi["kieu"] != "bo":
            ch = None                               # lần trước không lấy, lần này có người: hỏi lại
        kq[ten] = ch or moi
    return kq
