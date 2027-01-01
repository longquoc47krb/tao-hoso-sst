"""File quyết định của 4 loại hồ sơ (mục 4.3, 4.6-4.8), dựng từ file mẫu."""
import os
import re
from .co_ban import chuan, khoa, chu_ngay_sinh, ct_ngay_sinh
from .cap_so import so_quyet_dinh
from .danh_sach_goc import tra_danh_sach
from .ghi_du_lieu import (thu_muc_nghi_dinh, file_theo_doi, trang_theo_doi, TRANG_TINH, TRANG_THE, ngay_dai, ngay_ngan, ngay_nhom3)
from .vua_chu import chu_bi_che
from .xlsx_va import So, chu_cot, q, so_cot

THANG = {"44": "HO SO HL THEO DOI THANG {t}", "25": "SO THEO DOI THANG {t}",
         "62": "HO SO DIEN THANG {t}", "SCC": "SO THEO DOI SCC THANG {t}"}
TEN_FILE = {"44": "QĐ-{so}- {t} {cty}", "25": "QD {so}- {t} ND25 - {cty}",
            "62": "QĐ-{so}- {t} NĐ62 {cty}", "SCC": "QĐ {so}-{t}-SCC {cty}"}
MAU = {"44": r"qd-00- \d\d mau\.xlsx", "25": r"qd 00- 00 nd25 - mau\.xlsx",
       "62": r"qd-00 - 00 nd62 mau\.xlsx", "SCC": r"qd 00-\d\d-scc mau\.xlsx"}
TEN_MAU = {"44": "QĐ-00- 00 MẪU.xlsx", "25": "QD 00- 00 ND25 - MAU.xlsx", "62": "QĐ-00 - 00 NĐ62 MẪU.xlsx",
           "SCC": "QĐ 00-01-SCC MAU.xlsx"}
NHOM_TEN = {1: "Nhóm 1 : Người làm công tác quản lý", 2: "Nhóm 2 : Người làm công tác an toàn",
            5: "Nhóm 5 : Người làm công tác y tế", 6: "Nhóm 6 : Mạng lưới an toàn vệ sinh viên"}
TRUONG = {"ten": "họ tên", "ns": "năm sinh", "cv": "công việc", "dv": "nơi làm việc"}
SHEET_GOP = "So theo doi Cap The (Nhieu ND)"        # nhóm 3: nhiều nội dung chung một sổ


def _sach(s):
    return re.sub(r'[\\/:*?"<>|]', " ", s).strip()


def _tim_file(thu_muc, mau):
    if not os.path.isdir(thu_muc):
        return []
    return [os.path.join(thu_muc, f) for f in sorted(os.listdir(thu_muc)) if re.fullmatch(mau, khoa(f))]


def file_mau(goc, nd, thang):
    """File mẫu quyết định: ở thư mục gốc của loại hồ sơ (từ 2027); không có thì ở thư mục tháng như năm 2026."""
    d = thu_muc_nghi_dinh(goc, nd)
    thu = [os.path.join(d, THANG[nd].format(t=f"{t:02d}")) for t in [thang] + list(range(12, 0, -1))]
    for x in [d] + thu:
        co = _tim_file(x, MAU[nd])
        if co:
            return co[0]
    raise FileNotFoundError(f"Không thấy file mẫu quyết định trong {d}. Cần file tên dạng {TEN_MAU[nd]}.")


def duong_dan_qd(goc, bo, nd, thu_muc=None):
    """thu_muc: nơi người dùng chọn; để trống là thư mục tháng."""
    stt, ngay = bo.so_qd[nd]
    d = thu_muc or os.path.join(thu_muc_nghi_dinh(goc, nd), THANG[nd].format(t=f"{ngay.month:02d}"))
    ten = TEN_FILE[nd].format(so=f"{stt:02d}", t=f"{ngay.month:02d}", cty=_sach(bo.cong_ty)) + ".xlsx"
    return os.path.join(d, ten)


def canh_bao_trung_so(goc, bo, nd, bo_qua=None):
    """Số quyết định đã dùng trong tháng."""
    stt, ngay = bo.so_qd[nd]
    d = os.path.dirname(duong_dan_qd(goc, bo, nd))
    if not os.path.isdir(d):
        return []
    co = [f for f in os.listdir(d)
          if (m := re.match(r"qd[- ]+(\d+)", khoa(f))) and int(m[1]) == stt and "mau" not in khoa(f) and f != bo_qua]
    return [f"Số quyết định {stt:02d} đã dùng trong tháng {ngay.month:02d}: {', '.join(co)}"] if co else []


# ---------- tiện ích dựng ----------
def _lay(so, dau):
    """Tên sheet bắt đầu bằng `dau`, bỏ qua khoảng trắng thừa."""
    return next((n for n in so.sheets if khoa(n).replace(" (", "(").startswith(dau.rstrip().replace(" (", "("))
                 and not (dau == "trang bia " and "(" in n)), None)


def _xoa(so, ten):
    if ten in so.sheets:
        so.xoa_sheet(ten)


def _tra(k, o, rong, cot, dung_sai="FALSE"):
    return f"VLOOKUP({o},'[{k}]{rong[0]}'!$A:${rong[1]},{cot},{dung_sai})"


def _ct_sinh(k, o, rong, cot):
    return ct_ngay_sinh(_tra(k, o, rong, cot))


def _rel(tu_file, den_file):
    """Đường dẫn liên kết: tương đối; hai ổ đĩa khác nhau thì dùng đường dẫn đầy đủ."""
    a, b = os.path.abspath(tu_file), os.path.abspath(den_file)
    if os.path.splitdrive(a)[0].lower() != os.path.splitdrive(b)[0].lower():
        return b.replace(os.sep, "/")
    return os.path.relpath(b, os.path.dirname(a)).replace(os.sep, "/")


def _ngay_chu(d):
    return f"ngày {d:%d} tháng {d:%m} năm {d:%Y}"


def _so_va_ngay(sh, bo, nd):
    stt, ngay = bo.so_qd[nd]
    sh.thay(2, "A", r"Số:\s*(\S+)", so_quyet_dinh(stt, ngay))
    sh.thay(2, "B", r"ngày\s+\d+\s+tháng\s+\d+\s+năm\s+\d{4}", _ngay_chu(ngay))


def _bia(so, ten_o, nam):
    """Ghi lại các ô công ty / GCT / năm trên hai trang bìa. ten_o: {(đầu tên sheet, ô): (giá trị, công thức)}."""
    for (dau, o), (v, ct) in ten_o.items():
        sh = so.sheet(_lay(so, dau))
        cot, r = o[0], int(o[1:])
        sh.ghi(r, cot, v, sh.kieu(r, cot), ct)
    for ten in so.sheets:
        if khoa(ten).startswith("trang bia"):
            sh = so.sheet(ten)
            for r in list(sh.hang):
                if re.fullmatch(r"Năm \d{4}", chuan(sh.gia_tri(r, "A"))):
                    sh.thay(r, "A", r"\d{4}", str(nam))


def _danh_sach(sh, dau_tu, chan_tu, hang):
    """Dựng phần học viên: hang = [(dòng mẫu, giá trị)]. dau_tu: dòng dữ liệu đầu."""
    chan = sh.tim_dong(*chan_tu, tu_dong=dau_tu)
    if not chan:
        raise ValueError("File mẫu không có phần chữ ký như mong đợi.")
    while chan - 1 > dau_tu and sh.la_hang_dem(chan - 1):       # mẫu có hàng đệm trên phần ký tên thì giữ
        chan -= 1
    sh.so.co_danh_sach.add(sh.phan)
    dong = sh.dung_lai(dau_tu, chan, [(mau, {c: v for c, v in gia.items() if c != "MSNV"}) for mau, gia in hang])
    sh.so.msnv[sh.phan] = {r: gia["MSNV"] for r, (_, gia) in zip(dong, hang) if gia.get("MSNV")}
    return dong


def _cot_msnv(so, ten, phan):
    """Chèn cột MSNV trước cột Họ và tên. Cột số để tra VLOOKUP nằm bên trái nên công thức không đổi."""
    sh, dong = so.sheet(ten), so.msnv.get(phan)
    if not dong:                            # cả sổ không ai có MSNV
        return
    cuoi = so.dong_ds[phan][0]              # tiêu đề có thể hai hàng (NĐ25)
    dau, cot = next((r, c) for r in range(cuoi, max(cuoi - 3, 0), -1) if r in sh.hang for c in sh._o(r)
                    if khoa(sh.gia_tri(r, c)).startswith("ho va ten"))
    sh.chen_cot(cot, 11)
    ben = chu_cot(so_cot(cot) + 1)
    for m in list(sh.goc.iter(q("mergeCell"))):     # tiêu đề Họ tên gộp hai hàng thì MSNV cũng gộp
        if re.fullmatch(rf"{ben}{dau}:{ben}\d+", m.get("ref")):
            moi = m.makeelement(q("mergeCell"), ref=m.get("ref").replace(ben, cot))
            m.addnext(moi)
            m.getparent().set("count", str(len(m.getparent())))
    sh.ghi(dau, cot, "MSNV", sh.kieu(dau, cot))
    giua = {}
    for r, v in dong.items():
        k = sh.kieu(r, cot)
        if k not in giua:
            giua[k] = so.kieu_moi(k)
            xf = so.cay("xl/styles.xml").find(q("cellXfs"))[int(giua[k])]
            al = xf.find(q("alignment"))
            if al is None:
                al = xf.makeelement(q("alignment"))
                xf.insert(0, al)
            al.set("horizontal", "center")
            al.attrib.pop("indent", None)
            xf.set("applyAlignment", "1")
        sh.ghi(r, cot, str(v), giua[k])
    sh.vua_trang_ngang()                    # thêm cột thì bảng rộng ra: in vừa một trang ngang


def _can(sh, dong, cot, tu, ten):
    if tu not in khoa(sh.gia_tri(dong, cot)):
        raise ValueError(f"Mẫu quyết định: sheet '{ten}' ô {cot}{dong} không phải '{tu}'. App chưa ghi gì.")


def _ngay_nhom(muc):
    return tuple(sorted(set(muc.ngay)))


def _gv(muc):
    return ", ".join(dict.fromkeys(g for m in muc for g in m.lop.giang_vien))


def _nhan(so, goc_ten, n):
    """n sheet giống sheet goc_ten."""
    ten = [goc_ten]
    for i in range(2, n + 1):
        moi = f"{goc_ten.strip()[:27]} ({i})"
        so.nhan_sheet(goc_ten, moi)
        ten.append(moi)
    return ten


def _so_thu_tu(cac_lop):
    """{mã lớp tách: (nhóm, thứ tự trong nhóm)}, để đặt tên sheet 'Nhóm 4-1', 'Nhóm 4-2'..."""
    dem, kq = {}, {}
    for l in sorted((l for l in cac_lop if l.tach), key=lambda l: (l.nhom, len(l.ma), l.ma)):
        dem[l.nhom] = dem.get(l.nhom, 0) + 1
        kq[l.ma] = (l.nhom, dem[l.nhom])
    return kq


def _theo_lop(so, ten, ds, lop=lambda m: m.lop, so_nhom=None):
    """Mỗi lớp tách một sheet riêng, chép từ sheet `ten` (tên có mã lớp); các lớp còn lại chung sheet `ten`.
    Gọi trước khi ghi vào sheet. Trả [(tên sheet, phần của ds)]."""
    nhom = {}
    for m in ds:
        nhom.setdefault(lop(m).ma if lop(m).tach else "", []).append(m)
    goc = re.sub(r"\s*\(\d+\)", "", ten).strip()
    cac = {ma: f"{goc[:30 - len(ma)].rstrip()} {ma}" if ma else ten for ma in nhom}
    if so_nhom:                             # NĐ44: tên theo nhóm và thứ tự lớp tách
        cac.update({ma: "Nhóm {}-{}".format(*so_nhom[ma]) for ma in nhom if ma})
        nhom = {ma: nhom[ma] for ma in sorted(nhom, key=lambda ma: so_nhom.get(ma, (0, 0)))}
    for ma in reversed(list(nhom)):         # sheet mới chèn ngay sau sheet nguồn
        if ma:
            so.nhan_sheet(ten, cac[ma])
    if "" not in nhom:
        so.xoa_sheet(ten)
    return [(cac[ma], phan) for ma, phan in nhom.items()]


def ten_sheet_the(noi_dung, da_co):
    """'KTAT làm việc trên cao' -> 'N3 - Làm việc trên cao'. Tên sheet tối đa 31 ký tự, không trùng."""
    chu = chuan(re.sub(r"[\[\]:*?/\\]", " ", noi_dung))
    chu = re.sub(r"^ktat\s+", "", chu, flags=re.I)
    goc = f"N3 - {chu[:1].upper()}{chu[1:]}"
    co, i = {khoa(x) for x in da_co}, 1
    while True:
        duoi = f" ({i})" if i > 1 else ""
        dai = 31 - len(duoi)
        ten = goc if len(goc) <= dai else goc[:dai + 1].rsplit(" ", 1)[0][:dai]     # cắt ở ranh giới từ
        ten = ten.rstrip(" ,.-'") + duoi
        if khoa(ten) not in co:
            return ten
        i += 1


def _tra_nhom4(sh, dong, ds, cfg, lien_ket):
    """Đổi các ô đã ghi thành VLOOKUP về file danh sách gốc. Khóa là STT của danh sách đó, nằm ở cột ẩn sau cột STT."""
    nguon, bao = cfg.get("nguon_ds"), cfg.get("bao")
    if bao is None:
        bao = []
    if not nguon:
        bao.append("Nhóm 4: không tìm thấy file danh sách gốc cạnh file nhập nên sổ ghi thẳng dữ liệu, không có VLOOKUP.")
        return
    tra = tra_danh_sach(nguon, ds)
    thieu = [h.ho_ten for h, x in zip(ds, tra) if not x]
    khac = [f"{h.ho_ten} ({', '.join(TRUONG[t] for t in x[3])})" for h, x in zip(ds, tra) if x and x[3]]
    liet_ke = lambda t: ", ".join(t[:6]) + (f" và {len(t) - 6} người khác" if len(t) > 6 else "")
    if thieu:
        bao.append(f"Nhóm 4: {len(thieu)} người không tra được trong {os.path.basename(nguon)} (không thấy tên, hoặc cột STT "
                   f"trống, trùng số), ghi thẳng dữ liệu: {liet_ke(thieu)}.")
    if khac:
        bao.append(f"Nhóm 4: dữ liệu khác file danh sách gốc nên ghi thẳng, không VLOOKUP: {liet_ke(khac)}.")
    if len(thieu) == len(ds):
        return
    sh.chen_cot("B", 5)
    for r, h, x in zip(dong, ds, tra):
        if not x:
            continue
        sheet, so, ct, _ = x
        k = lien_ket(nguon, sheet)
        sh.ghi(r, "B", so, sh.kieu(r, "A"))
        for truong, cot in (("ten", "C"), ("ns", "D"), ("cv", "E"), ("dv", "F")):
            if truong in ct:
                sh.ghi(r, cot, sh.gia_tri(r, cot), sh.kieu(r, cot), ct[truong](f"B{r}", k))
    sh.an_cot("B")


def _sheet_gop(so):
    """Sheet mẫu sổ thẻ nhiều nội dung: nhận theo cột 'Đối tượng huấn luyện', không theo tên sheet."""
    return next((n for n in so.sheets if khoa(n).startswith("so theo doi cap the")
                 and khoa(so.sheet(n).gia_tri(7, "G")).startswith("doi tuong huan luyen")), None)


# ---------- NĐ 44 ----------
def _qd44(so, goc, bo, muc, dich, cfg):
    stt, ngay = bo.so_qd["44"]
    nam = ngay.year
    lk, so_lk = [], {}

    def lien_ket(p, trang):
        if p not in so_lk:
            lk.append((_rel(dich, p), []))
            so_lk[p] = len(lk)
        if trang not in lk[so_lk[p] - 1][1]:
            lk[so_lk[p] - 1][1].append(trang)
        return so_lk[p]

    mau_gop = _sheet_gop(so)
    for ten in [n for n in so.sheets if khoa(n).startswith("so theo doi cap the (") and n != mau_gop]:
        so.xoa_sheet(ten)

    sh = so.sheet("Quyết Định")
    _so_va_ngay(sh, bo, "44")
    sh.thay(7, "A", r"học viên của (CÔNG.*?) đã hoàn thành", bo.cong_ty)
    sh.ghi(3, "A", f"(Số GCT: {bo.gct or '_______ '})", sh.kieu(3, "A"),
           "\"(Số GCT: \"&IF(ISBLANK('GHI CHÚ'!B3),\"_______ \",'GHI CHÚ'!B3)&\")\"")

    so_nhom = _so_thu_tu(l for l in bo.lop if l.nghi_dinh == "44")

    # sổ cấp chứng nhận (nhóm 1, 2, 5, 6)
    cn = [m for m in muc if m.loai == "cn44"]
    ten = _lay(so, "so theo doi cap chung nhan")
    if not cn:
        _xoa(so, ten)
    else:
        for ten_sheet, phan in _theo_lop(so, ten, cn, so_nhom=so_nhom):
            sh = so.sheet(ten_sheet)
            _can(sh, 7, "D", "ho va ten", ten_sheet)
            mau_nhom, mau_dong = sh.mau_hang(8), sh.mau_hang(9)
            hang = []
            for nhom in (1, 2, 5, 6):
                ds = sorted((m for m in phan if m.lop.nhom == nhom), key=lambda m: m.so)
                if not ds:
                    continue
                p = file_theo_doi(goc, "44", nhom, cfg.get("chon_so"))
                trang = trang_theo_doi(p, nhom)
                k = (lien_ket(p, trang), trang)
                hang.append((mau_nhom, {"B": (NHOM_TEN[nhom], None)}))
                for i, m in enumerate(ds, 1):
                    hang.append((mau_dong, {"B": (i, None), "C": (m.so, None),
                                            "MSNV": m.hv.msnv, "D": (m.hv.ho_ten, k), "E": (chu_ngay_sinh(m.hv.ngay_sinh), k),
                                            "F": (m.hv.chuc_vu, k), "G": (m.hv.don_vi, k),
                                            "H": (ngay_ngan(m.ngay), k), "I": ("Đạt", None),
                                            "J": (m.so_ghi, ("so", nhom))}))
            so_dong = _cong_thuc_hang(hang, {"D": 2, "F": 5, "G": 7, "H": 12}, "M", "E", 4, "C")
            _danh_sach(sh, 8, ("thu truong",), so_dong(8))
            sh.an_cot("C")
            sh.ghi(3, "A", f"1. Đơn vị tổ chức huấn luyện : {bo.cong_ty}", sh.kieu(3, "A"))
            sh.ghi(5, "A", f"3. Giảng viên huấn luyện : {_gv(phan)}", sh.kieu(5, "A"))
            sh.thay(1, "B", r"NĂM\s+(\d{4})", str(nam))

    # mỗi nội dung nhóm 3 một sổ thẻ, hoặc gộp chung một sổ; lớp tách luôn có sổ riêng
    the = [m for m in muc if m.loai == "the44"]
    chung = [m for m in the if not m.lop.tach] if cfg.get("gop_nhom3") else []
    if len({m.lop.noi_dung for m in chung}) < 2:
        chung = []
    if chung and not mau_gop:
        raise ValueError(f"File mẫu quyết định không có sheet '{SHEET_GOP}' (sổ cấp thẻ có cột Đối tượng "
                         "huấn luyện ở ô G7). Thêm sheet này vào file mẫu, hoặc bỏ đánh dấu gộp nội dung nhóm 3. App chưa ghi gì.")
    if the:
        p = bo.file_the["44"]
        k = lien_ket(p, TRANG_THE)
        rong = (TRANG_THE, "P")
    if chung:
        sh = so.sheet(mau_gop)
        _can(sh, 7, "D", "ho va ten", mau_gop)
        mau = sh.mau_hang(8)
        ds = sorted(chung, key=lambda m: m.so)
        hang = []
        for i, m in enumerate(ds, 1):
            o = f"C{7 + i}"
            hang.append((mau, {
                "B": (i, None), "C": (m.so, None),
                "MSNV": m.hv.msnv, "D": (m.hv.ho_ten, _tra(k, o, rong, 2)), "E": (chu_ngay_sinh(m.hv.ngay_sinh), _ct_sinh(k, o, rong, 3)),
                "F": (m.hv.chuc_vu, _tra(k, o, rong, 4)), "G": (f"Nhóm 3 - {m.lop.noi_dung}", _tra(k, o, rong, 5)),
                "H": (f"{m.ky:%d/%m/%Y}", _tra(k, o, rong, 11)), "I": (m.so_ghi, f'{o}&"/{m.ky.year}/TATLĐ"'),
                "J": (ngay_nhom3(m.ngay), _tra(k, o, rong, 10))}))
        _danh_sach(sh, 8, ("thu truong",), hang)
        sh.an_cot("C")
        sh.ghi(3, "A", f"1. Đơn vị tổ chức huấn luyện : {bo.cong_ty}", sh.kieu(3, "A"))
        sh.ghi(5, "A", f"3. Giảng viên huấn luyện :  {_gv(ds)}", sh.kieu(5, "A"))
        sh.thay(1, "A", r"NĂM\s+(\d{4})", str(nam))
        if mau_gop != SHEET_GOP:
            so.doi_ten(mau_gop, SHEET_GOP)
    elif mau_gop:
        so.xoa_sheet(mau_gop)
    the = [m for m in the if m.lop.tach or not chung]
    ten = next((n for n in so.sheets if khoa(n).startswith("so theo doi cap the") and n != SHEET_GOP), None)
    if not the:
        _xoa(so, ten)
    else:
        noi_dung = list(dict.fromkeys(m.lop.noi_dung for m in the))
        cac_ten = _nhan(so, ten, len(noi_dung))
        cac = [(t, nd, phan) for ten_nd, nd in zip(cac_ten, noi_dung)
               for t, phan in _theo_lop(so, ten_nd, [m for m in the if m.lop.noi_dung == nd],
                                          so_nhom=so_nhom)]
        for ten_sheet, nd, phan in cac:
            sh = so.sheet(ten_sheet)
            _can(sh, 8, "D", "ho va ten", ten_sheet)
            mau = sh.mau_hang(9)
            ds = sorted(phan, key=lambda m: m.so)
            hang = []
            for i, m in enumerate(ds, 1):
                r = 8 + i
                o = f"C{r}"
                hang.append((mau, {
                    "B": (i, None), "C": (m.so, None),
                    "MSNV": m.hv.msnv, "D": (m.hv.ho_ten, _tra(k, o, rong, 2)), "E": (chu_ngay_sinh(m.hv.ngay_sinh), _ct_sinh(k, o, rong, 3)),
                    "F": (m.hv.chuc_vu, _tra(k, o, rong, 4)), "G": (f"{m.ky:%d/%m/%Y}", _tra(k, o, rong, 11)),
                    "H": (m.so_ghi, f'{o}&"/{m.ky.year}/TATLĐ"'),
                    "I": (ngay_nhom3(m.ngay), _tra(k, o, rong, 10))}))
            _danh_sach(sh, 9, ("thu truong",), hang)
            sh.an_cot("C")
            sh.ghi(3, "A", f"1. Đơn vị tổ chức huấn luyện : {bo.cong_ty}", sh.kieu(3, "A"))
            sh.ghi(5, "A", f"3. Giảng viên huấn luyện :  {_gv(ds)}", sh.kieu(5, "A"))
            sh.ghi(6, "A", f"4. Đối tượng huấn luyện : Nhóm 3 - {nd}", sh.kieu(6, "A"))
            sh.thay(1, "A", r"NĂM\s+(\d{4})", str(nam))

        for ten_sheet, nd, _ in cac:             # tên sheet theo nội dung; lớp tách thêm số thứ tự
            so.doi_ten(ten_sheet, ten_sheet_the(nd, so.sheets))

    # nhóm 4: tra về file danh sách gốc; ô nào không tra được thì ghi thẳng giá trị
    ds4 = [(h, l) for l in bo.lop if l.nghi_dinh == "44" and l.nhom == 4 for h in bo.hoc_vien if l.ma in h.lop]
    ten = _lay(so, "so theo doi - nhom 4")
    if not ds4:
        _xoa(so, ten)
    else:
        from .ghi_du_lieu import ngay_hoc
        for ten_sheet, phan in _theo_lop(so, ten, ds4, lambda x: x[1], so_nhom):
            sh = so.sheet(ten_sheet)
            _can(sh, 6, "B", "ho va ten", ten_sheet)
            mau = sh.mau_hang(8)
            hang = []
            for i, (h, l) in enumerate(phan, 1):
                hang.append((mau, {"MSNV": h.msnv, **{c: (v, None) for c, v in zip("ABCDEFG", (
                    i, h.ho_ten, chu_ngay_sinh(h.ngay_sinh), h.chuc_vu, h.don_vi, ngay_ngan(ngay_hoc(bo, h, l)), "Đạt"))}}))
            dong = _danh_sach(sh, 7, ("thu truong",), hang)
            _tra_nhom4(sh, dong, [h for h, _ in phan], cfg, lien_ket)
            sh.ghi(2, "A", f"1. Đơn vị tổ chức huấn luyện : {bo.cong_ty}", sh.kieu(2, "A"))
            gv = ", ".join(dict.fromkeys(g for _, l in phan for g in l.giang_vien))
            sh.ghi(4, "A", f"3. Giảng viên huấn luyện : {gv}", sh.kieu(4, "A"))
            sh.thay(1, "A", r"NĂM\s+(\d{4})", str(nam))

    g = so.sheet("GHI CHÚ")
    g.ghi(1, "A", bo.phu_trach, g.kieu(1, "A"))
    g.ghi(1, "B", ngay, g.kieu(1, "B"))
    g.ghi(2, "B", bo.cong_ty, g.kieu(2, "B"))
    g.ghi(3, "B", bo.gct, g.kieu(3, "B"))
    _bia(so, {("trang bia", "A4"): (bo.cong_ty, "'GHI CHÚ'!B2"),
              ("trang bia (2)", "A4"): (f"Số GCT: {bo.gct or '__________'}",
                                        "\"Số GCT: \"&IF('GHI CHÚ'!B3=\"\",\"__________\",'GHI CHÚ'!B3)"),
              ("trang bia (2)", "A5"): (bo.cong_ty, "'trang bia'!A4")}, nam)
    return lk


def _cong_thuc_hang(hang, cot_tra, cuoi, cot_sinh, so_sinh, cot_so):
    """Đổi ký hiệu liên kết trong các dòng sổ chứng nhận thành công thức theo số dòng thật."""
    def lam(dau):
        kq = []
        for i, (mau, gia) in enumerate(hang):
            o = f"{cot_so}{dau + i}"
            moi = {}
            for c, (v, k) in ((c, x) for c, x in gia.items() if c != "MSNV"):
                if k is None:
                    ct = None
                elif k[0] == "so":
                    ct = f'{o}&"/N{k[1]}/{v.rsplit("/", 1)[1]}"'
                elif c == cot_sinh:
                    ct = _ct_sinh(k[0], o, (k[1], cuoi), so_sinh)
                else:
                    ct = _tra(k[0], o, (k[1], cuoi), cot_tra[c])
                moi[c] = (v, ct)
            if "MSNV" in gia:
                moi["MSNV"] = gia["MSNV"]
            kq.append((mau, moi))
        return kq
    return lam


# ---------- NĐ 25 ----------
def _qd25(so, goc, bo, muc, dich, cfg):
    stt, ngay = bo.so_qd["25"]
    for ten in [n for n in so.sheets if "mo lop" in khoa(n)]:
        so.xoa_sheet(ten)
    p = file_theo_doi(goc, "25", chon=cfg.get("chon_so"))
    rong = (TRANG_TINH, "M")
    s1 = so.sheet("Sheet1")
    gv = _gv(muc)
    for r, v in enumerate((bo.cong_ty, bo.dia_chi, gv, bo.gct), 1):
        s1.ghi(r, "B", v, s1.kieu(r, "B"))
    for nhom in (1, 2, 3):
        ten = _lay(so, f"danh sach n{nhom}")
        ds = [m for m in muc if m.lop.nhom == nhom]
        if not ds:
            _xoa(so, ten)
            continue
        for ten_lop, cua_lop in _theo_lop(so, ten, ds):
            cac_ngay = list(dict.fromkeys(_ngay_nhom(m) for m in cua_lop))
            for ten_sheet, ng in zip(_nhan(so, ten_lop, len(cac_ngay)), cac_ngay):
                sh = so.sheet(ten_sheet)
                _can(sh, 10, "C", "ho va ten", ten_sheet)
                mau = sh.mau_hang(12)
                phan = sorted((m for m in cua_lop if _ngay_nhom(m) == ng), key=lambda m: m.so)
                hang = []
                for i, m in enumerate(phan, 1):
                    o = f"B{11 + i}"
                    hang.append((mau, {
                        "A": (i, None), "B": (m.so, None), "MSNV": m.hv.msnv, "C": (m.hv.ho_ten, _tra(1, o, rong, 2)),
                        "D": (chu_ngay_sinh(m.hv.ngay_sinh), _ct_sinh(1, o, rong, 4)), "E": (m.hv.chuc_vu, _tra(1, o, rong, 5)),
                        "F": (m.hv.vi_tri, None), "G": (m.hv.don_vi, None), "H": ("Đạt", None)}))
                _danh_sach(sh, 12, ("don vi huan luyen",), hang)
                sh.an_cot("B")
                sh.ghi(3, "A", f"1. Tên Công ty: {bo.cong_ty}", sh.kieu(3, "A"), '"1. Tên Công ty: "&Sheet1!B1')
                sh.ghi(4, "A", f"2. Địa chỉ:  {bo.dia_chi}", sh.kieu(4, "A"), '"2. Địa chỉ:  "&Sheet1!B2')
                sh.ghi(7, "A", f"4. Giảng viên huấn luyện : {_gv(phan)}", sh.kieu(7, "A"))
                sh.ghi(8, "A", f"5. Thời gian huấn luyện : {ngay_dai(ng)}", sh.kieu(8, "A"),
                       '"5. Thời gian huấn luyện : "&' + _tra(1, "B12", rong, 8))
    q = so.sheet(_lay(so, "quyet dinh"))
    _so_va_ngay(q, bo, "25")
    q.thay(7, "A", r"thuộc (.*?) đã hoàn thành", bo.cong_ty)
    q.ghi(3, "A", f"(Số GCT: {bo.gct})", q.kieu(3, "A"), '"(Số GCT: "&Sheet1!B4&")"')
    _bia(so, {("trang bia ", "A4"): (bo.cong_ty, "Sheet1!B1"),
              ("trang bia(", "A4"): (f"Số GCT: {bo.gct}", '"Số GCT: "&Sheet1!B4'),
              ("trang bia(", "A5"): (bo.cong_ty, f"'{_lay(so, 'trang bia ')}'!A4")}, ngay.year)
    return [(_rel(dich, p), TRANG_TINH)]


# ---------- NĐ 62 ----------
def _qd62(so, goc, bo, muc, dich, cfg):
    stt, ngay = bo.so_qd["62"]
    p = bo.file_the["62"]
    rong = (TRANG_THE, "K")
    ds = sorted(muc, key=lambda m: m.so)
    cac = _theo_lop(so, "So theo doi Cap The", ds)
    for ten_sheet, phan in cac:
        sh = so.sheet(ten_sheet)
        _can(sh, 7, "D", "ho va ten", ten_sheet)
        mau = sh.mau_hang(8)
        hang = []
        for i, m in enumerate(phan, 1):
            o = f"C{7 + i}"
            sinh8 = _tra(1, o, rong, 8)
            hang.append((mau, {
                "B": (i, None), "C": (m.so, None), "MSNV": m.hv.msnv, "D": (m.hv.ho_ten, _tra(1, o, rong, 2)),
                "E": (chu_ngay_sinh(m.hv.ngay_sinh), ct_ngay_sinh(sinh8)),
                "F": (m.hv.chuc_vu, _tra(1, o, rong, 3)), "G": (ngay_ngan(m.ngay), _tra(1, o, rong, 10)),
                "H": (f"{m.ky:%d/%m/%Y}", _tra(1, o, rong, 7)),
                "I": (m.so_ghi, f'{o}&"/{m.ky.year}/HLATMN/TATĐ"'), "J": (None, None),
                "K": (m.hv.bac_dien, _tra(1, o, rong, 5))}))
        for c in mau:           # cột Bậc an toàn (mẫu chưa có): định dạng như cột I
            if c.get("r").startswith("I"):
                kieu_k = c.get("s")
        so_dong = _danh_sach(sh, 8, ("thu truong",), hang)
        sh.an_cot("C")
        for r in so_dong:
            sh.ghi(r, "K", sh.gia_tri(r, "K"), kieu_k, _tra(1, f"C{r}", rong, 5) if sh.gia_tri(r, "K") else None)
        sh.ghi(7, "K", "Bậc an toàn", sh.kieu(7, "J"))
        sh.vua_trang_ngang()
        sh.ghi(3, "A", f"1. Đơn vị tổ chức huấn luyện : {bo.cong_ty}", sh.kieu(3, "A"),
               "\"1. Đơn vị tổ chức huấn luyện : \"&'GHI CHÚ'!B2")
        sh.ghi(5, "A", f"3. Giảng viên huấn luyện :  {_gv(phan)}", sh.kieu(5, "A"))
        sh.thay(1, "A", r"NĂM\s+(\d{4})", str(ngay.year))

    g = so.sheet("GHI CHÚ")
    g.ghi(1, "A", bo.phu_trach, g.kieu(1, "A"))
    g.ghi(1, "B", ngay, g.kieu(1, "B"))
    g.ghi(2, "B", bo.cong_ty, g.kieu(2, "B"))
    g.ghi(3, "B", bo.gct, g.kieu(3, "B"))

    qd = so.sheet("Quyết Định")
    _so_va_ngay(qd, bo, "62")
    ngay_hoc_ = sorted({d for m in ds for d in m.ngay})
    qd.thay(8, "A", r"an toàn điện của (\d+) học viên của", str(len(ds)))
    qd.thay(8, "A", r"\d+ học viên của (.*?) đã hoàn thành", bo.cong_ty)
    qd.thay(8, "A", r"tổ chức:\s*(.*?)\.\s*\n", f"Ngày {ngay_dai(ngay_hoc_)}" if len(ngay_hoc_) == 1
            else f"Từ ngày {ngay_hoc_[0]:%d/%m/%Y} đến {ngay_hoc_[-1]:%d/%m/%Y}")
    qd.ghi(8, "D", len(ds), qd.kieu(8, "D"), "+".join(f"MAX('{t}'!B:B)" for t, _ in cac))
    qd.ghi(3, "A", f"(Số GCT: {bo.gct or '_______ '})", qd.kieu(3, "A"),
           "\"(Số GCT: \"&IF(ISBLANK('GHI CHÚ'!B3),\"_______ \",'GHI CHÚ'!B3)&\")\"")
    _bia(so, {("trang bia ", "A4"): (bo.cong_ty, "'GHI CHÚ'!B2"),
              ("trang bia(", "A3"): (f"Số GCT: {bo.gct or '____________'}",
                                     "\"Số GCT: \"&IF('GHI CHÚ'!B3=\"\",\"____________\",'GHI CHÚ'!B3)"),
              ("trang bia(", "A4"): (bo.cong_ty, "'GHI CHÚ'!B2")}, ngay.year)
    return [(_rel(dich, p), TRANG_THE)]


# ---------- SCC ----------
class CanChonCanCu(Exception):
    """Khóa sơ cấp cứu vắt qua ngày đổi thông tư: người dùng phải chọn."""


def can_cu_scc(ngay_hoc, cfg, chon=None):
    """Chọn thông tư theo ngày học cuối. chon: 'TT19' hoặc 'TT58' khi khóa vắt qua mốc."""
    ds = cfg["can_cu_scc"]

    def cua(d):
        iso = d.isoformat()
        for c in ds:
            if c["tu"] <= iso and (c["den"] is None or iso <= c["den"]):
                return c
        raise ValueError(f"Cấu hình không có căn cứ sơ cấp cứu cho ngày {d:%d/%m/%Y}.")

    dau, cuoi = cua(min(ngay_hoc)), cua(max(ngay_hoc))
    if chon:
        return next(c for c in ds if c["ma"] == chon)
    if dau is not cuoi:
        raise CanChonCanCu(f"Khóa học từ {min(ngay_hoc):%d/%m/%Y} đến {max(ngay_hoc):%d/%m/%Y} vắt qua ngày "
                           f"đổi thông tư. Hãy chọn {dau['ma']} hoặc {cuoi['ma']}.")
    return cuoi


# mỗi khóa (cùng ngày học) được xét riêng; một quyết định chỉ dùng một thông tư
def _can_cu_quyet_dinh(muc, cfg, chon):
    theo_khoa = {can_cu_scc(m.ngay, cfg, chon)["ma"] for m in muc}
    if len(theo_khoa) > 1:
        raise CanChonCanCu("Trong cùng quyết định có khóa theo cả hai thông tư. Hãy chọn một thông tư "
                           "hoặc tách thành hai quyết định.")
    return next(c for c in cfg["can_cu_scc"] if c["ma"] in theo_khoa)



def _qdscc(so, goc, bo, muc, dich, cfg):
    stt, ngay = bo.so_qd["SCC"]
    for ten in [n for n in so.sheets if khoa(n) == "sheet1"]:
        so.xoa_sheet(ten)
    p = file_theo_doi(goc, "SCC", chon=cfg.get("chon_so"))
    rong = (TRANG_TINH, "L")
    ten = _lay(so, "so theo doi - scc")
    for ten_lop, cua_lop in _theo_lop(so, ten, muc):
        nhom = list(dict.fromkeys((m.lop.doi_tuong_scc, _ngay_nhom(m), m.lop.loai) for m in cua_lop))
        for ten_sheet, (dt, ng, loai_khoa) in zip(_nhan(so, ten_lop, len(nhom)), nhom):
            sh = so.sheet(ten_sheet)
            _can(sh, 7, "C", "ho va ten", ten_sheet)
            mau = sh.mau_hang(8)
            ds = sorted((m for m in cua_lop if (m.lop.doi_tuong_scc, _ngay_nhom(m), m.lop.loai) == (dt, ng, loai_khoa)), key=lambda m: m.so)
            hang = []
            for i, m in enumerate(ds, 1):
                o = f"B{7 + i}"
                hang.append((mau, {
                    "A": (i, None), "B": (m.so, None), "MSNV": m.hv.msnv, "C": (m.hv.ho_ten, _tra(1, o, rong, 2)),
                    "D": (chu_ngay_sinh(m.hv.ngay_sinh), _ct_sinh(1, o, rong, 3)), "E": (m.hv.chuc_vu, _tra(1, o, rong, 5)),
                    "F": (m.hv.don_vi, _tra(1, o, rong, 7))}))
            moi = can_cu_scc(ng, cfg, cfg.get("chon_can_cu_scc"))["ma"] == "TT58"
            if moi:         # Phụ lục VI: năm sinh tách Nam/Nữ, không có cột nơi làm việc
                for (_, gia), m in zip(hang, ds):
                    sinh = gia.pop("D")
                    chuc_vu = gia.pop("E")
                    gia.pop("F")
                    nu = m.hv.gioi_tinh.strip().lower() == "nữ"
                    nam_ = m.hv.gioi_tinh.strip().lower() == "nam"
                    gia["D"] = sinh if nam_ else (None, None)
                    gia["E"] = sinh if nu else (None, None)
                    gia["F"] = chuc_vu
                dau_de = so.kieu_moi(sh.kieu(7, "D"), xuong_dong=True)
                for cot, chu in zip("DE", ("Năm sinh\n(Nam)", "Năm sinh\n(Nữ)")):
                    sh.ghi(7, cot, chu, dau_de)
                sh.ghi(7, "F", "Vị trí công việc", sh.kieu(7, "F"))
                so.cao_dong(ten_sheet, 7, 34)
            _danh_sach(sh, 8, ("xac nhan",), hang)
            sh.an_cot("B")
            sh.ghi(3, "A", f"2. Thời gian thực hiện huấn luyện : {ngay_dai(ng)}", sh.kieu(3, "A"),
                   '"2. Thời gian thực hiện huấn luyện : "&' + _tra(1, "B8", rong, 8))
            sh.ghi(4, "A", f"3. Giảng viên huấn luyện :  {_gv(ds)}", sh.kieu(4, "A"))
            if moi:
                sh.ghi(1, "A", "SỔ THEO DÕI CÔNG TÁC HUẤN LUYỆN\nSƠ CỨU, CẤP CỨU TẠI NƠI LÀM VIỆC\n"
                               f"Năm : {max(ng).year}\n", sh.kieu(1, "A"))
                lan = "lần đầu" if ds[0].lop.loai == "Lần đầu" else "huấn luyện lại hằng năm"
                sh.ghi(3, "A", f"2. Thời gian huấn luyện ({lan}) : {ngay_dai(ng)}", sh.kieu(3, "A"))
            ai = "Lực lượng sơ cứu, cấp cứu" if dt == "Lực lượng sơ cứu" else "Người lao động"
            sh.ghi(5, "A", f"4. Danh sách {ai} được huấn luyện :", sh.kieu(5, "A"))
    qd = so.sheet("Quyết Định")
    _so_va_ngay(qd, bo, "SCC")
    can_cu = _can_cu_quyet_dinh(muc, cfg, cfg.get("chon_can_cu_scc"))
    if not qd.thay(5, "A", r"()[ \t]*-\s*Căn cứ vào Giấy chứng nhận", f" {can_cu['dong']}\n"):
        raise ValueError("Quyết định mẫu SCC không có dòng 'Căn cứ vào Giấy chứng nhận'. App chưa ghi gì.")
    qd.hang[5].set("ht", str(float(qd.hang[5].get("ht") or 120) + 30))
    qd.hang[5].set("customHeight", "1")
    qd.thay(7, "A", r"học viên của (CÔNG.*?) đã hoàn thành", bo.cong_ty)
    doi_tuong = {m.lop.doi_tuong_scc for m in muc}
    if doi_tuong != {"Người lao động"}:
        chu = "lực lượng sơ cứu, cấp cứu" if len(doi_tuong) == 1 else "người lao động và lực lượng sơ cứu, cấp cứu"
        qd.thay(7, "A", r"dành cho (người lao động)", chu)
    _bia(so, {("trang bia", "A4"): (bo.cong_ty, None)}, ngay.year)
    return [(_rel(dich, p), TRANG_TINH)]


def _to_dong_thieu(so, ten, dong):
    """dong: [hàng tiêu đề, các dòng danh sách] của một sheet. Tô dòng có ô đang hiện mà trống."""
    if not dong:
        return
    sh = so.sheet(ten)
    dau_de = {c: khoa(sh.gia_tri(dong[0], c)) for c in sh._o(dong[0]) if khoa(sh.gia_tri(dong[0], c))}
    if not dau_de:
        return
    cuoi = max(dau_de, key=so_cot)
    bo_qua = [c for c, t in dau_de.items() if t.startswith(("chu ki", "chu ky", "ghi chu"))]
    gioi = [c for c, t in dau_de.items() if t.startswith("nam sinh (")]     # Nam / Nữ: chỉ một trong hai có chữ
    cot = [c for c in dau_de if c not in bo_qua and c not in gioi]
    for r in dong[1:]:
        if sum(sh.gia_tri(r, c) not in (None, "") for c in sh._o(r)) < 2:  # dòng tên nhóm
            continue
        if so.thieu_o(ten, r, cot) or gioi and all(so.thieu_o(ten, r, [c]) for c in gioi):
            so.to_dong(ten, r, cuoi, True)


DUNG = {"44": _qd44, "25": _qd25, "62": _qd62, "SCC": _qdscc}


def dung_quyet_dinh(goc, bo, nd, muc, cfg, file_the=None, chi_gia_tri=False, thu_muc=None, canh_bao=None):
    """(đường dẫn đích, byte). muc: hồ sơ đã cấp số (KeHoach.muc). file_the: file thẻ của công ty.
    chi_gia_tri: bản không công thức, không liên kết. thu_muc: nơi lưu, để trống là thư mục tháng.
    Chỉ điền nội dung, giữ định dạng của mẫu. canh_bao: danh sách nhận lời nhắc chữ dài hơn ô."""
    stt, ngay = bo.so_qd[nd]
    dich = duong_dan_qd(goc, bo, nd, thu_muc)
    with open(file_mau(goc, nd, ngay.month), "rb") as f:
        so = So(f.read())
    so.giu_phong, so.msnv = True, {}
    cfg = dict(cfg, bao=canh_bao)
    bo.file_the = {nd: file_the}
    lk = DUNG[nd](so, goc, bo, muc, dich, cfg)
    if chi_gia_tri:
        for ten in so.sheets:
            so.sheet(ten).bo_cong_thuc()
        lk, so.bo_calc = [], True
    for ten, phan in so.sheets.items():
        if phan in so.co_danh_sach:
            if canh_bao is not None and (che := chu_bi_che(so, ten, so.dong_ds.get(phan, ()))):
                canh_bao.append(f"Sheet '{ten}': chữ dài hơn ô ở {', '.join(che)}. App giữ nguyên định dạng mẫu; "
                                "muốn hiện đủ thì bật Wrap Text hoặc nới cột trong file mẫu.")
            _to_dong_thieu(so, ten, so.dong_ds.get(phan, ()))
            if cfg.get("cot_msnv"):
                _cot_msnv(so, ten, phan)
            so.vung_in_theo_noi_dung(ten)
    so.dat_lien_ket(lk)
    so.don_chuoi()
    return dich, so.luu()
