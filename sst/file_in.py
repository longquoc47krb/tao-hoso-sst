"""File in thẻ an toàn (NĐ 44 nhóm 3) và thẻ an toàn điện (NĐ 62), dựng từ file thẻ mẫu."""
import io
import os
import re
import zipfile
from datetime import date

from .cap_so import dang_ghi
from .co_ban import khoa
from .ghi_du_lieu import TRANG_THE, TRANG_TINH, VI_TRI, _gia_tri, _tim, file_the
from .xlsx_va import So, q, so_cot

BIA = "Bìa (ccty) (2)"


def _file_mau(goc, nd, cong_ty):
    # thư mục chứa file thẻ; file mẫu là file '0 THE AT mẫu' / '... MAU' trong đó
    try:
        p, _ = file_the(goc, nd, cong_ty)
    except Exception as e:                      # tên gần giống: chỉ cần thư mục
        p = getattr(e, "ung_vien", [None])[0]
        if not p:
            raise
    co = _tim(os.path.dirname(p), r"0 the at mau.*xlsx" if nd == "44" else r"the atd nd62 mau.*xlsx")
    if not co:
        raise FileNotFoundError(f"Không thấy file mẫu thẻ trong {os.path.dirname(p)}.")
    return co[0]


def _du_lieu(so, nd, bo, muc, cfg):
    loai = "the44" if nd == "44" else "the62"
    sh = so.sheet(TRANG_THE)
    dau = VI_TRI[loai][0]
    kieu = {c: sh.kieu(dau, c) for c in "ABCDEFGHIJKLMNO"}
    sh.xoa_tu(16, set("ABCDEFGHIJKLMNO") if nd == "44" else None)
    cot_sinh = "C" if nd == "44" else "H"
    kieu_ngay = so.kieu_moi(kieu[cot_sinh], "dd/mm/yyyy")
    for r, m in enumerate(sorted(muc, key=lambda m: m.so), dau):
        v = _gia_tri(m, bo, cfg, bo.phu_trach)
        if nd == "44":
            sinh = m.hv.ngay_sinh
            chu_sinh = str(sinh) if isinstance(sinh, int) else f"{sinh:%d/%m/%Y}"
            v.update({"L": str(m.hv.msnv or ""), "M": None, "N": m.hv.ho_ten.title(), "O": chu_sinh})
        else:
            v["K"] = str(m.hv.msnv or "")
        for c, gt in v.items():
            sh.ghi(r, c, gt, kieu_ngay if c == cot_sinh and isinstance(gt, date) else kieu.get(c))


def _cong_thuc(sh):
    """[(dòng, cột, công thức)] của các ô có công thức viết đầy đủ."""
    return [(r, c, el.find(q("f")).text) for r in sorted(sh.hang) for c, el in sh._o(r).items()
            if el.find(q("f")) is not None and el.find(q("f")).text]


def _co_so(o_so):
    return f"COUNTIFS('{TRANG_THE}'!$A:$A,{o_so},'{TRANG_THE}'!$B:$B,\"?*\")=0"


def _bo_gia_tri_luu(sh):
    """Bỏ giá trị tính sẵn (của file mẫu) để Excel tính lại khi mở."""
    for c in sh.data.iter(q("c")):
        if c.find(q("f")) is not None:
            v = c.find(q("v"))
            if v is not None:
                c.remove(v)
            c.attrib.pop("t", None)


def _dat(sh, r, c, ct):
    sh.ghi(r, c, None, sh.kieu(r, c), ct)


def _the44(so, muc):
    co_msnv = any(m.hv.msnv for m in muc)
    trong = next(n for n in so.sheets if " ".join(n.split()) == ("IN 1 dong msnv" if co_msnv else "IN 1 dong"))
    for n in [n for n in so.sheets if n not in (BIA, trong, TRANG_THE)]:
        so.xoa_sheet(n)
    bia, mat = so.sheet(BIA), so.sheet(trong)
    bia.ghi(7, "F", min(m.so for m in muc), bia.kieu(7, "F"))
    _dat(mat, 4, "F", f"'{BIA}'!F7")
    for r, c, ct in _cong_thuc(bia):
        m = re.search(r'"&(F\d+)&"', ct)
        if m:
            _dat(bia, r, c, f'IF({_co_so(m[1])},"",{ct})')
    for r, c, ct in _cong_thuc(mat):
        if "MSNV: " in ct:
            o = re.search(r"COUNTIFS\('[^']+'!\$A:\$A,(F\d+)", ct)[1]
            tra = f"VLOOKUP({o},'{TRANG_THE}'!A:O,12,FALSE)"
            _dat(mat, r, c, f'IF({_co_so(o)},"",IF({tra}&""="","","MSNV: "&{tra}))')
        elif co_msnv and "Ngày Sinh" in ct:          # sheet MSNV in thẳng ô ngày: dùng cột chữ O
            o = re.search(r"COUNTIFS\('[^']+'!\$A:\$A,(F\d+)", ct)[1]
            _dat(mat, r, c, f'IF({_co_so(o)},"","Ngày Sinh : "&VLOOKUP({o},\'{TRANG_THE}\'!A:O,15,FALSE))')
        elif "VLOOKUP" in ct:
            _dat(mat, r, c, re.sub(r"(VLOOKUP\(F\d+,'[^']+'!A:[A-Z],\d+)\)", r"\1,FALSE)", ct))
    return [bia, mat]


def _the62(so, muc):
    truoc, trong = "mat truoc", next(n for n in so.sheets if n.strip() == "IN 1 dong")
    for n in [n for n in so.sheets if n not in (truoc, trong, TRANG_THE)]:
        so.xoa_sheet(n)
    a, b = so.sheet(truoc), so.sheet(trong)
    nam = muc[0].ky.year
    a.ghi(1, "F", min(m.so for m in muc), a.kieu(1, "F"))
    _dat(b, 1, "F", f"'{truoc}'!F1")
    for r, c, ct in _cong_thuc(a):
        m = re.search(r"\$F\$(\d+)", ct)
        if m:
            o = f"$F${m[1]}"
            _dat(a, r, c, f'IF({_co_so(o)},"","Số: "&{o}&"/{nam}/HLATMN/TATĐ")')
    dong_msnv = []
    for r, c, ct in _cong_thuc(b):
        m = re.search(r"VLOOKUP\((F\d+),", ct)
        if not m:
            continue
        o = m[1]
        moi = re.sub(r"(VLOOKUP\(F\d+,'[^']+'!\$A\$16:\$G\$\d+,\d+)\)", r"\1,FALSE)", ct)
        _dat(b, r, c, f'IF({_co_so(o)},"",{moi})')
        if "Bậc an toàn" in ct:
            dong_msnv.append((r - 1, c, o))
    for r, c, o in dong_msnv:            # dòng trống ngay trên 'Bậc an toàn'
        if r in b.hang and b.gia_tri(r, c) in (None, ""):
            tra = f"VLOOKUP({o},'{TRANG_THE}'!$A:$K,11,FALSE)"
            kieu = b.kieu(r - 1, c)
            b.ghi(r, c, None, kieu, f'IF({_co_so(o)},"",IF({tra}&""="","","MSNV : "&{tra}))')
    return [a, b]


def file_in_the(goc, bo, nd, muc, cfg):
    """(tên file, byte) hoặc None nếu bộ này không có thẻ. muc: hồ sơ đã cấp số."""
    the = [m for m in muc if m.loai == ("the44" if nd == "44" else "the62")]
    if not the:
        return None
    if len({m.ky.year for m in the}) > 1:
        raise ValueError("Thẻ của hai năm khác nhau: hãy tách thành hai bộ hồ sơ.")
    with open(_file_mau(goc, nd, bo.cong_ty), "rb") as f:
        so = So(f.read())
    _du_lieu(so, nd, bo, the, cfg)
    for sh in (_the44 if nd == "44" else _the62)(so, the):
        _bo_gia_tri_luu(sh)
    so.dat_lien_ket([])
    so.don_sach()
    so.tinh_lai_khi_mo()
    so.don_chuoi()
    cty = re.sub(r'[\\/:*?"<>|]', " ", bo.cong_ty).strip()
    return (f"IN THE {'AT' if nd == '44' else 'ATD'} - {cty}.xlsx", so.luu())


# ---------- Giấy chứng nhận ----------
_DS = f"'{TRANG_TINH}'!$A:$Z"
_CCCD = re.compile(rb"(?<![\d.A-Za-z-])0\d{11}(?![\d.A-Za-z-])")


def _mau_cn(so, m):
    """Tên sheet in trong file theo dõi hợp với hồ sơ m."""
    if m.loai == "cn25":
        can = ["nđ25", "nd25"]
    elif m.loai == "scc":
        chon = khoa(m.lop.mau_scc)          # theo cột 'Mẫu chứng nhận SCC' của file nhập
        can = ["in chung nhan (scc nc)" if "nang cao" in chon
               else "in chung nhan (scc co ndhl)" if "noi dung" in chon else "in chung nhan (2)"]
    else:
        can = {1: ["in cn"], 2: ["in chung nhan n2"], 4: ["in chung nhan n4 1 nam", "in chung nhan atvsld 2 nam"]}.get(
            m.lop.nhom, ["in chung nhan"])
    ten = {" ".join(khoa(n).split()): n for n in so.sheets}
    for c in can:
        if khoa(c) in ten:
            return ten[khoa(c)]
    return None


def _vung_in(so, ten):
    vt = [x.get("name") for x in so.cay("xl/workbook.xml").iter(q("sheet"))].index(ten)
    for n in so.cay("xl/workbook.xml").iter(q("definedName")):
        if n.get("name") == "_xlnm.Print_Area" and n.get("localSheetId") == str(vt):
            m = re.search(r"\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)", n.text or "")
            if m:
                return so_cot(m[1]), int(m[2]), so_cot(m[3]), int(m[4])
    return 2, 1, 9, 29


def _sua_trang(so, sh, m, bo, cfg, vung):
    """Điền số của người này và chuẩn hóa các công thức tra cứu trên một trang chứng nhận."""
    o_so = next((t[1] for _, _, ct in _cong_thuc(sh) if (t := re.search(r"VLOOKUP\(\s*([A-Z]+\d+)\s*,", ct))), None)
    if not o_so:
        raise ValueError("Sheet in chứng nhận không có ô số (VLOOKUP theo số).")
    c1, r1, c2, r2 = vung
    for r in list(sh.hang):                       # bỏ ghi chú, số cũ... nằm ngoài vùng in
        for c in list(sh._o(r)):
            if not (c1 <= so_cot(c) <= c2 and r1 <= r <= r2):
                sh.ghi(r, c, None, sh.kieu(r, c))
    cot_so, dong_so = re.match(r"([A-Z]+)(\d+)", o_so).groups()
    sh.ghi(int(dong_so), cot_so, m.so, sh.kieu(int(dong_so), cot_so))

    scc, h = m.loai == "scc", m.hv
    cot_sinh, cot_cccd = (3, 4) if scc else (4, 6)
    tra = lambda cot: f"VLOOKUP({o_so},{_DS},{cot},FALSE)"
    ngay_sinh = f'IF(LEN({tra(cot_sinh)})<=4,{tra(cot_sinh)}&"",TEXT({tra(cot_sinh)},"dd/mm/yyyy"))'
    viet = khoa(h.quoc_tich) in ("", "viet nam")
    cccd = set()

    for r in sorted(sh.hang):
        nhan = {c: str(sh.gia_tri(r, c) or "") for c, el in sh._o(r).items() if el.find(q("f")) is None}
        d = khoa(nhan.get("D", ""))
        if "msnv" in d:
            sh.ghi(r, "D", "MSNV:" if h.msnv else None, sh.kieu(r, "D"))
            sh.ghi(r, "E", str(h.msnv) if h.msnv else None, sh.kieu(r, "E"))
            cccd.add((r, "E"))
        elif any(x in d for x in ("cccd", "cmnd", "passport")) or \
                (sh._o(r).get("D") is not None and re.search("CCCD|Passport", sh._o(r)["D"].findtext(q("f")) or "")):
            sh.ghi(r, "D", "Số CCCD:" if viet else "Passport:", sh.kieu(r, "D"))
            sh.ghi(r, "E", None, sh.kieu(r, "E"), f'{tra(cot_cccd)}&""')
            cccd.add((r, "E"))
        if "quoc tich" in khoa(nhan.get("B", "")) and "C" in nhan:
            sh.ghi(r, "C", h.quoc_tich or "Việt Nam", sh.kieu(r, "C"))

    han = (cfg.get("han_scc_nam", 1) if scc else 2 if m.loai == "cn25"
           else cfg["nhom_44"][str(m.lop.nhom)]["han_nam"])
    duoi = dang_ghi("", m.loai, m.ky.year, m.lop.nhom)
    for r, c, ct in _cong_thuc(sh):
        if (r, c) in cccd:
            continue
        ct = re.sub(r"'\[\d+\]", "'", ct)
        if re.search(r'"Số\s*:', ct):
            moi = f'"Số :  "&{o_so}&"{duoi}"'
        else:
            v = re.search(r"VLOOKUP\(\s*" + o_so + r"\s*,[^,]+,\s*(\d+)", ct)
            if not v:
                continue
            cot = int(v[1])
            if cot == cot_sinh:
                moi = ngay_sinh
            else:                              # chỉ giữ đoạn chữ đứng trước, ví dụ "Được tổ chức ngày "
                dau = re.match(r'\s*((?:"[^"]*"\s*&\s*)*)', ct)[1]
                moi = f'{dau}{tra(cot)}&""'
        sh.ghi(r, c, None, sh.kieu(r, c), moi)
    for r in sorted(sh.hang):
        for c, el in list(sh._o(r).items()):
            t = sh.gia_tri(r, c)
            if el.find(q("f")) is None and isinstance(t, str) and "có giá trị" in t:
                sh.ghi(r, c, re.sub(r"\d+(?=\s*năm)", lambda x: f"{han:0{len(x[0])}d}", t), sh.kieu(r, c))


def file_in_chung_nhan(duong_dan, muc, bo, cfg):
    """(byte, số người chưa có CCCD). Mỗi người một trang, dựng từ sheet in của file theo dõi.
    None nếu file theo dõi không có sheet in phù hợp."""
    with open(duong_dan, "rb") as f:
        so = So(f.read())
    muc = sorted(muc, key=lambda m: m.so)
    mau = [_mau_cn(so, m) for m in muc]
    if None in mau:
        return None
    for n in [n for n in so.sheets if n != TRANG_TINH and n not in mau]:
        so.xoa_sheet(n)

    ds = so.sheet(TRANG_TINH)
    loai = muc[0].loai
    dau = VI_TRI[loai][0]
    kieu = {c: ds.kieu(dau, c) for c in "ABCDEFGHIJKLMNO"}
    cot_sinh, cot_cccd = ("C", "D") if loai == "scc" else ("D", "F")
    ngay = so.kieu_moi(kieu[cot_sinh], "dd/mm/yyyy")
    vang = so.kieu_moi(kieu[cot_cccd], "@", nen="FFFFFF00")
    for r in [r for r in ds.hang if r != dau - 1]:      # chỉ giữ dòng tiêu đề cột
        ds.data.remove(ds.hang.pop(r))
    for e in ds.goc.findall(q("mergeCells")) + ds.goc.findall(q("conditionalFormatting")):
        ds.goc.remove(e)
    for r, m in enumerate(muc, dau):
        v = _gia_tri(m, bo, cfg, bo.phu_trach)
        v.pop(cot_cccd, None)
        for c, gt in v.items():
            ds.ghi(r, c, gt, ngay if c == cot_sinh and isinstance(gt, date) else kieu.get(c))
        ds.ghi(r, cot_cccd, m.hv.cccd or None, vang)        # ô tô vàng: điền tay nếu còn trống

    for m, nguon in zip(muc, mau):
        so.nhan_sheet(nguon, f"CN {m.so}")
    for m, nguon in zip(muc, mau):
        vung = _vung_in(so, nguon)
        ten = f"CN {m.so}"
        _sua_trang(so, so.sheet(ten), m, bo, cfg, vung)
        so.dat_vung_in(ten, vung)
    for n in set(mau):
        so.xoa_sheet(n)
    so.sap_sheet([f"CN {m.so}" for m in muc] + [TRANG_TINH])
    ds = so.sheet(TRANG_TINH)                  # ô đếm số người còn thiếu CCCD
    thieu = sum(not m.hv.cccd for m in muc)
    if dau >= 3:
        cuoi = dau + len(muc) - 1
        ds.ghi(dau - 2, "B", "Số người còn thiếu CCCD:")
        ds.ghi(dau - 2, cot_cccd, thieu, vang, f'SUMPRODUCT(--(LEN({cot_cccd}{dau}:{cot_cccd}{cuoi}&"")=0))')
    for n in so.sheets:
        _bo_gia_tri_luu(so.sheet(n))
    so.dat_lien_ket([])
    so.don_sach()
    so.tinh_lai_khi_mo()
    so.don_chuoi()
    ra = so.luu()
    with zipfile.ZipFile(io.BytesIO(ra)) as z:
        cua_minh = {m.hv.cccd.encode() for m in muc}             # không để sót CCCD của người khác trong mẫu
        xau = [n for n in z.namelist() if n.endswith(".xml") and n != "xl/styles.xml"
               and set(_CCCD.findall(z.read(n))) - cua_minh]
        if xau:
            raise ValueError("File in chứng nhận còn số CCCD không thuộc danh sách này, app không ghi file này.")
    return ra, thieu
