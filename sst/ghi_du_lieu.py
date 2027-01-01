"""Ghi file theo dõi và file thẻ (mục 4.1, 4.2, 4.6-4.8). Cấp số ngay lúc đọc file."""
import difflib
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, timedelta

from .an_toan import ghi_nhieu_file
from .cap_so import so_ke_tiep, dang_ghi
from .co_ban import chuan, chu_ngay_sinh, ct_ngay_sinh, doc_cac_ngay, doc_ngay_sinh, khoa
from .trang_the import COT_MSNV, TRANG_THE, can_trang_in, dung_trang_in
from .vua_chu import vua_chu
from .xlsx_va import So

TRANG_TINH = "Thong tin cap chung Nhan"
THU_MUC = {"44": "HO SO HUAN LUYEN", "25": "HO SO NĐ25", "62": "HO SO DIEN NĐ62", "SCC": "HO SO SO CAP CUU"}


class CanChon(Exception):
    """Tên công ty gần giống file đã có: người dùng phải chọn."""

    def __init__(self, loai, ung_vien):
        super().__init__("Có file tên gần giống: " + ", ".join(os.path.basename(x) for x in ung_vien))
        self.loai, self.ung_vien = loai, ung_vien


# ---------- ngày tháng ----------
def ngay_dai(ds):
    ds = sorted(set(ds))
    if len(ds) == 1:
        return f"{ds[0]:%d/%m/%Y}"
    lien = all((b - a).days == 1 for a, b in zip(ds, ds[1:]))
    return f"{ds[0]:%d/%m/%Y} đến {ds[-1]:%d/%m/%Y}" if lien else ngay_ngan(ds)


def ngay_ngan(ds):
    """'19-25,28/12/2026'. Từ 3 ngày học liền nhau thì viết khoảng; nghỉ Chủ nhật ở giữa vẫn là liền nhau
    (đọc lại bằng doc_cac_ngay, khoảng 'a-b' không tính Chủ nhật ở giữa)."""
    nhom = []                                # mỗi tháng một nhóm, mỗi nhóm gồm các đợt liền nhau
    for d in sorted(set(ds)):
        if not nhom or (nhom[-1][-1][-1].month, nhom[-1][-1][-1].year) != (d.month, d.year):
            nhom.append([[d]])
            continue
        truoc = nhom[-1][-1][-1]
        ke = truoc + timedelta(1)
        if ke.weekday() == 6 and ke != d:
            ke += timedelta(1)
        # có học Chủ nhật thì ghi riêng ngày đó, không gộp vào khoảng
        if d == ke and d.weekday() != 6 and truoc.weekday() != 6:
            nhom[-1][-1].append(d)
        else:
            nhom[-1].append([d])
    viet = lambda dot: [f"{dot[0]:%d}-{dot[-1]:%d}"] if len(dot) > 2 else [f"{d:%d}" for d in dot]
    return ",".join(",".join(x for dot in g for x in viet(dot)) + f"/{g[0][0]:%m/%Y}" for g in nhom)


def ngay_nhom3(ds):
    """Nhóm 3 từ ba ngày rời: '23,24 và 26/12/2026'."""
    chu = ngay_ngan(ds)
    if len(set(ds)) < 3 or "," not in chu:
        return chu
    truoc, _, cuoi = chu.rpartition(",")
    return f"{truoc} và {cuoi}"


def ky_chu(d):
    return f"TP.Hồ Chí Minh, Ngày {d:%d} tháng {d:%m} năm {d:%Y}"


def het_han(tu, nam):
    try:
        moc = tu.replace(year=tu.year + nam)
    except ValueError:                       # 29/02
        moc = tu.replace(year=tu.year + nam, day=28) + timedelta(1)
    return moc - timedelta(1)


def thoi_han(tu, nam, cung_ngay=False):
    """cung_ngay: đến đúng ngày, tháng đó của năm hết hạn; không thì lùi một ngày."""
    den = het_han(tu, nam) + timedelta(1 if cung_ngay else 0)
    if cung_ngay and (tu.month, tu.day) == (2, 29):
        den = date(tu.year + nam, 2, 28) if den.month == 3 else den
    return f"Từ ngày {tu:%d/%m/%Y} đến ngày {den:%d/%m/%Y}"


# ---------- hồ sơ cần cấp ----------
@dataclass
class Muc:
    hv: object
    lop: object
    ngay: list
    ky: date
    loai: str                    # cn44 | the44 | cn25 | the62 | scc
    so: int = 0
    so_ghi: str = ""
    da_co: bool = False          # đã ghi từ lần trước, dùng lại số


def ngay_hoc(bo, hv, lop):
    buoi = [b.ngay for b in bo.buoi if lop.ma in b.lop and b.trang_thai == "Đã học" and hv.stt not in b.vang]
    return sorted(set(buoi or lop.ngay))


def cac_muc(bo, nghi_dinh):
    loai_cua = {"25": "cn25", "62": "the62", "SCC": "scc"}
    ds = []
    for lop in bo.lop:
        if lop.nghi_dinh != nghi_dinh or (nghi_dinh == "44" and lop.nhom == 4):
            continue
        ky = lop.ngay_ky or (bo.so_qd.get(nghi_dinh) or (None, None))[1]
        if not ky:
            raise ValueError(f"Lớp {lop.ma}: chưa có ngày quyết định / ngày ký.")
        for hv in bo.hoc_vien:
            if lop.ma not in hv.lop:
                continue
            ngay = ngay_hoc(bo, hv, lop)
            if not ngay:
                raise ValueError(f"{hv.ho_ten} - lớp {lop.ma}: chưa có ngày học thật.")
            loai = loai_cua.get(nghi_dinh) or ("the44" if lop.nhom == 3 else "cn44")
            ds.append(Muc(hv, lop, ngay, ky, loai))
    return ds


# ---------- tìm file ----------
def _tim(thu_muc, mau):
    if not os.path.isdir(thu_muc):
        return []
    return [os.path.join(thu_muc, f) for f in sorted(os.listdir(thu_muc))
            if not f.startswith("~$") and re.fullmatch(mau, khoa(f))]


def tim_goc(d):
    """Thư mục HO SO HUAN LUYEN ứng với thư mục người dùng chọn: chính nó, nằm trong nó (chọn thư mục năm),
    hoặc chứa nó (chọn nhầm thư mục tháng, THE AT). None nếu không thấy."""
    d = os.path.normpath(d) if d else ""
    if not os.path.isdir(d):
        return None
    dung = lambda x: khoa(os.path.basename(x)) == "ho so huan luyen" or bool(_tim(x, r"the at \d{4}"))
    trong = [x for x in _tim(d, "ho so huan luyen") if os.path.isdir(x)]
    cha = os.path.dirname(d)
    return next((x for x in [d] + trong + [cha] if dung(x)), None)


def thu_muc_nghi_dinh(goc, nd):
    """goc: thư mục HO SO HUAN LUYEN; các thư mục khác nằm cạnh nó."""
    if nd == "44":
        return goc
    cha = os.path.dirname(os.path.normpath(goc))
    co = _tim(cha, re.escape(khoa(THU_MUC[nd])))
    if not co:
        raise FileNotFoundError(f"Không thấy thư mục {THU_MUC[nd]} cạnh {os.path.basename(goc)}.")
    return co[0]


NHOM_SO_CHUNG = (1, 2, 5, 6)


def _ten_so_chung(p):
    """Tên chuẩn của sổ chung, dùng khi app tự tìm."""
    return bool(re.fullmatch(r"theo doi cap chung nhan \d{4} - nhom 1 2 5 6\.xlsx", khoa(os.path.basename(p))))


def la_so_chung(p):
    """Sổ một file cho nhóm 1, 2, 5, 6 (từ 2027), mỗi nhóm một sheet. Nhận theo tên sheet."""
    try:
        with zipfile.ZipFile(p) as z:
            return b'name="Theo doi N1"' in z.read("xl/workbook.xml")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False


def trang_theo_doi(p, nhom=0):
    return f"Theo doi N{nhom}" if la_so_chung(p) else TRANG_TINH


def vi_tri(loai, p):
    """(dòng dữ liệu đầu, cột năm ký). Sổ chung nhập từ dòng 6."""
    dau, cot_nam = VI_TRI[loai]
    return (6 if loai == "cn44" and la_so_chung(p) else dau), cot_nam


def _so_da_chon(chon, nd, nhom):
    """File người dùng chọn hợp với nhóm này. Không tự quay về tìm file khác."""
    for p in chon:
        if nd != "44":
            return p
        if la_so_chung(p):
            if nhom in NHOM_SO_CHUNG:
                return p
            continue
        ten = re.search(r"nhom (\d)", khoa(os.path.basename(p)))
        if (ten and int(ten[1]) == nhom) or (not ten and len(chon) == 1):
            return p
    raise ValueError(f"File theo dõi đã chọn không có chỗ cho nhóm {nhom or nd}. Chọn thêm file, "
                     "hoặc bỏ chọn để app tự tìm.")


def file_theo_doi(goc, nd, nhom=0, chon=None):
    """chon: danh sách file người dùng chỉ định cho loại hồ sơ này; trống thì tự tìm trong thư mục."""
    if chon:
        return _so_da_chon(chon, nd, nhom)
    mau = {"44": rf"theo doi cap chung nhan nhom {nhom}[ .].*xlsx", "25": r"theo doi cap chung nhan nd25.*xlsx",
           "SCC": r"theo doi cap chung nhan scc.*xlsx"}[nd]
    d = thu_muc_nghi_dinh(goc, nd)
    if nd == "44" and nhom in NHOM_SO_CHUNG:
        chung = [p for p in _tim(d, r".*\.xlsx") if _ten_so_chung(p)]
        if len(chung) == 1:
            return chung[0]
    co = _tim(d, mau)
    if len(co) != 1:
        raise FileNotFoundError(f"Cần đúng một file theo dõi {nd} {nhom or ''} trong thư mục, thấy {len(co)}.")
    return co[0]


THE_MOI = "<tạo file thẻ mới>"          # người dùng xác nhận công ty này chưa có file thẻ


def nhan_dang_the(goc, nd, cong_ty):
    """(trạng thái, file, các file chọn được). Trạng thái: 'co' đã có file đúng tên công ty; 'moi' chưa có, sẽ tạo;
    'gan' chỉ có file tên gần giống, phải chọn. File gần giống đứng đầu danh sách."""
    try:
        p, mau = file_the(goc, nd, cong_ty)
        tt, gan = "moi" if mau else "co", []
    except CanChon as e:
        p, tt, gan = None, "gan", e.ung_vien
        mau = None
    d = os.path.dirname(p or gan[0])
    ds = [f for f in _tim(d, r"the at.*\.xlsx") if not re.search(r"\bmau\b", khoa(os.path.basename(f)))]
    return tt, p, list(dict.fromkeys(gan + ds))


def file_the(goc, nd, cong_ty, chon=None):
    """(đường dẫn file thẻ của công ty, file mẫu nếu phải tạo mới)."""
    if nd == "44":
        d, dau, mau = os.path.join(goc, f"THE AT {os.path.basename(os.path.dirname(os.path.normpath(goc)))[-4:]}"), \
            "THE AT ", r"0 the at mau.*xlsx"
        if not os.path.isdir(d):
            co = _tim(goc, r"the at \d{4}")
            if not co:
                raise FileNotFoundError("Không thấy thư mục THE AT <năm>.")
            d = co[-1]
    else:
        d, dau, mau = os.path.join(thu_muc_nghi_dinh(goc, "62"), "TH ATD"), "THE ATD NĐ62 ", r"the atd nd62 mau.*xlsx"
    moi = os.path.join(d, dau + re.sub(r'[\\/:*?"<>|]', " ", cong_ty).strip() + ".xlsx")
    goc_mau = _tim(d, mau)
    if chon and chon != THE_MOI:
        if re.search(r"\bmau\b", khoa(os.path.basename(chon))):
            raise ValueError(f"{os.path.basename(chon)} là file mẫu. Chọn file thẻ của công ty, hoặc bỏ chọn "
                             "để app tự tạo từ mẫu.")
        return chon, None
    co = _tim(d, khoa(dau) + r".*\.xlsx")
    ten = lambda p: khoa(os.path.splitext(os.path.basename(p))[0])[len(khoa(dau)):].strip()
    for p in co:
        if ten(p) == khoa(os.path.splitext(os.path.basename(moi))[0])[len(khoa(dau)):].strip():
            return p, None
    bo_chu = lambda s: re.sub(r"\b(cong ty|cty|tnhh|co phan|cp|mtv|mot thanh vien)\b|\W", "", s)
    gan = [p for p in co if p not in goc_mau and
           difflib.SequenceMatcher(None, bo_chu(ten(p)), bo_chu(khoa(cong_ty))).ratio() >= 0.8]
    if gan and chon != THE_MOI:
        raise CanChon(nd, gan)
    if not goc_mau:
        raise FileNotFoundError(f"Không thấy file mẫu thẻ trong {d}.")
    return moi, goc_mau[0]


# ---------- ghi ----------
TIEU_DE = {
    "cn44": (4, {"A": "so cc", "B": "ho va ten", "C": "nam/nu", "D": "sinh", "E": "chuc vu", "F": "cmnd",
                 "G": "don vi", "H": "ngay hl", "I": "thoi han", "J": "ngay ki", "K": "quoc tich", "L": "ngay hl"}),
    "cn25": (4, {"A": "so cc", "B": "ho va ten", "C": "nam/nu", "D": "sinh", "E": "chuc vu", "F": "cmnd",
                 "G": "don vi", "H": "ngay hl", "I": "ngay ki", "J": "phu trach", "K": "ngay lam", "L": "quoc tich"}),
    "scc": (2, {"A": "so cc", "B": "ho va ten", "C": "sinh", "D": "cmnd", "E": "chuc vu", "F": "msnv",
                "G": "cong ty", "H": "ngay hl", "I": "thoi han", "J": "ngay ki"}),
    "the44": (3, {"A": "so cc", "B": "ho va ten", "C": "sinh", "D": "chuc vu", "E": "noi dung", "F": "don vi",
                  "G": "ngay hl", "H": "thoi han", "I": "ngay ki", "J": "ngay hl", "K": "ngay cap"}),
    "the62": (3, {"A": "so cc", "B": "ho va ten", "C": "cong viec", "D": "cty", "E": "bac", "F": "cap ngay",
                  "G": "ngay cap", "H": "nam sinh"}),
}
# (dòng dữ liệu đầu tiên, cột chứa năm ký)
VI_TRI = {"cn44": (5, "J"), "cn25": (5, "I"), "scc": (4, "J"), "the44": (16, "I"), "the62": (18, "F")}


DEN, XAM = "FF000000", "FFBFBFBF"


def _cot_cuoi(loai, chung):
    return "Q" if chung else {"cn44": "M", "cn25": "M", "scc": "O", "the44": COT_MSNV, "the62": "J"}[loai]


def _hang_phan_cach(so, sh, r, loai, chung, mau=DEN):
    """Hàng trống tô màu: đen ngăn đợt mới với dữ liệu cũ, xám ngăn các nội dung thẻ nhóm 3."""
    cuoi = _cot_cuoi(loai, chung)
    den = {}
    for c in map(chr, range(ord("A"), ord(cuoi) + 1)):
        goc = sh.kieu(r, c)
        if goc not in den:
            den[goc] = so.kieu_moi(goc, nen=mau)
        sh.dat_kieu(r, c, den[goc])


def _kiem_tieu_de(sh, loai, ten_file):
    dong, cot = TIEU_DE[loai]
    for c, can in cot.items():
        if can not in khoa(sh.gia_tri(dong, c)):
            raise ValueError(f"{ten_file}: cột {c} dòng {dong} không phải '{can}'. Kiểm tra lại file, app chưa ghi gì.")


def _nam(v):
    if isinstance(v, (int, float)):
        return (date(1899, 12, 30) + timedelta(int(v))).year
    m = re.findall(r"20\d\d", str(v or ""))
    return int(m[-1]) if m else None


def _so(v):
    m = re.match(r"\s*(\d+)", str(v if v is not None else ""))
    return int(m[1]) if m else None


def _gia_tri(m, bo, cfg, nguoi_pt, chung=False):
    """{cột: giá trị} theo đúng bảng cột của từng loại. Không có CCCD thì không đụng ô CCCD."""
    h, l = m.hv, m.lop
    dai, ngan = ngay_dai(m.ngay), ngay_ngan(m.ngay)
    sinh = chu_ngay_sinh(h.ngay_sinh)
    cc = {"F": h.cccd} if h.cccd else {}
    if m.loai == "cn44":
        han = cfg["nhom_44"][str(l.nhom)]["han_nam"]
        if chung:                                          # sổ 2027 có thêm MSNV, người phụ trách, ngày làm
            cc.update({"P": nguoi_pt, "Q": date.today()})
            if h.msnv:
                cc["N"] = str(h.msnv)
        return {**cc, "A": m.so, "B": h.ho_ten, "C": h.gioi_tinh, "D": sinh, "E": h.chuc_vu, "G": h.don_vi,
                "H": dai, "I": thoi_han(m.ky, han, cung_ngay=True), "J": ky_chu(m.ky), "K": h.quoc_tich, "L": ngan, "M": m.ky}
    if m.loai == "cn25":
        return {**cc, "A": m.so, "B": h.ho_ten, "C": h.gioi_tinh, "D": sinh, "E": h.chuc_vu, "G": h.don_vi,
                "H": dai, "I": ky_chu(m.ky), "J": nguoi_pt, "K": date.today(), "L": h.quoc_tich,
                "M": f"Nhóm {l.nhom}"}
    if m.loai == "scc":
        return {**({"D": h.cccd} if h.cccd else {}), "A": m.so, "B": h.ho_ten, "C": sinh, "E": h.chuc_vu, "F": h.msnv, "G": h.don_vi,
                "H": dai, "I": thoi_han(m.ky, cfg.get("han_scc_nam", 1)), "J": ky_chu(m.ky), "K": h.quoc_tich,
                "L": dai, "M": m.ky, "O": ", ".join(l.giang_vien)}
    if m.loai == "the44":
        han = cfg["nhom_44"]["3"]["han_nam"]
        ngan = ngay_nhom3(m.ngay)
        if "," in dai:                                   # ngày không liền nhau
            dai = ngan
        return {"A": m.so, "B": h.ho_ten, "C": sinh, "D": h.chuc_vu, "E": f"Nhóm 3 - {l.noi_dung}",
                "F": h.don_vi, "G": dai, "H": f"Thẻ có giá trị đến ngày {het_han(m.ky, han):%d/%m/%Y}",
                "I": f"Ngày {m.ky:%d} tháng {m.ky:%m} năm {m.ky:%Y}", "J": ngan, "K": f"{m.ky:%d/%m/%Y}",
                "L": nguoi_pt, "M": date.today()}
    return {"A": m.so, "B": h.ho_ten, "C": h.chuc_vu, "D": h.don_vi, "E": h.bac_dien,
            "F": f"Cấp ngày {m.ky:%d} tháng {m.ky:%m} năm {m.ky:%Y}", "G": f"{m.ky:%d/%m/%Y}",
            "H": sinh, "I": dai, "J": ngan}


def _dang(x):
    """Dạng so sánh của một giá trị ô: ngày đổi ra số Excel, chữ bỏ dấu."""
    if isinstance(x, date):
        x = (x - date(1899, 12, 30)).days
    return khoa(x)


def _tu_so(x):
    """Ô ngày trong sổ làm tay có thể là số Excel; đổi ra date. Năm gõ số (1989) giữ nguyên."""
    if isinstance(x, (int, float)) and x > 3000:
        return date(1899, 12, 30) + timedelta(int(x))
    return x


def _ngay_ky(x):
    """Ngày ký từ số Excel, 'dd/mm/yyyy' hoặc '... Ngày 22 tháng 12 năm 2026'; không đọc được thì so chữ."""
    x = _tu_so(x)
    if isinstance(x, date):
        return (x.year, x.month, x.day)
    m = re.search(r"(\d{1,2})(?:/| thang )(\d{1,2})(?:/| nam )(\d{4})", khoa(x))
    return (int(m[3]), int(m[2]), int(m[1])) if m else khoa(x)


# cột dùng để nhận dạng một dòng; cột thứ hai là ngày sinh
COT_NHAN = {"cn44": ("B", "D", "G", "H"), "cn25": ("B", "D", "G", "H"), "scc": ("B", "C", "G", "H"),
            "the44": ("B", "C", "F", "G", "E"), "the62": ("B", "H", "D", "I")}
COT_NGAY_HOC = {"cn44": "H", "cn25": "H", "scc": "H", "the44": "G", "the62": "I"}


def _khop(sh, r, loai, c, v):
    """Ô (r, c) có cùng giá trị với hồ sơ? Ngày sinh và ngày học so theo ngày, không theo cách viết."""
    a, b = sh.gia_tri(r, c), v.get(c)
    if c == COT_NHAN[loai][1]:
        doc = lambda x: doc_ngay_sinh(_tu_so(x))
    elif c == COT_NGAY_HOC[loai]:
        doc = lambda x: doc_cac_ngay(_tu_so(x))
    else:
        doc = None
    if doc:
        da, db = doc(a), doc(b)
        if da and db:
            return da == db
    return _dang(a) == _dang(b)


def _trung(sh, r, m, v):
    """Dòng r đã là đúng hồ sơ này (cùng người, công ty, ngày học, nội dung)?"""
    return all(_khop(sh, r, m.loai, c, v) for c in COT_NHAN[m.loai])


# cột ngày ký và cột đơn vị của từng loại, dùng để nhận dòng của chính bộ hồ sơ đang tạo lại
COT_KY = {"cn44": "J", "cn25": "I", "scc": "J", "the44": "I", "the62": "F"}
COT_DON_VI = {"cn44": "G", "cn25": "G", "scc": "G", "the44": "F", "the62": "D"}


def _do_lai(sh, ds, co_san, gia_tri, dong_cua):
    """Tạo lại sau khi sửa: tìm dòng cũ của người chưa khớp hẳn. Chỉ nhận dòng cùng ngày ký, lệch đúng
    một thông tin (tên, ngày sinh, đơn vị, ngày học...) và chỉ có một cách ghép."""
    ung = {}
    for i, m in enumerate(ds):
        if i in dong_cua:
            continue
        v = gia_tri[i]
        for r, _, nam in co_san:
            if r in dong_cua.values() or nam != m.ky.year:
                continue
            if _ngay_ky(sh.gia_tri(r, COT_KY[m.loai])) != _ngay_ky(v[COT_KY[m.loai]]):
                continue
            if sum(not _khop(sh, r, m.loai, c, v) for c in COT_NHAN[m.loai]) == 1:
                ung.setdefault(i, []).append(r)
    moi_dong = [r for rs in ung.values() for r in rs]
    return {i: rs[0] for i, rs in ung.items() if len(rs) == 1 and moi_dong.count(rs[0]) == 1}


@dataclass
class KeHoach:
    viec: list = field(default_factory=list)      # (đường dẫn, byte mới, byte cũ)
    muc: list = field(default_factory=list)
    canh_bao: list = field(default_factory=list)
    ghi_chu: list = field(default_factory=list)   # [(đường dẫn, sheet, [(dòng, {cột: giá trị})])]


def chuan_bi(goc, bo, nghi_dinh, cfg, so_bat_dau=None, chon_file_the=None, nguoi_pt=None, tao_lai=False):
    """Chuẩn bị toàn bộ nội dung trong bộ nhớ; chưa đổi file nào.
    tao_lai: ghi lại các dòng đã có của bộ này theo dữ liệu mới, giữ nguyên số."""
    kh = KeHoach(muc=cac_muc(bo, nghi_dinh))
    nguoi_pt = bo.phu_trach if nguoi_pt is None else nguoi_pt
    nhom_file = {}
    for m in kh.muc:
        khoa_file = (m.loai, m.lop.nhom if m.loai == "cn44" else 0)
        nhom_file.setdefault(khoa_file, []).append(m)
    the44 = []
    mo = {}                                                # đường dẫn -> (So, byte cũ hoặc None nếu file mới)
    for (loai, nhom), ds in sorted(nhom_file.items()):
        mau = None
        if loai == "the44":                                # các lớp cùng nội dung nằm liền nhau, số liền nhau
            thu_tu = list(dict.fromkeys(m.lop.noi_dung for m in ds))
            ds.sort(key=lambda m: thu_tu.index(m.lop.noi_dung))
        if loai in ("the44", "the62"):
            p, mau = file_the(goc, nghi_dinh, bo.cong_ty, chon_file_the)
            trang = TRANG_THE
        else:
            p, trang = file_theo_doi(goc, nghi_dinh, nhom, cfg.get("chon_so")), TRANG_TINH
        if loai not in ("the44", "the62"):
            trang = trang_theo_doi(p, nhom)
        if p in mo:
            so = mo[p][0]
        else:
            with open(mau or p, "rb") as f:
                cu = f.read()
            so = So(cu)
        sh = so.sheet(trang)
        chung = la_so_chung(p)
        ten_file = os.path.basename(mau or p)
        _kiem_tieu_de(sh, loai, ten_file)
        dau, cot_nam = vi_tri(loai, p)
        if loai in ("the44", "the62") and mau:
            sh.xoa_tu(dau if loai == "the44" else 16,          # bỏ dòng ví dụ của file mẫu
                      None if loai == "the62" else set("ABCDEFGHIJKLMNO"))
        cuoi = sh.dong_cuoi("B", dau)
        co_san = [(r, _so(sh.gia_tri(r, "A")), _nam(sh.gia_tri(r, cot_nam))) for r in range(dau, cuoi + 1)
                  if str(sh.gia_tri(r, "B") or "").strip() and _so(sh.gia_tri(r, "A")) is not None]
        gia_tri = [_gia_tri(m, bo, cfg, nguoi_pt, chung) for m in ds]
        dong_cua = {}                                          # thứ tự trong ds -> dòng cũ
        for i, m in enumerate(ds):                             # tạo lại thì dùng số cũ
            for r, s, _ in co_san:
                if r not in dong_cua.values() and _trung(sh, r, m, gia_tri[i]):
                    m.so, m.da_co, dong_cua[i] = s, True, r
                    break
        if tao_lai:
            for i, r in _do_lai(sh, ds, co_san, gia_tri, dong_cua).items():
                ds[i].so, ds[i].da_co, dong_cua[i] = _so(sh.gia_tri(r, "A")), True, r
                kh.canh_bao.append(f"{ten_file}: số {ds[i].so} được sửa lại theo dữ liệu mới "
                                   f"({chuan(sh.gia_tri(r, 'B'))} → {ds[i].hv.ho_ten}).")
            ky = {_ngay_ky(v[COT_KY[loai]]) for v in gia_tri}
            don_vi = {_dang(v[COT_DON_VI[loai]]) for v in gia_tri}
            for r, s, _ in co_san:
                if r not in dong_cua.values() and _ngay_ky(sh.gia_tri(r, COT_KY[loai])) in ky \
                        and _dang(sh.gia_tri(r, COT_DON_VI[loai])) in don_vi:
                    kh.canh_bao.append(f"{ten_file}: số {s} ({chuan(sh.gia_tri(r, 'B'))}) cùng công ty và ngày ký "
                                       "nhưng không khớp ai trong danh sách mới. App giữ nguyên, hãy kiểm tra.")
        for nam in sorted({m.ky.year for m in ds}):
            da_cap = [(s, n or nam) for _, s, n in co_san]
            tiep, cb = so_ke_tiep(da_cap, nam)
            bd = (so_bat_dau or {}).get((loai, nhom))
            dung = {s for s, n in da_cap if n == nam}
            if cb:
                kh.canh_bao.append(f"{ten_file}: {cb}")
            if bd:
                if dung and bd > max(dung) + 1:
                    kh.canh_bao.append(f"{ten_file}: số bắt đầu {bd} bỏ cách số sau {max(dung)}.")
                tiep = bd
            for m in ds:
                if m.da_co or m.ky.year != nam:
                    continue
                while tiep in dung:
                    kh.canh_bao.append(f"{ten_file}: số {tiep} đã có người, bỏ qua.")
                    tiep += 1
                m.so = tiep
                dung.add(tiep)
                tiep += 1
        cu_so = {s for _, s, _ in co_san}
        trung = sorted(m.so for m in ds if not m.da_co and m.so in cu_so)
        if trung:
            kh.canh_bao.append(f"{ten_file}: số {', '.join(map(str, trung))} đã có ở dòng của năm khác. Công thức "
                               "trong quyết định sẽ lấy dòng đầu tiên, hãy kiểm tra hoặc dùng file của đúng năm.")
        for m in ds:
            m.so_ghi = dang_ghi(m.so, loai, m.ky.year, m.lop.nhom)
        moi = [i for i, m in enumerate(ds) if not m.da_co]
        sua = sorted(dong_cua.items()) if tao_lai else []
        if not moi and not sua:
            if loai == "the44" and can_trang_in(so, min(m.so for m in ds)):     # đủ người rồi, chỉ thiếu trang in
                mo.setdefault(p, (so, None if mau else cu))
                the44.append((so, ds, False, ten_file))
            continue
        mau_dong = cuoi if cuoi >= dau else dau
        kieu = {c: sh.kieu(mau_dong, c) for c in "ABCDEFGHIJKLMNOPQ"}
        dong_ghi = []
        # có dữ liệu cũ phía trên (không phải dòng của chính bộ này) thì chừa một hàng tô đen
        bat_dau = cuoi + 1
        if moi and cuoi >= dau and cuoi not in dong_cua.values():
            _hang_phan_cach(so, sh, bat_dau, loai, chung)
            bat_dau += 1
            truoc = None
        else:                                              # viết tiếp ngay dưới dòng của chính bộ này
            truoc = _dang(sh.gia_tri(cuoi, "E")) if cuoi >= dau else None
        dong_moi = []
        for i in moi:
            if loai == "the44":
                nd_the = _dang(gia_tri[i]["E"])
                if truoc not in (None, nd_the):
                    _hang_phan_cach(so, sh, bat_dau, loai, chung, XAM)
                    bat_dau += 1
                truoc = nd_the
            dong_moi.append((i, bat_dau))
            bat_dau += 1
        for i, r in sua + dong_moi:
            m, v = ds[i], gia_tri[i]
            v["A"] = m.so
            cu_co = i in dong_cua
            if not cu_co and str(sh.gia_tri(r, "B") or "").strip():
                raise RuntimeError(f"{ten_file}: dòng {r} đã có dữ liệu, không ghi đè.")
            # sổ chung đã kẻ sẵn định dạng từng dòng
            k_ = {c: sh.kieu(r, c) or kieu.get(c) for c in "ABCDEFGHIJKLMNOPQ"} if cu_co or chung else kieu
            for c, gt in v.items():
                s_ = k_.get(c)
                if chung and c == "Q":
                    s_ = so.kieu_moi(s_, "dd/mm/yyyy")
                sh.ghi(r, c, gt, s_)
            if loai == "the44":
                sh.ghi(r, "N", m.hv.ho_ten.title(), k_.get("N"), f"PROPER(B{r})")
                sh.ghi(r, "O", chu_ngay_sinh(m.hv.ngay_sinh), k_.get("O"), ct_ngay_sinh(f"C{r}"))
                if m.hv.msnv or cu_co:
                    if not sh.gia_tri(3, COT_MSNV):
                        sh.ghi(3, COT_MSNV, "MSNV", sh.kieu(3, "L"))
                    sh.ghi(r, COT_MSNV, str(m.hv.msnv or "") or None, k_.get("L"))
            dong_ghi.append((r, v))
        mo.setdefault(p, (so, None if mau else cu))
        if loai == "the44":
            the44.append((so, [ds[i] for i in moi] or ds, bool(mau), os.path.basename(p)))
        vua_chu(so, trang, [r for r, _ in dong_ghi])
        for i, r in sua + dong_moi:
            cot = set(TIEU_DE[loai][1])
            if not any(x.msnv for x in bo.hoc_vien):       # cả danh sách không dùng MSNV thì không tính
                cot -= {c for c, t in TIEU_DE[loai][1].items() if t == "msnv"}
            elif chung or loai == "the44":
                cot.add("N" if chung else COT_MSNV)
            so.to_dong(trang, r, _cot_cuoi(loai, chung), so.thieu_o(trang, r, cot))
        kh.ghi_chu.append((p, trang, dong_ghi))
    for so, ds, la_moi, ten_file in the44:                 # in thẻ thẳng từ file này: đủ trang in 1, 2, 3 dòng
        nhac = dung_trang_in(so, min(m.so for m in ds), la_moi)
        if nhac:
            kh.canh_bao.append(f"{ten_file}: {nhac}")
    kh.viec = [(p, so.luu(), cu) for p, (so, cu) in mo.items()]
    return kh


def thuc_hien(kh):
    """Ghi các file đã chuẩn bị, đọc lại so khớp, lỗi thì khôi phục."""
    def kiem(p, du_lieu):
        so = So(du_lieu)
        for trang, dong in [(t, d) for q, t, d in kh.ghi_chu if q == p]:
            sh = so.sheet(trang)
            for r, v in dong:
                if sh.gia_tri(r, "A") != v["A"] or chuan(sh.gia_tri(r, "B")) != chuan(v["B"]):
                    raise RuntimeError(f"Đọc lại {os.path.basename(p)} {trang} dòng {r} không khớp, đã khôi phục.")
    return ghi_nhieu_file(kh.viec, kiem)
