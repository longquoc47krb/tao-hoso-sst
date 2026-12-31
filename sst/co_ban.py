"""Kiểu dữ liệu và hàm dùng chung."""
import json, os, re, unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta

LOAI = ("Lần đầu", "Định kỳ", "Huấn luyện lại")
NGHI_DINH = ("44", "25", "62", "SCC")


def tai_cau_hinh(duong_dan=None):
    duong_dan = duong_dan or os.path.join(os.path.dirname(__file__), "..", "cau_hinh.json")
    with open(duong_dan, encoding="utf-8") as f:
        return json.load(f)


def chuan(s):
    """Chuỗi NFC, gộp khoảng trắng."""
    if s is None:
        return ""
    return " ".join(unicodedata.normalize("NFC", str(s)).split())


def khoa(s):
    """Khóa so sánh: chữ thường, bỏ dấu."""
    s = unicodedata.normalize("NFD", chuan(s).lower().replace("đ", "d"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def doc_cccd(v):
    """Số CCCD/CMND/hộ chiếu đầy đủ, dạng chữ (đã bỏ khoảng trắng, dấu chấm, gạch).
    Ô để dạng số bị Excel cắt số 0 đầu thì bù lại: CCCD 12 số, CMND 9 số."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = re.sub(r"[\s.\-]", "", str(v))
    if isinstance(v, int):
        if len(s) in (10, 11):
            s = s.zfill(12)
        elif len(s) == 8:
            s = s.zfill(9)
    return s


def doc_ngay(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    m = re.fullmatch(r"\s*(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})\s*", str(v or ""))
    if not m:
        return None
    try:
        return date(int(m[3]), int(m[2]), int(m[1]))
    except ValueError:
        return None


def khoa_nguoi(h):
    """Hai dòng là cùng một học viên khi trùng CẢ họ tên và năm sinh; thiếu năm sinh thì không gộp với ai."""
    nam = getattr(h.ngay_sinh, "year", h.ngay_sinh)
    return (khoa(h.ho_ten), nam) if h.ho_ten and nam else ("", h.stt)


def doc_ngay_sinh(v):
    """Ngày sinh đầy đủ (date) hoặc chỉ năm sinh (int). None nếu trống/sai. Năm 2 số thì không đoán."""
    if isinstance(v, str):               # "'1990", "Năm 1990", "SN: 1990", "1990.", "12 / 05 / 1990"
        v = re.sub(r"^['’\s]*(?:(?:năm sinh|năm|sn|ns)\s*[:.]?\s*)?|[\s.,]+$", "", chuan(v), flags=re.I)
        v = re.sub(r"\s*([/.\-])\s*", r"\1", v)
    d = doc_ngay(v)
    if d:
        if d.year == 1905:          # gõ năm (vd 1989) vào ô định dạng ngày
            so = (d - date(1899, 12, 30)).days
            if 1900 <= so <= 2100:
                return so
        return d
    s = chuan(v)
    if isinstance(v, float) and v.is_integer():
        s = str(int(v))
    return int(s) if re.fullmatch(r"(19|20)\d\d", s) else None


def bao_ngay_sinh_la(bo, ten, v, sheet, dong):
    """Ô ngày sinh có chữ mà không đọc được: nhắc, không tự đoán."""
    if chuan(v) and not doc_ngay_sinh(v):
        bo.bao("canhbao", f"{ten}: ngày sinh '{chuan(v)}' không đọc được, đang để trống.", sheet, dong,
               "Ghi dd/mm/yyyy hoặc năm đủ 4 số")


def chu_ngay_sinh(v):
    """Ngày sinh luôn ghi dạng chữ: đủ ngày thì dd/mm/yyyy, chỉ có năm thì giữ năm."""
    if not v:
        return ""
    return str(v) if isinstance(v, int) else f"{v:%d/%m/%Y}"


def ct_ngay_sinh(o):
    """Công thức lấy ngày sinh từ ô o: ô chữ giữ nguyên, ô cũ dạng ngày hoặc số năm thì đổi ra chữ."""
    return f'IF(ISTEXT({o}),{o},IF(LEN({o})<=4,{o}&"",TEXT({o},"dd/mm/yyyy")))'


def chu_ho_ten(v):
    """Họ tên viết hoa chữ cái đầu mỗi từ."""
    return chuan(v).title()


def chu_cong_ty(v):
    """Tên công ty luôn viết hoa."""
    return chuan(v).upper()


def doc_cac_ngay(v):
    """'14,15,17/12/2026', '30/11,01/12/2026', '14-16/12/2026', '29, 30/11 và 02/12/2026'.
    Khoảng viết bằng '-' không tính Chủ nhật ở giữa; viết 'đến' thì tính đủ.
    Trả danh sách ngày tăng dần; None nếu viết sai."""
    if isinstance(v, (date, datetime)):
        return [doc_ngay(v)]
    s = chuan(v).lower().replace("–", "-").replace("—", "-")
    s = re.sub(r"\s*(và|;|&)\s*", ",", s)
    s = re.sub(r"\s*(đến)\s*", "~", s).replace(" ", "")
    if not s:
        return []
    phan = [p for p in s.split(",") if p]
    thang = nam = None
    ket_qua = []
    for p in reversed(phan):
        dau = re.split("[-~]", p)
        if len(dau) > 2:
            return None
        cac = []
        for d in reversed(dau):
            m = re.fullmatch(r"(\d{1,2})(?:/(\d{1,2}))?(?:/(\d{4}))?", d)
            if not m:
                return None
            ng = int(m[1])
            if m[2]:
                th_moi = int(m[2])
                if m[3]:
                    nam = int(m[3])
                elif thang is not None and th_moi > thang:
                    nam -= 1          # 31/12,02/01/2027
                thang = th_moi
            if thang is None or nam is None:
                return None
            try:
                cac.append(date(nam, thang, ng))
            except ValueError:
                return None
        cac.reverse()
        if len(cac) == 2:
            a, b = cac
            if b < a or (b - a).days > 62:
                return None
            giua = (a + timedelta(i) for i in range(1, (b - a).days))
            cac = sorted({a, b, *(d for d in giua if "~" in p or d.weekday() != 6)})
        ket_qua.extend(cac)
    return sorted(set(ket_qua))


def doc_gio(v):
    if isinstance(v, datetime):
        return v.time()
    if isinstance(v, time):
        return v
    if isinstance(v, float) and 0 <= v < 1:
        p = round(v * 1440)
        return time(p // 60, p % 60)
    m = re.fullmatch(r"\s*(\d{1,2})\s*(?:[:hg]\s*(\d{2})?)?\s*", str(v if v is not None else "").lower())
    if not m or int(m[1]) > 23 or int(m[2] or 0) > 59:
        return None
    return time(int(m[1]), int(m[2] or 0))


@dataclass
class Loi:
    muc: str            # 'loi' (chặn) | 'canhbao'
    thong_bao: str
    sheet: str = ""
    dong: int = 0
    cach_sua: str = ""

    def __str__(self):
        o = f"[{self.sheet} dòng {self.dong}] " if self.dong else (f"[{self.sheet}] " if self.sheet else "")
        return o + self.thong_bao + (f" → {self.cach_sua}" if self.cach_sua else "")


@dataclass
class HocVien:
    stt: int
    ho_ten: str
    ngay_sinh: object = None       # date, hoặc int nếu chỉ có năm sinh
    gioi_tinh: str = ""
    cccd: str = ""
    quoc_tich: str = "Việt Nam"
    chuc_vu: str = ""
    don_vi: str = ""
    msnv: str = ""
    lop: list = field(default_factory=list)
    bac_dien: str = ""
    vi_tri: str = ""
    dong: int = 0
    cty: str = ""                  # công ty của người này khi danh sách gộp nhiều công ty


@dataclass
class LopHoc:
    ma: str
    nghi_dinh: str = "44"
    nhom: int = 0
    noi_dung: str = ""
    ngay: list = field(default_factory=list)      # chỉ dùng khi không có buổi học
    ngay_ky: date = None
    giang_vien: list = field(default_factory=list)
    loai: str = "Lần đầu"
    doi_tuong_scc: str = ""
    mau_scc: str = "Ban đầu"
    tach: str = ""                 # mã lớp gốc nếu là lớp tách; mỗi lớp tách có sheet riêng
    dong: int = 0


@dataclass
class BuoiHoc:
    ngay: date
    tu: time
    den: time
    nghi: int = 0                  # phút
    lop: list = field(default_factory=list)
    giang_vien: str = ""
    vang: set = field(default_factory=set)        # STT học viên vắng
    hoc_chung: str = ""            # công ty học chung
    trang_thai: str = "Dự kiến"    # Dự kiến | Đã học | Hủy
    dong: int = 0

    @property
    def so_gio(self):
        phut = (self.den.hour * 60 + self.den.minute) - (self.tu.hour * 60 + self.tu.minute)
        return max(0, phut - self.nghi) / 60

    def da_ket_thuc(self, luc):
        return datetime.combine(self.ngay, self.den) <= luc

    def giao(self, k):
        return self.ngay == k.ngay and self.tu < k.den and k.tu < self.den


@dataclass
class BoDuLieu:
    cong_ty: str = ""
    dia_chi: str = ""
    gct: str = ""
    so_qd: dict = field(default_factory=dict)     # nghị định -> (số thứ tự, ngày)
    phu_trach: str = ""
    gio_chung: float = 8
    lop: list = field(default_factory=list)
    hoc_vien: list = field(default_factory=list)
    buoi: list = field(default_factory=list)
    loi: list = field(default_factory=list)
    dia_chi_ct: dict = field(default_factory=dict)  # khóa tên công ty -> địa chỉ ghi ở sheet của công ty đó

    def tim_lop(self, ma):
        return next((l for l in self.lop if l.ma == ma), None)

    def bao(self, muc, thong_bao, sheet="", dong=0, cach_sua=""):
        self.loi.append(Loi(muc, thong_bao, sheet, dong, cach_sua))
