"""Điền mẫu .xlsx có chỗ ghi {BIEN}. Dòng có biến học viên được nhân theo danh sách (docs/HO_SO_TUY_CHON.md)."""
import copy
import posixpath
import re
from datetime import date, datetime

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator

from .vua_chu import vua_chu
from .xlsx_va import So, q

MAU_BIEN = re.compile(r"\{([^{}\n]{1,40})\}")
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PHAY = re.compile(r",(?=(?:[^']*'[^']*')*[^']*$)")      # dấu phẩy ngoài tên sheet đặt trong nháy


class LoiMau(ValueError):
    """Mẫu không điền được; chưa tạo file nào."""


def _o_chu(sh):
    """(dòng, cột, chữ) của các ô chữ không phải công thức."""
    for r in sorted(sh.hang):
        for cot, c in sh._o(r).items():
            if c.find(q("f")) is None and c.get("t") in ("s", "inlineStr", "str"):
                yield r, cot, str(sh.gia_tri(r, cot) or "")


def _rels(so, phan):
    thu_muc, ten = posixpath.split(phan)
    p = posixpath.join(thu_muc, "_rels", ten + ".rels")
    return so.cay(p) if p in so.sua or p in so.z.namelist() else []


def _hinh(so, phan):
    """Các phần hình vẽ của một sheet."""
    for r in _rels(so, phan):
        if r.get("Type").endswith("/drawing"):
            d = r.get("Target")
            yield d.lstrip("/") if d.startswith("/") else posixpath.normpath(posixpath.join("xl/worksheets", d))


def _ngoai_o(so, ten):
    """Chữ nằm ngoài ô (đầu trang, chân trang, hộp chữ): app không điền vào đó."""
    hf = so.sheet(ten).goc.find(q("headerFooter"))
    chu = [e.text or "" for e in hf] if hf is not None else []
    for p in _hinh(so, so.sheets[ten]):
        chu += ["".join(t.text or "" for t in doan.iter(f"{{{A}}}t")) for doan in so.cay(p).iter(f"{{{A}}}p")]
    return [m[0] for s in chu for m in MAU_BIEN.finditer(s)]


def bien_trong_mau(du_lieu):
    """Tên mọi biến ghi trong ô của mẫu."""
    so = So(du_lieu)
    return {m[1] for ten in so.sheets for _, _, s in _o_chu(so.sheet(ten)) for m in MAU_BIEN.finditer(s)}


# ---------- dời tham chiếu khi chèn dòng ----------
def _doi_tham_chieu(ref, dau, cuoi, them, mo_rong):
    """Dời một tham chiếu khi khối dòng dau..cuoi dài thêm `them` dòng.
    mo_rong: vùng kết thúc trong khối (vd SUM của cột danh sách) được kéo dài theo danh sách."""
    truoc, cham, vung = ref.rpartition("!")
    phan = []
    dong_dau = None
    for i, p in enumerate(vung.split(":")):
        m = re.fullmatch(r"(\$?[A-Z]{1,3})?(\$?)(\d+)", p)
        if m:
            r = int(m[3])
            if r > cuoi or (mo_rong and i and dau <= r <= cuoi and dong_dau is not None):
                r += them
            if not i:
                dong_dau = int(m[3])
            p = f"{m[1] or ''}{m[2]}{r}"
        phan.append(p)
    return truoc + cham + ":".join(phan)


def _doi_cong_thuc(ct, trang, cung_sheet, dau, cuoi, them, mo_rong=True):
    """Sửa các tham chiếu trỏ tới sheet `trang`. cung_sheet: tham chiếu không ghi tên sheet cũng tính."""
    tk = Tokenizer("=" + ct)
    for t in tk.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        truoc, cham, _ = t.value.rpartition("!")
        ten = truoc[1:-1].replace("''", "'") if truoc.startswith("'") else truoc
        if (not cham and cung_sheet) or (cham and ten == trang):
            t.value = _doi_tham_chieu(t.value, dau, cuoi, them, mo_rong)
    return "".join(t.value for t in tk.items)


def _tach_cong_thuc_chung(so):
    for ten in so.sheets:
        sh = so.sheet(ten)
        for c in list(sh.data.iter(q("c"))):
            f = c.find(q("f"))
            if f is not None and f.get("t") == "shared" and f.get("ref"):
                sh._tach_cong_thuc(f.get("si"), f.text, c.get("r"))
                for k in ("t", "si", "ref"):
                    f.attrib.pop(k, None)


def _doi_moi_noi(so, trang, dau, cuoi, them):
    """Công thức, tên vùng (kể cả vùng in), định dạng có điều kiện, hình: dời theo phần vừa chèn."""
    for ten in so.sheets:
        sh = so.sheet(ten)
        for c in sh.data.iter(q("c")):
            f = c.find(q("f"))
            if f is not None and f.text:
                r = int(re.search(r"\d+", c.get("r"))[0])
                trong_khoi = ten == trang and dau <= r <= cuoi
                f.text = _doi_cong_thuc(f.text, trang, ten == trang, dau, cuoi, them, not trong_khoi)
    wb = so.cay("xl/workbook.xml")
    for n in wb.iter(q("definedName")):
        if n.text:
            n.text = ",".join(_doi_cong_thuc(x, trang, False, dau, cuoi, them) for x in PHAY.split(n.text))
    goc = so.sheet(trang).goc
    for e in goc.iter(q("conditionalFormatting"), q("dataValidation"), q("hyperlink"), q("autoFilter")):
        for k in ("sqref", "ref"):
            if e.get(k):
                e.set(k, " ".join(_doi_tham_chieu(x, dau, cuoi, them, True) for x in e.get(k).split()))
    for e in goc.iter(q("brk")):
        if e.getparent().tag == q("rowBreaks") and int(e.get("id")) >= cuoi:
            e.set("id", str(int(e.get("id")) + them))
    for p in _hinh(so, so.sheets[trang]):
        for e in so.cay(p).iter(f"{{{XDR}}}from", f"{{{XDR}}}to"):
            r = e.find(f"{{{XDR}}}row")
            if int(r.text) >= cuoi:          # hàng tính từ 0: nằm dưới khối
                r.text = str(int(r.text) + them)


# ---------- nhân khối dòng ----------
def _nhan_khoi(so, ten, dau, cuoi, n):
    """Lặp khối dòng dau..cuoi thành n lần, giữ chữ, định dạng, ô gộp; phần dưới dời xuống."""
    cao = cuoi - dau + 1
    them = cao * (n - 1)
    if not them:
        return
    sh = so.sheet(ten)
    mg = sh.goc.find(q("mergeCells"))
    gop = []
    for m in list(mg) if mg is not None else []:
        a, b = (re.match(r"([A-Z]+)(\d+)", x).groups() for x in m.get("ref").split(":"))
        r1, r2 = int(a[1]), int(b[1])
        if r1 <= cuoi and r2 >= dau and not (r1 >= dau and r2 <= cuoi):
            raise LoiMau(f"Sheet '{ten}': ô gộp {m.get('ref')} vắt qua dòng học viên.")
        gop.append((m, a[0], r1, b[0], r2))
    _doi_moi_noi(so, ten, dau, cuoi, them)

    def dat(e, r):
        e.set("r", str(r))
        for c in e.findall(q("c")):
            c.set("r", re.match(r"[A-Z]+", c.get("r"))[0] + str(r))

    khoi = [(r, sh.hang[r]) for r in range(dau, cuoi + 1) if r in sh.hang]
    duoi = [(r, sh.hang[r]) for r in sorted(sh.hang) if r > cuoi]
    for r, e in duoi:
        dat(e, r + them)
    moc = duoi[0][1] if duoi else None
    for i in range(1, n):
        for r, e in khoi:
            moi = copy.deepcopy(e)
            for c in moi.findall(q("c")):
                f = c.find(q("f"))
                if f is not None and f.text:
                    o = c.get("r")
                    dich = re.match(r"[A-Z]+", o)[0] + str(r + i * cao)
                    f.text = Translator("=" + f.text, origin=o).translate_formula(dich)[1:]
            dat(moi, r + i * cao)
            if moc is None:
                sh.data.append(moi)
            else:
                moc.addprevious(moi)
    for m, c1, r1, c2, r2 in gop:
        if r1 > cuoi:
            m.set("ref", f"{c1}{r1 + them}:{c2}{r2 + them}")
        elif r1 >= dau:
            for i in range(1, n):
                m.getparent().append(m.makeelement(q("mergeCell"), ref=f"{c1}{r1 + i * cao}:{c2}{r2 + i * cao}"))
    if mg is not None:
        mg.set("count", str(len(mg)))
    for e in sh.goc.findall(q("dimension")):
        sh.goc.remove(e)


# ---------- điền ----------
def _chu(v):
    if v is None:
        return ""
    if isinstance(v, (date, datetime)):
        return f"{v:%d/%m/%Y}"
    return str(v)


def _dien_o(sh, r, cot, gia):
    c = sh._o(r)[cot]
    chu = str(sh.gia_tri(r, cot) or "")
    mot = MAU_BIEN.fullmatch(chu)
    if mot:                                   # cả ô là một biến: số giữ dạng số, còn lại ghi chữ
        v = gia[mot[1]]
        so_that = isinstance(v, (int, float)) and not isinstance(v, bool)
        sh.ghi(r, cot, v if so_that else _chu(v), c.get("s"))
        return
    for m in reversed(list(MAU_BIEN.finditer(chu))):    # từ cuối lên để vị trí phía trước không đổi
        sh.thay(r, cot, rf"\A.{{{m.start()}}}({re.escape(m[0])})", _chu(gia[m[1]]))


def dien(du_lieu, chung, hoc_vien=(), bien_hv=()):
    """Trả byte của file đã điền.
    chung: {BIEN: giá trị} dùng cho cả file. hoc_vien: [{BIEN: giá trị}], mỗi người một dict.
    bien_hv: tên các biến học viên; mặc định lấy từ khóa của hoc_vien.
    Mẫu sai hoặc có biến lạ thì ném LoiMau, không điền một phần."""
    so = So(du_lieu)
    hoc_vien = list(hoc_vien)
    bien_hv = set(bien_hv) or {k for h in hoc_vien for k in h}
    biet = set(chung) | bien_hv
    loi, khoi = [], {}
    for ten in so.sheets:
        sh = so.sheet(ten)
        dong = set()
        for r, cot, s in _o_chu(sh):
            for m in MAU_BIEN.finditer(s):
                if m[1] not in biet:
                    loi.append(f"'{ten}' ô {cot}{r}: biến {m[0]} chưa khai")
                elif m[1] in bien_hv:
                    dong.add(r)
        loi += [f"'{ten}': {b} nằm ngoài ô (đầu trang hoặc hộp chữ)" for b in _ngoai_o(so, ten)]
        if dong:
            if max(dong) - min(dong) + 1 != len(dong):
                loi.append(f"'{ten}': các dòng có biến học viên phải liền nhau")
            elif sh.goc.find(q("tableParts")) is not None:
                loi.append(f"'{ten}': chưa nhân được dòng trong bảng (Table); đổi bảng thành vùng thường")
            elif not hoc_vien:
                loi.append(f"'{ten}': không có học viên nào để điền")
            else:
                khoi[ten] = (min(dong), max(dong))
    if loi:
        raise LoiMau("Mẫu chưa điền được:\n" + "\n".join(loi))

    if khoi:
        _tach_cong_thuc_chung(so)
    for ten in so.sheets:
        dau, cuoi = khoi.get(ten, (0, -1))
        cao = cuoi - dau + 1
        if ten in khoi:
            _nhan_khoi(so, ten, dau, cuoi, len(hoc_vien))
        sh = so.sheet(ten)
        for r, cot, s in list(_o_chu(sh)):
            if not MAU_BIEN.search(s):
                continue
            i = (r - dau) // cao if ten in khoi and dau <= r < dau + cao * len(hoc_vien) else None
            gia = chung if i is None else {**chung, **{k: hoc_vien[i].get(k) for k in bien_hv}}
            _dien_o(sh, r, cot, gia)
        if ten in khoi:
            vua_chu(so, ten, range(dau - 1, dau + cao * len(hoc_vien)))
            sh = so.sheet(ten)
            mau = So(du_lieu).sheet(ten)
            cot_bien = {}                                  # dòng trong khối -> cột có biến học viên
            for r, c, s in _o_chu(mau):
                if dau <= r <= cuoi and any(m[1] in bien_hv for m in MAU_BIEN.finditer(s)):
                    cot_bien.setdefault(r - dau, []).append(c)
            for i in range(len(hoc_vien)):
                dong = range(dau + i * cao, dau + (i + 1) * cao)
                if any(so.thieu_o(ten, dong[0] + k, cs) for k, cs in cot_bien.items()):
                    for r in dong:
                        so.to_dong(ten, r, max(sh._o(r), key=lambda c: (len(c), c)), True)
    if any(so.sheet(t).data.find(f".//{q('f')}") is not None for t in so.sheets):
        so.tinh_lai_khi_mo()
    so.don_chuoi()
    return so.luu()
