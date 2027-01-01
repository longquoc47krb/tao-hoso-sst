"""Sổ cấp số cộng dồn của loại hồ sơ tùy chọn, mỗi loại mỗi năm một file (docs/HO_SO_TUY_CHON.md).

Vị trí cột đọc từ dòng {BIEN} của mẫu sổ. Số lớn nhất trong sổ là nguồn đúng."""
import os
import re
from dataclasses import dataclass, field

from openpyxl.formula.translate import Translator

from .co_ban import chuan, doc_cac_ngay, doc_ngay_sinh
from .dien_bien import MAU_BIEN, LoiMau, _chu, _dien_o, _o_chu
from .ghi_du_lieu import _dang, _tu_so
from .vua_chu import vua_chu
from .xlsx_va import So, q

# cột nhận dạng một dòng (không cấp số mới cho người đã có); công ty là TEN_CONG_TY hoặc DON_VI
NHAN = ("HO_TEN", "NGAY_SINH", "NGAY_HOC")


def duong_dan_so(goc, ma, loai, nam):
    """File sổ của năm. Đã có ở một thư mục 'HO SO ...' cạnh goc thì dùng lại, kể cả khi loại đã đổi tên."""
    cha = os.path.dirname(os.path.normpath(goc))
    ten = f"So cap so {ma}.{nam}.xlsx"
    co = [os.path.join(cha, d, ten) for d in sorted(os.listdir(cha))
          if d.upper().startswith("HO SO ") and os.path.isfile(os.path.join(cha, d, ten))]
    if len(co) > 1:
        raise ValueError(f"Có {len(co)} file '{ten}' ở các thư mục khác nhau. Chỉ giữ một file rồi thử lại.")
    thu_muc = " ".join(re.sub(r'[\\/:*?"<>|.]', " ", chuan(loai["ten"])).split())
    return co[0] if co else os.path.join(cha, f"HO SO {thu_muc}", ten)


# ---------- dạng số ----------
def viet_so(loai, ma, so, nam, nhom):
    return (loai["dang_so"].replace("{STT}", str(so)).replace("{MA}", ma)
            .replace("{NAM}", str(nam)).replace("{NHOM}", str(nhom)))


def _mau_so(loai, ma):
    nhom = "|".join(map(re.escape, sorted(loai["nhom"], key=len, reverse=True)))
    thay = {"STT": r"(?P<so>\d+)", "MA": re.escape(ma), "NAM": r"(?P<nam>\d{4})", "NHOM": f"(?P<nhom>{nhom})"}
    ra, da = "", set()
    for i, p in enumerate(re.split(r"\{(STT|MA|NAM|NHOM)\}", loai["dang_so"])):
        if not i % 2:
            ra += re.escape(p)
        else:                                        # lặp lại cùng biến thì phải cùng giá trị
            ten = {"STT": "so", "NAM": "nam", "NHOM": "nhom"}.get(p)
            ra += f"(?P={ten})" if ten and p in da else thay[p]
            da.add(p)
    return re.compile(ra)


# ---------- mẫu sổ ----------
@dataclass
class MauSo:
    trang: str
    dong: int                    # dòng {BIEN}
    o: dict                      # cột -> chữ có biến
    hang: dict                   # cột -> (chữ hoặc số cố định, công thức)
    cot: dict                    # biến đứng một mình trong ô -> cột


def doc_mau(du_lieu, loai):
    """Đọc và kiểm tra mẫu sổ. Trả (So, MauSo)."""
    so = So(du_lieu)
    cot_hv = {"HO_TEN", "SO_CAP"}
    trang = [(t, r) for t in so.sheets for r in sorted({
        r for r, _, s in _o_chu(so.sheet(t)) if cot_hv & {m[1] for m in MAU_BIEN.finditer(s)}})]
    if len(trang) != 1 or trang[0][1] < 2:
        raise LoiMau("Mẫu sổ cần đúng một dòng có {HO_TEN}, {SO_CAP}, nằm dưới dòng tiêu đề.")
    ten, dong = trang[0]
    sh = so.sheet(ten)
    o, hang, cot = {}, {}, {}
    for c, el in sh._o(dong).items():
        f = el.find(q("f"))
        if f is not None:
            if f.get("t") == "shared":
                raise LoiMau(f"Mẫu sổ ô {c}{dong}: viết công thức riêng cho ô này (không kéo từ ô khác).")
            hang[c] = (None, f.text)
            continue
        s = sh.gia_tri(dong, c)
        if MAU_BIEN.search(str(s or "")):
            o[c] = str(s)
            m = MAU_BIEN.fullmatch(str(s))
            if m:
                cot[m[1]] = c
        elif s is not None:
            hang[c] = (s, None)
    can = ["SO_CAP", *NHAN, "SO_QD"] + (["NHOM"] if len(loai["nhom"]) > 1 else [])
    thieu = ["{%s}" % b for b in can if b not in cot]
    if not {"TEN_CONG_TY", "DON_VI"} & set(cot):
        thieu.append("{TEN_CONG_TY} hoặc {DON_VI}")
    if thieu:
        raise LoiMau(f"Mẫu sổ dòng {dong} thiếu ô chỉ chứa: " + ", ".join(thieu))
    for r in sorted(sh.hang):
        if r > dong and any(sh.gia_tri(r, c) is not None or el.find(q("f")) is not None
                            for c, el in sh._o(r).items()):
            raise LoiMau(f"Mẫu sổ: dưới dòng {dong} không được có chữ hay công thức (dòng {r}).")
    return so, MauSo(ten, dong, o, hang, cot)


def _tieu_de(so, mau, chung):
    """Điền biến ở phần đầu sổ (ngoài dòng học viên)."""
    for ten in so.sheets:
        sh = so.sheet(ten)
        for r, c, s in list(_o_chu(sh)):
            if not MAU_BIEN.search(s) or (ten, r) == (mau.trang, mau.dong):
                continue
            la = [m[0] for m in MAU_BIEN.finditer(s) if m[1] not in chung]
            if la:
                raise LoiMau(f"Mẫu sổ '{ten}' ô {c}{r}: đầu sổ dùng chung nhiều công ty, không điền được "
                             + ", ".join(la))
            _dien_o(sh, r, c, chung)


# ---------- so khớp ----------
def _cung(cot, a, b):
    doc = {"NGAY_SINH": doc_ngay_sinh, "NGAY_HOC": doc_cac_ngay}.get(cot)
    if doc:
        da, db = doc(_tu_so(a)), doc(_tu_so(b))
        if da and db:
            return da == db
    return _dang(a) == _dang(b)


@dataclass
class KeHoachSo:
    duong_dan: str
    viec: list = field(default_factory=list)     # [(đường dẫn, byte mới, byte cũ)] cho ghi_nhieu_file
    so: list = field(default_factory=list)       # theo thứ tự học viên: {SO, SO_CAP, da_co}
    canh_bao: list = field(default_factory=list)
    trang: str = ""
    ghi: list = field(default_factory=list)      # [(dòng, {cột: giá trị})] để đọc lại


def chuan_bi(duong_dan, mau_so, ma, loai, nam, hoc_vien, so_bat_dau=None, tao_lai=False):
    """Cấp số và dựng sổ mới trong bộ nhớ; chưa đổi file nào.
    mau_so: byte mẫu sổ. hoc_vien: [{BIEN: giá trị}] đủ mọi biến của một dòng, trừ SO_CAP.
    so_bat_dau: {nhóm (hoặc '' khi chuỗi chung): số}. tao_lai: sửa dòng đã có theo dữ liệu mới, giữ số."""
    so_mau, mau = doc_mau(mau_so, loai)
    chung = {"NAM": nam, "MA": ma, "TEN_LOAI": loai["ten"],
             **{b["ten"]: b.get("gia_tri", "") for b in loai.get("bien") or () if b["nguon"] == "co_dinh"}}
    thieu = {m[1] for s in mau.o.values() for m in MAU_BIEN.finditer(s)} - {"SO_CAP"} - set(chung)
    thieu = sorted(b for b in thieu if any(b not in h for h in hoc_vien))
    if thieu:
        raise LoiMau("Mẫu sổ có biến chưa khai: " + ", ".join("{%s}" % b for b in thieu))
    _tieu_de(so_mau, mau, chung)
    kh = KeHoachSo(duong_dan, trang=mau.trang)
    ten_file = os.path.basename(duong_dan)
    cu = None
    if os.path.exists(duong_dan):
        with open(duong_dan, "rb") as f:
            cu = f.read()
        so = So(cu)
        if mau.trang not in so.sheets:
            raise ValueError(f"{ten_file}: không có sheet '{mau.trang}'. App chưa ghi gì.")
        dau_de, sh = so_mau.sheet(mau.trang), so.sheet(mau.trang)
        for c in mau.o:
            if chuan(dau_de.gia_tri(mau.dong - 1, c)) != chuan(sh.gia_tri(mau.dong - 1, c)):
                raise ValueError(f"{ten_file}: tiêu đề cột {c} dòng {mau.dong - 1} khác mẫu sổ. "
                                 "Kiểm tra lại file, app chưa ghi gì.")
    else:
        so = so_mau
    sh = so.sheet(mau.trang)

    # các dòng đã có trong sổ
    cong_ty = [b for b in ("TEN_CONG_TY", "DON_VI") if b in mau.cot]
    nhan = [*NHAN, *cong_ty] + (["NHOM"] if "NHOM" in mau.cot else [])
    doc_so = _mau_so(loai, ma)
    theo_nhom = loai["chuoi_so"] == "nhom"
    co_san, cuoi, da_dung = {}, mau.dong - 1, {}
    for r in sorted(k for k in sh.hang if k >= mau.dong) if cu is not None else ():
        chu = chuan(sh.gia_tri(r, mau.cot["SO_CAP"]))
        ten = chuan(sh.gia_tri(r, mau.cot["HO_TEN"]))
        if not chu and not ten:
            continue
        cuoi = r
        so_cu = nhom = None
        if chu:
            m = doc_so.fullmatch(chu)
            if not m:
                raise ValueError(f"{ten_file} dòng {r}: số '{chu}' không đúng dạng {loai['dang_so']}. "
                                 "App không đoán, hãy sửa lại rồi thử.")
            if m.groupdict().get("nam") not in (None, str(nam)):
                kh.canh_bao.append(f"{ten_file} dòng {r}: số '{chu}' không phải của năm {nam}.")
            else:
                so_cu = int(m["so"])
                nhom = (m.groupdict().get("nhom") or chuan(sh.gia_tri(r, mau.cot.get("NHOM", "A")))) \
                    if theo_nhom else ""
                if so_cu in da_dung.setdefault(nhom, set()):
                    kh.canh_bao.append(f"{ten_file}: số {chu} xuất hiện hai lần.")
                da_dung[nhom].add(so_cu)
        if ten:
            co_san[r] = (so_cu, chu)

    khop = lambda r, h, b: _cung(b, sh.gia_tri(r, mau.cot[b]), h.get(b))
    dong_cua = {}                                        # thứ tự học viên -> dòng cũ
    for i, h in enumerate(hoc_vien):
        if any(all(_cung(b, k.get(b), h.get(b)) for b in nhan) for k in hoc_vien[:i]):
            raise ValueError(f"{h.get('HO_TEN')}: có hai dòng giống hệt nhau trong danh sách.")
        for r, (so_cu, _) in co_san.items():
            if so_cu is not None and r not in dong_cua.values() and all(khop(r, h, b) for b in nhan):
                dong_cua[i] = r
                break
    if tao_lai:                                          # sửa sai một thông tin vẫn giữ số cũ
        cung_qd = lambda r, h: all(khop(r, h, b) for b in ["SO_QD", *cong_ty])
        ung = {i: [r for r, (so_cu, _) in co_san.items() if so_cu is not None and r not in dong_cua.values()
                   and cung_qd(r, h) and sum(not khop(r, h, b) for b in nhan) == 1]
               for i, h in enumerate(hoc_vien) if i not in dong_cua}
        tat_ca = [r for rs in ung.values() for r in rs]
        for i, rs in ung.items():
            if len(rs) == 1 and tat_ca.count(rs[0]) == 1:
                dong_cua[i] = rs[0]
                kh.canh_bao.append(f"{ten_file}: số {co_san[rs[0]][1]} được sửa lại theo dữ liệu mới "
                                   f"({chuan(sh.gia_tri(rs[0], mau.cot['HO_TEN']))} → {hoc_vien[i]['HO_TEN']}).")
        for r, (_, chu) in co_san.items():
            if r not in dong_cua.values() and any(cung_qd(r, h) for h in hoc_vien):
                kh.canh_bao.append(f"{ten_file}: số {chu} cùng công ty và số quyết định nhưng không khớp ai "
                                   "trong danh sách mới. App giữ nguyên, hãy kiểm tra.")

    # cấp số
    tiep = {}
    for i, h in enumerate(hoc_vien):
        nhom = chuan(h.get("NHOM"))
        if nhom not in loai["nhom"] and (len(loai["nhom"]) > 1 or "{NHOM}" in loai["dang_so"]):
            raise ValueError(f"{h.get('HO_TEN')}: nhóm '{nhom}' chưa khai trong loại {loai['ten']}.")
        if i in dong_cua:
            so_cu, chu = co_san[dong_cua[i]]
            kh.so.append({"SO": so_cu, "SO_CAP": chu, "da_co": True})
            continue
        k = nhom if theo_nhom else ""
        dung = da_dung.setdefault(k, set())
        if k not in tiep:
            lon = max(dung, default=0)
            bd = (so_bat_dau or {}).get(k)
            if bd and dung and bd > lon + 1:
                kh.canh_bao.append(f"{ten_file}: số bắt đầu {bd} bỏ cách số sau {lon}.")
            tiep[k] = bd or lon + 1
        while tiep[k] in dung:
            kh.canh_bao.append(f"{ten_file}: số {tiep[k]} đã có người, bỏ qua.")
            tiep[k] += 1
        dung.add(tiep[k])
        kh.so.append({"SO": tiep[k], "SO_CAP": viet_so(loai, ma, tiep[k], nam, nhom), "da_co": False})
        tiep[k] += 1

    # ghi dòng: người mới viết tiếp xuống dưới, tạo lại thì sửa đúng dòng cũ
    viec = sorted((r, i) for i, r in dong_cua.items()) if tao_lai else []
    for i in range(len(hoc_vien)):
        if i not in dong_cua:
            cuoi += 1
            if str(sh.gia_tri(cuoi, mau.cot["HO_TEN"]) or "").strip() and cu is not None:
                raise RuntimeError(f"{ten_file}: dòng {cuoi} đã có dữ liệu, không ghi đè.")
            viec.append((cuoi, i))
    if not viec:
        return kh
    dong_mau = so_mau.sheet(mau.trang) if cu is None else sh
    kieu = {c: dong_mau.kieu(mau.dong, c) for c in dong_mau._o(mau.dong)}
    cao = dong_mau.hang[mau.dong].get("ht") if mau.dong in dong_mau.hang else None
    mg = sh.goc.find(q("mergeCells"))
    gop = [(a[0], b[0]) for a, b in (
        [re.match(r"([A-Z]+)(\d+)", x).groups() for x in m.get("ref").split(":")]
        for m in (mg if mg is not None else ())) if a[1] == b[1] == str(mau.dong)]
    for r, i in viec:
        gia = {**chung, **hoc_vien[i], "SO_CAP": kh.so[i]["SO_CAP"]}
        dong = {}
        for c, s in mau.o.items():
            m = MAU_BIEN.fullmatch(s)
            v = gia[m[1]] if m else MAU_BIEN.sub(lambda x: _chu(gia[x[1]]), s)
            dong[c] = v if isinstance(v, int) else _chu(v)
        for c in sorted(set(kieu) | set(dong) | set(mau.hang), key=lambda c: (len(c), c)):
            v, f = mau.hang.get(c, (dong.get(c), None))
            if f:
                f = Translator("=" + f, origin=f"{c}{mau.dong}").translate_formula(f"{c}{r}")[1:]
            sh.ghi(r, c, v, sh.kieu(r, c) or kieu.get(c), f)
        if cao:
            so.cao_dong(mau.trang, r, cao)
        if r != mau.dong and mg is not None:
            for c1, c2 in gop:
                ref = f"{c1}{r}:{c2}{r}"
                if not any(m.get("ref") == ref for m in mg):
                    mg.append(mg.makeelement(q("mergeCell"), ref=ref))
                    mg.set("count", str(len(mg)))
        kh.ghi.append((r, {c: dong[c] for c in (mau.cot["SO_CAP"], mau.cot["HO_TEN"])}))
    vua_chu(so, mau.trang, [r for r, _ in kh.ghi])
    cot_cuoi = max(set(mau.o) | set(mau.hang), key=lambda c: (len(c), c))
    for r, _ in viec:
        so.to_dong(mau.trang, r, cot_cuoi, so.thieu_o(mau.trang, r, mau.o))
    wb = so.cay("xl/workbook.xml")
    vt = str([x.get("name") for x in wb.find(q("sheets"))].index(mau.trang))
    if any(n.get("name") == "_xlnm.Print_Area" and n.get("localSheetId") == vt for n in wb.iter(q("definedName"))):
        so.vung_in_theo_noi_dung(mau.trang)
    if any(so.sheet(t).data.find(f".//{q('f')}") is not None for t in so.sheets):
        so.tinh_lai_khi_mo()
    so.don_chuoi()
    kh.viec = [(duong_dan, so.luu(), cu)]
    return kh


def kiem_lai(kh, du_lieu):
    """Đọc lại sổ vừa ghi; dùng trong kiem_tra_lai của ghi_nhieu_file."""
    sh = So(du_lieu).sheet(kh.trang)
    for r, dong in kh.ghi:
        for c, v in dong.items():
            if chuan(sh.gia_tri(r, c)) != chuan(v):
                raise RuntimeError(f"Đọc lại {os.path.basename(kh.duong_dan)} dòng {r} không khớp, đã khôi phục.")
