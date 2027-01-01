"""Sửa đúng ô cần sửa ngay trong XML của file .xlsx.

Không dùng openpyxl để lưu file cũ vì làm mất hình, hộp chữ và liên kết (mục 4.5)."""
import copy
import io
import posixpath
import re
import zipfile
from datetime import date, datetime
from urllib.parse import quote

from lxml import etree
from openpyxl.formula.translate import Translator

from .co_ban import khoa

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def q(t):
    return f"{{{NS}}}{t}"


VANG = "FFFFFF00"
PHONG = "Times New Roman"
# không đổi: font ký hiệu, và font bảng mã cũ (.Vn, VNI) vì đổi font thì chữ thành ký tự rác
GIU_PHONG = re.compile(r"(?i)\.vn|vni|vn-|symbol$|wingdings|webdings|marlett|mt extra")


def _doi_phong(ten, xml):
    """Mọi chữ trong một phần của file .xlsx dùng Times New Roman."""
    doi = lambda m: m[0] if not m[2] or m[2].startswith("+") or GIU_PHONG.match(m[2]) else m[1] + PHONG + m[3]
    s = xml.decode("utf-8")
    s = re.sub(r'(<(?:\w+:)?(?:name|rFont) val=")([^"]*)(")', doi, s)
    s = re.sub(r'(<a:(?:latin|ea|cs|sym) typeface=")([^"]*)(")', doi, s)
    # đầu trang, chân trang: &"Arial,Bold". Chỉ trong headerFooter, vì công thức cũng có &"..."
    s = re.sub(r"<(?:\w+:)?headerFooter\b.*?</(?:\w+:)?headerFooter>",
               lambda k: re.sub(r'(&amp;(?:"|&quot;))(?!-)([^",&]+)((?:,[^"&]*)?(?:"|&quot;))', doi, k[0]),
               s, flags=re.S)
    if ten == "xl/styles.xml":                      # kiểu chữ không ghi tên font (file do openpyxl tạo)
        def them(m):
            than, t = m[2] or "", m[1] or ""           # tiền tố namespace
            return m[0] if re.search(r"<(?:\w+:)?name\b", than) else \
                f'<{t}font>{than}<{t}name val="{PHONG}"/></{t}font>'
        s = re.sub(r"<(?:\w+:)?fonts\b.*?</(?:\w+:)?fonts>",
                   lambda k: re.sub(r"<(\w+:)?font(?:\s*/>|>(.*?)</(?:\w+:)?font>)", them, k[0], flags=re.S),
                   s, flags=re.S)
    return s.encode("utf-8")


def _co_chu(ten):
    return ten.startswith("xl/") and ten.endswith(".xml") and "externalLink" not in ten


def doi_phong_file(duong_dan):
    """Đổi font cho file vừa tạo bằng openpyxl."""
    with open(duong_dan, "rb") as f:
        b = So(f.read()).luu()
    with open(duong_dan, "wb") as f:
        f.write(b)


def so_cot(chu):
    n = 0
    for c in chu:
        n = n * 26 + ord(c) - 64
    return n


def chu_cot(n):
    return (chu_cot((n - 1) // 26) if n > 26 else "") + chr(65 + (n - 1) % 26)


def _duong_lien_ket(p):
    """Đường dẫn liên kết ngoài theo cách Excel ghi: chỉ mã hóa ký tự ASCII đặc biệt, chữ có dấu để nguyên.
    Mã hóa cả chữ có dấu (%C3%94...) thì Excel đọc nguyên văn thành tên file và không tìm thấy."""
    if re.match(r"[A-Za-z]:|//", p):              # khác ổ đĩa: Excel cần đường dẫn đầy đủ
        o, con = ("file:///" + p[:2], p[2:]) if p[1] == ":" else ("file:", p)
        return o + _duong_lien_ket(con).replace("/", "\\")
    return "".join(c if ord(c) > 127 else quote(c, safe="/.()-_,!'") for c in p)


class So:
    giu_phong = False           # True: giữ nguyên phông chữ của file

    def __init__(self, du_lieu):
        self.z = zipfile.ZipFile(io.BytesIO(du_lieu))
        self.sua = {}           # tên phần -> cây XML đã mở
        self.bo_calc = False
        self.bo = set()         # phần bị bỏ khỏi file
        self.dem = 0
        self.da_to = {}         # (style gốc, tô hay bỏ) -> style mới
        self.co_danh_sach = set()   # phần sheet có danh sách học viên, cần đặt vùng in
        self.dong_ds = {}           # phần sheet -> các dòng danh sách vừa dựng
        wb = etree.fromstring(self.z.read("xl/workbook.xml"))
        rels = etree.fromstring(self.z.read("xl/_rels/workbook.xml.rels"))
        dich = {r.get("Id"): r.get("Target") for r in rels}
        self.sheets = {}
        for s in wb.iter(q("sheet")):
            t = dich[s.get(f"{{{R}}}id")]
            self.sheets[s.get("name")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath("xl/" + t)
        self.chuoi = []
        if "xl/sharedStrings.xml" in self.z.namelist():
            for si in etree.fromstring(self.z.read("xl/sharedStrings.xml")).findall(q("si")):
                self.chuoi.append("".join(t.text or "" for t in si.iter(q("t"))
                                          if t.getparent().tag != q("rPh")))

    CT = "http://schemas.openxmlformats.org/package/2006/content-types"
    PR = "http://schemas.openxmlformats.org/package/2006/relationships"

    def _cay_goi(self):
        return (self.cay("xl/workbook.xml"), self.cay("xl/_rels/workbook.xml.rels"),
                self.cay("[Content_Types].xml"))

    def _them_loai(self, phan, loai):
        etree.SubElement(self.cay("[Content_Types].xml"), f"{{{self.CT}}}Override",
                         PartName="/" + phan, ContentType=loai)

    def xoa_sheet(self, ten):
        wb, rels, ct = self._cay_goi()
        ds = wb.find(q("sheets"))
        vi_tri = [s.get("name") for s in ds].index(ten)
        rid = ds[vi_tri].get(f"{{{R}}}id")
        ds.remove(ds[vi_tri])
        for r in list(rels):
            if r.get("Id") == rid:
                rels.remove(r)
        phan = self.sheets.pop(ten)
        for o in list(ct):
            if o.get("PartName") == "/" + phan:
                ct.remove(o)
        self.bo.add(phan)
        self.bo.add(phan.replace("worksheets/", "worksheets/_rels/") + ".rels")
        for n in list(wb.iter(q("definedName"))):
            i = n.get("localSheetId")
            if (i is not None and int(i) == vi_tri) or (i is None and ten in (n.text or "")):
                n.getparent().remove(n)
            elif i is not None and int(i) > vi_tri:
                n.set("localSheetId", str(int(i) - 1))
        for v in wb.iter(q("workbookView")):
            v.set("activeTab", "0")
            v.attrib.pop("firstSheet", None)
        self.bo_calc = True

    def doi_ten(self, cu, moi):
        """Đổi tên sheet, kể cả công thức và vùng in đang trỏ tới tên cũ (tên có khoảng trắng nên luôn đặt trong nháy)."""
        wb = self.cay("xl/workbook.xml")
        next(s for s in wb.iter(q("sheet")) if s.get("name") == cu).set("name", moi)
        self.sheets = {moi if t == cu else t: p for t, p in self.sheets.items()}
        tu, sang = ("'" + t.replace("'", "''") + "'!" for t in (cu, moi))
        for e in [*wb.iter(q("definedName")),
                  *(f for p in self.sheets.values() for f in self.cay(p).iter(q("f")))]:
            if e.text and tu in e.text:
                e.text = e.text.replace(tu, sang)

    def nhan_sheet(self, nguon, moi):
        """Nhân đôi một sheet (kể cả hình vẽ), đặt ngay sau sheet nguồn."""
        wb, rels, _ = self._cay_goi()
        phan = self.sheets[nguon]
        da_co = set(self.z.namelist()) | set(self.sua)
        ma_da_co = {r.get("Id") for r in rels}
        self.dem += 1
        while f"rIdApp{self.dem}" in ma_da_co or any(x.endswith(f"/app{self.dem}.xml") for x in da_co):
            self.dem += 1
        phan_moi = f"xl/worksheets/app{self.dem}.xml"
        goc = copy.deepcopy(self.cay(phan))
        rels_cu = phan.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_cu in self.z.namelist() or rels_cu in self.sua:
            cay = copy.deepcopy(self.cay(rels_cu))
            for r in list(cay):
                kieu = r.get("Type").rsplit("/", 1)[1]
                if kieu == "drawing":
                    cu = posixpath.normpath(posixpath.join("xl/worksheets", r.get("Target"))).lstrip("/")
                    if r.get("Target").startswith("/"):
                        cu = r.get("Target").lstrip("/")
                    hinh = f"xl/drawings/app{self.dem}.xml"
                    self.sua[hinh] = copy.deepcopy(self.cay(cu))
                    cu_rels = cu.replace("drawings/", "drawings/_rels/") + ".rels"
                    if cu_rels in self.z.namelist():
                        self.sua[hinh.replace("drawings/", "drawings/_rels/") + ".rels"] = \
                            copy.deepcopy(self.cay(cu_rels))
                    self._them_loai(hinh, "application/vnd.openxmlformats-officedocument.drawing+xml")
                    r.set("Target", "/" + hinh)
                else:                       # thiết lập máy in, ghi chú: không chép
                    for e in list(goc):
                        if e.get(f"{{{R}}}id") == r.get("Id"):
                            e.attrib.pop(f"{{{R}}}id")
                            if etree.QName(e).localname in ("legacyDrawing", "drawingHF"):
                                goc.remove(e)
                    cay.remove(r)
            self.sua[phan_moi.replace("worksheets/", "worksheets/_rels/") + ".rels"] = cay
        for v in goc.iter(q("sheetView")):
            v.attrib.pop("tabSelected", None)
        self.sua[phan_moi] = goc
        ds = wb.find(q("sheets"))
        vi_tri = [s.get("name") for s in ds].index(nguon) + 1
        rid = f"rIdApp{self.dem}"
        etree.SubElement(rels, f"{{{self.PR}}}Relationship", Id=rid, Target="/" + phan_moi,
                         Type=R + "/worksheet")
        e = etree.Element(q("sheet"), name=moi, sheetId=str(1 + max(int(s.get("sheetId")) for s in ds)))
        e.set(f"{{{R}}}id", rid)
        ds.insert(vi_tri, e)
        self.sheets[moi] = phan_moi
        for n in wb.iter(q("definedName")):
            i = n.get("localSheetId")
            if i is not None and int(i) >= vi_tri:
                n.set("localSheetId", str(int(i) + 1))
        self._them_loai(phan_moi, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")

    def dat_lien_ket(self, ds):
        """Thay toàn bộ liên kết ngoài. ds: [(đường dẫn tương đối, tên sheet hoặc danh sách tên sheet)]; công thức dùng [1], [2]...
        Không lưu kèm dữ liệu của file nguồn (không có cột CCCD)."""
        wb, rels, ct = self._cay_goi()
        for e in wb.findall(q("externalReferences")):
            wb.remove(e)
        for r in list(rels):
            if r.get("Type").endswith("/externalLink"):
                rels.remove(r)
        for o in list(ct):
            if (o.get("PartName") or "").startswith("/xl/externalLinks/"):
                ct.remove(o)
        self.bo.update(n for n in self.z.namelist() if n.startswith("xl/externalLinks/"))
        if not ds:
            return
        er = etree.Element(q("externalReferences"))
        wb.find(q("sheets")).addnext(er)
        for i, (dich, trang) in enumerate(ds, 1):
            phan = f"xl/externalLinks/appLink{i}.xml"
            goc = etree.Element(q("externalLink"), nsmap={None: NS, "r": R})
            sach = etree.SubElement(goc, q("externalBook"))
            sach.set(f"{{{R}}}id", "rId1")
            ten_sheet = etree.SubElement(sach, q("sheetNames"))
            for t in [trang] if isinstance(trang, str) else trang:
                etree.SubElement(ten_sheet, q("sheetName"), val=t)
            self.sua[phan] = goc
            lk = etree.Element(f"{{{self.PR}}}Relationships", nsmap={None: self.PR})
            etree.SubElement(lk, f"{{{self.PR}}}Relationship", Id="rId1", TargetMode="External",
                             Target=_duong_lien_ket(dich), Type=R + "/externalLinkPath")
            self.sua[f"xl/externalLinks/_rels/appLink{i}.xml.rels"] = lk
            # file gốc có thể đã chứa appLink do app ghi trước đó: phần mới không được coi là phần cần bỏ
            self.bo.difference_update((phan, f"xl/externalLinks/_rels/appLink{i}.xml.rels"))
            self._them_loai(phan, "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml")
            etree.SubElement(rels, f"{{{self.PR}}}Relationship", Id=f"rIdLk{i}", Target="/" + phan,
                             Type=R + "/externalLink")
            etree.SubElement(er, q("externalReference")).set(f"{{{R}}}id", f"rIdLk{i}")

    def kieu_moi(self, goc, dinh_dang=None, xuong_dong=False, nen=None, co_chu=False):
        """Nhân một style, đổi định dạng số hoặc bật tự xuống dòng; trả chỉ số style mới."""
        st = self.cay("xl/styles.xml")
        xfs = st.find(q("cellXfs"))
        xf = copy.deepcopy(xfs[int(goc or 0)])
        if dinh_dang:
            nf = st.find(q("numFmts"))
            if nf is None:
                nf = etree.Element(q("numFmts"))
                st.insert(0, nf)
            ma = next((x.get("numFmtId") for x in nf if x.get("formatCode") == dinh_dang), None)
            if ma is None:
                ma = str(max([int(x.get("numFmtId")) for x in nf] + [163]) + 1)
                etree.SubElement(nf, q("numFmt"), numFmtId=ma, formatCode=dinh_dang)
                nf.set("count", str(len(nf)))
            xf.set("numFmtId", ma)
            xf.set("applyNumberFormat", "1")
        if xuong_dong:
            al = xf.find(q("alignment"))
            if al is None:
                al = etree.Element(q("alignment"))
                xf.insert(0, al)
            al.set("wrapText", "1")
            al.set("horizontal", "center")
            al.set("vertical", "center")
            xf.set("applyAlignment", "1")
        if co_chu:                         # thu nhỏ chữ cho vừa ô
            al = xf.find(q("alignment"))
            if al is None:
                al = etree.Element(q("alignment"))
                xf.insert(0, al)
            al.attrib.pop("wrapText", None)
            al.set("shrinkToFit", "1")
            xf.set("applyAlignment", "1")
        if nen:
            fills = st.find(q("fills"))
            to = etree.SubElement(etree.SubElement(fills, q("fill")), q("patternFill"), patternType="solid")
            etree.SubElement(to, q("fgColor"), rgb=nen)
            fills.set("count", str(len(fills)))
            xf.set("fillId", str(len(fills) - 1))
            xf.set("applyFill", "1")
        xfs.append(xf)
        xfs.set("count", str(len(xfs)))
        return str(len(xfs) - 1)

    def to_dong(self, ten, r, cot_cuoi, vang):
        """Dòng thiếu thông tin: tô vàng từ cột A tới cot_cuoi. vang=False: bỏ màu vàng đã tô trước đó."""
        sh = self.sheet(ten)
        st = self.cay("xl/styles.xml")
        for i in range(1, so_cot(cot_cuoi) + 1):
            cot = (chr(64 + (i - 1) // 26) if i > 26 else "") + chr(65 + (i - 1) % 26)
            goc = sh.kieu(r, cot)
            xf = st.find(q("cellXfs"))[int(goc or 0)]
            fg = st.find(q("fills"))[int(xf.get("fillId") or 0)].find(f".//{q('fgColor')}")
            dang_vang = fg is not None and fg.get("rgb") == VANG
            if vang == dang_vang:
                continue
            if (goc, vang) not in self.da_to:
                if vang:
                    self.da_to[goc, vang] = self.kieu_moi(goc, nen=VANG)
                else:
                    moi = self.kieu_moi(goc)
                    st.find(q("cellXfs"))[int(moi)].set("fillId", "0")
                    self.da_to[goc, vang] = moi
            sh.dat_kieu(r, cot, self.da_to[goc, vang])

    def thieu_o(self, ten, r, cac_cot):
        """Trong các cột này có ô nào đang hiện (cột không ẩn) mà để trống không."""
        sh = self.sheet(ten)
        cols = sh.goc.find(q("cols"))
        an = [(int(c.get("min")), int(c.get("max"))) for c in (cols if cols is not None else ())
              if c.get("hidden") in ("1", "true")]
        return any(not str(sh.gia_tri(r, c) if sh.gia_tri(r, c) is not None else "").strip()
                   for c in cac_cot if not any(a <= so_cot(c) <= b for a, b in an))

    def cao_dong(self, ten, r, cao):
        row = self.sheet(ten)._dong(r)
        row.set("ht", str(cao))
        row.set("customHeight", "1")

    def dat_vung_in(self, ten, vung):
        wb = self.cay("xl/workbook.xml")
        vt = str(list(self.sheets).index(ten))
        vt = str([x.get("name") for x in wb.find(q("sheets"))].index(ten))
        dn = wb.find(q("definedNames"))
        if dn is None:
            dn = etree.Element(q("definedNames"))
            wb.find(q("sheets")).addnext(dn)
        for n in list(dn):
            if n.get("name") == "_xlnm.Print_Area" and n.get("localSheetId") == vt:
                dn.remove(n)
        c1, r1, c2, r2 = vung
        chu = lambda i: (chu((i - 1) // 26) if i > 26 else "") + chr(65 + (i - 1) % 26)
        e = etree.SubElement(dn, q("definedName"), name="_xlnm.Print_Area", localSheetId=vt)
        e.text = "'%s'!$%s$%d:$%s$%d" % (ten.replace("'", "''"), chu(c1), r1, chu(c2), r2)

    def vung_in_theo_noi_dung(self, ten):
        """Vùng in từ A1 tới dòng, cột cuối có nội dung (tính cả ô gộp), bỏ phần chỉ có định dạng phía dưới."""
        sh = self.sheet(ten)
        dong = cot = 1
        co = set()
        for c in sh.data.iter(q("c")):
            chu, r = re.match(r"([A-Z]+)(\d+)", c.get("r")).groups()
            if c.find(q("f")) is not None or str(sh.gia_tri(int(r), chu) or "").strip():
                co.add(c.get("r"))
                dong, cot = max(dong, int(r)), max(cot, so_cot(chu))
        for m in sh.goc.iter(q("mergeCell")):
            dau, cuoi = m.get("ref").split(":")
            if dau in co:
                chu, r = re.match(r"([A-Z]+)(\d+)", cuoi).groups()
                dong, cot = max(dong, int(r)), max(cot, so_cot(chu))
        self.dat_vung_in(ten, (1, 1, cot, dong))

    def sap_sheet(self, thu_tu):
        """Sắp lại thứ tự sheet theo danh sách tên (giữ đúng localSheetId)."""
        wb = self.cay("xl/workbook.xml")
        ds = wb.find(q("sheets"))
        cu = [x.get("name") for x in ds]
        moi = thu_tu + [n for n in cu if n not in thu_tu]
        for n in wb.iter(q("definedName")):
            i = n.get("localSheetId")
            if i is not None:
                n.set("localSheetId", str(moi.index(cu[int(i)])))
        e = {x.get("name"): x for x in ds}
        for ten in moi:
            ds.append(e[ten])
        self.sheets = {t: self.sheets[t] for t in moi}

    def don_sach(self):
        """Bỏ ghi chú, hình, bộ đệm pivot và mọi phần không còn được trỏ tới (tránh sót dữ liệu cũ)."""
        wb, rels, ct = self._cay_goi()
        for r in list(self.cay("_rels/.rels")):       # ảnh xem trước của file cũ
            if r.get("Type").endswith("/thumbnail"):
                self.cay("_rels/.rels").remove(r)
        for n in list(wb.iter(q("definedName"))):
            t = n.text or ""
            if "[" in t or "#REF" in t or "_FilterDatabase" in (n.get("name") or ""):
                n.getparent().remove(n)
        for e in wb.findall(q("pivotCaches")):
            wb.remove(e)
        for r in list(rels):
            if r.get("Type").rsplit("/", 1)[1] in ("pivotCacheDefinition", "customXml"):
                rels.remove(r)
        for phan in self.sheets.values():
            cay = self.cay(phan)
            for ten in ("legacyDrawing", "drawing", "hyperlinks", "autoFilter", "dataValidations",
                        "legacyDrawingHF", "picture", "oleObjects", "controls", "tableParts", "extLst"):
                for e in cay.findall(q(ten)):
                    cay.remove(e)
            for e in cay.iter(q("pageSetup")):
                e.attrib.pop(f"{{{R}}}id", None)
            r_phan = phan.replace("worksheets/", "worksheets/_rels/") + ".rels"
            self.sua.pop(r_phan, None)
            self.bo.add(r_phan)
        co = (set(self.z.namelist()) | set(self.sua)) - self.bo
        toi, cho = set(), [""]
        while cho:
            phan = cho.pop()
            thu_muc, ten = posixpath.split(phan)
            r_phan = posixpath.join(thu_muc, "_rels", ten + ".rels")
            if r_phan not in co:
                continue
            toi.add(r_phan)
            for r in self.cay(r_phan):
                if r.get("TargetMode") == "External":
                    continue
                d = r.get("Target")
                d = d.lstrip("/") if d.startswith("/") else posixpath.normpath(posixpath.join(thu_muc, d))
                if d in co and d not in toi:
                    toi.add(d)
                    cho.append(d)
        self.bo |= co - toi - {"[Content_Types].xml"}
        for o in list(ct):
            if (o.get("PartName") or "/").lstrip("/") in self.bo:
                ct.remove(o)

    def tinh_lai_khi_mo(self):
        wb = self.cay("xl/workbook.xml")
        cp = wb.find(q("calcPr"))
        if cp is None:
            cp = etree.Element(q("calcPr"))
            sau = wb.find(q("definedNames"))
            (sau if sau is not None else wb.find(q("sheets"))).addnext(cp)
        cp.set("fullCalcOnLoad", "1")
        self.bo_calc = True

    def don_chuoi(self):
        """Xóa chuỗi không còn ô nào dùng, để dữ liệu cũ không nằm lại trong file."""
        if "xl/sharedStrings.xml" not in self.z.namelist():
            return
        dung = set()
        for phan in set(self.sheets.values()):
            for c in self.cay(phan).iter(q("c")):
                if c.get("t") == "s":
                    dung.add(int(c.findtext(q("v"))))
        for i, si in enumerate(self.cay("xl/sharedStrings.xml").findall(q("si"))):
            if i not in dung:
                for con in list(si):
                    si.remove(con)
                etree.SubElement(si, q("t"))

    def sheet(self, ten):
        if ten not in self.sheets:
            raise KeyError(f"Không có sheet '{ten}'")
        return Sheet(self, self.sheets[ten])

    def cay(self, phan):
        if phan not in self.sua:
            self.sua[phan] = etree.fromstring(self.z.read(phan))
        return self.sua[phan]

    def luu(self):
        doi_phong = (lambda ten, b: b) if self.giu_phong else _doi_phong
        if self.bo_calc:
            for ten in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                if ten in self.sua:
                    for e in list(self.sua[ten]):
                        if "calcChain" in (e.get("PartName") or e.get("Target") or ""):
                            self.sua[ten].remove(e)
        ra = io.BytesIO()
        with zipfile.ZipFile(ra, "w", zipfile.ZIP_DEFLATED) as zo:
            cu = set(self.z.namelist())
            for it in self.z.infolist():
                ten = it.filename
                if ten in self.bo or (self.bo_calc and ten == "xl/calcChain.xml"):
                    continue
                if ten in self.sua:
                    b = etree.tostring(self.sua[ten], xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    b = self.z.read(it)
                    if self.bo_calc and ten in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                        b = re.sub(rb"<(Override|Relationship)\b[^>]*calcChain[^>]*/>", b"", b)
                zo.writestr(it, doi_phong(ten, b) if _co_chu(ten) else b)
            for ten, cay in self.sua.items():
                if ten not in cu and ten not in self.bo:
                    b = etree.tostring(cay, xml_declaration=True, encoding="UTF-8", standalone=True)
                    zo.writestr(ten, doi_phong(ten, b) if _co_chu(ten) else b)
        return ra.getvalue()


class Sheet:
    def thay(self, r, cot, mau, moi):
        """Thay đoạn khớp regex trong ô chữ, giữ định dạng từng đoạn (in đậm...)."""
        c = self._o(r)[cot]
        if c.get("t") == "s":
            si = copy.deepcopy(self.so.cay("xl/sharedStrings.xml").findall(q("si"))[int(c.findtext(q("v")))])
            for con in list(c):
                c.remove(con)
            o = etree.SubElement(c, q("is"))
            for con in si:
                if con.tag != q("rPh"):
                    o.append(con)
            c.set("t", "inlineStr")
        doan = list(c.iter(q("t")))
        chu = [t.text or "" for t in doan]
        m = re.search(mau, "".join(chu), re.S)
        if not m:
            return False
        a, b = m.span(1) if m.groups() else m.span()
        vi_tri, da_chen = 0, False
        for t, s in zip(doan, chu):
            dau, cuoi = vi_tri, vi_tri + len(s)
            vi_tri = cuoi
            if cuoi <= a or dau >= b and not (a == b == dau):
                continue
            truoc, sau = s[:max(0, a - dau)], s[max(0, b - dau):]
            t.text = truoc + ("" if da_chen else moi) + sau
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            da_chen = True
        for t in doan:                  # Excel không mở được file có đoạn định dạng rỗng
            r_ = t.getparent()
            if not t.text and r_.tag == q("r"):
                r_.getparent().remove(r_)
        return True

    def chu(self, r, cot):
        return str(self.gia_tri(r, cot) or "")

    def tim_dong(self, *tu, tu_dong=1):
        """Dòng đầu tiên có ô bắt đầu bằng một trong các chuỗi (đã bỏ dấu)."""
        for r in sorted(self.hang):
            if r >= tu_dong and any(khoa(self.gia_tri(r, c)).startswith(t) for c in self._o(r) for t in tu):
                return r
        return None

    def la_hang_dem(self, r):
        """Hàng trống, không kẻ khung: khoảng cách sẵn có giữa bảng và phần ký tên."""
        if r not in self.hang:
            return True
        st = self.so.cay("xl/styles.xml")
        xfs, ke = st.find(q("cellXfs")), st.find(q("borders"))
        return not any(self.gia_tri(r, c) not in (None, "") or o.find(q("f")) is not None
                       or any(canh.get("style") for canh in ke[int(xfs[int(o.get("s") or 0)].get("borderId") or 0)])
                       for c, o in self._o(r).items())

    def mau_hang(self, r):
        e = copy.deepcopy(self.hang[r])
        for c in e.findall(q("c")):
            for con in list(c):
                c.remove(con)
            c.attrib.pop("t", None)
        return e

    def dung_lai(self, dau, chan, hang_moi):
        """Bỏ các dòng [dau, chan), đặt hang_moi = [(dòng mẫu đã chép, {cột: (giá trị, công thức)})]
        rồi đến phần chân trang (từ dòng chan), dời theo. Trả số dòng của từng dòng mới."""
        mg = self.goc.find(q("mergeCells"))
        gop = []
        for m in list(mg) if mg is not None else []:
            a, b = (re.match(r"([A-Z]+)(\d+)", x).groups() for x in m.get("ref").split(":"))
            gop.append((m, a[0], int(a[1]), b[0], int(b[1])))
        than = [self.hang[r] for r in sorted(self.hang) if dau <= r < chan]
        cuoi = [(r, self.hang[r]) for r in sorted(self.hang) if r >= chan]
        for e in than + [e for _, e in cuoi]:
            self.data.remove(e)
        for r in [k for k in self.hang if k >= dau]:
            del self.hang[r]
        gop_mau = {}
        for m, c1, r1, c2, r2 in gop:
            if dau <= r1 < chan:
                gop_mau.setdefault(r1, []).append((c1, c2))
                mg.remove(m)

        def dat(e, r):
            e.set("r", str(r))
            for c in e.findall(q("c")):
                c.set("r", re.match(r"[A-Z]+", c.get("r"))[0] + str(r))
            self.data.append(e)
            self.hang[r] = e

        so_dong = []
        r = dau
        for mau, gia in hang_moi:
            dong_mau = int(mau.get("r"))
            dat(copy.deepcopy(mau), r)
            for cot, (v, ct) in gia.items():
                # không có dữ liệu thì để trống thật: công thức tra cứu không có giá trị sẽ hiện #N/A
                self.ghi(r, cot, v, self.kieu(r, cot), None if v in (None, "") else ct)
            for c1, c2 in gop_mau.get(dong_mau, []):
                etree.SubElement(mg, q("mergeCell"), ref=f"{c1}{r}:{c2}{r}")
            so_dong.append(r)
            r += 1
        self.so.dong_ds.setdefault(self.phan, []).extend([dau - 1, *so_dong])    # kể cả hàng tiêu đề
        doi = r - chan if cuoi else 0              # phần ký tên cách bảng đúng như mẫu
        for r_cu, e in cuoi:
            dat(e, r_cu + doi)
        for m, c1, r1, c2, r2 in gop:
            if r1 >= chan:
                m.set("ref", f"{c1}{r1 + doi}:{c2}{r2 + doi}")
        for e in list(self.goc):
            if e.tag in (q("rowBreaks"), q("dimension")):
                self.goc.remove(e)
        if mg is not None:
            if len(mg):
                mg.set("count", str(len(mg)))
            else:
                self.goc.remove(mg)
        return so_dong

    def bo_cong_thuc(self):
        for c in self.data.iter(q("c")):
            f = c.find(q("f"))
            if f is None:
                continue
            c.remove(f)
            v = c.find(q("v"))
            if c.get("t") == "str" and v is not None:
                c.remove(v)
                c.set("t", "inlineStr")
                etree.SubElement(etree.SubElement(c, q("is")), q("t")).text = v.text

    def vua_trang_ngang(self):
        pr = self.goc.find(q("sheetPr"))
        if pr is None:
            pr = etree.Element(q("sheetPr"))
            self.goc.insert(0, pr)
        pu = pr.find(q("pageSetUpPr"))
        if pu is None:
            pu = etree.SubElement(pr, q("pageSetUpPr"))
        pu.set("fitToPage", "1")
        ps = self.goc.find(q("pageSetup"))
        if ps is not None:
            ps.set("fitToWidth", "1")
            ps.set("fitToHeight", "0")
            ps.attrib.pop("scale", None)

    def an_cot(self, cot):
        """Ẩn một cột, giữ dữ liệu và công thức; tách dải <col> chung với cột bên cạnh."""
        n = so_cot(cot)
        cols = self.goc.find(q("cols"))
        if cols is None:
            cols = etree.Element(q("cols"))
            self.data.addprevious(cols)
        for c in list(cols):
            a, b = int(c.get("min")), int(c.get("max"))
            if a <= n <= b:
                for x, y in ((a, n - 1), (n, n), (n + 1, b)):
                    if x <= y:
                        m = copy.deepcopy(c)
                        m.set("min", str(x))
                        m.set("max", str(y))
                        if x == n:
                            m.set("hidden", "1")
                        c.addprevious(m)
                cols.remove(c)
                return
        moi = etree.Element(q("col"), min=str(n), max=str(n), width="5", hidden="1", customWidth="1")
        sau = next((c for c in cols if int(c.get("min")) > n), None)
        if sau is None:
            cols.append(moi)
        else:
            sau.addprevious(moi)

    def chen_cot(self, cot, rong):
        """Chèn một cột trống trước `cot`, như Insert trong Excel: ô, ô gộp, độ rộng, hình vẽ dời sang phải; ô mới
        lấy định dạng của cột bên phải. Không sửa công thức: chỉ dùng khi không công thức nào trỏ tới cột bị dời."""
        n = so_cot(cot)
        sang = lambda m: (chu_cot(so_cot(m[1]) + 1) if so_cot(m[1]) >= n else m[1]) + m[2]
        doi = lambda ref: re.sub(r"([A-Z]+)(\d+)", sang, ref)
        for r, row in self.hang.items():
            for c in row.findall(q("c")):
                if so_cot(re.match(r"[A-Z]+", c.get("r"))[0]) == n:
                    c.addprevious(etree.Element(q("c"), {k: v for k, v in (("r", "#"), ("s", c.get("s"))) if v}))
                c.set("r", doi(c.get("r")))
            for c in row.findall(q("c")):
                if c.get("r") == "#":
                    c.set("r", f"{cot}{r}")
            row.attrib.pop("spans", None)
        for e in self.goc.iter(q("mergeCell")):
            e.set("ref", doi(e.get("ref")))
        for e in self.goc.iter(q("dataValidation"), q("conditionalFormatting")):
            e.set("sqref", doi(e.get("sqref")))
        for e in self.goc.findall(q("dimension")):
            self.goc.remove(e)
        cols = self.goc.find(q("cols"))
        if cols is None:
            cols = etree.Element(q("cols"))
            self.data.addprevious(cols)
        for c in list(cols):
            a, b = int(c.get("min")), int(c.get("max"))
            if b < n:
                continue
            if a < n:                                   # dải vắt qua chỗ chèn: tách đôi
                trai = copy.deepcopy(c)
                trai.set("max", str(n - 1))
                c.addprevious(trai)
            c.set("min", str(max(a, n) + 1))
            c.set("max", str(min(b + 1, 16384)))
            if int(c.get("min")) > 16384:
                cols.remove(c)
        moi = etree.Element(q("col"), min=str(n), max=str(n), width=str(rong), customWidth="1")
        sau = next((c for c in cols if int(c.get("min")) > n), None)
        if sau is None:
            cols.append(moi)
        else:
            sau.addprevious(moi)
        rels = self.phan.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels in self.so.z.namelist() or rels in self.so.sua:
            for r in self.so.cay(rels):
                if r.get("Type").endswith("/drawing"):
                    dich = r.get("Target")
                    hinh = dich.lstrip("/") if dich.startswith("/") else posixpath.normpath(
                        posixpath.join("xl/worksheets", dich))
                    for e in self.so.cay(hinh).iter("{*}col"):
                        if e.text and e.text.isdigit() and int(e.text) >= n - 1:
                            e.text = str(int(e.text) + 1)

    def __init__(self, so, phan):
        self.so, self.phan = so, phan
        self.goc = so.cay(phan)
        self.data = self.goc.find(q("sheetData"))
        self.hang = {int(r.get("r")): r for r in self.data.findall(q("row"))}

    def _o(self, r):
        return {re.match(r"[A-Z]+", c.get("r"))[0]: c for c in self.hang[r].findall(q("c"))} if r in self.hang else {}

    def gia_tri(self, r, cot):
        c = self._o(r).get(cot)
        if c is None:
            return None
        t = c.get("t")
        if t == "inlineStr":
            return "".join(x.text or "" for x in c.iter(q("t")))
        v = c.findtext(q("v"))
        if not v:
            return None
        if t == "s":
            return self.so.chuoi[int(v)]
        if t in ("str", "e"):
            return v
        f = float(v)
        return int(f) if f.is_integer() else f

    def dong_cuoi(self, cot, tu=1):
        """Dòng cuối cùng (>= tu) có dữ liệu ở cột; tu-1 nếu chưa có."""
        for r in sorted(self.hang, reverse=True):
            if r < tu:
                break
            if str(self.gia_tri(r, cot) or "").strip():
                return r
        return tu - 1

    def _dong(self, r):
        if r not in self.hang:
            row = etree.Element(q("row"), r=str(r))
            sau = next((self.hang[k] for k in sorted(self.hang) if k > r), None)
            if sau is None:
                self.data.append(row)
            else:
                sau.addprevious(row)
            self.hang[r] = row
        return self.hang[r]

    def kieu(self, r, cot):
        c = self._o(r).get(cot)
        return None if c is None else c.get("s")

    def dat_kieu(self, r, cot, kieu):
        """Chỉ đổi định dạng ô, giữ nguyên nội dung."""
        c = self._o(r).get(cot)
        if c is None:
            self.ghi(r, cot, None, kieu)
        else:
            c.set("s", kieu)

    def ghi(self, r, cot, gia_tri=None, kieu=None, cong_thuc=None):
        """Ghi một ô. kieu: chỉ số style lấy từ ô mẫu. cong_thuc: không có dấu '='."""
        row = self._dong(r)
        c = self._o(r).get(cot)
        if c is None:
            c = etree.Element(q("c"), r=f"{cot}{r}")
            sau = next((x for k, x in self._o(r).items() if so_cot(k) > so_cot(cot)), None)
            if sau is None:
                row.append(c)
            else:
                sau.addprevious(c)
            row.attrib.pop("spans", None)
        f_cu = c.find(q("f"))
        if f_cu is not None:
            self.so.bo_calc = True
            if f_cu.get("t") == "shared" and f_cu.get("ref"):
                self._tach_cong_thuc(f_cu.get("si"), f_cu.text, f"{cot}{r}")
        for con in list(c):
            c.remove(con)
        c.attrib.pop("t", None)
        if kieu is not None:
            c.set("s", kieu)
        if cong_thuc is not None:
            etree.SubElement(c, q("f")).text = cong_thuc
        if gia_tri is None or gia_tri == "":
            return
        if isinstance(gia_tri, (date, datetime)):
            d = gia_tri.date() if isinstance(gia_tri, datetime) else gia_tri
            gia_tri = (d - date(1899, 12, 30)).days
        if isinstance(gia_tri, (int, float)) and not isinstance(gia_tri, bool):
            etree.SubElement(c, q("v")).text = str(gia_tri)
        elif cong_thuc is not None:
            c.set("t", "str")
            etree.SubElement(c, q("v")).text = str(gia_tri)
        else:
            c.set("t", "inlineStr")
            t = etree.SubElement(etree.SubElement(c, q("is")), q("t"))
            t.text = str(gia_tri)
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def _tach_cong_thuc(self, si, goc, o_goc):
        """Ô gốc của công thức dùng chung sắp bị ghi đè: viết công thức riêng cho các ô ăn theo."""
        for c in self.data.iter(q("c")):
            f = c.find(q("f"))
            if f is not None and f.get("t") == "shared" and f.get("si") == si and c.get("r") != o_goc:
                f.text = Translator("=" + goc, origin=o_goc).translate_formula(c.get("r"))[1:]
                for k in ("t", "si", "ref"):
                    f.attrib.pop(k, None)

    def xoa_tu(self, dong, cac_cot=None):
        """Xóa giá trị và công thức từ dòng này trở xuống, giữ định dạng."""
        for r in [k for k in self.hang if k >= dong]:
            for cot, c in self._o(r).items():
                if (cac_cot is None or cot in cac_cot) and len(c):
                    self.ghi(r, cot)
