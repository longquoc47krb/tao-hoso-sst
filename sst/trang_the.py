"""Các trang in thẻ an toàn nhóm 3: nội dung 1, 2, 3 dòng, có bản thêm hàng MSNV; trang nào cũng khớp vị trí với bìa."""
import ctypes
import re

from .co_ban import ct_ngay_sinh
from .xlsx_va import q

BIA, TRANG_THE = "Bìa (ccty) (2)", "Thong tin cap the"
MAU_IN = "IN  2 dongMSNV"
TRANG_IN = {n: f"IN {n} dòng" for n in (1, 2, 3)}             # không in MSNV
TRANG_MSNV = {n: f"IN {n} dòng MSNV" for n in (1, 2, 3)}       # thêm hàng MSNV, chỉ khi danh sách có MSNV
COT_MSNV, VUNG = "P", "A:P"                 # cột L của file thẻ là người phụ trách nên MSNV để cột riêng
THE = (6, 26, 46)                           # dòng họ tên của ba hàng thẻ trong trang mẫu
KHOANG = (0, 280.5, 559.5)                  # khoảng cách ba hàng thẻ trên bìa (điểm)
DONG, DAU_TRANG = 12.75, 51.0


def cong_thuc(sh):
    """[(dòng, cột, công thức)] của các ô có công thức viết đầy đủ."""
    return [(r, c, el.find(q("f")).text) for r in sorted(sh.hang) for c, el in sh._o(r).items()
            if el.find(q("f")) is not None and el.find(q("f")).text]


def co_so(o_so):
    return f"COUNTIFS('{TRANG_THE}'!$A:$A,{o_so},'{TRANG_THE}'!$B:$B,\"?*\")=0"


def co_msnv(so):
    """File thẻ có người ghi MSNV (cột riêng của app)."""
    if TRANG_THE not in so.sheets:
        return False
    sh = so.sheet(TRANG_THE)
    return any(str(sh.gia_tri(r, COT_MSNV) or "").strip() for r in sh.hang if r >= 16)


def can_trang_in(so, so_dau):
    """File thẻ chưa có đủ trang in, hoặc bìa đang trỏ số khác."""
    return BIA in so.sheets and (_kieu_cu(so) or TRANG_IN[1] not in so.sheets and MAU_IN in so.sheets
                                 or TRANG_IN[1] in so.sheets and TRANG_MSNV[1] not in so.sheets and co_msnv(so)
                                 or TRANG_IN[1] in so.sheets and so.sheet(BIA).gia_tri(7, "F") != so_dau)


def dung_trang_in(so, so_dau, moi=True):
    """Để file thẻ của công ty có đủ ba trang in (thêm ba trang MSNV nếu có MSNV), bắt đầu từ thẻ số so_dau. moi: file vừa tạo từ mẫu, bỏ các
    trang in cũ của mẫu; file đã có thì giữ nguyên trang cũ. Trả câu nhắc nếu không thêm được, '' nếu xong."""
    if BIA not in so.sheets or (MAU_IN not in so.sheets and TRANG_IN[1] not in so.sheets):
        return "file thẻ này khác mẫu nên không thêm được sheet in 1, 2, 3 dòng; in bằng sheet sẵn có."
    bia = so.sheet(BIA)
    bia.ghi(7, "F", so_dau, bia.kieu(7, "F"))
    for r, c, ct in cong_thuc(bia):
        m = re.search(r'"&(F\d+)&"', ct)
        if m and "COUNTIFS" not in ct:
            bia.ghi(r, c, None, bia.kieu(r, c), f'IF({co_so(m[1])},"",{ct})')
    msnv = co_msnv(so)
    moi_trang = TRANG_IN[1] not in so.sheets
    them_msnv = msnv and TRANG_MSNV[1] not in so.sheets
    cu = [n for n in so.sheets if n.upper().startswith("IN ")] if moi_trang else []
    co_lai = {}
    for bo, co, can in ((TRANG_MSNV, True, them_msnv), (TRANG_IN, False, moi_trang)):
        for n in (3, 2, 1) if can else ():
            so.nhan_sheet(MAU_IN if MAU_IN in so.sheets else TRANG_IN[n], bo[n])
            _mot_trang(so, bo[n], n, co_lai, co)
    if not moi_trang and (them_msnv or _kieu_cu(so)):       # trang không MSNV đã có: viết lại hàng đầu
        _sua_dong_dau(so, TRANG_IN, False)
    for n in cu if moi else ():
        so.xoa_sheet(n)
    if moi_trang or them_msnv:
        con = list(so.sheets)
        dau = [n for n in con if n.startswith("Bìa")]
        trang = [t for bo in (TRANG_IN, TRANG_MSNV) for t in bo.values() if t in con]
        so.sap_sheet(dau + trang + [n for n in con if n not in dau and n not in trang])
    so.tinh_lai_khi_mo()
    return ""


def _dong_dau(o, msnv):
    """Công thức bốn dòng đầu thẻ số ở ô o. msnv: trang có hàng MSNV. Không in MSNV thì hàng trống nằm
    trên họ tên, để công việc luôn sát "Đã hoàn thành khóa huấn luyện"."""
    tra = lambda cot: f"VLOOKUP({o},'{TRANG_THE}'!{VUNG},{cot},FALSE)"
    neu = lambda ct: f'IF({co_so(o)},"",{ct})'
    ma, ten = f'{tra(16)}&""', f'"Họ và Tên : "&{tra(2)}'
    dau = [neu(f'IF({ma}="","",{ten})'), neu(f'IF({ma}="",{ten},"MSNV: "&{ma})')] if msnv else ['""', neu(ten)]
    return dau + [neu(f'"Ngày Sinh : "&{ct_ngay_sinh(tra(3))}'), neu(f'"Công Việc : "&{tra(4)}')]


def _kieu_cu(so):
    """Trang in app đã thêm trước đây còn để hàng trống giữa công việc và "Đã hoàn thành"."""
    if TRANG_IN[1] not in so.sheets:
        return False
    ct = next((ct for r, c, ct in cong_thuc(so.sheet(TRANG_IN[1])) if (r, c) == (THE[0], "B")), "")
    return "Họ và Tên" in ct and ",16,FALSE)" not in ct


def _sua_dong_dau(so, bo, msnv):
    for ten in bo.values():
        if ten not in so.sheets:
            continue
        sh = so.sheet(ten)
        for r0 in THE:
            for c, o in zip("BCD", (f"F{r0}", f"F{r0 + 2}", f"F{r0 + 3}")):
                for r, ct in enumerate(_dong_dau(o, msnv), r0):
                    sh.ghi(r, c, None, sh.kieu(r, c), ct)


def _mot_trang(so, ten, n, co_lai, msnv):
    sh = so.sheet(ten)

    def dat(r, c, ct, co=True):
        k = sh.kieu(r, c)
        if co:                              # dài quá thì thu nhỏ chữ, không cắt
            k = co_lai.get(k) or co_lai.setdefault(k, so.kieu_moi(k, co_chu=True))
        sh.ghi(r, c, None, k, ct)

    for i, r0 in enumerate(THE):            # ô số của ba thẻ trong hàng; thẻ đầu trang theo bìa
        for r, ct in ((r0, f"F{THE[i - 1] + 3}+1" if i else f"'{BIA}'!F7"), (r0 + 2, f"F{r0}+1"), (r0 + 3, f"F{r0 + 2}+1")):
            sh.ghi(r, "F", None, sh.kieu(r, "F"), ct)
        for c, o in zip("BCD", (f"F{r0}", f"F{r0 + 2}", f"F{r0 + 3}")):
            tra = lambda cot: f"VLOOKUP({o},'{TRANG_THE}'!{VUNG},{cot},FALSE)"
            neu = lambda ct: f'IF({co_so(o)},"",{ct})'
            for r, ct in enumerate(_dong_dau(o, msnv), r0):
                dat(r, c, ct)
            dat(r0 + 4, c, neu('"Đã hoàn thành khóa huấn luyện :"'))
            dat(r0 + 5, c, neu(tra(5)), n == 1)
            dat(r0 + 6, c, neu(f'IF(LEN({tra(7)})=25,"Từ ngày ","Ngày ")&{tra(7)}'))
            dat(r0 + 7, c, neu(tra(9)))
            sh.ghi(r0 + 12, c, None, sh.kieu(r0 + 12, c))        # các trang khác của mẫu không in tên người ký
            dat(r0 + 13, c, neu(tra(8)))
    # phần chữ cao đủ số dòng, phần ký tên co lại bù; hàng thẻ luôn cách nhau như trên bìa
    for r, cao in zip(range(1, 6), (9, 10.5, 8.25, 12, 11.25)):
        so.cao_dong(ten, r, cao)
    noi_dung = n * DONG + (n - 1) * 1.5      # chừa thêm cho dấu nặng, dấu móc ở dòng cuối
    ky = 90 - noi_dung
    for i, r0 in enumerate(THE):
        cao = [DONG] * 5 + [noi_dung] + [DONG] * 2 + [ky / 5] * 5 + [14.25]
        for r, h in enumerate(cao, r0):
            so.cao_dong(ten, r, round(h, 2))
        if i < 2:                           # khoảng trống tới hàng thẻ sau
            con = KHOANG[i + 1] - KHOANG[i] - sum(cao)
            for r in range(r0 + 14, r0 + 20):
                so.cao_dong(ten, r, round(con / 6, 2))
    so.dat_vung_in(ten, (2, 1, 4, 59))


# ---------- đo chữ ----------
def so_dong(chu, rong=224):
    """Số dòng khi in nội dung trên thẻ (Times New Roman 10 đậm, ô rộng 32 ký tự)."""
    gdi = ctypes.windll.gdi32
    for f in (gdi.CreateCompatibleDC, gdi.CreateFontW, gdi.SelectObject):
        f.restype = ctypes.c_void_p
    dc = ctypes.c_void_p(gdi.CreateCompatibleDC(None))
    font = ctypes.c_void_p(gdi.CreateFontW(-130, 0, 0, 0, 700, 0, 0, 0, 1, 0, 0, 0, 0, "Times New Roman"))
    cu = ctypes.c_void_p(gdi.SelectObject(dc, font))

    def dai(s):
        kt = (ctypes.c_long * 2)()
        gdi.GetTextExtentPoint32W(dc, ctypes.c_wchar_p(s), len(s), kt)
        return kt[0] / 10                   # đo chữ cao 130 cho mịn; Excel dùng chữ cao 13 điểm ảnh
    try:
        dong, dang = 1, ""
        for tu in str(chu or "").split():
            thu = f"{dang} {tu}".strip()
            if dang and dai(thu) > rong:
                dong, thu = dong + 1, tu
            dang = thu
        return dong
    finally:
        gdi.SelectObject(dc, cu)
        gdi.DeleteObject(font)
        gdi.DeleteDC(dc)


def goi_y_trang(noi_dung):
    """(tên trang nên in, các nội dung dài quá 3 dòng)."""
    dong = {nd: so_dong(nd) for nd in noi_dung}
    return TRANG_IN[min(3, max(dong.values()))], [nd for nd, n in dong.items() if n > 3]
