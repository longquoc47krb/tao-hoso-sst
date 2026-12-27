"""Sinh bộ thử nghiệm (MOCK DATA) cho các loại hồ sơ NĐ44, NĐ25, NĐ62, sơ cấp cứu.

    python cong_cu/tao_thu_nghiem.py                  # chép bổ sung file còn thiếu vào thu_nghiem/
    python cong_cu/tao_thu_nghiem.py --lam-moi        # xóa bộ cũ, tạo lại từ đầu
    python cong_cu/tao_thu_nghiem.py --nguoi 10 --loai 44 62 --dich thu_muc_khac
    python cong_cu/tao_thu_nghiem.py --hai-dot        # chỉ tạo 2 file nhập: một công ty, hai đợt đào tạo
    python cong_cu/tao_thu_nghiem.py --trung-hoc-vien # chỉ tạo 2 file nhập: một người học nhiều lớp

Gồm bản sao các thư mục hồ sơ 2027 (chỉ đọc nguồn) và file nhập toàn học viên giả.
Không có --lam-moi thì không xóa, không ghi đè thứ gì đã có.
"""
import argparse
import glob
import os
import random
import re
import shutil
import sys
import unicodedata
from datetime import datetime

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from sst.an_toan import dang_mo
from sst.ghi_du_lieu import TRANG_TINH, VI_TRI
from sst.mau_nhap import NOI_DUNG, ghi, khach, noi_bo
from sst.xlsx_va import So, q

NGUON = "G:/My Drive/HỒ SƠ NĂM 2027"
CTY = "CÔNG TY TNHH ABC"
# mỗi loại hồ sơ hai người riêng, để file gộp không báo trùng lịch giảng viên
GV = [f"Giảng Viên Giả {c}" for c in "ABCDEFGH"]
THU_MUC = {"44": "HO SO HUAN LUYEN", "25": "HO SO NĐ25", "62": "HO SO DIEN NĐ62", "SCC": "HO SO SO CAP CUU"}
LOAI = tuple(THU_MUC)

# Ngày học đều đã qua, không có Chủ nhật; một người học nhiều lớp thì các lớp không trùng ngày.
# (nghị định, mã lớp, nhóm, nội dung, loại, ngày, giảng viên, đối tượng SCC, chức vụ)
LOP = [
    ("44", "N1-01", 1, "", "Lần đầu", "07,08/12/2026", 0, "", "Giám đốc"),
    ("44", "N2-01", 2, "", "Lần đầu", "14,15,16,17,18,19/12/2026", 0, "", "Cán bộ an toàn"),
    ("44", "N3-01", 3, "KTAT làm việc trên cao", "Lần đầu", "01,02,03/12/2026", 1, "", "Công nhân"),
    ("44", "N3-02", 3, "KTAT hàn, cắt kim loại", "Lần đầu", "21,22,23/12/2026", 1, "", "Thợ hàn"),
    ("44", "N4-01", 4, "", "Lần đầu", "04,05/12/2026", 0, "", "Nhân viên"),
    ("44", "N5-01", 5, "", "Lần đầu", "09,10/12/2026", 1, "", "Y tế cơ sở"),
    ("44", "N6-01", 6, "", "Lần đầu", "11/12/2026", 1, "", "An toàn vệ sinh viên"),
    ("25", "HC1-01", 1, "", "Lần đầu", "07/12/2026", 0, "", "Quản lý kho hóa chất"),
    ("25", "HC2-01", 2, "", "Lần đầu", "08/12/2026", 0, "", "Cán bộ an toàn hóa chất"),
    ("25", "HC3-01", 3, "", "Định kỳ", "09/12/2026", 1, "", "Công nhân pha chế"),
    ("62", "DIEN-01", None, "", "Lần đầu", "14,15,16/12/2026", 0, "", "Thợ điện"),
    ("62", "DIEN-02", None, "", "Định kỳ", "17/12/2026", 1, "", "Kỹ thuật viên điện"),
    ("SCC", "SCC-01", None, "", "Lần đầu", "10/12/2026", 0, "Người lao động", "Công nhân"),
    ("SCC", "SCC-02", None, "", "Lần đầu", "11,12/12/2026", 1, "Lực lượng sơ cứu", "Nhân viên sơ cứu"),
]
QD = {"44": (6, 7, 1), "25": (14, 15, 2), "62": (16, 17, 3), "SCC": (18, 19, 4)}   # dòng số, dòng ngày, số
HO = ["Nguyễn", "Trần", "Lê", "Phạm", "Hoàng", "Võ", "Đặng", "Bùi", "Đỗ", "Huỳnh"]
TEN_NAM = ["An", "Bình", "Cường", "Dũng", "Hải", "Khoa", "Long", "Minh", "Phong", "Sơn", "Tuấn", "Vinh"]
TEN_NU = ["Anh", "Chi", "Dung", "Hà", "Hương", "Lan", "Mai", "Ngọc", "Oanh", "Thảo", "Trang", "Yến"]


# Một công ty, hai đợt đào tạo (--hai-dot): tháng, các lớp theo quy ước của LOP.
# Số và ngày quyết định để trống cho app đề xuất.
CTY_HAI_DOT = "CÔNG TY TNHH MÔ PHỎNG HAI ĐỢT"
DOT = {
    1: (11, [
        ("44", "N1-01", 1, "", "Lần đầu", "02,03/11/2026", 0, "", "Giám đốc"),
        ("44", "N2-01", 2, "", "Lần đầu", "09,10,11,12,13,14/11/2026", 0, "", "Cán bộ an toàn"),
        ("44", "N3-01", 3, "KTAT làm việc trên cao", "Lần đầu", "02,03,04/11/2026", 1, "", "Công nhân"),
        ("44", "N3-02", 3, "KTAT hàn, cắt kim loại", "Lần đầu", "05,06,07/11/2026", 1, "", "Thợ hàn"),
        ("44", "N4-01", 4, "", "Lần đầu", "04,05/11/2026", 0, "", "Nhân viên"),
        ("44", "N5-01", 5, "", "Lần đầu", "09,10/11/2026", 1, "", "Y tế cơ sở"),
        ("44", "N6-01", 6, "", "Lần đầu", "11/11/2026", 1, "", "An toàn vệ sinh viên"),
        ("25", "HC1-01", 1, "", "Lần đầu", "09/11/2026", 0, "", "Quản lý kho hóa chất"),
        ("25", "HC2-01", 2, "", "Lần đầu", "10/11/2026", 0, "", "Cán bộ an toàn hóa chất"),
        ("25", "HC3-01", 3, "", "Lần đầu", "11/11/2026", 1, "", "Công nhân pha chế"),
        ("62", "DIEN-01", None, "", "Lần đầu", "16,17,18/11/2026", 0, "", "Thợ điện"),
        ("SCC", "SCC-01", None, "", "Lần đầu", "12/11/2026", 0, "Người lao động", "Công nhân"),
        ("SCC", "SCC-02", None, "", "Lần đầu", "12,13/11/2026", 1, "Lực lượng sơ cứu", "Nhân viên sơ cứu")]),
    2: (12, [
        ("44", "N1-01", 1, "", "Lần đầu", "07,08/12/2026", 0, "", "Trưởng phòng"),
        ("44", "N3-01", 3, "KTAT làm việc trên cao", "Lần đầu", "01,02,03/12/2026", 1, "", "Công nhân"),
        ("44", "N3-02", 3, "KTAT hàn, cắt kim loại", "Lần đầu", "14,15,16/12/2026", 1, "", "Thợ hàn"),
        ("44", "N4-01", 4, "", "Lần đầu", "04,05/12/2026", 0, "", "Nhân viên"),
        ("44", "N6-01", 6, "", "Lần đầu", "11/12/2026", 1, "", "An toàn vệ sinh viên"),
        ("25", "HC3-01", 3, "", "Lần đầu", "09/12/2026", 1, "", "Công nhân pha chế"),
        ("62", "DIEN-01", None, "", "Lần đầu", "14,15,16/12/2026", 0, "", "Thợ điện"),
        ("SCC", "SCC-01", None, "", "Lần đầu", "10/12/2026", 0, "Người lao động", "Công nhân")]),
}
# lớp đợt 1 -> lớp đợt 2: người đầu lớp đó quay lại học nội dung nhóm 3 còn lại
HOC_TIEP = {"N3-01": "N3-02", "N3-02": "N3-01"}


# Một người học nhiều lớp (--trung-hoc-vien). Lớp để trống ngày là để thử chia ngày; N1-01 và N3-01 trùng sẵn 08/12.
CTY_TRUNG = "CÔNG TY TNHH MÔ PHỎNG TRÙNG HỌC VIÊN"
LOP_TRUNG = [
    ("44", "N1-01", 1, "", "Lần đầu", "07,08/12/2026", 0, "", "Trưởng phòng"),
    ("44", "N3-01", 3, "KTAT làm việc trên cao", "Lần đầu", "08,09,10/12/2026", 1, "", "Công nhân"),
    ("44", "N3-02", 3, "KTAT hàn, cắt kim loại", "Lần đầu", None, 1, "", "Thợ hàn"),
    ("44", "N6-01", 6, "", "Lần đầu", "11/12/2026", 0, "", "An toàn vệ sinh viên"),
    ("62", "DIEN-01", None, "", "Lần đầu", None, 0, "", "Thợ điện"),
    ("SCC", "SCC-01", None, "", "Lần đầu", None, 0, "Người lao động", "Công nhân"),
]
HOC_THEM = {"N1-01": ["N3-01"], "N3-01": ["N3-02", "DIEN-01"], "N3-02": ["DIEN-01"], "N6-01": ["SCC-01", "N3-02"]}


def sinh_nguoi(loai, moi_lop, hat_giong=1, cac_lop=None, da_co=()):
    """[{ten, gt, sinh, cccd, msnv, cv, bac, lop}] cho các nghị định trong `loai`.
    Chữ đệm 'Thử' để không nhầm với người thật; CCCD đầu 000 là mã tỉnh không tồn tại."""
    r = random.Random(hat_giong)
    ds, da_dung = [], {h["ten"] for h in da_co}
    for nd, ma, *_, cv in (l for l in cac_lop or LOP if l[0] in loai):
        for _ in range(moi_lop):
            gt = r.choice(("Nam", "Nữ"))
            while True:
                ten = f"{r.choice(HO)} Thử {r.choice(TEN_NAM if gt == 'Nam' else TEN_NU)}"
                if ten not in da_dung:
                    break
                if cac_lop is None:                  # bộ có sẵn: giữ cách đặt tên cũ
                    ten = f"{ten} {len(ds) + 1}"
                    break
            da_dung.add(ten)
            i = len(da_co) + len(ds) + 1
            ds.append({"ten": ten, "gt": gt, "cv": cv, "lop": [ma], "msnv": f"T{i:03d}",
                       "sinh": datetime(r.randint(1970, 2003), r.randint(1, 12), r.randint(1, 28)),
                       # cứ 5 người để trống một CCCD để thử cảnh báo
                       "cccd": "" if i % 5 == 0 else f"000{i:09d}",
                       "bac": f"{r.randint(1, 5)}/5" if nd == "62" else ""})
    # người đầu lớp N3-01 học thêm lớp N3-02: thử một người nhiều nội dung
    n3 = [h for h in ds if h["lop"] == ["N3-01"]]
    if n3 and cac_lop is None:
        n3[0]["lop"].append("N3-02")
    return ds


def file_noi_bo(loai, moi_lop=3, hat_giong=1, cty=CTY, cac_lop=None, nguoi=None, ngay_qd=datetime(2026, 12, 24)):
    wb = noi_bo(list(NOI_DUNG), GV)
    ct, lh, hv = wb["CÔNG TY"], wb["LỚP HỌC"], wb["HỌC VIÊN"]
    for r, v in {4: cty, 5: "00000-1/HL/2026", 9: "Người Phụ Trách Giả",
                 12: "Số 1 Đường Ví Dụ, TP.Hồ Chí Minh"}.items():
        ct.cell(r, 2, v)
    for nd in loai if ngay_qd else ():
        dong_so, dong_ngay, so = QD[nd]
        ct.cell(dong_so, 2, so)
        ct.cell(dong_ngay, 2, ngay_qd)
    for i, (nd, ma, nhom, noi_dung, kieu, ngay, gv, dt, _) in enumerate(
            l for l in cac_lop or LOP if l[0] in loai):
        ghi(lh, 6 + i, [ma, nhom, noi_dung or None, None, None, ngay, None, GV[LOAI.index(nd) * 2 + gv], None, None,
                        None, None, kieu, nd, dt or None])
    for i, h in enumerate(nguoi or sinh_nguoi(loai, moi_lop, hat_giong)):
        o = {2: h["ten"], 3: h["gt"], 4: h["sinh"], 5: h["cccd"] or None, 7: h["cv"], 9: h["msnv"],
             18: h["bac"] or None}
        o.update({10 + k: m for k, m in enumerate(h["lop"])})
        for c, v in o.items():
            if v is not None:
                hv.cell(6 + i, c, v)
    return wb


def hai_dot(dich="thu_nghiem", moi_lop=3, hat_giong=1, ghi_de=False):
    """Hai file nhập của cùng một công ty giả; đợt 2 có người mới và người đợt 1 quay lại. Trả [đường dẫn]."""
    ds = [os.path.join(dich, f"Dot_{k}_thang_{DOT[k][0]}_gia.xlsx") for k in DOT]
    co = [os.path.basename(p) for p in ds if os.path.exists(p)]
    if co and not ghi_de:
        raise SystemExit("Đã có " + ", ".join(co) + "; thêm --lam-moi để tạo lại.")
    os.makedirs(dich, exist_ok=True)
    truoc = []
    for k, p in zip(DOT, ds):
        cac_lop = DOT[k][1]
        nguoi = sinh_nguoi(LOAI, moi_lop, hat_giong + k - 1, cac_lop, truoc)
        for cu, moi in HOC_TIEP.items() if truoc else ():
            h = next(x for x in truoc if x["lop"] == [cu])
            nguoi.append({**h, "lop": [moi]})
        file_noi_bo(LOAI, cty=CTY_HAI_DOT, cac_lop=cac_lop, nguoi=nguoi, ngay_qd=None).save(p)
        truoc = truoc + nguoi
    return ds


def trung_hoc_vien(dich="thu_nghiem", moi_lop=3, hat_giong=5, ghi_de=False):
    """Hai file nhập có học viên học nhiều lớp: file nội bộ (vài lớp đã có ngày) và danh sách khách (chưa có ngày)."""
    ds = [os.path.join(dich, f"Trung_hoc_vien_{x}_gia.xlsx") for x in ("noi_bo", "khach")]
    co = [os.path.basename(p) for p in ds if os.path.exists(p)]
    if co and not ghi_de:
        raise SystemExit("Đã có " + ", ".join(co) + "; thêm --lam-moi để tạo lại.")
    os.makedirs(dich, exist_ok=True)
    nguoi = sinh_nguoi(LOAI, max(3, moi_lop), hat_giong, LOP_TRUNG)
    for ma, them in HOC_THEM.items():
        h = next(x for x in nguoi if x["lop"][0] == ma)
        h["lop"] += them
        if "DIEN-01" in them:
            h["bac"] = "3/5"
    dau = lambda ma: [x for x in nguoi if x["lop"][0] == ma]
    a, b = dau("N6-01")[1], dau("SCC-01")[1]            # một người ghi hai dòng: cùng họ tên và năm sinh
    b.update(ten=a["ten"], gt=a["gt"], sinh=a["sinh"])
    a, b = dau("N6-01")[2], dau("SCC-01")[2]            # hai người khác nhau: cùng họ tên, khác năm sinh
    b.update(ten=a["ten"], gt=a["gt"], sinh=a["sinh"].replace(year=a["sinh"].year + 1, day=1))
    file_noi_bo(LOAI, cty=CTY_TRUNG, cac_lop=LOP_TRUNG, nguoi=nguoi, ngay_qd=None).save(ds[0])
    chi_44 = [{**h, "lop": [m for m in h["lop"] if m.startswith("N")]} for h in nguoi]
    file_khach(cty=CTY_TRUNG, cac_lop=LOP_TRUNG, nguoi=[h for h in chi_44 if h["lop"]]).save(ds[1])
    return ds


def file_khach(moi_lop=3, hat_giong=1, cty=CTY, cac_lop=None, nguoi=None):
    """Danh sách theo mẫu gửi khách (chỉ NĐ44): ngày học và giảng viên nhập trong app."""
    wb = khach(list(NOI_DUNG))
    wb["THÔNG TIN"]["B4"] = cty
    lop = {l[1]: l for l in cac_lop or LOP}
    dem = {}
    for h in nguoi or sinh_nguoi(("44",), moi_lop, hat_giong):
        for ma in h["lop"]:
            nhom, noi_dung = lop[ma][2], lop[ma][3]
            dem[nhom] = dem.get(nhom, 0) + 1
            dong = [dem[nhom], h["ten"], h["gt"], f"{h['sinh']:%d/%m/%Y}", h["cv"], h["msnv"], h["cccd"] or None,
                    None, None, noi_dung or None, "Đạt", None, "x"]
            for c, v in enumerate(dong, 1):
                wb[f"Nhóm {nhom}"].cell(4 + dem[nhom], c, v)
    return wb


def xoa_dem(ds):
    """Biểu mẫu lưu sẵn dữ liệu cũ (bộ đệm liên kết ngoài, kết quả công thức): bỏ khỏi các BẢN SAO trong ds."""
    for p in ds:
        with open(p, "rb") as f:
            so = So(f.read())
        for phan in so.z.namelist():
            if phan.startswith("xl/externalLinks/") and phan.endswith(".xml"):
                for e in list(so.cay(phan).iter(q("sheetDataSet"))):
                    e.getparent().remove(e)
        for ten in so.sheets:
            for c in so.sheet(ten).data.iter(q("c")):
                v = c.find(q("v"))
                if c.find(q("f")) is not None:           # kết quả lưu sẵn: Excel sẽ tính lại
                    if v is not None:
                        c.remove(v)
                    c.attrib.pop("t", None)
                elif v is not None and c.get("t") == "s" and re.fullmatch(r"\s*0\d{11}\s*", so.chuoi[int(v.text)]):
                    c.remove(v)                          # số CCCD gõ sẵn trong trang in mẫu
                    c.attrib.pop("t", None)
        if "Thong tin cap the" in so.sheets and re.search(r"\bm[aẫ]u\b", unicodedata.normalize("NFC", os.path.basename(p)), re.I):
            for r, hang in so.sheet("Thong tin cap the").hang.items():
                if r >= 16:                              # dòng ví dụ của file mẫu thẻ (có tên người thật)
                    for c in hang:
                        if re.match(r"[A-O]\d", c.get("r")):
                            for con in list(c):
                                c.remove(con)
                            c.attrib.pop("t", None)
            so.bo_calc = True
        so.tinh_lai_khi_mo()
        so.don_chuoi()
        with open(p, "wb") as f:
            f.write(so.luu())


def xoa_hoc_vien_that(ds, loai_so):
    """Sổ NĐ25 và SCC trên Drive có sẵn học viên thật: xóa các dòng đó trong BẢN SAO, giữ định dạng."""
    for p in (x for x in ds if os.path.basename(x).startswith("Theo doi cap chung nhan")):
        with open(p, "rb") as f:
            so = So(f.read())
        sh = so.sheet(TRANG_TINH)
        # xóa thẳng cả ô lẫn công thức trong một lượt (Sheet.xoa_tu quá chậm với sổ hàng nghìn dòng)
        for r, hang in sh.hang.items():
            if r >= VI_TRI[loai_so][0]:
                for c in hang:
                    for con in list(c):
                        c.remove(con)
                    c.attrib.pop("t", None)
        so.bo_calc = True
        so.don_chuoi()                                   # bỏ luôn chuỗi không còn ô nào dùng
        with open(p, "wb") as f:
            f.write(so.luu())


def chep_con_thieu(tu, den):
    """Chép những file chưa có ở đích; trả danh sách file vừa chép. File đã có thì để nguyên."""
    moi = []
    for goc, thu_muc, tep in os.walk(tu):
        thu_muc[:] = [d for d in thu_muc if not d.startswith("SAO LUU")]
        noi = os.path.normpath(os.path.join(den, os.path.relpath(goc, tu)))
        os.makedirs(noi, exist_ok=True)
        for f in tep:
            dich = os.path.join(noi, f)
            if f.startswith("~$") or f == "desktop.ini" or os.path.exists(dich):
                continue
            shutil.copy2(os.path.join(goc, f), dich)
            moi.append(dich)
    return moi


def dung_neu_dang_mo(dich):
    mo = [os.path.basename(p) for p in glob.glob(os.path.join(glob.escape(dich), "**", "*.xlsx"), recursive=True)
          if not os.path.basename(p).startswith("~$") and dang_mo(p)]
    if mo:
        raise SystemExit("Đang mở trong Excel: " + ", ".join(mo) + ". Đóng lại rồi chạy lại; chưa xóa gì.")


def tao(nguon=NGUON, dich="thu_nghiem", loai=LOAI, moi_lop=3, lam_moi=False, hat_giong=1):
    """Trả (thư mục HO SO HUAN LUYEN, [file nhập mới], [thứ đã có nên giữ nguyên])."""
    nam = os.path.join(dich, os.path.basename(os.path.normpath(nguon)))
    if os.path.abspath(nguon) == os.path.abspath(nam):
        raise SystemExit("Thư mục đích trùng thư mục nguồn.")
    moi, giu = [], []
    if lam_moi:
        dung_neu_dang_mo(dich)                         # xóa dở dang sẽ làm bộ thử thiếu file
    # luôn cần HO SO HUAN LUYEN: app lấy nó làm gốc để tìm các thư mục còn lại
    for nd in dict.fromkeys(("44",) + tuple(loai)):
        tu, den = os.path.join(nguon, THU_MUC[nd]), os.path.join(nam, THU_MUC[nd])
        if not os.path.isdir(tu):
            raise SystemExit(f"Không thấy thư mục nguồn: {tu}")
        if lam_moi and os.path.isdir(den):
            shutil.rmtree(den)
        chep = chep_con_thieu(tu, den)
        if not chep:
            giu.append(den)
            continue
        if nd in ("25", "SCC"):
            xoa_hoc_vien_that(chep, {"25": "cn25", "SCC": "scc"}[nd])
        xoa_dem([p for p in chep if p.lower().endswith(".xlsx")])
    viec = {f"Du_lieu_gia_{'SCC' if nd == 'SCC' else 'ND' + nd}.xlsx":
            lambda nd=nd: file_noi_bo((nd,), moi_lop, hat_giong) for nd in loai}
    if len(loai) > 1:
        viec["Du_lieu_gia_tat_ca.xlsx"] = lambda: file_noi_bo(tuple(loai), moi_lop, hat_giong)
    if "44" in loai:
        viec["Danh_sach_khach_gia.xlsx"] = lambda: file_khach(moi_lop, hat_giong)
    for ten, lam in viec.items():
        p = os.path.join(dich, ten)
        if os.path.exists(p) and not lam_moi:
            giu.append(p)
            continue
        lam().save(p)
        moi.append(p)
    return os.path.join(nam, THU_MUC["44"]), moi, giu


def main():
    a = argparse.ArgumentParser(description="Sinh bộ thử nghiệm (MOCK DATA).")
    a.add_argument("--nguon", default=NGUON, help="thư mục HỒ SƠ NĂM ... chứa biểu mẫu")
    a.add_argument("--dich", default="thu_nghiem")
    a.add_argument("--loai", nargs="+", choices=LOAI, default=list(LOAI))
    a.add_argument("--nguoi", type=int, default=3, help="số học viên mỗi lớp (1-30)")
    a.add_argument("--hat-giong", type=int, default=1, help="đổi số này để sinh bộ tên khác")
    a.add_argument("--lam-moi", action="store_true", help="xóa bộ cũ rồi tạo lại")
    a.add_argument("--hai-dot", action="store_true", help="chỉ tạo 2 file nhập của một công ty giả, hai đợt đào tạo")
    a.add_argument("--trung-hoc-vien", action="store_true", help="chỉ tạo 2 file nhập có học viên học nhiều lớp")
    t = a.parse_args()
    if not 1 <= t.nguoi <= 30:
        a.error("--nguoi từ 1 đến 30")
    if t.trung_hoc_vien:
        print("File nhập:", *map(os.path.abspath, trung_hoc_vien(t.dich, t.nguoi, ghi_de=t.lam_moi)), sep="\n  ")
        return
    if t.hai_dot:
        print("File nhập:", *map(os.path.abspath, hai_dot(t.dich, t.nguoi, t.hat_giong, t.lam_moi)), sep="\n  ")
        return
    goc, moi, giu = tao(t.nguon, t.dich, tuple(t.loai), t.nguoi, t.lam_moi, t.hat_giong)
    print("Thư mục hồ sơ để chọn trong app:", os.path.abspath(goc))
    print("File nhập mới:", ", ".join(os.path.basename(x) for x in moi) or "không có")
    if giu:
        print("Đã có, giữ nguyên (dùng --lam-moi để tạo lại):", ", ".join(os.path.basename(x) for x in giu))


if __name__ == "__main__":
    main()
