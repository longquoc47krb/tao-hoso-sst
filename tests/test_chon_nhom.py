"""Danh sách không nhận dạng được: chọn nhóm bằng tay. Dữ liệu giả (MOCK DATA)."""
import os
from datetime import date

import openpyxl

from sst import chon_nhom as C
from sst.chon_ngay import la_ngay_nghi, rut_gon
from sst.co_ban import BoDuLieu, HocVien, chu_ho_ten, doc_cac_ngay
from sst.kiem_tra import tim_trung
from sst import ghi_du_lieu as G
from sst import phien as P
from sst.xlsx_va import So, _duong_lien_ket
from sst.doc_file import doc_file


def _luu(tmp_path, sheets, gop=()):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for ten, hang in sheets.items():
        ws = wb.create_sheet(ten)
        for r in hang:
            ws.append(r)
    for sheet, vung in gop:
        wb[sheet].merge_cells(vung)
    f = str(tmp_path / "ds.xlsx")
    wb.save(f)
    return f


def _cau_hinh(luoi, sheet, **them):
    dong = C.doan_dong_tieu_de(luoi[sheet])
    return {"kieu": "sheet", "nhom": C.BO_QUA, "cot_nhom": None, "gia_tri": {}, "danh_dau": {}, "dong": dong, "cot": C.doan_cot(C.tieu_de_cot(luoi[sheet], dong)), **them}


def _nguoi(bo):
    return {h.ho_ten: h.lop for h in bo.hoc_vien}


def test_moi_sheet_mot_nhom(tmp_path):
    f = _luu(tmp_path, {"Quản lý": [["DANH SÁCH"], ["Họ tên", "Năm sinh"], ["Người Thử A", 1990]],
                        "Thợ": [["Họ tên", "Năm sinh"], ["Người Thử A", 1990], ["Người Thử B", 1991]],
                        "Ghi chú": [["không lấy"]]})
    luoi = C.doc_luoi(f)
    ch = {s: _cau_hinh(luoi, s, nhom=n) for s, n in
          (("Quản lý", "ATVSLĐ nhóm 1"), ("Thợ", "ATVSLĐ nhóm 4"), ("Ghi chú", C.BO_QUA))}
    ch["Ghi chú"]["kieu"] = "bo"
    bo, bo_qua = C.lap_bo(luoi, ch)
    assert _nguoi(bo) == {"Người Thử A": ["N1-01", "N4-01"], "Người Thử B": ["N4-01"]}
    assert not bo_qua


def test_cot_ghi_nhom(tmp_path):
    f = _luu(tmp_path, {"DS": [["Họ và tên", "Khối", "Nội dung"], ["Người Thử A", "VP", ""],
                               ["Người Thử B", "Xưởng", "KTAT hàn, cắt kim loại"], ["Người Thử C", "Xưởng", ""],
                               ["Người Thử D", "Khác", ""]]})
    luoi = C.doc_luoi(f)
    ch = _cau_hinh(luoi, "DS", cot_nhom=1, gia_tri={"VP": "ATVSLĐ nhóm 1", "Xưởng": C.N3_THEO_COT})
    bo, bo_qua = C.lap_bo(luoi, {"DS": {**ch, "kieu": "cot"}})
    assert _nguoi(bo) == {"Người Thử A": ["N1-01"], "Người Thử B": ["N3-01"]}
    assert [(t, ly) for _, _, t, ly in bo_qua] == [("Người Thử C", "nhóm 3 chưa có nội dung"),
                                                    ("Người Thử D", "chưa có nhóm")]


def test_ma_tran_tieu_de_gop(tmp_path):
    f = _luu(tmp_path, {"DS": [["STT", "Họ và tên", "Lớp học", None, None],
                               [None, None, "Nhóm 1", "Sơ cấp cứu - người lao động", "Hóa chất nhóm 2"],
                               [1, "Người Thử A", "x", "x", None], [2, "Người Thử B", None, "0", "✓"]]},
             gop=[("DS", "A1:A2"), ("DS", "B1:B2"), ("DS", "C1:E1")])
    luoi = C.doc_luoi(f)
    ch = _cau_hinh(luoi, "DS")
    assert ch["dong"] == 1 and ch["cot"]["ten"] == 1
    td = C.tieu_de_cot(luoi["DS"], 1)
    ch["danh_dau"] = {c: C.goi_y(td[c]) for c in (2, 3, 4)}
    bo, _ = C.lap_bo(luoi, {"DS": {**ch, "kieu": "matran"}})
    assert _nguoi(bo) == {"Người Thử A": ["N1-01", "SCC-01"], "Người Thử B": ["HC2-01"]}


def test_trung_ten_cung_lop_khong_gop(tmp_path):
    f = _luu(tmp_path, {"DS": [["Họ tên"], ["Người Thử A"], ["Người Thử A"]]})
    luoi = C.doc_luoi(f)
    bo, _ = C.lap_bo(luoi, {"DS": _cau_hinh(luoi, "DS", nhom="ATVSLĐ nhóm 2")})
    assert len(bo.hoc_vien) == 2


def test_tao_file_nhap_tu_nhom_chon(tmp_path):
    f = _luu(tmp_path, {"A": [["Họ tên", "CCCD"], ["Người Thử A", "000000000001"]]})
    luoi = C.doc_luoi(f)
    bo, _ = C.lap_bo(luoi, {"A": _cau_hinh(luoi, "A", nhom="An toàn điện NĐ 62")})
    dich = str(tmp_path / "nhap.xlsx")
    P.tao_file_noi_bo(f, dich, bo=bo)
    lai = doc_file(dich)
    assert [(l.ma, l.nghi_dinh) for l in lai.lop] == [("DIEN-01", "62")]
    assert lai.hoc_vien[0].cccd == "000000000001"


def test_ngay_tren_lich():
    ds = [date(2027, 1, 4), date(2026, 12, 15), date(2026, 12, 14)]
    assert rut_gon(ds) == "14,15/12/2026, 04/01/2027"
    assert doc_cac_ngay(rut_gon(ds)) == sorted(ds)
    cfg = {"ngay_le_co_dinh": ["01/01"], "ngay_le_them": {"2027": ["08/02/2027"]}}
    assert all(la_ngay_nghi(d, cfg) for d in (date(2026, 12, 13), date(2027, 1, 1), date(2027, 2, 8)))
    assert not la_ngay_nghi(date(2026, 12, 14), cfg)


def test_cong_ty_viet_hoa_ngay_sinh_dang_chu_noi_dung_go_tay(tmp_path):
    f = _luu(tmp_path, {"A": [["Họ tên", "Ngày sinh"], ["Người Thử A", "6/5/1990"], ["Người Thử B", 1991]]})
    luoi = C.doc_luoi(f)
    nhom = "ATVSLĐ nhóm 3 – Vận hành nồi hơi"
    bo, _ = C.lap_bo(luoi, {"A": _cau_hinh(luoi, "A", nhom=nhom)})
    bo.cong_ty = "Công ty thử nghiệm"
    dich = str(tmp_path / "nhap.xlsx")
    P.tao_file_noi_bo(f, dich, bo=bo)
    hv = openpyxl.load_workbook(dich)["HỌC VIÊN"]
    assert (hv["D6"].value, hv["D7"].value) == ("06/05/1990", "1991")
    lai = doc_file(dich)
    assert lai.cong_ty == "CÔNG TY THỬ NGHIỆM" and lai.lop[0].noi_dung == "Vận hành nồi hơi"


def test_hang_phan_cach_to_den(tmp_path):
    f = _luu(tmp_path, {"S": [[1, "Người Thử A"]]})
    so = So(open(f, "rb").read())
    G._hang_phan_cach(so, so.sheet("S"), 2, "cn44", False)
    out = tmp_path / "ra.xlsx"
    out.write_bytes(so.luu())
    ws = openpyxl.load_workbook(out)["S"]
    assert all(ws[f"{c}2"].fill.fgColor.rgb == "FF000000" and ws[f"{c}2"].value is None for c in "ABM")
    assert ws["B1"].value == "Người Thử A" and ws["B1"].fill.patternType is None


def test_ho_ten_viet_hoa_dau_tu():
    assert [chu_ho_ten(x) for x in ("NGUYỄN  VĂN ĐỨC", "trần thị ánh", "H'MÔNG THỬ")] == \
        ["Nguyễn Văn Đức", "Trần Thị Ánh", "H'Mông Thử"]


def test_tim_trung():
    hv = lambda i, ten, sinh, cccd="", msnv="": HocVien(i, ten, sinh, cccd=cccd, msnv=msnv, dong=i)
    bo = BoDuLieu(hoc_vien=[hv(1, "Người Thử A", 1990, "000000000001"), hv(2, "Người Thu A", 1990, "000000000001"),
                            hv(3, "Người Thử B", 1991), hv(4, "Người Thử B", 1992),
                            hv(5, "Người Thử C", 1993, msnv="M1"), hv(6, "Người Thử D", 1994, msnv="m1"),
                            hv(7, "Người Thử E", 1995), hv(8, "người thử e", date(1995, 2, 3)),
                            hv(9, "Người Thử G", None), hv(10, "Người Thử G", None)])
    assert [(ly, chac, [h.stt for h in ds]) for ly, chac, ds in tim_trung(bo)] == [
        ("Cùng số CCCD", True, [1, 2]), ("Cùng họ tên và năm sinh", True, [7, 8]), ("Cùng MSNV", True, [5, 6])]


def _gop(tmp_path):
    return _luu(tmp_path, {
        "THÔNG TIN": [["Tên công ty", "Công ty thử nghiệm"]],
        "Nhóm 1": [["Họ và tên", "Ngày sinh", "Định kỳ"], ["Người Thử A", "01/02/1990", ""], ["Người Thử B", "1991", "x"]],
        "Hóa chất": [["Họ và tên", "Ngày sinh", "Khối"], ["NGƯỜI THỬ A", "01/02/1990", "Hóa chất nhóm 2"],
                     ["Người Thử C", "1992", "Hóa chất nhóm 1"]],
        "Tổng hợp": [["Họ và tên", "Ngày sinh", "Bậc", "Nhóm 3 - KTAT hàn", "An toàn điện NĐ 62", "Lý thuyết", "Thực hành"],
                     ["Người Thử A", "01/02/1990", "3/5", "x", "x", 90, 90], ["Người Thử D", "1993", "2/5", None, "x", 60, 90]],
        "Sơ cấp cứu": [["Họ và tên", "Ngày sinh"], ["Người Thử C", "1992"]]})


def test_mot_file_nhieu_loai_ho_so(tmp_path):
    luoi = C.doc_luoi(_gop(tmp_path))
    assert not C.tu_doc_duoc(luoi)
    ch = C.lay_cau_hinh(str(tmp_path / "nho.json"), luoi)
    assert {s: c["kieu"] for s, c in ch.items()} == {
        "THÔNG TIN": "bo", "Nhóm 1": "sheet", "Hóa chất": "cot", "Tổng hợp": "matran", "Sơ cấp cứu": "sheet"}
    try:                                   # chưa rõ đối tượng SCC: phải chặn, không bỏ qua im lặng
        C.lap_bo(luoi, ch)
        assert False
    except ValueError as e:
        assert "Sơ cấp cứu" in str(e)
    ch["Sơ cấp cứu"]["nhom"] = "Sơ cấp cứu – người lao động"
    bo, bo_qua = C.lap_bo(luoi, ch)
    assert _nguoi(bo) == {"Người Thử A": ["N1-01", "HC2-01", "N3-01", "DIEN-01"], "Người Thử B": ["N1-02"],
                          "Người Thử C": ["HC1-01", "SCC-01"]}
    assert {l.ma: l.loai for l in bo.lop}["N1-02"] == "Định kỳ"
    assert next(l for l in bo.lop if l.ma == "N3-01").noi_dung == "KTAT hàn"
    assert bo.hoc_vien[0].bac_dien == "3/5" and bo.cong_ty == "Công ty thử nghiệm"
    assert [(t, ly) for _, _, t, ly in bo_qua] == [("Người Thử D", "điểm không đạt")]


def test_nho_cach_chia(tmp_path):
    luoi, nho = C.doc_luoi(_gop(tmp_path)), str(tmp_path / "nho.json")
    ch = C.lay_cau_hinh(nho, luoi)
    ch["Sơ cấp cứu"]["nhom"] = "Sơ cấp cứu – lực lượng sơ cứu"
    ch["Tổng hợp"]["kieu"] = "bo"
    C.nho_cau_hinh(nho, luoi, ch)
    lai = C.lay_cau_hinh(nho, luoi)
    assert lai["Sơ cấp cứu"]["nhom"] == "Sơ cấp cứu – lực lượng sơ cứu"
    assert lai["Tổng hợp"]["kieu"] == "matran"            # có người thì không tự bỏ qua lần nữa
    assert "Người Thử" not in open(nho, encoding="utf-8").read()


def test_lien_ket_giu_chu_co_dau():
    assert _duong_lien_ket("../THE AT 2027/THE AT CÔNG TY A&B 50%.xlsx") == "../THE%20AT%202027/THE%20AT%20CÔNG%20TY%20A%26B%2050%25.xlsx"


def test_nhan_dang_file_the(tmp_path):
    goc = tmp_path / "HỒ SƠ NĂM 2027" / "HO SO HUAN LUYEN"
    d = goc / "THE AT 2027"
    d.mkdir(parents=True)
    for ten in ("0 THE AT mẫu", "THE AT CÔNG TY TNHH THỬ NGHIỆM", "THE AT CÔNG TY KHÁC HẲN"):
        (d / f"{ten}.xlsx").write_bytes(b"")
    nd = lambda cty: G.nhan_dang_the(str(goc), "44", cty)
    ten = lambda ds: [os.path.basename(f) for f in ds]
    tt, p, ds = nd("CÔNG TY TNHH THỬ NGHIỆM")
    assert tt == "co" and ten([p]) == ["THE AT CÔNG TY TNHH THỬ NGHIỆM.xlsx"] and len(ds) == 2
    assert nd("CÔNG TY HOÀN TOÀN MỚI")[0] == "moi"
    tt, p, ds = nd("CÔNG TY CP THỬ NGHIỆM")
    assert (tt, p, ten(ds)[0]) == ("gan", None, "THE AT CÔNG TY TNHH THỬ NGHIỆM.xlsx")
    moi, mau = G.file_the(str(goc), "44", "CÔNG TY CP THỬ NGHIỆM", G.THE_MOI)     # xác nhận là công ty mới
    assert ten([moi, mau]) == ["THE AT CÔNG TY CP THỬ NGHIỆM.xlsx", "0 THE AT mẫu.xlsx"]

def test_nhan_dang_file_the_dien(tmp_path, monkeypatch):
    d = tmp_path / "TH ATD"
    d.mkdir()
    for ten in ("THE ATD NĐ62 mẫu", "THE ATD NĐ62 CÔNG TY TNHH THỬ NGHIỆM"):
        (d / f"{ten}.xlsx").write_bytes(b"")
    monkeypatch.setattr(G, "thu_muc_nghi_dinh", lambda goc, nd: str(tmp_path))
    nd = lambda cty: G.nhan_dang_the(str(tmp_path), "62", cty)
    assert nd("CÔNG TY TNHH THỬ NGHIỆM")[0] == "co"
    assert nd("CÔNG TY HOÀN TOÀN MỚI")[0] == "moi"
    assert nd("CÔNG TY CP THỬ NGHIỆM")[0] == "gan"
    moi, mau = G.file_the(str(tmp_path), "62", "CÔNG TY CP THỬ NGHIỆM", G.THE_MOI)
    assert os.path.basename(moi) == "THE ATD NĐ62 CÔNG TY CP THỬ NGHIỆM.xlsx" and "mẫu" in os.path.basename(mau)


def test_tim_goc(tmp_path):
    goc = tmp_path / "HỒ SƠ NĂM 2027" / "HO SO HUAN LUYEN"
    (goc / "THE AT 2027").mkdir(parents=True)
    (tmp_path / "khac").mkdir()
    for d in (goc, goc.parent, goc / "THE AT 2027"):
        assert G.tim_goc(str(d)) == str(goc)
    assert G.tim_goc(str(tmp_path / "khac")) is None and G.tim_goc("") is None


def test_danh_muc(tmp_path):
    from sst.danh_muc import DanhMuc
    from sst.o_goi_y import loc
    tep = str(tmp_path / "danh_muc.json")
    dm = DanhMuc(tep, {"giang_vien": ["Giảng Viên Giả A", "Trần Thử Đạt"]})
    assert dm.them("giang_vien", "Lê  Thử Hoa, trần thử đạt\nPhạm Thử Yên") == ["Lê Thử Hoa", "Phạm Thử Yên"]
    assert dm.them("noi_dung", "Nhóm 3 - Lái máy A, máy B") == ["Lái máy A, máy B"]
    dm.xoa("giang_vien", ["Giảng Viên Giả A", "Phạm Thử Yên"])
    dm = DanhMuc(tep, {"giang_vien": ["Giảng Viên Giả A", "Trần Thử Đạt"]})       # mở lại app
    assert dm.lay("giang_vien") == ["Trần Thử Đạt", "Lê Thử Hoa"]
    dm.them("giang_vien", "Giảng Viên Giả A")
    assert dm.lay("giang_vien")[0] == "Giảng Viên Giả A" and "Lái máy A, máy B" in dm.lay("noi_dung")
    assert loc(["Trần Thử Đạt", "Lê Thử Hoa", "Đạt Thử"], "dat") == ["Trần Thử Đạt", "Đạt Thử"]
    assert loc(["Trần Thử Đạt", "Lê Thử Hoa"], "hoa le") == ["Lê Thử Hoa"]


def test_nhan_dien_cong_ty(tmp_path):
    from sst.ten_cong_ty import theo_nhan, trong_cau
    for chu, dung in (("DANH SÁCH HỌC VIÊN CÔNG TY TNHH THỬ MỘT THAM GIA HUẤN LUYỆN", "CÔNG TY TNHH THỬ MỘT"),
                      ("Cty CP Thử Hai - Địa chỉ: Q1", "Công ty CP Thử Hai"), ("DS HOC VIEN CONG TY THU BA 2026", "CONG TY THU BA 2026"),
                      ("Kính gửi: Công ty TNHH Thử", ""), ("Công ty TNHH Huấn luyện An toàn Miền Nam (SST)", ""),
                      ("Danh sách công ty", ""), ("Phòng sản xuất", "")):
        assert trong_cau(chu) == dung, chu
    for hang, dung in (([None, "1. Đơn vị: Công ty Thử"], "Công ty Thử"), (["Tên công ty", "Tên công ty", "Thử Bốn"], "Thử Bốn"),
                       (["STT", "Doanh nghiệp: Thử Năm"], "Thử Năm"), (["Đơn vị: Xưởng 1"], ""),
                       (["Đơn vị huấn luyện: Công ty Thử"], ""), (["Công ty", "Chức vụ"], "")):
        assert theo_nhan([hang]) == dung, hang
    nguoi = [["Người Thử A", 1990, "Công ty Thử Sáu"], ["Người Thử B", 1991, "CTY THỬ SÁU"]]
    td = ["Họ và tên", "Năm sinh", "Công ty"]

    def bo(hang, ten_file="ds.xlsx"):
        dong = hang.index(next(r for r in hang if r[0] == "Họ và tên"))
        luoi = {"A": hang}
        ch = {"A": {"kieu": "sheet", "dong": dong, "cot": C.doan_cot(C.tieu_de_cot(hang, dong)), "nhom": "ATVSLĐ nhóm 4"}}
        return C.lap_bo(luoi, ch, duong_dan=ten_file)[0]
    assert bo([td] + nguoi).cong_ty == "Công ty Thử Sáu"                                    # cột Công ty
    assert bo([["CÔNG TY THỬ BẢY"] * 2, td[:2], nguoi[0][:2]]).cong_ty == "CÔNG TY THỬ BẢY"  # tiêu đề gộp ô
    assert bo([td[:2], nguoi[0][:2]], "DS_Công ty Thử Tám.xlsx").cong_ty == "Công ty Thử Tám"
    nhieu = bo([td] + nguoi + [["Người Thử C", 1992, "Công ty Thử Chín"]])
    assert nhieu.cong_ty == "" and "2 tên công ty" in str(nhieu.loi[0])                     # không tự chọn
