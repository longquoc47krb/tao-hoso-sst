"""Tạo file nhập mẫu: nội bộ (trống, dữ liệu giả) và danh sách khách có MSNV (trống)."""
import os, sys
from datetime import datetime
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L
from .xlsx_va import doi_phong_file

NAVY, XANH = "0B2545", "0A5FD1"
VIEN = Border(*[Side("thin", "BFC8D6")] * 4)
NOI_DUNG = ["An toàn hóa chất", "Kỹ thuật an toàn điện", "KTAT điện, làm việc trên cao",
            "KTAT làm việc trên cao", "KTAT làm việc trong không gian hạn chế", "KTAT hàn, cắt kim loại"]
GIANG_VIEN = ["Giảng viên A", "Giảng viên B", "Giảng viên C"]


def tieu_de(ws, tieu, ghi_chu):
    ws["A1"], ws["A2"] = tieu, ghi_chu
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"].font = Font(italic=True, color="555555")


def bang(ws, cot, so_dong, dong_vd=True):
    """cot: [(tiêu đề, rộng, ví dụ, định dạng)]. Tiêu đề ở dòng 4; dữ liệu từ dòng 6 (hoặc 5)."""
    for i, (ten, rong, vd, dd) in enumerate(cot, 1):
        o = ws.cell(4, i, ten)
        o.font = Font(bold=True, color="FFFFFF")
        o.fill = PatternFill("solid", fgColor=XANH)
        o.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        o.border = VIEN
        ws.column_dimensions[L(i)].width = rong
        if dong_vd:
            ws.cell(5, i, vd).font = Font(italic=True, color="888888")
        for r in range(6 if dong_vd else 5, so_dong + 1):
            c = ws.cell(r, i)
            c.border = VIEN
            if dd:
                c.number_format = dd
    ws.row_dimensions[4].height = 32
    ws.freeze_panes = "C6" if dong_vd else "C5"


def chon(ws, vung, nguon, go_tay=False):
    dv = DataValidation(type="list", allow_blank=True,
                        formula1=nguon if nguon.startswith("'") else f'"{nguon}"')
    dv.showErrorMessage = not go_tay      # go_tay: được nhập ngoài danh sách
    ws.add_data_validation(dv)
    dv.add(vung)


def ghi(ws, dong, gia_tri):
    for i, v in enumerate(gia_tri, 1):
        if v is not None:
            ws.cell(dong, i, v)


D, NGAY = None, "dd/mm/yyyy"
TOI_DA_LOP, TOI_DA_NGUOI, TOI_DA_BUOI = 100, 3000, 2000
HET_LOP, HET_NGUOI, HET_BUOI = TOI_DA_LOP + 5, TOI_DA_NGUOI + 5, TOI_DA_BUOI + 5   # dòng cuối; dữ liệu từ dòng 6


def noi_bo(noi_dung, gv, du_lieu=False):
    wb = openpyxl.Workbook()
    ct = wb.active
    ct.title = "CÔNG TY"
    tieu_de(ct, "1. CÔNG TY", "Ô nền vàng để nhập. CCCD/hộ chiếu ghi đủ số, định dạng chữ.")
    hang = {4: "Tên công ty (đúng pháp nhân) *", 5: "Số GCT", 6: "Số thứ tự quyết định NĐ44",
            7: "Ngày quyết định NĐ44", 9: "Người phụ trách", 10: "Số giờ phần chung nhóm 3 (8-16, trống là 8)",
            12: "Địa chỉ công ty", 14: "Số thứ tự quyết định NĐ25", 15: "Ngày quyết định NĐ25",
            16: "Số thứ tự quyết định NĐ62", 17: "Ngày quyết định NĐ62",
            18: "Số thứ tự quyết định SCC", 19: "Ngày quyết định SCC"}
    for r, nhan in hang.items():
        ct.cell(r, 1, nhan).font = Font(bold=True)
        o = ct.cell(r, 2)
        o.fill, o.border = PatternFill("solid", fgColor="FFF6CC"), VIEN
        if nhan.startswith("Ngày"):
            o.number_format = NGAY
    ct.column_dimensions["A"].width, ct.column_dimensions["B"].width = 46, 52

    lh = wb.create_sheet("LỚP HỌC")
    tieu_de(lh, "2. LỚP HỌC", "Mỗi lớp một dòng. Đã nhập BUỔI HỌC thì để trống các cột ngày.")
    bang(lh, [("Mã lớp *", 12, "VD: N3-01", D), ("Nhóm", 8, "1-6", D), ("Nội dung (bắt buộc với nhóm 3)", 36, "", D),
              ("Từ ngày", 12, "14/12/2026", NGAY), ("Đến ngày", 12, "17/12/2026", NGAY),
              ("Các ngày học (không liền nhau)", 22, "14,15,17/12/2026", "@"), ("Ngày ký", 12, "", NGAY),
              ("Giảng viên 1 *", 22, "", D), ("Giảng viên 2", 22, "", D), ("Giảng viên 3", 22, "", D),
              ("(trống)", 6, "", D), ("(trống)", 6, "", D), ("Loại huấn luyện", 16, "Trống = Lần đầu", D),
              ("Nghị định", 11, "Trống = 44", D), ("Đối tượng SCC", 20, "Bắt buộc với SCC", D),
              ("Mẫu chứng nhận SCC", 30, "Trống = Ban đầu", D)], HET_LOP)
    for c in "KL":
        lh.column_dimensions[c].hidden = True
    chon(lh, f"M6:M{HET_LOP}", "Lần đầu,Định kỳ,Huấn luyện lại")
    chon(lh, f"N6:N{HET_LOP}", "44,25,62,SCC")
    chon(lh, f"O6:O{HET_LOP}", "Người lao động,Lực lượng sơ cứu")
    chon(lh, f"P6:P{HET_LOP}", "Ban đầu,Ban đầu có nội dung huấn luyện,Nâng cao")
    chon(lh, f"C6:C{HET_LOP}", "'DANH MỤC'!$A$5:$A$104", go_tay=True)
    for c in "HIJ":
        chon(lh, f"{c}6:{c}{HET_LOP}", "'DANH MỤC'!$C$5:$C$104")

    hv = wb.create_sheet("HỌC VIÊN")
    tieu_de(hv, "3. HỌC VIÊN", "Mỗi người một dòng, kể cả khi học nhiều lớp. Chỉ nhập người đạt.")
    bang(hv, [("STT", 6, "", D), ("Họ và tên *", 26, "Nguyễn Văn A", D), ("Giới tính", 9, "Nam/Nữ", D),
              ("Ngày sinh *", 12, "08/03/1996", "@"), ("Số CCCD / hộ chiếu", 16, "001234567890", "@"),
              ("Quốc tịch", 12, "Trống = VN", D), ("Chức vụ *", 22, "", D), ("Đơn vị", 26, "Trống = công ty", D),
              ("MSNV", 12, "", "@")] + [(f"Lớp {i}", 9, "", D) for i in range(1, 7)] +
             [("(trống)", 6, "", D), ("(trống)", 6, "", D), ("Bậc an toàn điện", 12, "1/5 đến 5/5", "@"),
              ("Vị trí làm việc", 22, "", D)], HET_NGUOI)
    for c in "PQ":
        hv.column_dimensions[c].hidden = True
    for r in range(6, HET_NGUOI + 1):
        hv.cell(r, 1, f'=IF(B{r}="","",COUNTA(B$6:B{r}))')
    chon(hv, f"C6:C{HET_NGUOI}", "Nam,Nữ")
    chon(hv, f"R6:R{HET_NGUOI}", "1/5,2/5,3/5,4/5,5/5")
    chon(hv, f"J6:O{HET_NGUOI}", f"'LỚP HỌC'!$A$6:$A${HET_LOP}")

    bh = wb.create_sheet("BUỔI HỌC")
    tieu_de(bh, "4. BUỔI HỌC", "Trạng thái chỉ ghi Đã học khi buổi đã kết thúc. Cột vắng: STT học viên, cách nhau dấu phẩy.")
    bang(bh, [("Ngày *", 12, "14/12/2026", NGAY), ("Từ giờ *", 9, "07:30", "hh:mm"), ("Đến giờ *", 9, "11:30", "hh:mm"),
              ("Phút nghỉ", 9, "", D)] + [(f"Mã lớp {i}", 10, "", D) for i in range(1, 5)] +
             [("Giảng viên *", 22, "", D), ("STT vắng", 14, "2,5", "@"), ("(trống)", 6, "", D), ("(trống)", 6, "", D),
              ("Công ty học chung", 26, "", D), ("Mã lớp 5", 10, "", D), ("Mã lớp 6", 10, "", D),
              ("Trạng thái", 12, "Dự kiến", D)], HET_BUOI)
    for c in "KL":
        bh.column_dimensions[c].hidden = True
    chon(bh, f"P6:P{HET_BUOI}", "Dự kiến,Đã học,Hủy")
    chon(bh, f"I6:I{HET_BUOI}", "'DANH MỤC'!$C$5:$C$104")
    for c in "EFGHNO":
        chon(bh, f"{c}6:{c}{HET_BUOI}", f"'LỚP HỌC'!$A$6:$A${HET_LOP}")

    dm = wb.create_sheet("DANH MỤC")
    tieu_de(dm, "DANH MỤC", "Thêm nội dung hoặc giảng viên vào dòng trống kế tiếp.")
    dm["A4"], dm["C4"] = "Nội dung nhóm 3", "Giảng viên"
    dm["A4"].font = dm["C4"].font = Font(bold=True)
    dm.column_dimensions["A"].width, dm.column_dimensions["C"].width = 44, 30
    for i, v in enumerate(noi_dung):
        dm.cell(5 + i, 1, v)
    for i, v in enumerate(gv):
        dm.cell(5 + i, 3, v)
    if du_lieu:
        _du_lieu_noi_bo(ct, lh, hv, bh)
    return wb


def _du_lieu_noi_bo(ct, lh, hv, bh):
    n = lambda d: datetime(2026, 12, d)
    for r, v in {4: "CÔNG TY TNHH VÍ DỤ ABC", 5: "00000-1/HL/2026", 6: 99, 7: n(22), 9: "Người phụ trách A",
                 12: "Số 1 Đường Ví Dụ, TP.Hồ Chí Minh", 14: 98, 15: n(22), 16: 97, 17: n(22),
                 18: 96, 19: n(22)}.items():
        ct.cell(r, 2, v)
    lop = [("N1", 1, "", "14,15/12/2026", "44", "Lần đầu", ""),
           ("N3-01", 3, "KTAT làm việc trên cao", "07,08,09/12/2026", "44", "Lần đầu", ""),
           ("HC1-01", 1, "", "10/12/2026", "25", "Lần đầu", ""),
           ("DIEN-01", None, "", "16,17,18/12/2026", "62", "Lần đầu", ""),
           ("SCC-01", None, "", "19,21/12/2026", "SCC", "Lần đầu", "Lực lượng sơ cứu")]
    for i, (ma, nhom, nd, ngay, ndinh, loai, dt) in enumerate(lop):
        ghi(lh, 6 + i, [ma, nhom, nd or None, None, None, ngay, None, GIANG_VIEN[i % 3], None, None,
                        None, None, loai, ndinh, dt or None])
    nguoi = [("Nguyễn Văn Mẫu", "Nam", 1978, "Giám đốc", "N1", None), ("Trần Thị Ví Dụ", "Nữ", 1985, "Trưởng phòng", "N1", None),
             ("Phạm Văn Một", "Nam", 1989, "Thợ hàn", "N3-01", None), ("Võ Thị Ba", "Nữ", 1995, "Thủ kho", "HC1-01", None),
             ("Đặng Văn Bốn", "Nam", 1998, "Nhân viên điện", "DIEN-01", "3/5"), ("Hoàng Văn Hai", "Nam", 1992, "Tổ trưởng", "SCC-01", None)]
    for i, (ten, gt, nam, cv, ma, bac) in enumerate(nguoi):
        r = 6 + i
        for c, v in {2: ten, 3: gt, 4: datetime(nam, 3, i + 1), 5: f"000{i + 1}", 7: cv, 9: f"00{i + 1:03d}",
                     10: ma, 18: bac}.items():
            if v is not None:
                hv.cell(r, c, v)


COT_KHACH = [("STT", 6), ("Họ và tên *", 28), ("Giới tính *", 10), ("Ngày sinh *", 13), ("Chức vụ *", 24),
             ("MSNV", 12), ("Số CCCD / hộ chiếu", 18), ("Đơn vị / nơi làm việc", 28), ("Quốc tịch", 12),
             ("Nội dung huấn luyện", 38), ("Kết quả", 12), ("Định kỳ", 9), ("Lần đầu", 9)]


def khach(noi_dung):
    wb = openpyxl.Workbook()
    tt = wb.active
    tt.title = "THÔNG TIN"
    tieu_de(tt, "DANH SÁCH HỌC VIÊN HUẤN LUYỆN AN TOÀN, VỆ SINH LAO ĐỘNG",
            "Công ty TNHH Huấn luyện An toàn Miền Nam (SST). CCCD/hộ chiếu ghi đủ số.")
    for r, nhan in enumerate(["Tên công ty (đúng pháp nhân) *", "Địa chỉ", "Người liên hệ", "Điện thoại"], 4):
        tt.cell(r, 1, nhan).font = Font(bold=True)
        tt.cell(r, 2).fill, tt.cell(r, 2).border = PatternFill("solid", fgColor="FFF6CC"), VIEN
    huong = ["Điền mỗi người vào sheet đúng nhóm:", "Nhóm 1: người làm công tác quản lý", "Nhóm 2: người làm công tác an toàn",
             "Nhóm 3: công việc có yêu cầu nghiêm ngặt (mỗi dòng một nội dung)", "Nhóm 4: người lao động khác",
             "Nhóm 5: người làm công tác y tế", "Nhóm 6: an toàn, vệ sinh viên",
             "Đánh dấu x vào cột Định kỳ hoặc Lần đầu (để trống tính là Lần đầu)."]
    for i, v in enumerate(huong):
        tt.cell(10 + i, 1, v)
    tt.column_dimensions["A"].width, tt.column_dimensions["B"].width = 40, 56
    for n in range(1, 7):
        ws = wb.create_sheet(f"Nhóm {n}")
        tieu_de(ws, f"NHÓM {n}", "Mỗi dòng một người. Nhóm 3: người học nhiều nội dung thì ghi nhiều dòng.")
        cot = [(t, r, "", "@" if t.startswith(("Ngày sinh", "4 số", "MSNV")) else D)
               for t, r in COT_KHACH]
        bang(ws, cot, TOI_DA_NGUOI + 4, dong_vd=False)
        chon(ws, f"C5:C{TOI_DA_NGUOI + 4}", "Nam,Nữ")
        chon(ws, f"K5:K{TOI_DA_NGUOI + 4}", "Đạt,Không đạt")
        chon(ws, f"L5:M{TOI_DA_NGUOI + 4}", "x")
        if n == 3:
            chon(ws, f"J5:J{TOI_DA_NGUOI + 4}", "'DANH MỤC'!$A$2:$A$100", go_tay=True)
    dm = wb.create_sheet("DANH MỤC")
    dm["A1"] = "Nội dung nhóm 3"
    dm.column_dimensions["A"].width = 44
    for i, v in enumerate(noi_dung):
        dm.cell(2 + i, 1, v)
    return wb


def tao(thu_muc, file_cu=None):
    nd, gv = NOI_DUNG, []
    if file_cu:
        dm = openpyxl.load_workbook(file_cu, read_only=True)["DANH MỤC"]
        hang = [r for r in dm.iter_rows(min_row=5, max_col=3, values_only=True)]
        nd = [r[0] for r in hang if r[0]] or nd
        gv = [r[2] for r in hang if len(r) > 2 and r[2]]
    os.makedirs(thu_muc, exist_ok=True)
    for ten, wb in {"Mau_nhap_ho_so_huan_luyen_SST.xlsx": noi_bo(nd, gv),
                    "Du_lieu_gia_nhap_noi_bo.xlsx": noi_bo(nd, GIANG_VIEN, True),
                    "Mau_danh_sach_hoc_vien_SST_co_MSNV.xlsx": khach(nd)}.items():
        wb.save(os.path.join(thu_muc, ten))
        doi_phong_file(os.path.join(thu_muc, ten))


