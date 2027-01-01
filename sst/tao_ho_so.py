"""Tạo hồ sơ một nghị định: ghi dữ liệu trước, file quyết định sau (mục 4)."""
import os
from .an_toan import ghi_nhieu_file, dang_mo
from .ghi_du_lieu import file_theo_doi, chuan_bi, thuc_hien, file_the, la_so_chung
from .quyet_dinh import dung_quyet_dinh, duong_dan_qd, canh_bao_trung_so, file_mau
from .trang_the import BIA, goi_y_trang
from .xlsx_va import So


def tao_ho_so(goc, bo, nd, cfg, thu_muc_luu=None, so_bat_dau=None, chon_file_the=None,
              chon_can_cu_scc=None, tao_lai=False, chon_so=None, gop_nhom3=False, cot_msnv=False, nguon_ds=None):
    """Cập nhật file theo dõi chứng nhận, file thẻ của công ty; xuất sổ theo dõi vào thu_muc_luu
    (để trống: thư mục tháng). Trả {'da_ghi', 'canh_bao', 'muc'}.
    Lỗi trước khi ghi thì chưa file nào đổi.
    gop_nhom3: các nội dung nhóm 3 chung một sổ thẻ trong file quyết định.
    cot_msnv: thêm cột MSNV giữa STT và Họ tên trong các sổ theo dõi.
    nguon_ds: file danh sách gốc, để sổ nhóm 4 tra VLOOKUP.
    tao_lai: cho ghi đè quyết định đã có (bản cũ vào SAO LUU APP), sửa các dòng sổ và giữ số cũ."""
    if nd not in bo.so_qd:
        raise ValueError(f"Chưa có số và ngày quyết định cho loại hồ sơ {nd}.")
    cfg = dict(cfg, chon_can_cu_scc=chon_can_cu_scc, chon_so=chon_so, gop_nhom3=gop_nhom3,
               cot_msnv=cot_msnv, nguon_ds=nguon_ds)
    dich = duong_dan_qd(goc, bo, nd, thu_muc_luu)
    qd_cu = None
    if os.path.exists(dich):
        if not tao_lai:
            raise FileExistsError(f"Đã có {os.path.basename(dich)}, không ghi đè.")
        if dang_mo(dich):
            raise RuntimeError(f"{os.path.basename(dich)} đang mở.")
        with open(dich, "rb") as f:
            qd_cu = f.read()
    canh_bao = canh_bao_trung_so(goc, bo, nd, os.path.basename(dich) if qd_cu else None)
    file_mau(goc, nd, bo.so_qd[nd][1].month)                  # thiếu mẫu thì dừng sớm
    kh = chuan_bi(goc, bo, nd, cfg, so_bat_dau, chon_file_the, tao_lai=tao_lai)
    the = None
    if nd == "62" or any(m.loai == "the44" for m in kh.muc):
        the = next((v[0] for v in kh.viec if os.path.basename(os.path.dirname(v[0])).startswith(("THE AT", "TH ATD"))),
                   None) or file_the(goc, nd, bo.cong_ty, chon_file_the)[0]
    # dựng thử trước khi ghi để lỗi mẫu không làm dở dang
    dich, noi_dung = dung_quyet_dinh(goc, bo, nd, kh.muc, cfg, the, thu_muc=thu_muc_luu, canh_bao=canh_bao)
    if dang_mo(dich):
        raise RuntimeError(f"{os.path.basename(dich)} đang mở.")
    thuc_hien(kh)
    ghi_nhieu_file([(dich, noi_dung, qd_cu)], lambda p, b: So(b))
    if qd_cu:
        canh_bao.append("Đã tạo lại hồ sơ. Bản cũ nằm trong thư mục SAO LUU APP cạnh từng file.")
    da_ghi = [v[0] for v in kh.viec] + [dich]
    the44 = [m for m in kh.muc if m.loai == "the44"]
    if the44:
        trang, qua = goi_y_trang([f"Nhóm 3 - {m.lop.noi_dung}" for m in the44])
        if any(m.hv.msnv for m in kh.muc if m.loai == "the44"):
            trang += " MSNV"
        if not any("khác mẫu" in c for c in kh.canh_bao):
            canh_bao.append(f"In thẻ nhóm 3 từ {os.path.basename(the)}: mặt trước sheet '{BIA}', mặt sau sheet '{trang}'.")
        canh_bao += [f"Nội dung dài quá 3 dòng, in thẻ sẽ mất chữ, hãy rút gọn: {nd_}" for nd_ in qua]
        if len(the44) > 9:
            canh_bao.append(f"Mỗi trang in 9 thẻ: in xong thì sửa ô F7 của sheet '{BIA}' thành số tiếp theo.")
    for n in sorted({m.lop.nhom for m in kh.muc if m.loai == "cn44"}):
        if la_so_chung(file_theo_doi(goc, nd, n, chon_so)):
            so_cn = ", ".join(str(m.so) for m in kh.muc if m.loai == "cn44" and m.lop.nhom == n)
            canh_bao.append(f"Chứng nhận N{n}: in từ sheet 'In' của file theo dõi (ô E32 chọn N{n}, ô E33 gõ số {so_cn}).")
    if nd == "SCC" and any(max(m.ngay).isoformat() >= "2027-01-15" for m in kh.muc):
        canh_bao.append("Sổ sơ cấp cứu dùng mẫu mới (Phụ lục VI): hãy đối chiếu với bản Thông tư 58 đã ký.")
        thieu = [m.hv.ho_ten for m in kh.muc if m.hv.gioi_tinh.strip().lower() not in ("nam", "nữ")]
        if thieu:
            canh_bao.append("Chưa có giới tính nên cột Năm sinh để trống: " + ", ".join(thieu))
    if nd == "SCC":
        canh_bao.append("Nhắc: người lao động đã có giấy chứng nhận ATVSLĐ được miễn học SCC (không áp dụng "
                        "cho lực lượng sơ cứu). App không tự loại tên.")
    return {"da_ghi": da_ghi, "canh_bao": canh_bao + kh.canh_bao, "muc": kh.muc}
