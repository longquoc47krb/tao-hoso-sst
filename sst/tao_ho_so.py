"""Tạo hồ sơ một nghị định: ghi dữ liệu trước, file quyết định sau (mục 4)."""
import os
import re
from .an_toan import ghi_nhieu_file, dang_mo
from .file_in import file_in_chung_nhan, file_in_the
from .ghi_du_lieu import file_theo_doi, chuan_bi, thuc_hien, file_the, la_so_chung
from .quyet_dinh import dung_quyet_dinh, duong_dan_qd, canh_bao_trung_so, file_mau
from .xlsx_va import So


def tao_ho_so(goc, bo, nd, cfg, thu_muc_ket_qua=None, so_bat_dau=None, chon_file_the=None,
              chon_can_cu_scc=None, tao_lai=False):
    """Trả {'da_ghi': [...], 'canh_bao': [...], 'muc': [...]}. Lỗi trước khi ghi thì chưa file nào đổi.
    tao_lai: cho ghi đè quyết định đã có (bản cũ vào SAO LUU APP), sửa các dòng sổ và giữ số cũ."""
    if nd not in bo.so_qd:
        raise ValueError(f"Chưa có số và ngày quyết định cho loại hồ sơ {nd}.")
    cfg = dict(cfg, chon_can_cu_scc=chon_can_cu_scc)
    dich = duong_dan_qd(goc, bo, nd)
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
    dich, noi_dung = dung_quyet_dinh(goc, bo, nd, kh.muc, cfg, the)
    if dang_mo(dich):
        raise RuntimeError(f"{os.path.basename(dich)} đang mở.")
    thuc_hien(kh)
    ghi_nhieu_file([(dich, noi_dung, qd_cu)], lambda p, b: So(b))
    if qd_cu:
        canh_bao.append("Đã tạo lại hồ sơ. Bản cũ nằm trong thư mục SAO LUU APP cạnh từng file.")
    da_ghi = [v[0] for v in kh.viec] + [dich]
    in_ds = []
    if thu_muc_ket_qua:
        os.makedirs(thu_muc_ket_qua, exist_ok=True)
        _, ban_sao = dung_quyet_dinh(goc, bo, nd, kh.muc, cfg, the, chi_gia_tri=True)
        p = os.path.join(thu_muc_ket_qua, os.path.basename(dich))
        goc_ten, i = os.path.splitext(p)[0], 2
        while os.path.exists(p):
            p, i = f"{goc_ten} ({i}).xlsx", i + 1
        with open(p, "wb") as f:
            f.write(ban_sao)
        da_ghi.append(p)
        in_the = file_in_the(goc, bo, nd, kh.muc, cfg) if nd in ("44", "62") else None
        if in_the:
            ten, du_lieu_in = in_the
            p_in = os.path.join(thu_muc_ket_qua, ten)
            goc_in, i = os.path.splitext(p_in)[0], 2
            while os.path.exists(p_in):
                p_in, i = f"{goc_in} ({i}).xlsx", i + 1
            with open(p_in, "wb") as f:
                f.write(du_lieu_in)
            in_ds.append(p_in)
        for p_in, du_lieu_in in _chung_nhan(goc, bo, nd, kh.muc, cfg, canh_bao):
            p_in = os.path.join(thu_muc_ket_qua, p_in)
            goc_in, i = os.path.splitext(p_in)[0], 2
            while os.path.exists(p_in):
                p_in, i = f"{goc_in} ({i}).xlsx", i + 1
            with open(p_in, "wb") as f:
                f.write(du_lieu_in)
            in_ds.append(p_in)
    if nd == "SCC" and any(max(m.ngay).isoformat() >= "2027-01-15" for m in kh.muc):
        canh_bao.append("Sổ sơ cấp cứu dùng mẫu mới (Phụ lục VI): hãy đối chiếu với bản Thông tư 58 đã ký.")
        thieu = [m.hv.ho_ten for m in kh.muc if m.hv.gioi_tinh.strip().lower() not in ("nam", "nữ")]
        if thieu:
            canh_bao.append("Chưa có giới tính nên cột Năm sinh để trống: " + ", ".join(thieu))
    if nd == "SCC":
        canh_bao.append("Nhắc: người lao động đã có giấy chứng nhận ATVSLĐ được miễn học SCC (không áp dụng "
                        "cho lực lượng sơ cứu). App không tự loại tên.")
    return {"da_ghi": da_ghi, "file_in": in_ds, "canh_bao": canh_bao + kh.canh_bao, "muc": kh.muc}


def _chung_nhan(goc, bo, nd, muc, cfg, canh_bao):
    cty = re.sub(r'[\\/:*?"<>|]', " ", bo.cong_ty).strip()
    nhom = {}
    for m in muc:
        if m.loai in ("cn44", "cn25", "scc"):
            nhom.setdefault(m.lop.nhom if m.loai == "cn44" else 0, []).append(m)
    for n, ds in sorted(nhom.items()):
        ten = {"44": f"N{n}", "25": "NĐ25", "SCC": "SCC"}[nd]
        so_theo_doi = file_theo_doi(goc, nd, n)
        if la_so_chung(so_theo_doi):
            canh_bao.append(f"Chứng nhận {ten}: in từ sheet 'In' của sổ (ô E32 chọn N{n}, ô E33 gõ số "
                            f"{', '.join(str(m.so) for m in ds)}).")
            continue
        kq = file_in_chung_nhan(so_theo_doi, ds, bo, cfg)
        if not kq:
            canh_bao.append(f"Chưa tạo được file in chứng nhận {ten}: file theo dõi không có sheet in phù hợp.")
            continue
        if kq[1]:
            canh_bao.append(f"Chứng nhận {ten}: còn {kq[1]} người chưa có số CCCD (ô tô vàng trong file in).")
        yield f"CHUNG NHAN {ten} - {cty}.xlsx", kq[0]
