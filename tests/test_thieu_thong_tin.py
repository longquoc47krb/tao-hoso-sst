"""Báo ngay trường còn thiếu trong file nhập. MOCK DATA."""
import unittest
from datetime import date

from sst.co_ban import BoDuLieu, HocVien, LopHoc
from sst.kiem_tra import thieu_thong_tin


def _du():
    lop = [LopHoc("DIEN-01", "62", 0, ngay=[date(2026, 12, 1)], giang_vien=["GV A"])]
    h = HocVien(1, "Người Một", date(1990, 1, 1), "Nam", "000000000001", chuc_vu="Thợ", don_vi="CTY MẪU",
                lop=["DIEN-01"], bac_dien="3/5", dong=6)
    return BoDuLieu(cong_ty="CTY MẪU", dia_chi="Địa chỉ mẫu", gct="1", phu_trach="PT", lop=lop, hoc_vien=[h])


class ThieuThongTin(unittest.TestCase):
    def test_du_thi_khong_bao(self):
        self.assertEqual(thieu_thong_tin(_du()), [])

    def test_bao_tung_truong(self):
        bo = _du()
        bo.gct = ""
        bo.lop[0].giang_vien, bo.lop[0].ngay = [], []
        bo.hoc_vien.append(HocVien(2, "Người Hai", lop=["DIEN-01"], dong=7, msnv="7"))
        chu = "\\n".join(thieu_thong_tin(bo))
        for can in ("thiếu số GCT", "ngày sinh: 1/2 người - dòng 7 Người Hai", "giới tính", "chức vụ", "số CCCD",
                    "MSNV: 1/2 người - dòng 6 Người Một", "bậc an toàn điện", "ngày học: lớp DIEN-01",
                    "giảng viên: lớp DIEN-01"):
            self.assertIn(can, chu)
        self.assertNotIn("000000000001", chu)

    def test_khong_dung_msnv_thi_khong_nhac(self):
        self.assertNotIn("MSNV", " ".join(thieu_thong_tin(_du())))


if __name__ == "__main__":
    unittest.main()
