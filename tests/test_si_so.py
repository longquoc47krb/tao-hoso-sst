import unittest

from sst.phien import chia_si_so


class SiSo(unittest.TestCase):
    def test_chia(self):
        self.assertEqual(chia_si_so(120, 477), [120, 119, 119, 119])
        self.assertEqual(chia_si_so("150", 477), [120, 119, 119, 119])
        self.assertEqual(chia_si_so("150, 150, 100, 77", 477), [150, 150, 100, 77])
        self.assertEqual(chia_si_so("150", 140), [140])
        self.assertEqual(chia_si_so("180, 180, 117", 477), [180, 180, 117])
        for sai in ("181, 296", "150, 150", "abc", "0"):
            with self.assertRaises(ValueError):
                chia_si_so(sai, 477)
