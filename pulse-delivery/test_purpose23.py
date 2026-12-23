"""Exercise the packaged C31/C33 reader and its independent checks offline."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
import zipfile

import pandas as pd
import purpose23


class PurposeCounts(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        cls.root = Path(tmp.name)
        with zipfile.ZipFile(Path(__file__).with_name("engine.zip")) as z:
            z.extractall(cls.root)
        purpose23.install(cls.root)
        sys.path.insert(0, tmp.name)
        cls.addClassCleanup(sys.path.remove, tmp.name)
        import market46
        cls.market = market46
        for name in (market46.C31, market46.C33):
            (cls.root / name).write_bytes(name.encode())

    def check(self, month, amount, count):
        row = dict(value_m_residual=amount, count_residual=count)
        self.market.check_residuals({"purpose": {month: row}})

    def test_bounded_overlap_for_new_months(self):
        self.check("2026-11", 0, -8)
        self.check("2026-12", -2, -19)
        self.check("2027-01", 2, 0)
        for amount, count in [(0, 1), (0, -20), (3, -8), (-3, 0)]:
            with self.subTest(amount=amount, count=count), self.assertRaisesRegex(
                ValueError, "Review changed C33 differences"
            ):
                self.check("2027-01", amount, count)

    def test_preserve_reviewed_history(self):
        self.check("2024-12", 7, -4)
        self.check("2026-10", 0, -6)
        for month, amount, count in [("2024-12", 6, -4), ("2026-10", 0, -8),
                                     ("2017-06", 0, -1)]:
            with self.assertRaises(ValueError):
                self.check(month, amount, count)

    def november(self, borrower_total=20314, borrower_fhb=2766, lending=7124):
        # RBNZ November 2026 release. Use the reported counts unchanged.
        m = self.market
        def series(path, ids):
            if path.name == m.C31:
                values = [lending, 1543, 4114, 1375, 94,
                          borrower_total, borrower_fhb, 14735, 2577, 236]
            else:
                values = [7124, 730, 4388, 1671, 335, 20314, 9611, 7291, 2593, 827]
            return pd.DataFrame([[pd.Timestamp("2026-11-30"), *values]],
                                columns=["date", *ids])
        with patch.object(m, "read_series", series):
            return m.margins(self.root)[m.MARKET]

    def test_published_denominator_and_residual_kept(self):
        row = self.november()["margins"]["purpose"]["2026-11"]
        self.assertEqual(row["count"]["total"], 20314)
        self.assertEqual((row["value_m_residual"], row["count_residual"]), (0, -8))

    def test_independent_checks_still_reject_mismatches(self):
        with self.assertRaisesRegex(ValueError, "Borrower margin mismatch"):
            self.november(borrower_fhb=2767)
        with self.assertRaisesRegex(ValueError, "Published totals differ"):
            self.november(borrower_total=20315, borrower_fhb=2767)
        with self.assertRaisesRegex(ValueError, "Published totals differ"):
            self.november(lending=7125)


if __name__ == "__main__":
    unittest.main()
