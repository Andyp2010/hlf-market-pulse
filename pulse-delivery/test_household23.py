"""Exercise the production expiry and dependency checks with a June survey."""
from datetime import date, timedelta
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
import zipfile

import household23 as hh


class HouseholdDeadlines(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        lib = Path(tmp.name)
        with zipfile.ZipFile(Path(__file__).with_name("engine.zip")) as archive:
            archive.extractall(lib)
        hh.install(lib)
        sys.path.insert(0, tmp.name)
        cls.addClassCleanup(sys.path.remove, tmp.name)
        import quality84
        cls.qa = quality84

    def assess(self, day="2027-01-01", year=2025, *, failed=False, change=None,
               price_days=240, income_days=550, cpi_days=210):
        slug = hh.SLUG + str(year)
        page = hh.HOST + "/information-releases/" + slug + "/"
        url = hh.HOST + "/assets/" + slug + ("-corrected" if year == 2025 else "") + ".xlsx"
        source = dict(file="income.xlsx", url=url, sha256="a" * 64)
        entry = dict(status="candidate", url=url, sha256=source["sha256"],
                     retrieved=str(date.fromisoformat(day) - timedelta(days=1)) + "T12:40:52+00:00")
        if change:
            entry.update(change)
        survey = dict(period=f"{year}-06", frequency_months=12, sources=[source])
        metrics = {key: survey for key in hh.DIRECT | hh.DERIVED | {"unrelated-annual"}}
        price = "nz-median-house-price-quartiles"
        cpi = "all-groups-cpi-inflation"
        for key, interval in [(price, 1), (cpi, 3)]:
            metrics[key] = dict(period=f"{year+1}-09", frequency_months=interval, source_file=key,
                                sources=[dict(file=key, url="https://example.org/")])
        verified = set(metrics) - (hh.DIRECT | hh.DERIVED if failed else set())
        report = dict(verified=sorted(verified), updated=[], files={"income.xlsx": entry},
                      discovery={"inputs": {page: "b" * 64, url: source["sha256"]}},
                      last_success={key: day for key in verified})
        base = {"datasets": {price: {"max_age_days": price_days}, cpi: {"max_age_days": cpi_days},
                             hh.INCOME: {"max_age_days": income_days}}}
        with TemporaryDirectory() as state:
            self.qa.assess({"metrics": metrics}, base, report, Path(state), day)
        return report["health"]

    def test_new_year_still_uses_actual_observation(self):
        results = self.assess()["metrics"]
        self.assertEqual(results["unrelated-annual"]["expires"], "2027-01-01")
        for key in hh.DIRECT | hh.DERIVED:
            row = results[key]
            self.assertEqual(row["observation"], "2025-06-30")
            self.assertEqual(row["review"], "2027-02-28")
            self.assertEqual(row["expires"], "2027-03-01")
            self.assertFalse(row["overdue"])

    def test_repeated_fetch_cannot_postpone_review(self):
        for day in ("2027-03-01", "2027-03-15"):
            health = self.assess(day)
            for key in hh.DIRECT | hh.DERIVED:
                self.assertEqual(health["metrics"][key]["expires"], "2027-03-01")
                self.assertIn("Expected release needs review • " + key, health["critical"])

    def test_next_edition_and_leap_year(self):
        results = self.assess("2028-02-29", 2026)["metrics"]
        self.assertEqual(results[hh.INCOME]["review"], "2028-02-29")
        self.assertEqual(results[hh.INCOME]["expires"], "2028-03-01")

    def test_failed_stale_or_unmatched_source_cannot_extend_deadline(self):
        for case in ({"failed": True}, {"change": {"sha256": "c" * 64}},
                     {"change": {"retrieved": "2026-12-29T12:00:00+00:00"}},
                     {"change": {"status": "failed"}}, {"change": {"url": "https://example.org/"}}):
            with self.subTest(case=case):
                rows = self.assess(**case)["metrics"]
                for key in hh.DIRECT | hh.DERIVED:
                    self.assertEqual(rows[key]["expires"], "2027-01-01")

    def test_stricter_limits_and_other_inputs_win(self):
        rows = self.assess(price_days=120)["metrics"]
        for key in ("deposit-to-household-income", "median-price-to-household-income"):
            self.assertEqual(rows[key]["expires"], "2027-01-28")
        rows = self.assess(cpi_days=120)["metrics"]
        self.assertEqual(rows["real-gross-household-income"]["expires"], "2027-01-28")
        rows = self.assess(income_days=500)["metrics"]
        for key in hh.DERIVED:
            self.assertEqual(rows[key]["expires"], rows[hh.INCOME]["expires"])
            self.assertLess(rows[key]["expires"], "2027-01-01")


if __name__ == "__main__":
    unittest.main()
