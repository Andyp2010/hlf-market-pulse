"""Offline release-calendar and stale-input regression checks."""
from datetime import date, timedelta
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
import zipfile

import expiry23 as expiry
import household23 as survey
import housing23


class Deadlines(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        lib = Path(tmp.name)
        with zipfile.ZipFile(Path(__file__).with_name("engine.zip")) as archive:
            archive.extractall(lib)
        housing23.install(lib)
        survey.install(lib)
        expiry.install(lib)
        sys.path.insert(0, tmp.name)
        cls.addClassCleanup(sys.path.remove, tmp.name)
        import quality84
        cls.qa = quality84

    def source(self, key, origin, name, observed, age, day, *, freq=12, failed=False,
               change=None, sales=None, previous=None):
        url = "https://" + origin + "/assets/" + name
        src = dict(file="stable.xlsx", url=url, sha256="a" * 64)
        stamp = day + "T00:00:00+00:00"
        entry = dict(status="candidate", url=url, sha256=src["sha256"], retrieved=stamp)
        entry.update(change or {})
        metric = dict(period=observed[:7], frequency_months=freq, sources=[src], source_file=src["file"])
        page = survey.HOST + "/information-releases/" + survey.WEALTH_SLUG + observed[:4] + "/"
        discovery = dict(inputs={url: src["sha256"], page: "b" * 64}, sales_schedule=sales or {})
        report = dict(verified=[] if failed else [key], updated=[], files={src["file"]: entry},
                      discovery=discovery, last_success={} if failed else {key: day})
        base = {"datasets": {key: {"max_age_days": age}}}
        with TemporaryDirectory() as state:
            if previous:
                import json
                prior = dict(day=str(date.fromisoformat(day) - timedelta(days=1)), metrics={key: previous})
                (Path(state) / "monitor.json").write_text(json.dumps(prior))
            self.qa.assess({"metrics": {key: metric}}, base, report, Path(state), day)
        self.alerts = report["health"]["critical"]
        return report["health"]["metrics"][key]

    def pay(self, key="wage-income-median-band", year=2026, day="2027-10-02", age=550, **kw):
        return self.source(key, "www.ird.govt.nz", "wage-and-salary-distributions-for-individuals.xlsx",
                           f"{year}-03-31", age, day, **kw)

    def test_all_paye_keys_follow_second_friday(self):
        for k in expiry.PAYE:
            row = self.pay(k, age=1250 if k.startswith("ird-") else 550)
            self.assertEqual((row["review_by"], row["review"], row["expires"]),
                             ("2027-10-08", "2027-10-11", "2027-11-08"))
        self.assertEqual(self.pay(year=2027, day="2028-10-05")["review_by"], "2028-10-13")

    def test_stale_release_still_alerts_and_closes(self):
        key = "wage-income-mean"
        prior = self.pay(key, day="2027-10-12")
        self.assertIn("Expected release needs review • " + key, self.alerts)
        self.assertEqual(self.pay(key, day="2027-11-08", previous=prior)["expires"], "2027-11-08")
        self.assertIn("Article window closed • " + key, self.alerts)

    def test_no_extension_for_failed_old_or_mismatched_sources(self):
        for kw in ({"failed": True}, {"change": {"sha256": "b" * 64}},
                   {"change": {"url": "https://example.org/"}},
                   {"change": {"retrieved": "2027-09-29T09:11:00+00:00"}},
                   {"change": {"status": "failed"}}, {"key": "unrelated-annual"}):
            self.assertEqual(self.pay(**kw)["expires"], "2027-10-02")
        self.assertLess(self.pay(age=450)["expires"], "2027-10-02")

    def test_unknown_future_workbook_uses_its_validated_period(self):
        for key, name in [
            ("taxable-income-mean", "taxable-income-distribution-of-individuals-2027.xlsx"),
            ("working-for-families-income-support", "total-entitlements-paid-for-working-for-families-tax-credits"),
            ("ird-family-trusts-rental-income", "trusts-and-estates-statistics-spreadsheet.xlsx"),
        ]:
            row = self.source(key, "www.ird.govt.nz", name, "2026-03-31", 550, "2027-10-05")
            self.assertEqual(row["review_by"], "2028-10-13")
        debt = self.source("ird-overdue-tax-debt-stress", "www.ird.govt.nz", "tax-debt-2027.xlsx",
                           "2027-06-30", 210, "2027-11-01", freq=3)
        self.assertEqual(debt["expires"], "2028-12-01")
        page = ("working-for-families-income-support", "www.ird.govt.nz",
                "total-entitlements-paid-for-working-for-families-tax-credits", "2026-03-31", 550, "2027-10-06")
        self.assertEqual(self.source(*page, change={"sha256": "c" * 64})["review_by"], "2028-10-13")
        self.assertNotIn("review_by", self.source(*page, failed=True))

    def test_wealth_survey_cadence_and_provenance(self):
        args = ("net-worth-by-age-and-tenure", "www.stats.govt.nz", survey.WEALTH_SLUG + "2024.xlsx",
                "2024-06-30", 1250)
        for day in ("2027-12-02", "2028-09-15", "2028-10-02"):
            self.assertEqual(self.source(*args, day, freq=36)["expires"], "2028-10-01")
        self.assertEqual(self.source(*args, "2027-12-02", freq=36, failed=True)["expires"], "2027-12-02")

    def test_sales_schedule_cannot_drift_with_a_late_fetch(self):
        page = (b"<tr><td>Friday, 18 December 2026</td><td>Change in Housing Affordability Indicators</td>"
                b"<td>September 2026</td></tr><tr><td>Monday, 8 February 2027</td>"
                b"<td>Property and Sales Statistics</td><td>October 2026</td></tr>")
        info = {"warnings": []}
        housing23.discover(info, lambda _: page, None)
        self.assertEqual(info["chai_schedule"], {"2026-09": "2026-12-18"})
        self.assertEqual(info["sales_schedule"], {"2026-10": "2027-02-08"})
        args = ("nz-monthly-property-sales-volume", "www.hud.govt.nz",
                "202612Pub-Property-and-Sales-data-download-September-2026.xlsx", "2026-09-30", 125)
        row = self.source(*args, "2027-01-15", freq=1, sales=info["sales_schedule"])
        self.assertEqual(row["expires"], "2027-02-15")
        late = self.source(*args, "2027-02-09", freq=1, sales={"2026-10": "2027-02-23"}, previous=row)
        self.assertEqual(late["expires"], "2027-02-15")
        self.assertEqual(self.source(*args, "2027-01-15", freq=1)["expires"], "2027-02-02")

    def test_early_manual_warnings_preserve_all_alerts(self):
        rows = {"a": dict(source_method="manual quarterly workbook", calendar_due="2027-03-03",
                          expires="2027-04-03"), "b": dict(expires="2027-04-30")}
        health = dict(metrics=rows, warnings=[], critical=["Independent issue"])
        expiry.audit(dict(health=health, reviewed_extracts={"b": {}}), date(2027, 3, 1))
        self.assertEqual(len(health["warnings"]), 2)
        self.assertEqual(health["critical"], ["Independent issue"])


if __name__ == "__main__":
    unittest.main()
