"""Apply publisher schedules before dependency limits, then audit every active deadline."""
import re
from datetime import date, datetime, timedelta
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo

import housing23


PAYE = {"wage-income-mean", "wage-income-median-band", "wage-income-over-100k",
        "wage-income-p90-band", "wage-income-percentile-bands", "ird-paye-wage-vs-self-employed-income"}
KIWI = {"kiwisaver-contribution-rate-mix", "kiwisaver-contributions-10yr", "kiwisaver-default-vs-active",
        "kiwisaver-hardship-by-region", "kiwisaver-member-demographics-age-income", "kiwisaver-switches",
        "fhb-regional-kiwisaver"}
DAY = timedelta(days=1)


def matched(source, report, day):
    """Match today's validated input, including workbooks stored under an older logical name."""
    digest = source.get("sha256") or ""
    url = urlsplit(source.get("url") or "")
    if url.scheme != "https" or not re.fullmatch("[0-9a-f]{64}", digest):
        return False
    for item in report["files"].values():
        if item.get("status") != "candidate" or item.get("sha256") != digest:
            continue
        actual = urlsplit(item.get("url") or "")
        if (actual.scheme, actual.netloc, actual.path) != (url.scheme, url.netloc, url.path):
            continue
        try:
            stamp = datetime.fromisoformat(item["retrieved"])
        except (KeyError, ValueError, TypeError):
            continue
        if stamp.tzinfo and stamp.astimezone(ZoneInfo("Pacific/Auckland")).date() == day:
            return True
    return False


def annual(key, metric, row, report, day):
    from clarity91 import UPDATES, IRD
    observed = date.fromisoformat(row["observation"])
    year = observed.year
    if key in PAYE:
        if (row["rule"] != "Annual release review" or metric.get("frequency_months") != 12
                or (date.fromisoformat(row["expires"]) - observed).days not in (550, 1250)):
            return
        family = "paye"
    elif row["rule"] == "IRD issue needs source confirmation":
        # The archived ledger identifies only the original editions. Reuse its
        # family, never its dates, for a strictly newer validated period.
        meta = next((v for v in UPDATES.values() if key in v["series"]), None)
        if not meta or metric["period"] <= meta["observation"]:
            return
        family = meta["family"]
    else:
        return
    debt = family == "debt"
    if observed != (date(year, 6, 30) if debt else date(year, 3, 31)):
        return
    names = {"paye": "wage-and-salary-distributions-for-individuals.xlsx",
             "tax": f"taxable-income-distribution-of-individuals-{year+1}.xlsx",
             "debt": f"tax-debt-{year}.xlsx", "trust": "trusts-and-estates-statistics-spreadsheet.xlsx",
             "wff": "total-entitlements-paid-for-working-for-families-tax-credits"}
    source = metric["sources"][0]
    u = urlsplit(source.get("url") or "")
    if family == "wff":
        # Page chrome changes the HTML digest between runs. Only the same
        # logical input and page, parsed and validated today, can qualify.
        page = report["files"].get(source["file"], {})
        if page.get("url") == source["url"] and key in report["verified"]:
            source = page
    if (u.netloc != "www.ird.govt.nz" or u.path.split("/")[-1] != names.get(family)
            or not matched(source, report, day)):
        return
    # PAYE and debt cover the year of issue. The taxable income, trust and
    # Working for Families tables are published one year in arrears.
    if debt:
        due = date(year + 1, 10, 31)
        rule = "IRD debt statistics by 31 October"
    else:
        start = date(year + (1 if family == "paye" else 2), 10, 8)
        due = start + ((4 - start.weekday()) % 7) * DAY
        rule = "IRD " + ("PAYE" if family == "paye" else "annual statistics") + " by the second Friday of October"
    row.update(review_by=str(due), review_basis=IRD, review=str(due + 3 * DAY),
               expires=str(due + 31 * DAY), rule=rule + " · review after 3 days, cut-off after 31 days")


def sales(metric, row, prior, report, day):
    from quality84 import monthend
    period = metric["period"]
    target = str(monthend(period, 1))[:7]
    due = report.get("discovery", {}).get("sales_schedule", {}).get(target)
    old = prior.get("sales_due") if prior.get("observation") == row["observation"] else None
    if old and (not due or old <= str(day)):
        due = old
    if not due:
        return
    event = date.fromisoformat(due)
    ceiling = monthend(period, 5)
    if event <= monthend(period) or event > ceiling:
        return
    label = datetime.strptime(period, "%Y-%m").strftime("%B-%Y").lower()
    for source in metric["sources"]:
        url = urlsplit(source.get("url") or "")
        if (url.netloc == "www.hud.govt.nz" and "property-and-sales-data-download-" + label in url.path.lower()
                and url.path.lower().endswith(".xlsx")
                and matched(source, report, day)):
            # Keep the existing 125 days unless it would leave less than
            # seven days for the scheduled issue. Never roll on a late fetch.
            start = monthend(period)
            if row["expires"] == str(start + 125 * DAY):
                row["expires"] = max(row["expires"], str(min(ceiling, event + 7 * DAY)))
            row.update(sales_due=due, review=due, rule="MCERT Property and Sales schedule for " + target)
            return


def review(rows, metrics, report, day, previous):
    from quality84 import monthend
    for key, row in rows.items():
        metric = metrics[key]
        prior = previous.get("metrics", {}).get(key, {})
        if (key not in report["verified"] or row["status"] not in ("checked", "updated")
                or row["checked"] != str(day)):
            if prior.get("observation") == row["observation"] and prior.get("expires"):
                row["expires"] = min(row["expires"], prior["expires"])
            continue
        annual(key, metric, row, report, day)
        if (key in PAYE and row["rule"] == "Annual release review"
                and prior.get("observation") == row["observation"] and prior.get("expires")):
            row["expires"] = min(row["expires"], prior["expires"])
        if row["rule"] == "Housing publication lag" and metric.get("frequency_months") == 1:
            sales(metric, row, prior, report, day)
        # Review dates only. These releases already have adequate hard limits.
        if key in KIWI and metric["period"].endswith("-06"):
            row.update(review=str(monthend(metric["period"], 15)), rule="IRD annual KiwiSaver update by 30 September")
        if key == "student-loan-servicing":
            row.update(review=str(monthend(metric["period"], 7)), rule="IRD quarterly update within four months")
        if key == "acc-earners-levy-cap":
            row["review"] = str(monthend(metric["period"], 11) + DAY)


def audit(report, day):
    """Show specific lead times for manual inputs and impending article holds."""
    from pipeline import DEPS
    health = report["health"]
    rows = health["metrics"]
    notices = health["warnings"]
    groups = {}
    for key, row in rows.items():
        stop = date.fromisoformat(row["expires"])
        if any(rows[p]["expires"] < row["expires"] for p in DEPS.get(key, ())):
            raise ValueError("Article limit exceeds an input deadline for " + key)
        if row.get("source_method") == "manual quarterly workbook" and row.get("calendar_due"):
            action, due, lead = "Review the RBNZ dashboard workbook on release", row["calendar_due"], 60
        elif key in report.get("reviewed_extracts", {}):
            action, due, lead = "Check the Stats NZ household spending tables before expiry", str(stop), 60
        elif key.startswith("hlf-average-"):
            action, due, lead = "Check for a fresh HLF bank rate entry before expiry", str(stop), 7
        elif row.get("overdue") or 0 < (stop - day).days <= 7:
            label = "Kāinga Ora home ownership reports" if key.startswith("kainga-ora-") else row["rule"]
            action, due, lead = "Article cut-off · " + label, str(stop), 30
        else:
            continue
        if 0 <= (date.fromisoformat(due) - day).days <= lead:
            groups.setdefault((due, action), []).append(key)
    for (due, action), keys in sorted(groups.items()):
        noun = "dataset" if len(keys) == 1 else "datasets"
        notices.append(f"{action} · {due} · {len(keys)} {noun}")


def install(lib):
    path = lib / "quality84.py"
    source = path.read_text(encoding="utf-8")
    hooks = [("    for _ in range(len(pipeline.DEPS)+1):",
              "    import expiry23\n    expiry23.review(rows,m,report,day,previous)\n"),
             ("    return {k:(date.fromisoformat(q['expires'])",
              "    expiry23.audit(report,day)\n")]
    for anchor, hook in hooks:
        if source.count(anchor) != 1:
            raise ValueError("Unexpected deadline integration in quality84.py")
        source = source.replace(anchor, hook + anchor)
    path.write_text(source, encoding="utf-8")
