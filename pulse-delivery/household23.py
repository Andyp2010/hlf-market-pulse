"""Article deadlines for the Stats NZ June household income survey."""
import re
from datetime import date, datetime, timedelta
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo


DEFAULT_AGE = timedelta(days=550)
INCOME = "household-median-gross-income"
DIRECT = {INCOME, "household-housing-cost-burden", "household-housing-cost-over-30-percent"}
DERIVED = {"deposit-to-household-income", "median-price-to-household-income",
           "real-gross-household-income"}
SLUG = "household-income-and-housing-cost-statistics-year-ended-june-"
HOST = "https://www.stats.govt.nz"


def confirmed(metric, report, day):
    """Require this run's successful annual discovery and matching workbook."""
    period = metric["period"]
    if metric.get("frequency_months") != 12 or not re.fullmatch(r"20\d\d-06", period):
        return False
    slug = SLUG + period[:4]
    inputs = report.get("discovery", {}).get("inputs", {})
    if HOST + "/information-releases/" + slug + "/" not in inputs:
        return False
    for source in metric["sources"]:
        url = source.get("url") or ""
        parts = urlsplit(url)
        if (parts.scheme != "https" or parts.netloc != "www.stats.govt.nz"
                or parts.path.rsplit("/", 1)[-1].lower() not in
                (slug + ".xlsx", slug + "-corrected.xlsx")):
            continue
        digest = source.get("sha256") or ""
        if not re.fullmatch("[0-9a-f]{64}", digest) or inputs.get(url) != digest:
            return False
        # The collector uses a stable logical filename even after a new edition.
        for entry in report["files"].values():
            if (entry.get("status") == "candidate" and entry.get("url") == url
                    and entry.get("sha256") == digest):
                try:
                    stamp = datetime.fromisoformat(entry["retrieved"])
                except (KeyError, TypeError, ValueError):
                    return False
                return stamp.tzinfo is not None and stamp.astimezone(ZoneInfo("Pacific/Auckland")).date() == day
    return False


def review(rows, metrics, report, day):
    # The year to June Y is published in February Y+1. The next year's
    # results normally arrive in February Y+2, after the default 550 days.
    # https://www.stats.govt.nz/information-releases/household-income-and-housing-cost-statistics-year-ended-june-2025/
    for key in (DIRECT | DERIVED).intersection(rows):
        row = rows[key]
        observed = date.fromisoformat(row["observation"])
        if (row["status"] not in ("updated", "checked") or row["checked"] != str(day)
                or row["rule"] != "Annual release review"
                or row["expires"] != str(observed + DEFAULT_AGE)
                or observed != date(observed.year, 6, 30)
                or metrics[key]["period"] != observed.strftime("%Y-%m")
                or not confirmed(metrics[key], report, day)):
            continue
        # Never slide the deadline forward on a repeat download. Parent CPI,
        # house price and income limits are applied by quality84 immediately after.
        stop = date(observed.year + 2, 3, 1)
        due = str(stop - timedelta(days=1))
        row.update(review=due, review_by=due, review_basis=HOST + "/release-calendar/",
                   expires=str(stop), rule="Stats NZ annual household survey · review by end of February")


def install(lib):
    path = lib / "quality84.py"
    source = path.read_text(encoding="utf-8")
    anchor = "    for _ in range(len(pipeline.DEPS)+1):"
    if source.count(anchor) != 1:
        raise ValueError("Unexpected dependency checks in quality84.py")
    hook = "    import household23\n    household23.review(rows,m,report,day)\n"
    path.write_text(source.replace(anchor, hook + anchor), encoding="utf-8")
