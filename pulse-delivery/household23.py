"""Article deadlines for the Stats NZ June household surveys."""
import re
from datetime import date, datetime, timedelta
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo


INCOME = "household-median-gross-income"
DIRECT = {INCOME, "household-housing-cost-burden", "household-housing-cost-over-30-percent",
          "equivalised-household-income-family-size", "rent-vs-mortgage-interest-outgoings"}
DERIVED = {"deposit-to-household-income", "median-price-to-household-income",
           "real-gross-household-income"}
SLUG = "household-income-and-housing-cost-statistics-year-ended-june-"
WEALTH = {"net-worth-by-age-and-tenure", "real-household-net-worth", "regional-household-net-worth",
          "household-net-worth-by-composition", "household-net-worth-mean", "household-wealth-by-quintile",
          "household-wealth-distribution", "individual-net-worth-by-age"}
WEALTH_SLUG = "household-net-worth-statistics-year-ended-june-"
HOST = "https://www.stats.govt.nz"


def confirmed(metric, report, day, wealth=False):
    """Require this run's successful release discovery and matching workbook."""
    period = metric["period"]
    if metric.get("frequency_months") != (36 if wealth else 12) or not re.fullmatch(r"20\d\d-06", period):
        return False
    slug = (WEALTH_SLUG if wealth else SLUG) + period[:4]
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
    for key in (DIRECT | DERIVED | WEALTH).intersection(rows):
        row = rows[key]
        observed = date.fromisoformat(row["observation"])
        wealth = key in WEALTH
        age = (date.fromisoformat(row["expires"]) - observed).days
        if (row["rule"] != ("Three-year survey" if wealth else "Annual release review")
                or age not in ((1250, 1400) if wealth else (550, 650))
                or observed != date(observed.year, 6, 30)
                or metrics[key]["period"] != observed.strftime("%Y-%m")):
            continue
        valid = (row["status"] in ("updated", "checked") and row["checked"] == str(day)
                 and confirmed(metrics[key], report, day, wealth))
        if wealth:
            # A three-year survey plus the 15-month publication lag observed
            # for June 2024. This is an HLF ceiling, not a promised issue date.
            # https://www.stats.govt.nz/information-releases/household-net-worth-statistics-year-ended-june-2024/
            if valid:
                row.update(review=str(date(observed.year + 4, 4, 30)),
                           expires=str(date(observed.year + 4, 10, 1)),
                           rule="Stats NZ net worth · HLF review in April, latest cut-off 1 October")
            continue
        # Never slide the deadline forward on a repeat download. Parent CPI,
        # house price and income limits are applied by quality84 immediately after.
        stop = date(observed.year + 2, 3, 1)
        if not valid:
            row["expires"] = min(row["expires"], str(stop))
            continue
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
