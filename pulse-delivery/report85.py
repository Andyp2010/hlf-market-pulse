"""Generate a Pulse run summary. The only optional external action is a single TLS email."""
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo
import json
import os
import re
import smtplib
import ssl
import sys

JOBS = {
    "BUILD": "Collect and validate the data",
    "SOURCE": "Check the sources",
    "SAVE": "Save the data history",
    "DEPLOY": "Publish to GitHub Pages",
    "LIVE": "Verify the public files and Webflow access",
}
SMTP = ("PULSE_SMTP_HOST", "PULSE_SMTP_USER", "PULSE_SMTP_PASSWORD", "PULSE_ALERT_TO")
REGISTER = "https://pulse-data.homeloanfactory.co.nz/source-status/"
NAMES = {
    "Bank-Financial-Strength-Dashboard-Data.xlsx": "RBNZ bank dashboard",
    "kainga-reports.json": "Kāinga Ora loan approvals and settlements",
    "ko-owner.json": "Kāinga Ora previous owner withdrawals",
    "tenancy/region.csv": "MBIE rental bonds by region",
    "tenancy/tla.csv": "MBIE rental bonds by council",
}


def clean(s):
    # No remote error text, markup, query strings, email addresses or control characters.
    return re.sub(r"[^\w .,()/'’+•-]", " ", str(s).split("?")[0])[:140].strip()


def short_list(words, limit=12):
    return ", ".join(clean(s) for s in words[:limit]) + (
        f" and {len(words)-limit} more" if len(words) > limit else "")


def failure_detail(record):
    err = str(record.get("error", ""))
    evidence = re.search(r"\bHTTP(?: Error)?[ :]+([45]\d\d)\b", err, re.I)
    if evidence:
        return "HTTP " + evidence[1]
    for pattern, label in (
        ("web page instead", "website returned HTML instead of a file"),
        ("Unexpected HTML", "website returned HTML instead of a file"),
        ("publisher refused", "access refused"),
        ("denial", "publisher access suspended"),
        ("Ambiguous", "duplicate or conflicting links"),
        ("Incomplete latest", "monthly pair incomplete"),
        ("no longer current", "the last pair belongs to an earlier release"),
        ("browser", "could not confirm the published links or files"),
        ("PDF unavailable", "PDF unavailable"),
        ("pdftotext", "PDF conversion failed"),
        ("Timeout", "download timed out"),
        ("mismatch", "figures did not reconcile"),
        ("reconciliation", "figures did not reconcile"),
        ("Unexpected Tenancy", "CSV format changed"),
    ):
        if pattern.lower() in err.lower():
            return label
    return "check the source review"


DASHBOARD = "Bank-Financial-Strength-Dashboard-Data.xlsx"


def dashboard_details(calendar, denied):
    # Keep the delivery alert separate from the release calendar. A known
    # publication date cannot confirm the contents of a blocked workbook.
    lines = []
    if denied:
        lines.append("  The publisher refused a dashboard request. Pulse will retry on its next scheduled check.")
    entry = calendar.get(DASHBOARD) or {}
    try:
        start, end = [datetime.strptime(entry[k], "%Y-%m-%d").date() for k in ("published", "next")]
        if end > start:
            lines.append(f"  RBNZ schedule on file. Released {start:%d %b %Y}. Next scheduled release {end:%d %b %Y}.")
    except (ValueError, TypeError, KeyError):
        pass
    lines.append("  Check the release schedule and ask RBNZ for an approved automated workbook link if access remains blocked.")
    lines.append("  https://www.rbnz.govt.nz/en/statistics/series/registered-banks/bank-financial-strength-dashboard")
    return lines


def analyse(data):
    files = data["files"]
    retained = sorted(data["retained"])
    checked = set(data["verified"])
    rebuilt = set(data["updated"])
    health = data["health"]
    metrics = health["metrics"]
    if (not files or not metrics or not checked or set(retained) & checked or
            checked | set(retained) != set(metrics) or not rebuilt <= checked or
            any(row["status"] != ("retained" if key in retained else
                "updated" if key in rebuilt else "checked") for key, row in metrics.items())):
        raise ValueError("Inconsistent source register")
    bad = sorted(f for f, v in files.items() if v["status"] != "candidate")
    reserve = data.get("reserve", {})
    routes = reserve.get("routes", {})
    calendar = reserve.get("calendar", {})
    issues = []
    counts = [f"{len(checked)} of {len(metrics)} series passed the checks. "
              f"Pulse rebuilt {len(rebuilt)} and kept the last accepted figures for {len(retained)}.",
              f"{len(files)-len(bad)} of {len(files)} source files passed download checks."]
    if routes:
        opened = sum(files.get(k, {}).get("status") == "candidate" for k in routes)
        counts.append(f"{opened} of {len(routes)} RBNZ workbooks opened.")
    route=routes.get(DASHBOARD,{})
    manual=reserve.get("manual_dashboard")
    if manual:
        automatic={k for k in files if k!=DASHBOARD}
        counts[1]=f"{len(automatic-set(bad))} of {len(automatic)} automatic downloads passed."
        if manual.get("status")=="accepted":
            state="unchanged" if manual.get("unchanged") else "accepted"
            counts.append(f"One manual RBNZ workbook {state}. Published {manual['published']}. Quarter ended {manual['observation']}.")
            counts.append("Next dashboard release " + (manual.get("next") or "awaiting confirmation") + ".")
        else:
            issues.append("Replace the quarterly RBNZ workbook in the repository root. "+clean(manual.get("reason","review file"))+".")
            issues.append("Use the full history download at https://bankdashboard.rbnz.govt.nz/summary and keep the filename "+DASHBOARD+".")
    step=route.get("step")
    browser=route.get("browser")
    if browser=="unavailable" and step=="registered workbook":
        counts.append("Dashboard browser unavailable. Pulse tried the direct workbook link without opening the dashboard. Check the browser setup step.")
    elif browser in ("runner","bundled"):
        label="Runner browser" if browser=="runner" else "Playwright Chromium"
        counts.append(label+" started for the bank dashboard.")
    if step in ("registered workbook","official index","open","control","public button","dashboard workbook response"):
        counts.append("Bank dashboard download step • " + step + ".")
    if bad:
        issues.append("Unavailable inputs")
        grouped = {}
        for key in bad:
            if manual and key==DASHBOARD:
                grouped.setdefault("Quarterly workbook",set()).add(clean(manual.get("reason","review file")))
                continue
            category = "Kāinga Ora quarterly report" if key in ("ko-owner.json", "kainga-reports.json") else (
                "MBIE rental bond files" if key in ("tenancy/region.csv", "tenancy/tla.csv") else
                NAMES.get(key, ("RBNZ " if key in routes else "") + clean(key)))
            grouped.setdefault(category, set()).add(failure_detail(files[key]))
        for label, reasons in grouped.items():
            issues.append("  " + label + " (" + ", ".join(sorted(reasons)) + ")")
        if "RBNZ bank dashboard" in grouped:
            issues.append("  The bank dashboard is a separate publication from the regular RBNZ workbooks.")
            issues.extend(dashboard_details(calendar, "HTTP 403" in grouped["RBNZ bank dashboard"]))
            regular = [k for k in routes if k != DASHBOARD]
            if regular:
                opened = sum(files.get(k, {}).get("status") == "candidate" for k in regular)
                counts.append(f"{opened} of {len(regular)} other RBNZ workbooks opened.")
        if "Kāinga Ora quarterly report" in grouped:
            issues.append("  One quarterly PDF supplies both Kāinga Ora extracts.")
        if "MBIE rental bond files" in grouped:
            issues.append("  The region and council tables have to pass together.")
    if retained:
        issues.append("Previous figures retained. Article expiry rules still apply.")
        for key in retained[:25]:
            last = metrics[key].get("observation")
            reason = metrics[key].get("reason")
            issues.append("  " + clean(key) + (" • " + clean(last) if last else "") +
                          (" • " + clean(reason) if reason else ""))
        if len(retained) > 25:
            issues.append(f"  See the source review for {len(retained)-25} more.")
    for field, title in (("validation_errors", "Rejected series"), ("adapter_failures", "Source reader errors")):
        failed = data.get(field, {})
        if failed:
            # An absent workbook may also show up as two downstream reader
            # errors. Keep independent parsing and validation errors visible.
            names = sorted(failed)
            if field == "adapter_failures" and DASHBOARD in bad and isinstance(failed, dict):
                dependent = [k for k in names if k in ("auxiliary", "banks46") and
                             "No such file or directory" in str(failed[k]) and DASHBOARD in str(failed[k])]
                if dependent:
                    issues.append("The missing dashboard also prevented these checks from running. " + short_list(dependent) + ".")
                    names = [k for k in names if k not in dependent]
            if names:
                issues.append(title + " include " + short_list(names) + ".")
    for key, title in (("monthly_rates", "Settlement rate history"), ("banks", "HLF bank rate history")):
        if data.get(key, {}).get("status") != "validated":
            issues.append(title + " could not be confirmed.")
    if reserve.get("index_error") or not routes:
        issues.append("The RBNZ workbook index could not be confirmed.")
    if any(v.get("route") == "unresolved" for v in routes.values()):
        issues.append("An RBNZ workbook link could not be resolved.")
    missing = sorted(k for k, info in calendar.items() if not info.get("next"))
    if not calendar or missing:
        issues.append("RBNZ release dates could not be confirmed" + (" for " + short_list(missing) if missing else "") + ".")
    refresh_errors = [k for k, info in calendar.items() if info.get("next") and info.get("error")]
    if refresh_errors:
        issues.append("Previously verified future dates retained after a failed calendar check for " + short_list(sorted(refresh_errors)) + ".")
    if calendar:
        distinct = {c.get("url", k) for k, c in calendar.items() if c.get("next")}
        live = {c.get("url", k) for k, c in calendar.items() if c.get("method") == "retrieved"}
        counts.insert(2, f"RBNZ release schedules available {len(distinct)}. Refreshed this run {len(live)}.")
    if "discovery" not in data:
        issues.append("The release discovery log is missing.")
    for msg in data.get("discovery", {}).get("warnings", []):
        issues.append(clean(msg))
    # Routine advance notices (e.g. expiry in 30 days) stay in the register only.
    if 'articles' in data:
        audit=data['articles']
        counts.append(f"Articles scanned {audit['scanned']}. Eligible asides {audit['supported']} of {audit['placements']}. Tables {audit['table_placements']}. Known insurance holds {len(audit['known_holds'])}.")
        counts.append(f"New placements {len(audit['new_placements'])}. New table loader pending on {audit['pending_tables']} placements. See article-audit.json.")
        if audit.get('issues'):
            issues.append('Article review needed')
            issues.extend('  '+clean(x) for x in audit['issues'][:8])
    if health["critical"]:
        extra = [clean(x) for x in health["critical"] if clean(x) not in issues and not str(x).startswith("Retained on consecutive checks")]
        if extra:
            issues.append("Other alerts from the data checks")
            issues.extend("  " + x for x in extra[:8])
            if len(extra) > 8:
                issues.append(f"  See the build summary for {len(extra)-8} more.")
    if bad:
        if manual and bad==[DASHBOARD]:
            return f"Replace bank workbook, {len(retained)} series retained", counts, issues
        label = "download" if len(bad) == 1 else "inputs"
        brief = f"{len(bad)} failed {label}, {len(retained)} series retained"
    elif retained:
        brief = f"{len(retained)} series retained"
    else:
        brief = "Review needed" if issues else "Passed"
    return brief, counts, issues


def inspect(path):
    brief, counts, issues = analyse(json.loads(path.read_bytes()))
    with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf8") as output:
        print("brief=" + brief, file=output)
        print("alert=" + ("yes" if issues else "no"), file=output)
    print(*counts, *issues, sep="\n")


def compose(env, path):
    states = {key: env[key + "_RESULT"] for key in JOBS}
    failures = [label for key, label in JOBS.items() if states[key] == "failure"]
    if not failures:
        return None
    if states["DEPLOY"] == "success":
        if states["LIVE"] == "success":
            status = "Published and verified"
            action = ("Pulse published. The public files matched this build and allowed Webflow access. "
                      "Review the affected sources below. The next scheduled run will try again.")
        else:
            status = "Published, public checks incomplete"
            action = ("GitHub Pages accepted the release. Check the public files in the verify-live log. "
                      "The site may still be serving an earlier version.")
    elif states["DEPLOY"] == "failure":
        status = "Publication unconfirmed"
        action = "Check the Pages deployment log and live site before retrying."
    elif env.get("EDITION") == "audit":
        status = "Check only"
        action = "This was a check only. No site update was requested."
    else:
        status = "Publication did not start"
        action = ("This run did not deploy a new website. Open the failed job below. "
                  "The next scheduled run will retry unless updates are paused.")
    stamp = datetime.now(ZoneInfo("Pacific/Auckland")).strftime("%d %b %Y, %H:%M %Z")
    link = f"{env['GITHUB_SERVER_URL']}/{env['GITHUB_REPOSITORY']}/actions/runs/{env['GITHUB_RUN_ID']}"
    lines = [status, stamp + " · main · attempt " + env["GITHUB_RUN_ATTEMPT"], "",
             action, "", "Failed steps", *("  " + s for s in failures), ""]
    if env.get("EDITION") == "previous":
        lines.append("This run requested a rollback. Check the saved pause setting before resuming updates.")
    else:
        data = {}
        try:
            data = json.loads(path.read_bytes())
            _, counts, issues = analyse(data)
            lines.extend(["Source checks for this run", *counts, ""])
            if issues:
                lines.extend(issues)
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            lines.append("No complete source report was available. Check the build log for the first error.")
            files = data.get("files") if isinstance(data, dict) else None
            if isinstance(files, dict):
                bad = sorted(k for k, v in files.items() if isinstance(v, dict) and v.get("status") == "failed")
                if bad:
                    lines.append("Failed downloads in the partial log include " + short_list(bad) + ".")
    lines.extend(["", "Open this GitHub run", link])
    if states["LIVE"] == "success" and env.get("EDITION") != "previous":
        lines.extend(["", "Published source register", REGISTER])
    if not any(env.get(key) for key in SMTP):
        lines.extend(["", "GitHub Actions can send its own failure notifications. "
                      "This run did not send a second copy through the optional Pulse mailer."])
    return status, "\n".join(lines) + "\n"


def email_report(env, status, body):
    config = [env.get(key, "") for key in SMTP]
    if not any(config):
        return False
    if not all(config):
        raise ValueError("Incomplete mail configuration")
    host, user, password, to = config
    sender = env.get("PULSE_ALERT_FROM") or user
    if not re.fullmatch(r"[A-Za-z0-9.-]+", host) or not all(
            re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[a-zA-Z]{2,}", s) for s in (sender, to)):
        raise ValueError("Invalid mail settings")
    msg = EmailMessage()
    msg["Subject"] = "HLF Pulse needs attention | " + status
    msg["From"], msg["To"] = sender, to
    msg.set_content(body)
    with smtplib.SMTP(host, 587, timeout=25) as client:
        client.starttls(context=ssl.create_default_context())
        client.login(user, password)
        client.send_message(msg)
    return True


def report(env, path):
    result = compose(env, path)
    if result is None:
        return
    status, body = result
    Path("Pulse-failure-report.txt").write_text(body, encoding="utf8")
    with open(env["GITHUB_STEP_SUMMARY"], "a", encoding="utf8") as summary:
        print("## Pulse failure report", file=summary)
        print("\n" + body.replace("\n", "  \n"), file=summary)
        try:
            sent = email_report(env, status, body)
        except Exception:
            print("The mail server did not confirm delivery. Check the optional SMTP secrets and server permissions.", file=summary)
            raise SystemExit("Optional mail delivery failed. The report remains in the run summary.") from None
        if sent:
            print("The mail server accepted the report.", file=summary)
        else:
            print("Failure report saved. Existing GitHub notifications are unchanged.")


if __name__ == "__main__":
    if sys.argv[1:] == ["inspect"]:
        inspect(Path("source-review.json"))
    elif sys.argv[1:] == ["report"]:
        report(os.environ, Path("review/source-review.json"))
    else:
        raise SystemExit("Use inspect or report")
