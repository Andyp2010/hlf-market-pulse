"""Offline regression checks. No GitHub operations or real email."""
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import report85 as r


def data():
    return {
        "files": {"hc31.xlsx": {"status": "candidate"}, "tenancy/tla.csv": {"status": "candidate"}},
        "reserve": {"routes": {"hc31.xlsx": {"route": "index"}},
                    "calendar": {"hc31.xlsx": {"next": "2026-12-20"}}},
        "banks": {"status": "validated"}, "monthly_rates": {"status": "validated"},
        "discovery": {"warnings": []},
        "verified": ["fhb", "rent"], "updated": ["fhb"], "retained": [],
        "health": {"critical": [], "warnings": ["1 article limit falls within 30 days"],
                   "metrics": {"fhb": {"status": "updated"}, "rent": {"status": "checked"}}},
    }


def hold():
    d = data()
    d["verified"].remove("rent")
    d["retained"].append("rent")
    d["health"]["metrics"]["rent"]["status"] = "retained"
    return d


class Checks(unittest.TestCase):
    def setUp(self):
        old = os.getcwd()
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(os.chdir, old)
        os.chdir(tmp.name)
        self.path = Path("source-review.json")
        self.path.write_text(json.dumps(data()), encoding="utf8")
        self.env = dict(GITHUB_RUN_ID="42", GITHUB_RUN_ATTEMPT="2", GITHUB_SERVER_URL="https://example.org",
                        GITHUB_REPOSITORY="test/pulse", GITHUB_STEP_SUMMARY="summary", EDITION="current",
                        **{k + "_RESULT": "success" for k in r.JOBS})
        self.mail = dict(PULSE_SMTP_HOST="smtp.example.org", PULSE_SMTP_USER="robot@example.org",
                         PULSE_SMTP_PASSWORD="private-test", PULSE_ALERT_TO="owner@example.org")

    def test_no_email_on_success_or_skipped(self):
        self.assertEqual(r.analyse(data())[2], [])
        with patch.object(r, "email_report") as send:
            r.report(self.env, self.path)
            self.env.update({k+"_RESULT": "skipped" for k in r.JOBS})
            r.report(self.env, self.path)
            send.assert_not_called()

    def test_pending_release_is_informational_and_rate_limit_is_an_issue(self):
        d = data()
        entry = d["reserve"]["calendar"]["hc31.xlsx"]
        entry.update(url="https://www.rbnz.govt.nz/statistics/series/c31", pending_release=True)
        _, counts, issues = r.analyse(d)
        self.assertFalse(issues)
        self.assertIn("3 pm", str(counts))
        d["reserve"]["requests"] = [{"http": 429}]
        self.assertIn("HTTP 429", str(r.analyse(d)[2]))

    def test_new_retention(self):
        self.assertIn("1 series retained", r.analyse(hold())[0])

    def test_first_failed_download(self):
        d = data()
        d["files"]["hc31.xlsx"] = {"status": "failed", "error": "HTTPError: HTTP Error 403: secret\n::error::"}
        brief, counts, issues = r.analyse(d)
        self.assertIn("1 failed download", brief)
        self.assertIn("0 of 1 RBNZ", counts[-1])
        self.assertIn("HTTP 403", str(issues))
        self.assertNotIn("secret", str(issues))

    def test_unconfirmed_release(self):
        for part, key, value in (("reserve", "index_error", "timeout"),
                                 ("reserve", "calendar", {"hc31.xlsx": {"error": "bad"}}),
                                 ("discovery", "warnings", ["Kāinga Ora index unavailable"]),
                                 ("monthly_rates", "status", "retained"), ("banks", "status", "retained"),
                                 ("health", "critical", ["Expected release needs review"])):
            d = data()
            d[part][key] = value
            self.assertTrue(r.analyse(d)[2], key)

    def test_invalid_report(self):
        d = data()
        d["retained"] = ["fhb"]
        with self.assertRaises(ValueError):
            r.analyse(d)

    def test_late_workbook_identified_without_hiding_alerts(self):
        d = data()
        d["files"]["mcert-chai.xlsx"] = {"status":"candidate"}
        d["health"]["metrics"]["rent"].update(overdue=True, observation="2026-06-30",
                                             rule="MCERT CHAI schedule for 2026-09")
        d["health"]["critical"] = ["Expected release needs review • rent"]
        brief, counts, issues = r.analyse(d)
        self.assertEqual(brief, "Review needed")
        self.assertIn("2026-06", str(issues))
        self.assertIn("2026-09", str(issues))
        self.assertIn(d["health"]["critical"][0], str(issues))
        d["health"]["critical"].append("Expected release needs review • fhb")
        self.assertEqual(r.analyse(d)[0], "Review needed")
        d["files"]["mcert-chai.xlsx"] = {"status":"failed", "error":"timeout"}
        self.assertIn("failed download", r.analyse(d)[0])

    def test_confirmed_ministry_delay_is_visible_but_not_a_failed_run(self):
        d = data()
        d["files"]["mcert-chai.xlsx"] = {"status":"candidate"}
        notice = "Waiting for the next MCERT workbook. Pulse checks daily."
        d["health"]["warnings"].append(notice)
        d["health"]["chai_waiting"] = notice
        for area in ("nz", "wellington"):
            for measure in ("deposit", "mortgage", "rent"):
                k = f"{area}-{measure}-affordability-change"
                d["verified"].append(k)
                d["health"]["metrics"][k] = dict(status="checked", overdue=True,
                    observation="2026-06-30", rule="MCERT CHAI schedule for 2026-09")
        self.path.write_text(json.dumps(d))
        with patch.dict(os.environ, {"GITHUB_OUTPUT":"out"}):
            r.inspect(self.path)
        self.assertIn("alert=no", Path("out").read_text().splitlines())
        self.assertIn("Waiting for MCERT workbook", Path("out").read_text())
        self.assertIn(notice, r.analyse(d)[1])
        for field, key, change in (("health","critical",["Expected release needs review • other"]),
                                   ("files","mcert-chai.xlsx",{"status":"failed"}),
                                   ("banks","status","retained"), ("health","warnings",[])):
            item=json.loads(json.dumps(d))
            item[field][key]=change
            self.assertTrue(r.analyse(item)[2],key)

    def test_adapter_error_does_not_expose_response(self):
        d = data()
        d["adapter_failures"] = {"income": "secret"}
        self.assertNotIn("secret", str(r.analyse(d)))
        self.assertIn("income", str(r.analyse(d)))

    def test_workflow_output(self):
        with patch.dict(os.environ, GITHUB_OUTPUT="outputs"):
            r.inspect(self.path)
            self.path.write_text(json.dumps(hold()), encoding="utf8")
            r.inspect(self.path)
        self.assertEqual(Path("outputs").read_text().splitlines()[1::2], ["alert=no", "alert=yes"])

    def test_published_with_incomplete_sources(self):
        self.env.update(SOURCE_RESULT="failure")
        self.path.write_text(json.dumps(hold()), encoding="utf8")
        with patch("smtplib.SMTP") as server:
            r.report(self.env, self.path)
            server.assert_not_called()
        body = Path("Pulse-failure-report.txt").read_text(encoding="utf8")
        for expected in ("Published and verified", "1 of 2", "rent", "/runs/42", r.REGISTER):
            self.assertIn(expected, body)
            self.assertIn(expected, Path("summary").read_text(encoding="utf8"))

    def test_dashboard_403_keeps_one_alert_and_dates(self):
        d = hold()
        d["files"][r.DASHBOARD] = dict(status="failed", error="HTTP Error 403: Forbidden")
        d["reserve"]["routes"][r.DASHBOARD] = {"route":"dashboard"}
        d["reserve"]["calendar"][r.DASHBOARD] = {"published":"2026-11-26", "next":"2027-03-03"}
        d["adapter_failures"] = {"auxiliary": "No such file or directory /private/" + r.DASHBOARD,
                                 "banks46": "unrelated failure", "independent":"broken"}
        brief,counts,issues = r.analyse(d)
        self.assertIn("1 failed download",brief)
        self.assertIn("1 of 1 other RBNZ",str(counts))
        for term in ("03 Mar 2027", "HTTP 403", "prevented", "auxiliary", "include banks46, independent"):
            self.assertIn(term, str(issues))
        self.assertNotIn("/private/",str(issues))

    def test_dashboard_browser_diagnostics(self):
        for browser,step,expected in (("unavailable","registered workbook","without opening the dashboard"),
                                     ("runner","open","Runner browser started"),
                                     ("bundled","public button","Playwright Chromium started")):
            d=hold()
            d["files"][r.DASHBOARD]=dict(status="failed",error="HTTP Error 403: Forbidden")
            d["reserve"]["routes"][r.DASHBOARD]=dict(step=step,browser=browser)
            brief,counts,issues=r.analyse(d)
            self.assertIn("1 failed download",brief)
            self.assertIn("HTTP 403",str(issues))
            self.assertIn(expected,str(counts))
            self.assertIn(step,str(counts))
            self.assertEqual("without opening" in str(counts),browser=="unavailable")

    def test_invalid_calendar_still_alerts(self):
        self.assertNotIn("release 2027", str(r.dashboard_details({r.DASHBOARD:{"next":"2027"}}, True)))
        self.assertNotIn("refused", str(r.dashboard_details({}, False)))

    def test_unset_mail_visible(self):
        self.env.update(SOURCE_RESULT="failure")
        self.assertIn("GitHub Actions can send its own failure notifications", r.compose(self.env,self.path)[1])
        self.env.update({k:"set" for k in r.SMTP})
        self.assertNotIn("GitHub Actions can send its own failure notifications", r.compose(self.env,self.path)[1])

    def test_profile_allow_list_and_ambiguity(self):
        import display83 as ui
        def card(slug,name,host="cdn.prod.website-files.com"):
            return (f'<a href="/team/{slug}"><img class="team_headshot" '
                    f'src="https://{host}/6a1baf404596ba888865b20e/pic.avif">'
                    f'<div class="heading-style-h5">{name}</div></a>')
        items=ui.portrait_options(card("one","Alex Smith")+card("two","Alex Lee")+
             card("three","Sam Ping","invalid.example")+card("four","Ari &quot; Lee"))
        self.assertEqual(items.count('class="hlf-face"'),1)
        self.assertIn('/team/four',items)
        self.assertIn('&quot;',items)
        self.assertNotIn('Alex',items)
        self.assertNotIn('invalid.example',items)

    def test_team_outage_keeps_contact(self):
        import display83 as ui
        with patch.object(ui,"urlopen",side_effect=TimeoutError()), patch("builtins.print"):
            card=ui.INVITE.format(ui.public_portraits())
        self.assertIn("homeloanfactory.co.nz/contact",card)
        self.assertNotIn("data-photo",card)

    def test_build_failure_before_artifacts(self):
        self.path.unlink()
        self.env.update(BUILD_RESULT="failure", SOURCE_RESULT="skipped", DEPLOY_RESULT="skipped",
                        SAVE_RESULT="skipped", LIVE_RESULT="skipped")
        status, body = r.compose(self.env, self.path)
        self.assertEqual(status, "Publication did not start")
        self.assertIn("No complete source report", body)
        self.assertNotIn(r.REGISTER, body)

    def test_partial_download_log(self):
        self.path.write_text(json.dumps({"files": {"hc31.xlsx": {"status": "failed"}}}), encoding="utf8")
        self.env.update(BUILD_RESULT="failure", DEPLOY_RESULT="skipped", LIVE_RESULT="skipped")
        text = r.compose(self.env, self.path)[1]
        self.assertIn("hc31.xlsx", text)
        self.assertNotIn("passed the checks", text)

    def test_missing_or_malformed_review(self):
        self.path.write_text("{")
        self.env.update(DEPLOY_RESULT="failure", LIVE_RESULT="skipped")
        status, body = r.compose(self.env, self.path)
        self.assertEqual(status, "Publication unconfirmed")
        self.assertIn("No complete source report", body)

    def test_save_failure(self):
        self.env.update(SAVE_RESULT="failure", DEPLOY_RESULT="skipped", LIVE_RESULT="skipped")
        self.assertIn("Save the data history", r.compose(self.env, self.path)[1])

    def test_public_mismatch(self):
        self.env.update(LIVE_RESULT="failure", SOURCE_RESULT="failure")
        status, body = r.compose(self.env, self.path)
        self.assertIn("public checks incomplete", status)
        self.assertIn("Check the sources", body)
        self.assertIn("Webflow", body)
        self.assertNotIn(r.REGISTER, body)

    def test_rollback_and_check_only(self):
        self.env.update(SOURCE_RESULT="failure", DEPLOY_RESULT="skipped", LIVE_RESULT="skipped", EDITION="audit")
        self.assertEqual(r.compose(self.env, self.path)[0], "Check only")
        self.env.update(EDITION="previous", BUILD_RESULT="failure")
        self.assertIn("rollback", r.compose(self.env, self.path)[1])

    def test_smtp_requires_tls_and_sends_once(self):
        with patch("smtplib.SMTP") as smtp:
            self.env.update(self.mail, LIVE_RESULT="failure", SOURCE_RESULT="failure")
            r.report(self.env, self.path)
            client = smtp.return_value.__enter__.return_value
            self.assertEqual([call[0] for call in client.method_calls], ["starttls", "login", "send_message"])
            self.assertTrue(client.starttls.call_args.kwargs["context"].check_hostname)
            msg = client.send_message.call_args.args[0]
            self.assertEqual(str(msg["To"]), "owner@example.org")
            self.assertIn("/runs/42", msg.get_content())
            self.assertNotIn("private-test", msg.as_string())

    def test_server_failure_keeps_report_and_redacts(self):
        with patch("smtplib.SMTP", side_effect=OSError("private-test")):
            self.env.update(self.mail, LIVE_RESULT="failure")
            with self.assertRaises(SystemExit) as error:
                r.report(self.env, self.path)
            self.assertNotIn("private-test", str(error.exception))
            for name in ("summary", "Pulse-failure-report.txt"):
                text = Path(name).read_text(encoding="utf8")
                self.assertNotIn("private-test", text)
                self.assertIn("/runs/42", text)

    def test_partial_configuration_and_header_injection(self):
        with patch("smtplib.SMTP") as smtp:
            for bad in ({"PULSE_ALERT_TO": "owner@example.org"},
                        {**self.mail, "PULSE_ALERT_TO": "owner@example.org\nBcc: test@example.org"}):
                with self.assertRaises(ValueError):
                    r.email_report(bad, "Test", "Test")
            smtp.assert_not_called()


if __name__ == "__main__":
    unittest.main(verbosity=2)
