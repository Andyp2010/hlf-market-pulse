"""Offline RBNZ M10 fixtures, including the September 2026 revision."""
from datetime import date
from io import BytesIO
from unittest import TestCase, main
from urllib.error import HTTPError

from openpyxl import Workbook
import m10_23 as m10

DAY = '2026-12-21'
POINTS = [(date(2025, 6, 30), 3305), (date(2025, 9, 30), 3491),
          (date(2025, 12, 31), 3516), (date(2026, 3, 31), 3282),
          (date(2026, 6, 30), 3555), (date(2026, 9, 30), 3671)]


def book(points=POINTS, extra='HHAL.QC1'):
    wb = Workbook()
    wb.active.title = 'Notes'
    sh = wb.create_sheet('Data')
    # Deliberately reorder the columns and leave the lagged series blank.
    sh.append(['Series Id', extra, m10.SERIES, 'HPI.Q.H01T0.ia'])
    for stamp, v in points:
        sh.append([stamp, None, v, None])
    out = BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()


PAGE = b"""
<h1>Housing (M10)</h1>
<div>Released:</div><div><time datetime="2026-12-17">17 December 2026</time></div>
<div>Next release:</div><div>19 January 2027</div>
<table><tr><th></th><th>House sales</th><th>HPI</th><th>Housing stock</th>
<th>Residential investment&nbsp;(GDP)</th></tr>
<tr><th>Date</th><th>(Number)</th><th>(Index)</th><th>($m)</th><th>(Real $m)</th></tr>
<tr><td colspan="5">Previous years:</td></tr>
<tr><td>Sept 2024</td><td>22,341</td><td>3381</td><td>1,618,019</td><td>3,667</td></tr>
<tr><td>Sept 2025</td><td>23,279</td><td>3376</td><td>1,650,895</td><td>3,491</td></tr>
<tr><td colspan="5">Quarterly:</td></tr>
<tr><td>Dec 2025</td><td>26,345</td><td>3392</td><td>1,656,807</td><td>3,516</td></tr>
<tr><td>Mar 2026</td><td>22,538</td><td>3404</td><td>1,666,677</td><td>3,282</td></tr>
<tr><td>Jun 2026</td><td>21,481</td><td>3365</td><td>1,658,764</td><td>3,555</td></tr>
<tr><td>Sept 2026</td><td>-</td><td>-</td><td>-</td><td><strong>3,671</strong></td></tr></table>"""


def fetch(data, page=PAGE, day=DAY):
    return m10.fetch(day, {m10.BOOK: data, m10.PAGE: page}.__getitem__)['investment']


class TestM10(TestCase):
    def test_workbook_series_and_provenance(self):
        raw = book()
        result = fetch(raw)
        self.assertEqual(result, dict(raw=raw, url=m10.BOOK, publication_date='2026-12-17',
                                      history={d.strftime('%Y-%m'): v for d, v in POINTS}))

    def test_fallback_and_newer_summary(self):
        for data in (b'outage', book(POINTS[:-1])):
            result = fetch(data)
            self.assertEqual(result['url'], m10.PAGE)
            self.assertEqual(result['raw'], PAGE)
            self.assertEqual(result['publication_date'], '2026-12-17')
            self.assertEqual(result['history']['2026-09'], 3671)
            self.assertEqual(len(result['history']), 5)

    def test_fresh_quarter_and_revisions_without_matching_page(self):
        new = POINTS[:-1] + [(date(2026, 9, 30), 3672), (date(2026, 12, 31), 3701)]
        result = fetch(book(new), day='2027-03-18')
        self.assertIsNone(result['publication_date'])
        self.assertEqual(result['history']['2026-09'], 3672)
        self.assertEqual(result['history']['2026-12'], 3701)

    def test_no_date_from_another_release(self):
        raw = book()
        for page in (b'', PAGE.replace(b'3,555', b'3,507'), PAGE.replace(b'17 December', b'25 December'),
                     PAGE.replace(b'<td>-', b'<td>123'), PAGE.replace(b'17 December 2026', b'19 January 2027')):
            result = fetch(raw, page, '2027-01-19' if b'25 December' not in page else DAY)
            self.assertIsNone(result['publication_date'])
            self.assertEqual(result['url'], m10.BOOK)

    def test_reject_ambiguous_or_incomplete_data(self):
        for raw in (book(extra=m10.SERIES), book(POINTS + POINTS[-1:]),
                    book(POINTS[:-2] + POINTS[-1:]), book(POINTS + [(date(2026, 12, 31), 1)]),
                    book(POINTS[:-1] + [(date(2026, 9, 30), -1)])):
            with self.assertRaises(ValueError):
                fetch(raw, PAGE.replace(b'Real $m', b'Nominal $m'))

    def test_denied_client_is_not_retried(self):
        calls = []
        def denied(url):
            calls.append(url)
            raise HTTPError(url, 429, 'Limit', None, None)
        with self.assertRaises(HTTPError):
            m10.fetch(DAY, denied)
        self.assertEqual(calls, [m10.BOOK])


if __name__ == '__main__':
    main()
