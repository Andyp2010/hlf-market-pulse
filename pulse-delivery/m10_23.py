"""Stats NZ real residential investment via RBNZ Housing (M10), in NZD millions."""
from datetime import date, datetime
from html.parser import HTMLParser
from io import BytesIO
import math
import re
from zipfile import ZipFile

from openpyxl import load_workbook

BOOK = 'https://www.rbnz.govt.nz/-/media/project/sites/rbnz/files/statistics/series/m/m10/hm10.xlsx'
PAGE = 'https://www.rbnz.govt.nz/en/statistics/series/economic-indicators/housing'
SERIES = 'GDE.Q.EI24.RA'
EMPTY = {'', '-', '–', '—', '..'}


def _add(history, stamp, value, day):
    key = stamp.strftime('%Y-%m')
    if stamp.month % 3 or key >= day[:7] or key in history:
        raise ValueError('M10 duplicate, incomplete or invalid quarter ' + key)
    if isinstance(value, str):
        if not re.fullmatch(r'(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?', value.strip()):
            raise ValueError('M10 unexpected investment format')
        value = float(value.replace(',', ''))
    if type(value) not in (int, float) or not math.isfinite(value) or value <= 0:
        raise ValueError('M10 invalid real investment')
    history[key] = float(value)


def _continuous(history):
    keys = sorted(history)
    quarters = [int(k[:4]) * 4 + int(k[5:]) // 3 for k in keys]
    if len(keys) < 4 or quarters[-1] - quarters[0] + 1 != len(keys):
        raise ValueError('M10 incomplete quarterly history')
    return {key: history[key] for key in keys}


def workbook(raw, day):
    with ZipFile(BytesIO(raw)) as archive:
        if sum(x.file_size for x in archive.infolist()) > 32 * 1024**2:
            raise ValueError('M10 workbook too large')
    book = load_workbook(BytesIO(raw), read_only=True, data_only=True, keep_links=False)
    try:
        # Match the RBNZ identifier, never a fixed column or a magnitude.
        matches = []
        for sheet in book.worksheets:
            for n, row in enumerate(sheet.iter_rows(max_row=24, values_only=True), 1):
                if row and str(row[0]).strip().lower() == 'series id':
                    matches.extend((sheet, n, i) for i, cell in enumerate(row)
                                   if str(cell).strip() == SERIES)
        if len(matches) != 1:
            raise ValueError('Missing or ambiguous M10 investment series')
        sheet, n, i = matches[0]
        history = {}
        for row in sheet.iter_rows(min_row=n + 1, max_col=i + 1, values_only=True):
            stamp = row[0]
            if isinstance(stamp, str) and re.fullmatch(r'\d{4}-\d{2}-\d{2}', stamp.strip()):
                stamp = date.fromisoformat(stamp.strip())
            if isinstance(stamp, date):
                _add(history, stamp, row[i], day)
        return _continuous(history)
    finally:
        book.close()


class _Page(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables, self.text = [], []
        self.table = self.row = self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag == 'table':
            self.table = []
            self.tables.append(self.table)
        elif tag == 'tr' and self.table is not None:
            self.row = []
            self.table.append(self.row)
        elif tag in ('th', 'td') and self.row is not None:
            self.cell = []

    def handle_data(self, data):
        self.text.append(data)
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in ('th', 'td') and self.cell is not None:
            self.row.append(' '.join(' '.join(self.cell).split()))
            self.cell = None
        elif tag == 'tr':
            self.row = None
        elif tag == 'table':
            self.table = None


def summary(raw, day):
    page = _Page()
    page.feed(raw.decode('utf-8-sig'))
    page.close()
    # The public table has separate heading and unit rows and a sparse annual
    # comparison section. Only use the continuous run plus the year-ago point.
    matches = [(table, i) for table in page.tables for row in table for i, value in enumerate(row)
               if value.casefold() == 'residential investment (gdp)']
    if len(matches) != 1:
        raise ValueError('Missing or ambiguous M10 summary heading')
    table, i = matches[0]
    if not i or not any(len(r) > i and r[0].lower() == 'date'
                        and r[i].casefold() == '(real $m)' for r in table):
        raise ValueError('M10 investment unit mismatch')
    history, gdp_only = {}, {}
    for row in table:
        if not row or not re.fullmatch(r'(?:Mar(?:ch)?|Jun(?:e)?|Sep(?:t|tember)?|Dec(?:ember)?) \d{4}', row[0], re.I):
            continue
        if len(row) <= i:
            raise ValueError('M10 summary missing column')
        stamp = datetime.strptime(row[0][:3] + row[0][-4:], '%b%Y')
        _add(history, stamp, row[i], day)
        gdp_only[stamp.strftime('%Y-%m')] = len(row) == 5 and all(
            v in EMPTY for j, v in enumerate(row) if j not in (0, i))
    if len(history) < 4:
        raise ValueError('M10 missing quarterly observations')
    last = max(history)
    prior = str(int(last[:4]) - 1) + last[4:]
    recent = _continuous({k: v for k, v in history.items() if k >= prior})
    # The M10 page is also reissued when sales and housing stock arrive a
    # month later. Only credit an explicit release for the GDP-only quarter.
    dates = set(re.findall(r'\bReleased:\s+(\d{1,2} [A-Za-z]+ \d{4})\b',
                           ' '.join(' '.join(page.text).split()), re.I))
    published = None
    if len(dates) == 1 and gdp_only[last]:
        release = datetime.strptime(dates.pop(), '%d %B %Y').date()
        gap = (release.year - int(last[:4])) * 12 + release.month - int(last[5:])
        if 0 < gap <= 3 and release.isoformat() <= day:
            published = release.isoformat()
    return recent, published


def fetch(day, get):
    """Use the caller's paced RBNZ client. Return evidence for the selected source."""
    day = date.fromisoformat(day).isoformat()
    try:
        raw = get(BOOK)
        history = workbook(raw, day)
    except Exception as exc:
        if getattr(exc, 'code', None) in (401, 403, 429):
            raise
        history = None
        book_error = exc
    try:
        html = get(PAGE)
        recent, published = summary(html, day)
    except Exception as exc:
        if history is None:
            raise ValueError(f'M10 workbook: {book_error}. M10 summary: {exc}') from exc
        published = None
    else:
        if history is None or max(recent) > max(history):
            return {'investment': dict(history=recent, url=PAGE, raw=html, publication_date=published)}
        # Stale HTML, revisions or different editions must not date the file.
        if max(recent) != max(history) or any(
                k not in history or abs(history[k] - v) > 0.5 for k, v in recent.items()):
            published = None
    return {'investment': dict(history=history, url=BOOK, raw=raw, publication_date=published)}
