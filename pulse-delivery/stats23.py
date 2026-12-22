"""Collect the two Stats NZ releases for Pulse from their published editions.

Keep the GDP production series separate from expenditure, current dollars and
per-capita measures. The monthly rent indexes measure prices, not median rents.
"""
import calendar
import csv
import html
import io
import json
import math
import re
from datetime import date, datetime
from html.parser import HTMLParser
from urllib.parse import urljoin, urlsplit

HOST = 'https://www.stats.govt.nz'
NAMES = {'gdp': 'Gross-domestic-product', 'rent': 'Selected-price-indexes'}
SERIES = {
    'gdp': {'SNEQ.SG01RSC00B01': 'gdp'},
    'rent': {'CPIM.SE9041S': 'stock', 'CPIM.SE9041F': 'flow'},
}


class NotReleased(ValueError):
    """No published table or data file for this period yet."""


def _shift(period, months):
    year, month = map(int, period.split('-'))
    y, m = divmod(12 * year + month - 1 + months, 12)
    return f'{y:04d}-{m + 1:02d}'


def _growth(levels, lag):
    out = {}
    for period, value in sorted(levels.items()):
        prior = levels.get(_shift(period, -lag))
        if prior is not None:
            out[period] = round(100 * (value / prior - 1), 1) or 0.0
    return out


def _csv_data(kind, raw, period):
    # CSV metadata can contain non-UTF-8 punctuation. Series IDs, units,
    # numeric values and period fields are ASCII and checked independently.
    records = csv.DictReader(io.StringIO(raw.decode('utf-8-sig', errors='replace'), newline=''))
    headers = [x.strip().lower() for x in records.fieldnames or []]
    if len(set(headers)) != len(headers) or not {'series_reference','period','data_value','units'} <= set(headers):
        raise ValueError('Stats NZ CSV columns changed')
    records.fieldnames = headers
    ids = SERIES[kind]
    levels = {key: {} for key in ids.values()}
    seen = set()
    for row in records:
        ref = row['series_reference']
        if ref not in ids:
            continue
        key = ids[ref]
        units = row['units'].strip().lower()
        if units != ('dollars' if kind == 'gdp' else 'index'):
            raise ValueError('Unexpected units for ' + ref)
        match = re.fullmatch(r'(\d{4})[.-](0[1-9]|1[012]|1)', row['period'].strip())
        if not match:
            raise ValueError('Invalid Stats NZ period')
        # Some spreadsheet exports strip a trailing zero from October.
        p = match[1] + '-' + match[2].ljust(2, '0')
        if p > period or (kind == 'gdp' and int(p[-2:]) % 3) or (key, p) in seen:
            raise ValueError('Unexpected or repeated Stats NZ period ' + p)
        seen.add((key, p))
        value = row['data_value'].strip()
        if value.upper() in ('', 'NA', '..', '...') or (row.get('suppressed') or '').lower() in ('y','yes','true','1'):
            continue
        number = float(value)
        if not math.isfinite(number) or number <= 0:
            raise ValueError('Invalid Stats NZ level ' + ref)
        levels[key][p] = number
    result = {}
    for key, series in levels.items():
        result[key] = {'history': _growth(series, 3 if kind == 'gdp' else 12)}
        if kind == 'rent':
            result[key]['monthly'] = _growth(series, 1)
            result[key]['index_levels'] = series
        if any(period not in data for data in result[key].values()):
            raise ValueError('Missing latest Stats NZ base or observation for ' + key)
    return result


class _Rows(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables = []
        self.row = self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag == 'table':
            self.tables.append([])
        elif tag == 'tr' and self.tables:
            self.row = []
        elif tag in ('th', 'td') and self.row is not None:
            self.cell = []

    def handle_data(self, text):
        if self.cell is not None:
            self.cell.append(text)

    def handle_endtag(self, tag):
        if tag in ('td', 'th') and self.cell is not None:
            self.row.append(' '.join(''.join(self.cell).lower().split()))
            self.cell = None
        elif tag == 'tr' and self.row is not None:
            self.tables[-1].append(self.row)
            self.row = None


def _percent(text):
    text = text.replace('−', '-').removesuffix('%').strip()
    if not re.fullmatch(r'[+-]?\d{1,3}(?:\.\d+)?', text) or abs(float(text)) > 100:
        raise ValueError('Invalid Stats NZ percentage')
    return float(text)


def _table_data(kind, page, period):
    # Silverstripe can serve the article text in JSON instead of the DOM.
    parser = _Rows()
    parser.feed(page)
    if not parser.tables:
        for m in re.finditer(r'"Content"\s*:\s*("(?:[^"\\]|\\.)*")', page):
            try:
                block = json.loads(m[1])
            except ValueError:
                continue
            parser.feed(block)
    for table in parser.tables:
        for i, headers in enumerate(table):
            if kind == 'gdp' and headers[:3] == ['quarter', 'quarterly growth (%)', 'annual growth (%)']:
                history = {}
                for row in table[i + 1:]:
                    if not row or not re.fullmatch(r'(mar|jun|sep|dec) \d{4}', row[0]):
                        continue
                    p = datetime.strptime(row[0], '%b %Y').strftime('%Y-%m')
                    if p in history or p > period or len(row) < 3:
                        raise ValueError('Unexpected GDP table period')
                    history[p] = _percent(row[1])
                if period in history and _shift(period, -3) in history:
                    return {'gdp': {'history': dict(sorted(history.items()))}}
            if kind == 'rent' and headers[1:3] == ['monthly percentage change', 'annual percentage change']:
                out = {}
                for row in table[i + 1:]:
                    if len(row) < 3:
                        continue
                    m = re.fullmatch(r'(stock|flow) measure of rental property', row[0])
                    if m:
                        if m[1] in out:
                            raise ValueError('Repeated Stats NZ rental measure')
                        out[m[1]] = {'history': {period: _percent(row[2])}, 'monthly': {period: _percent(row[1])}}
                if len(out) == 2:
                    return out
    return None


def _publication(page, title, period, day):
    # Use the release page's own metadata or date by its heading. Never infer
    # a publication date from the month, next release notice or retrieval time.
    text = ' '.join(re.sub('<[^>]+>', ' ', page).split())
    match = re.search(re.escape(title) + r'\s+(\d{1,2} [a-z]+ \d{4}),\s*\d{1,2}:\d\d', text, re.I)
    if match:
        published = datetime.strptime(match[1], '%d %B %Y').date().isoformat()
    else:
        # Related releases have their own PageDate in the same script.
        path = '/information-releases/' + title.replace(':', '').replace(' ', '-').lower() + '/'
        dates = set()
        for entry in re.split(r'[{}]', page):
            url = re.search(r'"PageLink"\s*:\s*"([^"]+)"', entry)
            pub = re.search(r'"PageDate"\s*:\s*"(\d{4}-\d\d-\d\d)', entry)
            if pub and url and urlsplit(url[1]).path == path:
                dates.add(pub[1])
        if not dates and '"PageLink"' not in page:
            dates = set(re.findall(r'"PageDate"\s*:\s*"(\d{4}-\d\d-\d\d)', page))
        if len(dates) != 1:
            return None
        published = dates.pop()
    if date.fromisoformat(published) > date.fromisoformat(day) or published[:7] <= period:
        raise ValueError('Implausible Stats NZ publication date')
    return published


def _links(page, slug):
    matches = re.findall(r"""(?:href\s*=\s*|["']DocumentLink["']\s*:\s*)["']([^"'< >]+)["']""", page, re.I)
    links = set()
    for href in matches:
        url = urljoin(HOST, href)
        parts = urlsplit(url)
        if parts.scheme != 'https' or parts.netloc != 'www.stats.govt.nz':
            continue
        if re.fullmatch(slug + r'(?:-corrected|-v\d+)?\.csv', parts.path.split('/')[-1], re.I):
            links.add(url)
    corrected = [u for u in links if '-corrected.csv' in u.lower()]
    if len(corrected or links) > 1:
        raise ValueError('Ambiguous Stats NZ CSV edition')
    return next(iter(corrected or links), None)


def _edition(kind, period, day, get):
    name = NAMES[kind]
    year, month = map(int, period.split('-'))
    label = calendar.month_name[month] + '-' + str(year) + ('-quarter' if kind == 'gdp' else '')
    slug = (name + '-' + label).lower()
    title = name.replace('-', ' ') + ': ' + label.replace('-', ' ')
    release = HOST + '/information-releases/' + slug + '/'
    try:
        body = get(release)
    except Exception:
        body = b''
    page = html.unescape(body.decode('utf-8-sig')).replace('\\/', '/')
    is_edition = title.lower() in ' '.join(re.sub('<[^>]+>', ' ', page).lower().split())
    csv_url = _links(page, slug)
    published = _publication(page, title, period, day) if is_edition or csv_url else None
    table = _table_data(kind, page, period) if is_edition else None
    if not csv_url:
        # Direct official edition path also works when only a JS shell loads.
        csv_url = f'{HOST}/assets/Uploads/{name}/{name}-{label}/Download-data/{slug}.csv'
    try:
        data = get(csv_url)
    except Exception:
        data = None
    if data and not data.lstrip().startswith(b'<'):
        out = _csv_data(kind, data, period)
        if table:
            for key, metrics in table.items():
                for metric, values in metrics.items():
                    if abs(out[key][metric][period] - values[period]) > 0.100001:
                        raise ValueError('Stats NZ table and CSV disagree for ' + key)
                    # Rounding may differ by 0.1 point on published levels.
                    # Keep the full history reproducible from the hashed CSV.
        raw, url = data, csv_url
    elif table:
        out, raw, url = table, body, release
    else:
        if is_edition or _links(page, slug):
            raise ValueError('Published edition cannot be verified')
        raise NotReleased('No usable release or download')
    for result in out.values():
        result.update(raw=raw, url=url, publication_date=published)
    return out


def fetch(kind, day, get):
    """Read the newest complete edition as of the NZ calendar date given."""
    if kind not in NAMES:
        raise ValueError('Unknown Stats NZ source')
    date.fromisoformat(day)
    step = 3 if kind == 'gdp' else 1
    period = _shift(day[:7], -1)
    period = _shift(period, -(int(period[-2:]) % step))
    errors = []
    for _ in range(3):
        try:
            return _edition(kind, period, day, get)
        except NotReleased as exc:
            errors.append(f'{period} {exc}')
            period = _shift(period, -step)
    raise ValueError('No complete Stats NZ ' + kind + ' edition: ' + ', '.join(errors))
