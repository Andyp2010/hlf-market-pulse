"""Check CHAI and monthly KiwiSaver workbooks independently of the publishers' calendars."""
import calendar
import html
import math
import re
from datetime import date, datetime, timedelta
from urllib.parse import urlsplit, unquote
from zoneinfo import ZoneInfo

HUD = 'https://www.hud.govt.nz/stats-and-insights/stats-and-insights-release-schedule/product-release-by-date'
IRD = 'https://www.ird.govt.nz/about-us/tax-statistics/statistics-timetable'
DATA = 'https://www.ird.govt.nz/about-us/tax-statistics/kiwisaver/datasets'
WITHDRAWALS = ('kiwisaver-first-home', 'kiwisaver-hardship-withdrawals')
MONTHLY = {*WITHDRAWALS, 'kiwisaver-savings-suspensions'}
RELATED = MONTHLY | {'kiwisaver-first-home-mean', 'kiwisaver-hardship-mean',
                     'kiwisaver-first-home-quarterly-trend'}
# Fall back to previously observed dates if the rolling calendar drops past months.
# These are review dates only, never evidence of publication.
KNOWN = {'2026-09': '2026-12-18', '2026-12': '2027-03-19', '2027-03': '2027-06-18'}


def install(lib):
    hooks = [
        ('download82.py', 'newest(housing66.PAGE,AFFORDABILITY_FILE,get)',
         'housing23.chai_link(filenames(get(housing66.PAGE),housing66.PAGE))'),
        ('renew84.py', "    (root/'discovery.json').write_text",
         "    housing23.discover(info,grab,cache.get(DATA))\n    (root/'discovery.json').write_text"),
        ('release.py', '        import markets94',
         '        housing23.validate_group(batch)\n        import markets94'),
        ('run82.py', '    sets=list(groups.values())+[HLF,MONTH,market46.BANKS]',
         '    sets=list(groups.values())+[HLF,MONTH,market46.BANKS,housing23.RELATED]'),
        ('quality84.py', '        failure=None if k in ok',
         '        housing23.review(a,k,v,prev,day,report.get("discovery",{}))\n        failure=None if k in ok'),
        ('quality84.py', "    report['health']=dict(warnings=notices,critical=critical,metrics=rows)",
         "    report['health']=dict(warnings=notices,critical=critical,metrics=rows)\n"
         "    housing23.classify_chai_delay(report,m,day)"),
    ]
    for name, old, new in hooks:
        path = lib / name
        source = path.read_text()
        if source.count(old) != 1:
            raise ValueError('Unexpected housing integration in ' + name)
        path.write_text('import housing23\n' + source.replace(old, new))


def chai_edition(link):
    url = urlsplit(link)
    if url.scheme != 'https' or url.netloc != 'www.hud.govt.nz' or not url.path.startswith('/assets/'):
        return None
    name = unquote(url.path.split('/')[-1])
    match = re.fullmatch(
        r'(?:20\d{2}(?:0[1-9]|1[0-2])Pub[-_ ])?CHAI[-_ ]data[-_ ]download[-_ ]'
        r'(March|June|September|December|Mar|Jun|Sep|Dec)[-_ ](20\d{2})(?:[-_ ]v(\d+))?[.]xlsx',
        name, re.I)
    if match:
        month = datetime.strptime(match[1][:3], '%b').month
        return int(match[2]), month, int(match[3] or 0)


def chai_link(links):
    options = {(edition, link) for link in links if (edition := chai_edition(link))}
    if not options:
        raise ValueError('Missing MCERT CHAI workbook')
    latest = max(options)[0]
    choices = [url for edition, url in options if edition == latest]
    if len(choices) != 1:
        raise ValueError('Ambiguous MCERT CHAI edition')
    return choices[0]


def classify_chai_delay(report, metrics, day):
    """A newly checked, still-current prior workbook can explain a missed release.

    Never waive a missing download, invalid source, mixed group or expired figure.
    Retain each review date and overdue flag in the public register.
    """
    import housing66
    from quality84 import monthend
    health = report['health']
    keys = set(housing66.CHAI)
    alerts = {'Expected release needs review • ' + k for k in keys}
    if not alerts <= set(health['critical']) or not keys <= set(report['verified']):
        return
    file = report['files'].get(housing66.FILE, {})
    edition = chai_edition(file.get('url', ''))
    digest = file.get('sha256', '')
    if not edition or file.get('status') != 'candidate' or not re.fullmatch('[0-9a-f]{64}', digest):
        return
    try:
        stamp = datetime.fromisoformat(file['retrieved'])
    except (KeyError, TypeError, ValueError):
        return
    if stamp.tzinfo is None or stamp.astimezone(ZoneInfo('Pacific/Auckland')).date() != day:
        return
    period = f'{edition[0]:04d}-{edition[1]:02d}'
    target = str(monthend(period, 3))[:7]
    for key in keys:
        row = health['metrics'][key]
        metric = metrics[key]
        if (not row['overdue'] or row['status'] not in ('checked', 'updated')
                or row['checked'] != str(day) or row['expires'] <= str(day)
                or row.get('review_basis') != HUD or row.get('review_by', '9999') >= str(day)
                or row.get('rule') != 'MCERT CHAI schedule for ' + target
                or row['observation'] != str(monthend(period))
                or metric['period'] != period or metric['source_sha256'] != digest):
            return
    notice = (f'MCERT affordability data covers {period}. Waiting for {target} for {len(keys)} series. '
              'Pulse checks the ministry workbook daily.')
    health['critical'] = [item for item in health['critical'] if item not in alerts]
    health['warnings'].append(notice)
    health['chai_waiting'] = notice


def plain(raw):
    return ' '.join(html.unescape(re.sub('<[^>]*>', ' ', raw)).split())


def schedule(raw, product="Change in Housing Affordability Indicators"):
    dates = {}
    for tr in re.findall(r'<tr\b[^>]*>(.*?)</tr>', raw.decode('utf-8-sig'), re.I | re.S):
        match = re.search(r'(\d{1,2} [a-z]+ 20\d\d) ' + re.escape(product)
                          + r' ([a-z]+ 20\d\d)\b', plain(tr), re.I)
        if not match:
            continue
        due = datetime.strptime(match[1], '%d %B %Y').date()
        period = datetime.strptime(match[2], '%B %Y').strftime('%Y-%m')
        if product == "Change in Housing Affordability Indicators" and int(period[-2:]) % 3:
            raise ValueError('Unexpected CHAI quarter')
        if due.strftime('%Y-%m') <= period or dates.setdefault(period, str(due)) != str(due):
            raise ValueError('Inconsistent CHAI calendar')
    if not dates:
        raise ValueError('CHAI calendar unavailable')
    return dates


def ird_index(raw):
    page = plain(raw.decode('utf-8-sig'))
    end, = re.findall(r'Monthly KiwiSaver data\s*[-–—]\s*[a-z]+ 20\d{2} to ([a-z]+ 20\d{2})', page, re.I)
    result = {'through': datetime.strptime(end, '%B %Y').strftime('%Y-%m'), 'url': DATA}
    dates = re.findall(r'Last updated\s*:?\s*(\d{1,2} [a-z]{3,9} 20\d{2})', page, re.I)
    if len(dates) == 1:
        day, month, year = dates[0].split()
        result['page_updated'] = str(datetime.strptime(f'{day} {month[:3]} {year}', '%d %b %Y').date())
    return result


def discover(info, grab, index):
    try:
        page = grab(HUD)
        info['chai_schedule'] = schedule(page)
    except Exception:
        info['warnings'].append('MCERT CHAI schedule unavailable. Checking workbook periods against prior review dates.')
    else:
        try:
            info['sales_schedule'] = schedule(page, "Property and Sales Statistics")
        except ValueError:
            # An absent sales calendar must not interfere with the CHAI check.
            info['sales_schedule'] = {}
    if index:
        try:
            info['kiwisaver_index'] = ird_index(index)
        except ValueError:
            info['warnings'].append('IRD monthly KiwiSaver index period unconfirmed. Workbook checks remain active.')


def validate_group(batch):
    import housing66
    from suspensions93 import contiguous
    if batch.keys() & housing66.CHAI.keys():
        if not housing66.CHAI.keys() <= batch.keys():
            raise ValueError('Incomplete CHAI group')
        records = [batch[k] for k in housing66.CHAI]
        if len({(r['period'], r['source_sha256']) for r in records}) != 1:
            raise ValueError('Mixed CHAI editions')
        for record in records:
            data = record['matched_inputs']
            if data.keys() != record['history'].keys() or any(
                data[p]['annual'] != value for p, value in record['history'].items()
            ):
                raise ValueError('CHAI history differs from workbook components')
    if batch.keys() & MONTHLY:
        if not MONTHLY <= batch.keys():
            raise ValueError('Incomplete KiwiSaver group')
        a, b = (batch[k] for k in WITHDRAWALS)
        if a['history'].keys() != b['history'].keys():
            raise ValueError('Withdrawal amounts cover different months')
        contiguous(sorted(a['history']))
        for record in (a, b):
            h, counts = record['history'], record['member_count_history']
            p = record['period']
            if (counts.keys() != h.keys() or record['member_count'] != counts[p]
                    or any(type(n) not in (int, float) or not math.isfinite(n) or n <= 0 or n % 10
                           for n in counts.values())
                    or not math.isclose(record['estimated_mean_withdrawal'], h[p] * 1e6 / counts[p])):
                raise ValueError('IRD monthly withdrawal amount and rounded member count do not reconcile')


def review(row, key, record, previous, day, discovery):
    import housing66
    from quality84 import monthend
    p = record['period']
    if key in housing66.CHAI:
        target = str(monthend(p, 3))[:7]
        same = previous.get('observation') == row['observation'] and previous.get('review_basis') == HUD
        prior = previous.get('review_by') if same else None
        due = discovery.get('chai_schedule', {}).get(target) or prior or KNOWN.get(target)
        if prior and prior <= str(day) and prior < due:
            due = prior
        if due:
            row.update(review_basis=HUD, review_by=due, review=min(due, row['expires']),
                       rule='MCERT CHAI schedule for ' + target)
            if str(day) >= due:
                row['discovery'] = f'Awaiting a validated {target} quarter. Last accepted quarter is {p}.'
        elif row['review'] < str(day):
            row['discovery'] = 'CHAI schedule unconfirmed. Check the next quarter against the workbook.'
    elif key in MONTHLY:
        # A November observation is due by the last weekday of December.
        # This series next needs December, due by the last weekday of January.
        due = monthend(p, 2)
        due -= timedelta(days=max(0, due.weekday() - 4))
        row.update(review_basis=IRD, review_by=str(due), review=min(str(due), row['expires']),
                   rule='IRD monthly upload by the last weekday of the following month')
        index = discovery.get('kiwisaver_index')
        if index:
            row['publisher_index'] = index
            if index['through'] > p:
                row['discovery'] = 'IRD lists a newer month. Awaiting workbook validation.'
                row['review'] = min(row['review'], str(day - timedelta(days=1)))
            elif index['through'] < p:
                row['discovery'] = 'The IRD listing trails the workbook. Publication date unconfirmed.'
        if day > due and not row.get('discovery'):
            row['discovery'] = 'The next monthly KiwiSaver workbook is due for review.'


def check_outputs(read, feed):
    """Check the public series against the tables, downloads and calculator inputs they supply."""
    def dataset(key):
        record = read(key + '/data.json')
        item = feed['tickers'][key]['primary_measure']
        if (record['period'],record['value']) != (item['period'],item['value']):
            raise ValueError('Inconsistent Pulse output for ' + key)
        return record

    def same(actual, expected, key):
        if not math.isclose(actual, expected, abs_tol=1e-8, rel_tol=1e-9):
            raise ValueError('Unreconciled output for ' + key)

    import housing66
    validate_group({k:dataset(k) for k in housing66.CHAI})
    monthly = {k:dataset(k) for k in MONTHLY}
    validate_group(monthly)
    for key in WITHDRAWALS:
        row = monthly[key]
        mean = dataset(key.replace('-withdrawals','')+'-mean')
        if row['period'] != mean['period']:
            raise ValueError('Wrong withdrawal average month')
        same(row['estimated_mean_withdrawal'], mean['value'], key)
    trend = dataset('kiwisaver-first-home-quarterly-trend')
    home = monthly[WITHDRAWALS[0]]
    end = max(p for p in home['history'] if int(p[-2:]) % 3 == 0)
    if trend['period'] != end:
        raise ValueError('Stale complete KiwiSaver quarter')
    months = sorted(p for p in home['history'] if p <= end)[-3:]
    same(trend['components'][end][0], sum(home['history'][m] for m in months), 'KiwiSaver quarterly total')

    timeline = feed['mortgage_market_share_timeline']['history'][-1]
    for key,group in [('fhb-share','fhb'),('refinance','refinances')]:
        row = dataset(key)
        if row['period'] != timeline['ym']:
            raise ValueError('Mortgage commitments timeline month mismatch')
        same(row['value'], 100*timeline['raw_val_m'][group]/timeline['total_val_m'], key)
    rates = read('mortgage-rate-history/data.json')
    settled = dataset('settled-rates')
    i = rates['columns'].index('B30_1y')
    for row in rates['rows']:
        if row[i] is not None:
            same(settled['history'][row[0]], row[i]/100, 'One-year settlements ' + row[0])
    stock = dataset('existing-mortgage-stock-lvr-refix')
    total,fixed,floating,six,year,later,*parts = stock['components'][stock['period']]
    if abs(total-fixed-floating)>2 or abs(year+later-fixed)>15 or abs(sum(parts)-year)>15 or not 0<=six<=year<=fixed:
        raise ValueError('S33 balances or maturity buckets disagree')
    same(stock['value'], 100*year/fixed, 'Fixed balances repricing within 12 months')

    prices = dataset('nz-median-house-price-quartiles')
    hpi = dataset('mcert-house-price-index-yoy')
    local = dataset('regional-median-house-prices')
    if len({(d['period'],d['source_sha256']) for d in (prices,hpi,local)}) != 1:
        raise ValueError('MCERT sales editions disagree')
    national = local['local_sales']['areas']['National']['New Zealand']
    for period,value in prices['history'].items():
        same(value, national[period][2], 'MCERT median ' + period)
    p = hpi['period']
    prev = str(int(p[:4])-1) + p[4:]
    same(hpi['value'],100*(hpi['index_history'][p]/hpi['index_history'][prev]-1),'MCERT monthly HPI annual change')
