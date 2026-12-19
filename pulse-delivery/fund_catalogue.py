"""Build the private-review KiwiSaver directory from the free FundCompare API.
Run python pulse-delivery/fund_catalogue.py from the repo root.
Name discovery and averages for research only. Never use to populate after-tax forecasts.
"""
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
import json
from pathlib import Path
import re
from time import sleep
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo

BASE = 'https://fundcompare.co.nz'
OUT = Path(__file__).with_name('review') / 'kiwisaver-directory.json'
KEY = r'[a-z0-9-]+/[a-z0-9-]+'

def fetch(url):
    for attempt in range(3):
        try:
            with urlopen(Request(url, headers={'User-Agent':'HLF-Pulse/1.0 (KiwiSaver directory)'}), timeout=30) as res:
                return res.read().decode('utf-8')
        except OSError:
            if attempt == 2:
                raise
            sleep(2 ** attempt)

def discover():
    index = fetch(BASE + '/llms-full.txt')
    keys = set(re.findall(re.escape(BASE) + '/api/fund/(' + KEY + ')/facts.json', index))
    providers = set(re.findall(re.escape(BASE) + '/api/provider/[a-z0-9-]+/facts.json', index))
    if len(providers) < 28:
        raise ValueError('Incomplete provider index')
    with ThreadPoolExecutor(4) as pool:
        for reply in pool.map(fetch, sorted(providers)):
            for f in json.loads(reply)['fund_summaries']:
                keys.add(f['url'].removeprefix(BASE + '/funds/'))
        if len(keys) < 390 or not all(re.fullmatch(KEY, k) for k in keys):
            raise ValueError('Unexpected directory change')
        def load(k):
            record = json.loads(fetch(BASE + '/api/fund/' + k + '/facts.json'))
            if record['url'] != BASE + '/funds/' + k:
                raise ValueError('Fund identity changed')
            return record
        return list(pool.map(load, sorted(keys)))

def build(records, today):
    rows, names, codes = {}, set(), set()
    for j in records:
        k = j['url'].removeprefix(BASE + '/funds/')
        pair = (j['scheme'].strip(), j['fund_name'].strip())
        code = j.get('fnd_code') or None
        if (not re.fullmatch(KEY, k) or k in rows or not all(pair) or pair in names
                or (j['fund_category'] != 'KiwiSaver' and not (pair[0] == 'Summer KiwiSaver Scheme' and j['fund_category'] is None)) or code and (not re.fullmatch(r'FND[0-9]+', code) or code in codes)):
            raise ValueError('Check fund identifier ' + k)
        names.add(pair)
        codes.add(code)
        stamp = date.fromisoformat(j['data_freshness'][:10])
        if stamp > today:
            raise ValueError('Future timestamp ' + k)
        start = date.fromisoformat(j['fund_start_date'][:10]) if j.get('fund_start_date') else None
        def average(years, label):
            v = j.get(label + '_year_average_return_pct')
            if not start or (today-stamp).days > 365 or (stamp.year-years,stamp.month,stamp.day) < (start.year,start.month,start.day):
                return None
            return v if type(v) in (int,float) and -100 <= v <= 100 else None
        rows[k] = [k,*pair,code,stamp.isoformat(),average(3,'three'),average(5,'five'),average(10,'ten')]
    if len(rows) < 390 or len({r[1] for r in rows.values()}) < 36:
        raise ValueError('Incomplete directory')
    return dict(format=1,checked=today.isoformat(),rows=[rows[k] for k in sorted(rows)])

def save(d):
    if OUT.exists():
        old = json.loads(OUT.read_text(encoding='utf8'))
        previous = {r[0]:r for r in old['rows']}
        current = {r[0]:r for r in d['rows']}
        if any(k not in current or r[1:3]!=current[k][1:3] or r[3] and r[3]!=current[k][3]
               or current[k][4]<r[4] for k,r in previous.items()):
            raise ValueError('Review discontinued, renamed, changed or older records before replacing')
    OUT.parent.mkdir(parents=True, exist_ok=True)
    tmp = OUT.with_suffix('.tmp')
    tmp.write_text(json.dumps(d, ensure_ascii=False, separators=(',',':'))+'\n', encoding='utf8')
    tmp.replace(OUT)
    print(len(d['rows']), 'fund entries checked', d['checked'])

if __name__ == '__main__':
    save(build(discover(),datetime.now(ZoneInfo('Pacific/Auckland')).date()))
