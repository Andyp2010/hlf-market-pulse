"""Four national economic indicators for the signed Pulse release and daily source audit."""
from datetime import date, datetime
from hashlib import sha256
import json
import math
from pathlib import Path
from urllib.parse import urlsplit
import m10_23
import stats23

HERE = Path(__file__).resolve().parent
BASE = HERE / 'economy-dec2026.json'
DIGEST = '2064329b6a7140ba9605c38142c235e64bda8bed00e65336ad6a5e4af4e8d9e7'
GDP = 'nz-quarterly-gdp-growth'
INV = 'nz-real-residential-investment'
STOCK = 'nz-rental-price-index-stock'
FLOW = 'nz-rental-price-index-flow'
GROUPS = {'gdp': {'gdp': GDP}, 'investment': {'investment': INV}, 'rent': {'stock': STOCK, 'flow': FLOW}}
SPECS = {
    GDP: ('income', 'New Zealand quarterly GDP growth', 'percent change', 'SNEQ.SG01RSC00B01',
          'Stats NZ measures production across the economy. This is the percentage change in seasonally adjusted real GDP from the preceding quarter.',
          'GDP tracks the economy as a whole. A rise can coincide with a fall in output per person, and earlier quarters can be revised.'),
    INV: ('building', 'Real residential investment in New Zealand', 'NZD million', m10_23.SERIES,
          'Stats NZ measures investment in residential buildings in inflation-adjusted NZ dollars. The Reserve Bank publishes this quarterly series in Housing M10, in millions.',
          'New construction and improvements to homes contribute to this figure. A sale of an existing home changes ownership without adding to the housing stock.'),
    STOCK: ('rents', 'Rent inflation across all tenancies', 'annual percent change', 'CPIM.SE9041S',
            'Stats NZ’s stock index covers rents across new and existing tenancies. The chart compares each month with the same month a year earlier. The monthly change compares consecutive months.',
            'This measure includes households that stayed put. Compare the flow index if you are moving. For a dollar figure, use the local median rent series.'),
    FLOW: ('rents', 'Rent inflation for new tenancies', 'annual percent change', 'CPIM.SE9041F',
           'Stats NZ’s flow index measures rents on newly started tenancies. The chart compares each month with the same month a year earlier. The monthly change compares consecutive months.',
           'New tenancy rents can move sharply from one month to the next. This national measure can differ from what a landlord is asking in your suburb.')
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def install(lib):
    """Install after family22. Fail if the packaged engine changes these contracts."""
    import family22
    def patch(filename, *pairs):
        path = lib / filename
        body = path.read_text()
        for old, new in pairs:
            require(body.count(old) == 1, 'Unexpected economic release hook in ' + filename + ' ' + old)
            body = body.replace(old, new)
        path.write_text('import economy23\n' + body)

    patch('run82.py',
          ("or k in family22.SPECS,'Unexpected new key'", "or k in family22.SPECS or k in economy23.SPECS,'Unexpected new key'"),
          ('or k in family22.SPECS:continue', 'or k in family22.SPECS or k in economy23.SPECS:continue'),
          ('    family22.add(root,r,edits,report,DAY,new)', '    family22.add(root,r,edits,report,DAY,new)\n    economy23.add(root,r,edits,report,DAY)'),
          ('-set(family22.SPECS) and seq', '-set(family22.SPECS)-set(economy23.SPECS) and seq'))
    n = 170 + len(family22.SPECS)
    patch('status84.py', (f'len(data)!={n} or passed+total!={n}',
                          f'len(data)!={n+len(SPECS)} or passed+total!={n+len(SPECS)}'))
    patch('download82.py',
          ('        bank=pool.submit(reserve84.run,reserve,save,fail,previous=previous,',
           '''        paced=reserve84.Client()
        stats_job=pool.submit(economy23.stats_inputs,get,use_browser,nzdate().isoformat())
        bank=pool.submit(reserve84.run,reserve,save,fail,client=paced,previous=previous,'''),
          ('        trace=bank.result()', '''        trace=bank.result()
        economy23.collect(root,stats_job.result(),paced,nzdate().isoformat(),save,fail)'''))
    patch('reader.py', ('    entry = LEDGER.get(s["sha256"])',
          '''    if s.get('mode') in ('official economic release', 'reviewed economic tables') and s.get('published'):
        return date.fromisoformat(s['published']).isoformat()
    entry = LEDGER.get(s["sha256"])'''))
    patch('clarity91.py', ("else 'source ledger') if pub else None", "else s.get('publication_basis','source ledger')) if pub else None"))
    patch('editorial.py', ('    reference = agency(r)', '''    if k in economy23.SPECS:
        text,calc=economy23.story(k,r)
    reference = agency(r)'''))
    patch('quality84.py', ('    if v.get(\'rate_snapshots\'):return start', '''    if k in economy23.SPECS:
        return economy23.review(k,v,monthend)
    if v.get('rate_snapshots'):return start'''),
          ("if (row['calendar_due'] or row.get('review_by')) and row['overdue']:",
           "if (row['calendar_due'] or row.get('review_by') or k in economy23.SPECS) and row['overdue']:"))
    paths = [lib / (name + '.json') for name in ('editorial', 'interpretations', 'topics')]
    guide, notes, topics = [json.loads(p.read_bytes()) for p in paths]
    for key, (topic, title, unit, code, method, note) in SPECS.items():
        require(key not in guide and key not in notes, 'Duplicate indicator')
        guide[key] = dict(title=title, sentence='In {d}, the figure was {v}.', method=method)
        notes[key] = note
        topics[topic]['tickers'].append(key)
    for path, data in zip(paths, (guide, notes, topics)):
        path.write_text(json.dumps(data, ensure_ascii=False))


def review(k, v, end):
    p = v['period']
    if k in (STOCK, FLOW):
        return (date(2027, 1, 19) if p == '2026-11' else end(p, 2)), 'Next monthly Stats NZ rent release'
    # M10 also refreshes other columns at different times. Only the new GDP quarter counts here.
    return (date(2027, 3, 18) if p == '2026-09' else end(p, 6)), 'Next quarterly GDP release'


def story(k, r):
    p, x, h = r['period'], r['value'], r['history']
    month = datetime.strptime(p, '%Y-%m').strftime('%B %Y')
    def move(n, plural=False):
        if not round(n, 1):
            return '**were unchanged**' if plural else '**was unchanged**'
        return ('rose' if n > 0 else 'fell') + f' **{abs(n):.1f}%**'
    if k in (STOCK, FLOW):
        group = 'on new tenancies' if k == FLOW else 'across new and existing tenancies'
        return (f"In the year to {month}, New Zealand rents {group} {move(x, True)}. "
                f"Compared with the previous month, they {move(r['monthly_change'][p], True)}.",
                'Both figures measure price changes. MBIE’s bond data gives median weekly rents in dollars.')
    before = h[stats23._shift(p, -3)]
    if k == GDP:
        return (f'New Zealand’s real GDP {move(x)} in the {month} quarter. '
                f'In the previous quarter it {move(before)}.', 'Each change is measured against the previous quarter.')
    return (f'Real investment in residential buildings reached **${x/1000:,.3f} billion** in the {month} quarter. '
            f'It {move(100*(x/before-1))} from the previous quarter.',
            f'The previous quarter recorded ${before:,.0f} million. © Reserve Bank of New Zealand, using Stats NZ GDP data.')


def stats_inputs(get, browser, day):
    import agency86
    blocked = False
    def read(url):
        nonlocal blocked
        agency86.check(url, {'www.stats.govt.nz'})
        if blocked:
            raise ValueError('Stats NZ access suspended')
        try:
            body = get(url)
            if (browser and '/information-releases/' in url and b'<html' in body[:4000].lower()
                    and b'DocumentLink' not in body and b'<table' not in body.lower()
                    and b'.csv' not in body):
                with agency86.session(url, {'www.stats.govt.nz'}, 'table, a[href*=".csv" i]') as (_, page):
                    body = page.encode()
            return body
        except Exception as exc:
            blocked |= agency86.blocked(exc)
            raise
    result = {}
    for group in ('gdp', 'rent'):
        try:
            result[group] = stats23.fetch(group, day, read)
        except Exception as exc:
            result[group] = exc
    return result


def collect(root, inputs, paced, day, save, fail):
    # Reuse the one Reserve Bank request counter, delay and denial state for this entire job.
    try:
        inputs['investment'] = m10_23.fetch(day, lambda url: paced.get(url)[1])
    except Exception as exc:
        inputs['investment'] = exc
    metadata = {}
    for group, keys in GROUPS.items():
        name = 'economic-' + group
        try:
            rows = inputs[group]
            if isinstance(rows, Exception):
                raise rows
            require(rows.keys() == keys.keys(), 'Incomplete economic input')
            source = next(iter(rows.values()))
            url, raw = source['url'], source['raw']
            require(all(v['url'] == url and v['raw'] == raw for v in rows.values()), 'Mixed sources')
            ext = Path(urlsplit(url).path).suffix or '.html'
            require(ext in ('.csv', '.xlsx', '.html'), 'Unexpected economic file')
            name += ext
            save(name, url, raw)
            metadata[group] = {k: dict(file=name, sha256=sha256(raw).hexdigest(),
                                      **{a:b for a,b in v.items() if a != 'raw'}) for k,v in rows.items()}
        except Exception as exc:
            fail(name, exc)
    (root / 'economic-inputs.json').write_text(json.dumps(metadata, allow_nan=False))


def baseline():
    """A reviewed first edition, never a successful download or a recurring substitute."""
    raw = BASE.read_bytes()
    require(sha256(raw).hexdigest() == DIGEST, 'Unreviewed initial tables')
    data = json.loads(raw)
    rents = data['rent']
    out = {k:data[k] for k in ('gdp','investment')}
    for i, key in enumerate(('stock','flow')):
        out[key] = dict(history={p:v[i*2+1] for p,v in rents.items()},
                        monthly={p:v[i*2] for p,v in rents.items()},
                        url=rents[max(rents)][5], publication_date=rents[max(rents)][4])
    for item in out.values():
        item.update(file=BASE.name, sha256=DIGEST, reviewed=data['reviewed'])
    return out


def record(key, entry, day, old=None):
    _, title, unit, series, method, _ = SPECS[key]
    step = 1 if key in (STOCK,FLOW) else 3
    url = urlsplit(entry['url'])
    allowed = {'www.rbnz.govt.nz','rbnz.govt.nz'} if key == INV else {'www.stats.govt.nz'}
    require(url.scheme == 'https' and url.netloc in allowed, 'Wrong publisher')
    pub = entry['publication_date']
    h = entry['history']
    p = max(h)
    require(p < day[:7], 'Future or open period')
    if pub:
        require(p < pub[:7] and date.fromisoformat(pub) <= date.fromisoformat(day), 'Invalid source date')
    if old:
        require(old['unit'] == unit and old['series_ids'] == [series] and old['frequency_months'] == step
                and old['period'] <= p, 'Changed identity or older edition')
    def validate(values):
        prev = None
        for period, x in sorted(values.items()):
            require(datetime.strptime(period, '%Y-%m').strftime('%Y-%m') == period
                    and int(period[5:]) % step == 0, 'Bad period')
            require(type(x) in (float,int) and math.isfinite(x) and
                    (0 < x < 100000 if key == INV else -100 < x < 100), 'Invalid value')
            require(prev is None or stats23._shift(prev, step) == period, 'Missing observation')
            prev = period
    validate(h)
    prior = old['history'] if old else {}
    if prior and url.path.lower().endswith(('.csv', '.xlsx')):
        require(prior.keys() <= h.keys(), 'Full download lost history')
    merged = dict(sorted({**prior, **h}.items()))
    validate(merged)
    require(len(merged) >= (13 if step == 1 else 4), 'Insufficient coverage')
    extra = {}
    if step == 1:
        monthly = entry['monthly']
        require(h.keys() <= monthly.keys(), 'Missing monthly rent change')
        months = {**(old or {}).get('monthly_change',{}), **{t:monthly[t] for t in h}}
        validate(months)
        require(months.keys() == merged.keys(), 'Different rent periods')
        extra['monthly_change'] = dict(sorted(months.items()))
        levels = entry.get('index_levels', {})
        if levels:
            require(all(type(n) in (int,float) and math.isfinite(n) and n>0 for n in levels.values())
                    and max(levels)==p and (old or {}).get('index_levels',{}).keys()<=levels.keys(),
                    'Incomplete index levels')
            extra['index_levels'] = dict(sorted(levels.items()))
        elif (old or {}).get('index_levels'):
            extra['index_levels'] = old['index_levels']
    if old and min(merged) < min(h):
        extra['prior_history_through'] = stats23._shift(min(h), -step)
    reviewed = entry.get('reviewed')
    src = dict(file=entry['file'], url=entry['url'], sha256=entry['sha256'],
               mode='reviewed economic tables' if reviewed else 'official economic release',
               retrieved=reviewed or entry['retrieved'], published=pub,
               publication_basis='Dated official release' if pub else None)
    if reviewed:
        src['extract_file'] = BASE.name
    return dict(status='primary_metric_reproduced', source_file=src['file'], sources=[src],
                source_agency='Reserve Bank of New Zealand (Stats NZ)' if key == INV else 'Stats NZ',
                source_sha256=src['sha256'], publication_date=pub, series_ids=[series],
                subject=title, unit=unit, frequency_months=step, history=merged, value=h[p], period=p,
                methodology_note=method, **extra)


def rental_edition(inputs, start):
    """Dates belong to the shared release, not to each series' revision history."""
    a, b = inputs['stock'], inputs['flow']
    require((a['file'], a['sha256'], a['url']) == (b['file'], b['sha256'], b['url']),
            'Different rental files')
    p = max(a['history'])
    require(p == max(b['history']), 'Different latest rental months')
    require(a['publication_date'] == b['publication_date'], 'Conflicting rental publication dates')
    if a['publication_date']:
        return
    # A CSV may be available before its release page can be read. Never copy
    # a date from a different observation or from just one of the two series.
    prior = start[STOCK], start[FLOW]
    pub = prior[0].get('publication_date')
    if not pub or any(v['period'] != p or v.get('publication_date') != pub for v in prior):
        return
    # The reviewed release table and the downloadable levels can differ by
    # 0.1 point due to rounding. Check both published headline measures, as
    # stats23._edition does. Older months may have been revised independently.
    for v, old in zip((a, b), prior):
        if old['sources'][0]['mode'] == 'reviewed economic tables':
            slug = urlsplit(old['sources'][0]['url']).path.rstrip('/').split('/')[-1]
            if Path(urlsplit(v['url']).path).name.lower() != slug + '.csv':
                return
            require(abs(v['history'][p] - old['history'][p]) <= 0.100001 and
                    abs(v['monthly'][p] - old['monthly_change'][p]) <= 0.100001,
                    'Rental CSV disagrees with reviewed release')
        elif old['source_sha256'] != v['sha256']:
            return
    a['publication_date'] = b['publication_date'] = pub


def add(root, release, edits, report, day):
    import run82
    initial = baseline()
    meta = root / 'economic-inputs.json'
    live = json.loads(meta.read_bytes()) if meta.exists() else {}
    old = release['metrics']
    ok = set(report['verified'])
    for group, keys in GROUPS.items():
        start = {key: old.get(key) or record(key, initial[name], day) for name,key in keys.items()}
        try:
            inputs = live.get(group, {})
            require(inputs.keys() == keys.keys(), 'Source unavailable')
            if group == 'rent':
                report['rental_edition'] = {}
                for name, key in keys.items():
                    v, prior = inputs[name], start[key]
                    revised = [p for p, x in prior['history'].items() if p in v['history'] and
                               (x != v['history'][p] or prior['monthly_change'][p] != v['monthly'].get(p))]
                    report['rental_edition'][name] = dict(first=min(v['history']), latest=max(v['history']),
                                                         source_date=v['publication_date'], revised_months=revised)
                rental_edition(inputs, start)
            rows = {}
            for name,key in keys.items():
                v = inputs[name]
                info = report['files'][v['file']]
                require(info['status']=='candidate' and v['sha256']==info['sha256'] and v['url']==info['url']
                        and sha256((root/v['file']).read_bytes()).hexdigest()==v['sha256'], 'Unverified input')
                v['retrieved'] = info['retrieved']
                prior = start[key]
                if (group != 'rent' and not v['publication_date'] and prior['period']==max(v['history'])
                        and all(prior['history'][p] == v['history'][p] for p in prior['history'].keys() & v['history'].keys())
                        and all(prior.get('monthly_change',{}).get(p) == v['monthly'][p]
                                for p in prior.get('monthly_change',{}).keys() & v.get('monthly',{}).keys())):
                    v['publication_date'] = prior.get('publication_date')
                rows[key] = record(key, v, day, prior)
            # record() checks every month of each series, including all prior
            # coverage. Preserve any extra early observations in either index.
            require(not run82.release.validate(rows), 'Invalid economic series')
        except Exception as exc:
            for name,key in keys.items():
                if key not in old:
                    edits[key] = start[key]
                    report['last_success'][key] = initial[name]['reviewed']
                report['retention_details'][key] = 'Economic release not verified'
            report.setdefault('adapter_failures',{})[group] = str(exc)[:140]
            print('::warning::Economic release retained', group, type(exc).__name__, flush=True)
            continue
        for key in rows:
            ok.add(key)
            report['retention_details'].pop(key, None)
        if any(k not in old or run82.semantic(v) != run82.semantic(old[k])
               or v['publication_date'] != old[k].get('publication_date')
               or old[k]['sources'][0].get('mode')=='reviewed economic tables' for k,v in rows.items()):
            edits.update(rows)
    report.update(verified=sorted(ok), updated=sorted(set(edits)&ok),
                  retained=sorted((set(old)|set(edits))-ok))


def validate_site(read, feed, qa):
    for key in SPECS:
        item = read(key+'/data.json')
        row = feed['tickers'][key]
        require(item['value'] == item['history'][item['period']] == row['value']
                and item['unit'] == row['unit'] == SPECS[key][2]
                and item['period'] == row['as_of'][:7]
                and item['publication_date'] == row['publication_date']
                and qa['datasets'][key]['acquisition'] in ('checked','retained'), 'Economic feed mismatch ' + key)
        if key in (STOCK,FLOW):
            require(item['monthly_change'].keys()==item['history'].keys(), 'Incomplete rental history')
