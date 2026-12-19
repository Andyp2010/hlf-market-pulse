"""Publish aggregate comparisons separately from the core release.
The observation file is a dated Stats NZ / IRD release extract, never client data.
Do not roll to a new survey without checking the units and populations.
"""
from datetime import datetime, timezone
import io, json, re
from pathlib import Path
from urllib.request import Request, urlopen
from urllib.parse import urljoin, urlsplit
from html import unescape
import openpyxl


def download(url):
    if urlsplit(url).hostname not in ('www.stats.govt.nz', 'www.ird.govt.nz'):
        raise ValueError('Unexpected publisher')
    with urlopen(Request(url, headers={'User-Agent':'HLF Pulse public data/1.0'}), timeout=15) as f:
        return f.read(25000000)


def books(page, term, fallback):
    urls = []
    try:
        html = download(page).decode('utf8', 'ignore')
        for href in re.findall(r"""href=["']([^"']+\.xlsx[^"']*)""", html, re.I):
            if term in href.lower():
                urls.append(urljoin(page, unescape(href)))
    except Exception:
        pass
    for path in dict.fromkeys(urls[:2]+[fallback]):
        try:
            return openpyxl.load_workbook(io.BytesIO(download(path)), read_only=True, data_only=True)
        except Exception as exc:
            print('Comparison workbook unavailable', term, type(exc).__name__)
    raise ValueError('Workbook unavailable')


def wages(item):
    book = books(item['url'].rsplit('/',1)[0]+'/wage-and-salary-statistics-datasets','wage-and-salary',
        'https://www.ird.govt.nz/-/media/project/ir/home/documents/about-us/tax-statistics---current/revenue-and-refunds/wage-and-salary/wage-and-salary-statistics/wage-and-salary-distributions-for-individuals.xlsx')
    sheet = book.worksheets[2]
    rows = list(sheet.values)
    print('IRD public table', sheet.title, len(rows), [str([v for v in row if v is not None][:5])[:100] for row in rows[:11]])
    # Accept only the number of people by non-overlapping annual pay bracket.
    for i, row in enumerate(rows):
        for col, val in enumerate(row):
            if str(val)!='2026':
                continue
            bands = []
            for r in rows[i+1:]:
                numbers = re.findall(r'\d+', str(r[0]).replace(',',''))
                if not numbers or not isinstance(r[col], (float,int)):
                    if bands: break
                    continue
                lo = int(numbers[0])
                n = r[col]
                if n < 0 or (bands and lo <= bands[-1][0]):break
                bands.append([lo,n])
            total = sum(n for _,n in bands)
            if len(bands)>15 and bands[0][0]<=1 and abs(total-2840300)<15000:
                result = [[lo,round(100*sum(n for _,n in bands[k:])/total,2)] for k,(lo,_) in enumerate(bands)]
                if all(any(abs(t-lo)<=1 and abs(p-z)<.25 for lo,z in result) for t,p in item['upper']):
                    item['upper']=result
                    return
    raise ValueError('Count and tail checks failed')


def ages(item):
    book = books(item['url'],'net-worth','https://www.stats.govt.nz/assets/Uploads/Household-net-worth-statistics/Household-net-worth-statistics-Year-ended-June-2024/Download-data/household-net-worth-statistics-year-ended-june-2024.xlsx')
    print('Stats NZ tables',book.sheetnames[:55])
    for sheet in book:
        if '7.01' not in sheet.title: continue
        rows = list(sheet.values)
        print('Age table', [str([v for v in r if v is not None][:12])[:145] for r in rows[:15]])
        head = str(rows[:10]).lower()
        if not all(k in head for k in ['individual','median','age','net worth','2024']):continue
        for j in range(len(rows[0])):
            if not any(str(row[j])=='2024' for row in rows[:10]): continue
            med = {}
            for row in rows:
                match = re.search(r'\b(15|25|35|45|55|65|75)\s*([–-]|to|and over|\+)', str(row[0]))
                if match and isinstance(row[j],(int,float)):
                    med[int(match[1])] = row[j]
            if len(med)==7 and 0<med[15]<med[65] and 100000<med[65]<2000000:
                item['medians'] = sorted(med.items())
                return
    raise ValueError('Age / unit checks failed')


def publish(out):
    source = Path(__file__).with_name('comparison-release.json')
    d = json.loads(source.read_bytes())
    q = d['wealth']['quintileMedians']
    if not (len(q)==5 and all(len(a)==4 for a in q) and all(x<y for a,b in zip(q,q[1:]) for x,y in zip(a,b))
            and len(d['spend']['weeklyMeans'])==6 and all(0<x<10000 for x in d['spend']['weeklyMeans'])
            and 100<d['wage']['median']<10000 and q[1][-1]<d['wealth']['median']<q[3][-1]):
        raise ValueError('Release shape or range check failed')
    for key, load in [('ages',ages),('earn',wages)]:
        try:
            load(d[key])
        except Exception as exc:
            print('Comparison supplement held', key, type(exc).__name__)
    d['built'] = datetime.now(timezone.utc).isoformat()
    folder = out/'household-comparisons'
    folder.mkdir(exist_ok=True)
    (folder/'data.json').write_text(json.dumps(d,allow_nan=False),encoding='utf8')
    print('Pulse comparisons',len(d['ages'].get('medians',[])),'ages',len(d['earn']['upper']),'pay bands')

