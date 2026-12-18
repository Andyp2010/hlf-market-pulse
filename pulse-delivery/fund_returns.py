"""Fail-closed quarterly KiwiSaver returns. Run from the Pulse repository root."""
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO
from hashlib import sha256
import re, unicodedata
import pypdf

def extract_qfu(pdf,scheme,fund):
    def require(b,reason):
        if not b: raise ValueError(reason)
    reader=pypdf.PdfReader(BytesIO(pdf))
    source=' '.join(page.extract_text() for page in reader.pages[:2])
    s=' '.join(unicodedata.normalize('NFKC',source).split()).replace('−','-')
    require(re.search(r'\b'+re.escape(scheme+' '+fund)+r'\b',s,re.I), 'scheme/fund mismatch')
    def date_after(phrase):
        dates={datetime.strptime(t,'%d %B %Y').date() for t in re.findall(phrase+r' (\d{1,2} [A-Za-z]+ 20\d\d)',s,re.I)}
        require(len(dates)==1, 'ambiguous dates')
        return dates.pop()
    q=date_after('quarter end(?:ed|ing)')
    published=date_after('first made publicly available on:?')
    require(q.strftime('%m-%d') in {'03-31','06-30','09-30','12-31'} and published>=q,'invalid dates')
    header=r'average over\s*(?:the )?past (?:five|5) years\s+past year\s+annual return\s+'
    net=r'\(after deductions for (?:fund )?charges and tax\)'
    pair=r'(-?\d{1,3}\.\d\d)%\s+(-?\d{1,3}\.\d\d)%'
    hits=[t for pat in [net+r'\s+'+pair,pair+r'\s+'+net] for t in re.findall(header+pat,s,re.I)]
    require(len(hits)==1,'missing, ambiguous or image-only return table')
    five,one=map(Decimal,hits[0])
    require(all(-100<=v<=100 for v in (five,one)), 'outside review range')
    return dict(scheme=scheme,fund=fund,period=q.isoformat(),publication_date=published.isoformat(),
                five_year_pa_after_charges_tax_pct=float(five),year_after_charges_tax_pct=float(one),sha256=sha256(pdf).hexdigest())

import json, os, sys, tempfile, urllib.parse, urllib.request, calendar, time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from zoneinfo import ZoneInfo

TODAY=datetime.now(ZoneInfo("Pacific/Auckland")).date()
INDEX={"Simplicity":"https://simplicity.kiwi/kiwisaver/documents",
       "NZ Funds":"https://www.nzfunds.co.nz/investments/kiwisaver/documents/"}
HOST="api.business.govt.nz"
ROOT="https://"+HOST+"/gateway/companies-office/disclose-register/disclose/v1"

class Direct(urllib.request.HTTPRedirectHandler):
    def redirect_request(self,*args):
        raise ValueError("unexpected redirect")
def fetch(url,headers=None):
    if urllib.parse.urlparse(url).hostname not in {HOST,'www.nzfunds.co.nz','simplicity.kiwi'} or not url.startswith("https://"):
        raise ValueError("unapproved URL")
    req=urllib.request.Request(url,headers={'User-Agent':'HLF research contact homeloanfactory.co.nz',**(headers or {})})
    with urllib.request.build_opener(Direct()).open(req,timeout=30) as response:
        b=response.read(15_000_001)
        if len(b)>15_000_000: raise ValueError('file too large')
        return b

def documents(provider):
    data=fetch(INDEX[provider]).decode()
    if provider=="Simplicity":
        for raw in re.findall(r'\{"title":"[^"]+","link":"[^"]+","tags":\["Fund Updates"\],"date_created":"[^"]+","timestamp":\d+\}',data):
            obj=json.loads(raw)
            match=re.fullmatch(r'Simplicity ([\w ]+? Fund) update (\d{1,2} \w+ 20\d\d)(?: v\d+)?',obj['title'],re.I)
            if match and obj['link'].startswith('https://simplicity.kiwi/assets/'):
                yield datetime.strptime(match[2],'%d %B %Y').date(),match[1],obj['link']
    else:
        for url,mo,y,name in re.findall(r'(https://www.nzfunds.co.nz/assets/docs/kiwisaver/fund-updates/20\d\d/\w+/quarterly-([a-z]{3})(20\d\d)-kiwisaver-([a-z-]+)\.pdf(?:\?k=\w+)?)',data):
            month=datetime.strptime(mo,'%b').month
            yield date(int(y),month,calendar.monthrange(int(y),month)[1]),name.replace('-',' ').title(),url

def pdf_row(item):
    provider,period,fund,url=item
    row=extract_qfu(fetch(url),provider+' KiwiSaver Scheme',fund)
    if row['period']!=period.isoformat() or date.fromisoformat(row['publication_date'])>TODAY:
        raise ValueError("period mismatch or future update")
    return dict(row,provider=provider,id=re.sub('[^a-z0-9]+','-',(provider+' '+fund).lower()),source=url)

def public_updates(quarters=2):
    issues=[];rows=[];work=[]
    for provider in INDEX:
        try:
            docs=set(documents(provider))
            if not docs: raise ValueError("no documents")
            selected=sorted({x[0] for x in docs},reverse=True)[:quarters]
            for dt,fund,url in sorted(docs):
                if dt in selected: work.append((provider,dt,fund,url))
        except Exception as ex: issues.append(provider+' index: '+str(ex)[:90])
    with ThreadPoolExecutor(3) as pool:
        jobs=[(item,pool.submit(pdf_row,item)) for item in work]
        for (provider,dt,fund,_),job in jobs:
            try:rows.append(job.result())
            except Exception as ex:issues.append(f'{provider} {fund} {dt}: {str(ex)[:80]}')
    return rows,issues

def pages(request,path,params,keys):
    items=[]
    for page in range(1,101):
        obj=request(path+'?'+urllib.parse.urlencode({**params,"page-size":200,"page":page}))
        part=next((obj[k] for k in keys if isinstance(obj.get(k),list)),None)
        total=int(obj['totalResults'])
        if part is None or len(items)+len(part)>total: raise ValueError('unexpected register page')
        items.extend(part)
        if len(items)==total:return items
        if not part:break
    raise ValueError('incomplete register response')

def register_request(path):
    time.sleep(.4)
    return json.loads(fetch(ROOT+path,{'Ocp-Apim-Subscription-Key':os.environ['DISCLOSE_KEY'],
        'x-organisation':os.environ['DISCLOSE_ORGANISATION'],'Accept':'application/json'}))

def pct(value):
    if value is None:return None
    if type(value) not in (float,int) or not -100<=value<=100: raise ValueError('return outside review range')
    return value

def quarter(value):
    dt=date.fromisoformat(value)
    if dt>TODAY or dt.strftime('%m-%d') not in ('03-31','06-30','09-30','12-31'):raise ValueError('reporting quarter')
    return value

def register_updates(request=register_request):
    # Review only until the production schema and units have been reconciled to filings.
    offers=pages(request,'/offers',{'managed-fund-subtype':'kiwisaver'},['searchResults'])
    if not offers: raise ValueError('empty offer list')
    seen=set();rows=[];holds=[]
    for offer in offers:
        number=offer['offerNumber']
        if not re.fullmatch('OFR[0-9]+',number) or number in seen:raise ValueError('offer number')
        seen.add(number)
        listed=pages(request,'/offer/'+number+'/funds',{},['funds','searchResults','results'])
        for entry in listed:
            key=entry['fundNumber']
            if not re.fullmatch('FND[0-9]+',key) or key in seen:raise ValueError('fund number')
            seen.add(key)
            f=request('/offer/'+number+'/fund/'+key)
            if f['fundNumber']!=key:raise ValueError('fund identity')
            try:
                source=f['frontEndURL']
                if not re.fullmatch('https://[a-z0-9.-]+[.]companiesoffice[.]govt[.]nz/[^ ]+',source):raise ValueError('source')
                one,five=pct(f.get('pastYearReturnNet')),pct(f.get('averageFiveYearReturnNet'))
                if one is None:raise ValueError('missing one year')
                rows.append(dict(id=key,offer=number,provider=offer['participantName'],scheme=offer['offerName'],
                    fund=f['fundName'],status=f['fundStatus'],source=source,publication_date=None,updated=f['fundLastUpdated'],
                    period=quarter(f['fundReportingDate']),year_after_charges_tax_pct=one,
                    five_year_pa_after_charges_tax_pct=five,sha256=sha256(json.dumps(f,sort_keys=True).encode()).hexdigest()))
            except (KeyError,TypeError,ValueError):holds.append(key+' requires review')
    return rows,holds

def merge(previous,rows,issues):
    unique={};changes=list(previous.get('revisions',[]))
    for row in rows:
        ident=row['id'],quarter(row['period'])
        if ident in unique:raise ValueError('duplicate fund period')
        dt=date.fromisoformat(row['publication_date'])
        if dt>TODAY or dt<date.fromisoformat(row['period']):raise ValueError('publication date')
        if pct(row['year_after_charges_tax_pct']) is None:raise ValueError('missing return')
        pct(row['five_year_pa_after_charges_tax_pct'])
        unique[ident]=row
    if not unique: raise ValueError("no verified results")
    for old in previous.get('observations',[]):
        ident=old['id'],old['period']
        if ident not in unique: unique[ident]=old
        elif unique[ident]['sha256']!=old['sha256']:
            if unique[ident]['publication_date']<old['publication_date']:raise ValueError("earlier release")
            changes.append(dict(former=old,replaced_by=unique[ident]['sha256'],detected=TODAY.isoformat()))
    observations=[unique[k] for k in sorted(unique)]
    return dict(ticker='kiwisaver-fund-returns',coverage='partial',method='Statutory fund updates after charges and tax. Five-year figures are annualised. Past performance cannot predict future returns.',
                observations=observations,revisions=changes,held=len(issues))

def write(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.NamedTemporaryFile('w',dir=path.parent,delete=False) as tmp:
        json.dump(data,tmp,allow_nan=False,ensure_ascii=False,indent=2,sort_keys=True)
        tmp.write('\n')
    os.replace(tmp.name,path)

if __name__=='__main__':
    if '--register-review' in sys.argv:
        rows,issues=register_updates()
        write(Path('disclose-review.json'),dict(rows=rows,holds=issues))
        sys.exit()
    path=Path('pulse-delivery/state/kiwisaver-fund-returns.json')
    seed=Path('pulse-delivery/review/kiwisaver-fund-returns.json')
    old=json.loads((path if path.exists() else seed).read_text())
    rows,issues=public_updates()
    for issue in issues: print('::warning::Fund filing held: '+issue)
    fresh=merge(old,rows,issues)
    matched={(r['id'],r['period']) for r in rows}
    prior={r['id']:r['period'] for r in old['observations']}
    if any(not any(k==fund and q>=period for k,q in matched) for fund,period in prior.items()):
        raise ValueError("previous coverage missing. Review before updating")
    write(path,fresh)
    write(Path('_site/kiwisaver-fund-returns/data.json'),fresh)
    print(len(fresh['observations']),'filings. Coverage is partial.')
