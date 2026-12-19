"""Government-only KiwiSaver import into pulse-delivery/review. No production write.
Default: IRD directory only. --disclose: include open offers and individual MBIE filings.
Use MBIE's production Disclose base URL from the API definition in DISCLOSE_BASE_URL.
Use secret environment variables DISCLOSE_ORGANISATION and DISCLOSE_SUBSCRIPTION_KEY.
Run python pulse-delivery/kiwisaver_official.py [--disclose] and review before promotion.
"""
from datetime import date, datetime
from html import unescape
import json, os, re, sys
from pathlib import Path
from urllib.request import Request, build_opener, HTTPRedirectHandler
from urllib.parse import urlencode, urlsplit
from zoneinfo import ZoneInfo

IRD='https://www.ird.govt.nz/kiwisaver/kiwisaver-for-individuals/joining-kiwisaver/kiwisaver-providers'
MBIE='https://disclose-register.companiesoffice.govt.nz/'
OUT=Path(__file__).with_name('review')/'kiwisaver-official.json'
TODAY=datetime.now(ZoneInfo('Pacific/Auckland')).date()
def require(ok,msg):
    if not ok:
        raise ValueError(msg)
class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self,*args):
        return None
def download(url,headers):
    with build_opener(NoRedirect()).open(Request(url,headers=headers),timeout=40) as res:
        raw=res.read(8000001)
        require(len(raw)<8000001,'Response exceeds review limit')
        return raw.decode('utf-8-sig')
def directory(src):
    section=src.split('<h2>Providers</h2>')[1].split('</div>')[0]
    rows=[]
    for title,part in re.findall(r'<h3>([^<]+)</h3>(.*?)(?=<h3>|$)',section,re.S):
        name=unescape(title).strip().rstrip('*')
        domains=re.findall(r'href="https?://(?:www\.)?([a-z0-9.-]+)(?:/|")',part)
        require(name and domains,'Incomplete provider')
        rows.append(dict(name=name,key=domains[0],domains=domains))
    require(len(rows)>=29 and len({r['key'] for r in rows})==len(rows),'Incomplete or duplicate IRD directory')
    stamp=re.search(r'ir-latest-date-value">([^<]+)',src).group(1)
    updated=datetime.strptime(stamp,'%d %b %Y').date()
    require(updated<=TODAY,'Future date')
    return {'version':1,'directory':IRD,'updated':str(updated),'checked':str(TODAY),
            'providers':rows,'register':MBIE,'coverage':'directory-only','funds':[]}

def api(path,**params):
    base=os.environ['DISCLOSE_BASE_URL'].rstrip('/')
    u=urlsplit(base)
    require(u.scheme=='https' and u.hostname in ('api.business.govt.nz','api.mbie.govt.nz')
            and not (u.username or u.password or u.port or u.query or u.fragment)
            and 'disclose' in u.path and 'sandbox' not in base,'Use the approved production gateway')
    headers={'x-organisation':os.environ['DISCLOSE_ORGANISATION'],
             'Ocp-Apim-Subscription-Key':os.environ['DISCLOSE_SUBSCRIPTION_KEY'],'Accept':'application/json'}
    return json.loads(download(base+path+('?' + urlencode(params) if params else ''),headers))
def pages(path,**params):
    rows=[]
    for page in range(1,101):
        data=api(path,**params,**{'page':page,'page-size':100})
        batch=data.get('searchResults',data.get('items',data.get('funds',data.get('results'))))
        require(isinstance(batch,list),'Check MBIE pagination contract')
        rows.extend(batch)
        if len(rows)==int(data['totalResults']):
            return rows
        require(batch and len(rows)<int(data['totalResults']),'Truncated or duplicate register response')
    raise ValueError('Pagination limit exceeded')
def id_for(name):
    return re.sub('[^a-z0-9]','',re.sub(r'\b(limited|ltd)\b','',name.lower()))
def code(value,prefix):
    require(re.fullmatch(prefix+r'[0-9]+',value),'Invalid register ID')
    return value
def observation(provider,scheme,offer,f):
    period=f.get('fundReportingDate')
    start=f.get('fundStartDate')
    status=f['fundStatus']
    require(status in ('open','closedToNewInvestors','closedToInvestment','registered'),'Review fund status')
    updated=date.fromisoformat(f['fundLastUpdated'][:10])
    require(updated<=TODAY and scheme.strip() and f['fundName'].strip(),'Check dates or names')
    if period:
        end=date.fromisoformat(period)
        require(end<=updated and period[5:] in ('03-31','06-30','09-30','12-31'),'Review quarter')
    def rate(key,years):
        value=f.get(key)
        if value is None or not period or not start:
            return None
        first=date.fromisoformat(start)
        if (end.year-years,end.month,end.day)<(first.year,first.month,first.day) or (TODAY-end).days>190:
            return None
        require(type(value) in (int,float) and -100<=value<=100,'Check percentage')
        return value
    return dict(provider=provider,scheme=scheme,offer=offer,id=code(f['fundNumber'],'FND'),
                name=f['fundName'],status=status,period=period,start=start,updated=str(updated),
                one=rate('pastYearReturnNet',1),five=rate('averageFiveYearReturnNet',5))
def add_returns(d):
    ids={id_for(p['name']):p['key'] for p in d['providers']}
    # No fuzzy matching or inferring from the fund name. Manually review legal names.
    offers=pages('/offers',**{'type':'managedFund','managed-fund-subtype':'kiwisaver','status':'open'})
    seen=set()
    for o in offers:
        number=code(o['offerNumber'],'OFR')
        require(number not in seen and o['status']=='open','Duplicate or closed offer')
        seen.add(number)
        path='/offer/'+number
        detail=api(path)
        require(detail['offerNumber']==number and detail['offerSchemeType']=='managedFund','Wrong offer type')
        scheme_id=code(detail['offerSchemeNumber'],'SCH')
        scheme=api('/scheme/'+scheme_id)
        require(scheme['schemeNumber']==scheme_id and scheme['schemeSubType']=='kiwiSaver','Wrong scheme subtype')
        manager=detail['offerSchemeManager']
        require(id_for(manager) in ids,'Reconcile manager with IRD for '+number+' '+manager)
        funds=pages(path+'/funds')
        require(len(funds)==int(detail['funds']['totalResults']),'Count mismatch')
        for row in funds:
            fid=code(row['fundNumber'],'FND')
            record=api('/fund/'+fid)
            require(record['fundNumber']==fid,'Fund mismatch')
            if record['fundStatus'] in ('disestablished','disestablisted'):
                continue
            d['funds'].append(observation(ids[id_for(manager)],scheme['schemeName'],number,record))
    require(d['funds'] and len({r['id'] for r in d['funds']})==len(d['funds']),'Missing or duplicate funds')
    d['coverage']='open-offers-review'
    return d
def save(d):
    if OUT.exists():
        old=json.loads(OUT.read_text())
        require({p['key'] for p in old['providers']} <= {p['key'] for p in d['providers']} and d['updated']>=old['updated'],'Review directory changes')
        by_id={f['id']:f for f in d['funds']}
        for before in old['funds']:
            after=by_id.get(before['id'])
            require(after and (after['period'] or '')>=(before['period'] or '') and after['provider']==before['provider']
                    and (after['period']!=before['period'] or after==before),'Review removed, revised or older filing')
    OUT.parent.mkdir(exist_ok=True)
    temp=OUT.with_suffix('.tmp')
    temp.write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    temp.replace(OUT)
    print(d['coverage'],len(d['providers']),len(d['funds']),d['updated'])
if __name__=='__main__':
    d=directory(download(IRD,{'User-Agent':'HLF Pulse KiwiSaver research'}))
    save(add_returns(d) if '--disclose' in sys.argv else d)
