"""Aggregate survey extracts. No customer data or changes to the core validators."""
import hashlib, io, json
from datetime import datetime, timezone
from pathlib import Path
from urllib.request import Request, urlopen
import openpyxl

SOURCE = Path(__file__).with_name('comparison-release.json')


def verify(ok):
    if not ok:
        raise ValueError('Unexpected observation or release schema')


def survey(raw, release):
    verify(hashlib.sha256(raw).hexdigest() == release['workbook_sha256'])
    book = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    one, groups, age, bands = [list(book['Table'+k].values) for k in ('1.01','5.01','7.01','1.05')]
    verify(age[7][0] == groups[7][0] == bands[5][0] == 'Year ended '+release['period'])
    verify(age[6][2].startswith('($000s)') and groups[5][2]=='Median' and groups[6][2].startswith('($000s)'))
    values = []
    for header, record in [(8,25),(26,43)]:
        verify(age[record][0]=='Total individual net worth')
        for j in range(2,17,4):
            title = age[header][j]
            if title=='Total':
                continue
            values.append([int(title[:2]),age[record][j]*1000,age[record][j+1]])
    verify([x[0] for x in values]==list(range(15,76,10)))
    match = []
    for j, prefix in [(22,'One-person'),(19,'One parent with dependent'),(15,'Couple only'),
                      (16,'Couple with one dependent'),(17,'Couple with two or more dependent')]:
        verify(groups[j][1].startswith(prefix))
        match.append([groups[j][2]*1000,groups[j][3]])
    verify(one[35][0]=='Total household net worth')
    verify(bands[4][6]=='Proportion of households' and bands[23][1]=='More than $1,500,000')
    shares = [r[6] for r in bands[6:24]]
    verify(abs(sum(shares)-100)<0.5 and min(shares)>0)
    return {'medians':values,'composition':match,'household':one[35][2]*1000,'shares':shares}


def pay(d):
    m=d['period']
    verify(d['source_agency']=='Inland Revenue' and m.endswith('-03') and m in d['history'])
    bands=d['distribution_history'][m]
    verify(len(bands)>100 and bands[-1][1] is None and bands[0][0] in (0,1))
    count=0
    top=[]
    for j,(low,high,n) in enumerate(bands):
        verify(isinstance(n,int) and n>=0)
        if j: verify(low in (bands[j-1][1],bands[j-1][1]+1))
        if j<len(bands)-1: verify(high>low)
        count+=n
        if high is not None: top.append([high,count])
    verify(1500000<count<5000000)
    verify(next(limit for limit,n in top if n>=count/2)==d['history'][m])
    return {'upper':[[k,round(100*(1-n/count),3)] for k,n in top],
            'count':count,'period':'March '+m[:4],'release':d['citation']}


def publish(out):
    d=json.loads(SOURCE.read_bytes())
    q=d['wealth']['quintileMedians']
    verify(len(q)==5 and all(len(a)==4 for a in q) and all(x<y for a,b in zip(q,q[1:]) for x,y in zip(a,b)))
    verify(len(d['spend']['weeklyMeans'])==6 and all(0<x<10000 for x in d['spend']['weeklyMeans']))
    ages=d['ages']
    ages['status']='retained release'
    try:
        source=ages['workbook']
        verify(source.startswith('https://www.stats.govt.nz/assets/'))
        with urlopen(Request(source,headers={'User-Agent':'HLF Pulse/1.0'}),timeout=14) as response:
            refreshed=survey(response.read(15000000),ages)
        ages.update(refreshed)
        ages['status']='source checked'
    except Exception:
        print('Using checked survey extract. Check for a new Stats NZ release before rolling forward.')
    verify(ages['household']==d['wealth']['median'] and len(ages['composition'])==5 and len(ages['medians'])==7)
    verify(abs(sum(ages['shares'])-100)<.5)
    for k,slug in [('earn','wage-income-median-band'),('wage','individual-income-by-source-benchmarks')]:
        try:
            series=json.loads((out/slug/'data.json').read_bytes())
            if k=='earn':
                d[k].update(pay(series))
            else:
                period=series['period']
                median=series['history'][period]
                verify(series['source_agency']=='Stats NZ' and period.endswith('-06') and 100<median<10000)
                d[k].update(median=median,period='June '+period[:4])
            d[k]['pulse']=slug
        except Exception as exc:
            print('::warning::Comparison supplement held', k, type(exc).__name__)
    d['built']=datetime.now(timezone.utc).isoformat()
    folder=out/'household-comparisons'
    folder.mkdir(exist_ok=True)
    (folder/'data.json').write_text(json.dumps(d,allow_nan=False),encoding='utf8')
    print('Comparison release:',len(ages['medians']),'ages,',len(d['earn']['upper']),'pay thresholds')

