"""Official, aggregate benchmarks. Add before the release is signed, never patch numbers in the browser."""
import csv, hashlib, io, json, re, zipfile
from html import escape
from pathlib import Path
import openpyxl

HERE=Path(__file__).resolve().parent
AGE='individual-net-worth-by-age'
TYPE='household-net-worth-by-composition'
BANDS='household-wealth-distribution'
Q='household-wealth-by-quintile'
PAY='wage-income-percentile-bands'
SPEND='weekly-household-spending-by-composition'
FOOD='weekly-household-spending-by-category'
W='net-worth-by-age-and-tenure'
I='wage-income-median-band'
SPECS={
 AGE:('wealth','Individual net worth by age','In the year to {d}, the median net worth of people aged 35 to 44 was {v}.',
 'Table 7.01 shows median individual assets less liabilities in each age group. The headline follows ages 35 to 44. Values in thousands are converted to dollars.',
 'Compare an individual with others of a similar age. Different age groups represent different people, so this is not a prediction of how your wealth will grow.'),
 TYPE:('wealth','Household net worth by family type','In the year to {d}, couples living without other household members had a median net worth of {v}.',
 'Table 5.01 groups households by who lives together. The headline follows couple-only households. Medians are converted from thousands of dollars.',
 'A household includes everyone who lives together. Compare similar households and check the sampling errors, particularly for single parents.'),
 BANDS:('wealth','Household wealth distribution','In the year to {d}, {v} of New Zealand households had net worth above $1.5 million.',
 'Table 1.05 reports the share of households in each net worth band, including negative balances. Rounded shares may not add to exactly 100%.',
 'These ranges give a broad position in the national distribution. People within the same range cannot be ranked precisely.'),
 Q:('wealth','Household wealth by quintile','In the year to {d}, the median net worth of the wealthiest fifth of households was {v}.',
 'Table 2.01 puts households in five equal groups by net worth, including households with zero net worth. The headline is the median within the top group.',
 'The amount needed to enter the top fifth differs from the median within it. Household membership changes between surveys. Values are in dollars of the survey year.'),
 PAY:('income','Wage and salary income percentiles','For the year to {d}, the band containing the 75th percentile of wage and salary income ended at {v}.',
 'Add Inland Revenue earner counts from the lowest income band up. Report the upper edge of the first band reaching each percentile. The headline uses the 75th percentile.',
 'These are annual gross wages and salaries, including part-year earners. The exact position within each income band is unknown.'),
 SPEND:('costs','Weekly spending by household type','In the year to {d}, New Zealand households spent an average of {v} a week.',
 'Stats NZ Household Economic Survey mean weekly expenditure in current dollars. The national series includes all households. Selected household types are from the 2023 release.',
 'The average is a comparison point, not a budget target. Costs and household needs vary. Housing expenses include mortgage interest but exclude principal repayments.'),
 FOOD:('costs','Weekly spending by category','In the year to {d}, New Zealand households spent an average of {v} a week on food.',
 'Stats NZ Household Economic Survey average weekly expenditure by group. The headline is food spending across all households. Sales and refunds reduce total spending.',
 'These are national averages for all household types. Changes can reflect prices and how much people bought. They are not an inflation index.')
}

def check(ok,msg):
    if not ok: raise ValueError(msg)

def install(lib):
    # Guard upstream contracts. The distributed engine archive stays byte-for-byte unchanged.
    def patch(name,changes):
        p=lib/name
        text=p.read_text()
        for old,new in changes:
            check(text.count(old)==1,'Unexpected runtime contract '+name+' '+old)
            text=text.replace(old,new)
        p.write_text(text)
    patch('run82.py',[
        ('import activity, pipeline, release,','import family22\nimport activity, pipeline, release,'),
        ("prior['metrics'][k].get('sources')","prior['metrics'].get(k,{}).get('sources')"),
        ("guard(k in r['metrics'],'Unexpected new key')","guard(k in r['metrics'] or k in family22.SPECS,'Unexpected new key')"),
        ('if k in pipeline.DEPS:continue','if k in pipeline.DEPS or k in family22.SPECS:continue'),
        ("if not report['verified'] and seq and not source:","if not set(report['verified'])-set(family22.SPECS) and seq and not source:"),
        ('    return edits,latest','    family22.add(root,r,edits,report,DAY,new)\n    return edits,latest')])
    patch('status84.py',[('len(data)!=170 or passed+total!=170',f'len(data)!={170+len(SPECS)} or passed+total!={170+len(SPECS)}')])
    files=[lib/(n+'.json') for n in ('editorial','interpretations','topics')]
    guide,notes,topics=[json.loads(p.read_bytes()) for p in files]
    for k,(topic,title,sentence,method,note) in SPECS.items():
        check(k not in guide,'Ticker collision '+k)
        guide[k]=dict(title=title,sentence=sentence,method=method)
        notes[k]=note
        topics[topic]['tickers'].append(k)
    for f,d in zip(files,(guide,notes,topics)): f.write_text(json.dumps(d,ensure_ascii=False))

def record(k,parent,table,h,groups,unit='NZD',months=36):
    check(set(groups)<=set(h) and max(groups)==max(h),'Breakdown period mismatch '+k)
    period=max(h)
    src=parent['sources']
    return dict(status='primary_metric_reproduced',source_file=parent['source_file'],sources=src,
      source_agency=parent['source_agency'],source_sha256=parent['source_sha256'],
      publication_date=parent.get('publication_date'),series_ids=[table],subject=SPECS[k][1],
      history=h,period=period,value=h[period],unit=unit,frequency_months=months,
      methodology_note=SPECS[k][3],comparisons=groups,**{n:parent[n] for n in ('source_member','source_member_sha256') if n in parent})

def wealth(root,parent):
    import household_metrics as hm
    src=parent['sources'][0]
    file=hm.FILES['wealth']
    with zipfile.ZipFile(root/hm.ZIP) as z: raw=z.read(file)
    check(hashlib.sha256(raw).hexdigest()==src['sha256'] and src['url'].startswith('https://www.stats.govt.nz/'),'Unmatched wealth evidence')
    book=openpyxl.load_workbook(io.BytesIO(raw),read_only=True,data_only=True)
    a,t,b,q=[list(book['Table'+n].values) for n in ('7.01','5.01','1.05','2.01')]
    book.close()
    def periods(rows):
        return {m.group(1)+'-06':i for i,r in enumerate(rows) if (m:=re.fullmatch(r'Year ended June (20\d\d)(?:\(R\))?',str(r[0])))}
    A,T,B,QI=map(periods,(a,t,b,q))
    check(A.keys()==T.keys()==B.keys()==QI.keys()==parent['history'].keys(),'Survey dates')
    check(a[6][2].startswith('($000s)') and t[5][2]=='Median' and t[6][2].startswith('($000s)') and b[4][6]=='Proportion of households','Survey units')
    age={};types={};shares={};fifths={}
    for p,i in sorted(A.items()):
        ages=[]
        for start in (i,i+18):
            r=a[start+18]
            check(r[0]=='Total individual net worth','Age row')
            for j in (2,6,10,14):
                label=a[start+1][j]
                if label!='Total': ages.append([int(label[:2]),r[j]*1000,r[j+1]])
        check([x[0] for x in ages]==list(range(15,76,10)),'Age groups')
        age[p]=ages
        rows=[]
        for off,prefix in [(15,'One-person'),(12,'One parent with dependent'),(8,'Couple only'),(9,'Couple with one dependent'),(10,'Couple with two or more dependent')]:
            r=t[T[p]+off]
            check(r[1].startswith(prefix),'Survey type')
            rows.append([r[1],r[2]*1000,r[3]])
        types[p]=rows
        check(all(isinstance(r[2],(float,int)) and r[2]>=0 and isinstance(r[1],(int,float)) for r in rows+ages),'Survey uncertainty')
        bands=[[r[1],r[6]] for r in b[B[p]+1:B[p]+19]]
        check(len(bands)==18 and bands[-1][0]=='More than $1,500,000' and bands[1][0]=='-$100,000 to $0' and abs(sum(v for _,v in bands)-100)<.5 and min(v for _,v in bands)>=0,'Wealth distribution')
        if shares:check([x[0] for x in bands]==[x[0] for x in next(iter(shares.values()))],'Band boundaries changed')
        shares[p]=bands
        head=q[QI[p]+1];r=q[QI[p]+19]
        check(r[0]=='Total household net worth' and r[12]*1000==parent['history'][p],'Quintile baseline')
        groups=[]
        for n,j in enumerate(range(2,11,2),1):
            check(head[j].startswith('Quintile '+str(n)+' ('),'Quintile column')
            floor=int(re.search(r'\$([\d,]+)',head[j])[1].replace(',','')) if n>1 else None
            groups.append([head[j],r[j]*1000,floor])
        check(all(x[1]<y[2]<=y[1] for x,y in zip(groups,groups[1:])),'Quintile ordering')
        fifths[p]=groups
    return {k:record(k,parent,'Table '+tab,{p:rows[pos][1] for p,rows in group.items()},group,unit)
        for k,tab,group,pos,unit in [(AGE,'7.01',age,2,'NZD'),(TYPE,'5.01',types,2,'NZD'),(BANDS,'1.05',shares,-1,'percent'),(Q,'2.01',fifths,-1,'NZD')]}

def wages(parent):
    check(parent['source_agency']=='Inland Revenue','Wage source')
    h={};g={}
    for p,bands in sorted(parent['distribution_history'].items()):
        check(p.endswith('-03') and len(bands)>100 and bands[-1][1] is None and bands[0][0] in (0,1),'Wage bands')
        n=0;totals=[]
        for j,(low,high,count) in enumerate(bands):
            check(isinstance(count,int) and count>=0 and (not j or low in (bands[j-1][1],bands[j-1][1]+1)),'Wage continuity')
            n+=count
            if j<len(bands)-1:
                check(high>low,'Wage interval')
                totals.append([high,n])
        check(1000000<n<5000000,'Wage count')
        cutoffs=[]
        for rank in (10,25,50,75,90,95):
            edge=next(cap for cap,number in totals if 100*number>=rank*n)
            ref=parent['percentile_history'][p][str(rank)]
            check(edge==ref['upper'],'Percentile reconciliation')
            cutoffs.append([rank,ref['lower'],edge])
        check(parent['history'][p]==cutoffs[2][2],'Wage median')
        h[p]=cutoffs[3][2]
        g[p]=dict(count=n,cutoffs=cutoffs,upper=[[limit,round(100*(1-count/n),3)] for limit,count in totals])
    check(h.keys()==parent['history'].keys(),'Wage coverage')
    return {PAY:record(PAY,parent,'Wage and salary earner counts by income band',h,g,months=12)}

def spending():
    # Published survey tables. Never re-date observations to the day this runs.
    path=HERE/'comparison-release.json'
    raw=path.read_bytes();sha=hashlib.sha256(raw).hexdigest()
    check(sha=='860eb011dbeb2f07103f17ba4fe4db3a03b94a1469fa14ecdc64b1b3d4e649f1','Unreviewed expenditure extract')
    d=json.loads(raw)
    src=dict(file=path.name,mode='reviewed Stats NZ table extract',sha256=sha,url=d['source'],retrieved=d['reviewed'])
    parent=dict(source_file=path.name,source_agency='Stats NZ',source_sha256=sha,sources=[src])
    check(len(d['types'])==6 and all(0<v<10000 for v in d['types'].values()),'Spending types')
    for p,group in d['categories'].items():
        check(len(group)==13 and abs(sum(group.values())-d['history'][p])<1,'Spending group totals')
    return {SPEND:record(SPEND,parent,'Household type and national series',d['history'],{d['period']:d['types']}),
            FOOD:record(FOOD,parent,'Expenditure group',{p:g['Food'] for p,g in d['categories'].items()},d['categories'])}

def add(root,r,edits,report,day,candidate=None):
    import run82 as engine
    old=r['metrics'];ok=set(report['verified']);new={**old,**edits,**(candidate or {})}
    # Isolate source families. A retained parent cannot create a fresh comparison.
    for parent,keys,build in [(W,{AGE,TYPE,BANDS,Q},lambda:wealth(root,new[W])),
                               (I,{PAY},lambda:wages(new[I])),(None,{SPEND,FOOD},spending)]:
        try:
            check(not parent or parent in ok,'Parent source held')
            rows=build()
            check(keys==set(rows) and not engine.release.validate(rows),'Invalid comparison group')
            for k,v in rows.items():
                check(v['period']<=day[:7],'Future observation')
                if k in old:
                    before=old[k]
                    check(before['unit']==v['unit'] and before['series_ids']==v['series_ids'] and
                          before['history'].keys()<=v['history'].keys() and
                          before['comparisons'].keys()<=v['comparisons'].keys(),'Lost comparison history')
                    periods=[before['period']]+sorted(p for p in v['history'] if p>before['period'])
                    check(all(engine.period(y)-engine.period(x)==v['frequency_months'] for x,y in zip(periods,periods[1:])),'Missing survey period')
        except Exception as exc:
            if not keys<=old.keys(): raise
            for k in keys:
                report['retention_details'][k]='Source or breakdown check failed. Kept the last verified comparison.'
            print('::warning::Retained',sorted(keys),type(exc).__name__)
            continue
        for k,v in rows.items():
            if not parent:
                src=v['sources'][0]
                report['files'][src['file']]=dict(src,status='candidate')
            ok.add(k)
            report['retention_details'].pop(k,None)
            if k not in old or engine.semantic(v)!=engine.semantic(old[k]) or parent in edits: edits[k]=v
    report.update(verified=sorted(ok),updated=sorted(edits),retained=sorted((set(old)|set(SPECS))-ok))
    # The signed releases store a reviewed offline survey extract. Do not count
    # that as a fresh HTTP download in the acquisition register.
    report["reviewed_extracts"]={k:{"reviewed":v['sources'][0]['retrieved'],"period":v['period']} for k in (SPEND,FOOD) if (v:=edits.get(k,old.get(k)))}
    report['files'].pop('comparison-release.json',None)
    import hud_metrics
    path=root/hud_metrics.FILE
    if path.is_file():
        try:
            b=openpyxl.load_workbook(path,read_only=True,data_only=True)
            for sheet in b:
                if 'sale' in sheet.title.lower() or 'quart' in sheet.title.lower() or 'compos' in sheet.title.lower():
                    sheet.reset_dimensions()
                    fields=[str(s)[:60] for s in next(sheet.values)[:28] if s]
                    print('Sales coverage check',sheet.title,fields)
                    report.setdefault('sales_schema',{})[sheet.title]=fields
            b.close()
        except Exception: print('Sales coverage could not be checked')
