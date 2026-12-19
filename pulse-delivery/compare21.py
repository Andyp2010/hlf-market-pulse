"""Publish group tables and generate the app feed only from released Pulse records."""
import json, csv, hashlib, calendar
from html import escape
from family22 import AGE,TYPE,BANDS,Q,PAY,SPEND,FOOD,SPECS,W,check
WEEK='individual-income-by-source-benchmarks'

def label(p):
    return calendar.month_name[int(p[-2:])]+' '+p[:4]

def breakdown(k,d,folder):
    headers={AGE:['Age group','Median NZD','Relative sampling error %'],
      TYPE:['Household','Median NZD','Relative sampling error %'],BANDS:['Net worth','Households %'],
      Q:['Group and range','Median NZD','Lower bound NZD'],PAY:['Percentile','Band from NZD','Band to NZD'],
      SPEND:['Household','Mean NZD per week'],FOOD:['Category','Mean NZD per week']}[k]
    with (folder/'breakdowns.csv').open('w',encoding='utf-8-sig',newline='') as fp:
        out=csv.writer(fp)
        out.writerow(['Period']+headers)
        for p,values in sorted(d['comparisons'].items()):
            if k==AGE: rows=[[(str(lo)+'–'+str(lo+9) if lo<75 else '75+'),v,err] for lo,v,err in values]
            elif k==PAY:rows=values['cutoffs']
            elif k in (SPEND,FOOD):rows=list(values.items())
            else: rows=values
            for row in rows:out.writerow([p]+list(row))
    def fmt(x,j):
        if x is None:return 'Open'
        if not j:return escape(str(x))
        if '%' in headers[j]:return f'{x:g}%'
        return '$'+format(x,',.2f' if k in (FOOD,SPEND) else ',.0f')
    body=''.join('<tr>'+''.join('<td>'+fmt(x,j)+'</td>' for j,x in enumerate(row))+'</tr>' for row in rows)
    note='This reviewed expenditure extract needs a new source review when Stats NZ releases another survey.' if k in (SPEND,FOOD) else ''
    block='<section id="comparisons"><h2>Compare groups · '+label(p)+'</h2><div style="overflow-x:auto"><table><thead><tr>'+''.join('<th scope="col">'+h+'</th>' for h in headers)+'</tr></thead><tbody>'+body+'</tbody></table></div><p><a href="breakdowns.csv">Download group data for all available years (CSV)</a></p><p>'+note+'</p></section>'
    path=folder/'index.html';html=path.read_text()
    marker='<h2 id="history">'
    check(html.count(marker)==1,'Comparison table insertion failed '+k)
    path.write_text(html.replace(marker,block+marker))

def holds(out,qa,status):
    import notices61
    alternatives={'insurance-claims-trends':('j10-archive.csv','Archived non-life claims and premiums (CSV)'),
      'insurer-loss-ratios':('j10-archive.csv','Archived non-life loss ratios (CSV)'),
      'regional-net-worth-benchmarks':('../regional-household-net-worth/','Median household wealth by region'),
      'sales-composition-by-value-quartile':('../nz-median-house-price-quartiles/','Sale prices by quartile')}
    for k in status['source_notes']:
        if k not in alternatives:continue
        note=notices61.NOTES[k][0]
        link,name=alternatives[k]
        if k.startswith('insur'):note+=' The RBNZ J10 archive ends in December 2022. A current figure requires comparable claims and premium data.'
        check((out/k/link).exists(),'Missing alternative for '+k)
        qa['datasets'][k].update(hold_reason=note,related_data=link)
        page=out/k/'index.html';html=page.read_text()
        block='<section><h2>Why there is no current figure</h2><p>'+escape(note)+'</p><p><a href="'+link+'">'+name+'</a></p></section>'
        page.write_text(html.replace('</h1>','</h1>'+block,1))
    (out/'qa-report.json').write_text(json.dumps(qa,ensure_ascii=False,sort_keys=True,separators=(',',':')))

def publish(out):
    def read(n):return json.loads((out/n).read_bytes())
    status=read('release-status.json')
    qa=read('qa-report.json')
    rid=qa['release_id']
    check(rid==status['release_id'],'Mixed comparison editions')
    holds(out,qa,status)
    data={};index={}
    for k in [*SPECS,W,WEEK]:
        path=out/k/'data.json'
        data[k]=d=json.loads(path.read_bytes())
        check(d['status']=='primary_metric_reproduced' and d['period']==max(d['history']) and d['history'][d['period']]==d['value'],'Comparison evidence '+k)
        if k in SPECS:breakdown(k,d,out/k)
        index[k]=dict(period=d['period'],sha256=hashlib.sha256(path.read_bytes()).hexdigest(),acquisition=qa['datasets'][k]['acquisition'],
          checked=status['last_success'].get(k),source=d['sources'][0]['url'],reviewed_extract=k in (SPEND,FOOD))
    def current(k):return data[k]['comparisons'][data[k]['period']]
    def info(k):return dict(pulse=k,url=index[k]['source'],period=label(index[k]['period']))
    check(len({index[k]['period'] for k in (AGE,TYPE,BANDS,Q,W)})==1,'Different wealth vintages')
    q=data[Q]['comparisons'];years=sorted(q);earn=current(PAY)
    labels=['One-person household','One parent with dependent children only','Couple only','Couple with one dependent child','Couple with two dependent children','Couple with three or more dependent children']
    payload=dict(v=1,release_id=rid,built=status['started_utc'],datasets=index,
        ages=dict(**info(AGE),medians=current(AGE),composition=[row[1:] for row in current(TYPE)],shares=[row[1] for row in current(BANDS)],
          household=data[W]['value'],status=index[AGE]['acquisition']),
        wealth=dict(**info(Q),years=[int(p[:4]) for p in years],median=data[W]['value'],boundaries=[row[2] for row in current(Q)[1:]],
          quintileMedians=[[q[p][j][1] for p in years] for j in range(5)]),
        earn=dict(**info(PAY),upper=earn['upper'],count=earn['count'],cutoffs=earn['cutoffs']),
        wage=dict(**info(WEEK),median=data[WEEK]['value']),
        spend=dict(**info(SPEND),weeklyMeans=[current(SPEND)[v] for v in labels],order=['single','singleParent','couple','oneChild','twoChildren','threePlus']),
        food=dict(**info(FOOD),categories=current(FOOD)))
    check(len(payload['ages']['medians'])==7 and len(payload['ages']['composition'])==5 and len(payload['ages']['shares'])==18 and len(earn['upper'])>100,'Incomplete My Stats data')
    folder=out/'household-comparisons';folder.mkdir(exist_ok=True)
    (folder/'data.json').write_text(json.dumps(payload,allow_nan=False,ensure_ascii=False,separators=(',',':')))
    print('My Stats linked to',len(index),'published series in release',rid)
