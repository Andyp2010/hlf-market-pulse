"""Offline tests against the actual packaged runtime. No publication, credentials or network."""
import sys, tempfile, zipfile, io, json, unittest
from pathlib import Path
from datetime import date, datetime
from urllib.error import HTTPError
from unittest.mock import patch
import os
here=Path(__file__).resolve().parent
tmp=tempfile.TemporaryDirectory()
with zipfile.ZipFile(here/'engine.zip') as z:
    for name in z.namelist():
        dst=Path(tmp.name,name)
        if not dst.resolve().is_relative_to(Path(tmp.name)):raise ValueError('Bad runtime archive')
        dst.parent.mkdir(exist_ok=True,parents=True);dst.write_bytes(z.read(name))
sys.path.insert(0,tmp.name)
import download82 as dl,reserve84 as rb,renew84,quality84 as qa,home84,acquire,run82,quarantine,kainga
class Fake(io.BytesIO):
    def __init__(self,url,body=b'test'):super().__init__(body);self.url=url;self.status=200
    def geturl(self):return self.url
class MockOpener:
    def __init__(self,func):self.func=func
    def open(self,request,timeout):return self.func(request)
class Sources(unittest.TestCase):
    def test_user_agent_and_pacing(self):
        t=[0];seen=[]
        def request(r):
            seen.append((r.get_header('User-agent'),t[0]))
            return Fake(r.full_url)
        c=rb.Client(lambda:t[0],lambda delay:t.__setitem__(0,t[0]+delay),MockOpener(request))
        for i in range(8):c.get(rb.INDEX)
        self.assertTrue(all(ua=='RBNZ-Automated-Agent/HomeLoanFactory/HLFPulse' for ua,_ in seen))
        self.assertTrue(all(b[1]-a[1]>=31 for a,b in zip(seen,seen[1:])))
        c.calls=44
        with self.assertRaises(ValueError):c.get(rb.INDEX)
    def test_403_and_429(self):
        for code in (403,429):
            def denied(r):raise HTTPError(r.full_url,code,'denied',{},None)
            c=rb.Client(opener=MockOpener(denied))
            with self.assertRaises(HTTPError):c.get(rb.INDEX)
            with self.assertRaises(ValueError):c.get(rb.INDEX)
            self.assertEqual(c.calls,1)
    def test_official_origins(self):
        for s in ['http://www.rbnz.govt.nz/a','https://www.rbnz.govt.nz.example.com/a','https://example.com@www.rbnz.govt.nz/']:
            self.assertFalse(rb.valid(s))
        with self.assertRaises(ValueError):acquire.fetch(rb.INDEX)
    def test_unsafe_redirect(self):
        def redir(r):raise HTTPError(r.full_url,302,'Moved',{'Location':'https://example.org/'},None)
        c=rb.Client(opener=MockOpener(redir))
        with self.assertRaises(ValueError):c.get(rb.INDEX)
        self.assertEqual(c.calls,1)
    def test_index_selection(self):
        idx=rb.Index()
        idx.feed('<a href="/statistics/series/relocated/hs33.xlsx">x</a><a href="https://example.org/statistics/series/hs33.xlsx">y</a><a href="/statistics/series/hs33-long-run.xlsx">z</a>')
        u,route=rb.select(dl.selection()['hs33.xlsx'],idx.files)
        self.assertIn('/relocated/',u);self.assertEqual(route,'index')
        idx.files['hs33.xlsx'].add(rb.INDEX+'/hs33.xlsx')
        with self.assertRaises(ValueError):rb.select(dl.selection()['hs33.xlsx'],idx.files)
        self.assertEqual(20,sum('rbnz.govt.nz' in v[0] for v in dl.selection().values()))
    def test_interstitial(self):
        with self.assertRaises(Exception):dl.inspect(b'<html>Error</html>','.xlsx')
        with self.assertRaises(ValueError):dl.inspect(b'<html>Error</html>','.csv')
        with self.assertRaises(ValueError):home84.pages(b'<html/>')
    def test_schedule(self):
        body=b'Released:</div><div><time datetime="2030-01-12"> Next release:</div><div><time datetime="2030-02-15">'
        self.assertEqual(rb.schedule(body)['next'],'2030-02-15')
        with self.assertRaises(ValueError):rb.schedule(body.replace(b'02-15',b'01-01'))
    def test_annual_link(self):
        page,pattern=renew84.rotating()[renew84.ir.DEBT]
        raw=b'<a href="/tax-debt-2025.xlsx">1</a><a href="/tax-debt-2026.xlsx?modified=1">2</a><a href="https://example.com/tax-debt-2035.xlsx">3</a>'
        self.assertTrue(renew84.tax_link(raw,page,pattern).endswith('2026.xlsx?modified=1'))
    def test_levy(self):
        t=b'<tr>1 April 2028 to 31 March 2029 $2.00 per $100 (2.00%)</tr><tr>1 April 2028 to 31 March 2029 $10,000 $200.00</tr>'
        self.assertIn(b'2028,10000,200.00,2.00',renew84.levy(t))
        with self.assertRaises(ValueError):renew84.levy(t+t)
    def test_pdf_links(self):
        i=home84.Links();i.feed('<a href="/assets/Home-Ownership-Products-as-at-31-June-2026.pdf">june</a><a href="https://example.com/assets/Home-Ownership-June-2027.pdf">bad</a>')
        self.assertEqual(list(i.urls),['2026-06'])
        with self.assertRaises(ValueError):home84.parse(b'not PDF','2026-06',{},'')
    def test_group_quarantine(self):
        old={'a':{'value':2},'b':{'value':3},'x':{'value':11}}
        got,report=quarantine.select(old,{'a':{'value':88},'x':{'value':16}},[{'a','b'},{'x'}],lambda x:[])
        self.assertEqual((got['a']['value'],got['b']['value'],got['x']['value']),(2,3,16))
        self.assertEqual(report['a']['status'],'quarantined')
class Time(unittest.TestCase):
    v=dict(period='2026-10',source_file='hc31 (1).xlsx',sources=[dict(file='hc31 (1).xlsx',url=rb.INDEX)])
    def p(self,period,day,upcoming,previous):
        return qa.plan('fhb-low-deposit',dict(self.v,period=period),175,date.fromisoformat(day),previous,
             {self.v['source_file']:dict(next=upcoming,url=rb.INDEX)} if upcoming else {},True)
    def test_past_deadline_does_not_roll(self):
        a=self.p('2026-10','2026-12-15','2026-12-23',{})
        b=self.p('2026-10','2026-12-24','2027-01-30',a)
        self.assertEqual(a['expires'],b['expires'])
        self.assertEqual(self.p('2026-10','2026-12-26',None,b)['expires'],a['expires'])
        self.assertGreater(self.p('2026-11','2026-12-27','2027-01-30',b)['expires'],b['expires'])
    def test_ko(self):
        for key in kainga.KEYS|{'kainga-ora-second-chance-kiwisaver-approvals'}:
            plan=qa.plan(key,dict(self.v,period='2026-06'),650,date(2026,12,15),{}, {},False)
            self.assertEqual(plan['review'],'2026-12-31')
            self.assertEqual(plan['expires'],'2027-01-31')
        self.assertEqual(str(qa.monthend('2023-08',6)),'2024-02-29')
    def test_missed_and_recovered(self):
        k='fhb-low-deposit';f=self.v['source_file']
        report=dict(files={},verified=[k],updated=[],last_success={k:'2026-12-12'},reserve={'calendar':{f:{'next':'2027-01-03','url':rb.INDEX}}},discovery={'warnings':['Test publication unavailable']})
        with tempfile.TemporaryDirectory() as state:
            def run(day):
                qa.assess({'metrics':{k:self.v}},{'datasets':{}},report,Path(state),day)
                return report['health']['critical']
            self.assertFalse(run('2026-12-15'));self.assertFalse(run('2026-12-15'))
            self.assertTrue(run('2026-12-16'))
            report['discovery']['warnings']=[]
            self.assertFalse(run('2026-12-17'))
    def test_publisher_outage(self):
        k='fhb-low-deposit';f=self.v['source_file']
        rpt=dict(files={f:dict(status='failed',error='HTTP Error 403: Forbidden')},verified=[],updated=[],last_success={k:'2026-12-12'},reserve={'routes':{f:{'route':'index'}}})
        with tempfile.TemporaryDirectory() as state:
            qa.assess({'metrics':{k:self.v}},{'datasets':{}},rpt,Path(state),'2026-12-15')
            self.assertTrue(rpt['health']['critical'])
            self.assertIn('403',rpt['health']['metrics'][k]['reason'])
            self.assertEqual(rpt['health']['metrics'][k]['checked'],'2026-12-12')
import agency86 as agency
from datetime import timedelta
import market46
from contextlib import contextmanager
from unittest.mock import Mock
class Recovery86(unittest.TestCase):
    def setUp(self):
        self.keys={k:v for k,v in dl.selection().items() if 'rbnz.govt.nz' in v[0]}
        self.monthly=json.loads((Path(tmp.name)/'bond-links86.json').read_bytes())
        self.pdf=here.parent/'Home-Ownership-Products-as-at-31-June-2026.pdf'

    def markup(self,urls):
        return ''.join('<a href="'+u+'">data</a>' for u in urls)

    def test_newest_pair_and_no_mixing(self):
        old=[u.replace('december','november') for u in self.monthly.values()]
        self.assertEqual(dl.bonds.links(self.markup(old+list(self.monthly.values()))),self.monthly)
        with self.assertRaisesRegex(ValueError,'Incomplete'):
            dl.bonds.links(self.markup(old+[self.monthly['region']]))
        with self.assertRaisesRegex(ValueError,'Ambiguous'):
            dl.bonds.links(self.markup(list(self.monthly.values())+[self.monthly['region']+'&other=1']))

    def test_refusal_terminal(self):
        for code in [401,403,429]:
            getter=Mock(side_effect=HTTPError(dl.bonds.INDEX,code,'Publisher refused',{},None))
            with patch.object(agency,'rents_browser') as alternate:
                with self.assertRaises(HTTPError):agency.rents(getter,True,self.monthly)
                alternate.assert_not_called()
            self.assertEqual(getter.call_count,1)

    def test_rent_session(self):
        with patch.object(agency,'rents_browser',return_value=[(u,b'csv') for u in self.monthly.values()]),patch.object(dl.tenancy45,'validate_pair',return_value=({},{})) as verify:
            files,method=agency.rents(lambda _:b'<html>no files</html>',True)
            self.assertEqual(method,'publication browser')
            verify.assert_called_once_with(b'csv',b'csv')

    def test_current_only(self):
        get=lambda u: b'<html>no links</html>' if u==dl.bonds.INDEX else b'csv'
        with patch.object(dl.tenancy45,'validate_pair',return_value=({},{})):
            with patch('hlf_rate_history.nzdate',return_value=date(2026,12,15)):
                self.assertEqual(agency.rents(get,False,self.monthly)[1],'previously published links')
            with patch('hlf_rate_history.nzdate',return_value=date(2027,1,1)):
                with self.assertRaisesRegex(ValueError,'no longer current'):agency.rents(get,False,self.monthly)

    def test_bad_statistics_never_trigger_an_alternate(self):
        get=lambda u: self.markup(self.monthly.values()).encode() if u==dl.bonds.INDEX else b'broken,csv'
        with patch.object(agency,'rents_browser') as alt:
            with self.assertRaisesRegex(ValueError,'header'):agency.rents(get,True,self.monthly)
            alt.assert_not_called()

    def test_missing_file_suspends_pair(self):
        for kind in ('CSV','PDF'):
            with self.assertRaisesRegex(ValueError,'web page'):agency.file_body(b'<HTML></HTML>',kind)
        with self.assertRaises(ValueError):agency.check('https://www.tenancy.govt.nz.example.org/data.csv',agency.MB)
        with self.assertRaises(ValueError):agency.check('https://www.kaingaora.govt.nz@other.example.org/',agency.KO)

    def test_known_pdf_requires_real_bytes(self):
        b=self.pdf.read_bytes()
        get=lambda url: b'' if url==home84.PAGE else b
        pair,proof,note=home84.update(get)
        self.assertEqual(pair,[(home84.HISTORY/k).read_bytes() for k in home84.NAMES])
        self.assertIn('byte for byte',proof['2026-06']['method'])
        self.assertTrue(note)
        with patch.object(home84,'parse',side_effect=ValueError('changed')) as parse:
            with self.assertRaisesRegex(ValueError,'changed'):
                home84.update(lambda url:b'' if url==home84.PAGE else b+b'changed')
            parse.assert_called_once()

    def test_ko_reuses_browser_for_pdf(self):
        u=json.loads((home84.HISTORY/home84.NAMES[0]).read_bytes())['reports'][0]['url']
        ctx=Mock()
        reply=ctx.request.get.return_value
        reply.url=u;reply.status=200;reply.headers={};reply.body.return_value=self.pdf.read_bytes()
        @contextmanager
        def session():yield ctx,self.markup([u])
        pair,proof,note=home84.update(lambda url:b'<html>no links</html>',managed=session)
        self.assertIsNone(note)
        self.assertIn('2026-06',proof)
        self.assertEqual(ctx.request.get.call_args.args[0],u)
        self.assertEqual(ctx.request.get.call_args.kwargs['max_redirects'],0)
        reply.dispose.assert_called_once()

    def test_dashboard_index(self):
        i=rb.Index()
        origin='https://www.rbnz.govt.nz/-/media/project/sites/rbnz/files/statistics/new/'
        i.feed(self.markup([origin+market46.F,'https://example.org/'+market46.F]))
        self.assertEqual(rb.select(self.keys[market46.F],i.files),(origin+market46.F,'index'))

    def test_calendar_rollover(self):
        today=date(2026,12,15)
        stored={p:dict(checked='2026-12-14',published='2026-11-26',next='2026-12-23') for p in set(rb.pages(self.keys).values())}
        c=Mock(calls=21)
        cal=rb.calendar_pages(c,self.keys,initial=stored,day=today)
        self.assertEqual(len(cal),20)
        self.assertEqual(cal[market46.F]['method'],'saved')
        c.get.assert_not_called()
        next_day=date(2026,12,23)
        c.get.side_effect=TimeoutError()
        expired=rb.calendar_pages(c,self.keys,initial=stored,day=next_day)
        self.assertEqual(c.get.call_count,4)
        self.assertFalse(any(q.get('next') for q in expired.values()))

    def test_calendar_warning_keeps_original_check_date(self):
        key=market46.F
        c=Mock(calls=21)
        c.get.side_effect=TimeoutError()
        v={rb.BANK_PAGE:dict(checked='2026-12-11',published='2026-11-26',next='2027-03-03')}
        x=rb.calendar_pages(c,[key],day=date(2026,12,15),initial=v)[key]
        self.assertEqual((x['checked'],x['error']),('2026-12-11','TimeoutError'))

    def calendar_client(self, used=20, published='2026-12-21', upcoming='2027-01-27'):
        body=(f'Released:</div><div><time datetime="{published}">'
              f' Next release:</div><div><time datetime="{upcoming}">').encode()
        client=rb.Client(clock=lambda:0,pause=lambda _:None,
                         opener=MockOpener(lambda req:Fake(req.full_url,body)))
        client.calls=used
        return client

    def test_overnight_rollover_preserves_verified_dates_until_three_pm_nz(self):
        pages=rb.pages(self.keys)
        due=set(sorted(set(pages.values()))[:9])
        stored={p:dict(checked='2026-12-22',published='2026-11-25',
                       next='2026-12-23' if p in due else '2027-01-14')
                for p in pages.values()}
        for instant in ('2026-12-22T12:00:21+00:00','2026-12-23T01:59:59+00:00'):
            c=self.calendar_client(used=22)
            cal=rb.calendar_pages(c,self.keys,initial={},previous={'calendar_cache':stored},
                                  now=datetime.fromisoformat(instant))
            self.assertFalse(c.events)
            self.assertEqual({v['url'] for v in cal.values() if v.get('pending_release')},due)
            for k,url in pages.items():
                self.assertEqual({f:cal[k][f] for f in stored[url]},stored[url])
        c=self.calendar_client(used=22,published='2026-12-23')
        cal=rb.calendar_pages(c,self.keys,initial=stored,
                              now=datetime.fromisoformat('2026-12-23T02:00:00+00:00'))
        self.assertCountEqual([e['url'] for e in c.events],due)
        self.assertFalse(any(v.get('pending_release') for v in cal.values()))
        self.assertTrue(all(v['next']>'2026-12-23' for v in cal.values()))

    def test_winter_rollover_requires_fresh_verified_schedule(self):
        key,page=next(iter(rb.pages(self.keys).items()))
        early=datetime.fromisoformat('2026-06-23T02:59:59+00:00')
        cutoff=datetime.fromisoformat('2026-06-23T03:00:00+00:00')
        for checked,nxt in [('2026-06-15','2026-06-23'),('2026-06-21','2026-06-22'),(None,None)]:
            stored={page:dict(checked=checked,published='2026-05-25',next=nxt)} if checked else {}
            c=self.calendar_client(published='2026-05-25',upcoming='2026-06-23')
            row=rb.calendar_pages(c,[key],initial=stored,now=early)[key]
            self.assertEqual((len(c.events),row['method'],row['pending_release']),(1,'retrieved',True))
            again=rb.calendar_pages(c,[key],initial={page:row},now=early)[key]
            self.assertEqual((len(c.events),again['method']),(1,'saved'))
            overdue=rb.calendar_pages(c,[key],initial={page:row},now=cutoff)[key]
            self.assertEqual(len(c.events),2)
            self.assertIn('error',overdue)
            self.assertNotIn('next',overdue)

    def test_economic_input_precedes_paced_calendar_and_429_stops_requests(self):
        instants=[]
        t=[0]
        book='https://www.rbnz.govt.nz/statistics/series/hc31.xlsx'
        economic='https://www.rbnz.govt.nz/statistics/series/hm10.xlsx'
        urls=['https://www.rbnz.govt.nz/statistics/series/'+n for n in ('a','b','c')]
        def request(req):
            u=req.full_url
            instants.append((u,t[0]))
            if u==rb.INDEX:return Fake(u,self.markup([book]).encode())
            if u==urls[1]:raise HTTPError(u,429,'denied',{},None)
            return Fake(u)
        c=rb.Client(lambda:t[0],lambda delay:t.__setitem__(0,t[0]+delay),MockOpener(request))
        with patch.object(rb,'pages',return_value=dict(enumerate(urls))):
            trace=rb.run({'hc31.xlsx':[book]},lambda *args:None,
                         lambda name,err:self.fail(str(err)),client=c,
                         before_calendar=lambda client:client.get(economic))
        self.assertEqual([u for u,t in instants],[rb.INDEX,book,economic,*urls[:2]])
        self.assertGreaterEqual(instants[-1][1]-instants[-2][1],80)
        self.assertEqual(trace['requests'][-1]['http'],429)
        self.assertIn('error',trace['calendar'][2])

    def test_elapsed_c12_precedes_older_future_dates(self):
        pages=rb.pages(self.keys)
        pair=[key for key in pages if key.startswith('hc12-')]
        self.assertEqual(len(pair),2)
        c12=pages[pair[0]]
        stored={p:dict(checked='2026-12-18',published='2026-11-25',next='2026-12-23')
                for p in pages.values()}
        stored[c12]=dict(checked='2026-12-20',published='2026-11-20',next='2026-12-21')
        c=self.calendar_client()
        cal=rb.calendar_pages(c,self.keys,previous={'calendar_cache':stored},
                              initial={},day=date(2026,12,22))
        urls=[e['url'] for e in c.events]
        self.assertEqual((urls[0],urls.count(c12),len(urls)),(c12,1,4))
        for k in pair:
            self.assertEqual((cal[k]['method'],cal[k]['next']),('retrieved','2027-01-27'))
        self.assertTrue(all(row.get('next') for row in cal.values()))

    def test_shared_release_day_checks_all_due_urls_within_client_cap(self):
        pages=rb.pages(self.keys)
        due=set(sorted(set(pages.values()))[:9])
        stored={p:dict(checked='2026-12-19',published='2026-11-25',
                       next='2026-12-23' if p in due else '2027-01-14')
                for p in pages.values()}
        c=self.calendar_client(published='2026-12-23')
        cal=rb.calendar_pages(c,self.keys,initial=stored,day=date(2026,12,23))
        self.assertCountEqual([e['url'] for e in c.events],due)
        self.assertEqual(c.calls,29)
        for k,url in pages.items():
            self.assertEqual(cal[k]['method'],'retrieved' if url in due else 'saved')
        c=self.calendar_client(used=43,published='2026-12-23')
        cal=rb.calendar_pages(c,self.keys,initial=stored,day=date(2026,12,23))
        self.assertEqual(c.calls,44)
        self.assertEqual(len({v['url'] for v in cal.values() if not v.get('next')}),8)

    def test_unusable_cache_precedes_optional_refresh_and_no_false_rollover(self):
        pages=sorted(set(rb.pages(self.keys).values()))
        stored={p:dict(checked='2026-12-16',published='2026-11-25',next='2026-12-23')
                for p in pages}
        del stored[pages[-1]]
        stored[pages[-2]]['checked']='2026-12-14'
        c=self.calendar_client(upcoming='2026-12-22')
        cal=rb.calendar_pages(c,self.keys,initial=stored,day=date(2026,12,22))
        self.assertCountEqual([e['url'] for e in c.events[:2]],pages[-2:])
        self.assertEqual({v['url'] for v in cal.values() if not v.get('next')},set(pages[-2:]))
        self.assertTrue(all('error' in v for v in cal.values() if not v.get('next')))

    def test_403_is_not_a_statistical_rejection(self):
        k=market46.BANK
        f=market46.F
        m=dict(period='2026-09',sources=[dict(file=f,url=rb.BANK_PAGE)],source_file=f)
        rpt=dict(verified=[],updated=[],files={f:dict(status='failed',error='HTTP Error 403')},last_success={k:'2026-12-12'})
        with tempfile.TemporaryDirectory() as state:
            qa.assess({'metrics':{k:m}},{'datasets':{}},rpt,Path(state),'2026-12-15')
            self.assertIn('Bank Financial Strength Dashboard workbook unavailable',rpt['health']['critical'])
            self.assertFalse(any('failed validation' in msg for msg in rpt['health']['critical']))

class Dashboard88(unittest.TestCase):
    def tiny(self, issued=date(2026,11,26), columns=('DBB.QIC20.P1','DBB.QIC20')):
        from openpyxl import Workbook
        w=Workbook()
        sheet=w.active
        sheet.title='Data'
        for n in range(4):sheet.append(['row'])
        sheet.append(['Series Id','Institution',*columns])
        notes=w.create_sheet('Table Description')
        notes.append(['Published By','Reserve Bank of New Zealand'])
        notes.append(['Table','Historical Dashboard'])
        notes.append(['Published Date',issued])
        out=io.BytesIO()
        w.save(out)
        w.close()
        return out.getvalue()

    def test_edition_and_identity(self):
        import dashboard88 as d
        cal={'published':'2026-11-26','next':'2027-03-03'}
        today=date(2026,12,15)
        self.assertEqual(d.validate(self.tiny(),cal,today),'2026-11-26')
        for x in (self.tiny(date(2026,8,27)),self.tiny(date(2027,3,4)),
                  self.tiny(columns=('DBB.QIC20.P1','DBB.QIC20.P1'))):
            with self.assertRaises(ValueError):d.validate(x,cal,today)
        with self.assertRaises(ValueError):d.validate(self.tiny(),cal,date(2027,3,3))
        with self.assertRaises(zipfile.BadZipFile):d.validate(b'<html>denied</html>',cal,today)

    def test_dashboard_origin_and_method(self):
        import dashboard88 as d
        q=Mock(method='GET',url=d.PAGE,resource_type='document')
        self.assertTrue(d.allowed(q))
        q.method='POST'
        self.assertFalse(d.allowed(q))
        q.method='GET'
        for q.url in ['https://example.org/report.xlsx','https://bankdashboard.rbnz.govt.nz.example.org/',
                     'https://bankdashboard.rbnz.govt.nz@evil.example.org/a.xlsx',
                     'http://bankdashboard.rbnz.govt.nz/summary','https://www.rbnz.govt.nz/other']:
            self.assertFalse(d.allowed(q))
        q.url=d.PAGE
        q.resource_type='image'
        self.assertFalse(d.allowed(q))

    def test_budget_is_shared_and_private_queries_removed(self):
        import dashboard88 as d
        ticks=[0]
        c=rb.Client(lambda:ticks[0],lambda x:ticks.__setitem__(0,ticks[0]+x))
        c.begin(rb.INDEX)
        c.begin(d.PAGE+'?cache=hidden')
        self.assertGreaterEqual(ticks[0],31)
        self.assertEqual(c.events[-1]['url'],d.PAGE)
        c.denied(d.PAGE,403)
        with self.assertRaises(ValueError):c.begin(d.PAGE)
        c.begin(rb.INDEX)
        c.denied(d.PAGE,429)
        with self.assertRaises(ValueError):c.begin(rb.INDEX)

    def test_official_index_is_preferred(self):
        import dashboard88 as d
        link='https://www.rbnz.govt.nz/files/statistics/banks/'+d.BOOK
        raw=self.tiny()
        client=Mock(events=[],calls=2)
        client.get.side_effect=[(rb.INDEX,('<a href="'+link+'">XLSX</a>').encode()),(link,raw)]
        save,fail=Mock(),Mock()
        with patch.object(rb,'calendar_pages',return_value={}),patch.object(d,'obtain') as browser,patch('hlf_rate_history.nzdate',return_value=date(2026,12,15)):
            trace=rb.run({d.BOOK:dl.selection()[d.BOOK]},save,fail,client)
        browser.assert_not_called()
        save.assert_called_once_with(d.BOOK,link,raw)
        fail.assert_not_called()
        self.assertEqual(trace['routes'][d.BOOK]['step'],'official index')

    def test_dashboard_when_no_index_entry(self):
        import dashboard88 as d
        client=Mock(events=[],calls=2)
        index=b'<a href="https://www.rbnz.govt.nz/statistics/series/hb20.xlsx">B20</a>'
        client.get.return_value=(rb.INDEX,index)
        save,fail=Mock(),Mock()
        with patch.object(rb,'calendar_pages',return_value={}),patch.object(d,'obtain',return_value=(d.PAGE,self.tiny())) as browser,patch('hlf_rate_history.nzdate',return_value=date(2026,12,15)):
            trace=rb.run({d.BOOK:dl.selection()[d.BOOK]},save,fail,client)
        self.assertEqual(browser.call_count,1)
        self.assertEqual(save.call_args.args[1],d.PAGE)
        self.assertEqual(trace['routes'][d.BOOK]['workbook_date'],'2026-11-26')
        fail.assert_not_called()

    def test_terminal_denial_no_second_route(self):
        import dashboard88 as d
        client=Mock(events=[],calls=0,blocked=set())
        def denied(b,c,trace):
            trace['step']='public button'
            c.calls+=1
            raise HTTPError(d.PAGE,403,'refused',{},None)
        with patch.dict(sys.modules,{'playwright.sync_api':Mock(sync_playwright=Mock(return_value=__import__('unittest').mock.MagicMock()))}),patch.object(d,'read_button',side_effect=denied):
            with self.assertRaises(HTTPError):d.obtain(client,d.PAGE,{},True)
        client.get.assert_not_called()

    def test_dashboard_uses_tested_browser(self):
        import dashboard88 as d
        for path in ("", "/usr/bin/google-chrome"):
            driver=Mock()
            with patch.dict(os.environ, {"CHROMIUM_PATH":path}):
                self.assertIs(d.launch(driver),driver.chromium.launch.return_value)
            driver.chromium.launch.assert_called_once_with(headless=True,executable_path=path or None,timeout=20000)

    def test_dashboard_launch_failure_distinct_from_page_refusal(self):
        import dashboard88 as d
        client=Mock(events=[],calls=0,blocked=set())
        direct=dl.selection()[d.BOOK][0]
        trace={}
        with patch.dict(sys.modules,{'playwright.sync_api':Mock(sync_playwright=Mock(return_value=__import__('unittest').mock.MagicMock()))}),patch.object(d,'launch',side_effect=OSError('unavailable')):
            d.obtain(client,direct,trace,True)
        client.get.assert_called_once_with(direct)
        self.assertEqual((trace['browser'],trace['step']),('unavailable','registered workbook'))

    def test_browser_unavailable_only_before_request(self):
        import dashboard88 as d
        client=Mock(events=[],calls=0,blocked=set())
        direct=dl.selection()[d.BOOK][0]
        with patch.dict(sys.modules,{'playwright.sync_api':None}):
            d.obtain(client,direct,{},True)
        client.get.assert_called_once_with(direct)

if __name__=='__main__':unittest.main(verbosity=2)
