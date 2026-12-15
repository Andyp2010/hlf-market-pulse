"""Offline tests against the actual packaged runtime. No publication, credentials or network."""
import sys, tempfile, zipfile, io, json, unittest
from pathlib import Path
from datetime import date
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
if __name__=='__main__':unittest.main(verbosity=2)
