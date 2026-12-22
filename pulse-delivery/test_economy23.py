"""Exercise downloads, the actual release validator, later publications and source outages."""
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
import zipfile
import economy23 as e
import family22
import housing23
import test_m10_23 as m
import test_stats23 as s


class EconomicRelease(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = TemporaryDirectory()
        lib = Path(cls.temp.name)
        with zipfile.ZipFile(e.HERE/'engine.zip') as archive:
            archive.extractall(lib)
        for layer in (family22,housing23,e):
            layer.install(lib)
        sys.path.insert(0, str(lib))
        import run82, quality84
        cls.engine, cls.q = run82, quality84

    @classmethod
    def tearDownClass(cls):
        sys.path.pop(0)
        cls.temp.cleanup()

    def setUp(self):
        t = TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.root = Path(t.name)
        self.files = {}
        self.report = dict(files=self.files,verified=[],retention_details={},last_success={})

    def inputs(self):
        class Paced:
            def get(self,url):
                return url,{m.m10.BOOK:m.book(),m.m10.PAGE:m.PAGE}[url]
        def save(name,url,raw):
            self.engine.down.inspect(raw,Path(name).suffix)
            (self.root/name).write_bytes(raw)
            self.files[name]=dict(status='candidate',url=url,sha256=sha256(raw).hexdigest(),retrieved=m.DAY)
        def fail(name,exc):
            raise exc
        pages={s.GDP_PAGE:b'<html>'+s.GDP_HTML+b'</html>',s.SPI_PAGE:b'<html>'+s.RENT_HTML+b'</html>'}
        inputs=e.stats_inputs(pages.__getitem__,False,m.DAY)
        e.collect(self.root,inputs,Paced(),m.DAY,save,fail)

    def acquire(self,old):
        edits={}
        self.report['verified'] = []
        self.report.pop('adapter_failures', None)
        e.add(self.root,dict(metrics=old),edits,self.report,m.DAY)
        return edits

    def test_collect_fresh_then_repeat(self):
        self.inputs()
        entries=self.acquire({})
        self.assertEqual(set(entries),set(e.SPECS))
        self.assertEqual(set(self.report['verified']),set(entries))
        self.assertFalse(self.report['retained'])
        self.assertEqual(entries[e.GDP]['history']['2026-06'],0)
        self.assertEqual(entries[e.INV]['value'],3671)
        self.assertIn('3.3%',e.story(e.INV,entries[e.INV])[0])
        self.assertEqual(entries[e.FLOW]['monthly_change']['2026-11'],.9)
        self.assertEqual(entries[e.STOCK]['value'],.1)
        self.assertFalse(self.acquire(entries))
        self.assertFalse(self.report['updated'])

    def test_checked_baseline_during_outage_and_recovery(self):
        entries=self.acquire({})
        self.assertFalse(self.report['verified'])
        self.assertEqual(set(self.report['retained']),set(e.SPECS))
        self.assertFalse(self.acquire(entries))
        self.inputs()
        next_rows=self.acquire(entries)
        self.assertTrue(all(v['sources'][0]['mode']=='official economic release' for v in next_rows.values()))
        self.assertEqual(len(next_rows),4)

    def test_corrupt_download_keeps_both_rents(self):
        self.inputs()
        (self.root/'economic-rent.html').write_bytes(b'different')
        self.acquire({})
        self.assertEqual(set(self.report['retained']),{e.STOCK,e.FLOW})
        self.assertEqual(set(self.report['verified']),{e.GDP,e.INV})

    def rent_download(self, raw):
        self.inputs()
        meta = self.root / 'economic-inputs.json'
        data = json.loads(meta.read_bytes())
        file = 'economic-rent.csv'
        (self.root / file).write_bytes(raw)
        digest = sha256(raw).hexdigest()
        self.files[file] = dict(status='candidate', url=s.SPI_FILE, sha256=digest, retrieved=m.DAY)
        rows = s.stats.fetch('rent', m.DAY, {s.SPI_PAGE:s.page(s.SPI,'2026-12-18'),
                                            s.SPI_FILE:raw}.__getitem__)
        for row in rows.values():
            del row['raw']
            row.update(file=file, sha256=digest, publication_date=None)
        data['rent'] = rows
        meta.write_text(json.dumps(data))
        return meta

    @staticmethod
    def csv():
        data = s.HEADER
        for name, last, now in [('S',1000,1001),('F',998,1007)]:
            for i in range(25):
                period = s.stats._shift('2024-11',i).replace('-','.')
                level = {23:last,24:now}.get(i,1000)
                data += f'CPIM.SE9041{name},{period},{level},,F,Index,0\n'
        return data.encode()

    def test_shared_rental_date_despite_one_prior_revision(self):
        prior = self.acquire({})
        self.rent_download(self.csv())
        # Exactly one series agrees with the newly calculated history.
        data = json.loads((self.root/'economic-inputs.json').read_bytes())['rent']
        for name, key in e.GROUPS['rent'].items():
            for p in prior[key]['history']:
                prior[key]['history'][p] = data[name]['history'][p]
                prior[key]['monthly_change'][p] = data[name]['monthly'][p]
        prior[e.FLOW]['history']['2026-01'] += .1
        rows = self.acquire(prior)
        for key in (e.FLOW, e.STOCK):
            self.assertIn(key, self.report['verified'])
            self.assertEqual(rows[key]['publication_date'], '2026-12-18')
            self.assertEqual(rows[key]['sources'][0]['url'], s.SPI_FILE)
        self.assertEqual(rows[e.FLOW]['history']['2026-01'], 0)
        self.assertFalse(self.acquire(rows))

    def test_same_file_keeps_longer_history_and_detects_later_loss(self):
        prior = self.acquire({})
        self.rent_download(self.csv() + b'CPIM.SE9041F,2024.10,1000,,F,Index,0\n')
        rows = self.acquire(prior)
        self.assertEqual(len(rows[e.FLOW]['history']), 14)
        self.assertEqual(len(rows[e.STOCK]['history']), 13)
        self.rent_download(self.csv())
        self.acquire(rows)
        self.assertEqual(set(self.report['retained']), {e.STOCK,e.FLOW})

    def test_reject_mismatched_rental_pair_and_missing_periods(self):
        prior = self.acquire({})
        for change in ('date','period','file','gap','headline'):
            with self.subTest(change=change):
                meta = self.rent_download(self.csv())
                data = json.loads(meta.read_bytes())
                flow = data['rent']['flow']
                if change == 'date':
                    flow['publication_date'] = '2026-12-18'
                elif change == 'period':
                    flow['history'].pop('2026-11')
                elif change == 'file':
                    flow['url'] = s.GDP_FILE
                elif change == 'gap':
                    flow['history'].pop('2026-07')
                else:
                    flow['monthly']['2026-11'] = 4
                meta.write_text(json.dumps(data))
                self.acquire(prior)
                self.assertEqual(set(self.report['retained']), {e.STOCK,e.FLOW})

    def test_next_rental_month_does_not_inherit_a_date(self):
        prior = self.acquire({})
        meta = self.rent_download(self.csv())
        inputs = json.loads(meta.read_bytes())['rent']
        for row in inputs.values():
            row['history']['2026-12'] = .2
        e.rental_edition(inputs, prior)
        self.assertTrue(all(row['publication_date'] is None for row in inputs.values()))

    def test_delta_rollover_revisions_and_gaps(self):
        prior=self.acquire({})
        v=e.baseline()['gdp']
        v['history']={'2026-09':-.1,'2026-12':0}
        v['publication_date']='2027-03-18'
        new=e.record(e.GDP,v,'2027-03-18',prior[e.GDP])
        self.assertEqual(new['history']['2026-09'],-.1)
        self.assertEqual(new['value'],0)
        self.assertEqual(len(new['history']),16)
        self.assertIn('unchanged',e.story(e.GDP,new)[0])
        self.assertEqual(str(e.review(e.GDP,new,self.q.monthend)[0]),'2027-06-30')
        for bad in ({'2027-03':.1},{'2026-10':.2},{'2026-12':float('inf')},{'2026-06':.5}):
            with self.assertRaises(ValueError):
                e.record(e.GDP,dict(v,history=bad,publication_date=None),'2027-06-18',prior[e.GDP])
        with self.assertRaises(ValueError):
            e.record(e.GDP,dict(v,url=s.GDP_FILE),'2027-03-18',prior[e.GDP])

    def test_wrong_units_and_foreign_sources(self):
        prior=self.acquire({})
        v=e.baseline()['stock']
        for bad in (dict(v,url='https://other.invalid/'),dict(v,monthly={}),dict(v,publication_date='2027-01-18')):
            with self.assertRaises(ValueError):
                e.record(e.STOCK,bad,m.DAY,prior[e.STOCK])
        with self.assertRaises(ValueError):
            e.record(e.STOCK,v,m.DAY,dict(prior[e.STOCK],unit='NZD'))


if __name__=='__main__':
    unittest.main()
