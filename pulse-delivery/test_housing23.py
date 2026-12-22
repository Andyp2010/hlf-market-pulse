"""Offline regression checks for the production housing and withdrawal gates."""
import copy
import json
import sys
import tempfile
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path
from openpyxl import Workbook
import family22
import housing23 as h

HERE = Path(__file__).resolve().parent


class HousingChecks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.lib = Path(cls.tmp.name)
        with zipfile.ZipFile(HERE / 'engine.zip') as z:
            z.extractall(cls.lib)
        family22.install(cls.lib)
        h.install(cls.lib)
        sys.path.insert(0, str(cls.lib))
        import run82, quality84, housing66
        cls.q, cls.chai = quality84, housing66

    @classmethod
    def tearDownClass(cls):
        sys.path.remove(str(cls.lib))
        cls.tmp.cleanup()

    def test_discovery(self):
        prefix = 'https://www.hud.govt.nz/assets/'
        old = prefix + 'CHAI-data-download-June-2026-v2.xlsx?m=abc'
        new = prefix + '202612Pub-CHAI-data-download-September-2026.xlsx?m=xyz'
        revised = new.replace('.xlsx', '-v2.xlsx')
        self.assertEqual(h.chai_link([old, new, revised]), revised)
        self.assertEqual(h.chai_link([old, new.replace('www.hud.govt.nz','untrusted.invalid')]), old)
        with self.assertRaises(ValueError):
            h.chai_link([new, new + '2'])
        with self.assertRaises(ValueError):
            h.chai_link([old.replace('June', 'July')])

    def test_chai_schedule_and_rollover(self):
        raw = b'<tr><td>Friday, 18 December 2026</td><td>Change in Housing Affordability Indicators</td><td>September 2026</td></tr>'
        dates = h.schedule(raw)
        self.assertEqual(dates, {'2026-09': '2026-12-18'})
        for key in self.chai.CHAI:
            plan = {'observation':'2026-06-30','expires':'2027-01-26','review':'2026-12-31'}
            h.review(plan, key, {'period':'2026-06'}, {}, date(2026,12,21), {'chai_schedule':dates})
            self.assertEqual(plan['review'], '2026-12-18')
            self.assertIn('2026-09', plan['discovery'])
            next_plan = {'observation':'2026-09-30','expires':'2027-04-30','review':'2027-03-31'}
            h.review(next_plan, key, {'period':'2026-09'}, plan, date(2026,12,21), {})
            self.assertEqual(next_plan['review_by'], '2027-03-19')
            self.assertNotIn('discovery', next_plan)
            self.assertNotIn('publication_date', next_plan)

    def test_chai_workbook_revision_and_rejection(self):
        book = Workbook()
        sheet = book.active
        sheet.title = 'Indices'
        sheet.append(['quarter','area_type','area_id','area_name','index_name','index_value','annual_change'])
        for level,code,area in self.chai.GEOS.values():
            for step in range(9):
                d = self.q.monthend('2024-09', step * 3)
                row = [datetime.combine(d, datetime.min.time()), level, code, area]
                sheet.append(row + ['Income index', 1, 0])
                for label, item, *_ in self.chai.TYPES.values():
                    sheet.append(row + [item+' price index',1,0])
                    sheet.append(row + [label+' affordability index',1,0])
        file = self.lib / self.chai.FILE
        book.save(file)
        source = self.chai.calculate(self.lib)
        h.validate_group(source)
        self.assertEqual(len(source), 6)
        self.assertEqual({x['period'] for x in source.values()}, {'2026-09'})
        # Revise a historic denominator in Wellington. The last year-on-year value must change.
        first = sheet.max_row - 4 * 7
        sheet.cell(first-1, 6).value = 2
        sheet.cell(first, 6).value = .5
        sheet.cell(first, 7).value = -.5
        sheet.cell(sheet.max_row, 7).value = 1
        book.save(file)
        updated = self.chai.calculate(self.lib)
        h.validate_group(updated)
        self.assertEqual(updated['wellington-rent-affordability-change']['value'], 100)
        updated['nz-deposit-affordability-change'] = source['nz-deposit-affordability-change']
        with self.assertRaises(ValueError):
            h.validate_group(updated)
        sheet.cell(sheet.max_row, 7).value = 0
        book.save(file)
        with self.assertRaises(ValueError):
            self.chai.calculate(self.lib)

    def test_only_a_verified_older_workbook_can_explain_the_delay(self):
        day = date(2026,12,22)
        keys = set(self.chai.CHAI)
        old = 'https://www.hud.govt.nz/assets/CHAI-data-download-June-2026-v2.xlsx?m=abc'
        workbook = dict(url=old, sha256='a'*64, retrieved='2026-12-21T17:00:00+00:00', status='candidate')
        metrics = {k:dict(period='2026-06',source_sha256='a'*64) for k in keys}
        rows = {k:dict(status='checked', checked=str(day), observation='2026-06-30',
                       overdue=True, review='2026-12-31', expires='2027-01-26') for k in keys}
        for k in keys:
            h.review(rows[k], k, metrics[k], {}, day, {})
        critical = ['Expected release needs review • '+k for k in keys] + ['Unrelated failure']
        report = dict(files={self.chai.FILE:workbook}, verified=list(keys), edition='2026-12-20',
                      health=dict(metrics=rows, critical=critical, warnings=[]))
        ok = copy.deepcopy(report)
        h.classify_chai_delay(ok,metrics,day)
        self.assertEqual(ok['health']['critical'],['Unrelated failure'])
        self.assertIn(ok['health']['chai_waiting'],ok['health']['warnings'])
        self.assertEqual(rows,ok['health']['metrics'])
        key = min(keys)
        for case in ('failed','different','expired','date','retained','partial','new-file','hash','stale','no-url'):
            with self.subTest(case=case):
                bad = copy.deepcopy(report)
                entry = bad['files'][self.chai.FILE]
                row = bad['health']['metrics'][key]
                if case=='failed': entry['status']='failed'
                if case=='different': row['observation']='2026-03-31'
                if case=='expired': row['expires']=str(day)
                if case=='date': row['checked']='2026-12-21'
                if case=='retained': row['status']='retained'
                if case=='partial': bad['verified'].pop()
                if case=='new-file': entry['url']=old.replace('June','September')
                if case=='hash': entry['sha256']='b'*64
                if case=='stale': entry['retrieved']='2026-12-20T17:00:00Z'
                if case=='no-url': del entry['url']
                h.classify_chai_delay(bad,metrics,day)
                self.assertEqual(bad['health']['critical'],critical)
                self.assertNotIn('chai_waiting',bad['health'])

    def test_index_date_is_separate_from_publication(self):
        raw = b'<a>Monthly KiwiSaver data - November 2025 to November 2026</a> Dec 2026 Last updated: <time>21 Dec 2026</time>'
        index = h.ird_index(raw)
        self.assertEqual(index['page_updated'], '2026-12-21')
        self.assertEqual(index['through'], '2026-11')
        for month, expected in [('2026-10', True), ('2026-11', False), ('2026-12', True)]:
            row = {'expires':'2027-03-31','review':'2027-02-28'}
            h.review(row, h.WITHDRAWALS[0], {'period':month}, {}, date(2027,1,2), {'kiwisaver_index':index})
            self.assertEqual('discovery' in row, expected)
            self.assertNotIn('publication_date', row)
            if month == '2026-11':
                self.assertEqual(row['review_by'], '2027-01-29')

    def test_november_accepted_journal_and_broken_counts(self):
        with zipfile.ZipFile(next((HERE/'state').glob('000007-*.zip'))) as z:
            delta = json.loads(z.read('delta.json'))
        batch = delta['edits']
        self.assertEqual(batch.keys(), h.RELATED)
        self.assertEqual(delta['id'], '6a2e9b878c07e0f797adf4ae492d5a92f6e9b4cfa4e828bdd76e4171308a9036')
        h.validate_group(batch)
        for key, value, count in zip(h.WITHDRAWALS, [199.19001226, 50.29809539], [4220, 5890]):
            r = batch[key]
            self.assertEqual((r['period'], r['value'], r['member_count']), ('2026-11', value, count))
            self.assertAlmostEqual(batch[key.replace('-withdrawals','')+'-mean']['value'], value*1e6/count)
            self.assertEqual(r['source_sha256'],'86a2b2ecb3b5e2b61fa3b05c146c77405639ded410b0d3f0453b139fa32fd527')
            for count_error in [0, -10, 4221, True]:
                bad = copy.deepcopy(batch)
                bad[key]['member_count_history']['2026-09'] = count_error
                with self.assertRaises(ValueError):
                    h.validate_group(bad)


if __name__ == '__main__':
    unittest.main()
