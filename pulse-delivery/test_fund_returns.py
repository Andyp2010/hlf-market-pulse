import json, unittest
from pathlib import Path
from unittest.mock import patch, Mock
from urllib.parse import urlsplit,parse_qs
import fund_returns as f
SAMPLE=json.loads(Path('pulse-delivery/review/kiwisaver-fund-returns.json').read_text())
ONE=SAMPLE['observations'][0]
class Test(unittest.TestCase):
    def test_fund(self):
        for row in SAMPLE['observations']:
            self.assertRegex(row['sha256'],r'^[a-f0-9]{64}$')
            self.assertTrue(row['source'].startswith(('https://simplicity.kiwi/','https://www.nzfunds.co.nz/')))
        self.assertEqual(len(set(x['id'] for x in SAMPLE['observations'])),7)
        self.assertEqual(f.merge({},SAMPLE['observations'],[None]*SAMPLE['held']),SAMPLE)
    def test_revisions(self):
        self.assertEqual(f.merge(SAMPLE,[ONE],[])['revisions'],[])
        new=dict(ONE,sha256='a'*64,year_after_charges_tax_pct=0)
        self.assertEqual(f.merge(SAMPLE,[new],[])['revisions'][0]['former'],ONE)
        for batch in ([],[ONE,ONE],[dict(ONE,period='2026-10-12')],[dict(ONE,publication_date='2030-06-30')],[dict(ONE,year_after_charges_tax_pct=101)]):
            with self.assertRaises(ValueError):f.merge(SAMPLE,batch,[])
    def test_register(self):
        def api(path):
            u=urlsplit(path);q=parse_qs(u.query)
            if u.path=='/offers':
                self.assertEqual(q['managed-fund-subtype'],['kiwisaver'])
                n=q['page'][0]
                return dict(totalResults='2',searchResults=[dict(offerNumber='OFR'+n,offerName='Example',participantName='Test')])
            if u.path.endswith('/funds'):return dict(totalResults=1,funds=[dict(fundNumber='FND'+u.path.split('/')[2][-1])])
            return dict(fundNumber=path.split('/')[-1],fundName='Sample',fundReportingDate='2025-06-30',fundStatus='open',
                        fundLastUpdated='2025-08-05T15:00:00Z',pastYearReturnNet=-0.8,averageFiveYearReturnNet=None,frontEndURL='https://disclose-register.companiesoffice.govt.nz/example')
        rows,issues=f.register_updates(api)
        self.assertFalse(issues);self.assertEqual(len(rows),2)
        self.assertIsNone(rows[0]['publication_date']);self.assertIsNone(rows[0]['five_year_pa_after_charges_tax_pct'])
        self.assertEqual(rows[1]['year_after_charges_tax_pct'],-0.8)
        with self.assertRaises(ValueError):f.pages(lambda p:dict(totalResults=1,results=[]),'/test',{},['results'])
    def test_document(self):
        text='Demo Fund For the quarter ended 30 June 2025 first made publicly available on 18 July 2025 Average over past 5 years Past year Annual return (after deductions for charges and tax) 1.25% -0.02%'
        with patch.object(f.pypdf,'PdfReader') as reader:
            page=Mock();reader.return_value.pages=[page]
            page.extract_text.return_value=text
            self.assertEqual(f.extract_qfu(b'','Demo','Fund')['year_after_charges_tax_pct'],-.02)
            for bad in [text*2,text.replace('charges and tax','charges'),text.replace('Demo','Test'),'']:
                page.extract_text.return_value=bad
                with self.assertRaises(ValueError):f.extract_qfu(b'','Demo','Fund')
if __name__=='__main__':unittest.main()
