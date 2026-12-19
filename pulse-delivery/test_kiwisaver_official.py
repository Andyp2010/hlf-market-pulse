"""No live credentials or real performance data used here."""
from datetime import date
import unittest
from unittest.mock import patch
import kiwisaver_official as k

class GovernmentFeed(unittest.TestCase):
    def setUp(self):
        self.row=dict(fundNumber='FND1',fundName='Fund',fundStatus='open',fundStartDate='2010-09-01',
                      fundReportingDate='2026-09-30',fundLastUpdated='2026-10-14T01:00:00Z',
                      pastYearReturnNet=-3.5,averageFiveYearReturnNet=0,averageFiveYearReturnGrossTax=6.7)
        self.data={'providers':[{'name':'Manager Limited','key':'example.test'}]}
        self.api={'/offers':dict(searchResults=[dict(offerNumber='OFR10',status='open')],totalResults='1'),
                  '/offer/OFR10':dict(offerNumber='OFR10',offerSchemeManager='Manager Ltd',offerSchemeType='managedFund',
                                      offerSchemeNumber='SCH1',funds=dict(totalResults=1)),
                  '/scheme/SCH1':dict(schemeNumber='SCH1',schemeName='Sample',schemeSubType='kiwiSaver'),
                  '/offer/OFR10/funds':dict(items=[dict(fundNumber='FND1')],totalResults=1),'/fund/FND1':self.row}
    def run_import(self):
        with patch.object(k,'api',lambda path,**params:self.api[path]),patch.object(k,'TODAY',date(2026,12,19)):
            return k.add_returns(dict(self.data,funds=[]))['funds'][0]
    def test_rates(self):
        self.assertEqual(self.run_import()['one'],-3.5)
        self.assertEqual(self.run_import()['five'],0)
        self.row['fundStartDate']='2023-10-01'
        self.assertIsNone(self.run_import()['five'])
        self.row['fundReportingDate']='2025-12-31'
        self.assertIsNone(self.run_import()['one'])
    def test_wrong_scheme(self):
        self.api['/scheme/SCH1']['schemeSubType']='superannuation'
        with self.assertRaises(ValueError):
            self.run_import()
    def test_identity(self):
        self.api['/offer/OFR10']['offerSchemeManager']='Unmatched'
        with self.assertRaises(ValueError):
            self.run_import()
    def test_truncated(self):
        self.api['/offer/OFR10']['funds']['totalResults']=2
        with self.assertRaises(ValueError):
            self.run_import()
    def test_wrong_filing(self):
        self.row['fundNumber']='FND3'
        with self.assertRaises(ValueError):
            self.run_import()
if __name__=='__main__':
    unittest.main()
