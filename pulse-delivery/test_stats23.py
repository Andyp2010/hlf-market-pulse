"""Offline regression checks for Stats NZ edition discovery and selectors."""
import json
import unittest

import stats23 as stats


DAY = '2026-12-21'
GDP = 'gross-domestic-product-september-2026-quarter'
SPI = 'selected-price-indexes-november-2026'
GDP_PAGE = stats.HOST + '/information-releases/' + GDP + '/'
SPI_PAGE = stats.HOST + '/information-releases/' + SPI + '/'
GDP_FILE = stats.HOST + '/files/' + GDP + '.csv'
SPI_FILE = stats.HOST + '/files/' + SPI + '.csv'
HEADER = 'Series_reference,Period,Data_value,Suppressed,Status,UNITS,Magnitude\r\n'


def gdp_csv(march=71449):
    values = [('2025.12', 71000), ('2026.03', march), ('2026.06', 71449), ('2026.09', 71688)]
    return (HEADER + 'SNEQ.SG00RAC00B01,2026.09,80000,,F,Dollars,6\n' + ''.join(
        f'SNEQ.SG01RSC00B01,{p},{v},,R,Dollars,6\n' for p, v in reversed(values))).encode()


def rent_csv():
    # Synthetic national levels, two gapped calendar series plus a regional decoy.
    data = HEADER + 'CPIM.SE2041F,2026.11,9999,,F,Index,0\n'
    for code, base, last, now in [('S',1000,1000,1001), ('F',1000,998,1007)]:
        for p, v in [('2025.11',base), ('2026.1',last), ('2026.11',now)]:
            data += f'CPIM.SE9041{code},{p},{v},,F,Index,0\n'
    return data.encode('utf-8-sig')


def page(slug, pub):
    return json.dumps(dict(PageDate=pub+' 10:45:00', DocumentLink='/files/'+slug+'.csv')).replace('/', '\\/').encode()


def table(title, published, rows):
    return (f'<h1>{title}</h1><div>{published}, 10:45am</div><table>' +
            ''.join('<tr>' + ''.join('<td>'+cell+'</td>' for cell in row) + '</tr>' for row in rows) +
            '</table>').encode()


RENT_HTML = table('Selected price indexes: November 2026', '18 December 2026', [
    ('Group', 'Monthly percentage change', 'Annual percentage change'),
    ('Food group', '0.5', '3.2'),
    ('Stock measure of rental property', '0.1', '0.1'),
    ('Flow measure of rental property', '0.9', '0.7')])
GDP_HTML = table('Gross domestic product: September 2026 quarter', '17 December 2026', [
    ('Quarter','Quarterly growth (%)','Annual growth (%)'),
    ('Jun 2026', '0', '1.5'),
    ('Sep 2026', '0.3', '1.7')])


class StatsTest(unittest.TestCase):
    def test_production_growth_and_historical_revision(self):
        sources = {GDP_PAGE:page(GDP,'2026-12-17'), GDP_FILE:gdp_csv()}
        result = stats.fetch('gdp', DAY, sources.__getitem__)['gdp']
        self.assertEqual(result['history']['2026-09'], 0.3)
        self.assertEqual(result['history']['2026-06'], 0)
        self.assertEqual(result['publication_date'], '2026-12-17')
        self.assertEqual(result['raw'], sources[GDP_FILE])
        sources[GDP_FILE] = gdp_csv(71306)
        self.assertEqual(stats.fetch('gdp', DAY, sources.__getitem__)['gdp']['history']['2026-06'], 0.2)

    def test_new_year_previous_release_and_different_rental_measures(self):
        sources = {SPI_PAGE:page(SPI,'2026-12-18'), SPI_FILE:rent_csv()}
        result = stats.fetch('rent', '2027-01-04', sources.__getitem__)
        self.assertEqual(result['stock']['history'], {'2026-11': 0.1})
        self.assertEqual(result['flow']['history'], {'2026-11': 0.7})
        self.assertEqual(result['flow']['monthly'], {'2026-11': 0.9})
        self.assertEqual(result['stock']['url'], SPI_FILE)
        self.assertEqual(result['flow']['publication_date'], '2026-12-18')

    def test_new_release_discovery_corrections_and_host(self):
        slug = 'selected-price-indexes-december-2026'
        url = stats.HOST + '/files/' + slug + '-corrected.csv'
        markup = f'<a href="https://example.com/{slug}-corrected.csv"></a><a href="/files/{slug}.csv"></a><a href="{url}"></a>'
        data = rent_csv().replace(b'.11,', b'.12,').replace(b'.1,', b'.11,')
        sources = {SPI_PAGE.replace(SPI,slug):markup.encode(), url:data}
        result = stats.fetch('rent', '2027-01-19', sources.__getitem__)
        self.assertEqual(result['stock']['history'], {'2026-12': 0.1})
        self.assertEqual(result['flow']['url'], url)
        self.assertIsNone(result['flow']['publication_date'])

    def test_table_fallback_reads_right_column_and_revisions(self):
        sources = {GDP_PAGE:GDP_HTML, SPI_PAGE:RENT_HTML}
        result = stats.fetch('gdp', DAY, sources.__getitem__)['gdp']
        self.assertEqual(result['history'], {'2026-06':0., '2026-09':0.3})
        self.assertEqual(result['publication_date'], '2026-12-17')
        rent = stats.fetch('rent', DAY, sources.__getitem__)
        self.assertEqual(rent['flow']['history'], {'2026-11':0.7})
        self.assertEqual(rent['flow']['monthly'], {'2026-11':0.9})
        self.assertEqual(rent['stock']['url'], SPI_PAGE)

    def test_ignore_unreleased_edition_and_incomplete_pairs(self):
        for body in [RENT_HTML.replace(b'18 December', b'28 December'),
                     RENT_HTML.replace(b'Flow measure', b'Other measure'),
                     RENT_HTML.replace(b'0.9', b'..')]:
            with self.subTest(body=body), self.assertRaises(ValueError):
                stats.fetch('rent', DAY, {SPI_PAGE:body}.__getitem__)

    def test_reject_wrong_units_duplicate_missing_and_nonfinite_values(self):
        bad = [rent_csv().replace(b'Index',b'Dollars'), rent_csv().replace(b'1001',b'NaN'),
               rent_csv().replace(b'1007,',b'1007,Y'), rent_csv().replace(b'2026.1,',b'2026.09,'),
               rent_csv().replace(b'2025.11,',b'2025.10,'),rent_csv().replace(b'2026.1,',b'2026.11,')]
        for csv in bad:
            with self.subTest(csv=csv), self.assertRaises(ValueError):
                stats.fetch('rent',DAY,{SPI_PAGE:page(SPI,'2026-12-18'), SPI_FILE:csv}.__getitem__)

    def test_edition_table_csv_disagreement(self):
        sources = {GDP_PAGE:GDP_HTML + f'<a href="{GDP_FILE}"></a>'.encode(),
                   GDP_FILE:gdp_csv().replace(b'71688',b'78999')}
        with self.assertRaisesRegex(ValueError,'disagree'):
            stats.fetch('gdp',DAY,sources.__getitem__)

    def test_related_news_dates_ignored(self):
        html = json.dumps([{'PageLink':'/news/','PageDate':'2026-12-20'},
                           {'PageLink':GDP_PAGE,'PageDate':'2026-12-17 10:45:00',
                            'DocumentLink':GDP_FILE}]).encode()
        sources = {GDP_PAGE:html,GDP_FILE:gdp_csv()}
        self.assertEqual(stats.fetch('gdp', DAY, sources.__getitem__)['gdp']['publication_date'], '2026-12-17')

    def test_no_date_invention_with_javascript_shell(self):
        url = stats.HOST + '/assets/Uploads/Gross-domestic-product/Gross-domestic-product-September-2026-quarter/Download-data/' + GDP + '.csv'
        result = stats.fetch('gdp', DAY, {GDP_PAGE:b'<html></html>',url:gdp_csv()}.__getitem__)['gdp']
        self.assertIsNone(result['publication_date'])
        self.assertEqual(result['url'], url)


if __name__ == '__main__':
    unittest.main()
