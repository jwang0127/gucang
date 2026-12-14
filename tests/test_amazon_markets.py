import csv
from datetime import date
from decimal import Decimal
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'platform' / 'engine'))
import amazon
import amazon_market as market


class MarketTest(unittest.TestCase):
    def setUp(self):
        work = TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.path = Path(work.name) / 'statement.csv'

    def statement(self, currency, marketplace, kind='Refund'):
        header = [f for f in amazon.FIELDS if f != 'account type']
        row = dict.fromkeys(header, '')
        row.update({'date/time':'Nov 1, 2026 12:10:25 p.m. PST', 'type':kind,
                    'marketplace':marketplace, 'product sales':'-100.00', 'total':'-100.00'})
        with self.path.open('w', encoding='utf8', newline='') as target:
            writer = csv.writer(target)
            writer.writerow(['All amounts in '+currency])
            writer.writerow(header)
            writer.writerow(row.values())

    def test_refund_only(self):
        self.statement('CAD','Amazon.ca')
        with patch.dict(amazon.CFG, mode='amazon-ca'):
            _,rows,month = amazon.transactions(self.path)
            self.assertEqual(month,date(2026,11,1))
            self.assertEqual(rows[0]['type'],'Refund')
            self.assertEqual(rows[0]['product sales'],Decimal('-100'))
            self.assertEqual(rows[0]['account type'],'')

    def test_reject_wrong_currency_and_market(self):
        with patch.dict(amazon.CFG, mode='amazon-ca'):
            for currency,domain in [('CAD','Amazon.com'),('MXN','Amazon.ca')]:
                self.statement(currency,domain)
                with self.assertRaises(ValueError):
                    amazon.transactions(self.path)

    def test_mexican_dialect(self):
        self.assertEqual(amazon.posted_date('31 dic 2026 5:56:47 a.m. GMT-7'),date(2026,12,31))
        self.assertEqual(market.currency('Todos los importes en MXN, a menos que se especifique'),'MXN')
        self.assertEqual(market.columns(['fecha/hora','tarifas fba','Estado de la transacción'],amazon.FIELDS),
                         ['date/time','fba fees','Transaction Status'])
        row={'type':'Pedido','Transaction Status':'Diferido','fulfillment':'Amazon'}
        market.normalize(row)
        self.assertEqual((row['type'], row['Transaction Status']),('Order','Deferred'))

    def test_mixed_orders(self):
        fields = amazon.CFG['sales_fields']
        with self.path.open('w', encoding='utf8', newline='') as target:
            writer=csv.DictWriter(target,fieldnames=fields)
            writer.writeheader()
            for site,currency,domain in market.MARKETS.values():
                writer.writerow({'amazon-order-id':site,'sales-channel':domain,'currency':currency,
                                 'sku':'Test','purchase-date':'2026-11-10T10:00:00Z'})
        for mode,(site,_,_) in market.MARKETS.items():
            with patch.dict(amazon.CFG, mode=mode):
                _,orders,history,_=amazon.sales_report(self.path,date(2026,11,1))
                self.assertEqual([r['amazon-order-id'] for r in orders],[site])
                self.assertEqual(history,orders)
