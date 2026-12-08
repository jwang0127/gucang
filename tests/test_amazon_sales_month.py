import csv
from datetime import date, datetime
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'platform' / 'engine'))
import amazon


class SalesMonthTest(unittest.TestCase):
    def read_order(self, stamp, month):
        header = amazon.CFG['sales_fields']
        record = dict.fromkeys(header, '')
        record.update({'amazon-order-id': 'A', 'sku': 'SKU', 'sales-channel': 'Amazon.com',
                       'currency': 'USD', 'purchase-date': stamp})
        with TemporaryDirectory() as work:
            path = Path(work) / 'orders.txt'
            with path.open('w', encoding='utf8', newline='') as target:
                writer = csv.DictWriter(target, fieldnames=header, delimiter='\t')
                writer.writeheader()
                writer.writerow(record)
            return amazon.sales_report(path, month)

    def test_pacific_month_end_for_standard_and_daylight_time(self):
        for stamp, month, local in [
            ('2026-12-01T07:59:42+00:00', date(2026, 11, 1), datetime(2026, 11, 30, 23, 59, 42)),
            ('2026-08-01T06:59:59Z', date(2026, 7, 1), datetime(2026, 7, 31, 23, 59, 59)),
        ]:
            with self.subTest(stamp=stamp):
                fields, orders, _, _ = self.read_order(stamp, month)
                self.assertIn(amazon.SALES_LOCAL_TIME, fields)
                self.assertEqual(orders[0]['purchase-date'], stamp)
                self.assertEqual(orders[0][amazon.SALES_LOCAL_TIME], local)

    def test_local_midnight_belongs_to_next_month(self):
        _, current, history, _ = self.read_order('2026-12-01T08:00:00Z', date(2026, 11, 1))
        self.assertEqual(current, [])
        self.assertEqual(len(history), 1)

    def test_timezone_free_local_dates_keep_their_day(self):
        fields, orders, _, _ = self.read_order('2026-11-01 00:01:00', date(2026, 11, 1))
        self.assertNotIn(amazon.SALES_LOCAL_TIME, fields)
        self.assertEqual(len(orders), 1)
