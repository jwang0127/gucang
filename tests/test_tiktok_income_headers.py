from pathlib import Path
import sys
import unittest

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'platform' / 'engine'))
import tiktok
from sku_order import sku_rank, mic_variant


class IncomeHeadersTest(unittest.TestCase):
    def test_sku_order_and_microphones(self):
        expected = ['T2','R1','S1','X1','C1','A2','Q1-MIC-1','Q1-MIC-2','待分配']
        self.assertEqual(sorted(reversed(expected),key=sku_rank),expected)
        self.assertIsNone(mic_variant('A2 MIC'))
        self.assertIsNone(mic_variant('MIC1','MIC2'))
        self.assertEqual(tiktok.identify('','Single Microphone','MIC1'),'A2单话筒')
        self.assertEqual(tiktok.identify('','双话筒','Q1-MIC-2'),'A2双话筒')

    def setUp(self):
        self.wb = Workbook()
        self.sheet = self.wb.active
        self.sheet.append(['Status', 'Payment ID', 'Currency', 'Transaction type',
                           'Order/Adjustment ID', 'Oversized package fee'])

    def tearDown(self):
        self.wb.close()

    def test_income_type_variants(self):
        for name in ('Transaction type', 'Transaction Type', 'Type', '交易类型',
                     '交易类型 / Type', '\ufeffTransaction\nType ', '类型'):
            with self.subTest(name=name):
                self.sheet['D1'] = name
                self.assertEqual(tiktok.transaction_type_column(self.sheet), 4)

    def test_ambiguous_or_missing_type_does_not_default_to_order(self):
        self.sheet['D1'] = 'Payment type'
        self.assertIsNone(tiktok.transaction_type_column(self.sheet))
        self.sheet['D1'] = 'Type'
        self.sheet['G1'] = 'Transaction type'
        self.assertIsNone(tiktok.transaction_type_column(self.sheet))
        for raw in (None, '', ' ', '/', '-', 'N/A'):
            self.assertEqual(tiktok.transaction_type(raw), tiktok.UNKNOWN_TYPE)
        self.assertEqual(tiktok.transaction_type('Logistics reimbursement'), 'Logistics reimbursement')

    def test_oversized_fee_is_one_shipping_component(self):
        for name in ('Oversized package fee', 'Oversize package fee', '超大包裹费'):
            with self.subTest(name=name):
                self.sheet['F1'] = name
                cols = tiktok.columns(self.sheet)
                matches = [(tiktok.find(cols, k), label) for k, label in tiktok.SHIP.items()
                           if tiktok.find(cols, k)]
                self.assertEqual(matches, [(6, '明列超大件费')])
