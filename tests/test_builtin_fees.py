import json
from pathlib import Path
import sys
import unittest

browser = Path(__file__).resolve().parents[1] / 'app' / 'browser'
sys.path.insert(0, str(browser))
from fee_accounts import FeeAccounts


class BuiltinFeeTest(unittest.TestCase):
    def test_affiliate_account_excludes_historical_ads(self):
        chart = FeeAccounts()
        rows = {(n,rule[0]) for pairs in chart.details.values() for rule,n in pairs
                if rule[1]=='海外联盟分销佣金'}
        self.assertEqual(len(rows),42)
        self.assertEqual({code for n,code in rows},{'5601.32.11'})
        self.assertEqual(chart.match('Kickstarter','Jellop','平台佣金')[:2],('',''))
        self.assertEqual(chart.match('Kickstarter','平台佣金')[5],'已映射')
        self.assertEqual(chart.match('TikTok','联盟店铺广告佣金')[:2],('5601.32.11','海外联盟分销佣金'))

    def test_default_and_local_chart_are_distinct(self):
        chart = FeeAccounts()
        self.assertIn('内置', chart.name)
        account = chart.match('Amazon', '基于优惠券绩效的费用', summary_hint='优惠券绩效费')
        self.assertEqual(account[1:6], ('店铺大促工具', 'Amazon', '促销活动', '优惠券绩效费', '已映射'))
        self.assertEqual(chart.match('TikTok', '平台佣金')[2], 'TikTok')
        self.assertEqual(chart.match('TikTok', '平台佣金')[5], '已映射')
        self.assertEqual(chart.match('unknown', '平台佣金')[5], '底表无匹配')
        with self.assertRaises(FileNotFoundError):
            FeeAccounts(browser / 'missing-custom.xlsx')

    def test_public_lookup_tables_exclude_source_narratives(self):
        data = json.loads((browser / 'fee_rules.json').read_text('utf8'))
        self.assertEqual(set(data), {'version', 'rules', 'sources'})
        for rule in data['rules']:
            self.assertEqual(len(rule), 5)
        for line, index, summary, item in data['sources']:
            self.assertGreaterEqual(line, 14)
            self.assertTrue(0 <= index < len(data['rules']))
            for value in (summary, item):
                if value is not None:
                    self.assertRegex(value, r'^[0-9a-f]{64}$')
