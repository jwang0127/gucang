"""Map expense lines to the user-supplied Kingdee chart of accounts."""
from collections import defaultdict
from decimal import Decimal
from functools import lru_cache
from hashlib import sha256
import json
from pathlib import Path
import re
from unicodedata import normalize

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def key(value):
    return re.sub(r'[\W_]+', '', normalize('NFKC', str(value or '')).casefold())


HEADERS = (
    '金蝶编码（现有／建议）', '金蝶科目名称', '摘要', '调整后所属平台',
    '调整重分类科目', '调整重分类科目明细',
)
PLATFORMS = {key(p): p for p in (
    'Amazon', 'Amazon（MX）', 'TikTok', 'Walmart', 'Kickstarter',
    'Shopify（US）', 'Shopify（CA）', 'Shopify公摊', '公摊', '线下渠道',
)}
PLATFORMS.update(tk='TikTok', shopifyus='Shopify（US）', shopifyca='Shopify（CA）',
                 amazonus='Amazon')
COLUMNS = (3, 4, 24, 26, 27, 28)

# Only the original browser-cached workbook needs this approved correction.
# Any later upload with even one changed cell keeps its own D/E/AB/AC rules.
LEGACY_COUPON_CHART = 'd97ed33abd182c38dcd93a74de36953d179031f0434b87cda320519051af2512'


def historical_ad(*fields):
    return any('jellop' in key(field) for field in fields)


def lookup_id(label):
    # No voucher narrative or extracted item text is needed in the public build.
    return sha256(key(label).encode('utf8')).hexdigest()


class FeeAccounts:
    def __init__(self, path=None):
        self.details = defaultdict(set)
        self.summaries = defaultdict(set)
        self.items = defaultdict(set)
        self.tiktok_rows = {}
        self.coupon_migrated = False
        if path is None:
            self._load_builtin()
            return
        self.name = path.name
        digest = sha256(path.read_bytes()).hexdigest()
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = next((s for s in wb if tuple(key(s.cell(13, i+1).value) for i in COLUMNS)
                       == tuple(map(key, HEADERS))), None)
            if ws is None:
                raise ValueError('费用映射表第 13 行应包含 D/E/Y/AA/AB/AC 六个指定字段。')
            self.sheet = ws.title
            for number, row in enumerate(ws.iter_rows(min_row=14, max_col=29, values_only=True), 14):
                code, name, summary, platform, group, detail = (
                    str(row[i] if row[i] is not None else '').strip() for i in COLUMNS)
                if not platform or not (summary or detail):
                    continue
                platform = PLATFORMS.get(key(platform), platform)
                if (platform == 'Amazon' and detail == '展会费用'
                        and summary.endswith('结算账单-优惠券绩效费')
                        and digest == LEGACY_COUPON_CHART):
                    # Use the approved promotion account from the participation fee.
                    code, name, _, group, _ = next(
                        rule for rule, _ in self.items[platform, lookup_id('优惠券参与费')]
                        if rule[3] == '促销活动')
                    detail = '优惠券绩效费'
                    self.coupon_migrated = True
                # Historical Jellop postings also occur under ordinary platform
                # commission. Keep them in the source, never use them as rules.
                if historical_ad(name, summary, detail):
                    continue
                if name == '海外联盟分销佣金':
                    code = '5601.32.11'
                if platform == 'TikTok':
                    self.tiktok_rows[number] = (code, name, summary, platform, group, detail)
                rule = (code, name, platform, group, detail)
                if detail:
                    self.details[platform, key(detail)].add((rule, number))
                if summary:
                    self.summaries[platform, lookup_id(summary)].add((rule, number))
                    if '结算账单' in summary:
                        item = summary.split('结算账单', 1)[1].lstrip(' -－—')
                        item = re.sub(r'^(?:[ARTXCS]\d|HUB)\s+', '', item, flags=re.I)
                        self.items[platform, lookup_id(item)].add((rule, number))
        finally:
            wb.close()
        if not self.details and not self.summaries:
            raise ValueError('销售费用科目映射第 14 行起没有可用记录。')

    def _load_builtin(self):
        path = Path(__file__).with_name('fee_rules.json')
        data = json.loads(path.read_text(encoding='utf8'))
        self.name = '内置销售费用科目映射（' + data['version'] + '）'
        self.sheet = '销售费用科目映射'
        rules = [tuple(row) for row in data['rules']]
        for number, index, summary_id, item_id in data['sources']:
            rule = rules[index]
            platform, detail = rule[2], rule[4]
            if platform == 'TikTok':
                self.tiktok_rows[number] = (*rule[:2], '', *rule[2:])
            if detail:
                self.details[platform, key(detail)].add((rule, number))
            if summary_id:
                self.summaries[platform, summary_id].add((rule, number))
            if item_id:
                self.items[platform, item_id].add((rule, number))
        if not self.details or not self.summaries:
            raise ValueError('内置费用科目映射不完整，请刷新页面或选择自定义底表。')

    @lru_cache(maxsize=4096)
    def match(self, platform, original, detail='', summary_hint='', group='', summary=''):
        """Y identifies an expense, while the matched row supplies its final classification."""
        platform = PLATFORMS.get(key(platform), platform)
        if historical_ad(original, detail, summary_hint, summary):
            return ('', '', platform, '', '', '历史费用，不自动填充', '')
        description = lookup_id(summary or original)
        matches = self.summaries.get((platform, description), set())
        if not matches:
            item = lookup_id(summary_hint or original)
            matches = self.items.get((platform, item), set()) or self.summaries.get((platform, item), set())
        if not matches:
            matches = self.details.get((platform, key(detail or original)), set())
            if group:
                matches = {pair for pair in matches if key(pair[0][3]) == key(group)}
        if not matches:
            return ('', '', platform, '', '', '底表无匹配', '')
        row_numbers = sorted({number for rule, number in matches})
        matches = {rule for rule, number in matches}
        source = f'{self.sheet}!'+','.join(map(str, row_numbers))
        account = {(code, name, detail) for code, name, _, _, detail in matches}
        if len(account) != 1:
            return ('', '', platform, '', '', '底表有多个科目或明细', source)
        code, name, detail = account.pop()
        if self.coupon_migrated and platform == 'Amazon' and detail == '优惠券绩效费':
            source += '（旧版底表已按确认结果更正，科目同优惠券参与费）'
        groups = {rule[3] for rule in matches}
        group = next(iter(groups)) if len(groups) == 1 else ''
        pending = []
        if not code or not name:
            pending.append('底表缺科目编码或名称')
        if not detail:
            pending.append('底表缺 AC 明细')
        if len(groups) > 1:
            pending.append('底表 AB 上级分类待确认')
        return (code, name, platform, group, detail, '、'.join(pending) or '已映射', source)


FIELDS = ('科目编码', '科目名称', '所属平台（AA）', '重分类（AB）', '重分类明细（AC）',
          '映射状态', '底表依据')


def write_expenses(wb, accounts, entries):
    """Write signed expense lines and their totals by account and currency."""
    detail = wb.create_sheet('费用科目明细')
    detail.append(['账单原费用项目', '金额（支出为正）', '币种', '业务单号', '来源行', *FIELDS])
    totals = defaultdict(Decimal)
    pending = set()
    row_number = 1
    for original, amount, currency, reference, source, mapped in entries:
        if not amount:
            continue
        row_number += 1
        values = [original, amount, currency, reference, source, *mapped]
        detail.append(values)
        # Workbook inputs may contain literal text starting with "=".
        for index, val in enumerate(values, 1):
            if isinstance(val, str):
                detail.cell(row_number, index).data_type = 's'
        detail.cell(row_number, 2).number_format = '#,##0.00'
        code, name, platform, group, item, status, _ = mapped
        totals[platform, code, name, group, item, currency, status, original if not code else ''] += Decimal(str(amount))
        if status != '已映射':
            pending.add((platform, original, status))
    summary = wb.create_sheet('费用科目汇总')
    summary.append(['调整后所属平台', '科目编码', '科目名称', '重分类（AB）', '重分类明细（AC）',
                    '币种', '映射状态', '待核原费用项目', '金额（支出为正）'])
    for values, value in sorted(totals.items()):
        summary.append([*values, value])
        for cell in summary[summary.max_row][:-1]:
            cell.data_type = 's'
        summary.cell(summary.max_row, 9).number_format = '#,##0.00'
    summary.cell(1, 11, '科目来源')
    summary.cell(2, 11, accounts.name).data_type = 's'
    for ws, widths in ((detail, [34, 20, 10, 24, 34, 18, 31, 19, 23, 27, 32, 64]),
                       (summary, [20, 19, 31, 24, 27, 10, 32, 34, 20, 4, 40])):
        ws.freeze_panes = 'B2'
        ws.auto_filter.ref = f'A1:{get_column_letter(len(widths) if ws == detail else 9)}{ws.max_row}'
        for index, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(index)].width = width
        for cell in ws[1]:
            if cell.value:
                cell.fill = PatternFill('solid', fgColor='214D49')
                cell.font = Font(bold=True, color='FFFFFF')
    return len(pending)
