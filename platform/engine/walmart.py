"""Rebuild the SKU and adjustment pivots for one Walmart payout."""
import csv
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

SKU = 'Partner Item ID'
TYPE = 'Transaction Type'
DESC = 'Adjustment Description'
ORDER = 'Walmart.com Order #'
QTY, TENDER, GROSS, REFUND, NET, PAY, COMM, TAX = MEASURES = [
    'Shipped Qty', 'Total tender to / from customer', 'Gross Sales Revenue',
    'Refunded Retail Sales', 'Net Sale', 'Payable to Partner from Sale',
    'Commission from Sale', 'Total NET Tax Collected']
SOURCE = '来源文件'
ZERO = Decimal(0)


def amount(value):
    try:
        number = Decimal(str(value or 0).replace(',', ''))
        if not number.is_finite():
            raise InvalidOperation
        return number
    except InvalidOperation:
        raise ValueError('金额或数量格式错误：' + str(value)) from None


def payout_date(path):
    match = re.search(r'(?:^|_)MP_(\d{8})(?:_|\.)', path.name, re.I)
    if not match:
        raise ValueError('请保留原始文件名中的 MP_月日年份：' + path.name)
    return datetime.strptime(match[1], '%m%d%Y').date()


def statement_image(path):
    page = PdfReader(str(path)).pages[0]
    objects = page['/Resources'].get('/XObject', {})
    for obj in objects.get_object().values() if objects else ():
        obj = obj.get_object()
        if obj.get('/Subtype') == '/Image' and obj.get('/Filter') == '/DCTDecode':
            return obj.get_data()
    raise ValueError('该 PDF 缺少可识别的结算单扫描图，请在页面填写三个 PDF 金额。')


def read_csv(path):
    with path.open(encoding='utf-8-sig', newline='') as stream:
        reader = csv.DictReader(stream)
        fields = reader.fieldnames or []
        if len(set(fields)) != len(fields):
            raise ValueError('CSV 含有重复列名：' + path.name)
        rows = [dict(r, 源行号=i) for i,r in enumerate(reader,2) if r.get(TYPE)]
    if not rows:
        raise ValueError('CSV 缺少交易记录：' + path.name)
    return fields, rows


def wide(path):
    fields, rows = read_csv(path)
    required = {ORDER, SKU, TYPE, DESC, *MEASURES} - {NET}
    missing = required.difference(fields)
    if missing:
        raise ValueError('本期请选择标准版 reconciliationreport.csv（订单横表），缺少：' + '、'.join(sorted(missing)))
    for r in rows:
        for field in required.intersection(MEASURES):
            r[field] = amount(r[field]) if r[field] else None
        r[NET] = (r[GROSS] or ZERO) + (r[REFUND] or ZERO)
        r[SOURCE] = path.name
    return fields, rows


def prior_adjustments(path, opening):
    fields, rows = read_csv(path)
    if 'Amount Type' not in fields:
        _, rows = wide(path)
        if any(r[TYPE] != 'ADJMNT' for r in rows):
            raise ValueError('上期含销售或退款，不能整表作为本期调整；请移除补充文件，按期初余额单列核对。')
    else:
        summary = [r for r in rows if r[TYPE] == 'PaymentSummary']
        if len(summary) != 1 or amount(summary[0]['Total Payable']) != opening:
            raise ValueError('上期 CSV 的 Total Payable 与本期 PDF 的期初余额不符。')
        items = [r for r in rows if r[TYPE] != 'PaymentSummary']
        converted = []
        for r in items:
            if r[TYPE] != 'Service Fee' or r['Amount Type'] != 'Item Fees' or not r['Partner Item Id'] or not r['Customer Order #']:
                raise ValueError('上期含其他交易，不能将全部余额分摊给 SKU；请移除补充文件，按期初余额单列核对。')
            mapping = {ORDER:'Customer Order #', 'Walmart.com Order Line #':'Customer Order line #',
                       'Walmart.com PO #':'Purchase Order #', 'Walmart.com P.O. Line #':'Purchase Order line #',
                       SKU:'Partner Item Id', 'Partner GTIN':'Partner GTIN', 'Partner Item name':'Partner Item Name',
                       'Transaction Date Time':'Transaction Posted Timestamp', DESC:'Transaction Description',
                       'Ship to state':'Ship to State', 'Ship to city':'Ship to City', 'Zip code':'Ship to Zipcode',
                       'Product tax code':'Product Tax Code', 'Fulfillment Type':'Fulfillment Type',
                       'Contract Category':'Contract Category', 'Product Type':'Product Type', 'Ship to country':'Ship to country'}
            item = {k:r.get(v) for k,v in mapping.items()}
            item.update(dict.fromkeys(MEASURES, ZERO))
            item.update({TYPE:'ADJMNT', PAY:amount(r['Amount']), QTY:None, SOURCE:path.name, "源行号":r["源行号"]})
            converted.append(item)
        rows = converted
    if not rows or sum(r[PAY] or ZERO for r in rows) != opening:
        raise ValueError('上期调整合计与 PDF 期初余额不符。')
    return rows


def generate(files, controls, dest):
    # Reuse the site's native Excel pivot writer, also bundled for offline use.
    from browser_jobs import pivot, sheet
    current, pdf = files['csv'], files['pdf']
    date = payout_date(current)
    if payout_date(pdf) != date:
        raise ValueError('本期 CSV 与 PDF 的付款日期不同。')
    opening, reserve, paid = [amount(controls[k]) for k in ('opening','reserve','paid')]
    fields, rows = wide(current)
    current_net = sum(r[PAY] or ZERO for r in rows)
    prior = files.get('prior')
    if prior:
        if opening >= 0 or payout_date(prior) >= date:
            raise ValueError('请选择形成负数期初余额的上期 CSV。')
        rows.extend(prior_adjustments(prior, opening))
    estimated = current_net + opening + reserve
    difference = max(estimated, ZERO) - paid
    wb = Workbook()
    ws = wb.active
    ws.title = '汇总'
    cols = [*fields, SOURCE, "源行号", NET]
    detail = sheet(wb, '结算明细', cols, ([r.get(k) for k in cols] for r in rows))
    pivot(wb, ws, '按 SKU 汇总', detail, SKU, MEASURES, [TYPE], cache_id=1)
    captions = ['SKU','数量','含税收入','不含税销售','不含税退款','不含税净销售','平台打款收入','佣金','代扣代缴税']
    for j, caption in enumerate(captions,1):
        ws.cell(4,j,caption)
    top = ws.max_row + 4
    if any(r[TYPE] == 'ADJMNT' for r in rows):
        pivot(wb, ws, '调整明细', detail, [SKU,DESC], [m for m in MEASURES if m != NET],
              [TYPE], {TYPE:'ADJMNT'}, origin=(top,1), cache_id=2)
        adjustments = [r for r in rows if r[TYPE] == 'ADJMNT']
        with_qty = {(r[SKU],r[DESC]) for r in adjustments if r[QTY] is not None}
        for line in range(top+5,ws.max_row+1):
            key = (ws.cell(line,1).value,ws.cell(line,2).value)
            if key not in with_qty and (key[0] != '总计' or not with_qty):
                ws.cell(line,3).value = None
    else:
        ws.cell(top,1,'本期无 ADJMNT 调整')
    # Excel stores calculated pivot fields after the source fields. The visible
    # totals above are cached so other spreadsheet viewers can read them too.
    detail.delete_cols(len(cols))
    detail.auto_filter.ref = detail.dimensions
    for table in ws._pivots:
        cache = table.cache
        calc = cache.cacheFields[-1]
        calc.databaseField = False
        calc.formula = "'Gross Sales Revenue'+'Refunded Retail Sales'"
        calc.sharedItems = None
        cache.cacheSource.worksheetSource.ref = detail.dimensions
        for record in cache.records.r:
            record._fields.pop()
    for i in range(1,10):
        ws.column_dimensions[get_column_letter(i)].width = 32 if i != 2 else 38
    audit = [
        ['本期交易净额', current_net, current.name],
        ['期初余额', opening, pdf.name],
        ['其中已归入 SKU 的上期调整', opening if prior else ZERO, prior.name if prior else '未分摊到 SKU'],
        ['备用金变动', reserve, pdf.name],
        ['可结算余额', estimated, '本期交易净额 + 期初余额 + 备用金变动'],
        ['预计付款', max(estimated,ZERO), '余额为负时，本期付款为零'],
        ['结转期末余额', min(estimated,ZERO), '负数结转下期'],
        ['结算单付款金额', paid, pdf.name],
        ['预计付款减结算单付款', difference, '一致' if difference == 0 else '有差额，请复核结算单其他活动和回款等待'],
    ]
    sheet(wb,'打款核对',['项目','金额（USD）','依据'],audit)
    path = dest / ('Walmart'+date.strftime('%Y.%m.%d')+'_月结.xlsx')
    wb.save(path)
    pending = opening != ZERO and not prior
    status = '付款核对一致' if not difference else '付款差额 '+format(difference,'.2f')
    if pending:
        status += '，期初余额单列、未分摊至 SKU'
    return {'file':str(path),'month':date.strftime('%Y-%m'),'orderIds':list(dict.fromkeys(r[ORDER] for r in rows if r[ORDER])),
            'summary':date.isoformat()+' · '+str(len(rows))+' 行明细 · '+status,
            'total':format(estimated,'.2f'),'review':int(bool(difference)) + int(pending)}

