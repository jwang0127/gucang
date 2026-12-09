"""Rebuild the SKU and adjustment pivots for one Walmart payout."""
import csv
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.pivot.table import Location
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


def wide(path, fields, rows):
    required = {ORDER, SKU, TYPE, DESC, *MEASURES} - {NET}
    missing = required.difference(fields)
    if missing:
        raise ValueError('无法识别本期 CSV 表头。标准版缺少：' + '、'.join(sorted(missing)))
    for r in rows:
        for field in required.intersection(MEASURES):
            r[field] = amount(r[field]) if r[field] else None
        r[NET] = (r[GROSS] or ZERO) + (r[REFUND] or ZERO)
        r[SOURCE] = path.name
    return fields, rows


V1_COLUMNS = {
    ORDER:'Customer Order #', 'Walmart.com Order Line #':'Customer Order line #',
    'Walmart.com PO #':'Purchase Order #', 'Walmart.com P.O. Line #':'Purchase Order line #',
    SKU:'Partner Item Id', 'Partner GTIN':'Partner GTIN', 'Partner Item name':'Partner Item Name',
    'Transaction Date Time':'Transaction Posted Timestamp', DESC:'Transaction Description',
    'Ship to state':'Ship to State', 'Ship to city':'Ship to City', 'Zip code':'Ship to Zipcode',
    'Product tax code':'Product Tax Code', 'Fulfillment Type':'Fulfillment Type',
    'Contract Category':'Contract Category', 'Product Type':'Product Type', 'Ship to country':'Ship to country',
}


def v1_transactions(path, fields, raw):
    required = {TYPE,'Transaction Key','Amount','Amount Type','Total Payable','Currency',
                'Ship Qty','Partner Item Id','Customer Order #','Customer Order line #'}
    if missing := required.difference(fields):
        raise ValueError('v1 明细缺少列：' + '、'.join(sorted(missing)))
    summaries = [r for r in raw if r[TYPE] == 'PaymentSummary']
    if len(summaries) != 1 or not summaries[0]['Total Payable'] or summaries[0]['Currency'] != 'USD':
        raise ValueError('v1 明细需要一条含美元 Total Payable 的 PaymentSummary。')
    groups = {}
    reserve = None
    for r in raw:
        kind, component, line = r[TYPE], r['Amount Type'], r['源行号']
        if kind == 'PaymentSummary':
            continue
        if not r['Amount']:
            raise ValueError(f'v1 第 {line} 行缺少 Amount。')
        value = amount(r['Amount'])
        if kind == 'Reserve':
            reserve = (reserve or ZERO) + value
            continue
        if kind == 'Service Fee':
            key = (kind,line)
        elif kind in ('Sale','Refund') and r['Transaction Key']:
            key = (kind,r['Transaction Key'],r['Customer Order #'],r['Customer Order line #'],
                   r.get('Purchase Order #'),r.get('Purchase Order line #'),r['Partner Item Id'])
        else:
            raise ValueError(f'v1 第 {line} 行交易类型或交易编号待核对：{kind}')
        if key not in groups:
            item = {k:r.get(v) for k,v in V1_COLUMNS.items()}
            item.update(dict.fromkeys(MEASURES,ZERO))
            item.update({TYPE:{'Sale':'SALE','Refund':'REFUNDED','Service Fee':'ADJMNT'}[kind],
                         QTY:None, SOURCE:path.name, '源行号':[], 'Transaction Key':r['Transaction Key']})
            if kind == 'Sale':
                item[DESC] = None
            groups[key] = item
        item = groups[key]
        item['源行号'].append(str(line))
        item[PAY] += value
        if kind == 'Service Fee':
            item['原费用类型'] = component
            continue
        if r['Ship Qty']:
            qty = amount(r['Ship Qty'])
            if item[QTY] is not None and item[QTY] != qty:
                raise ValueError(f'v1 第 {line} 行与同一交易其他行的数量不一致。')
            item[QTY] = qty
        label = component.casefold().strip()
        if label in ('product price','promo code'):
            item[GROSS if kind == 'Sale' else REFUND] += value
            item[TENDER] += value
        elif label in ('product tax','shipping tax','gift wrap tax'):
            item[TAX] += value
            item[TENDER] += value
        elif label in ('product tax withheld','shipping tax withheld','gift wrap tax withheld'):
            pass  # Already included in seller payable. It is not a second customer payment.
        elif label in ('commission on product','commission on shipping','commission on gift wrap'):
            item[COMM] -= value
        elif label in ('shipping','gift wrap'):
            item[TENDER] += value
        else:
            raise ValueError(f'v1 第 {line} 行金额类型待核对：{component}')
    rows = list(groups.values())
    for item in rows:
        item[NET] = item[GROSS] + item[REFUND]
        item['源行号'] = ', '.join(item['源行号'])
    columns = [*V1_COLUMNS,TYPE,'Transaction Key',*(k for k in MEASURES if k != NET)]
    return columns, rows, amount(summaries[0]['Total Payable']), reserve


def prior_adjustments(path, opening):
    fields, rows = read_csv(path)
    if 'Amount Type' not in fields:
        _, rows = wide(path, fields, rows)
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
            item = {k:r.get(v) for k,v in V1_COLUMNS.items()}
            item.update(dict.fromkeys(MEASURES, ZERO))
            item.update({TYPE:'ADJMNT', PAY:amount(r['Amount']), QTY:None, SOURCE:path.name, "源行号":r["源行号"]})
            converted.append(item)
        rows = converted
    if not rows or sum(r[PAY] or ZERO for r in rows) != opening:
        raise ValueError('上期调整合计与 PDF 期初余额不符。')
    return rows


CAPTIONS = ['', '', '含税收入', '不含税', '不含税', '不含税', '平台打款收入', '佣金', '代扣代缴税']
ALL_TYPES = '(全部)'


def summary_view(rows, dimensions, measures, kind, by_date):
    groups = {}
    def add(totals, item):
        for i, key in enumerate(measures):
            if item[key] is not None:
                totals[i] = (totals[i] or ZERO) + item[key]

    total = [None] * len(measures)
    # Source order breaks ties between transactions posted on the same day.
    def posted(item):
        try:
            return datetime.strptime(str(item.get('Transaction Date Time')), '%m/%d/%Y')
        except ValueError:
            return datetime.max
    selected = [item for item in rows if kind == ALL_TYPES or item[TYPE] == kind]
    for item in sorted(selected,key=posted) if by_date else selected:
        group = tuple(item.get(k) or '(空白)' for k in dimensions)
        totals = groups.setdefault(group,[None] * len(measures))
        add(totals,item)
        add(total,item)
    keys = list(groups) if by_date else sorted(groups)
    if dimensions and dimensions[0] == SKU:
        from sku_order import sku_rank
        keys.sort(key=lambda group: sku_rank(group[0]))
    def numbers(values):
        return [float(v) if v is not None else None for v in values]
    return {'rows':[[*key,*numbers(groups[key])] for key in keys],
            'total':['总计',*(['']*(len(dimensions)-1)),*numbers(total)]}


def summary_tables(wb, ws, detail, rows, reserve, selections, pivot):
    types = list(dict.fromkeys(r[TYPE] for r in rows))
    options = [ALL_TYPES,*types]
    default_top = types[0] if len(types) == 1 else ALL_TYPES
    defaults = [default_top,'ADJMNT' if 'ADJMNT' in types else default_top]
    selected = selections if selections is not None else defaults
    if len(selected) != 2 or any(value not in options for value in selected):
        raise ValueError('所选交易类型不在本期明细中。')
    note = ('本期退还' if reserve > 0 else '本期扣留') + format(abs(reserve),'.2f') + '备用金' if reserve else ''
    report = {'options':options,'selected':selected,'captions':CAPTIONS,'tables':[],'note':note}
    filter_row = 1
    for block, dimensions in enumerate(([SKU],[SKU,DESC])):
        measures = MEASURES if block == 0 else [m for m in MEASURES if m != NET]
        headers = ['行标签' if block == 0 else SKU,*dimensions[1:],
                   *['求和项:'+m for m in measures]]
        views = {kind:summary_view(rows,dimensions,measures,kind,block == 0) for kind in options}
        kind = selected[block]
        view = views[kind]
        report['tables'].append({'headers':headers,'views':views})
        first = filter_row+2
        last = first+len(view['rows'])+1
        if rows:
            stage = wb.create_sheet()
            pivot(wb,stage,'汇总',detail,dimensions,measures,[TYPE],
                  {} if kind == ALL_TYPES else {TYPE:kind},cache_id=block+1)
            table = stage._pivots.pop()
            # Preserve the pivot's cached group indices when reordering the visible rows.
            indices = {tuple(stage.cell(i,j).value or '(空白)' for j in range(1,len(dimensions)+1)):item
                       for i,item in enumerate(table.rowItems[:-1],6)}
            table.rowItems = [indices[tuple(r[:len(dimensions)])] for r in view['rows']] + [table.rowItems[-1]]
            table.location = Location(ref=f'A{first}:I{last}',firstHeaderRow=0,firstDataRow=1,
                                      firstDataCol=len(dimensions),rowPageCount=1,colPageCount=1)
            table.pivotTableStyleInfo.name = 'PivotStyleLight16'
            for field,measure in zip(table.dataFields,measures):
                field.name = '求和项:'+measure
                field.numFmtId = 1 if measure == QTY else 43
            ws.add_pivot(table)
            wb.remove(stage)
        ws.cell(filter_row,1,TYPE)
        ws.cell(filter_row,2,kind).fill = PatternFill('solid',fgColor='FFFF00' if block else 'DAE3F3')
        if block == 0:
            for j,v in enumerate(CAPTIONS,1):
                if v:
                    ws.cell(filter_row+1,j,v)
        for i,line in enumerate([headers,*view['rows'],view['total']],first):
            for j,value in enumerate(line,1):
                cell = ws.cell(i,j,value)
                if isinstance(value,str):
                    cell.data_type = 's'
                if i in (first,last):
                    cell.fill = PatternFill('solid',fgColor='E2EFDA' if j == (7 if block else 6) else 'D9E2F3')
                    cell.font = Font(name='Calibri',size=11,bold=True)
                if i == first:
                    cell.alignment = Alignment(wrap_text=True,vertical='center')
                elif j > len(dimensions):
                    cell.number_format = '#,##0' if j == len(dimensions)+1 else '#,##0.00;[Red](#,##0.00);"-"'
        ws.row_dimensions[first].height = 45
        # Leave room for all SKUs when a filter is cleared inside Excel.
        filter_row = max(last+4,first+len(views[ALL_TYPES]['rows'])+4)
    if note:
        ws.cell(last+1,4,note)
    for i,width in enumerate([19,18,19,18,18,17,21,22,20],1):
        ws.column_dimensions[get_column_letter(i)].width = width
    return report


def generate(files, controls, dest, progress=None, fee_accounts=None):
    # Reuse the site's native Excel pivot writer, also bundled for offline use.
    from browser_jobs import pivot, sheet
    current, pdf = files['csv'], files['pdf']
    date = payout_date(current)
    if payout_date(pdf) != date:
        raise ValueError('本期 CSV 与 PDF 的付款日期不同。')
    opening, reserve, paid = [amount(controls[k]) for k in ('opening','reserve','paid')]
    raw_fields, raw = read_csv(current)
    csv_payable = csv_reserve = None
    if 'Amount Type' in raw_fields:
        fields, rows, csv_payable, csv_reserve = v1_transactions(current, raw_fields, raw)
    else:
        fields, rows = wide(current, raw_fields, raw)
    current_net = sum(r[PAY] or ZERO for r in rows)
    prior = files.get('prior')
    if prior:
        if opening >= 0 or payout_date(prior) >= date:
            raise ValueError('请选择形成负数期初余额的上期 CSV。')
        rows.extend(prior_adjustments(prior, opening))
    estimated = current_net + opening + reserve
    difference = max(estimated, ZERO) - paid
    if progress:progress()
    wb = Workbook()
    ws = wb.active
    ws.title = '汇总'
    cols = [*fields, SOURCE, "源行号", NET]
    detail = sheet(wb, '结算明细', cols, ([r.get(k) for k in cols] for r in rows))
    report = summary_tables(wb,ws,detail,rows,reserve,controls.get('filters'),pivot)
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
    csv_issues = 0
    if csv_payable is not None:
        for label, reported, calculated in [('CSV Total Payable',csv_payable,estimated),
                                            ('CSV 备用金变动',csv_reserve,reserve)]:
            if reported is None:
                continue
            delta = reported - calculated
            audit.extend([[label,reported,current.name],[label+' 核对差额',delta,'一致' if not delta else '待核对']])
            csv_issues += int(bool(delta))
        sheet(wb,'v1 原始明细',['源行号',*raw_fields],
              ([r['源行号'],*(r[k] for k in raw_fields)] for r in raw))
    sheet(wb,'打款核对',['项目','金额（USD）','依据'],audit)
    if fee_accounts is not None:
        from fee_accounts import write_expenses
        expense = []
        for item in rows:
            source = f'{item[SOURCE]}!{item["源行号"]}'
            if item[COMM]:
                expense.append((COMM, item[COMM], 'USD', item[ORDER], source,
                                fee_accounts.match('Walmart', COMM, '佣金扣款')))
            if item[TYPE] == 'ADJMNT' and item[PAY]:
                original = item.get(DESC) or item.get('原费用类型') or '未说明的调整'
                evidence = (original + ' ' + (item.get('原费用类型') or '')).casefold()
                if re.search(r'return.*(?:shipping|freight)|(?:shipping|freight).*return|退货运费', evidence):
                    label = '退货运费'
                elif 'review accelerator' in evidence:
                    label = '评论加速器计划'
                else:
                    label = ''
                expense.append((original, -item[PAY], 'USD', item[ORDER], source,
                                fee_accounts.match('Walmart', original, label)))
        write_expenses(wb, fee_accounts, expense)
    path = dest / ('Walmart'+date.strftime('%Y.%m.%d')+'_月结.xlsx')
    from workbook_notes import walmart as add_notes
    add_notes(wb,files,date)
    wb.save(path)
    pending = opening != ZERO and not prior
    status = '付款核对一致' if not difference else '付款差额 '+format(difference,'.2f')
    if csv_issues:
        status += '，CSV 与结算单有差额'
    if pending:
        status += '，期初余额单列、未分摊至 SKU'
    return {'report':report,'file':str(path),'month':date.strftime('%Y-%m'),'orderIds':list(dict.fromkeys(r[ORDER] for r in rows if r[ORDER])),
            'summary':date.isoformat()+' · '+str(len(rows))+' 行明细 · '+status,
            'total':format(estimated,'.2f'),'review':int(bool(difference)) + int(pending) + csv_issues}

