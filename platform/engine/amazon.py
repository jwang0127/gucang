"""Amazon monthly settlement importer for the accompanying Windows launcher."""
import argparse
import calendar
import csv
from collections import Counter, defaultdict
import hashlib
from functools import lru_cache
from zoneinfo import ZoneInfo
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
import io
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unicodedata

from openpyxl import load_workbook
from pdf_browser import read_summary as pdf_summary, reconcile as reconcile_pdf
import sop
import amazon_market as market


HERE = Path(__file__).resolve().parent
CFG = json.loads((HERE / '匹配规则.json').read_text(encoding='utf-8'))
FIELDS = CFG['fields']
MONEY = FIELDS[14:30]
MONTHS = {s.lower(): i for i, s in enumerate(calendar.month_abbr) if i}
ZERO = Decimal(0)
UNIT_PRICES = {'A1':'999.99', 'R1':'1299.99', 'X1':'499.99', 'T2':'799.00',
               'S1':'518.00', 'HUB':'399.99'}
KIT_PRICES = {'R1&T2&S1':'2759.99', 'R1&T2':'2098.00', 'R1&HUB':'1698.99'}


def kit_name(sku):
    name = re.sub(r'(?:-[A-Z0-9]+)*-(?:FBA|FBM)$', '', sop.compact(sku).upper())
    return name if name in KIT_PRICES else ''


def component_prices(profile, period, catalog, kits, manual=False):
    """Apply the current unit list even when a previous workbook used temporary prices."""
    supplied = profile.get('bundleRules', {})
    same_month = profile.get('bundleMonth') == period
    rules = {}
    for kit in dict.fromkeys(['R1&T2-S-FBM', *KIT_PRICES, *supplied, *kits]):
        parts = supplied.get(kit) or [[k, n, ''] for k, n in Counter(catalog.parts(kit)).items()]
        rules[kit] = []
        for sku, n, previous in parts:
            default = UNIT_PRICES.get(sku.upper()) or UNIT_PRICES.get(catalog.models.get(sku, ''))
            price = previous if same_month and previous and (manual or not default) else default
            rules[kit].append([sku, n, price or ''])
    return rules


def decimal_value(v):
    if v is None or v == '':
        return None
    try:
        n = Decimal(str(v).strip().replace(',', ''))
        if n.is_finite():
            return n
    except InvalidOperation:
        pass
    raise ValueError(f'无法读取数字「{v}」')


def read_delimited(path):
    data = path.read_bytes()
    encoding = 'utf-16' if data.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
    try:
        txt = data.decode(encoding)
    except UnicodeDecodeError:
        if encoding != 'utf-8-sig': raise
        txt = data.decode('gb18030')
    txt = txt.replace('\r\r\n','\r\n')
    return list(csv.reader(io.StringIO(txt, newline=''), delimiter='\t' if '\t' in txt.splitlines()[0] else ','))


def posted_date(v):
    mx = re.match(r'(\d{1,2})\s+([a-z]{3})\.?\s+(\d{4})',str(v),re.I)
    if mx and mx[2].lower() in market.MONTHS:
        return date(int(mx[3]), market.MONTHS.index(mx[2].lower())+1, int(mx[1]))
    match = re.match(r'([A-Za-z]{3})\s+(\d{1,2}),?\s+(\d{4})', str(v))
    if match and match[1].lower() in MONTHS:
        return date(int(match[3]), MONTHS[match[1].lower()], int(match[2]))
    try:
        return date.fromisoformat(str(v)[:10])
    except ValueError:
        raise ValueError(f'无法识别日期「{v}」') from None


SALES_LOCAL_TIME = '购买时间（美国太平洋时间）'


@lru_cache(maxsize=1)
def pacific_zone():
    # Ship the IANA zone with the offline browser engine as well as the desktop importer.
    with (HERE / 'Los_Angeles.tzif').open('rb') as source:
        return ZoneInfo.from_file(source, key='America/Los_Angeles')


def local_purchase_time(value):
    if isinstance(value, datetime):
        stamp = value
    else:
        try:
            stamp = datetime.fromisoformat(str(value).strip().replace('Z', '+00:00'))
        except ValueError:
            return None
    if stamp.tzinfo is not None:
        return stamp.astimezone(pacific_zone()).replace(tzinfo=None)
    return None


def transaction_rows(path):
    rows = read_delimited(path)
    site, currency, domain = market.MARKETS[CFG.get('mode','amazon')]
    header = next((i for i, row in enumerate(rows) if ('date/time' in row or 'fecha/hora' in row) and 'total' in row), None)
    if header is None:
        raise ValueError('找不到结算 CSV 的 date/time 和 total 表头')
    pre = rows[:header]
    if market.currency(' '.join(' '.join(r) for r in pre)) != currency:
        raise ValueError(f'{site} 站需要 {currency} 交易明细，请核对站点及币种')
    cols = market.columns(rows[header],FIELDS)
    required = set(FIELDS[:-2])
    if site != 'US':
        required.discard('account type')
    if required - set(cols) or len(set(cols)) != len(cols) or set(cols) - set(FIELDS):
        raise ValueError(f'结算表结构有变化。缺少 {sorted(required-set(cols))}；新增 {sorted(set(cols)-set(FIELDS))}；请核对表头。')
    result = []
    for line, row in enumerate(rows[header+1:], header+2):
        if not any(row):
            continue
        if len(row) != len(cols):
            raise ValueError(f'CSV 第 {line} 行列数不符')
        d = dict(zip(cols, row))
        market.normalize(d)
        if (d.get('marketplace') or '').strip().lower() not in ('',domain,'www.'+domain):
            raise ValueError(f'CSV 第 {line} 行属于其他站点，当前处理 {site} / {currency}。请分站点导出。')
        for key in ['quantity', *MONEY]:
            d[key] = decimal_value(d[key])
        if any(d[k] is not None and d[k]!=d[k].quantize(sop.CENT) for k in MONEY):
            raise ValueError(f'CSV 第 {line} 行金额超出 {currency} 分位精度')
        if d['quantity'] is not None and d['quantity'] != d['quantity'].to_integral_value():
            raise ValueError(f'CSV 第 {line} 行数量不是整数')
        if d['total'] is None or sum((d[k] or ZERO for k in MONEY[:-1]), ZERO) != d['total']:
            raise ValueError(f'CSV 第 {line} 行各金额之和与 total 不符')
        d['_源行']=line
        result.append(d)
    return pre,result


def transactions(path):
    pre,result=transaction_rows(path)
    periods = {posted_date(d['date/time']).replace(day=1) for d in result}
    if len(periods) != 1:
        raise ValueError('请选择单个自然月且含有交易记录的 CSV')
    return pre, result, periods.pop()


def compare_history(archive, current, month, note):
    _, history = transaction_rows(archive)
    def signature(row):
        return (row['date/time'],row['type'],row['order id'],sop.compact(row['sku']),
                row['account type'],row['quantity'],*(row[k] or ZERO for k in MONEY))
    local, past = defaultdict(list), defaultdict(list)
    related = {(sop.return_base(r['order id']),sop.compact(r['sku'])) for r in current
               if r['type'] in ('Order','Refund') and r['order id'] and r['sku']}
    report=[]
    def append(label,a,b):
        r=a or b
        report.append([label,a['_源行'] if a else None,b['_源行'] if b else None,
                       r['date/time'],r['type'],r['order id'],r['sku'],r['total'],
                       a.get('Transaction Status') if a else None,b.get('Transaction Status') if b else None,
                       a.get('settlement id') if a else None,b.get('settlement id') if b else None,
                       a.get('Transaction Release Date') if a else None,b.get('Transaction Release Date') if b else None])
    for r in current:
        local[signature(r)].append(r)
    for r in history:
        if posted_date(r['date/time']).replace(day=1)==month:
            past[signature(r)].append(r)
        elif r['type'] in ('Order','Refund') and (sop.return_base(r['order id']),sop.compact(r['sku'])) in related:
            append('跨月同单同 SKU',None,r)
    if not past:
        note('历史核对',None,archive.name,'历史文件没有本月交易，未作本月逐行比较。')
        return report
    unmatched=0
    for key in dict.fromkeys([*local,*past]):
        aa,bb=local[key],past[key]
        if len(aa)==len(bb)==1:
            a,b=aa[0],bb[0]
            changed=any(a.get(k)!=b.get(k) for k in ('Transaction Status','settlement id','Transaction Release Date'))
            append('状态或结算信息有更新' if changed else '金额及结算信息一致',a,b)
        else:
            label='同键多行，待核' if aa and bb else '仅在月报找到' if aa else '仅在历史文件找到'
            for a in aa: append(label,a,None)
            for b in bb: append(label,None,b)
            unmatched+=len(aa)+len(bb)
    note('待核对' if unmatched else '历史核对',None,archive.name,
         f'历史文件本月 {sum(map(len,past.values()))} 行；{unmatched} 条来源记录未能唯一配对。见「历史流水核对」。')
    return report


def warehouse_references(wb):
    def sheet_rows(name, required):
        if name in wb.sheetnames:
            rows = iter(wb[name].values)
            header = next(rows, ())
            if required <= set(header):
                for line, values in enumerate(rows, 2):
                    yield line, dict(zip(header, values))

    codes = defaultdict(set)
    for _, row in sheet_rows('映射表', {'SKU', '商品编码'}):
        sku, code = sop.compact(row['SKU']), sop.compact(row['商品编码'])
        if sku and code:
            codes[sku].add(code)
    marked = []
    for line, row in sheet_rows('谷仓亚马逊订单', {'订单参考号', '商品编码', '销售平台'}):
        ref = str(row['订单参考号'] or '')
        if (str(row['销售平台'] or '').strip().upper() == 'AMAZON'
                and ref.strip() and row['商品编码']):
            marked.append((line, ref, row['商品编码'], row.get('是否退货'), row.get('实发数量')))
    return codes, marked


class MissingSalesMonth(ValueError):
    pass


def sales_report(path, period, online=None):
    if path is None and online is None:
        return [], [], [], ({}, [])
    warehouse = ({}, [])
    if path is None:
        keep = {'amazon-order-id','merchant-order-id','sku','promotion-ids','order-status','item-status',
                'fulfillment-channel','sales-channel','purchase-date','quantity','currency',*CFG['sales_fields'][16:24]}
        h = [k for k in online['sales_header'] if k in keep]
        rows = [[r.get(k) for k in h] for r in online['sales']]
    elif path.suffix.lower() == '.xlsx':
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            candidates = []
            for ws in wb:
                it = ws.values
                h = list(next(it, ()))
                if {'amazon-order-id','promotion-ids','sku'} <= set(h):
                    candidates.append((h, ws))
            if len(candidates) != 1:
                raise ValueError('销售订单 Excel 需有且仅有一张含 amazon-order-id、sku、promotion-ids 表头的工作表')
            h, ws = candidates[0]
            rows = list(ws.values)[1:]
            warehouse = warehouse_references(wb)
        finally:
            wb.close()
    else:
        h, *rows = read_delimited(path)
    h = [str(k or '').strip() for k in h]
    required = {'amazon-order-id','sku','promotion-ids','order-status','purchase-date','quantity','currency','sales-channel','item-status',*CFG['sales_fields'][16:22]}
    if required-set(h) or len(set(h)) != len(h):
        raise ValueError(f'销售订单表头需复核，缺少 {sorted(required-set(h))}')
    out, history = [], []
    covered = False
    site,currency,domain = market.MARKETS[CFG.get("mode","amazon")]
    for i, row in enumerate(rows,2):
        if not any(row):
            continue
        if len(row) != len(h):
            raise ValueError(f'销售订单第 {i} 行列数不符')
        d = dict(zip(h,row))
        if '来源月份' in h:
            source_period=str(d['来源月份'])[:7]
            if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])',source_period):
                raise ValueError(f'销售明细第 {i} 行来源月份无效')
            current=source_period==period.strftime('%Y-%m')
        else:
            current=True
        if str(d['sales-channel']).strip().lower().removeprefix('www.')!=domain:
            continue
        covered |= current
        if d['currency'] not in (currency,'',None):
            raise ValueError(f'销售明细第 {i} 行 {site} 订单币种异常：{d["currency"]}')
        local_time = local_purchase_time(d['purchase-date'])
        d[SALES_LOCAL_TIME] = local_time
        purchase_day = local_time.date() if local_time is not None else posted_date(d['purchase-date'])
        current = purchase_day.replace(day=1) == period and current
        for k in ['quantity', *CFG['sales_fields'][16:24]]:
            if k in d:
                d[k] = decimal_value(d[k])
        d['_来源行']=i
        d['_原订单号']=d['amazon-order-id']
        d['_参考号']=d['amazon-order-id']
        d['_原SKU']=d['sku']
        d['amazon-order-id'],d['_发货类型']=sop.shipment(d['amazon-order-id'])
        d['sku']=sop.compact(d['sku'])
        if d.get('merchant-order-id'):
            merchant=d['merchant-order-id']
            merchant_base, merchant_kind=sop.shipment(merchant)
            if (merchant_kind != '普通' and d['_发货类型'] == '普通'
                    and sop.return_base(merchant) == sop.return_base(d['amazon-order-id'])):
                d['_发货类型'],d['_参考号']=merchant_kind,merchant
            d['merchant-order-id']=merchant_base
        history.append(d)
        if current:
            out.append(d)
    if '来源月份' in h and not covered:
        if online and 'sales' in online:
            fields, current_orders, _, _ = sales_report(None, period, online)
            for order in current_orders:
                order['来源月份']=period.strftime('%Y-%m')
            return ['来源月份',*fields], current_orders, history+current_orders, warehouse
        # Use adjacent months solely for transaction matching.
    if SALES_LOCAL_TIME not in h and any(d[SALES_LOCAL_TIME] is not None for d in history):
        h = [*h, SALES_LOCAL_TIME]
    return h, out, history, warehouse


def category(d, exact):
    t, desc = d['type'], d['description'] or ''
    default = {'Order':'订单','Refund':'订单','Transfer':'平台结算打款','Debt':'信用卡扣款','A-to-z Guarantee Claim':'索赔订单'}
    if t == 'Liquidations':
        return '清算费用'
    if t == 'FBA Transaction fees' and desc.startswith('FBA Customer Returns Fee (Non-Apparel and Non-Shoes) for ASIN:'):
        return 'FBA配送处理费'
    return exact.get((t,desc)) or default.get(t) or '待确认'


def vine_evidence(order, settled_orders):
    reasons = []
    if 'vine' in str(order.get('promotion-ids') or '').casefold():
        reasons.append('促销ID含Vine')
    if order.get('_发货类型') == '补发':
        return []
    if (order['item-status'] != 'Shipped' or (order['quantity'] or ZERO) <= 0
            or str(order['order-status']).casefold().startswith('cancel')):
        return reasons
    price = order['item-price']
    discount = order.get('item-promotion-discount')
    if price == ZERO:
        reasons.append('销售明细已发货，商品金额为0')
    if price is not None and price > ZERO and discount is not None and abs(discount) == price:
        reasons.append('销售明细商品折扣等于商品金额')
    if len(settled_orders) == 1:
        sale = settled_orders[0]['product sales']
        rebate = settled_orders[0]['promotional rebates']
        if sale is not None and sale > ZERO and rebate == -sale:
            reasons.append('结算商品促销抵扣全部商品金额')
    return reasons


def prepare(csvfile, pdf, sales, tmp, evidence_file=None, credentials=None, archive=None, reference_book=None):
    if not pdf.is_file():
        raise FileNotFoundError(f'找不到 PDF：{pdf}')
    site,currency,domain=market.MARKETS[CFG.get('mode','amazon')]
    pre, rows, month = transactions(csvfile)
    # Recognise a single model token in a seller SKU. Private mappings take precedence.
    for row in rows:
        sku=sop.compact(row.get('sku'))
        if sku and sku not in CFG['sku'] and not re.search(r'[&+]',sku):
            models=set(re.findall(r'(?<![A-Z0-9])(R1|X1|A1|A2|T2|S1|C1)(?![A-Z0-9])',sku.upper()))
            if len(models)==1:
                model=models.pop()
                CFG['sku'][sku]='A2' if model=='A1' else model
    prior_sales=[]
    historical=defaultdict(list)
    if reference_book:
        from amazon_mapping import refund_evidence
        prior_sales=refund_evidence(reference_book,[[None,None,r['type'],r['order id'],r['sku']] for r in rows],domain)
        for sale in prior_sales:historical[sale['order id'],sop.compact(sale['sku'])].append(sale)
    history_notes=[]
    comparison=compare_history(archive,rows,month,lambda *r:history_notes.append(list(r))) if archive else None
    import aftersales
    online={}
    if credentials:
        import amazon_api
        kinds=('fba','fbm') if sales and not amazon_api.report_path(credentials,month).exists() else ('sales','fba','fbm')
        online=amazon_api.load_reports(credentials,month,kinds)
    try:
        result = sales_report(sales, month, online if 'sales' in online else None)
    except MissingSalesMonth:
        if not credentials: raise
        online.update(amazon_api.load_reports(credentials,month,('sales',)))
        result = sales_report(sales,month,online)
    sh, orders, history, (warehouse_codes, warehouse_refs) = result
    has_sales=bool(orders)
    components = dict(CFG['component_sets'])
    kit_candidates = set(KIT_PRICES) | {'R1&T2-S-FBM'}
    for records in (rows, history):
        kit_candidates.update(sop.compact(r['sku']) for r in records)
    for sku in kit_candidates:
        if name := kit_name(sku):
            components.setdefault(sku, name.split('&'))
    catalog = sop.SkuCatalog(dict(CFG, component_sets=components), warehouse_codes)
    raw_rows = [[d.get(k) for k in FIELDS] for d in rows]
    for d in rows:
        d['_原订单号'], d['_原SKU'] = d['order id'], d['sku']
        d['order id'], d['_发货类型'] = sop.shipment(d['order id'])
        d['sku'] = sop.compact(d['sku'])
    notes = history_notes
    def note(kind, row, key, msg):
        notes.append([kind,row,key,msg])
    if len(history)>len(orders):
        note('销售订单归月',None,'跨月销售订单',f'本期购买 {len(orders)} 行；另有 {len(history)-len(orders)} 行仅作跨月匹配，不计入本期购买。')
    if SALES_LOCAL_TIME in sh:
        shifted = sum(1 for d in orders if d.get(SALES_LOCAL_TIME) is not None and
                      d[SALES_LOCAL_TIME].date().replace(day=1) != posted_date(d['purchase-date']).replace(day=1))
        note('销售订单归月',None,'purchase-date',
             f'带时区的购买时间按美国太平洋时间换算，本期有 {shifted} 行换算前后月份不同。见销售订单页原始购买时间和「{SALES_LOCAL_TIME}」。结算金额仍取交易 CSV。')
    if not has_sales:
        note('待补资料',None,'销售订单 / Vine','未取得本月购买的销售订单；跨月记录仅供原单匹配，Vine 待核。')
    try:
        pdf_values,im = pdf_summary(pdf, month, tmp, currency)
    except (ValueError, RuntimeError, OSError, subprocess.TimeoutExpired) as err:
        pdf_values = None
        note('待核对',None,pdf.name,f'PDF 需要人工核对：{err}')
    pdf_lines=[]
    if pdf_values:

        try:
            pdf_lines=reconcile_pdf(im,rows,pdf_values,currency)
            pending=sum(r[-1]!='一致' and (r[4] is None or r[5] is not None) for r in pdf_lines)
            if pending: note('待核对',None,pdf.name,f'PDF 二级项目有 {pending} 项需复核，见「PDF逐项核对」。')
        except (ValueError, RuntimeError, OSError, subprocess.TimeoutExpired) as err:
            note('待核对',None,pdf.name,f'PDF 二级表读取失败：{err}')
    keys=lambda d:(d['order id'],d['sku'])
    order_index=defaultdict(list)
    order_skus=defaultdict(set)
    return_index = sop.ReturnOrderIndex()
    for order in history:
        if (order['item-status']=='Shipped' and (order['quantity'] or ZERO)>0 and
                'cancel' not in str(order['order-status']).lower() and order['_发货类型'] != '补发'):
            order_index[order['amazon-order-id'],order['sku']].append(order)
            for identifier in (order['amazon-order-id'],order.get('merchant-order-id')):
                if identifier and order['sku']:
                    order_skus[str(identifier)].add(order['sku'])
                    return_index.add(identifier, order['sku'], (order['amazon-order-id'], order['sku']))
    settlement_sales=defaultdict(list)
    for row in rows:
        if row['type']=='Order' and row['_发货类型'] != '补发':
            settlement_sales[keys(row)].append(row)
            if row['sku'] and row['order id']:
                order_skus[row['order id']].add(row['sku'])
                return_index.add(row['order id'], row['sku'], keys(row))
    return_keys = {}
    match_audit = []
    relevant = set(settlement_sales)
    refunds = Counter()
    exact = {(t,desc or ''):label for t,desc,label in CFG['rules']}
    def trace(source, row_num, ref, sku, match, method, kind, quantity, flag=None, component=None, physical_qty=None):
        parent = sop.return_base(match[0] if match else ref)
        match_audit.append([source, row_num, ref, sku, parent, kind,
                            match[1] if match else None, method, quantity, flag, component, physical_qty])
    for order in orders:
        if order['_参考号'] != order['amazon-order-id'] or order['_原SKU'] != order['sku']:
            key = (order['amazon-order-id'], order['sku'])
            trace('销售订单', order['_来源行'], order['_参考号'], order['_原SKU'], key,
                  '销售来源', order['_发货类型'], order['quantity'])
    for row in rows:
        is_refund = row['type'] == 'Refund'
        postage = exact.get((row['type'], row['description'] or ''), '').startswith('退货运费')
        changed = row['_原订单号'] != row['order id'] or row['_原SKU'] != row['sku']
        if not is_refund and not postage and not changed:
            continue
        oid, sku = keys(row)
        matches, method = return_index.find(oid, sku)
        match = next(iter(matches)) if len(matches) == 1 else None
        line = row['_源行']
        if is_refund or postage or match:
            return_keys[line] = match
        if is_refund:
            relevant.add(match or (oid, sku))
        if is_refund and row['product sales']:
            refunds[match or (oid, sku)] += 1
        if changed or method == '去标记匹配' or len(matches) > 1 or oid != sop.return_base(oid):
            status = '待核对：多个候选' if len(matches) > 1 else method
            source = '结算退款' if is_refund else '退货运费' if postage else '结算交易'
            trace(source, line, row['_原订单号'], row['_原SKU'], match, status, row['_发货类型'], row['quantity'])
            note('单号匹配' if match else '待核对', line, oid,
                 f'{method}，原订单 {match[0]}，SKU {match[1]}' if match else f'订单号{status}，请核对原订单及 SKU')

    if warehouse_refs:
        in_month = relevant | {(d['amazon-order-id'], d['sku']) for d in orders}
        in_month_ids = {sop.return_base(oid) for oid, _ in in_month}
        in_month_ids.update(sop.return_base(d['order id']) for d in rows if d['type'] == 'Refund')
        warehouse_index = sop.ReturnOrderIndex()
        for sale in set(order_index) | set(settlement_sales):
            oid, sku = sale
            codes = {sku, *warehouse_codes.get(sku, ()), *catalog.unit_counts(sku)}
            for mapped in warehouse_codes.get(sku, ()):
                codes.update(mapped.split('+'))
            for code in codes:
                warehouse_index.add(oid, code, sale)
        split_orders = {sop.return_base(ref) for _, ref, _, _, _ in warehouse_refs
                        if sop.shipment(ref)[1] == '多件分开发货'}
        for line, ref, raw_code, flag, units in warehouse_refs:
            if sop.return_base(ref) not in in_month_ids:
                continue
            code = sop.compact(raw_code)
            counts = catalog.unit_counts(code)
            _, kind = sop.shipment(ref)
            if kind == '普通' and sop.return_base(ref) in split_orders:
                kind = '多件分开发货'
            if ref == sop.return_base(ref) and kind == '普通' and not counts and raw_code == code:
                continue
            shipped = decimal_value(units) if counts else None
            for part in counts or (code,):
                matches, method = warehouse_index.find(ref, part)
                match = next(iter(matches)) if len(matches) == 1 else None
                status = '待核对：多个候选' if len(matches) > 1 else method
                trace('谷仓亚马逊订单', line, ref, raw_code, match, status,
                      kind, units, flag, part if counts else None, shipped*counts[part] if shipped is not None else None)
                if not match:
                    note('待核对', None, ref, f'谷仓亚马逊订单第 {line} 行，商品编码 {part}，{status}')
    current_lines={d['_来源行'] for d in orders}
    vine_keys, vine_groups = set(), {}
    nums = ['quantity', *CFG['sales_fields'][16:22]]
    for d in history:
        key = (d['amazon-order-id'],d['sku'])
        if d['_来源行'] not in current_lines and key not in relevant:
            continue
        promo = str(d['promotion-ids'] or '')
        matched_orders = settlement_sales.get(key, [])
        reasons = vine_evidence(d, matched_orders)
        if not reasons:
            continue
        if (all(key) and d['item-status']=='Shipped' and (d['quantity'] or ZERO)>0
                and not str(d['order-status']).casefold().startswith('cancel')
                and len(order_index[key])==1 and len(matched_orders)<=1):
            vine_keys.add(key)
        group = (d['order-status'],d['sku'],d['amazon-order-id'])
        if group not in vine_groups:
            vine_groups[group] = ([None]*len(nums),[],d['currency'],[])
        amounts, promos, curr, evidence = vine_groups[group]
        for reason in reasons:
            if reason not in evidence:
                evidence.append(reason)
        if curr != d['currency']:
            raise ValueError('同一 Vine 订单分组含多个币种，请复核销售订单')
        if promo and promo not in promos:
            promos.append(promo)
        for i,k in enumerate(nums):
            if d[k] is not None:
                amounts[i] = (amounts[i] or ZERO)+d[k]
    vine = []
    for (status,sku,oid),(amounts,promos,curr,evidence) in vine_groups.items():
        matched = (oid,sku) in relevant and (oid,sku) in vine_keys and not str(status).lower().startswith('cancel')
        vine.append([status,sku,oid,*amounts,' | '.join(promos),'已匹配' if matched else '待核对',curr,'；'.join(evidence)])
        if not matched:
            note('待核对',None,oid,f'Vine {sku} 请核对发货状态及订单号＋SKU对应的结算行；未单独补计销量')
    mapped = {}
    skus = catalog.models
    categories = list(CFG['categories'])
    models = list(CFG['models'])
    detail = []
    pdf_transfers = sum((d['total'] for d in rows if d['type'] in ('Transfer','Debt')), ZERO)
    tax_fields = ['product sales tax','shipping credits tax','giftwrap credits tax','Tax On Regulatory Fee','Regulatory Fee','promotional rebates tax','marketplace withheld tax']
    csv_tax = sum((d[k] or ZERO for d in rows for k in tax_fields),ZERO)
    total = sum(d['total'] for d in rows)
    csv_income, csv_expenses = ZERO, ZERO
    income_fields = ['product sales','shipping credits','gift wrap credits','promotional rebates']
    known_fee_types = {'Service Fee','Shipping Services','FBA Inventory Fee','FBA Transaction fees','Amazon Fees','Amazon Fees - Correction','Amazon Fees - Reversal'}
    for d in rows:
        if d['type'] in ('Transfer','Debt'):
            continue
        reimbursed = d['type']=='Adjustment' and (d['description'] or '').startswith('FBA Inventory Reimbursement')
        if d['type'] not in known_fee_types | {'Order','Refund','Liquidations'} and not reimbursed:
            csv_income = csv_expenses = None
            note('待核对',None,d['type'],'此交易类型的 PDF 收支归属需要复核，暂跳过收入与费用分项核对')
            break
        csv_income += sum((d[k] or ZERO for k in income_fields),ZERO)
        csv_expenses += sum((d[k] or ZERO for k in ['selling fees','fba fees','other transaction fees']),ZERO)
        if reimbursed and d['description']!='FBA Inventory Reimbursement - General Adjustment':
            csv_income += d['other'] or ZERO
        else:
            csv_expenses += d['other'] or ZERO
    if pdf_values:
        income, expense, tax, transfers = pdf_values
        for title, actual, expected in [('收入',csv_income,income),('费用',csv_expenses,expense),('结算总额',total,sum(pdf_values)),('税费净额',csv_tax,tax),('转账净额',pdf_transfers,transfers)]:
            if actual is not None and actual != expected:
                note('待核对',None,title,f'CSV {actual:,.2f}，PDF {expected:,.2f}，差额 {actual-expected:,.2f} {currency}')
    for d in rows:
        i=d['_源行']
        t,sku,oid = d['type'],d['sku'],d['order id']
        cat = category(d,exact)
        mapped[t,d['description'] or ''] = cat
        if cat not in categories:
            categories.append(cat)
            if cat in ('清仓计划-订单','信用卡扣款') or cat.startswith('FBA费用调整-'):
                note('分类依据',i,t,'入账汇总已包含此分类：'+cat)
            else:
                note('待核对',i,t,'本行涉及新增入账分类：'+cat)
        if cat=='待确认':
            note('待核对',i,t,d['description'] or '交易类型待确认')
        assigned=sku
        basis='结算原SKU' if sku else '未分配'
        sale_key = return_keys.get(i, (oid, sku))
        if i in return_keys and not sku and sale_key:
            assigned=sale_key[1]
            basis='退货订单号唯一关联'
        elif i not in return_keys and not sku and oid and len(order_skus[oid])==1:
            assigned=next(iter(order_skus[oid]))
            basis='订单号唯一关联'
        if not sku and oid and len(order_skus[oid])>1:
            note('待核对',i,oid,'SKU_AMBIGUOUS：同订单有多个 SKU，费用保留未分配')
        model = skus.get(assigned,'未匹配') if assigned else ''
        if sku in {c['sku'] for c in CFG['bundles']} or catalog.parts(assigned):
            model='组合'
        if (sku and model=='未匹配') or (not assigned and cat=='订单'):
            model='未匹配'
            note('待核对',i,sku or oid,'商品简称未匹配')
        is_vine = sale_key in vine_keys and t in ('Order','Refund') and not (t=='Order' and d['_发货类型']=='补发')
        if is_vine:
            model = 'Vine计划-'+model
        q=d['quantity']
        if t=='Order' and d['_发货类型']=='补发':
            q=0
            basis='补发件数见订单号与发货匹配'
        if t=='Refund':
            evidence_key=sale_key or (oid,sku)
            sales_evidence=settlement_sales.get(evidence_key,()) or historical.get(evidence_key,())
            q,why=sop.refund(d,order_index.get(evidence_key,()),sales_evidence,refunds[evidence_key],currency)
            if not order_index.get(evidence_key) and not settlement_sales.get(evidence_key) and historical.get(evidence_key):
                why+='；参考底稿 '+historical[evidence_key][0]['_source']
            note('待核对' if q is None else '数量调整',i,oid,why)
        if t=='Liquidations':
            note('分类依据',i,oid,f'SOP V1.0：{cat}，保留源金额 {d["total"]}，不计普通销量')
        raw = [d.get(k) or (0 if d.get(k)==0 else None) for k in FIELDS]
        detail.append(dict(raw=raw,qty=q,vine=is_vine,model=model,cat=cat,assigned=assigned,basis=basis,line=i,
                           originalSku=d['_原SKU'],originalQty=d['quantity'],originalOrder=d['_原订单号'],
                           shipment=d['_发货类型'],matchedOrder=sale_key[0] if sale_key else None))
    profile=CFG.get('template_profile',{})
    period=month.strftime('%Y-%m')
    if CFG.get('maintenance_upload') and profile.get('maintenanceMonth')!=period:
        raise ValueError('维护表月份与本期交易 CSV 不一致')
    manual = bool(CFG.get('maintenance_upload'))
    price_source = '本期维护表及折前单价表（USD）' if manual else 'Amazon 折前单价表（USD）'
    plans=[]
    kit_orders=defaultdict(set)
    for record in detail:
        kit=record['assigned']
        parts=catalog.parts(kit)
        if parts or (kit and '&' in kit and kit not in catalog.models):
            kit_orders[kit].add(record['matchedOrder'] or record['originalOrder'])
    bundle_rules = component_prices(profile, period, catalog, kit_orders, manual)
    for kit,parts in bundle_rules.items():
        if len(parts)<2 or not all(p and Decimal(str(p))>0 for _,_,p in parts):continue
        plans.append(dict(sku=kit,period=month.strftime('%Y-%m'),currency='USD',orders=kit_orders.get(kit,set()),
                          components=[dict(sku=k,model=catalog.models.get(k,k),units=n,price=str(p)) for k,n,p in parts],
                          source='组合分摊 · 所有折扣前单价（USD）'))
    # Preserve explicitly scoped plans when the source identifies pre-discount prices.
    for plan in CFG.get('bundles',[]):
        if not any(p['sku']==plan['sku'] for p in plans) and '折扣前' in str(plan.get('source','')):
            plans.append(plan)
    detail,held,allocation=sop.allocate(detail,FIELDS,MONEY,month,plans,catalog,note)
    counted_orders = set()
    for item in detail:
        order_id = sop.return_base(item['matchedOrder'] or item['originalOrder'])
        if item['raw'][FIELDS.index('type')] == 'Order' and item['shipment'] != '补发' and order_id:
            item['orderCount'] = int(order_id not in counted_orders)
            counted_orders.add(order_id)
    ledger_lines = detail + held
    for r in ledger_lines:
        if r['cat']=='订单' and r['model'] not in models: models.append(r['model'])
    from sku_order import sku_rank
    models.sort(key=sku_rank)
    audit=sop.reports(ledger_lines,FIELDS,MONEY,note)
    if sum((r['raw'][FIELDS.index('total')] for r in ledger_lines), ZERO) != total:
        raise ArithmeticError('拆件后的合计与原始结算金额不符')
    for r in audit['fees']:
        r.extend(CFG['expense_dimensions'].get(r[1],CFG['expense_dimensions'].get(r[0],
                ['待复核','待复核','待复核','待复核'])))
    after=aftersales.make(month,rows,history,warehouse_codes,sales,evidence_file,online,note,currency)
    hashes={p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in (csvfile,pdf,sales,evidence_file,archive) if p}
    for kind in ('sales','fba','fbm'):
        if kind in online:
            note('数据来源',None,'Amazon SP-API',f'{kind} 报告 {online[kind+"_id"]}，美国站 UTC 自然月，{len(online[kind])} 行')
            hashes[kind+' API '+online[kind+'_id']]=hashlib.sha256(json.dumps(online[kind],sort_keys=True).encode()).hexdigest()
    hashes['匹配规则.json']=hashlib.sha256((HERE/'匹配规则.json').read_bytes()).hexdigest()
    run_id=hashlib.sha256((site+'-SOP-2.9|'+'|'.join(hashes.values())).encode('ascii')).hexdigest()[:16]
    if any(r[4]=='未分配' for r in audit['fees']):
        note('待补资料',None,'公共费用归属','未分配金额见「费用按SKU汇总」。按需补广告SKU报表、活动关联或仓储明细。')
    split_sales=[]
    for d in history:
        if (d['_来源行'] not in current_lines
                and (d['amazon-order-id'], d['sku']) not in relevant):
            continue
        for part, units in catalog.unit_counts(d['sku']).items():
            q=d['quantity']
            split_sales.append([d['_来源行'], d['_原订单号'], d['amazon-order-id'], d['_发货类型'], d['item-status'],
                                d['_原SKU'], q, part, units, q*units if q is not None else None, d.get('来源月份')])
    return dict(site=site,currency=currency,originalCsv=read_delimited(csvfile) if site!='US' else [],priceSource=price_source,bundleRules=bundle_rules,priorSales=prior_sales,allocationProfile=profile,month=month.isoformat(),pre=pre,fields=FIELDS,detail=detail,rawRows=raw_rows,
                audit=audit,after=after,comparison=comparison,matchAudit=match_audit,held=held,splitSales=split_sales,
                allocation=allocation,hashes=hashes,pdfLines=pdf_lines,runId=run_id,
                maps=[[t,d,cat] for (t,d),cat in mapped.items()],sku=skus,models=models,categories=categories,
                entries=[{'客服代理费CSBA':'CSBA客户服务费','销售费用':'平台销售佣金'}.get(s,s) for s in CFG['entries']],
                salesFields=sh or CFG['sales_fields'],sales=[[d.get(k) for k in sh] for d in orders],
                hasSales=has_sales,vine=vine,notes=notes,pdf=pdf_values,
                csvName=csvfile.name,pdfName=pdf.name,salesName=sales.name if sales else online.get('sales_id'),
                totals=[total,csv_tax,pdf_transfers,csv_income,csv_expenses])


