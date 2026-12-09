"""Shopify order allocation, gateway matching and voucher calculation."""
from hashlib import sha256
from shopify_imports import apply_source_tables
import os
import re
import json
import glob as glob_mod
from collections import defaultdict, OrderedDict
from datetime import datetime, timedelta, date
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

VERSION = '3.0'

KNOWN_PRODUCTS = {'T2', 'R1', 'S1', 'X1', 'C1', 'HUB', 'A2'}

BUNDLE_PATTERN = re.compile(r'同时分为.{1,2}个产品[，,](.+)$')

QTY_SUFFIX_PATTERN = re.compile(r'^(.+?)[xX×](\d+)$')

REFUND_KEYWORDS = ['退', '丢件', '退款', '退货', 'return', 'refund', 'lost', 'claim', '差价', '索赔']

PRODUCT_KEYWORDS = ['T2', 'R1', 'S1', 'X1', 'C1', 'A2']

from sku_order import sku_rank, mic_variant

def _sku_rank(abbrev):
    extras = ('充电仓', '配件', '测试', '运费', '延长保修', '运输险', '延保服务')
    if abbrev in extras:
        return 10 + extras.index(abbrev)
    return sku_rank(abbrev)

def safe_float(val):
    try:
        if val in (None, ''):
            return 0.0
        s = str(val).replace(',', '').replace('$', '').strip()
        return float(s)
    except (ValueError, TypeError):
        return 0.0

def safe_int(val):
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return 1

def is_consignment_name(name):
    return 'Shipping Protection' in name or 'Product Protection' in name

def is_shipping_name(name):
    return 'Shipping Fee' in name

def parse_date_ym(date_str):

    if not date_str:
        return (0, 0)
    try:
        s = date_str.strip()[:10]
        parts = s.split('-')
        return (int(parts[0]), int(parts[1]))
    except (ValueError, IndexError):
        return (0, 0)

def read_sku_prices(template_path):
    wb = load_workbook(template_path, data_only=True, read_only=True)
    try:
        if 'SKU单价' not in wb:
            raise ValueError('工作簿缺少「SKU单价」，无法分摊套餐金额。')
        prices = {str(row[0]).strip(): safe_float(row[1])
                  for row in wb['SKU单价'].iter_rows(min_row=2, values_only=True)
                  if row[0] and safe_float(row[1]) > 0}
        if not prices:
            raise ValueError('请在 Excel 中重算并保存「SKU单价」后再导入。')
        return prices
    finally:
        wb.close()

def find_discount_table(template_dir):

    pattern = os.path.join(template_dir, 'Discounts_Export_*.xlsx')
    files = sorted(glob_mod.glob(pattern), reverse=True)
    return files[0] if files else None

def extract_target_products(applies_to_values):

    products = set()
    if not applies_to_values:
        return products
    for part in applies_to_values.split(','):
        part = part.strip()

        if '|' in part:
            ab = part.rsplit('|', 1)[-1].strip()
            if ab in KNOWN_PRODUCTS:
                products.add(ab)
        else:
            for ab in KNOWN_PRODUCTS:
                if ab in part:
                    products.add(ab)
    return products

def load_discount_db(template_dir):

    discount_path = find_discount_table(template_dir)
    discount_db = {}
    if not discount_path:
        return discount_db

    try:
        wb = load_workbook(discount_path, data_only=True, read_only=True)
        ws = wb.active
        headers = [str(c.value).strip() if c.value else '' for c in ws[1]]

        for row in ws.iter_rows(min_row=2, values_only=True):
            d = {}
            for i, v in enumerate(row):
                if i < len(headers) and v is not None:
                    d[headers[i]] = str(v).strip()
            code = d.get('Code', '')
            if not code or code in discount_db:
                continue

            applies_to_type = d.get('Applies To: Type', '')
            applies_to_values = d.get('Applies To: Values', '')

            if applies_to_type == 'Products' and applies_to_values:
                target = extract_target_products(applies_to_values)
            else:
                target = set()

            discount_db[code] = {
                'code': code,
                'type': d.get('Type', ''),
                'applies_to_type': applies_to_type,
                'target_products': target,
                'status': d.get('Status', ''),
            }
        wb.close()
    except Exception as e:
        print(f'  WARNING: Failed to load discount table: {e}')

    return discount_db

def get_discount_scope(order_discount_codes, discount_db):

    if not order_discount_codes or not discount_db:
        return set()

    scopes = []
    for dc in order_discount_codes.split(','):
        dc = dc.strip()
        if not dc:
            continue
        info = discount_db.get(dc)
        if info and info['target_products']:
            scopes.append(info['target_products'])
        else:

            scopes.append(set())

    if not scopes or any(not s for s in scopes):
        return set()

    result = set()
    for s in scopes:
        result |= s
    return result

def _read_gateway_sheet_rows(wb):

    def _read_sheet(sn, skip_header_check_key=None, skip_header_val=None):

        rows = []
        if sn not in wb.sheetnames:
            return rows
        ws = wb[sn]
        headers = []
        for cell in ws[1]:
            h = str(cell.value).strip() if cell.value else ''
            headers.append(h)
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = {}
            for i, val in enumerate(row):
                if i < len(headers) and headers[i]:
                    d[headers[i]] = str(val).strip() if val is not None else ''
            if not any(v for v in d.values()):
                continue
            if skip_header_check_key and d.get(skip_header_check_key, '') == skip_header_val:
                continue
            rows.append(d)
        return rows

    paypal_rows = _read_sheet('PayPal')

    paypal_rows = [r for r in paypal_rows
                   if not any(r.get(k, '') in ('類型', '类型', 'Type', 'type')
                              for k in r if k and ('類型' in k or '类型' in k))]

    payoneer_rows = _read_sheet('Payoneer', skip_header_check_key='postingType', skip_header_val='postingType')

    ocean_rows = _read_sheet('Oceanpayment')

    lianlian_rows = _read_sheet('LianLianGlogal')

    shopify_rows = _read_sheet('shopifypayment')

    return paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows

def read_template(template_path, source_tables=None):

    template_dir = os.path.dirname(template_path) or '.'
    price_map = read_sku_prices(template_path)

    wb = load_workbook(template_path, data_only=True)
    apply_source_tables(wb, source_tables or {})

    site = 'CA'
    currency = 'CAD'
    settle_month = ''
    if '站点配置' in wb.sheetnames:
        ws_cfg = wb['站点配置']
        site = str(ws_cfg['B1'].value or 'CA').strip().upper()
        currency = 'USD' if site == 'US' else 'CAD'
        settle_month = str(ws_cfg['B3'].value or '').strip() if ws_cfg['B3'].value else ''

    if not settle_month:
        now = datetime.now()
        settle_month = f'{now.year}-{now.month:02d}'
        print(f'  Settlement month not set, defaulting to {settle_month}')

    name_map = {}
    sku_map = {}
    if '简称映射' in wb.sheetnames:
        ws_map = wb['简称映射']
        for row in ws_map.iter_rows(min_row=2, values_only=True):
            name = str(row[0]).strip() if row[0] else ''
            sku = str(row[1]).strip() if row[1] else ''
            abbrev = str(row[2]).strip() if row[2] else ''
            if not name or not abbrev:
                continue
            name_map[name] = abbrev

            if sku and not any(kw in abbrev for kw in ['运输', '延保', '测试', '运费']) and len(sku) <= 10:
                sku_map[sku] = abbrev

    rows = []
    if '原始数据' not in wb.sheetnames:
        wb.close()
        raise ValueError('模板中缺少「原始数据」Sheet！')

    ws_raw = wb['原始数据']
    headers = []
    for cell in ws_raw[1]:
        h = str(cell.value).strip() if cell.value else ''
        headers.append(h)

    for row in ws_raw.iter_rows(min_row=2, values_only=True):
        d = {}
        for i, val in enumerate(row):
            if i < len(headers):
                d[headers[i]] = str(val).strip() if val is not None else ''
        if d.get('Name', '') == '':
            continue
        rows.append(d)

    paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows = _read_gateway_sheet_rows(wb)

    wb.close()
    return rows, name_map, sku_map, site, currency, price_map, settle_month, template_dir, paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows

def get_abbrev(lineitem_name, sku_raw, name_map, sku_map):

    mapped = name_map.get(lineitem_name) or sku_map.get(sku_raw)
    if not mapped or mapped in ('话筒', '麦克风', 'A2话筒'):
        variant = mic_variant(sku_raw, lineitem_name)
        if variant and not re.search(r'组合|套装|bundle|speaker|\+', lineitem_name, re.I):
            return variant
    if lineitem_name in name_map:
        return name_map[lineitem_name]
    if sku_raw in sku_map:
        return sku_map[sku_raw]
    if is_shipping_name(lineitem_name):
        return '运费'
    if 'Shipping Protection' in lineitem_name:
        return '运输险'
    if 'Product Protection' in lineitem_name:
        return '延保服务'
    return sku_raw if sku_raw else 'OTHER'

def _get_qty_multiplier(sku_raw):

    if not sku_raw:
        return 1, False
    m = QTY_SUFFIX_PATTERN.match(sku_raw)
    if m:
        base, num = m.group(1), int(m.group(2))
        if num > 1:
            return num, True
    return 1, False

def classify_lineitem(row, name_map, sku_map):

    sku_raw = row.get('Lineitem sku', '').strip()
    name = row.get('Lineitem name', '').strip()
    abbrev = get_abbrev(name, sku_raw, name_map, sku_map)

    if is_shipping_name(name) or abbrev == '运费':
        return [{
            'sku_raw': sku_raw or 'SHIPPING',
            'sku_abbrev': '运费',
            'base_sku': 'N/A',
            'product_name': name,
            'is_consignment': False,
            'consignment_type': '',
            'is_shipping': True,
            'is_bundle': False,
            'bundle_parts': 1,
            'qty_multiplier': 1,
        }]

    if is_consignment_name(name):
        ctype = '运输险' if 'Shipping' in name else '延保服务'
        return [{
            'sku_raw': sku_raw, 'sku_abbrev': abbrev,
            'base_sku': 'N/A', 'product_name': name,
            'is_consignment': True, 'consignment_type': ctype,
            'is_shipping': False, 'is_bundle': False, 'bundle_parts': 1,
            'qty_multiplier': 1,
        }]

    bundle_match = BUNDLE_PATTERN.match(abbrev)
    if bundle_match:
        parts = [p.strip() for p in bundle_match.group(1).split('/')]
        num_parts = len(parts)
        results = []
        for part in parts:
            results.append({
                'sku_raw': sku_raw, 'sku_abbrev': part,
                'base_sku': part, 'product_name': f'{name}（组合拆分-{part}）',
                'is_consignment': False, 'consignment_type': '',
                'is_shipping': False, 'is_bundle': True, 'bundle_parts': num_parts,
                'qty_multiplier': 1,
            })
        return results

    mult, is_suffixed = _get_qty_multiplier(sku_raw)
    if is_suffixed:
        m2 = QTY_SUFFIX_PATTERN.match(sku_raw)
        base = m2.group(1)
        base_abbrev = sku_map.get(base, base)
        return [{
            'sku_raw': sku_raw or '(空)', 'sku_abbrev': base_abbrev,
            'base_sku': base, 'product_name': name,
            'is_consignment': False, 'consignment_type': '',
            'is_shipping': False, 'is_bundle': False, 'bundle_parts': 1,
            'qty_multiplier': mult,
        }]
    else:
        return [{
            'sku_raw': sku_raw or '(空)', 'sku_abbrev': abbrev,
            'base_sku': sku_raw or 'OTHER', 'product_name': name,
            'is_consignment': False, 'consignment_type': '',
            'is_shipping': False, 'is_bundle': False, 'bundle_parts': 1,
            'qty_multiplier': 1,
        }]

def allocate_by_ratio(amount, product_list, price_map):

    prices = [price_map.get(p, 0) for p in product_list]
    total = sum(prices)

    if total == 0 or len(product_list) == 1:
        return [(product_list[0], round(amount, 2))]

    result = []
    allocated = 0.0
    for i, p in enumerate(product_list):
        if i == len(product_list) - 1:
            amt = round(amount - allocated, 2)
        else:
            amt = round(amount * prices[i] / total, 2)
            allocated += amt
        result.append((p, amt))
    return result

def get_order_info(rows_of_order):

    info = {}
    for row in rows_of_order:
        for key in ['Financial Status', 'Subtotal', 'Total', 'Discount Code',
                     'Discount Amount', 'Refunded Amount', 'Currency',
                     'Cancelled at', 'Created at', 'Paid at',
                     'Shipping Method', 'Payment References', 'Notes',
                     'Shipping Country', 'Shipping Province', 'Shipping City',
                     'Shipping', 'Fulfillment Status', 'Outstanding Balance',
                     'Name']:
            val = row.get(key, '').strip()
            if val and key not in info:
                info[key] = val
    return info

def should_skip_order(info):

    fs = info.get('Financial Status', '')

    if fs == 'pending':
        return True, 'pending'

    if fs == 'expired':
        return True, 'expired'

    cancelled = info.get('Cancelled at', '')
    fulfillment = info.get('Fulfillment Status', '')
    if cancelled and fulfillment != 'fulfilled':
        refunded = safe_float(info.get('Refunded Amount', '0') or 0)
        if fs in ('paid', 'refunded', 'partially_refunded') or refunded > 0:
            return False, ''
        return True, 'cancelled_unfulfilled'

    return False, ''

def search_notes_for_refund_product(notes, product_abbrevs):

    if not notes:
        return None
    lines = notes.split('\n')
    for line in lines:
        line_lower = line.lower()
        has_refund_kw = any(kw in line_lower for kw in [k.lower() for k in REFUND_KEYWORDS])
        if not has_refund_kw:
            continue
        for ab in product_abbrevs:
            if ab.lower() in line_lower:
                return ab
    return None

def process_order(order_name, rows, order_info, name_map, sku_map, price_map, discount_db):

    line_items = []

    for row in rows:
        cls_list = classify_lineitem(row, name_map, sku_map)
        if cls_list is None:
            continue

        qty = safe_int(row.get('Lineitem quantity', '1'))
        price = safe_float(row.get('Lineitem price', '0'))
        line_disc = safe_float(row.get('Lineitem discount', '0'))
        vendor = row.get('Vendor', '').strip()
        fulfillment = row.get('Lineitem fulfillment status', '').strip()

        cls = cls_list[0]
        is_bundle = cls.get('is_bundle', False)
        is_shipping = cls.get('is_shipping', False)
        is_consignment = cls.get('is_consignment', False)
        qty_mult = cls.get('qty_multiplier', 1)
        eff_qty = qty * qty_mult
        eff_price = round(price / qty_mult, 2) if qty_mult > 1 else price

        if is_shipping:

            total_shipping = round(price * qty, 2)
            li = {
                'order_name': order_name,
                'sku_raw': cls['sku_raw'], 'sku_abbrev': '运费',
                'base_sku': 'N/A', 'product_name': cls['product_name'],
                'qty_sold': 0, 'unit_price': total_shipping,
                'total_pre_disc': total_shipping, 'line_discount': 0.0,
                'is_consignment': False, 'consignment_type': '',
                'is_shipping': True, 'is_bundle': False, 'bundle_parts': 1,
                'vendor': vendor, 'fulfillment': fulfillment,
                'qty_returned': 0, 'receivable': 0.0,
                'refund_amount': 0.0, 'actual_received': 0.0,
            }
            line_items.append(li)
            continue

        li = {
            'order_name': order_name, 'sku_raw': cls['sku_raw'],
            'sku_abbrev': cls['sku_abbrev'], 'base_sku': cls['base_sku'],
            'product_name': cls['product_name'], 'qty_sold': eff_qty,
            'unit_price': eff_price, 'total_pre_disc': round(price * qty, 2),
            'line_discount': line_disc,
            'is_consignment': is_consignment,
            'consignment_type': cls.get('consignment_type', ''),
            'is_shipping': False, 'is_bundle': is_bundle,
            'bundle_parts': cls.get('bundle_parts', 1),
            'vendor': vendor, 'fulfillment': fulfillment,
            'qty_returned': 0, 'receivable': 0.0,
            'refund_amount': 0.0, 'actual_received': 0.0,
            'qty_mult': qty_mult,
            '_cls_list': cls_list if is_bundle else None,
            '_discount_scope_eligible': False,
        }
        line_items.append(li)

    if not line_items:
        return []

    total_line_disc = sum(it['line_discount'] for it in line_items)
    order_disc = sum(safe_float(row.get('Discount Amount', '0')) for row in rows)
    remaining_disc = round(order_disc - total_line_disc, 2)

    if remaining_disc > 0.01:

        disc_codes = order_info.get('Discount Code', '')
        scope = get_discount_scope(disc_codes, discount_db)

        if scope:
            eligible = [it for it in line_items
                        if not it['is_consignment'] and not it['is_shipping']
                        and it['line_discount'] == 0
                        and it['sku_abbrev'] in scope]
        else:
            eligible = [it for it in line_items
                        if not it['is_consignment'] and not it['is_shipping']
                        and it['line_discount'] == 0]

        for it in eligible:
            it['_discount_scope_eligible'] = True

        total_eligible_price = sum(it['total_pre_disc'] for it in eligible)
        if total_eligible_price > 0:
            allocated = 0.0
            for i, it in enumerate(eligible):
                if i == len(eligible) - 1:
                    it['line_discount'] = round(remaining_disc - allocated, 2)
                else:
                    ratio = it['total_pre_disc'] / total_eligible_price
                    disc = round(remaining_disc * ratio, 2)
                    it['line_discount'] = disc
                    allocated += disc

    for it in line_items:
        if it['is_consignment'] or it['is_shipping']:
            it['line_discount'] = 0.0

    items = []
    for it in line_items:
        if it['is_bundle'] and it.get('_cls_list'):
            cls_list = it['_cls_list']
            product_list = [cls['sku_abbrev'] for cls in cls_list]

            total_bundle_pre = it['total_pre_disc']
            bundle_disc = it['line_discount']
            net_amount = round(total_bundle_pre - bundle_disc, 2)

            pre_allocs = allocate_by_ratio(total_bundle_pre, product_list, price_map)
            net_allocs = allocate_by_ratio(net_amount, product_list, price_map)

            for i, cls in enumerate(cls_list):
                ab = cls['sku_abbrev']
                pre_amt = pre_allocs[i][1]
                net_amt = net_allocs[i][1]
                items.append({
                    'order_name': it['order_name'],
                    'sku_raw': it['sku_raw'], 'sku_abbrev': ab,
                    'base_sku': ab, 'product_name': cls['product_name'],
                    'qty_sold': it['qty_sold'],
                    'unit_price': round(pre_amt / it['qty_sold'], 2) if it['qty_sold'] > 0 else pre_amt,
                    'total_pre_disc': round(pre_amt, 2),
                    'line_discount': round(pre_amt - net_amt, 2),
                    'is_consignment': False, 'consignment_type': '',
                    'is_shipping': False, 'is_bundle': True,
                    'bundle_parts': len(cls_list),
                    'vendor': it['vendor'], 'fulfillment': it['fulfillment'],
                    'qty_returned': 0, 'receivable': round(net_amt, 2),
                    'refund_amount': 0.0, 'actual_received': 0.0,
                    '_discount_scope_eligible': it['_discount_scope_eligible'],
                })
        else:
            it['receivable'] = round(it['total_pre_disc'] - it['line_discount'], 2)
            it.pop('_cls_list', None)
            items.append(it)

    has_shipping_li = any(it.get("is_shipping") for it in items)
    header_shipping = safe_float(order_info.get("Shipping", 0))
    if header_shipping > 0.01 and not has_shipping_li:
        items.append({
            "order_name": order_name,
            "sku_raw": "HEADER_SHIPPING", "sku_abbrev": "运费",
            "base_sku": "N/A", "product_name": "订单头运费(来自 Shipping 字段)",
            "qty_sold": 0, "unit_price": header_shipping,
            "total_pre_disc": header_shipping, "line_discount": 0.0,
            "is_consignment": False, "consignment_type": "",
            "is_shipping": True, "is_bundle": False, "bundle_parts": 1,
            "vendor": "", "fulfillment": "",
            "qty_returned": 0, "receivable": header_shipping,
            "refund_amount": 0.0, "actual_received": 0.0,
        })

    refund_total = safe_float(order_info.get('Refunded Amount', '0'))
    fs = order_info.get('Financial Status', '')
    notes = order_info.get('Notes', '')
    is_bundle_order = any(it.get('is_bundle') for it in items)

    if fs == 'refunded' and refund_total > 0:

        ob = round(safe_float(order_info.get('Outstanding Balance', '0') or 0), 2)
        total_receivable = round(sum(it['receivable'] for it in items), 2)
        gap = round(total_receivable - round(refund_total, 2) - ob, 2)
        if abs(gap) <= 0.02:

            ob_rows = _find_unrefunded_subset(items, ob) if ob > 0.02 else None
            if ob_rows:
                for it in items:
                    if id(it) in ob_rows:
                        it['receivable'] = 0.0
                        it['refund_amount'] = 0.0
                        it['qty_returned'] = 0
                        it['_refund_note'] = (
                            f'⚠️未收款OB：本行为 Shopify Outstanding Balance ${ob:.2f}，'
                            f'款项未收到，应收/退款均记 0'
                        )
                    else:
                        it['qty_returned'] = it['qty_sold']
                        it['refund_amount'] = it['receivable']
            else:
                for it in items:
                    it['qty_returned'] = it['qty_sold']
                    it['refund_amount'] = it['receivable']
                if ob > 0.02:
                    for it in items:
                        if it['receivable'] > 0.01:
                            it['_refund_note'] = (
                                f'⚠️退款待核准：refunded订单含未收款OB${ob:.2f}'
                                f'（退款${refund_total:.2f}+OB=总应收），本行退款额含OB，请核对'
                            )
                            break
        else:
            gap_rows = _find_unrefunded_subset(items, gap)
            if gap_rows is not None:
                for it in items:
                    if id(it) in gap_rows:
                        it['refund_amount'] = 0.0
                        it['qty_returned'] = 0
                        it['_refund_note'] = (
                            f'⚠️退款待核准：订单状态refunded但本行未退款'
                            f'（总应收${total_receivable:.2f}−退款${refund_total:.2f}'
                            f'−OB${ob:.2f}=${gap:.2f}），请核对'
                        )
                    else:
                        it['qty_returned'] = it['qty_sold']
                        it['refund_amount'] = it['receivable']
            else:
                for it in items:
                    it['qty_returned'] = it['qty_sold']
                    it['refund_amount'] = it['receivable']
                for it in items:
                    if it['receivable'] > 0.01:
                        diff = round(round(refund_total, 2) + ob - total_receivable, 2)
                        it['_refund_note'] = (
                            f'⚠️退款待核准：refunded状态退款${refund_total:.2f}+OB${ob:.2f}'
                            f'与总应收${total_receivable:.2f}差${diff:.2f}且无法定位未退行，请人工核对'
                        )
                        break
    elif fs == 'partially_refunded' and refund_total > 0:
        _match_partial_refund(items, refund_total, notes, is_bundle_order)

    allocated = round(sum(it['refund_amount'] for it in items), 2)
    if allocated > refund_total + 0.005:
        candidates = [it for it in items if it['refund_amount']>0]
        remaining = round(refund_total,2)
        for idx,it in enumerate(candidates):
            part = remaining if idx==len(candidates)-1 else min(remaining,round(refund_total*it['refund_amount']/allocated,2))
            it['refund_amount'] = part
            it['qty_returned'] = _refund_units(it['qty_sold'],it['receivable'],part)
            it['_refund_note'] = '⚠️退款分摊待核：按实际退款总额暂分，核对未收款及订单备注'
            remaining = round(remaining-part,2)

    for it in items:
        it['actual_received'] = round(it['receivable'] - it['refund_amount'], 2)

    return items

def _find_unrefunded_subset(items, gap, tol=0.02):

    candidates = [it for it in items if it.get('receivable', 0) > tol]

    for it in candidates:
        if abs(it['receivable'] - gap) <= tol:
            return {id(it): it}

    n = len(candidates)
    for i in range(n):
        for j in range(i + 1, n):
            if abs(candidates[i]['receivable'] + candidates[j]['receivable'] - gap) <= tol:
                return {id(candidates[i]): candidates[i], id(candidates[j]): candidates[j]}
    return None

def _calc_qty_returned(qty_sold, receivable, refund_amount, tol=0.02):

    if qty_sold <= 0:
        return 0
    if refund_amount >= receivable - tol:
        return qty_sold
    unit_rec = receivable / qty_sold
    if unit_rec <= 0:
        return 0
    est_units = _refund_units(qty_sold, receivable, refund_amount)
    return max(0, min(qty_sold, est_units))

def _match_partial_refund(items, refund_total, notes, is_bundle_order):

    tol = 0.02
    refund_total = round(refund_total, 2)

    product_items = [it for it in items
                     if not it['is_consignment'] and not it['is_shipping']
                     and it['receivable'] > 0.01]
    if not product_items:
        return

    product_abbrevs = list(set(it['sku_abbrev'] for it in product_items))

    if notes:
        matched_product = search_notes_for_refund_product(notes, product_abbrevs)
        if matched_product:
            matched_items = [it for it in product_items if it['sku_abbrev'] == matched_product]
            if matched_items:
                target = matched_items[0]

                capped_refund = min(refund_total, target['receivable'])
                target['refund_amount'] = capped_refund
                target['qty_returned'] = _calc_qty_returned(
                    target['qty_sold'], target['receivable'], refund_total)
                diff_note = ''
                if refund_total > target['receivable']:
                    diff = round(refund_total - target['receivable'], 2)
                    diff_note = f'，退款超应收${diff:.2f}(疑似汇率差)'
                for it in items:
                    if it is target:
                        it['_refund_note'] = (
                            f'⚠️退款待核准：Notes指示{matched_product}退款${refund_total:.2f}'
                            f'(应收${target["receivable"]:.2f}){diff_note}，请手动核对退货数量和退款分摊'
                        )
                    elif it in product_items and it['sku_abbrev'] != matched_product:
                        it['_refund_note'] = f'退款匹配：Notes指示{matched_product}退款，本行未退款'
                return

    for it in product_items:
        if abs(it['receivable'] - refund_total) < tol:
            capped = min(refund_total, it['receivable'])
            it['refund_amount'] = capped
            it['qty_returned'] = _calc_qty_returned(
                it['qty_sold'], it['receivable'], refund_total)
            if is_bundle_order:
                it['_refund_note'] = (
                    f'⚠️退款待核准：精确匹配${refund_total:.2f}至{it["sku_abbrev"]}'
                    f'(应收${it["receivable"]:.2f})，请手动核对'
                )
            return

    n = len(product_items)
    for i in range(n):
        for j in range(i + 1, n):
            combo = product_items[i]['receivable'] + product_items[j]['receivable']
            if abs(combo - refund_total) < tol:
                product_items[i]['refund_amount'] = product_items[i]['receivable']
                product_items[i]['qty_returned'] = _calc_qty_returned(
                    product_items[i]['qty_sold'], product_items[i]['receivable'],
                    product_items[i]['receivable'])
                product_items[j]['refund_amount'] = product_items[j]['receivable']
                product_items[j]['qty_returned'] = _calc_qty_returned(
                    product_items[j]['qty_sold'], product_items[j]['receivable'],
                    product_items[j]['receivable'])
                if is_bundle_order:
                    product_items[i]['_refund_note'] = (
                        f'⚠️退款待核准：组合匹配${refund_total:.2f}'
                        f'={product_items[i]["sku_abbrev"]}+{product_items[j]["sku_abbrev"]}，请手动核对'
                    )
                return

    if is_bundle_order:
        best_item = None
        best_diff = float('inf')
        for it in product_items:
            diff = abs(it['receivable'] - refund_total)
            if diff < best_diff:
                best_diff = diff
                best_item = it
        if best_item:
            capped = min(refund_total, best_item['receivable'])
            best_item['refund_amount'] = capped
            best_item['qty_returned'] = _calc_qty_returned(
                best_item['qty_sold'], best_item['receivable'], refund_total)
            diff_note = ''
            if refund_total > best_item['receivable']:
                diff = round(refund_total - best_item['receivable'], 2)
                diff_note = f'，超应收${diff:.2f}(疑似汇率差)'
            best_item['_refund_note'] = (
                f'⚠️退款待核准：最接近匹配${refund_total:.2f}至{best_item["sku_abbrev"]}'
                f'(应收${best_item["receivable"]:.2f}，差额${best_diff:.2f}){diff_note}，请手动核对'
            )
            return

    total_rec = sum(it['receivable'] for it in product_items)
    if total_rec > 0:
        remaining = refund_total
        for idx, it in enumerate(product_items):
            if idx == len(product_items) - 1:
                alloc = round(remaining, 2)
            else:
                alloc = round(refund_total * it['receivable'] / total_rec, 2)
            capped = min(alloc, it['receivable'])
            it['refund_amount'] = capped
            it['qty_returned'] = _calc_qty_returned(
                it['qty_sold'], it['receivable'], alloc)
            remaining -= alloc
        if is_bundle_order:
            for it in product_items:
                it['_refund_note'] = f'⚠️退款待核准：按比例分摊${it["refund_amount"]:.2f}，请手动核对'

def _parse_gateway_date(date_str):

    if not date_str:
        return None
    date_str = date_str.strip()[:10]
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%d/%m/%Y', '%m/%d/%Y'):
        try:
            return datetime.strptime(date_str, fmt).date()
        except ValueError:
            continue
    return None

def load_gateway_data(paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows, site):

    gateway_map = {}
    gateway_all = {}

    payoneer_site_store = {'US': 'a2f86bda9131df0c5f3e66864448404e65c86b9c68e5692eca4e658d8741e663', 'CA': '33871e818257663b84466359ed70c49752409aa292e974c1a1c43cdf408c90c1'}
    target_store = payoneer_site_store.get(site, '')
    for row in payoneer_rows:

        store = (row.get('storeName', '') or '').strip()
        if target_store and sha256(store.encode()).hexdigest() != target_store:
            continue
        ptype = (row.get('postingType', '') or '').strip().upper()

        if ptype not in ('DEBIT', 'REFUND', 'DISPUTE'):
            continue

        if 'FEE' in ptype:
            continue
        mtid = (row.get('merchantTransactionId', '') or '').strip()
        if not mtid:
            continue
        amt = safe_float(row.get('originalAmount', '0'))
        cur = (row.get('originalAmountCurrency', '') or '').strip()

        if amt == 0:
            amt = safe_float(row.get('billingAmount', '0'))
            if cur == '':
                cur = (row.get('billingAmountCurrency', '') or '').strip()
        if amt == 0:
            continue

        if ptype == 'REFUND':
            amt = -abs(amt)
        is_dispute = (ptype == 'DISPUTE')
        amt_usd = safe_float(row.get('billingAmount', '0'))
        if ptype == 'REFUND':
            amt_usd = -abs(amt_usd)
        pdate_str = (row.get('payoutDate', '') or '')[:10]
        pdate = _parse_gateway_date(pdate_str)

        raw_record = {
            'gateway': 'Payoneer', 'amount': amt, 'currency': cur,
            'amount_usd': amt_usd, 'date': pdate, 'source_file': 'Payoneer Sheet', 'ref': mtid,
            'dispute': is_dispute,
        }
        raw_record['txn_type'] = ptype
        gateway_all.setdefault(mtid, []).append(raw_record)

        if mtid in gateway_map:
            gateway_map[mtid]['amount'] += amt
            gateway_map[mtid]['amount_usd'] += amt_usd
            gateway_map[mtid]['dispute'] = gateway_map[mtid].get('dispute', False) or is_dispute
            if pdate and (not gateway_map[mtid]['date'] or pdate > gateway_map[mtid]['date']):
                gateway_map[mtid]['date'] = pdate
        else:
            gateway_map[mtid] = {
                'gateway': 'Payoneer',
                'amount': amt,
                'currency': cur,
                'amount_usd': amt_usd,
                'date': pdate,
                'dispute': is_dispute,
            }

    paypal_site_shop = {'US': '5549d3ea0f99eb85fede421253bd95b8d01b8e1997f6da4a7470a3a453210df0', 'CA': '1c0c396a438343793eec63d0284b396bfc13d09f063abbfd3422e30f5a82bc16'}
    target_shop = paypal_site_shop.get(site, '')

    pp_cols = {}
    if paypal_rows:
        for key in paypal_rows[0].keys():
            if not key:
                continue
            kl = key.lower().replace(' ', '').replace('　', '')
            if '交易id' in key or kl == 'transactionid':
                pp_cols['txn_id'] = key
            elif '自訂編號' in key or '自定义编号' in key or kl == 'customnumber':
                pp_cols['custom'] = key
            elif '類型' in key or '类型' in key or kl == 'type':
                pp_cols['gtype'] = key
            elif '總額' in key or '总额' in key or kl == 'gross':
                pp_cols['gross'] = key
            elif '貨幣' in key or '货币' in key or kl == 'currency':
                pp_cols['cur'] = key
            elif '日期' in key or kl == 'date':
                pp_cols['date'] = key

    for row in paypal_rows:

        gross = safe_float(row.get(pp_cols.get('gross', ''), '0'))
        if gross == 0:
            continue
        gtype = (row.get(pp_cols.get('gtype', ''), '') or '').strip()

        kind = gtype.casefold()
        is_payment = '付款' in gtype or kind in ('general payment','express checkout payment','website payment',
                                                 'mobile payment','subscription payment','preapproved payment bill user payment')
        is_refund = '退款' in gtype or 'refund' in kind
        is_release = '審核解除' in gtype or '审核解除' in gtype or kind=='reversal of general account hold'

        is_dispute = ('糾紛' in gtype or '纠纷' in gtype
                      or '撤銷' in gtype or '撤销' in gtype or any(k in kind for k in ('dispute','chargeback','payment reversal','reversal of payment')))
        is_general = gtype in ('一般付款', '一般退款', '一般')
        if not (is_payment or is_refund or is_release or is_dispute or is_general):
            continue

        custom_val = (row.get(pp_cols.get('custom', ''), '') or '').strip()
        session_id = ''
        shop_id = ''
        if custom_val:
            try:
                data = json.loads(custom_val)
                session_id = data.get('session_id', '')
                shop_id = str(data.get('shop_id', ''))
            except (json.JSONDecodeError, TypeError):
                pass

        if not session_id:
            continue

        if target_shop and sha256(shop_id.encode()).hexdigest() != target_shop:
            continue

        cur = (row.get(pp_cols.get('cur', ''), '') or '').strip()
        pdate_str = (row.get(pp_cols.get('date', ''), '') or '')[:10]
        pdate = _parse_gateway_date(pdate_str)
        txn_id = (row.get(pp_cols.get('txn_id', ''), '') or '') if 'txn_id' in pp_cols else ''

        raw_record = {
            'gateway': 'PayPal', 'amount': gross, 'currency': cur,
            'amount_usd': 0.0, 'date': pdate, 'source_file': 'PayPal Sheet', 'ref': session_id,
            'dispute': is_dispute,
        }
        raw_record['txn_type'] = gtype
        raw_record['fees'] = [('PayPal 費用', -safe_float(row.get('費用') or row.get('费用') or row.get('Fee')), cur)]
        gateway_all.setdefault(session_id, []).append(raw_record)

        if session_id in gateway_map:
            gateway_map[session_id]['amount'] += gross
            gateway_map[session_id]['dispute'] = gateway_map[session_id].get('dispute', False) or is_dispute
            if pdate and (not gateway_map[session_id]['date'] or pdate > gateway_map[session_id]['date']):
                gateway_map[session_id]['date'] = pdate
        else:
            gateway_map[session_id] = {
                'gateway': 'PayPal',
                'amount': gross,
                'currency': cur,
                'amount_usd': 0.0,
                'date': pdate,
                'dispute': is_dispute,
            }

    for row in ocean_rows:
        oid = (row.get('账户订单号', '') or '').strip()
        if not oid:
            continue
        bamount = safe_float(row.get('记账金额', '0'))
        if bamount == 0:
            continue
        ttype = (row.get('交易类型', '') or '').strip()

        if not ttype:
            continue

        is_dispute = '调单' in ttype
        cur = 'USD'
        tdate_str = (row.get('交易时间', '') or '')[:10]
        pdate = _parse_gateway_date(tdate_str)

        raw_record = {
            'gateway': 'Oceanpayment', 'amount': bamount, 'currency': cur,
            'amount_usd': bamount, 'date': pdate, 'source_file': 'Oceanpayment Sheet', 'ref': oid,
            'dispute': is_dispute,
        }
        raw_record['txn_type'] = ttype
        raw_record['fees'] = [
            ('Oceanpayment '+field, safe_float(row.get(field)), row.get('结算币种') or cur)
            for field in ('手续费', '退款处理费', '拒付处理费')
        ]
        gateway_all.setdefault(oid, []).append(raw_record)

        if oid in gateway_map:
            gateway_map[oid]['amount'] += bamount
            gateway_map[oid]['amount_usd'] += bamount
            gateway_map[oid]['dispute'] = gateway_map[oid].get('dispute', False) or is_dispute
            if pdate and (not gateway_map[oid]['date'] or pdate > gateway_map[oid]['date']):
                gateway_map[oid]['date'] = pdate
        else:
            gateway_map[oid] = {
                'gateway': 'Oceanpayment',
                'amount': bamount,
                'currency': cur,
                'amount_usd': bamount,
                'date': pdate,
                'dispute': is_dispute,
            }

    def _parse_currency_amount(val):

        if not val or val == 'None':
            return 0.0
        s = str(val).strip()

        import re as _re
        m = _re.match(r'^[A-Za-z]{3}\s*', s)
        if m:
            s = s[m.end():]
        return safe_float(s)

    for row in lianlian_rows:
        mid = (row.get('Merchant Order ID', '') or '').strip()
        if not mid:
            continue
        status = (row.get('Status', '') or '').strip()

        if status in ('Failed', 'Canceled'):
            continue
        amount = safe_float(row.get('Amount', '0'))
        if amount == 0:
            continue
        refunded = _parse_currency_amount(row.get('Amount Refunded', ''))

        net_amount = round(amount - refunded, 2)
        cur = (row.get('Currency', '') or '').strip() or 'USD'

        ll_date_key = next((k for k in row.keys() if 'Payment success date' in k), '')
        pdate_str = (row.get(ll_date_key, '') or '')[:10]
        pdate = _parse_gateway_date(pdate_str)

        is_dispute = False

        raw_record = {
            'gateway': 'LianLianGlogal', 'amount': net_amount, 'currency': cur,
            'amount_usd': net_amount, 'date': pdate, 'source_file': 'LianLianGlogal Sheet', 'ref': mid,
            'dispute': is_dispute,
        }
        raw_record['txn_type'] = status
        raw_record['fees'] = [('连连 '+field, safe_float(row.get(field)), cur)
                              for field in ('Payment Fee', 'Refund Fee')]
        gateway_all.setdefault(mid, []).append(raw_record)

        if mid in gateway_map:
            gateway_map[mid]['amount'] += net_amount
            gateway_map[mid]['amount_usd'] += net_amount
            gateway_map[mid]['dispute'] = gateway_map[mid].get('dispute', False) or is_dispute
            if pdate and (not gateway_map[mid]['date'] or pdate > gateway_map[mid]['date']):
                gateway_map[mid]['date'] = pdate
        else:
            gateway_map[mid] = {
                'gateway': 'LianLianGlogal',
                'amount': net_amount,
                'currency': cur,
                'amount_usd': net_amount,
                'date': pdate,
                'dispute': is_dispute,
            }

    shopify_site_prefix = {'US': '#MB', 'CA': '#CA'}
    for row in shopify_rows:
        order = (row.get('Order', '') or '').strip()
        if not order:
            continue

        sp_type = (row.get('Type', '') or '').strip().lower()
        if not sp_type:
            continue

        if sp_type == 'charge':
            sign = 1
        elif sp_type in ('refund', 'chargeback'):
            sign = -1
        else:
            continue
        is_dispute = (sp_type == 'chargeback')
        pamt = safe_float(row.get('Presentment Amount', '0'))
        if pamt == 0:
            continue
        signed = round(pamt * sign, 2)
        cur = (row.get('Presentment Currency', '') or '').strip() or 'USD'

        amt_usd = signed if cur == 'USD' else 0.0

        sp_date_key = next((k for k in row.keys() if k.strip().lower() == 'payout date'), '')
        pdate_str = (row.get(sp_date_key, '') or '')[:10]
        pdate = _parse_gateway_date(pdate_str)

        raw_record = {
            'gateway': 'ShopifyPayment', 'amount': signed, 'currency': cur,
            'amount_usd': amt_usd, 'date': pdate, 'source_file': 'shopifypayment Sheet', 'ref': order,
            'dispute': is_dispute,
        }
        raw_record['txn_type'] = sp_type
        raw_record['fees'] = [('Shopify Payments Fee', safe_float(row.get('Fee')), row.get('Currency'))]
        gateway_all.setdefault(order, []).append(raw_record)

        if order in gateway_map:
            gateway_map[order]['amount'] += signed
            gateway_map[order]['amount_usd'] += amt_usd
            gateway_map[order]['dispute'] = gateway_map[order].get('dispute', False) or is_dispute
            if pdate and (not gateway_map[order]['date'] or pdate > gateway_map[order]['date']):
                gateway_map[order]['date'] = pdate
        else:
            gateway_map[order] = {
                'gateway': 'ShopifyPayment',
                'amount': signed,
                'currency': cur,
                'amount_usd': amt_usd,
                'date': pdate,
                'dispute': is_dispute,
            }

    return gateway_map, gateway_all

def match_order_gateways(payment_ref, gateway_map, order_name=''):

    if not gateway_map:
        return None
    acc = {
        'gateway': '', 'amount': 0.0, 'amount_usd': 0.0, 'date': None,
        'date_clean': None,
        'paypal_amount': 0.0, 'paypal_amount_usd': 0.0,
        'payoneer_amount': 0.0, 'payoneer_amount_usd': 0.0,
        'ocean_amount': 0.0, 'ocean_amount_usd': 0.0,
        'lianlian_amount': 0.0, 'lianlian_amount_usd': 0.0,
        'shopify_amount': 0.0, 'shopify_amount_usd': 0.0,
        'has_dispute': False,
    }
    for gw_key, g in gateway_map.items():

        if gw_key in payment_ref or (order_name and gw_key == order_name):
            gw_name = g.get('gateway', '')
            amt = g.get('amount', 0.0) or 0.0
            amt_usd = g.get('amount_usd', 0.0) or 0.0
            acc['amount'] += amt
            acc['amount_usd'] += amt_usd
            if g.get('dispute', False):
                acc['has_dispute'] = True
            if gw_name == 'PayPal':
                acc['paypal_amount'] += amt
                acc['paypal_amount_usd'] += amt_usd
            elif gw_name == 'Payoneer':
                acc['payoneer_amount'] += amt
                acc['payoneer_amount_usd'] += amt_usd
            elif gw_name == 'Oceanpayment':
                acc['ocean_amount'] += amt
                acc['ocean_amount_usd'] += amt_usd
            elif gw_name == 'LianLianGlogal':
                acc['lianlian_amount'] += amt
                acc['lianlian_amount_usd'] += amt_usd
            elif gw_name == 'ShopifyPayment':
                acc['shopify_amount'] += amt
                acc['shopify_amount_usd'] += amt_usd
            if gw_name and gw_name not in acc['gateway'].split('+'):
                acc['gateway'] = f"{acc['gateway']}+{gw_name}" if acc['gateway'] else gw_name
            gdate = g.get('date')
            if gdate and (not acc['date'] or gdate > acc['date']):
                acc['date'] = gdate

            if gdate and not g.get('dispute', False):
                if not acc['date_clean'] or gdate > acc['date_clean']:
                    acc['date_clean'] = gdate
    if not acc['gateway'] and acc['amount'] == 0:
        return None
    return acc

def get_prev_month(settle_month):

    try:
        y, m = map(int, settle_month.split('-'))
        m -= 1
        if m == 0:
            m = 12
            y -= 1
        return f'{y}-{m:02d}'
    except (ValueError, IndexError):
        return ''

def _prior_refund_deltas(items, history):

    previous = {key: safe_float(value.get('refund_amount')) for key,value in history.items()}
    for item in items:
        key = f"{item['order_name']}-{item['sku_abbrev']}"
        total = item['refund_amount']
        applied = min(total, max(0,previous.get(key,0)))
        previous[key] = round(previous.get(key,0)-applied,2)
        item['_period_refund'] = round(total-applied,2)

def load_ok_xlsm_as_snapshot(ok_xlsm_path, expected_site=None, expected_month=None):

    import openpyxl
    wb = openpyxl.load_workbook(ok_xlsm_path, data_only=True)
    if expected_site or expected_month:
        cfg = wb['站点配置']
        if ((expected_site and str(cfg['B1'].value).strip().upper()!=expected_site)
                or (expected_month and str(cfg['B3'].value).strip()!=expected_month)):
            wb.close()
            raise ValueError(f'历史定稿的站点或结算月不符：{ok_xlsm_path}')
    if '订单明细' not in wb.sheetnames:
        wb.close()
        raise ValueError(f'{ok_xlsm_path} 缺少订单明细，无法作为结转源')
    ws = wb['订单明细']
    results = {}
    for r in range(3, ws.max_row + 1):
        order = ws.cell(row=r, column=4).value
        sku = ws.cell(row=r, column=5).value
        if not order or not sku:
            continue
        order = str(order).strip()
        sku = str(sku).strip()
        key = f'{order}-{sku}'
        previous = results.get(key)
        results[key] = {
            'order_name': order,
            'sku_abbrev': sku,
            'confirmed': str(ws.cell(row=r, column=22).value or '').strip(),
            'gateway': str(ws.cell(row=r, column=23).value or '').strip(),
            'payment_status': str(ws.cell(row=r, column=24).value or '').strip(),
            'audit_flag': str(ws.cell(row=r, column=26).value or '').strip(),
            'refund_amount': safe_float(ws.cell(row=r, column=13).value),
            'received': safe_float(ws.cell(row=r, column=14).value),
            'sold': safe_float(ws.cell(r,8).value), 'returned': safe_float(ws.cell(r,9).value),
            'receivable': safe_float(ws.cell(r,12).value),
            'financial_status': str(ws.cell(row=r, column=18).value or '').strip(),
            'settlement_month': str(ws.cell(row=r, column=20).value or '').strip(),
        }
        if previous:
            results[key]['refund_amount'] += previous['refund_amount']
            results[key]['received'] += previous['received']
            for field in ('sold','returned','receivable'):
                results[key][field] += previous[field]
            if not previous['confirmed']:
                results[key]['confirmed'] = ''
    wb.close()
    return results

def _refund_units(qty, receivable, refund):

    from decimal import Decimal
    units = int(qty)
    if units <= 0 or receivable <= 0 or refund <= 0:
        return 0
    fraction = Decimal(str(refund)) * units / Decimal(str(receivable))
    whole = int(fraction)
    return min(units, whole + int(fraction - whole >= Decimal('0.70')))

def _pay_value(value):
    if value is None or isinstance(value, bool):
        return None
    try:
        return float(str(value).strip().replace(',', ''))
    except ValueError:
        return None

def _gateway_rows(records, reference, order):
    return [record for ref, group in records.items()
            if ref and (ref == order or ref in reference) for record in group]

def generate_accounting_voucher(template_path, all_months=False, settle_month=None):

    wb = load_workbook(template_path, data_only=True)
    try:
        if not {'订单明细','按订单汇总'}.issubset(wb.sheetnames):
            return 'CA', {}
        site = str(wb['站点配置']['B1'].value).strip().upper()
        currency = 'USD' if site == 'US' else 'CAD'
        _, gateway_all = load_gateway_data(*_read_gateway_sheet_rows(wb), site)
        def table(name):
            rows = iter(wb[name].values)
            next(rows)
            headers = next(rows)
            return [dict(zip(headers,row)) for row in rows]
        summary = {str(r['订单号']): r for r in table('按订单汇总') if r['订单号']}
        details = table('订单明细')
    finally:
        wb.close()
    groups = {}
    processed = defaultdict(list)
    collectible = {'运输险','运费','延保服务','延长保修','测试'}
    columns = {'Payoneer':'payoneer', 'PayPal':'paypal', 'Oceanpayment':'ocean',
               'LianLianGlogal':'lianlian','ShopifyPayment':'shopify'}
    def entry(key):
        if key not in groups:
            groups[key] = dict.fromkeys(['qty','received','received_no_gw']+
                [f'{channel}_{unit}' for channel in columns.values() for unit in ('cad','usd')], 0.0)
            groups[key].update(orders=set(), notes=set())
        return groups[key]
    for r in details:
        order, sku = str(r['订单号'] or ''), str(r['简称'] or '')
        confirm = str(r['收入确认'] or '').strip()
        if confirm == '本月已确认' and settle_month:
            y,m = map(int,settle_month.split('-'))
            confirm = f'{y}年{m}月确认收入'
        match = re.match(r'(?:(\d{4})年)?(\d{1,2})月', confirm)
        if not order or not sku or not match:
            continue
        year, month = (int(match[1]) if match[1] else None), int(match[2])
        if settle_month and (year,month) != tuple(map(int,settle_month.split('-'))):
            continue
        key = ((year,month), sku)
        g = entry(key)
        paid = _pay_value(r['款项状态'])
        recv = safe_float(r[f'实收金额({currency})'])
        due = safe_float(r[f'折后应收({currency})'])
        sold, returned = safe_float(r['销售数量']), safe_float(r['退货数量'])
        amount = recv if paid is None else paid
        qty = sold - returned
        flag = str(r.get('审核标记') or '')
        if paid is None and str(r['款项状态'] or '').strip() != '款项已收到':
            g['orders'].add(order)
            g['notes'].add('款项状态待核，暂按明细实收')
        if paid is not None:
            if paid > 0:
                qty = sold
            elif paid < 0:
                if '已收款' in confirm and '发生退款' in confirm and '补入往月' == r['结算类型']:

                    amount = round(due + paid, 2)
                    qty = sold - returned
                else:
                    qty = -_refund_units(sold, due, abs(paid))
            elif '发生退款' in confirm:
                qty = 0
        if sku in collectible:
            qty = 0
        g['qty'] += qty
        g['received'] += amount
        processed[(order,(year,month))].append((key,amount,str(r.get('网关') or ''),due,flag))
    for (order,period), rows in processed.items():
        s = summary.get(order,{})
        ref = str(s.get('Payment Ref') or '')
        records = [t for t in _gateway_rows(gateway_all,ref,order) if not t['dispute']]
        local = defaultdict(float)
        for t in records:
            if t['currency']==currency or site=='US' and t['gateway']=='Payoneer':
                local[t['gateway']] += t['amount']
        pn_local = local['Payoneer']
        pn_usd = sum(t['amount_usd'] for t in records if t['gateway']=='Payoneer')
        for key,amount,label,_,_ in rows:
            g=entry(key)
            names = [name for name in (label or str(s.get('网关') or '')).split('+') if name in columns]
            if not names:
                names = [name for name,val in local.items() if val]
            if len(names)==1:
                split={names[0]:amount}
            else:
                total=sum(local[n] for n in names)
                split={n:round(amount*local[n]/total,2) for n in names} if total else {}
                if split:
                    first=max(names,key=lambda n:abs(local[n]))
                    split[first]+=round(amount-sum(split.values()),2)
            if not split and amount:
                g['orders'].add(order)
                g['notes'].add('缺少可核对的收款网关')
            for channel,share in split.items():
                base=columns[channel]
                if base in ('paypal','payoneer','shopify'):
                    g[base+'_cad'] += share
                if site=='US' or base in ('ocean','lianlian') and currency=='USD':
                    g[base+'_usd'] += share
                elif base=='payoneer' and pn_local:
                    g['payoneer_usd'] += round(share*pn_usd/pn_local,2)
        if site != 'US':
            continue
        fx=round(sum(t['amount_usd']-t['amount'] for t in records
                     if t['gateway']=='Payoneer' and t['currency']=='USD' and t['amount_usd']),2)
        if not fx:
            continue

        weights = defaultdict(float)
        for key, _, _, due, _ in rows:
            if due > 0 and key[1] not in collectible | {'配件','A2单话筒','A2双话筒'}:
                weights[key] += due
        if weights:
            from decimal import Decimal, ROUND_HALF_UP
            basis = sum(Decimal(str(round(w,2))) for w in weights.values())
            left = fx
            allocations = {}
            for idx,(key,weight) in enumerate(weights.items()):
                amount = (Decimal(str(fx))*Decimal(str(round(weight,2)))/basis).quantize(
                    Decimal('0.01'), rounding=ROUND_HALF_UP)
                allocations[key] = left if idx==len(weights)-1 else float(amount)
                left = round(left-allocations[key],2)
        else:
            allocations = {(period,'汇兑损益（待分SKU）'):fx}
        for key,value in allocations.items():
            g=entry(key)
            g['received']+=value
            g['payoneer_usd']+=value
            g['orders'].add(order)
            g['notes'].add('已计入实收的 Payoneer 汇兑损益')
    return site, groups

def write_accounting_voucher(template_path, voucher_data, site, fee_export=None):

    is_xlsm = template_path.lower().endswith('.xlsm')
    wb = load_workbook(template_path, keep_vba=is_xlsm)

    if '会计凭证底稿' in wb.sheetnames:
        del wb['会计凭证底稿']

    ws = wb.create_sheet('会计凭证底稿')

    hdr_font = Font(name='Microsoft YaHei', bold=True, size=11, color='FFFFFF')
    hdr_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    data_font = Font(name='Microsoft YaHei', size=10)
    d_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    d_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    money_fmt = '#,##0.00'
    thin = Border(left=Side('thin'), right=Side('thin'),
                  top=Side('thin'), bottom=Side('thin'))
    sum_font = Font(name='Microsoft YaHei', bold=True, size=11)
    sum_fill = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')

    is_us = (site == 'US')
    cur = 'USD' if is_us else 'CAD'

    if is_us:
        headers = [
            '确认月份', 'SKU简称', '实际销售数量',
            f'实收金额(USD)',
            f'Payoneer(USD)', f'PayPal(USD)',
            f'Oceanpayment(USD)', f'LianLianGlogal(USD)', f'ShopifyPayment(USD)',
            '差异', '关联订单', '备注',
        ]
    else:
        headers = [
            '确认月份', 'SKU简称', '实际销售数量',
            f'实收金额(CAD)',
            f'Payoneer(CAD)', 'Payoneer(USD)', f'PayPal(CAD)',
            f'Oceanpayment(USD)', f'LianLianGlogal(USD)', f'ShopifyPayment(USD)',
            '差异', '关联订单', '备注',
        ]

    for col, h in enumerate(headers, 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = hdr_align
        c.border = thin

    def _voucher_sort_key(x):
        confirm, abbrev = x
        if isinstance(confirm, tuple):
            year, month = confirm
            year_key = 9999 if year is None else year
            month_key = (year_key, month)
        else:
            month_key = (9999, 9999)
        sku_key = _sku_rank(abbrev)
        return (month_key, sku_key, abbrev)

    sorted_keys = sorted(voucher_data.keys(), key=_voucher_sort_key)

    data_start = 3
    row_num = data_start

    for key in sorted_keys:
        d = voucher_data[key]
        confirm, abbrev = key

        if isinstance(confirm, tuple):
            year, month = confirm
            confirm_display = f'{year}年{month}月' if year is not None else f'{month}月'
        elif isinstance(confirm, int):
            confirm_display = f'{confirm}月'
        else:
            confirm_display = confirm

        if is_us:

            gw_total = d['payoneer_usd'] + d['paypal_cad'] + d['ocean_usd'] + d['lianlian_usd'] + d['shopify_usd']
            diff = round(d['received'] - d.get('received_no_gw', 0.0) - gw_total, 2)
            vals = [
                confirm_display, abbrev, (None if is_us and abbrev in {'测试','运费','延长保修','运输险','延保服务'} else round(d['qty'], 2)),
                round(d['received'], 2),
                round(d['payoneer_usd'], 2),
                round(d['paypal_cad'], 2),
                round(d['ocean_usd'], 2),
                round(d['lianlian_usd'], 2),
                round(d['shopify_usd'], 2),
                diff,
                ', '.join(sorted(d['orders'])),
                '；'.join(sorted(d.get('notes', ()))),
            ]
        else:
            gw_total = d['payoneer_cad'] + d['paypal_cad'] + d['shopify_cad']
            diff = round(d['received'] - d.get('received_no_gw', 0.0) - gw_total, 2)
            vals = [
                confirm_display, abbrev, (None if is_us and abbrev in {'测试','运费','延长保修','运输险','延保服务'} else round(d['qty'], 2)),
                round(d['received'], 2),
                round(d['payoneer_cad'], 2),
                round(d['payoneer_usd'], 2),
                round(d['paypal_cad'], 2),
                round(d['ocean_usd'], 2),
                round(d['lianlian_usd'], 2),
                round(d['shopify_usd'], 2),
                diff,
                ', '.join(sorted(d['orders'])),
                '；'.join(sorted(d.get('notes', ()))),
            ]

        if is_us:
            money_cols = (4, 5, 6, 7, 8, 9, 10)
        else:
            money_cols = (4, 5, 6, 7, 8, 9, 10, 11)

        for col, val in enumerate(vals, 1):
            c = ws.cell(row=row_num, column=col, value=val)
            c.font = data_font
            c.border = thin
            c.alignment = d_left if col == 1 else d_align
            if col in money_cols:
                c.number_format = money_fmt

        row_num += 1

    last_data = max(data_start, row_num - 1)

    for col in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col)
        c.font = sum_font
        c.fill = sum_fill
        c.border = thin
        c.alignment = d_left if col == 1 else d_align
    ws.cell(row=1, column=1, value='合计')

    if is_us:
        subtotal_cols_v = [3, 4, 5, 6, 7, 8, 9, 10]
        money_cols_sub = (4, 5, 6, 7, 8, 9, 10)
    else:
        subtotal_cols_v = [3, 4, 5, 6, 7, 8, 9, 10, 11]
        money_cols_sub = (4, 5, 6, 7, 8, 9, 10, 11)

    for col in subtotal_cols_v:
        cl = get_column_letter(col)
        c = ws.cell(row=1, column=col)
        c.value = f'=SUBTOTAL(9,{cl}{data_start}:{cl}{last_data})'
        if col in money_cols_sub:
            c.number_format = money_fmt

    if is_us:
        widths = {1: 14, 2: 10, 3: 14, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 16, 10: 14, 11: 40, 12: 30}
    else:
        widths = {1: 14, 2: 10, 3: 14, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 16, 10: 16, 11: 14, 12: 40, 13: 30}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = 'A3'

    if fee_export:
        fee_export(wb)
    wb.save(template_path)
    wb.close()

def write_output(template_path, all_items, order_info_cache, currency, settle_month, discount_db, prev_snapshot, gateway_map=None, gateway_all=None, source_tables=None):

    is_xlsm = template_path.lower().endswith('.xlsm')
    wb = load_workbook(template_path, keep_vba=is_xlsm)
    apply_source_tables(wb, source_tables or {})

    for sname in ['订单明细', 'SKU分类汇总', '按订单汇总', '会计凭证底稿', '网关对账']:
        if sname in wb.sheetnames:
            del wb[sname]

    cur = currency

    try:
        _sm = str(settle_month).split('-')
        sm_year, sm_month = int(_sm[0]), int(_sm[1])
    except (ValueError, IndexError, AttributeError):
        sm_year, sm_month = datetime.now().year, datetime.now().month

    hdr_font = Font(name='Microsoft YaHei', bold=True, size=11, color='FFFFFF')
    hdr_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    data_font = Font(name='Microsoft YaHei', size=10)
    d_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    d_left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    money_fmt = '#,##0.00'
    thin = Border(left=Side('thin'), right=Side('thin'),
                  top=Side('thin'), bottom=Side('thin'))
    cons_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    ref_fill = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')

    warn_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    both_fill = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
    ship_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    cross_fill = PatternFill(start_color='D9E2F3', end_color='D9E2F3', fill_type='solid')
    sum_font = Font(name='Microsoft YaHei', bold=True, size=11)
    sum_fill = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')

    matched_refs = set()

    difference_allocated = defaultdict(float)
    received_weight = defaultdict(float)
    weight_last = {}
    period_refunds = defaultdict(float)
    order_total_rec = defaultdict(float)
    order_has_shipping = defaultdict(bool)
    order_region = {}
    for it in all_items:
        period_refunds[it['order_name']] += it.get('_period_refund',it['refund_amount'])
        order_total_rec[it['order_name']] += it['actual_received']
        weight = max(0.0,it['actual_received'])
        received_weight[it['order_name']] += weight
        if weight:
            weight_last[it['order_name']] = it

        if it.get('is_shipping'):
            order_has_shipping[it['order_name']] = True

    for oname, info in order_info_cache.items():
        country = info.get('Shipping Country', '').strip()
        if country == 'CA':
            order_region[oname] = 'CA'
        elif country and country != 'US':
            order_region[oname] = f'非美-{country}'
        else:
            order_region[oname] = 'US'

    ws1 = wb.create_sheet('订单明细')

    headers1 = [
        '序号', '唯一编码', '付款日期', '订单号', '简称', '原始SKU', '商品名称',
        '销售数量', '退货数量', '实际销售数量',
        f'单价(折前{cur})', f'折后应收({cur})', f'退款金额({cur})', f'实收金额({cur})',
        f'订单总应收({cur})', '是否代收', '地区标识', '订单状态', '履约状态',
        '结算月', '结算类型', '收入确认', '网关', '款项状态', '备注', '审核标记'
    ]
    n_cols1 = len(headers1)

    data_start_row = 3
    row_num = data_start_row
    for i, it in enumerate(all_items, 1):
        remarks = [it['_review_note']] if it.get('_review_note') else []
        if it['is_consignment']:
            remarks.append('代收(不参与折扣)')
        if it.get('is_bundle'):
            remarks.append('组合SKU拆分')
        if it.get('is_shipping'):
            remarks.append('运费(不参与折扣)')
        if it['qty_returned'] > 0:
            remarks.append(f'退货{it["qty_returned"]}件')
        if it['refund_amount'] > 0:
            remarks.append(f'退款${it["refund_amount"]:.2f}')
        if order_has_shipping.get(it['order_name']):
            remarks.append('含国际运费(非美地区代发)')
        raw_note = order_info_cache.get(it['order_name'],{}).get('Notes','')
        if raw_note and (it['refund_amount'] or it.get('_review_note')):
            remarks.append(str(raw_note))
        if it.get('_refund_note'):
            remarks.append(it['_refund_note'])
        if it.get('_discount_scope_eligible') and not it.get('is_bundle'):

            pass

        unique_code = f'{it["order_name"]}-{it["sku_abbrev"]}'
        order_total = round(order_total_rec[it['order_name']], 2)
        region = order_region.get(it['order_name'], 'US')
        settle_type = it.get('_settlement_type', '正常销售')
        confirmed = it.get('_confirmed', '')
        paid_date_str = (it.get('paid_at', '') or '')[:10]
        try:
            paid_date = datetime.strptime(paid_date_str, '%Y-%m-%d').date()
        except (ValueError, AttributeError):
            paid_date = paid_date_str

        payment_ref = order_info_cache.get(it['order_name'], {}).get('Payment References', '')
        gw = None
        if gateway_map and (payment_ref or it['order_name'] in gateway_map):
            matched_keys = [k for k in gateway_map if k in payment_ref or k == it['order_name']]
            if matched_keys:
                gw = match_order_gateways(payment_ref, gateway_map, it['order_name'])
                matched_refs.update(matched_keys)

        records = _gateway_rows(gateway_all or {}, payment_ref, it['order_name'])
        clean = [t for t in records if not t['dispute']]

        payment_status = ''
        if gw and clean:
            gw_amount = sum(t['amount'] for t in clean if t['currency'] == cur or (cur=='USD' and t['gateway']=='Payoneer'))
            diff = round(order_total - gw_amount, 2)
            if abs(diff) < 0.005:
                payment_status = '款项已收到'
            else:
                order = it['order_name']
                if not received_weight[order]:

                    payment_status = 0 if order in difference_allocated else diff
                    remarks.append('⚠️订单差额无实收分摊基数，请核对 SKU')
                elif weight_last.get(order) is it:
                    payment_status = round(diff-difference_allocated[order],2)
                else:
                    payment_status = round(diff*max(0.0,it['actual_received'])/received_weight[order],2)
                difference_allocated[order] += payment_status

            if gw.get('has_dispute', False):
                remarks.append('⚠️网关Dispute')

        if gw and gw.get('has_dispute') and '⚠️网关Dispute' not in remarks:
            remarks.append('⚠️网关Dispute')
        if settle_type == '跨期退款':
            _sku_ref = round(abs(it.get('_period_refund', it['refund_amount'])), 2)
            payment_status = -_sku_ref if _sku_ref > 0.005 else 0
            batch_refund = -sum(t['amount'] for t in clean if t['amount'] < 0 and
                                (t['currency']==cur or (cur=='USD' and t['gateway']=='Payoneer')))
            if abs(round(batch_refund - period_refunds[it['order_name']],2)) >= 0.01:
                remarks.append(f"⚠️本期退款待核：SKU合计 {period_refunds[it['order_name']]:.2f}，网关退款 {batch_refund:.2f}")

        _auto_conf = f'{sm_year}年{sm_month}月确认收入'
        if settle_type == '跨期退款':
            _prev_c = (it.get('_prev_confirmed') or '').strip()
            _prev_tail = ''
            if _prev_c:

                original = re.search(r'(\d{4}年\d{1,2}月确认收入)', _prev_c.split('，')[-1])
                _prev_tail = original.group(1) if original else ''
            if not _prev_tail:
                _psm = str(it.get('_prev_settle_month') or '').strip()
                _m = re.match(r'(\d{4})-(\d{1,2})', _psm)
                if _m:
                    _prev_tail = f'{_m.group(1)}年{int(_m.group(2))}月确认收入'
            _new_conf = f'{sm_year}年{sm_month}月发生退款，{_prev_tail}' if _prev_tail else ''
            if confirmed != _new_conf:
                confirmed = _new_conf
                it['_confirmed'] = confirmed
        elif not confirmed:

            if settle_type == '正常销售':
                if clean:
                    confirmed = _auto_conf
                    it['_confirmed'] = confirmed

            elif settle_type == '补入往月':

                _keep = bool(it.get('_keep_prev_confirmed')) and bool((it.get('_prev_confirmed') or '').strip())
                if _keep:
                    confirmed = it['_prev_confirmed'].strip()
                    it['_confirmed'] = confirmed
                else:
                    _has_ref = (it['refund_amount'] > 0.005) or (it['qty_returned'] > 0)
                    current_receipt_and_refund = (any(t['amount']>0 for t in clean)
                                                  and any(t['amount']<0 for t in clean)
                                                  and abs(sum(t['amount'] for t in clean))<0.005)
                    if _has_ref and current_receipt_and_refund and not it.get('_prev_confirmed'):
                        confirmed = _auto_conf
                        it['_confirmed'] = confirmed
                    elif _has_ref:

                        _flag = str(it.get('_audit_flag', '') or '')
                        _m = re.search(r'((?:\d{4})\s*年)?\s*(\d{1,2})\s*月已收款', _flag)
                        if _m:
                            _k = ((_m.group(1) or '').replace(' ', '')) + f'{int(_m.group(2))}月已收款'
                            confirmed = f'{sm_year}年{sm_month}月发生退款，{_k}'
                            it['_confirmed'] = confirmed
                            payment_status = -abs(it.get('_period_refund', it['refund_amount']))
                    elif clean or it.get('_payment_status') == '款项已收到' or '已收款' in str(it.get('_audit_flag','')):
                        confirmed = _auto_conf
                        it['_confirmed'] = confirmed

        act_qty = it['qty_sold'] - it['qty_returned']

        gw_cell = (gw['gateway'] if gw else '') or it.get('_gateway', '')
        payment_cell = payment_status if payment_status != '' else it.get('_payment_status', '')
        audit_cell = it.get('_audit_flag', '')

        if gw_cell:
            it['_gateway'] = gw_cell
        if payment_cell != '':
            it['_payment_status'] = payment_cell
        if audit_cell:
            it['_audit_flag'] = audit_cell

        vals = [
            i, unique_code, paid_date, it['order_name'], it['sku_abbrev'], it['sku_raw'],
            it['product_name'],
            it['qty_sold'], it['qty_returned'], act_qty,
            round(it['unit_price'], 2), round(it['receivable'], 2),
            round(it['refund_amount'], 2), round(it['actual_received'], 2),
            order_total,
            '是' if it['is_consignment'] else '否',
            region,
            it.get('financial_status', ''),
            it.get('fulfillment', ''),
            settle_month, settle_type, confirmed,
            gw_cell,
            payment_cell,
            '; '.join(remarks),
            audit_cell,
        ]

        for col, val in enumerate(vals, 1):
            c = ws1.cell(row=row_num, column=col, value=val)
            c.font = data_font
            c.border = thin
            c.alignment = d_left if col in (2, 4, 6, 7, 25, 26) else d_align
            if col in (11, 12, 13, 14, 15):
                c.number_format = money_fmt
            if col == 24 and isinstance(val, (int, float)):
                c.number_format = money_fmt
            if col == 3 and isinstance(val, date):
                c.number_format = 'yyyy-mm-dd;@'
            if col == 20:
                c.number_format = '@'

        is_ret = it['qty_returned'] >= it['qty_sold'] and it['qty_sold'] > 0
        is_cross = settle_type in ('跨期退款', '补入往月')
        for col in range(1, n_cols1 + 1):
            if settle_type == '跨期退款':
                ws1.cell(row=row_num, column=col).fill = cross_fill
            elif it.get('is_shipping'):
                ws1.cell(row=row_num, column=col).fill = ship_fill
            elif it['is_consignment'] and is_ret:
                ws1.cell(row=row_num, column=col).fill = both_fill
            elif it['is_consignment']:
                ws1.cell(row=row_num, column=col).fill = cons_fill
            elif is_ret:
                ws1.cell(row=row_num, column=col).fill = ref_fill

        row_num += 1

    last_data_row = max(data_start_row,row_num - 1)

    for col in range(1, n_cols1 + 1):
        c = ws1.cell(row=1, column=col)
        c.font = sum_font
        c.fill = sum_fill
        c.border = thin
        c.alignment = d_align
    ws1.cell(row=1, column=1, value='合计')

    subtotal_cols_1 = [8, 9, 10, 11, 12, 13, 14, 24]
    for col in subtotal_cols_1:
        cl = get_column_letter(col)
        c = ws1.cell(row=1, column=col)
        c.value = f'=SUBTOTAL(9,{cl}{data_start_row}:{cl}{last_data_row})'
        if col in (11, 12, 13, 14, 15, 24):
            c.number_format = money_fmt

    for col, h in enumerate(headers1, 1):
        c = ws1.cell(row=2, column=col, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = hdr_align
        c.border = thin

    widths1 = {1: 5, 2: 24, 3: 12, 4: 12, 5: 8, 6: 16, 7: 42, 8: 10, 9: 10, 10: 12,
               11: 14, 12: 14, 13: 14, 14: 14, 15: 16, 16: 8, 17: 10,
               18: 14, 19: 12, 20: 10, 21: 12, 22: 12, 23: 10, 24: 14, 25: 50, 26: 18}
    for col, w in widths1.items():
        ws1.column_dimensions[get_column_letter(col)].width = w
    ws1.freeze_panes = 'F3'

    ws3 = wb.create_sheet('按订单汇总')

    if cur == 'USD':
        headers3 = [
            '订单号', '下单日期', '状态', '履约状态', '币种', '地区标识',
            '商品数', '销售数量', '退货数量', '实际销售数量',
            f'应收金额({cur})', f'退款金额({cur})', f'实收金额({cur})',
            '网关', f'到账金额({cur})', '到账日期',
            'Payment Ref', '折扣码'
        ]
    else:
        headers3 = [
            '订单号', '下单日期', '状态', '履约状态', '币种', '地区标识',
            '商品数', '销售数量', '退货数量', '实际销售数量',
            f'应收金额({cur})', f'退款金额({cur})', f'实收金额({cur})',
            '网关', f'到账金额({cur})', '到账金额(USD)', '到账日期',
            'Payment Ref', '折扣码'
        ]
    n_cols3 = len(headers3)

    order_agg = defaultdict(lambda: {'paid_at': '', 'fs': '', 'fulfill_status': '',
                                      'currency': '', 'region': 'US',
                                      'product_count': 0, 'qty_sold': 0,
                                      'qty_returned': 0, 'receivable': 0.0,
                                      'refund': 0.0, 'actual': 0.0,
                                      'payment_ref': '', 'disc_code': '',
                                      'gw_name': '', 'gw_amount': 0.0, 'gw_amount_usd': 0.0, 'gw_date': None,
                                      'gw_excl_dispute': 0.0, 'has_dispute': False,
                                      'has_gw': False, 'cross': False, 'warn': False})
    for it in all_items:
        on = it['order_name']
        order_agg[on]['qty_sold'] += it['qty_sold']
        order_agg[on]['qty_returned'] += it['qty_returned']
        order_agg[on]['receivable'] += it['receivable']
        order_agg[on]['refund'] += it['refund_amount']
        order_agg[on]['actual'] += it['actual_received']
        order_agg[on]['product_count'] += 1
        if it.get('_settlement_type') == '跨期退款':
            order_agg[on]['cross'] = True

    for on, info in order_info_cache.items():
        if on in order_agg:
            order_agg[on]['paid_at'] = (info.get('Paid at', '') or '')[:10]
            order_agg[on]['fs'] = info.get('Financial Status', '')
            order_agg[on]['fulfill_status'] = info.get('Fulfillment Status', '')
            order_agg[on]['currency'] = info.get('Currency', '')
            order_agg[on]['payment_ref'] = info.get('Payment References', '')
            order_agg[on]['disc_code'] = info.get('Discount Code', '')

            pref = order_agg[on]['payment_ref']
            if gateway_map and (pref or on in gateway_map):
                matched_keys = [k for k in gateway_map if k in pref or k == on]
                if matched_keys:
                    gw_accum = match_order_gateways(pref, gateway_map, on)
                    if gw_accum:
                        order_agg[on]['gw_name'] = gw_accum['gateway']
                        order_agg[on]['gw_amount'] = gw_accum['amount']
                        order_agg[on]['gw_amount_usd'] = gw_accum['amount_usd']
                        order_agg[on]['gw_date'] = gw_accum['date']
                    matched_refs.update(matched_keys)

            _total = safe_float(info.get('Total', '0'))
            _refunded = safe_float(info.get('Refunded Amount', '0'))
            _ob = safe_float(info.get('Outstanding Balance', '0'))
            if str(info.get('Total','')).strip():
                order_agg[on]['receivable'] = round(_total, 2)
                order_agg[on]['refund'] = round(_refunded, 2)
                order_agg[on]['actual'] = round(_total - _refunded - _ob, 2)

            _gw_excl = 0.0
            _gw_excl_usd = 0.0
            _has_dispute = False
            _has_gw = False
            has_usd_settlement = False
            if gateway_all:
                for _ref, _recs in gateway_all.items():
                    if not _ref:
                        continue
                    if _ref in pref or _ref == on:
                        for _rec in _recs:
                            if _rec.get('dispute'):
                                _has_dispute = True
                            else:
                                if _rec['currency'] == cur or (cur=='USD' and _rec['gateway']=='Payoneer'):
                                    _gw_excl += _rec.get('amount', 0) or 0
                                if _rec['gateway']=='Payoneer':
                                    _gw_excl_usd += _rec.get('amount_usd', 0) or 0
                                    has_usd_settlement = True
                        _has_gw = True
                if pref or on in gateway_map:
                    order_agg[on]['gw_amount'] = round(_gw_excl, 2)
                    if cur != 'USD':
                        order_agg[on]['gw_amount_usd'] = round(_gw_excl_usd, 2) if has_usd_settlement else None
            order_agg[on]['gw_excl_dispute'] = round(_gw_excl, 2)
            order_agg[on]['has_dispute'] = _has_dispute
            order_agg[on]['has_gw'] = _has_gw

            _actual = order_agg[on]['actual']
            _gw_amt = order_agg[on]['gw_amount'] or 0.0
            _refund = order_agg[on]['refund'] or 0.0
            _refund_only = order_agg[on]['cross'] or (_gw_amt < -0.005 and _refund > 0.005)
            if _has_dispute:
                order_agg[on]['warn'] = True
            elif _refund_only and _has_gw:
                order_agg[on]['warn'] = abs(round(_gw_amt + period_refunds[on], 2)) >= 0.01
            elif _has_gw:
                order_agg[on]['warn'] = abs(round(_gw_amt - _actual, 2)) >= 0.01
            else:
                order_agg[on]['warn'] = False
            country = info.get('Shipping Country', '').strip()
            if country and country != 'US':
                order_agg[on]['region'] = f'非美-{country}'
            else:
                order_agg[on]['region'] = 'US'

    sorted_orders = sorted(order_agg.keys(), reverse=True)

    data_start_row3 = 3
    row_num = data_start_row3
    for on in sorted_orders:
        d = order_agg[on]
        base_vals = [
            on, d['paid_at'], d['fs'], d['fulfill_status'], d['currency'], d['region'],
            d['product_count'], d['qty_sold'], d['qty_returned'],
            d['qty_sold'] - d['qty_returned'],
            round(d['receivable'], 2), round(d['refund'], 2), round(d['actual'], 2),
            d['gw_name'], round(d['gw_amount'] or 0, 2) if d.get('has_gw') else None,
        ]
        if cur == 'USD':
            vals = base_vals + [
                d['gw_date'] if d['gw_date'] else '',
                d['payment_ref'], d['disc_code'],
            ]
        else:
            vals = base_vals + [
                d['gw_amount_usd'] if d.get('has_gw') else None,
                d['gw_date'] if d['gw_date'] else '',
                d['payment_ref'], d['disc_code'],
            ]
        for col, val in enumerate(vals, 1):
            c = ws3.cell(row=row_num, column=col, value=val)
            c.font = data_font
            c.border = thin
            if cur == 'USD':
                c.alignment = d_left if col in (n_cols3 - 1, n_cols3) else d_align
                if col in (11, 12, 13, 15):
                    c.number_format = money_fmt
                if col == 16 and d['gw_date']:
                    c.number_format = 'yyyy-mm-dd'
            else:
                c.alignment = d_left if col in (18, 19) else d_align
                if col in (11, 12, 13, 15, 16):
                    c.number_format = money_fmt
                if col == 17 and d['gw_date']:
                    c.number_format = 'yyyy-mm-dd'
        if d['fs'] in ('refunded', 'partially_refunded'):
            for col in range(1, n_cols3 + 1):
                ws3.cell(row=row_num, column=col).fill = ref_fill

        if d.get('warn'):
            for col in range(1, n_cols3 + 1):
                ws3.cell(row=row_num, column=col).fill = warn_fill
        row_num += 1

    last_data_row3 = max(data_start_row3,row_num - 1)

    for col in range(1, n_cols3 + 1):
        c = ws3.cell(row=1, column=col)
        c.font = sum_font
        c.fill = sum_fill
        c.border = thin
        c.alignment = d_align
    ws3.cell(row=1, column=1, value='合计')

    if cur == 'USD':
        subtotal_cols_3 = [7, 8, 9, 10, 11, 12, 13, 15]
        money_cols_3_sub = (11, 12, 13, 15)
    else:
        subtotal_cols_3 = [7, 8, 9, 10, 11, 12, 13, 15, 16]
        money_cols_3_sub = (11, 12, 13, 15, 16)
    for col in subtotal_cols_3:
        cl = get_column_letter(col)
        c = ws3.cell(row=1, column=col)
        c.value = f'=SUBTOTAL(9,{cl}{data_start_row3}:{cl}{last_data_row3})'
        if col in money_cols_3_sub:
            c.number_format = money_fmt

    for col, h in enumerate(headers3, 1):
        c = ws3.cell(row=2, column=col, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = hdr_align
        c.border = thin

    if cur == 'USD':
        widths3 = {1: 12, 2: 12, 3: 18, 4: 14, 5: 6, 6: 10, 7: 8, 8: 10,
                   9: 10, 10: 12, 11: 14, 12: 14, 13: 14, 14: 10, 15: 14, 16: 12,
                   17: 30, 18: 30}
    else:
        widths3 = {1: 12, 2: 12, 3: 18, 4: 14, 5: 6, 6: 10, 7: 8, 8: 10,
                   9: 10, 10: 12, 11: 14, 12: 14, 13: 14, 14: 10, 15: 14, 16: 14, 17: 12,
                   18: 30, 19: 30}
    for col, w in widths3.items():
        ws3.column_dimensions[get_column_letter(col)].width = w
    ws3.freeze_panes = 'A3'

    if gateway_all is not None:

        ref_order_map = {}
        for _on, _d in order_agg.items():
            _pref = _d.get('payment_ref', '') or ''
            for _ref in gateway_map:
                if _ref and (_ref in _pref or _ref == _on):
                    ref_order_map.setdefault(_ref, _on)
        from shopify_gateway import write_reconciliation
        write_reconciliation(wb, ws1, ws3, settle_month, gateway_map, gateway_all, matched_refs, hdr_font, hdr_fill,
                                       hdr_align, data_font, d_align, d_left, thin, money_fmt,
                                       ref_order_map=ref_order_map, site_currency=cur)

    wb.save(template_path)
    wb.close()

def process_month(template_path, prev_snapshot, source_tables=None):
    rows, name_map, sku_map, site, currency, price_map, settle_month, template_dir, paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows = read_template(template_path, source_tables)

    discount_db = load_discount_db(template_dir)
    print(f'  Discount codes loaded: {len(discount_db)}')

    gateway_map, gateway_all = load_gateway_data(paypal_rows, payoneer_rows, ocean_rows, lianlian_rows, shopify_rows, site)
    if gateway_map:
        print(f'  Gateway records loaded: {len(gateway_map)} (PayPal: {len(paypal_rows)}, Payoneer: {len(payoneer_rows)}, Oceanpayment: {len(ocean_rows)}, LianLianGlogal: {len(lianlian_rows)}, ShopifyPayment: {len(shopify_rows)} rows)')
    else:
        print(f'  No gateway data found. Paste gateway data into template sheets.')

    print(f'  Site: {site}  |  Currency: {currency}  |  Settlement: {settle_month}')
    print(f'  Name mappings: {len(name_map)}  |  SKU mappings: {len(sku_map)}')
    print(f'  SKU prices: {price_map}')
    print(f'  Raw data rows: {len(rows)}')

    orders = OrderedDict()
    for row in rows:
        name = row.get('Name', '').strip()
        if not name:
            continue
        orders.setdefault(name, []).append(row)

    print(f'  Orders: {len(orders)}')

    try:
        sm_parts = settle_month.split('-')
        sm_year, sm_month = int(sm_parts[0]), int(sm_parts[1])
    except (ValueError, IndexError):
        sm_year, sm_month = datetime.now().year, datetime.now().month

    all_items = []
    skipped = []
    cross_period_count = 0
    supplement_count = 0
    unknown_products = defaultdict(set)
    unknown_discount_codes = set()
    order_info_cache = {}

    for order_name, order_rows in orders.items():
        info = get_order_info(order_rows)
        order_info_cache[order_name] = info

        skip, reason = should_skip_order(info)
        if skip:
            skipped.append(f'{order_name} ({reason})')
            continue

        cur = info.get('Currency', '')

        if cur and cur != currency:
            skipped.append(f'{order_name} (currency={cur})')
            continue

        items = process_order(order_name, order_rows, info, name_map, sku_map, price_map, discount_db)

        if not items:
            skipped.append(f'{order_name} (no valid items)')
            continue

        if prev_snapshot:
            for _it in items:
                _key = f"{_it['order_name']}-{_it['sku_abbrev']}"
                _prev = prev_snapshot.get(_key)
                if not _prev:
                    continue

                _prev_conf = _prev.get('confirmed', '').strip()
                if _prev_conf and not _it.get('_confirmed'):
                    _it['_confirmed'] = _prev_conf

                if _prev_conf:
                    _it['_prev_confirmed'] = _prev_conf
                _psm = str(_prev.get('settlement_month', '') or '').strip()
                if _psm:
                    _it['_prev_settle_month'] = _psm

                _prev_gw = _prev.get('gateway', '').strip()
                if _prev_gw and not _it.get('_gateway'):
                    _it['_gateway'] = _prev_gw

                _prev_ps = _prev.get('payment_status', '')
                if _prev_ps and not _it.get('_payment_status'):
                    _it['_payment_status'] = str(_prev_ps)

                _prev_af = _prev.get('audit_flag', '').strip()
                if _prev_af and not _it.get('_audit_flag'):
                    _it['_audit_flag'] = _prev_af

        paid_at = info.get('Paid at', '')
        paid_ym = parse_date_ym(paid_at)

        settle_type = '正常销售'
        is_past_order = paid_ym[0] > 0 and (
            paid_ym[0] < sm_year or (paid_ym[0] == sm_year and paid_ym[1] < sm_month)
        )

        if not paid_ym[0] and any(f"{order_name}-{it['sku_abbrev']}" in prev_snapshot for it in items):
            is_past_order = True
        if is_past_order:

            all_confirmed = True
            any_found = False

            prev_order_refund = 0.0
            cur_order_refund = 0.0
            prev_fs_set = set()
            prev_settle_month = '往月'

            counted_keys = set()
            for it in items:
                key = f"{it['order_name']}-{it['sku_abbrev']}"
                if key in prev_snapshot:
                    any_found = True
                    prev = prev_snapshot[key]
                    if not prev.get('confirmed'):
                        all_confirmed = False
                    if key not in counted_keys:
                        prev_order_refund += safe_float(prev.get('refund_amount', 0))
                        counted_keys.add(key)
                    if prev.get('financial_status'):
                        prev_fs_set.add(str(prev.get('financial_status')))
                    if prev.get('settlement_month'):
                        prev_settle_month = str(prev.get('settlement_month'))
                else:
                    all_confirmed = False
                cur_order_refund += it['refund_amount']

            cur_fs = info.get('Financial Status', '')
            fs_changed = bool(prev_fs_set) and all(fs != cur_fs for fs in prev_fs_set)
            refund_changed = abs(round(prev_order_refund, 2) - round(cur_order_refund, 2)) > 0.01
            any_changed = cur_order_refund > prev_order_refund + 0.005
            if (fs_changed or refund_changed) and not any_changed:
                for it in items:
                    it['_review_note'] = '退款未增加或订单状态变化，请复核历史定稿'

            if any_found and all_confirmed and not any_changed and not (fs_changed or refund_changed):

                skipped.append(f'{order_name} (已确认-跳过)')
                continue
            elif any_found and all_confirmed and any_changed:

                settle_type = '跨期退款'
                cross_period_count += 1

                _prior_refund_deltas(items, prev_snapshot)
                for it in items:
                    it['_settlement_type'] = '跨期退款'
                    it['_refund_note'] = f"原结算于{prev_settle_month}，本期退款 {it['_period_refund']:.2f}"
            else:

                settle_type = '补入往月'
                supplement_count += 1
                _prior_refund_deltas(items, prev_snapshot)
                for it in items:
                    key = f"{it['order_name']}-{it['sku_abbrev']}"
                    _p = prev_snapshot.get(key) if prev_snapshot else None
                    if _p and (_p.get('confirmed') or '').strip():

                        it['_settlement_type'] = '补入往月'
                        if it['_period_refund'] > 0.005 and '确认收入' in str(_p.get('confirmed','')):
                            it['_settlement_type'] = '跨期退款'
                        else:
                            it['_keep_prev_confirmed'] = True
                    elif not _p and it['refund_amount']:
                        it['_settlement_type'] = '补入往月'
                        it['_review_note'] = '缺少原确认记录，请核对往月收入确认及本期退款'

                    else:
                        it['_settlement_type'] = '补入往月'
        else:

            for it in items:
                it['_settlement_type'] = '正常销售'

        for it in items:
            ab = it['sku_abbrev']
            if ab not in price_map and ab not in ('运费', '运输险', '延保服务', 'OTHER'):
                unknown_products[ab].add(order_name)

        disc_codes = info.get('Discount Code', '')
        if disc_codes:
            for dc in disc_codes.split(','):
                dc = dc.strip()
                if dc and dc not in discount_db:
                    unknown_discount_codes.add(dc)

        for it in items:
            it['financial_status'] = info.get('Financial Status', '')
            it['paid_at'] = info.get('Paid at', '')
            it['currency'] = cur
            it['_confirmed'] = ''
            it['_settlement_month'] = settle_month

        items = [it for it in items if not it.get('_skip_supplement')]
        if not items:
            skipped.append(f'{order_name} (可补入行均已上期确认)')
            continue
        all_items.extend(items)

    all_items.sort(key=lambda x: (x['order_name'], -_sku_rank(x['sku_abbrev'])), reverse=True)

    print(f'  Processed items: {len(all_items)}')
    if cross_period_count:
        print(f'  Cross-period refund orders: {cross_period_count}')
    if supplement_count:
        print(f'  Supplement (补入往月) orders: {supplement_count}')
    if skipped:
        print(f'  Skipped: {len(skipped)} orders')

    write_output(template_path, all_items, order_info_cache, currency, settle_month, discount_db, prev_snapshot, gateway_map, gateway_all, source_tables)

    matched_site = {name:sum(rec['gateway']==name for group in gateway_all.values() for rec in group)
                    for name in ('PayPal','Payoneer')}
    return len(orders), len(all_items), sorted(unknown_discount_codes), matched_site
