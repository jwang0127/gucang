"""TikTok monthly reconciliation. Keep source sheets and keys, write a separate workbook."""

import csv
import io
import json
import os
import re
import sys

import tempfile
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from unicodedata import normalize
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as letter, quote_sheetname

from openpyxl.styles.numbers import BUILTIN_FORMATS

MONEY = BUILTIN_FORMATS[43]
ZERO = Decimal(0)
CENT = Decimal('.01')
NAMES = {
    '订单详情': 'Order details', '对账单': 'Statements', '报告': 'Reports', '付款': 'Payments',
    '结算日期': 'Statement Date', '结算单 ID': 'Statement ID', '付款 ID': 'Payment ID',
    '订单ID/调整单ID': 'Order/adjustment ID', '数量': 'Quantity', '商品名称': 'Product name',
    '货币': 'Currency', '结算总金额': 'Total settlement amount', '总收入': 'Total Revenue',
    'TikTok Shop 运费':'TikTok Shop shipping fee', '实际退货运费':'Actual return shipping fee',
    '超大包裹费':'Oversize package fee', '超重包裹费':'Overweight package fee', '平台运费减免':'Platform shipping fee discount',
    '总费用': 'Total Fees', '调整': 'Adjustment Amount', '商家运费': 'Seller shipping fee',
    '享受商家折扣后小计': 'Subtotal after seller discounts',
    '享受商家折扣后的退款小计': 'Refund subtotal after seller discounts',
    '平台佣金': 'Referral fee', '退款管理费': 'Refund administration fee',
    '联盟佣金': 'Affiliate Commission', '联盟店铺广告佣金': 'Affiliate Shop Ads commission',
    '智能营销费': 'Smart Promotion fee', '智能营销活动时段费': 'Smart Promotion campaign period fee',
    '智能营销计划': 'Smart Promotion Program', '交易手续费': 'Transaction fee',
    '合资达人奖金': 'Co-funded creator bonus', '运费': 'TikTok Shop shipping fee',
    '客户运费抵扣': 'Customer shipping fee offset', '退货运费': 'Actual return shipping fee',
    '付款金额': 'Payment Amount', '付款开始日期': 'Payment Initiation Date', '状态': 'Status',
    '时间范围': 'Time period', '时区': 'Timezone', '应付额': 'Payable amount', '储备金总金额': 'Reserve amount',
}
MAIN = ['平台佣金','退款管理费','商家运费','联盟佣金','联盟店铺广告佣金','智能营销费','智能营销活动时段费','交易手续费','合资达人奖金',
        '联盟服务商佣金','联盟服务商店铺广告佣金','GMV Max 优惠券']
SHIP = {'运费':'TikTok Shop 运费','客户运费抵扣':'客户运费抵扣','退货运费':'退货运费',
        'FBT fulfillment fee':'FBT 履约费','FBT 配送费':'FBT 履约费',
        'Platform shipping fee discount':'平台运费折扣','TikTok Shop 承担的运费':'平台运费折扣',
        'Customer shipping fee':'客户支付运费','买家支付运费':'客户支付运费',
        'Oversize package fee':'明列超大件费','Overweight package fee':'明列超重费'}
SKU_IDS = {}
VERIFIED_SHIPPING = set()
TEXT_FIELDS = {'status','type','currency','product name','sku name','adjustment reason','additional information',
               '商品名称','sku 名称','状态','货币','交易类型','调整原因','交接方式','物流选项','备注','notes','bank account','银行账号'}
def key(s):
    return ' '.join(str(s or '').strip().casefold().split())
def text(v):
    return '' if v is None else str(v).strip()

UNKNOWN_TYPE = '交易类型待核'

def transaction_type_column(sheet):
    """Recognize localized income headers without mistaking a status or an ID for a type."""
    by_name = defaultdict(list)
    for cell in sheet[1]:
        label = normalize('NFKC', text(cell.value)).casefold()
        by_name[re.sub(r'[\s\ufeff\u200b\u2060_()/-]+', '', label)].append(cell.column)
    for aliases in (('交易类型', 'type', 'transactiontype', '交易类型type', 'type交易类型',
                     '交易类型transactiontype', 'transactiontype交易类型'),
                    ('交易类别', '交易种类', 'orderadjustmenttype', '订单调整类型', '类型')):
        candidates = [i for name in aliases for i in by_name.get(name, ())]
        if candidates:
            return candidates[0] if len(candidates) == 1 else None
    return None

def transaction_type(raw):
    value = text(raw)
    return UNKNOWN_TYPE if value.casefold() in ('', '-', '/', '—', 'n/a') else value

def dec(v):
    if v in (None,'','-','/'): return ZERO
    s=str(v).strip().replace(',','')
    return Decimal('-'+s[1:-1] if s.startswith('(') and s.endswith(')') else s)
def normalized(s):
    label = key(NAMES.get(text(s),s))
    if label == 'adjustments':return 'adjustment amount'
    if label == 'time zone':return 'timezone'
    return 'oversize package fee' if label == 'oversized package fee' else label
def columns(sheet):
    return {normalized(c.value):c.column for c in sheet[1] if text(c.value)}
def find(cols,*names):
    return next((cols[normalized(n)] for n in names if normalized(n) in cols),None)
def required(cols,*names):
    i=find(cols,*names)
    if not i: raise ValueError('缺少字段 '+' / '.join(names))
    return i
def value(sheet,row,cols,*names):
    i=find(cols,*names)
    return sheet.cell(row,i).value if i else None
def read_date(v):
    if isinstance(v,datetime):return v.date()
    if isinstance(v,date):return v
    return date.fromisoformat(text(v)[:10].replace('/','-'))
def idfield(h):
    return bool(re.search(r'(\bid\b|id$|id/|订单号|单号|编号)',key(h)))
def clean(sheet,role):
    for row in list(sheet.rows)[1:]:
        for c in row:
            h=sheet.cell(1,c.column).value
            if c.value is None:continue
            if c.value=='':c.value=None;continue
            if not h:continue
            k=key(h)
            if idfield(h):
                if isinstance(c.value,(float,int)) and len(str(int(c.value)))>15:
                    raise ValueError(f'{sheet.title} {c.coordinate} 的长 ID 已存为 Excel 数值，请重新导出文本 ID。')
                c.value=text(c.value);c.number_format='@'
            elif ('date' in k or '日期' in k) and c.value not in ('/','-'):
                c.value=read_date(c.value);c.number_format='yyyy-mm-dd'
            elif k not in TEXT_FIELDS and role!='orders':
                try: number=dec(c.value)
                except InvalidOperation:continue
                if c.value not in ('/','-'):
                    c.value=number;c.number_format='0' if normalized(h)=='quantity' else MONEY

def read_orders(path,sheet_name='全部订单'):
    if path.suffix.lower()=='.xlsx':
        book=load_workbook(path,read_only=True,data_only=True)
        try:
            rows=list((book[sheet_name] if sheet_name in book else book.active).values)
        finally:book.close()
    else:
        data=path.read_bytes()
        for enc in ['utf-8-sig','utf-16','gb18030']:
            try: body=data.decode(enc);break
            except UnicodeError:pass
        else:raise ValueError('订单 CSV 编码无法识别。')
        if not body.strip():raise ValueError('选取的导出文件为空。')
        rows=list(csv.reader(io.StringIO(body),delimiter='\t' if '\t' in body.splitlines()[0] else ','))
    if not rows:raise ValueError('订单导出为空。')
    return rows

def identify(item,name,seller):
    hints=set()
    if item in SKU_IDS:hints.add(SKU_IDS[item])
    from sku_order import mic_variant
    variant=mic_variant(item,name,seller)
    if variant and not hints and not re.search(r'组合|套装|bundle|speaker|\bkit\b|\+',text(name)+' '+text(seller),re.I):
        return variant
    for v in (name,seller):
        for token in re.findall(r'(?<![A-Z0-9])(A1|A2|R1|X1|T2|S1|C1)(?![A-Z0-9])',text(v).upper()):
            hints.add('A2' if token=='A1' else token)
    if len(hints)!=1 or re.search(r'组合|bundle|\bkit\b',text(name)+' '+text(seller),re.I):return '待分配'
    return hints.pop()

def count_units(revenue,sale,refund,units,matched,original,returned,order_units):
    if revenue==0:return None,'销售与退款抵消' if sale and refund else '零收入／纯费用'
    if units<=0 or int(units)!=units:return None,'原始件数待核'
    if sale and refund:return None,'混合销售与退款，待核'
    if revenue>0:return (int(units),'正常销售') if sale>0 and not refund else (None,'正向调整，待核')
    if matched and original>0 and refund==revenue and not sale:
        if abs(refund)==original and units==order_units and returned in (0,order_units):
            return -int(units),'原订单折后额、退款及件数一致'
        if 0<returned<=order_units and int(returned)==returned and -refund*order_units==original*returned:
            return -int(returned),'原订单单价与退货件数核实'
        if -refund<original:return None,'部分退款，件数待核'
    return None,'负收入缺少足够成交及件数证据，待核'

def report_values(ws):
    result={}
    for row in ws:
        filled=[c for c in row if text(c.value)]
        if len(filled)<2:continue
        label=normalized(filled[0].value)
        if label in ('time period','timezone','currency','total settlement amount'):
            result.setdefault(label,filled[-1].value)
        for c in filled[1:]:
            if isinstance(c.value,(int,float,Decimal)):
                c.number_format=MONEY
            elif isinstance(c.value,str) and re.fullmatch(r'-?[\d,]+(\.\d+)?',c.value.strip()):
                c.value=dec(c.value);c.number_format=MONEY
    return result
def safe_cell(ws,r,c,v):
    cell=ws.cell(r,c);cell.value=v
    if isinstance(v,str) and v.startswith('='):cell.data_type='s'
    return cell
def heading(ws,row):
    for c in ws[row]:
        c.fill=PatternFill('solid',fgColor='22564F');c.font=Font(name='Microsoft YaHei',bold=True,color='FFFFFF',size=10)
        c.alignment=Alignment(vertical='center')
    ws.row_dimensions[row].height=24

def format_sheet(ws,widths):
    ws.sheet_view.showGridLines=False
    for c,width in enumerate(widths,1):ws.column_dimensions[letter(c)].width=width
    ws.freeze_panes='B2'
    heading(ws,1)
def reconcile_bank(wb,path,currency,platform,issue):
    bank=wb.create_sheet('实收核对')
    bank.append(['付款 ID','币种','平台付款','实收净额','实收减平台','流水笔数','核对情况'])
    table=read_orders(path,'实收流水')
    header={key(v):i for i,v in enumerate(table[0])}
    def field(*options):
        for option in options:
            if key(option) in header:return header[key(option)]
        raise ValueError('实收流水缺少字段：'+options[0])
    idcol=field('Payment ID','付款 ID','付款ID','Payout ID')
    currcol=field('Currency','币种','货币')
    amountcol=field('实收金额','到账金额','Net amount','Received amount','Amount','金额')
    raw_bank=wb.create_sheet('实收流水底表');raw_bank.append(['付款 ID','币种','实收金额','源行号'])
    amounts=defaultdict(Decimal);counts=defaultdict(int)
    for r,row in enumerate(table[1:],2):
        if not any(text(v) for v in row):continue
        def get(i):return row[i] if i<len(row) else None
        raw=get(idcol);pid=text(raw);cur=text(get(currcol)).upper()
        if isinstance(raw,(int,float)) and len(str(int(raw)))>15:raise ValueError('实收流水的长付款 ID 已存为数值，请选用文本 ID 导出。')
        if not pid or not cur or not text(get(amountcol)):raise ValueError(f'实收流水第 {r} 行缺付款 ID、币种或金额。')
        raw_bank.append([pid,cur,dec(get(amountcol)),r])
        amounts[pid,cur]+=dec(get(amountcol));counts[pid,cur]+=1
    for pid,cur in sorted(set(amounts)|{(p,currency) for p in platform}):
        exists=cur==currency and pid in platform
        found=(pid,cur) in amounts
        booked=platform.get(pid) if exists else None;received=amounts.get((pid,cur))
        delta=(received or ZERO)-(booked or ZERO)
        note='币种待核' if cur!=currency else '流水未匹配本期付款' if not exists else '未见实收流水' if not found else '金额差异' if delta else '相符'
        bank.append([pid,cur,booked,received,delta,counts[pid,cur],note])
        if note!='相符':issue('实收核对',note+'；币种 '+cur,delta,pid=pid,proof=path.name)
    format_sheet(bank,[26,14,19,19,19,14,26])
    for row in list(bank.rows)[1:]:
        for c in row[2:5]:c.number_format=MONEY

def load_returns(wb,path,relevant):
    source=load_workbook(path,data_only=True)
    sheet=source.active;cols=columns(sheet)
    headers=['Return Order ID','Order ID','SKU ID','Return Type','Return Status','Return unit price','Return Quantity','Refund Time']
    indices=[required(cols,h) for h in headers]
    dest=wb.create_sheet('售后核对');dest.append(headers)
    all_cases=wb.create_sheet('退货退款底表');all_cases.append([*headers,'匹配本期结算','源行号'])
    by_item=defaultdict(list)
    for line,row in enumerate(list(sheet.values)[1:],2):
        if not any(text(v) for v in row):continue
        rid,order,sku,kind,status,price,units,stamp=[row[i-1] for i in indices]
        matched=(text(order),text(sku)) in relevant
        price=dec(text(price).removeprefix('$'));units=dec(units)
        record=(text(rid),text(order),text(sku),text(kind),text(status),price,units,stamp)
        all_cases.append([*record,'是' if matched else '否',line])
        if not matched:continue
        dest.append(record);by_item[text(order),text(sku)].append(record)
    source.close();format_sheet(dest,[26,26,26,24,24,20,20,26]);return by_item

def generate(source,orders_path,outdir,gateway=None,returns=None,progress=None,with_view=False,history_path=None,fee_accounts=None):
    wb=load_workbook(source)
    by_name={normalized(s.title):s for s in wb}
    try: detail,stm,report,pay=[by_name[key(x)] for x in ('Order details','Statements','Reports','Payments')]
    except KeyError as e:raise ValueError('文件缺少 TikTok 标准结算页签 '+str(e))
    titles=['汇总','费用按SKU汇总','结算核对','付款核对','异常说明','全部订单']
    if any(n in wb for n in titles):raise ValueError('请选择平台原始 income 工作簿。')
    original_sheets=list(wb)
    for col in reversed(detail[1]):
        if not text(col.value) and all(not text(c[0].value) for c in detail.iter_rows(min_col=col.column,max_col=col.column)):
            detail.delete_cols(col.column)
    sku_col=required(columns(detail),'商品名称')+1
    detail.insert_cols(sku_col)
    detail.cell(1,sku_col,'商品简称')
    for s in (detail,stm,pay):clean(s,'settlement')
    dc,sc,pc=map(columns,(detail,stm,pay))
    revenue_col=required(dc,'总收入','总成交额')
    dc[normalized('总收入')]=revenue_col
    revenue_header=detail.cell(1,revenue_col).value
    for h in ['结算日期','结算单 ID','订单ID/调整单ID','SKU ID','数量','商品名称','货币','总收入','总费用','结算总金额','享受商家折扣后小计','享受商家折扣后的退款小计']:
        required(dc,h)
    for h in ['结算单 ID','付款 ID']:required(sc,h)
    stmt_amount=required(sc,'Settlement Amount','结算总金额')
    pay_amount=required(pc,'付款金额');required(pc,'付款 ID')
    meta=report_values(report)
    period=text(meta.get('time period')); dates=re.findall(r'\d{4}[/\-]\d{2}[/\-]\d{2}',period)
    if len(dates)!=2:raise ValueError('无法识别报告起止日期。')
    month=read_date(dates[-1]).strftime('%Y.%m')
    currency=text(meta.get('currency'))
    rows=[r for r in range(2,detail.max_row+1) if any(c.value is not None for c in detail[r])]
    if not rows:raise ValueError('本期收入账单没有可核对的订单明细。')
    currencies={text(value(detail,r,dc,'货币')) for r in rows}
    if not currency or currencies-{currency}:raise ValueError('报告或明细币种不一致，请按币种拆分后处理。')
    summary=wb.create_sheet('汇总',0);fee=wb.create_sheet('费用按SKU汇总',1)
    statements,payments,issues,orders=[wb.create_sheet(n) for n in titles[2:]]
    issues.append(['期间','订单号','结算单 ID','付款 ID','SKU','金额','类型','证据或来源','处理结论／待核事项'])
    def issue(kind,msg,amt=None,oid='',sid='',pid='',sku='',proof='本期平台结算文件'):
        issues.append([month,oid,sid,pid,sku,amt,kind,proof,msg])
    type_col = transaction_type_column(detail)
    types = {r: transaction_type(detail.cell(r, type_col).value if type_col else None) for r in rows}
    unknown_count = sum(v == UNKNOWN_TYPE for v in types.values())
    if unknown_count:
        reason = '交易类型列缺失或无法唯一识别' if not type_col else '部分交易类型为空'
        issue(UNKNOWN_TYPE, f'{reason}，共 {unknown_count} 行。金额均已保留，请在「订单明细透视底表」筛选「交易类型待核」并按源行号复核。',
              proof=detail.title)
    order_index=defaultdict(list)
    if orders_path:
        table=read_orders(orders_path)
        for ri,row in enumerate(table,1):
            for ci,v in enumerate(row,1):
                if v is not None:safe_cell(orders,ri,ci,v)
        oc=columns(orders);oi=required(oc,'Order ID','订单号','订单ID');ki=required(oc,'SKU ID')
        price=required(oc,'SKU Subtotal After Discount','SKU折后小计','折后金额')
        clean(orders,'orders')
        for r in range(2,orders.max_row+1):
            for c in orders[r]:
                hdr=key(orders.cell(1,c.column).value)
                if not c.value or idfield(hdr):continue
                if any(x in hdr for x in ('subtotal','discount','amount','price','quantity','tax','折扣','件数','数量','金额')):
                    try:c.value=dec(c.value);c.number_format='0' if 'quantity' in hdr else MONEY
                    except InvalidOperation:pass
            pair=(text(orders.cell(r,oi).value),text(orders.cell(r,ki).value))
            if all(pair):order_index[pair].append(r)
    else:orders.append(['订单号','SKU ID','订单状态','订单表折后金额']);issue('订单资料','未提供全部订单导出，订单匹配与原始成交价待核。')
    cache=defaultdict(dict)
    def formula(ws,r,c,expr,result,fmt=MONEY):
        cell=ws.cell(r,c,'='+expr);cell.number_format=fmt;cache[ws.title][cell.coordinate]=result
    def ref(ws,c,r):return f'{quote_sheetname(ws.title)}!{letter(c)}{r}'
    def refcol(ws,c):return f'{quote_sheetname(ws.title)}!{letter(c)}:{letter(c)}'
    sums=defaultdict(lambda:defaultdict(Decimal))
    details_by_id=defaultdict(Decimal);settles=defaultdict(Decimal);due=defaultdict(Decimal);paid=defaultdict(Decimal)
    pay_ids=defaultdict(set);statuses=defaultdict(set)
    first=detail.max_column
    helper=['商品简称','核算数量','数量说明','订单表匹配','订单状态','订单表折后金额','结算与订单金额差','分类费用待核','已确认超大件费','未解释运费','行收支差额','另列运费（收支）']
    if returns:helper.append('关联售后单及状态')
    for i,h in enumerate(helper[1:],first+1):detail.cell(1,i,h)
    for c in detail[1][:first]:
        if c.value=='商家折扣':
            # Identical Chinese headers are disambiguated by their sales/refund section.
            prior=[text(x.value) for x in detail[1][:c.column-1]]
            c.value='商家折扣（退款侧）' if any('退款小计' in x for x in prior) else '商家折扣（销售侧）'
    main_cols={h:find(dc,h) for h in MAIN if find(dc,h)}
    ship_cols={i:label for h,label in SHIP.items() if (i:=find(dc,h))}
    known_fee_cols=set(main_cols.values())|set(ship_cols)|{find(dc,'智能营销计划'),find(dc,'总费用')}
    item_key=lambda r:(text(value(detail,r,dc,'订单ID/调整单ID')),text(value(detail,r,dc,'SKU ID')))
    refunds_by_item=defaultdict(int)
    for r in rows:
        if dec(value(detail,r,dc,'总收入'))<0:refunds_by_item[item_key(r)]+=1
    cases=load_returns(wb,returns,{item_key(r) for r in rows}) if returns else {}
    from browser_jobs import pivot,sheet as source_sheet
    pivot_rows=[]
    fee_pivot_rows=[]
    account_rows=[]
    for r in rows:
        val=lambda *h:value(detail,r,dc,*h)
        money=lambda *h:dec(val(*h))
        oid,sid,kid=map(text,(val('订单ID/调整单ID'),val('结算单 ID'),val('SKU ID')))
        match=order_index.get((oid,kid),[])
        unique=len(match)==1
        def orderval(*h):return value(orders,match[0],oc,*h) if unique else None
        sku=identify(kid,val('商品名称'),orderval('Seller SKU','商家SKU'));total=sums[sku]
        def flag(kind,msg,amount=None,proof='本期平台结算文件'):
            issue(kind,msg,amount,oid,sid,text(val('付款 ID')),sku,proof)
        if sku=='待分配':flag('SKU 待分配','请核实商品或组合件；费用保留在待分配列。')
        if read_date(val('结算日期')).strftime('%Y.%m')!=month:flag('结算跨月','该行结算日期与报告期末月份不同。')
        rev,net,fees,adj=map(money,['总收入','结算总金额','总费用','调整'])
        sale,refund,units=map(money,['享受商家折扣后小计','享受商家折扣后的退款小计','数量'])
        if revenue_header=='总成交额' and rev!=sale+refund:
            flag('成交额核对','总成交额与折后销售和带符号退款小计之和不一致，请复核该行。',rev-sale-refund)
        original=dec(orders.cell(match[0],price).value) if unique else ZERO
        qty,reason=count_units(rev,sale,refund,units,unique,original,dec(orderval('Sku Quantity of return','退货数量')),dec(orderval('Quantity','数量')))
        records=cases.get((oid,kid),[])
        if rev<0 and records:
            completed=[s for s in records if key(s[4]) in ('completed','已完成')]
            confirmed=[s for s in completed if key(s[3]) in ('return and refund','退货退款') and
                       s[6]>0 and s[6]==int(s[6]) and s[6]<=units and s[5]*s[6]==-refund and rev==refund and not sale]
            if unique and len(completed)==len(confirmed)==1 and original>0 and dec(orderval('Quantity','数量'))*confirmed[0][5]==original:
                qty,reason=-int(confirmed[0][6]),'已完成退货、原成交单价及商品退款一致'
            else:qty,reason=None,'售后状态、范围或退款价格待核'
        if rev<0 and refunds_by_item[oid,kid]>1:qty,reason=None,'同商品多次负收入，退款件数待核'
        if sku=='待分配':qty,reason=None,'商品及件数待核'
        if '待核' in reason:flag('件数待核',reason,rev)
        if orders_path and not unique:flag('订单匹配','订单导出未覆盖该订单＋SKU' if not match else '同一订单＋SKU 有多条，暂不选取成交金额。')
        if unique and rev!=original:flag('订单金额差','按结算收入核算；请查订单折扣、退款及补贴。',rev-original)
        costs={h:-dec(detail.cell(r,c).value) for h,c in main_cols.items()}
        difference=-fees-sum(costs.values())
        for category,cost in (*costs.items(),("待归类费用",difference)):
            if cost:
                fee_pivot_rows.append([sku,category,cost,currency,oid,sid,source.name,detail.title,r])
        if difference:
            flag('费用待归类','总费用与已分类项目不一致，差额保留待核。',difference)
        unknown=[]
        for c in detail[r][:first]:
            h=text(detail.cell(1,c.column).value)
            if c.column in known_fee_cols or not isinstance(c.value,(int,float,Decimal)) or not c.value:continue
            if re.search('fee|commission|subsidy|费用|费$|佣金|补贴',h,re.I):unknown.append(h)
        if unknown:flag('其他非零字段','请核实字段层级：'+'、'.join(unknown))
        group=money('智能营销计划')
        if group and group!=money('智能营销费')+money('智能营销活动时段费'):
            flag('智能营销层级','计划汇总与两项已识别明细有差额，核实其他子项。',group-money('智能营销费')-money('智能营销活动时段费'))
        shipping=costs.get('商家运费',ZERO)
        components={label:-dec(detail.cell(r,c).value) for c,label in ship_cols.items()}
        if fee_accounts is not None:
            fbt, reverse = (components.get(label, ZERO) for label in ('FBT 履约费', '退货运费'))
            expense = [(name, value) for name, value in costs.items() if name != '商家运费']
            expense.extend([('FBT 履约费', fbt), ('退货运费', reverse),
                            ('FBT 运费其他构成待核' if fbt else '商家运费', shipping-fbt-reverse),
                            ('待归类费用', difference)])
            aliases = {'FBT 履约费':'FBT卖家运费', '商家运费':'卖家运费', '智能营销费':'智能推荐费',
                       '联盟服务商佣金':'联盟合作伙伴佣金','联盟服务商店铺广告佣金':'联盟合作伙伴店铺广告佣金'}
            for expense_name, fee_value in expense:
                if fee_value:
                    account_rows.append((expense_name, fee_value, currency, oid, f'{detail.title}!{r}',
                                         fee_accounts.match('TikTok', expense_name, aliases.get(expense_name, ''))))
        ship_gap=shipping-sum(components.values())
        verified=ZERO
        if (month,oid,sid,sku,str(ship_gap)) in VERIFIED_SHIPPING:
            verified=ship_gap;ship_gap=ZERO
            flag('已核实运费','超大件包裹费已含于商家运费。',verified,'导入的核实规则')
        if ship_gap:flag('运费差额','可见运费子项与总额不符，待平台展开明细。',ship_gap)
        separate=money('Total shipping','Total shipping amount','Shipping','运费总额','总运费')
        pivot_rows.append([month,sku,kid,currency,oid,sid,types[r],qty,rev,fees,adj,separate,net,
                           source.name,detail.title,r])
        balance=rev+fees+adj+separate-net
        if balance:flag('单行收支差额','收入＋费用＋调整＋另列运费与结算净额有差额。',balance)
        for k,v in {'核算数量':qty or ZERO,'总收入':rev,'结算总金额':net,'总费用':fees,'调整':adj,'另列运费':separate,
                    '待归类费用':difference,'已确认超大件费':verified,'未解释运费':ship_gap,**costs,**components}.items():total[k]+=v
        row_values=[sku,qty,reason,'已匹配' if unique else ('多行待核' if match else '未匹配' if orders_path else '未提供'),
                    orderval('Order Status','订单状态'),original if unique else None,rev-original if unique else None,
                    difference,verified,ship_gap,balance,separate]
        if returns:row_values.append(' / '.join(s[0]+' '+s[4] for s in records))
        safe_cell(detail,r,sku_col,sku)
        for i,v in enumerate(row_values[1:],first+1):
            if v is not None:
                cell=safe_cell(detail,r,i,v)
                if i>=first+5:cell.number_format=MONEY
        details_by_id[sid]+=net
        if not sid:flag('缺少结算单 ID','明细无法按单号核对。',net)
    for r in range(2,stm.max_row+1):
        if not any(c.value is not None for c in stm[r]):continue
        sid=text(value(stm,r,sc,'结算单 ID'));pid=text(value(stm,r,sc,'付款 ID'))
        amount=dec(stm.cell(r,stmt_amount).value);settles[sid]+=amount;pay_ids[sid].add(pid)
        payable=value(stm,r,sc,'应付额')
        due[pid]+=dec(payable) if payable not in (None,'','-','/') else amount
        if not pid or not sid:issue('标识缺失','结算单或付款 ID 缺失。',amount,sid=sid,pid=pid)
    for r in range(2,pay.max_row+1):
        if not any(c.value is not None for c in pay[r]):continue
        pid=text(value(pay,r,pc,'付款 ID'));amount=dec(pay.cell(r,pay_amount).value)
        status=text(value(pay,r,pc,'状态'));statuses[pid].add(status)
        paid[pid]+=amount
        if not pid or status.casefold() not in ('paid','completed','成功','已付款','已完成'):
            issue('付款状态','需复核付款状态：'+status,amount,pid=pid)
    statements.append(['结算单 ID','付款 ID','明细净额','对账单净额','明细减对账单','核对情况'])
    for sid in sorted(details_by_id.keys()|settles.keys()):
        difference=details_by_id.get(sid,ZERO)-settles.get(sid,ZERO)
        ok=sid and sid in settles and sid in details_by_id and not difference
        statements.append([sid,' / '.join(sorted(pay_ids[sid])),details_by_id.get(sid),settles.get(sid),difference,'相符' if ok else '待核'])
        if not ok:issue('结算单核对','明细与结算单未匹配或金额不符。',difference,sid=sid)
    payments.append(['付款 ID','结算应付','平台付款金额','付款减应付','付款状态','核对情况'])
    for pid in sorted(due.keys()|paid.keys()):
        gap=paid.get(pid,ZERO)-due.get(pid,ZERO)
        verdict=('未匹配本期结算单' if pid not in due else '未见本期付款' if pid not in paid else
                 '金额差异' if gap else '金额相符')
        payments.append([pid,due.get(pid),paid.get(pid),gap,'、'.join(sorted(statuses[pid])),verdict])
        if verdict!='金额相符':issue('付款核对',verdict+'；需结合历史付款／结算记录。',gap,pid=pid)
    if gateway:reconcile_bank(wb,gateway,currency,paid,issue)
    from sku_order import sku_rank
    skus=sorted(sums,key=sku_rank)
    grand=lambda field:sum((s[field] for s in sums.values()),ZERO)
    def sku_sum(ws,r,c,sku_ref,src_col,number,sign='',fmt=MONEY):
        if src_col:
            expr=f'{sign}SUMIF({refcol(detail,sku_col)},{sku_ref},{refcol(detail,src_col)})'
            formula(ws,r,c,expr,number,fmt)
        else:ws.cell(r,c,0).number_format=fmt
    summary.append(['商品简称','核算数量','商品收入','结算净额'])
    for r,sku in enumerate(skus,2):
        summary.cell(r,1,sku)
        for j,(k,col) in enumerate([('核算数量',first+1),('总收入',find(dc,'总收入')),('结算总金额',find(dc,'结算总金额'))],2):
            sku_sum(summary,r,j,f'A{r}',col,sums[sku][k],fmt='0' if j==2 else MONEY)
    bottom=summary.max_row+1;summary.cell(bottom,1,'合计')
    for j,k in enumerate(['核算数量','总收入','结算总金额'],2):
        col=letter(j)
        formula(summary,bottom,j,f'SUM({col}2:{col}{bottom-1})' if skus else '0',grand(k),'0' if j==2 else MONEY)
    fee.append(['费用项目（支出为正）',*skus,'合计'])
    used_main=[h for h in main_cols if any(dec(detail.cell(r,main_cols[h]).value) for r in rows)]
    def line(name,col,sign='-',field=None):
        r=fee.max_row+1;fee.cell(r,1,name);field=field or name
        for j,sku in enumerate(skus,2):
            sku_sum(fee,r,j,letter(j)+'$1',col,sums[sku][field],sign)
        last=len(skus)+2
        formula(fee,r,last,f'SUM(B{r}:{letter(last-1)}{r})' if skus else '0',grand(field))
        return r
    for name in used_main:line(name,main_cols[name])
    line('待归类费用',first+7,'')
    fee_end=fee.max_row;fr=fee_end+1;fee.cell(fr,1,'费用合计（含待归类）')
    for j,k in enumerate([*skus,None],2):
        col=letter(j);amount=-sums[k]['总费用'] if k is not None else -grand('总费用')
        formula(fee,fr,j,f'SUM({col}2:{col}{fee_end})',amount)
    base=line('订单明细总费用',find(dc,'总费用'),'-','总费用')
    # Net expense in this row is the negative of the original signed total.
    for j,k in enumerate([*skus,None],2):
        cache[fee.title][fee.cell(base,j).coordinate]=-(sums[k]['总费用'] if k is not None else grand('总费用'))
    check=base+1;fee.cell(check,1,'分类费用与明细差额')
    for j in range(2,len(skus)+3):
        c=letter(j);formula(fee,check,j,f'{c}{fr}-{c}{base}',ZERO)
    rate=check+1;fee.cell(rate,1,'费用率')
    for j,k in enumerate([*skus,None],2):
        rr=j if k is not None else bottom
        denom=ref(summary,3,rr);amount=sums[k]['总收入'] if k is not None else grand('总收入')
        expense=-sums[k]['总费用'] if k is not None else -grand('总费用')
        formula(fee,rate,j,f'IF({denom}=0,"无可用收入",{letter(j)}{fr}/{denom})',expense/amount if amount else '无可用收入','0.0%')
    fee.append(['运费构成（已含于商家运费）',*skus,'合计']);ship_start=fee.max_row+1
    for i,label in ship_cols.items():
        if any(dec(detail.cell(r,i).value) for r in rows):line(label,i)
    line('已确认超大件费',first+8,'');line('未解释运费',first+9,'')
    ship_end=fee.max_row;fee.append(['运费构成合计'])
    for j,k in enumerate([*skus,None],2):
        c=letter(j);r=ship_end+1
        formula(fee,r,j,f'SUM({c}{ship_start}:{c}{ship_end})',sums[k]['商家运费'] if k is not None else grand('商家运费'))
    def summary_amount(title,expr,amount):
        r=summary.max_row+1;summary.cell(r,1,title);formula(summary,r,2,expr,amount);return r
    summary.append(['收支及核对',currency])
    rr=summary_amount('收入',f'C{bottom}',grand('总收入'))
    for i,name in enumerate([*used_main,'待归类费用'],2):
        summary_amount(name,ref(fee,len(skus)+2,i),grand(name))
    cr=summary_amount('费用合计',ref(fee,len(skus)+2,fr),-grand('总费用'))
    adjcol=find(dc,'调整')
    ar=summary_amount('调整',f'SUM({refcol(detail,adjcol)})' if adjcol else '0',grand('调整'))
    sr=summary_amount('另列运费（费用外）',f'SUM({refcol(detail,first+11)})',grand('另列运费'))
    nr=summary_amount('订单结算净额',f'D{bottom}',grand('结算总金额'))
    summary_amount('收支与订单差额',f'B{rr}-B{cr}+B{ar}+B{sr}-B{nr}',grand('总收入')+grand('总费用')+grand('调整')+grand('另列运费')-grand('结算总金额'))
    st=summary_amount('对账单结算总额',f'SUM({refcol(stm,stmt_amount)})',sum(settles.values()))
    summary_amount('明细减对账单',f'B{nr}-B{st}',grand('结算总金额')-sum(settles.values()))
    pr=summary_amount('平台付款表合计',f'SUM({refcol(pay,pay_amount)})',sum(paid.values()))
    summary_amount('平台付款减结算净额',f'B{pr}-B{nr}',sum(paid.values())-grand('结算总金额'))
    report_amount=meta.get('total settlement amount')
    if report_amount is None:issue('报告核对','报告未找到可核实的结算总金额。')
    else:
        summary.append(['平台报告结算金额',dec(report_amount)])
        gap=grand('结算总金额')-dec(report_amount)
        summary_amount('明细减平台报告',f'B{nr}-B{summary.max_row}',gap)
        if gap:issue('报告核对','明细与报告结算总额不符。',gap)
    stamp=re.search(r'income_(\d{14})',source.name)
    for label,val in [('报告期间',period),('报告时区',meta.get('timezone')),('币种',currency),('来源文件',source.name),
                      ('文件名所示导出时间',datetime.strptime(stamp.group(1),'%Y%m%d%H%M%S').isoformat(' ') if stamp else '未标注'),
                      ('网关／银行实收','见实收核对：'+gateway.name if gateway else '未提供流水，当前仅核对平台付款'),('明细范围','增删源明细后，请重新导入生成。')]:
        summary.append([label,val])
    for s,widths in [(summary,[31,55,18,18]),(fee,[36]+[17]*(len(skus)+1)),(statements,[26,28,18,18,18,18]),
                     (payments,[27,20,20,20,20,26]),(issues,[13,25,25,25,16,18,22,43,68])]:
        format_sheet(s,widths)
    for s,cols in ((statements,[3,4,5]),(payments,[2,3,4]),(issues,[6])):
        for r in range(2,s.max_row+1):
            for c in cols:s.cell(r,c).number_format=MONEY
    for c in range(first+1,first+len(helper)):detail.column_dimensions[letter(c)].width=34 if c==first+2 else 21
    for s in (detail,stm,pay,orders):
        for c in s[1]:
            if idfield(c.value):s.column_dimensions[c.column_letter].width=25
    if progress:progress()
    ledger=source_sheet(wb,"结算透视底表",["月份","商品简称","SKU ID","币种","订单或调整单号","结算单 ID","交易类型","核算数量",
                      "收入","费用","调整","另列运费","结算净额","来源文件","原始页签","源行号"],pivot_rows)
    pivot(wb,wb.create_sheet("结算透视"),"TikTok 收支明细（"+currency+"）",ledger,"商品简称",["收入","费用","调整","另列运费","结算净额"],["交易类型","币种"])
    if fee_accounts is not None:
        from fee_accounts import write_expenses
        write_expenses(wb, fee_accounts, account_rows)
    if fee_pivot_rows:
        fee_source=source_sheet(wb,"费用项目底表",["商品简称","费用类目","费用金额","币种","订单或调整单号","结算单 ID","来源文件","原始页签","源行号"],fee_pivot_rows)
        pivot(wb,wb.create_sheet("费用项目透视"),"TikTok 费用（扣费为正、返还为负）",fee_source,"费用类目",["费用金额"],["商品简称","币种"])
    from tiktok_pivots import add_source_views
    add_source_views(wb,original_sheets,detail,stm,report,pay,orders if orders_path else None,first,currency)
    wb.active=0
    for s in wb:s.sheet_view.tabSelected=(s==summary)
    outdir.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=outdir) as td:
        ready=Path(td)/'ready.xlsx'
        from workbook_notes import tiktok as add_notes
        add_notes(wb,source.name,detail.title,currency,cache)
        from tiktok_review import classify
        classify(wb,history_path)
        cover=wb['透视汇总']
        summary['F1']='查看透视汇总 →'
        summary['F1'].hyperlink="#'透视汇总'!A1"
        summary['F1'].style='Hyperlink'
        wb.active=wb.index(cover)
        for tab in wb:tab.sheet_view.tabSelected=tab==cover
        from tiktok_template import export
        pending_rows,verified=export(source,ready,month,currency,detail,sku_col,first,rows,skus,sums,
                                     fee_accounts,history_path,gateway,orders_path,issues,dates,meta)
        pending=len(pending_rows)
        count=1
        while True:
            suffix='' if count==1 else f' ({count})'
            output=outdir/f'TikTok{month}_整理及科目映射{suffix}.xlsx'
            try:
                with output.open('xb') as final,ready.open('rb') as result:
                    import shutil
                    shutil.copyfileobj(result,final)
                break
            except FileExistsError:count+=1
            except OSError:
                if os.name!='nt':raise
                try:os.rename(ready,output);break
                except FileExistsError:count+=1
    view=None
    if with_view:
        from tiktok_view import dashboard
        view=dashboard(wb)
    return dict(view=view,issues=pending_rows,month=month.replace('.', '-'), orderIds=sorted({item_key(r)[0] for r in rows if item_key(r)[0]}), file=str(output.resolve()),rows=len(rows),review=pending,verified=verified,total=f'{grand("结算总金额"):,.2f}',sales=bool(orders_path),
                summary=f'{month} · {len(rows)} 条结算明细 · {currency}')

def cache_sheets(raw,output,wb,cache):
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    paths={f'xl/worksheets/sheet{i}.xml':cache[s.title] for i,s in enumerate(wb,1) if s.title in cache}
    with ZipFile(raw) as zin,ZipFile(output,'w') as zout:
        for member in zin.infolist():
            data=zin.read(member)
            if member.filename in paths:
                values=paths[member.filename];root=ET.fromstring(data)
                for c in root.iter(ns+'c'):
                    coord=c.get('r')
                    if coord in values:
                        v=values[coord];c.set('t','str' if isinstance(v,str) else 'n')
                        c.find(ns+'v').text=str(v)
                data=ET.tostring(root,encoding='utf-8')
            zout.writestr(member,data)

