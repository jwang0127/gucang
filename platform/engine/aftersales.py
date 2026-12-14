"""Monthly evidence for physical returns, return requests and financial postings."""
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import re

from openpyxl import load_workbook
from sop import compact, return_base, shipment


def event_day(v):
    if v is None or not str(v).strip():
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    token=str(v).strip().split('T')[0].split(' ')[0]
    if re.fullmatch(r'\d{1,2}-[A-Za-z]{3}-\d{4}',token):
        dd,mm,yy=token.split('-')
        return date(int(yy),'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split().index(mm.title())+1,int(dd))
    for fmt in ('%Y-%m-%d','%m/%d/%Y','%m/%d/%y'):
        try:
            return datetime.strptime(token, fmt).date()
        except ValueError:
            pass
    raise ValueError(f'售后凭据日期无法读取：{v}')


def read_sheet(wb, name, field):
    if name not in wb.sheetnames:
        return []
    rows = iter(wb[name].values)
    for i, header in enumerate(rows, 1):
        if field in header:
            return [dict(zip(header, row), _line=n) for n, row in enumerate(rows, i+1) if any(row)]
        if i == 8:
            break
    raise ValueError(f'工作表「{name}」缺少列 {field}')


def make(month, transactions, history, codes, sales, evidence, online, note, currency='USD'):
    forms, fba, stock, dispatch, reviewed, checked_stock, historical_money = [], [], [], [], [], [], []
    if sales and sales.suffix.lower() == '.xlsx':
        wb = load_workbook(sales, read_only=True, data_only=True)
        try:
            forms = read_sheet(wb,'FBM退货','订单编号')
            fba = read_sheet(wb,'FBA退货','order-id')
            stock = read_sheet(wb,'谷仓亚马逊退货','退货单号')
            dispatch = read_sheet(wb,'谷仓亚马逊订单','订单参考号')
        finally:
            wb.close()
    if evidence:
        wb = load_workbook(evidence, read_only=True, data_only=True)
        try:
            if not {'谷仓收货追溯','差异解释'} <= set(wb.sheetnames):
                raise ValueError('售后复核底稿请选择含「谷仓收货追溯」和「差异解释」的工作簿')
            checked_stock = read_sheet(wb,'谷仓收货追溯','谷仓退单')
            reviewed = read_sheet(wb,'差异解释','订单号')
            historical_money = read_sheet(wb,'逐笔对账','入账时间（原时区）')
        finally:
            wb.close()
    def key(oid, sku):
        return return_base(oid), compact(sku)
    channels, by_code, tracking = defaultdict(set), defaultdict(set), defaultdict(set)
    for r in history:
        if r['item-status'] != 'Shipped' or (r['quantity'] or 0) <= 0 or 'cancel' in str(r['order-status']).lower():
            continue
        k = key(r['amazon-order-id'],r['sku'])
        ch = {'amazon':'FBA','merchant':'FBM','afn':'FBA','mfn':'FBM'}.get(str(r['fulfillment-channel']).lower())
        if ch:
            channels[k].add(ch)
        for code in {k[1], *codes.get(k[1], ())}:
            by_code[k[0], code].add(k)
    events, money, summaries = [], [], []
    stats = defaultdict(lambda: defaultdict(Decimal))
    observed = defaultdict(set)
    seen = {}
    site_orders={return_base(r['order id']) for r in transactions} | {return_base(r['amazon-order-id']) for r in history}
    def add(k, kind, day, qty, ref, source, why='', amount=None, identity=None):
        if currency!='USD' and k[0] not in site_orders:return
        if not day or not all(k):
            return
        observed[k].add((day.isoformat()[:7],kind))
        if day.replace(day=1) != month:
            return
        if identity:
            fingerprint = k,kind,identity
            values = day,qty,amount
            if fingerprint in seen:
                if seen[fingerprint] != values:
                    note('待核对',None,k[0],f'{kind} 凭据 {ref} 的日期、数量或金额冲突，复核来源行。')
                return
            seen[fingerprint] = values
        stats[k][kind] += Decimal(str(qty or 0))
        events.append([day.isoformat(),*k,kind,qty,amount,ref,source,why])
    # The online records supersede the same event in the local monthly extract.
    api_forms=[]
    for i,r in enumerate(online.get('fbm',[]),2):
        api_forms.append({'订单编号':r.get('Order ID'),'卖家 SKU':r.get('Merchant SKU'),
            '亚马逊退货编号':r.get('Amazon RMA ID'),'订单商品编号':r.get('Order Item ID'),
            '退货申请日期':r.get('Return request date'),'退货送达日期':r.get('Return delivery date'),
            '申请件数':r.get('Return quantity'),'退款金额':r.get('Refunded Amount'),'币种':r.get('Currency code'),
            '退货运单号':r.get('Tracking ID'),'退货原因':r.get('Return Reason'),'_line':i,'_source':'Amazon FBM API'})
    for r in api_forms+forms:
        k=key(r['订单编号'],r['卖家 SKU'])
        track=compact(r.get('退货运单号'))
        if track: tracking[track].add(k)
        ref=r.get('亚马逊退货编号')
        identity=(ref,str(r.get('订单商品编号') or '')) if ref else None
        src=f"{r.get('_source','FBM退货')} 第{r['_line']}行"
        qty=Decimal(str(r.get('申请件数') or 0))
        amt=r.get('退款金额')
        requested=event_day(r.get('退货申请日期'))
        try:
            amount=Decimal(str(amt).replace(',','')) if amt not in ('',None) and r.get('币种')==currency else None
            if amount is not None and not amount.is_finite(): raise InvalidOperation
        except InvalidOperation:
            amount=None
            if requested and requested.replace(day=1)==month: note('待核对',None,k[0],src+' 的退款金额不是有效数字，金额留空')
        add(k,'FBM申请',requested,qty,ref,src,r.get('退货原因'),amount,identity)
        add(k,'平台送达',event_day(r.get('退货送达日期')),qty,track,src,'平台送达日期',identity=identity)
    if online.get('fba') is not None:
        # Replace only this period; keep adjacent-month rows for evidence.
        fba=[r for r in fba if event_day(r['return-date']).replace(day=1)!=month]
        fba.extend(dict(r,_line=i,_source='Amazon FBA API') for i,r in enumerate(online['fba'],2))
    for r in fba:
        k=key(r['order-id'],r['sku'])
        ref=r.get('license-plate-number')
        add(k,'FBA实收',event_day(r['return-date']),Decimal(str(r['quantity'] or 0)),ref,
            f"{r.get('_source','FBA退货')} 第{r['_line']}行",' / '.join(str(r.get(x) or '') for x in
            ('fulfillment-center-id','reason','detailed-disposition','status')),identity=ref or None)
    verified=defaultdict(set)
    for r in checked_stock:
        k=key(r['亚马逊原单'],r['卖家 SKU'])
        if all(k):
            verified[r['谷仓退单'],compact(r['商品编码'])].add(k)
            if r['原销售渠道'] in ('FBA','FBM'): channels[k].add(r['原销售渠道'])
    raw_refs=set()
    for r in stock:
        rg,code=r['退货单号'],compact(r['商品编码'])
        raw_refs.add((rg,code))
        day=event_day(r.get('收货时间'))
        qty=Decimal(str(r['实收数量'] or 0))
        waiting = qty == 0 and not day
        if waiting: day=event_day(r.get('创建时间'))
        if not day or (qty<=0 and not waiting): continue
        candidates=verified.get((rg,code),set())
        via='已核谷仓退单＋商品'
        if not candidates:
            trace={k for k in tracking.get(compact(r.get('跟踪号')),()) if k in by_code.get((k[0],code),())}
            ids={return_base(r.get(x)) for x in ('原订单参考号','退货单参考号') if re.fullmatch(r'\d{3}-\d{7}-\d{7}',return_base(r.get(x)))}
            candidates=trace or set().union(*(by_code.get((oid,code),set()) for oid in ids))
            if not trace and len(ids)>1: candidates=set()
            via='运单＋商品' if trace else '原单号＋商品'
        if len(candidates)!=1:
            if day.replace(day=1)==month:
                note('待核对',None,rg,f'谷仓退单 {code}，实收 {qty} 件，参考号或商品缺少唯一对应，未归入订单')
            continue
        add(next(iter(candidates)),'谷仓建单待收' if waiting else '谷仓实收',day,qty,rg,f"谷仓亚马逊退货 第{r['_line']}行",
            f"{via}；平台原值 {r.get('销售平台') or '空'}；{r.get('退货类型') or ''}；{r.get('退货处理信息') or ''}")
    for r in checked_stock:
        rg,code=r['谷仓退单'],compact(r['商品编码'])
        if (rg,code) in raw_refs: continue
        qty=r['期内实收件']
        if qty and len(verified[rg,code])==1:
            add(next(iter(verified[rg,code])),'谷仓实收',event_day(r['收货日']),qty,rg,
                f"谷仓收货追溯 第{r['_line']}行",f"{r['匹配依据']}；仓单平台 {r['仓单平台原值'] or '空'}；{r['归属说明']}")
    # Undated replacement shipments are reference evidence, never current-month units.
    replacements=defaultdict(list)
    for r in dispatch:
        oid,kind=shipment(r['订单参考号'])
        if kind=='补发' and r.get('订单状态')=='已发货':
            hits=by_code.get((oid,compact(r.get('商品编码'))),set())
            if len(hits)==1: replacements[next(iter(hits))].append(f"{r['订单号']} × {r.get('实发数量')}")
    external=defaultdict(list)
    for r in reviewed:
        external[key(r['订单号'],r['卖家 SKU'])].append(r)
    for r in historical_money:
        if r['交易类型'] not in ('Refund','A-to-z Guarantee Claim','Adjustment'): continue
        stamp=str(r['入账时间（原时区）'])
        match=re.match(r'([A-Za-z]{3}) (\d{1,2}), (\d{4})',stamp)
        if match:
            mo='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split().index(match[1])+1
            observed[key(r['订单号'],r['卖家 SKU／订单级'])].add((f'{match[3]}-{mo:02d}',str(r['款项性质'])))
    for r in transactions:
        t=r['type']
        reimbursement=t=='Adjustment' and 'reimbursement' in str(r['description']).lower()
        if t not in ('Refund','A-to-z Guarantee Claim') and not reimbursement: continue
        k=key(r['order id'],r['sku'])
        if not k[1]: k=(k[0], '订单级')
        if not k[0]: k=(f"未关联订单（CSV {r['_源行']}）",k[1])
        ch={'Amazon':'FBA','Seller':'FBM','Merchant':'FBM'}.get(r.get('fulfillment'))
        if ch: channels[k].add(ch)
        val=lambda name: r.get(name) or Decimal(0)
        amount=val('total')
        kind=('商品退款' if val('product sales')<0 else '仅费用退款' if not val('product sales') else '退款冲正') if t=='Refund' else ('库存赔付' if reimbursement else '保障索赔')
        gross=-sum(val(f) for f in ('product sales','product sales tax','shipping credits','shipping credits tax',
            'gift wrap credits','giftwrap credits tax','Regulatory Fee','Tax On Regulatory Fee'))
        rebate=val('promotional rebates')+val('promotional rebates tax')
        stats[k][kind]+=1
        if t=='Refund':
            stats[k]['买家重算']+=gross-rebate
            stats[k]['净扣']-=amount
        else: stats[k][kind+'净额']+=amount
        money.append([r['_源行'],r['date/time'],*k,r['settlement id'],r.get('Transaction Status'),kind,
            val('product sales'),gross if t=='Refund' else None,rebate if t=='Refund' else None,
            gross-rebate if t=='Refund' else None,-amount if t=='Refund' else None,amount])
    for k,s in sorted(stats.items()):
        receipt=s['FBA实收']+s['谷仓实收']
        if s['商品退款']: label='退货退款' if receipt else '本月商品退款，未见本月实收'
        elif receipt: label='已退回并有保障索赔' if s['保障索赔'] else '本月实收，未见本月商品退款'
        elif s['仅费用退款']: label='仅费用退款'
        elif s['平台送达']: label='平台送达，仓收待证'
        elif s['FBM申请']: label='仅有退货申请'
        elif '谷仓建单待收' in s: label='谷仓建单，待实收'
        else: label='其他售后资金'
        other='；'.join(f'{m} {n}' for m,n in sorted(observed[k]) if m!=month.isoformat()[:7])
        checked=external.get(k,[])
        refs='；'.join(str(next((v for h,v in r.items() if str(h).startswith('平台退款核实说明') and v),
                               r.get('需补证事项') or '')) for r in checked)
        page=checked[0].get('订单页退款 '+currency) if len(checked)==1 else None
        summaries.append([*k,' / '.join(sorted(channels[k])) or '待核',label,
            *[s[n] for n in ('FBM申请','平台送达','FBA实收','谷仓实收','商品退款','仅费用退款','买家重算','净扣','保障索赔净额','库存赔付净额')],
            other,'；'.join(replacements.get(k,())),page,refs])
    pending=[]
    for k in sorted(replacements):
        checks=external.get(k,[])
        pending.append([*k,' / '.join(sorted(channels[k])) or '待核','；'.join(replacements[k]),
                        '；'.join(str(r.get('业务解释') or '') for r in checks),
                        '；'.join(str(r.get('需补证事项') or '') for r in checks)])
    return dict(events=events,money=money,summary=summaries,replacements=pending)
