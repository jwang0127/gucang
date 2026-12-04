"""Classify TikTok reconciliation findings from the files included in this run."""
import re
from collections import defaultdict
from datetime import datetime
from decimal import InvalidOperation
from openpyxl import load_workbook
from workbook_notes import page
from tiktok import normalized, text, dec, key, read_date, report_values


def entries(ws):
    rows=iter(ws.values)
    headers=[normalized(h) for h in next(rows)]
    for line,row in enumerate(rows,2):
        if any(text(v) for v in row):
            yield line,dict(zip(headers,row))


def number(v):
    if text(v) in ('','/','-'):
        return None
    try:
        return dec(v)
    except InvalidOperation:
        return None


def day(v):
    if not v:return None
    try:return read_date(v)
    except ValueError:
        try:return datetime.strptime(text(v).split()[0],'%m/%d/%Y').date()
        except ValueError:return None


def cancellation_reason(order, detail, subtotal, discount, sale, refund, revenue, fee, net):
    status=key(order.get('order status') or order.get('订单状态'))
    if status not in ('已取消','已取消订单','canceled','cancelled'):
        return None
    if (sale is None or sale<=0 or refund!=-sale or revenue!=0 or fee is None
            or net!=fee or number(detail.get('行收支差额'))!=0):
        return None
    def optional_amount(field):
        value=order.get(field)
        return 0 if field in order and not text(value) else number(value)
    amount=number(order.get('order amount'))
    reversed_amount=number(order.get('order refund amount'))
    offer=optional_amount('payment platform discount')
    taxes=optional_amount('taxes')
    shipping=optional_amount('shipping fee after discount')
    delivery=optional_amount('retail delivery fee')
    if None in (subtotal,discount,amount,reversed_amount,offer,taxes,shipping,delivery):
        return None
    if (min(subtotal,discount,offer)<0 or amount<=0 or sale!=subtotal+discount
            or reversed_amount!=subtotal+taxes+shipping+delivery or amount+offer!=reversed_amount):
        return None
    note=text(order.get('cancel reason') or order.get('取消原因'))
    reason=f'订单已取消（{note}）。' if note else '订单已取消。'
    reason+=f'折后销售 {sale:,.2f} 与商品退款 {refund:,.2f} 抵消，商品收入为零。'
    reason+=f'订单金额 {amount:,.2f} 加支付平台优惠 {offer:,.2f}，等于订单退款字段 {reversed_amount:,.2f}。'
    admin=number(detail.get('refund administration fee'))
    if admin:
        reason+=f'退款管理费 {admin:,.2f} 已计入总费用。'
    return reason+f'结算净额 {net:,.2f}。'


def history_matches(path, period, currency):
    """Only confirm a unique, posted opposite-side amount in a neighboring report."""
    history={}
    if not path:return history
    book=load_workbook(path,data_only=True)
    try:
        sheets={normalized(s.title):s for s in book}
        if not {'reports','payments','statements'}<=sheets.keys():
            raise ValueError('相邻月份账单需包含报告、对账单和付款页。')
        meta=report_values(sheets['reports'])
        dates=re.findall(r'\d{4}[-/]\d{2}[-/]\d{2}',text(meta.get('time period')))
        if not dates:raise ValueError('相邻月份账单缺少报告期间。')
        other=read_date(dates[-1]);current=read_date(period.replace('.','-')+'-01')
        if abs((other.year-current.year)*12+other.month-current.month)!=1 or text(meta.get('currency'))!=currency:
            raise ValueError('请选择与本期币种一致的上一月或下一月账单。')
        sides=defaultdict(lambda:defaultdict(list))
        for side in ('payments','statements'):
            ws=sheets[side]
            for line,r in entries(ws):
                pid=text(r.get('payment id'))
                if not pid:continue
                if side=='payments':
                    valid=key(r.get('status')) in ('paid','completed','已付款','已完成','成功')
                    amount=number(r.get('payment amount')) if valid else None
                    stamp=r.get('payment initiation date')
                else:
                    raw=r.get('payable amount')
                    if text(raw) in ('','/','-'):raw=r.get('settlement amount',r.get('total settlement amount'))
                    amount=number(raw)
                    stamp=r.get('statement date')
                sides[pid][side].append((amount,f'{path.name} · {ws.title} 第 {line} 行 · {text(stamp)[:10]}'))
        # A payment already paired within the neighboring report cannot settle this gap.
        for pid,sources in sides.items():
            if len(sources)==1:
                side,records=next(iter(sources.items()))
                if len(records)==1 and records[0][0] is not None:
                    history[pid,side]=records[0]
    finally:book.close()
    return history


def classify(wb, history_path=None):
    tabs={normalized(s.title):s for s in wb}
    detail=tabs['order details'];orders=wb['全部订单']
    amounts=wb['结算透视底表']
    period,currency=text(amounts.cell(2,1).value),text(amounts.cell(2,4).value)
    historical=history_matches(history_path,period,currency)
    by_key=defaultdict(list);order_index=defaultdict(list);dates=[];order_lines=defaultdict(int)
    for i,r in entries(detail):
        by_key[text(r.get('order/adjustment id')),text(r.get('statement id')),text(r.get('商品简称'))].append((i,r))
    for i,r in entries(orders):
        oid=text(r.get('order id') or r.get('订单号') or r.get('订单id'))
        order_index[oid,text(r.get('sku id'))].append((i,r))
        order_lines[oid]+=1
        created=day(r.get('created time') or r.get('订单创建日期'))
        if created:dates.append(created)
    earliest=min(dates,default=None)
    payments={text(r.get('payment id')):r for _,r in entries(wb['付款核对'])}
    receipts={(text(r.get('payment id')),text(r.get('币种'))):text(r.get('核对情况'))
              for _,r in entries(wb['实收核对'])} if '实收核对' in wb else {}
    audit=wb['异常说明']
    prior=wb['待解决问题']
    pending=[];verified=[]
    for record in list(prior.values)[3:]:
        kind,obj,reason,amount,unit,action,loc=record[:7]
        if kind=='检查结果':continue
        resolved=False
        if loc and loc.startswith('异常说明!A'):
            ln=int(loc.split('!A')[1]);oid,sid,pid,sku=[text(audit.cell(ln,j).value) for j in (2,3,4,5)]
            details=by_key.get((oid,sid,sku),[])
            if len(details)==1:
                n,r=details[0];source=f'{detail.title} 第 {n} 行'
                matches=order_index.get((oid,text(r.get('sku id'))),[])
                rev=number(r.get('total revenue',r.get('总成交额')))
                sale=number(r.get('subtotal after seller discounts'));refund=number(r.get('refund subtotal after seller discounts'))
                net=number(r.get('total settlement amount'));fee=number(r.get('total fees'))
                if kind=='订单金额差' and len(matches)==1:
                    oi,o=matches[0]
                    paid=number(o.get('sku subtotal after discount',o.get('sku折后小计',o.get('折后金额'))))
                    discount=number(o.get('sku platform discount',o.get('平台折扣')))
                    if rev is not None and paid is not None:
                        delta=rev-paid
                        reason=f'结算收入 {rev:,.2f}，订单折后小计 {paid:,.2f}，差额 {delta:,.2f}。'
                        resolved=(paid>=0 and sale==rev and refund==0 and discount is not None and discount>0 and delta==discount)
                        if discount is not None:reason+=f'订单平台折扣 {discount:,.2f}。'
                        if resolved:reason+='折后小计加平台折扣等于结算收入。'
                        if not resolved and order_lines[oid]==1:
                            explanation=cancellation_reason(o,r,paid,discount,sale,refund,rev,fee,net)
                            if explanation:
                                resolved=True
                                reason=explanation
                        action=f'{source}；全部订单 第 {oi} 行'+('' if resolved else '；核对折扣及退款构成。')
                elif kind=='订单匹配' and not matches:
                    created=day(r.get('订单创建日期') or r.get('order created date') or r.get('order creation date'))
                    reason='导入的订单中没有同一订单号和 SKU。'
                    if earliest and created and created<earliest:
                        reason+=f'该单创建于 {created}，导入订单最早创建于 {earliest}。'
                        action='补充覆盖该下单日期的订单导出，以订单号和 SKU 复核。'
                    elif sale and refund is not None and sale==-refund and net is not None:
                        reason+=f'折后销售 {sale:,.2f} 与退款 {refund:,.2f} 抵消，结算净额 {net:,.2f}。'
                        action='使用含取消、退款状态的全量订单核对。'
                elif kind=='其他非零字段':
                    retail=number(r.get('零售运费',r.get('retail delivery fee')))
                    charge=number(r.get('零售运费付款',r.get('retail delivery fee payment')))
                    reversal=number(r.get('零售运费退款',r.get('retail delivery fee refund')))
                    names=reason.split('：')[-1].split('、')
                    if (all(key(h) in ('零售运费','retail delivery fee','retail delivery fee payment','retail delivery fee refund') for h in names)
                            and retail and charge is not None and reversal is not None and retail==charge+reversal
                            and rev is not None and fee is not None and net==rev+fee and number(r.get('行收支差额'))==0
                            and not number(r.get('调整',r.get('adjustment amount'))) and not number(r.get('另列运费（收支）'))):
                        resolved=True
                        reason=f'零售运费 {retail:,.2f} 等于付款 {charge:,.2f} 加退款 {reversal:,.2f}。收入 {rev:,.2f} 加总费用 {fee:,.2f} 等于结算净额 {net:,.2f}，无需另扣。'
                        action=source
            if kind=='付款核对' and pid in payments:
                p=payments[pid];due=number(p.get('结算应付'));paid=number(p.get('平台付款金额'))
                side='payments' if paid is None else 'statements'
                other=historical.get((pid,side))
                if (due is None)!=(paid is None):
                    value=due if paid is None else paid
                    missing='平台付款' if paid is None else '结算单'
                    reason=f'本期缺少对应{missing}，已知金额 {value:,.2f}。'
                    if paid is not None:
                        status=text(p.get('付款状态')) or '未注明'
                        received=receipts.get((pid,currency))
                        reason+=f'平台付款记录状态为“{status}”。'
                        reason+=(f'收款流水核对结果为“{received}”。' if received else '未提供对应收款流水，实际到账待核。')
                    if other and other[0]==value and (paid is None or key(p.get('付款状态')) in ('paid','completed','已付款','已完成','成功')):
                        resolved=True;reason+=f'相邻月份账单的付款 ID 与金额一致。';action=other[1]
                    else:
                        action=f'按付款 ID {pid} 查相邻月份的{missing}或平台记录。'
                        if other:reason+=f'相邻月份同 ID 金额 {other[0]:,.2f}，仍有差额。'
            audit.cell(ln,9).value=reason
        (verified if resolved else pending).append((kind,obj,reason,amount,unit,action,loc))
    if '操作步骤' in wb:
        ws=wb['操作步骤']
        from openpyxl.styles import Alignment
        for title,instruction,target in [
            ('订单月份与匹配','以收入账单报告期间确定月结月份，按结算日期核对。全部订单按订单号和 SKU 匹配，可含以前月份创建的订单。','全部订单'),
            ('订单金额差','用商品折后小计加 SKU 平台折扣核对结算收入。单行取消单另核对销售与退款是否抵消、订单金额加支付平台优惠是否等于退款、结算净额是否与费用相符。','已核实项目'),
            ('跨月付款与到账','按同币种、同付款 ID 和相同金额匹配相邻月份账单，付款记录须显示已付款。只有付款记录时保留结算单待核；实际到账另按收款流水核对。','付款核对')]:
            ws.append([title,instruction,target])
            ws.cell(ws.max_row,3).hyperlink=f"#'{target}'!A1"
            ws.cell(ws.max_row,3).style='Hyperlink'
            ws.cell(ws.max_row,2).alignment=Alignment(wrap_text=True,vertical='center')
            ws.row_dimensions[ws.max_row].height=52
    header=[c.value for c in prior[3]][:7]
    wb.remove(prior)
    widths=[22,34,65,18,11,52,26]
    page(wb,'待解决问题',1,f'{len(pending)} 条待跟进 · {len(verified)} 条已核实。',header,widths,
         pending or [('检查结果','','本次核对没有待解决问题。',None,'','','')],'814823')
    page(wb,'已核实项目',wb.index(wb['异常说明'])+1,f'{len(verified)} 条已核实记录。',
         ['核对项目','单号、SKU 或对象','核实原因','涉及数值','单位','核实依据','回查位置'],widths,
         verified or [('检查结果','','本期没有自动核实的差异。',None,'','','')],'184D52')
    return len(pending),len(verified)
