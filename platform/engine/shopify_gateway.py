"""Currency-specific reconciliation and current-period dispute detail."""
from collections import defaultdict
from openpyxl.utils import get_column_letter


def write_reconciliation(wb, detail, summary, month, gateway_map, gateway_all, matched_refs,
                         hdr_font, hdr_fill, hdr_align, data_font, d_align, d_left, thin,
                         money_fmt, ref_order_map, site_currency):
    from copy import copy
    ws = wb.create_sheet('网关对账')
    ca = site_currency == 'CAD'
    pn = 'Payoneer'
    sp = 'ShopifyPayment'
    channels = [(pn, 'CAD')] if ca else []
    channels += [(pn, 'USD'), ('PayPal', site_currency), ('Oceanpayment', site_currency),
                 ('LianLianGlogal', site_currency), (sp, 'USD')]
    currencies = ['CAD', 'USD'] if ca else ['USD']
    raw, matched = defaultdict(float), defaultdict(float)
    unmatched, disputes, fx = [], [], []
    dispute_notes = defaultdict(list)
    for ref, records in gateway_all.items():
        order = ref_order_map.get(ref, '')
        for rec in records:
            gateway, currency = rec['gateway'], rec['currency']
            amt, usd = rec['amount'], rec.get('amount_usd', 0)
            when = rec['date'].isoformat() if rec['date'] else ''
            for channel in channels:
                name, unit = channel
                if name != gateway:
                    continue
                if unit == 'USD' and name in (pn, sp):
                    value = usd
                elif currency == unit:
                    value = amt
                else:
                    continue
                raw[channel] += value
                if ref in matched_refs and not rec['dispute']:
                    matched[channel] += value
            if ref not in matched_refs:
                unmatched.append([gateway, ref, order, amt, currency, when, rec['source_file'],
                                  '是' if rec['dispute'] else '', '待核对付款引用或往期结算'])
            if rec['dispute'] and (not when or when[:7] == month):
                disputes.append([order, gateway, ref, rec['txn_type'], amt, usd if gateway == pn else None,
                                 currency, when, '已从到账中剔除' if order else '未检索到订单号'])
                if order:
                    dispute_notes[order].append(f"{gateway}{rec['txn_type']} {amt:+.2f}{currency}")
        g = gateway_map[ref]
        if not ca and g['gateway'] == pn and g['currency'] == 'USD' and g['amount_usd']:
            delta = round(g['amount_usd'] - g['amount'], 2)
            if delta:
                fx.append([pn, ref, order, g['amount'], 'USD', g['amount_usd'], delta])

    def heading(values):
        ws.append(values)
        for cell in ws[ws.max_row][:len(values)]:
            cell.font, cell.fill, cell.alignment = hdr_font, hdr_fill, hdr_align

    def section(title, labels, rows):
        ws.append([])
        ws.append([title])
        heading(['序号', *labels])
        for number, row in enumerate(rows, 1):
            ws.append([number, *row])
        if not rows:
            ws.append(['无'])

    heading(['', *[f'{name}({unit})' for name, unit in channels],
             *[f'合计({unit})' if ca else '合计' for unit in currencies]])
    def amounts(ledger):
        return [ledger[ch] for ch in channels] + [
            sum(ledger[ch] for ch in channels if ch[1] == unit) for unit in currencies]
    a, b = amounts(raw), amounts(matched)
    for title, values in [('网关CSV原始总额', a), ('模板已匹配金额', b),
                          ('差额', [x-y for x,y in zip(a,b)])]:
        ws.append([title, *[round(v, 2) for v in values]])
    ws.append(['匹配率', *[y/x if x else 'N/A' for x,y in zip(a,b)]])
    for c in ws[5][1:]:
        c.number_format = '0.0%'
    ws.append([])
    section('未匹配的网关记录', ['网关','付款ID/Ref','订单号','金额','币种','日期','来源文件','争议','可能原因'], unmatched)
    section('当月 Dispute 动态', ['订单号','网关','付款ID/Ref','网关动态类型','金额(本币)','金额(USD结算)','币种','日期','说明'], disputes)
    if not ca:
        section('汇率差核对', ['网关','付款ID/Ref','订单号','originalAmount','币种','billingAmount(USD)','差额'], fx)
        matching = round(a[-1] - b[-1], 2)
        currency_delta = round(sum(row[-1] for row in fx), 2)
        for title, value in [('差异汇总-匹配差（含未匹配及争议）',matching),
                             ('差异汇总-字段金额差（billing 减 original）',currency_delta),
                             ('差异汇总-合计',round(matching+currency_delta,2))]:
            ws.append([title,None,None,value])
    else:
        ws.append(['CAD 交易额与 USD 结算额分别核对。'])
    for idx, width in enumerate([26,24,36,30,24,20,20,20,23,36],1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = 'B2'

    deposits = {r[0]:(r[14],r[15]) for r in summary.values if r[0]} if ca else {}
    seen = set()
    for row in range(3, detail.max_row+1):
        order = detail.cell(row,4).value
        if order in dispute_notes:
            cell = detail.cell(row,25)
            cell.value = '；'.join(filter(None,[str(cell.value or '').replace('⚠️网关Dispute','').strip('； '),
                                                '⚠️当月发生dispute提醒：'+' / '.join(dispute_notes[order])]))
        if ca and order not in seen:
            for col, amount in enumerate(deposits.get(order, (None,None)),27):
                target = detail.cell(row,col)
                target.value = amount
                target._style = copy(detail.cell(row,14)._style)
            seen.add(order)
    if ca:
        for col, unit in [(27,'CAD'),(28,'USD')]:
            letter = get_column_letter(col)
            detail.cell(2,col,f'到账金额({unit})')._style = copy(detail.cell(2,14)._style)
            detail.column_dimensions[letter].width = 18
            detail.cell(1,col,f'=SUBTOTAL(9,{letter}3:{letter}{max(3,detail.max_row)})').number_format = money_fmt
        detail.auto_filter.ref = f'A2:AB{detail.max_row}'
