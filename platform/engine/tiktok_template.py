"""Render the reviewed TikTok settlement layout from current-period evidence."""
from collections import defaultdict
from datetime import date
from decimal import Decimal
import json
from pathlib import Path
import re
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L
from openpyxl.utils.datetime import to_excel
from fee_accounts import FeeAccounts
from tiktok import columns, dec, find, normalized, read_date, required, text
from tiktok_review import history_matches

LAYOUT = Path(__file__).with_name('tiktok-layout.zip')
RAW = ('Order details', 'Statements', 'Reports', 'Payments', 'Reserve', 'Reserve details', 'Fee explanation')
ZERO = Decimal(0)


class Grid:
    """Style IDs belong to the data-free, versioned Excel layout in this package."""
    def __init__(self, height, width):
        self.height, self.width = height, width
        self.cells = {}
        self.heights = {}

    def put(self, r, c, v=None, style=2, fx=None):
        self.cells[r, c] = (v, style, fx)
        self.height = max(self.height, r)
        self.width = max(self.width, c)

    def row(self, r, values, start=1, style=2, height=None):
        for i, v in enumerate(values, start):
            self.put(r, i, v, style)
        if height:
            self.heights[r] = height

    def title(self, title, sheet, headers):
        self.row(2, [None]*(self.width-2), 3, 14)
        self.put(2, 2, title, 15)
        self.put(3, 2, sheet)
        self.row(5, headers[1:], 2, 6, 30)

    def xml(self, template):
        widths = re.findall(rb'<x:col min="\d+" max="(\d+)"', template)
        if widths and int(widths[-1]) < self.width:
            extra = f'<x:col min="{int(widths[-1])+1}" max="{self.width}" width="20" customWidth="1"/>'
            template = template.replace(b'</x:cols>', extra.encode()+b'</x:cols>')
        parts = ['<x:sheetData>']
        for r in range(1, self.height+1):
            parts.append(f'<x:row r="{r}" ht="{self.heights.get(r,14)}" customHeight="1">')
            for c in range(1, self.width+1):
                val, style, fx = self.cells.get((r,c), (None,2,None))
                tag = f'<x:c r="{L(c)}{r}" s="{style}"'
                if val in (None,'') and not fx:
                    parts.append(tag+'/>')
                    continue
                if isinstance(val, date):
                    val = to_excel(val)
                kind = 'str' if isinstance(val,str) or val is None else 'b' if isinstance(val,bool) else 'n'
                if kind == 'b':
                    val = int(val)
                parts.append(tag+f' t="{kind}">')
                if fx:
                    parts.append('<x:f>'+escape(fx)+'</x:f>')
                if val not in (None,''):
                    parts.append('<x:v>'+escape(str(val)).replace('\r','&#13;')+'</x:v>')
                parts.append('</x:c>')
            parts.append('</x:row>')
        parts.append('</x:sheetData>')
        return template.replace(b'<x:sheetData/>', ''.join(parts).encode('utf8'))


def chart_rows(grid, meta, accounts):
    grid.row(1, meta['headers']['16'], 1, 13, 30)
    positions = {}
    for n, entry in sorted(accounts.tiktok_rows.items()):
        code, name, caption, platform, group, item = entry
        if not caption:
            parts = meta['captions'].get(str(n))
            if parts:
                ym, suffix, label = parts
                caption = 'TikTok'+ym+('月' if suffix else '')+'结算账单-'+label
            else:
                caption = 'TikTok '+item
        pos = len(positions)+2
        grid.row(pos, [n,code,name,caption,platform,group,item], 1, 1)
        positions[n] = (pos, (code,name,platform,group,item))
    return positions


def mapped_rule(positions, preferred, target):
    options = {n: (pos, record) for n,(pos,record) in positions.items() if record[-1] == target}
    if preferred in options:
        n = preferred
    elif options and len({record for _,record in options.values()}) == 1:
        n = max(options)
    else:
        return None, None, ('待维护','待维护','TikTok','',target)
    pos, record = options[n]
    if not all(record[:2]):
        return n, None, ('待维护','待维护',*record[2:])
    return n, pos, record


def rule_table(grid, meta, positions, extras, month):
    grid.title(month+'费用字段与科目映射', '费用映射规则', meta['headers']['6'])
    rules = []
    targets = {620:'FBT卖家运费', 629:'智能推荐费'}
    for r,(field,label,preferred,note) in enumerate(meta['rules']+extras,6):
        n, pos, record = mapped_rule(positions, preferred, targets.get(preferred,label))
        rules.append((field,label,n,record))
        grid.row(r,[field,label],2)
        for c,(val,ref) in enumerate(zip(record,'BCEFG'),4):
            grid.put(r,c,val,2,f"'映射依据'!{ref}{pos}" if pos else None)
        grid.row(r,[n,note if pos else '未取得唯一科目，待维护','是'],9)
    bottom = len(rules)+8
    grid.row(bottom,['Seller shipping fee','商家运费汇总','仅核对，子项已计费'],2)
    grid.row(bottom+1,['Smart Promotion Program','智能营销计划汇总','仅核对，两项明细已计费'],2)
    grid.row(bottom+2,['其他费用字段','已列明细' if extras else '本月均为0','保留原始字段，不新增未经确认科目'],2)
    return rules


def raw_pages(grids, book):
    aliases = {'费用说明':'fee explanation','fees explanation':'fee explanation','储备金':'reserve',
               '储备金详情':'reserve details','储备金明细':'reserve details'}
    sheets = {aliases.get(normalized(s.title),normalized(s.title)):s for s in book}
    for i,name in enumerate(RAW,9):
        s = sheets.get(normalized(name))
        if s is None:
            continue
        for r,values in enumerate(s.values,1):
            heading = r == 1 and i not in (11,15)
            grids[i].row(r,values,1,6 if heading else 2,30 if heading else 14)
    return sheets


def short_day(value):
    if text(value) in ('','/','-'):
        return ''
    d = read_date(value)
    return f'{d.month}月{d.day}日'


def reconcile(grid, sheets, month, ym, currency, history, notes, headers):
    grid.title(month+f'平台结算与付款核对（{currency}）','结算付款核对',headers)
    sides = {}
    unposted = set()
    for side,name,amounts,stamp in [(0,'Statements',('Settlement Amount','结算总金额'),'结算日期'),
                                     (1,'Payments',('付款金额',),'付款开始日期')]:
        sheet = sheets[normalized(name)]
        cols = columns(sheet)
        ident = required(cols,'付款 ID')
        money = required(cols,*amounts)
        when = find(cols,stamp)
        for r,row in enumerate(sheet.values,1):
            if r==1 or not any(text(x) for x in row):
                continue
            pid = text(row[ident-1])
            status = find(cols,'状态')
            if side and (not status or text(row[status-1]).casefold() not in ('paid','completed','已付款','已完成','成功')):
                unposted.add(pid)
            if not pid:
                pid = f'缺少付款ID {name} {r}'
            pair = sides.setdefault(pid, ([],[]))
            day = row[when-1] if when else ''
            expr = f"VALUE('{name}'!{L(money)}{r})" if text(row[money-1]) not in ('','-','/') else '0'
            pair[side].append((dec(row[money-1]), day, expr))
    totals = [ZERO,ZERO]
    unmatched = [[],[]]
    pending, located = [], []
    for r,(pid,pair) in enumerate(sides.items(),6):
        grid.put(r,2,pid)
        values = []
        dates = []
        for j,entries in enumerate(pair):
            val = sum((a for a,_,_ in entries),ZERO)
            totals[j] += val
            values.append(val)
            dates.append(entries[0][1] if entries else '')
            grid.put(r,3+j*2,dates[-1],7 if j else 2)
            formula = 'SUM('+','.join(e[2] for e in entries)+')' if entries else '0'
            grid.put(r,4+j*2,val,7,formula)
        gap = values[1]-values[0]
        grid.put(r,7,gap,7,f'ROUND(F{r}-D{r},2)')
        if all(pair):
            grid.put(r,8,'金额差异' if gap else '本月匹配')
            if gap:
                pending.append(['付款金额差',pid,gap,'付款与结算金额不符','保留实际差额','核对储备金、应付额及付款状态','待核实'])
            continue
        j = int(not pair[0])
        amt = values[j]
        unmatched[j].append((r,amt))
        grid.put(r,8,'有付款无本月结算' if j else '有结算无本月付款')
        proof = history.get((pid,'statements' if j else 'payments'))
        now = short_day(dates[j])
        if proof and proof[0] == amt and len(pair[j]) == 1 and pid not in unposted:
            stamp = proof[1].split(' · ')[-1]
            other = short_day(stamp)
            prior = bool(other) and read_date(stamp) < read_date(ym.replace('.','-')+'-01')
            period = '上月' if prior else '下月'
            desc = f'{now}付款，{other}已结算' if j else f'{now}结算，{other}已付款'
            explanation = f'对应{other}结算{amt:.2f}，{now}付款' if j else f'对应{other}付款{amt:.2f}，{now}结算'
            located.append(['付款跨期' if j else '结算跨期',pid,amt,desc,'对应'+period+('结算差异' if j else '付款差异'),
                            '与'+period+'已登记收款核对，防重记','已定位'])
        elif j:
            explanation = f'{now}付款{amt:.2f}，待下期结算核实'
            pending.append(['付款跨期',pid,amt,now+'付款，无本月结算单','不补收入、不调费用','取得下月结算或平台说明','待核实'])
        else:
            explanation = f'{now}结算{amt:.2f}，待核实付款'
            pending.append(['结算跨期',pid,amt,now+'结算，无本月付款','保留结算金额','取得相邻月份付款或平台说明','待核实'])
        grid.put(r,9,explanation)
    notes.extend(pending+located)
    end = len(sides)+6
    grid.put(end,2,'合计')
    for c,v in zip((4,6,7),[*totals,totals[1]-totals[0]]):
        grid.put(end,c,v,7,f'SUM({L(c)}6:{L(c)}{end-1})' if end>6 else '0')
    def unmatched_sum(side):
        cells = [f"'结算付款核对'!{'DF'[side]}{i}" for i,_ in unmatched[side]]
        return '+'.join(cells) or '0',sum((amt for _,amt in unmatched[side]),ZERO)
    info = [f'{e[2]:.2f}待核实' for e in pending]
    info += [f"{e[2]:.2f}"+e[4].replace('付款差异','已付款').replace('结算差异','已结算') for e in located]
    proven = all(any(x[1]==grid.cells[r,2][0] and x[4]=='对应上月付款差异' for x in located) for r,_ in unmatched[0])
    return end, totals, unmatched_sum(1), unmatched_sum(0), '；'.join(info) or '本月均已匹配', proven


def export(source, output, ym, currency, detail, sku_col, first, rows, skus, sums,
           accounts, history_path, gateway, orders_path, issues, dates, report):
    with ZipFile(LAYOUT) as template:
        meta = json.loads(template.read('layout.json'))
    headers = meta['headers']
    year, month_no = ym.split('.')
    month = str(int(month_no))+'月'
    unit = '（'+currency+'）'
    grids = [None]+[Grid(h,w) for h,w in [(46,11),(25,len(skus)+7),(18,len(skus)+4),
        (1,1),(300,18),(22,11),(32,9),(20,8),*[(1,1)]*7,(1,7)]]
    summary, by_sku, by_code, orders, expenses, rule_sheet, payments, review = grids[1:9]
    raw = load_workbook(source,data_only=True)
    sheets = raw_pages(grids,raw)
    original = sheets['order details']
    positions = chart_rows(grids[16],meta,accounts or FeeAccounts())
    notes = []
    pay_end, (settled,paid), paid_only, due_only, timing, proven = reconcile(
        payments,sheets,month,ym,currency,history_matches(history_path,ym,currency),notes,headers['7'])

    # Match headers by name. The source may be localized or have extra columns.
    source_headers = [c.value for c in original[1]]
    schema = headers['4'][:-4]
    names = {normalized(en):en for en in schema}
    names.update({normalized(cn):en for cn,en in zip(meta['cn'],schema) if cn})
    names.update({'总成交额':'Total Revenue','type':'Transaction type'})
    canonical = [names.get(normalized(h),text(h)) for h in source_headers]
    cols = {}
    for i,h in enumerate(canonical,1):
        if h:
            cols.setdefault(h,i)
    width = len(source_headers)
    orders.row(1,source_headers+headers['4'][-4:],1,6,30)
    sku_letter, qty_letter = L(width+1),L(width+2)
    end = max(rows)
    def cell(field,r):
        return original.cell(r,cols[field]).value if field in cols else None
    def col(field):
        return L(cols[field])
    def addr(field,r):
        return col(field)+str(r) if field in cols else '0'
    def field_sum(field):
        return f"SUM('订单整理'!{col(field)}2:{col(field)}{end})" if field in cols else '0'
    def sku_sum(letter,criterion):
        return (f"SUMIFS('订单整理'!${letter}$2:${letter}${end},"
                f"'订单整理'!${sku_letter}$2:${sku_letter}${end},{criterion})")
    rev, net, fee = 'Total Revenue','Total settlement amount','Total Fees'
    sale, refund = 'Subtotal after seller discounts','Refund subtotal after seller discounts'
    ship, promo = 'Seller shipping fee','Smart Promotion Program'
    separate = next((h for h in canonical if normalized(h) in
                     ('total shipping','total shipping amount','shipping','运费总额','总运费')),None)
    fields = [rule[0] for rule in meta['rules']]
    extra_labels = {'Transaction fee':'交易手续费','Affiliate partner commission':'联盟合作伙伴佣金',
                    'Affiliate Partner shop ads commission':'联盟合作伙伴店铺广告佣金',
                    'Co-funded creator bonus':'合资达人奖金','GMV Max coupon':'GMV Max优惠券',
                    'Actual return shipping fee':'退货运费','FBT fulfillment fee':'FBT卖家运费',
                    'TikTok Shop shipping fee':'卖家运费'}
    extras = []
    for h in schema[22:89]:
        if h not in fields and h not in (ship,promo) and h in cols and any(dec(cell(h,r)) for r in rows):
            fields.append(h)
            extras.append([h,extra_labels.get(h,h),None,'按底表AC匹配'])
    residual = '总费用未拆分差额'
    lines, offsets, oversized = [],[],[]
    totals = defaultdict(Decimal)
    models = {}
    for r in rows:
        m = lambda h: dec(cell(h,r))
        model = models[r] = detail.cell(r,sku_col).value
        quantity = detail.cell(r,first+1).value
        reason = detail.cell(r,first+2).value
        for i,(h,c) in enumerate(zip(canonical,original[r]),1):
            v = c.value
            if h in ('Statement date','Order created date','Order delivery date'):
                orders.put(r,i,read_date(v) if text(v) not in ('','-','/') else v,9)
            elif h=='Quantity':
                orders.put(r,i,dec(v) if text(v) else None,8)
            else:
                is_money = i>=cols[net] and h not in ('Related order ID','Adjustment reason','Additional Information',
                            'Handover method','Delivery option') and not normalized(h).endswith('id')
                if is_money and text(v) not in ('','-','/'):
                    try:
                        v = dec(v)
                    except ArithmeticError:
                        pass
                orders.put(r,i,v,7 if i>=cols[net] else 2)
        if not m(rev) and m(sale) and m(sale)==-m(refund):
            reason = '同记录销售与退款抵销，数量留空'
            offsets.append((text(cell('Order/Adjustment ID',r)),m(sale),-m('Refund administration fee'),-m(fee)))
        orders.put(r,width+1,model)
        qty_fx = f'IF({addr(rev,r)}>0,{addr("Quantity",r)},"")' if reason=='正常销售' or not m(rev) else None
        orders.put(r,width+2,quantity,8,qty_fx)
        orders.put(r,width+3,reason)
        expr = '+'.join(addr(h,r) for h in (rev,fee,'Adjustments',separate) if h in cols)
        balance = m(rev)+m(fee)+m('Adjustments')+m(separate)-m(net)
        orders.put(r,width+4,round(balance,2),2,f'ROUND({expr}-{addr(net,r)},2)')
        for h in (sale,refund,rev,net,fee,'Adjustments',ship,promo,separate,*fields):
            totals[h] += m(h)
        totals['qty'] += quantity or 0
        if m('Oversized package fee'):
            oversized.append((model,-m('Oversized package fee')))
        diff = m(fee)
        references = []
        for k,h in enumerate(fields):
            amount = m(h)
            if amount:
                references.append(addr(h,r))
                lines.append((r,k,-amount,None))
                diff -= amount
        if diff:
            if not extras or extras[-1][0]!=residual:
                extras.append([residual,residual,None,'保留未解释的总费用差额'])
            formula = "'订单整理'!"+addr(fee,r)+''.join("-'订单整理'!"+a for a in references)
            lines.append((r,len(fields),-diff,formula))

    rules = rule_table(rule_sheet,meta,positions,extras,month)
    expenses.title(month+'费用逐笔科目标注'+unit,'费用科目标注明细',headers['5'])
    classified, accounts_by_sku = defaultdict(Decimal),defaultdict(Decimal)
    active = set()
    for i,(r,k,amount,fallback) in enumerate(lines,6):
        field,label,n,rec = rules[k]
        code,name,platform,group,item = rec
        model = models[r]
        active.add(k)
        classified[k,model] += amount
        accounts_by_sku[code,name,model] += amount
        def link(c,h,style=2):
            if h in cols:
                expenses.put(i,c,orders.cells[r,cols[h]][0],style,f"'订单整理'!{addr(h,r)}")
        link(2,'Statement date',9)
        link(3,'Order/Adjustment ID')
        expenses.put(i,4,model,2,f"'订单整理'!{sku_letter}{r}")
        for c,v,letter in zip((5,7,8,9,10,11),(label,code,name,group,item,platform),'CDEGHF'):
            expenses.put(i,c,v,2,f"'费用映射规则'!{letter}{k+6}" if v else None)
        signed = fallback or f"'订单整理'!{addr(field,r)}"
        expenses.put(i,6,amount,7,'-('+signed+')' if fallback else '-'+signed)
        expenses.row(i,[field,r,n],12)
        link(15,'Payment ID')
        link(16,'Statement ID')
        expenses.put(i,17,-amount,7,signed)
        title = 'TikTok'+ym+'月结算账单-'
        expenses.put(i,18,title+model+' '+item,2,f'"{title}"&D{i}&" "&J{i}')
    for k in sorted(active):
        if rules[k][3][0]=='待维护':
            notes.append(['科目待维护',rules[k][0],sum(classified[k,s] for s in skus),
                          '底表缺少唯一有效科目','金额已保留','补充科目并重新生成','待核实'])
    last_fee = max(6,5+len(lines))
    def fee_range(c):
        return f"'费用科目标注明细'!${c}$6:${c}${last_fee}"
    def line_sum(keys):
        criteria = ','.join(fee_range(c)+','+v for c,v in keys)
        return f"SUMIFS({fee_range('F')},{criteria})"
    def row_sum(start,r):
        return f'SUM({L(start)}{r}:{L(start+len(skus)-1)}{r})'
    def total_row(grid,r,start,label,values):
        grid.row(r,[label]+[None]*(start-3),2,18)
        for c,v in enumerate(values+[sum(values)],start):
            grid.put(r,c,v,19,f'SUM({L(c)}6:{L(c)}{r-1})' if r>6 else '0')
    by_sku.title(month+'费用按产品SKU汇总'+unit,'费用按SKU汇总',headers['2']+skus+['合计'])
    for k,(_,label,n,rec) in enumerate(rules):
        r = k+6
        for c,(v,letter) in enumerate(zip((label,*rec[:2],*rec[3:]),'CDEGH'),2):
            by_sku.put(r,c,v,2,f"'费用映射规则'!{letter}{r}")
        for c,s in enumerate(skus,7):
            by_sku.put(r,c,classified[k,s],7,line_sum([('D',L(c)+'$5'),('E',f'$B{r}')]))
        by_sku.put(r,len(skus)+7,sum(classified[k,s] for s in skus),7,row_sum(7,r))
    sku_total = [sum(classified[k,s] for k in range(len(rules))) for s in skus]
    ft = 6+len(rules)
    total_row(by_sku,ft,7,'费用合计',sku_total)
    for i,label in enumerate(['订单明细费用（核对）','分类费用差异','费用率'],ft+2):
        by_sku.put(i,2,label)
    for c,s in enumerate(skus+[None],7):
        x = L(c)
        cost = -sums[s]['总费用'] if s else -totals[fee]
        income = sums[s]['总收入'] if s else totals[rev]
        expense = sku_total[c-7] if s else sum(sku_total)
        match = x+'$5'
        by_sku.put(ft+2,c,cost,7,'-'+sku_sum(col(fee),match) if s else row_sum(7,ft+2))
        by_sku.put(ft+3,c,round(expense-cost,2),16,f'ROUND({x}{ft}-{x}{ft+2},2)')
        base = sku_sum(col(rev),match) if s else field_sum(rev)
        by_sku.put(ft+4,c,expense/income if income else 'n.a.',17,f'IFERROR({x}{ft}/{base},"n.a.")')
    by_code.title(month+'费用按入账科目汇总'+unit,'费用按科目汇总',headers['3']+skus+['合计'])
    codes = sorted({rules[k][3][:2] for k in active})
    for r,(code,name) in enumerate(codes,6):
        by_code.row(r,[code,name],2)
        for c,s in enumerate(skus,4):
            criteria = [('G',f'$B{r}'),('D',L(c)+'$5')]
            if sum(n[0]==code for n in codes)>1:
                criteria.append(('H',f'$C{r}'))
            by_code.put(r,c,accounts_by_sku[code,name,s],7,line_sum(criteria))
        by_code.put(r,len(skus)+4,sum(accounts_by_sku[code,name,s] for s in skus),7,row_sum(4,r))
    total_row(by_code,6+len(codes),4,'合计',sku_total)

    for oid,amount,admin,cost in offsets:
        fee_text = f'数量留空；退款管理费{admin:g}照常归集' if admin else ('数量留空，无费用' if not cost else '数量留空，费用照常归集')
        notes.append(['退款零收入',oid,amount,f'销售{amount:g}、退款{amount:g}，净收入0',fee_text,
                      '核对原订单及售后状态' if orders_path else '未提供订单状态，不额外判定已退货','按原口径处理'])
    shipping_info = '本月无超大件费'
    if oversized:
        models_text = '、'.join(s for s in skus if any(m==s for m,a in oversized))
        count = len(oversized)
        amount = sum(a for m,a in oversized)
        per = f'×{oversized[0][1]:.2f}' if len({a for m,a in oversized})==1 else ''
        shipping_info = f'{models_text} {count}笔{per}＝{amount:.2f}，已含商家运费{-totals[ship]:.2f}'
        notes.append(['超大件费用',f'本月{count}笔{models_text}',amount,'已有Oversized package fee独立字段',
                      '按商家运费子项计费，不重复加父项','沿用父项正向物流科目','已拆分'])
    smart, campaign = -totals['Smart Promotion fee'],-totals['Smart Promotion campaign period fee']
    promo_info = (f'{-totals[promo]:.2f}＝{smart:.2f}＋{campaign:.2f}，仅计明细'
                  if -totals[promo]==smart+campaign else '汇总与两项明细不等，请核对其他子项')
    code,name,_,_,item = rules[6][3]
    if smart and code!='待维护':
        n = rules[6][2]
        tail = n
        while tail+1 in positions and positions[tail+1][1]==rules[6][3]:
            tail += 1
        notes.append(['科目优先级',f'映射依据{n}'+(f'–{tail}' if tail!=n else ''),smart,
                      '摘要为智能营销费，AC为'+item,'以AC'+item+'归集','科目'+code+name,'已处理'])
    resolved = {row[6] for row in list(issues.parent['已核实项目'].values)[3:] if len(row)>6}
    for line,(_,oid,sid,pid,sku,amount,kind,proof,msg) in enumerate(list(issues.values)[1:],2):
        if f'异常说明!A{line}' in resolved:
            continue
        if kind in ('付款核对','订单资料','费用待归类'):
            continue
        if kind=='交易类型待核':
            msg = msg.split('。')[0]+'。金额已保留，请核对订单整理中的源行。'
        notes.append([kind,oid or pid or sid or sku,amount,msg,'保留原始记录',proof,'待核实'])
    review.title(month+'异常与跨期说明','异常待核',[text(v).replace('（USD）',unit) for v in headers['8']])
    pending = []
    for r,row in enumerate(notes,6):
        review.row(r,row,2,20,42)
        review.put(r,4,row[2],22)
        if row[-1]=='待核实':
            pending.append([row[0],row[1],row[3],str(row[2]) if row[2] is not None else None,currency,row[5],f'异常待核!B{r}'])

    summary.title(f'TikTok {year}年{month}结算汇总'+unit,'汇总',headers['1'])
    summary.put(5,7)
    for i,model in enumerate(skus):
        r = i+6
        summary.put(r,2,model)
        for c,letter,h in [(3,qty_letter,'核算数量'),(4,col(rev),'总收入'),(6,col(net),'结算总金额')]:
            summary.put(r,c,sums[model][h],8 if c==3 else 7,sku_sum(letter,f'$B{r}'))
        summary.put(r,5,sku_total[i],7,f"'费用按SKU汇总'!{L(i+7)}{ft}")
    st = len(skus)+6
    summary.put(st,2,'合计',18)
    expense = sum(sku_total)
    for c,v in enumerate([totals['qty'],totals[rev],expense,totals[net]],3):
        summary.put(st,c,v,21 if c==3 else 19,f'SUM({L(c)}6:{L(c)}{st-1})')
    period = read_date(dates[0]).strftime('%Y/%m/%d')+'–'+read_date(dates[-1]).strftime('%m/%d')
    scope = '已按付款ID核对实收流水，差异见异常待核' if gateway else '未提供网关流水，本次仅核对平台结算及付款'
    descriptions = ['，'.join(filter(None,[period,text(report.get('timezone')),currency])),
                    f'{totals["qty"]}台销售，{len(offsets)}条销售与退款抵销记录数量留空',
                    'D/E为科目，AA为平台，AB/AC为分类；AC优先于Y',shipping_info,promo_info,timing,scope]
    for r,(label,note) in enumerate(zip(meta['notes'],descriptions),6):
        summary.put(r,8,label)
        summary.row(r,[note,None,None],9,20,32 if len(note)<40 else 54)
    top = max(14,st+3)
    summary.row(top-1,['项目','金额'+unit],2,6,30)
    labels = meta['labels']
    if not proven:
        labels[11]='本月结算无本月付款'
    calc = totals[rev]-expense+totals['Adjustments']+totals[separate]
    bridge = settled+paid_only[1]-due_only[1]
    report_ref = None
    for row in sheets['reports']:
        filled = [c for c in row if text(c.value)]
        if len(filled)>1 and normalized(filled[0].value)=='total settlement amount':
            report_ref = filled[-1].coordinate
            break
    c = lambda i: 'C'+str(top+i-14)
    calculation = f'{c(16)}-{c(17)}+{c(18)}'
    if separate:
        labels[5] += '及另列运费'
        calculation += '+'+field_sum(separate)
    checks = [
        (field_sum(sale),totals[sale]),('-'+field_sum(refund),-totals[refund]),(f'D{st}',totals[rev]),
        (f"SUM('费用科目标注明细'!F6:F{last_fee})",expense),(field_sum('Adjustments'),totals['Adjustments']),
        (calculation,calc),(f'F{st}',totals[net]),(f"'结算付款核对'!D{pay_end}",settled),
        (f"'结算付款核对'!F{pay_end}",paid),(f'{c(22)}-{c(21)}',paid-settled),paid_only,due_only,
        (f'{c(21)}+{c(24)}-{c(25)}',bridge),(f'ROUND({c(22)}-{c(26)},2)',paid-bridge),
        (f'ROUND({c(17)}+{field_sum(fee)},2)',expense+totals[fee]),
        (f'ROUND({c(20)}-{c(21)},2)',totals[net]-settled),(f'ROUND({c(19)}-{c(20)},2)',calc-totals[net]),
        (f"ROUND({c(20)}-VALUE('Reports'!{report_ref}),2)",totals[net]-dec(report['total settlement amount']))
        if report_ref else (None,'报告金额待核')]
    for i,(label,(fx,v)) in enumerate(zip(labels,checks)):
        summary.put(top+i,2,label)
        summary.put(top+i,3,round(v,2) if fx else v,7 if i<13 else 16,fx)
    with ZipFile(LAYOUT) as template, ZipFile(output,'w',ZIP_DEFLATED) as result:
        for part in template.namelist():
            if part=='layout.json':
                continue
            data = template.read(part)
            match = re.fullmatch(r'xl/worksheets/sheet(\d+)\.xml',part)
            if match:
                data = grids[int(match[1])].xml(data)
            result.writestr(part,data)
    raw.close()
    return pending, len(notes)-len(pending)
