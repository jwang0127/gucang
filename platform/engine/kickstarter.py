"""Kickstarter month-end schedules. All source files stay in the local worker."""
import csv
import re
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

ZERO = Decimal(0)
CENT = Decimal('0.01')
MONEY = ['Pledge Amount', 'Amount Paid', 'Amount Due', 'Pledge Manager Total',
         'Reward Upgrade Amount', 'Bonus Support', 'Shipping Amount', 'Tax',
         'Pledge Total Refunded', 'Pledge Manager Total Refunded']
ORDER = ['Backer Number', 'Backer UID', 'Reward Title', 'Late Pledge', 'Pledge Over Time',
         'Pledge Manager Backer Only', 'Pledged Status', 'Fulfillment Status',
         'Pledge Management At (UTC)']
ALIASES = {'Remote Controller': '1 Remote', 'Single Microphone': '1 Mic', 'Dual Microphones': '2 Mics'}
LEDGER = ['Unique Number', 'Backer Number', 'Backer UID', 'SKU', '应发QTY', 'Allocated Revenue',
          'Pledge分摊', 'PM分摊', 'Reward+Add-on来源', '记录来源', '历史确认月份',
          '历史底稿发货时间', '截至期末匹配数量', '待发数量', '本期匹配件数', '本期按实发测算商品额(HKD)']
def amount(value):
    if value is None or value == '':
        return ZERO
    try:
        d = Decimal(str(value).replace('HK$', '').replace(',', '').strip())
        if d.is_finite():
            return d
    except InvalidOperation:
        pass
    raise ValueError(f'无法读取数值：{value}')

def cents(value):
    return value.quantize(CENT, rounding=ROUND_HALF_UP)

def identifier(value):
    return str(value or '').strip().removesuffix('.0')

def period(value):
    if isinstance(value, (datetime, date)):
        return value.strftime('%Y-%m')
    if isinstance(value, (int, float)) and 20000 < value < 90000:
        return period(from_excel(value))
    match = re.match(r'^(20\d\d)[./-](\d{1,2})(?:\D|$)', str(value or ''))
    return f'{match[1]}-{int(match[2]):02}' if match else ''

def table(path, required, prefer=()):
    """Find a sheet by its schema. Manual books include subtotal rows above headers."""
    def find_header(rows):
        for i, row in enumerate(rows):
            if i >= 6:
                break
            labels = [str(v or '').strip() for v in row]
            if all(any(k in labels for k in group.split('|')) for group in required):
                return [dict(zip(labels, r)) for r in rows if any(v not in ('', None) for v in r)]
    if path.suffix.lower() == '.csv':
        with path.open(encoding='utf-8-sig', newline='') as stream:
            result = find_header(iter(csv.reader(stream)))
            if result is not None:
                return result
    else:
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = sorted(book, key=lambda s: next((i for i, pat in enumerate(prefer)
                                                      if re.search(pat, s.title)), len(prefer)))
            for sheet in sheets:
                result = find_header(iter(sheet.values))
                if result is not None:
                    return result
        finally:
            book.close()
    raise ValueError(f'{path.name} 中找不到包含以下字段的表：{", ".join(required)}')

def backers(path):
    rows = table(path, [*ORDER, *MONEY], [r'Backer快照|最新backer|MorningBlues'])
    result = {}
    for row in rows:
        key = identifier(row['Backer Number'])
        if not key.isdigit():
            continue
        if key in result:
            raise ValueError(f'Backer Number 重复：{key}')
        result[key] = row
    if not result:
        raise ValueError('Backer Report 中没有支持者记录')
    return result

def mapping(path):
    rows = table(path, ['Mapping Key','SKU','Qty','Reference Unit Price|Reference Unit Price(HKD)'])
    rules = defaultdict(list)
    for row in rows:
        key, sku = row['Mapping Key'], row['SKU']
        if not key or not sku:
            continue
        stage = str(row.get('Stage') or row.get('Applicable Stage') or '').lower()
        stages = ['pledge','pm'] if '/' in stage or not stage else ['pm' if 'pm' in stage or 'manager' in stage else 'pledge']
        for stage in stages:
            qty = amount(row['Qty'])
            price = amount(row.get('Reference Unit Price', row.get('Reference Unit Price(HKD)')))
            if qty <= 0 or price <= 0:
                raise ValueError(f'{key} 的映射数量和参考单价须大于零')
            rules[stage, key].append((sku, qty, price))
    return rules

def components(row, stage):
    if stage == 'pledge' and row.get('Reward Title'):
        yield row['Reward Title'], Decimal(1)
    prefix = '[Addon:' if stage == 'pledge' else '[Pledge Manager Addon:'
    for h, v in row.items():
        if h and h.startswith(prefix) and amount(v):
            name = h.partition(']')[2].strip()
            yield 'Add-on: ' + ALIASES.get(name, name), amount(v)

def pools(row):
    pledge, paid, due, pm, upgrade, bonus, shipping, tax = [amount(row[k]) for k in MONEY[:8]]
    return pledge + upgrade - bonus, pm - upgrade - shipping - tax

def new_line(key, row, sku, source):
    return [f'{key}-{sku}',key,identifier(row['Backer UID']),sku,ZERO,ZERO,ZERO,ZERO,'',source,'','']

def allocate(key, row, rules, issues):
    lines = {}
    for i, (stage, pool) in enumerate(zip(('pledge','pm'),pools(row))):
        parts = []
        missing = []
        for name, count in components(row, stage):
            items = rules.get((stage,name))
            if not items or count <= 0:
                missing.append(name)
                continue
            parts.extend((name, sku, qty*count, price) for sku,qty,price in items)
        if missing or (pool and not parts):
            issues.append([key,'金额池待核',stage + ' / ' + ', '.join(missing or ['无对应商品']),pool])
            continue
        weight = sum(qty*price for _,_,qty,price in parts)
        remaining = pool
        for j,(name,sku,qty,price) in enumerate(parts):
            value = remaining if j == len(parts)-1 else cents(pool*qty*price/weight)
            remaining -= value
            line = lines.setdefault(sku,new_line(key,row,sku,'本期重算'))
            line[4] += qty
            line[5] += value
            line[6+i] += value
            label = stage.upper()+': '+name
            if label not in line[8].split(' | '):
                line[8] = ' | '.join(filter(None,[line[8],label]))
    return list(lines.values())

def historical(path):
    rows = table(path,['Unique Number','SKU','QTY|应发QTY','Allocated Revenue|Allocated Revenue(HKD)'],
                 [r'收入确认底稿$|收入确认定稿$'])
    def pick(row,*names):
        return next((row[k] for k in names if k in row),None)
    lines = []
    for r in rows:
        key = identifier(r['Backer Number'])
        if not key.isdigit() or not r['SKU']:
            continue
        lines.append([r['Unique Number'],key,identifier(r['Backer UID']),r['SKU'],
                      amount(pick(r,'应发QTY','QTY')),amount(pick(r,'Allocated Revenue','Allocated Revenue(HKD)')),
                      amount(pick(r,'Pledge分摊','其中Pledge分摊收入(HKD)')),
                      amount(pick(r,'PM分摊','其中PM分摊收入(HKD)')),
                      pick(r,'Reward+Add-on来源','Reward + Add-on Source'),'沿用上期',
                      period(pick(r,'确认收入时间','历史确认月份')),pick(r,'Fulfilled Time','历史底稿发货时间')])
    if not lines:
        raise ValueError('选定的定稿中没有可识别的商品明细')
    return lines

def roll_forward(report, prior, rules, issues, changes):
    before = backers(prior)
    lines = historical(prior)
    for key in before.keys()-report.keys():
        changes.append([key,'本期快照缺少上期订单',None,None,None])
    for key,row in report.items():
        old = before.get(key)
        if old is None:
            changes.append([key,'新增订单',None,None,None])
            lines.extend(allocate(key,row,rules,issues))
            continue
        if identifier(old['Backer UID']) != identifier(row['Backer UID']):
            raise ValueError(f'两期 Backer UID 不一致：{key}')
        for field in MONEY:
            a,b = amount(old[field]),amount(row[field])
            if a != b:
                changes.append([key,field,a,b,b-a])
        if list(components(row,'pledge')) != list(components(old,'pledge')):
            issues.append([key,'原认缴商品变动','沿用上期，复核历史收入',None])
        a,b = dict(components(old,'pm')),dict(components(row,'pm'))
        extra = ZERO
        for name in sorted(a.keys()|b.keys()):
            delta = b.get(name,ZERO)-a.get(name,ZERO)
            if not delta:
                continue
            changes.append([key,name,a.get(name,ZERO),b.get(name,ZERO),delta])
            if delta < 0 or ('pm',name) not in rules:
                issues.append([key,'PM数量减少或缺映射',name,delta])
                continue
            for sku,qty,price in rules['pm',name]:
                line = new_line(key,row,sku,'新增PM')
                line[4] = qty*delta
                line[5] = line[7] = cents(line[4]*price)
                line[8] = 'PM: '+name
                extra += line[5]
                lines.append(line)
        for i,label in enumerate(('Pledge','PM')):
            diff = pools(row)[i]-pools(old)[i]-(extra if i else ZERO)
            if diff:
                issues.append([key,label+'金额池变动待核','与已追加商品的差额',diff])
    return lines

def shipping(path, month, lines, issues):
    rows = table(path,['实发数量|数量','UniqueNumber|Unique Number|订单参考号','商品编码|匹配SKU'],
                 [r'累计发货明细$|^发货明细$'])
    batches = defaultdict(list)
    events = []
    for i,r in enumerate(rows,1):
        if r.get('销售平台') and str(r['销售平台']).strip().lower() != 'kickstarter':
            continue
        raw = identifier(r.get('UniqueNumber') or r.get('Unique Number'))
        ref = identifier(r.get('Backer Number') or r.get('订单参考号'))
        sku = re.sub(r'\s*[（(](NA|EU)[)）]$', '', str(r.get('匹配SKU') or r.get('商品编码') or '').strip(), flags=re.I)
        match = re.fullmatch(r'(?:KS[# -]?)?(\d+)(?:-\d+)*',ref,re.I)
        key = raw if re.fullmatch(r'\d+-.+',raw) else (match[1]+'-'+sku if match and sku else '')
        key = re.sub(r'\s*[（(](NA|EU)[)）]$', '',key,flags=re.I)
        qty = amount(r.get('实发数量',r.get('数量')))
        if not qty:
            continue
        when = r.get('出库时间')
        m = period(when) or period(r.get('所属期间'))
        event = [key,r.get('订单号'),ref,when,m,qty,ZERO,ZERO,None]
        events.append(event)
        if not key or qty < 0:
            event[-1] = '订单或数量待核'
        elif m and m > month:
            event[-1] = '期后发货'
        else:
            batches[key].append(event)
        if not m:
            issues.append([key,'发货日期缺失','计入提供的累计数量，无法归属本月',qty])
    groups = defaultdict(list)
    for line in lines:
        groups[re.sub(r'\s*[（(](NA|EU)[)）]$', '', line[0], flags=re.I)].append(line)
    for key,items in batches.items():
        positions = groups[key]
        for event in sorted(items,key=lambda e:(e[4] or '',str(e[3] or ''))):
            left = event[5]
            for line in positions:
                n = min(left,max(ZERO,line[4]-line[12]))
                if n <= 0:
                    continue
                # Round cumulative recognition before taking a batch difference.
                earned = cents(line[5]*(line[12]+n)/line[4])-cents(line[5]*line[12]/line[4])
                line[12] += n
                line[13] -= n
                if event[4] == month:
                    line[14] += n
                    line[15] += earned
                event[6] += n
                event[7] += earned
                left -= n
                if not left:
                    break
            event[-1] = '已匹配' if not left else ('超发' if positions else '无应发SKU')
            if left:
                issues.append([key,event[-1],event[1],left])
    for e in events:
        if e[-1]=='订单或数量待核':
            issues.append([e[0],e[-1],e[1],e[5]])
    return events

def payouts(path,month,issues):
    book = load_workbook(path,read_only=True,data_only=True)
    try:
        sheet = book['打款汇总'] if '打款汇总' in book.sheetnames else book.active
        rows = list(sheet.values)
    finally:
        book.close()
    if not rows or len(rows[0]) < 3 or rows[0][1] != 'English':
        raise ValueError('打款资料须含手工表格式的「打款汇总」')
    dates = next((r for r in rows if len(r)>1 and r[1]=='到账情况'),None)
    if not dates:
        raise ValueError('打款汇总缺少到账情况行')
    records = []
    for col,name in enumerate(rows[0][2:],2):
        if str(name or '').strip() not in ('Campaign','Pledge Over Time','Late Pledge','Pledge Manager'):
            continue
        m = period(dates[col])
        if not m:
            issues.append(['','打款日期缺失',f'{name} / 第{col+1}列',None])
        for r in rows[1:]:
            if r[0] and r[1] and r[col] is not None:
                records.append([col+1,str(name).strip(),dates[col],m,r[1],amount(r[col]),'本期' if m==month else ''])
    return records

def refunds(path, events, issues):
    rows = table(path,['Backer Number','登记退款HKD|登记打款金额（HKD）','Refund Reference|refund references'],
                 [r'退款明细_待核'])
    result = []
    references = defaultdict(int)
    for r in rows:
        references[r.get('Refund Reference') or r.get('refund references')] += 1
    for r in rows:
        key = identifier(r.get('Backer Number'))
        ref = r.get('Refund Reference') or r.get('refund references')
        if not ref:
            continue
        if references[ref] > 1:
            issues.append([key,'多个登记共用退款参考号',ref,None])
        day = r.get('Refund time') or r.get('refund time')
        raw = r.get('登记退款HKD',r.get('登记打款金额（HKD）'))
        sku = r.get('Refund SKU')
        value = amount(raw) if raw not in (None,'') else None
        related = [e for e in events if e[0].split('-')[0]==key]
        has_ship = any(e[3] and str(e[3])[:10] <= str(day)[:10] for e in related if isinstance(day,(datetime,date)) and isinstance(e[3],(datetime,date)))
        status = '退款日或之前有出库，复核冲减' if has_ship else '核对退款时点及SKU'
        issues.append([key,'网关退款待核',status,value])
        result.append([key,day,ref,r.get('原币',r.get('货币')),r.get('原币退款金额',r.get('refund amount')),value,sku,status])
    return result

def write_sheet(book, title, header, rows):
    sheet = book.create_sheet(title)
    sheet.append(header)
    for cell in sheet[1]:
        cell.fill = PatternFill('solid',fgColor='214D49')
        cell.font = Font(color='FFFFFF',bold=True)
    for row in rows:
        sheet.append(row)
    # Imported text remains literal even when an external reference starts with "=".
    for cells in sheet.iter_rows():
        for cell in cells:
            if cell.data_type=='f':
                cell.data_type='s'
    sheet.freeze_panes='B2'
    sheet.auto_filter.ref=sheet.dimensions
    for i,label in enumerate(header,1):
        sheet.column_dimensions[get_column_letter(i)].width = min(48,max(16,len(label)*1.6+3))
    return sheet

def generate(paths, month, out, progress=None):
    if not re.fullmatch(r'20\d{2}-(0[1-9]|1[0-2])',month):
        raise ValueError('请选择有效的结账月份')
    report = backers(paths['report'])
    rules = mapping(paths['mapping'])
    issues,changes = [],[]
    if 'prior' in paths:
        lines = roll_forward(report,paths['prior'],rules,issues,changes)
    else:
        lines = [line for key,row in report.items() for line in allocate(key,row,rules,issues)]
    comparisons = []
    approved_month = []
    if 'check' in paths:
        approved = historical(paths['check'])
        approved_month = [r for r in approved if (r[10] or period(r[11]))==month]
        def measures(records):
            result = defaultdict(lambda: [ZERO]*4)
            for line in records:
                for i,value in enumerate(line[4:8]):
                    result[line[0]][i] += value
            return result
        calc,manual = measures(lines),measures(approved)
        for key in sorted(calc.keys()|manual.keys()):
            a,b = calc.get(key,[ZERO]*4),manual.get(key,[ZERO]*4)
            if a != b or (key in calc) != (key in manual):
                comparisons.append([key,*a,*b,b[1]-a[1]])
                issues.append([key,'与本期人工定稿有差异','见人工定稿对照',b[1]-a[1]])
    for row in lines:
        if row[5] != row[6]+row[7]:
            issues.append([row[0],'商品分摊勾稽差额','底稿收入减 Pledge 和 PM 分摊',row[5]-row[6]-row[7]])
        row.extend([ZERO,row[4],ZERO,ZERO] if 'ship' in paths else [None]*4)
    events = shipping(paths['ship'],month,lines,issues) if 'ship' in paths else []
    payments = payouts(paths['payout'],month,issues) if 'payout' in paths else []
    returned = refunds(paths['refund'],events,issues) if 'refund' in paths else []
    for role,label in [('ship','累计发货明细'),('refund','退款登记'),('payout','打款汇总')]:
        if role not in paths:
            issues.append(['','未提供资料',label,None])

    order_rows = []
    for key,r in report.items():
        values = [amount(r[k]) for k in MONEY]
        order_rows.append([key,r['Reward Title'],*values,*pools(r)])
        if values[0] != values[1]+values[2]:
            issues.append([key,'原始认缴勾稽差额','认缴－已付－待付',values[0]-values[1]-values[2]])
        if any(values[-2:]):
            issues.append([key,'Backer Report退款','核对网关记录和原确认期间',sum(values[-2:])])
    if progress:
        progress()
    book = Workbook()
    book.remove(book.active)
    totals = [sum(r[i] for r in order_rows) for i in range(2,14)]
    sku = defaultdict(lambda:[ZERO]*7)
    for r in lines:
        dest = sku[r[3]]
        for i,j in enumerate([4,5,6,7,12,14,15]):
            dest[i] += r[j] or ZERO
    dated_shipping = any(e[4] for e in events)
    net = [r[5] for r in payments if r[4]=='Total payment' and r[6]=='本期']
    summary = [
        ['结账月份',month,'用户选择；报表导出日可能晚于月末'],
        ['底稿口径','沿用上期＋新增PM' if 'prior' in paths else '按当期重算','商品分摊和收款分别核对'],
        ['支持者记录',len(report),paths['report'].name],
        *[[name,v,'本期 Backer Report 累计值'] for name,v in zip(MONEY,totals)],
        ['商品应发件数',sum(r[4] for r in lines),'底稿商品行'],
        ['底稿商品金额(HKD)',sum(r[5] for r in lines),'收入确认底稿逐行汇总'],
        ['底稿商品额减当期商品池(HKD)',sum(r[5] for r in lines)-sum(totals[-2:]),'跨期沿用、手工差异及无对应商品的金额均需复核'],
        ['本期实发件数',sum(e[5] for e in events if e[4]==month) if dated_shipping else None,'按仓库批次的出库月份'],
        ['本期匹配件数',sum(r[14] for r in lines) if dated_shipping else None,'按订单和SKU匹配；超发单列'],
        ['本期按实发测算商品额(HKD)',sum(r[15] for r in lines) if dated_shipping else None,'逐批分摊到分，供确认收入复核'],
        ['本期平台净打款(HKD)',sum(net) if net else None,'按打款汇总的到账日期归月'],
        ['异常及资料提示',len(issues),'见异常待核']]
    if 'check' in paths:
        summary.extend([['人工底稿本期归属件数',sum(r[4] for r in approved_month) if approved_month else None,'按确认收入时间；缺少该值时按原表发货月份'],
                        ['人工底稿本期归属商品额(HKD)',sum(r[5] for r in approved_month) if approved_month else None,'取人工归属商品行的整行金额，可与逐批实发测算对照']])
    write_sheet(book,'应收汇总表',['项目','金额或数量','来源与口径'],summary)
    write_sheet(book,'SKU汇总',['SKU','应发件数','商品分摊HKD','Pledge HKD','PM HKD','累计匹配件数','本期匹配件数','本期实发测算HKD'],
                [[k,*v[:4],*(v[4:] if 'ship' in paths else [None]*3)] for k,v in sorted(sku.items())])
    write_sheet(book,'收入确认底稿',LEDGER,lines)
    if 'check' in paths:
        write_sheet(book,'人工定稿对照',['订单-SKU','程序件数','程序商品额','程序Pledge','程序PM','人工件数','人工商品额','人工Pledge','人工PM','人工－程序HKD'],comparisons)
    write_sheet(book,'订单金额',['Backer Number','Reward Title',*MONEY,'Pledge商品池','PM商品池'],order_rows)
    write_sheet(book,'逐批发货核对',['订单-SKU','仓库订单号','订单参考号','出库时间','所属月份','仓库实发','匹配件数','匹配商品额HKD','结果'],events)
    write_sheet(book,'往期差异',['Backer','字段或事项','上期','本期','变动'],changes)
    write_sheet(book,'退款核对',['Backer','退款时间','参考号','原币','原币金额','登记HKD','退款SKU','处理状态'],returned)
    write_sheet(book,'打款核对',['原表列号','打款类别','到账日期','所属月份','项目','金额HKD','期间'],payments)
    write_sheet(book,'异常待核',['Backer或订单-SKU','事项','来源或说明','涉及金额或数量'],issues)
    fields = ORDER+MONEY+[k for k in next(iter(report.values())) if k and k.startswith(('[Addon:','[Pledge Manager Addon:'))]
    write_sheet(book,'Backer快照',fields,([r.get(k) for k in fields] for r in report.values()))
    dest = out/f'Kickstarter_{month}_月结.xlsx'
    book.save(dest)
    return dict(month=month,file=str(dest),summary=f'{month} · {len(report)} 条订单 · {len(lines)} 条商品明细',
                total=f'{sum(r[5] for r in lines):,.2f}',review=len(issues))


