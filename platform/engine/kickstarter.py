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

def mapping(rows):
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

def allocate(key, row, rules, issues, stages=('pledge','pm')):
    lines = {}
    for i, (stage, pool) in enumerate(zip(('pledge','pm'),pools(row))):
        if stage not in stages:
            continue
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

ITEM_COLS = ['Unique Number','Backer Number','Backer UID','SKU','应发QTY','Allocated Revenue',
             'Pledge分摊','PM分摊','Reward+Add-on来源','记录来源','采购所属月份','Fulfilled Time','确认收入时间']
SHIP_COLS = ['UniqueNumber','订单号','订单参考号','出库时间','所属期间','原始SKU/规格','匹配SKU','实发数量']
REF_COLS = ['Backer Number','Refund time','Refund Reference','原币','原币退款金额','登记退款HKD',
            'Refund SKU','退款性质','退款SKU数量','实际退货数量','处理状态','本期商品冲减建议HKD','判定依据']
PAY_COLS = ['批次标识','结算类型','Sent Date','Collection Period','项目','金额HKD','银行到账日期','银行实收HKD']
STATUS = {'dropped','canceled','cancelled','errored','authentication required','disputed','failed'}
def first(r,*keys):
    return next((r[k] for k in keys if r.get(k) not in (None,'')),None)

def try_table(path, schema, prefer=()):
    if path:
        try:
            return table(path,schema,prefer)
        except ValueError as e:
            if '中找不到包含' not in str(e):
                raise
    return []

def sheet_of_dicts(book,name,rows,default):
    headers = list(dict.fromkeys(k for r in rows for k in r if k)) or default
    return write_sheet(book,name,headers,([r.get(k) for k in headers] for r in rows))

def historic(path):
    rows = table(path,['Unique Number','SKU','QTY|应发QTY','Allocated Revenue|Allocated Revenue(HKD)'],
                 [r'叠加本月发货',r'收入确认定稿$|收入确认底稿$',r'上月定稿输入'])
    result = []
    for r in rows:
        if not identifier(r.get('Backer Number')).isdigit() or not r.get('SKU'):
            continue
        r['Backer Number'] = identifier(r['Backer Number'])
        blank=[]
        for field,alias in [('应发QTY','QTY'),('Allocated Revenue','Allocated Revenue(HKD)'),
                            ('Pledge分摊','其中Pledge分摊收入(HKD)'),('PM分摊','其中PM分摊收入(HKD)')]:
            value=first(r,field,alias)
            if value is None:
                blank.append(field)
            r[field] = amount(value)
        r['_空白原值']=blank
        r['确认收入时间'] = period(first(r,'确认收入时间','历史确认月份'))
        r['Fulfilled Time'] = first(r,'Fulfilled Time','历史底稿发货时间')
        for legacy in ('应发-已发CHECK','应发-已发Check'):
            if legacy in r:
                r['上期应发减已发（原值）']=r.pop(legacy)
        if r.get('记录来源')=='新增PM' and not r.get('新增订单月份'):
            r['新增订单月份']=r.get('采购所属月份')
            r['加购完成时间']=r.get('采购日期')
        r['记录来源'] = '上期定稿'
        result.append(r)
    if not result:
        raise ValueError('上期定稿没有可识别的 SKU 明细')
    return result

def purchase_month(r,stage):
    return period(r.get('Pledge Management At (UTC)' if stage=='pm' else 'Pledged At (UTC)'))

def new_items(key,row,rules,issues):
    result = []
    for stage in ('pledge','pm'):
        when = purchase_month(row,stage)
        for line in allocate(key,row,rules,issues,[stage]):
            result.append(dict(zip(ITEM_COLS,[*line[:10],when or '待核',None,None])))
    return result

def update_items(report,before,items,rules,month,issues,changes):
    additions_for_month=[]
    for key in before.keys()-report.keys():
        issues.append([key,'最新报告缺少历史订单','保留历史商品，核对扣款或取消状态',None])
        changes.append([key,'报告缺少历史订单',1,0,None])
    for key,r in report.items():
        old = before.get(key)
        if not old:
            if before:
                issues.append([key,'支持者编号待核','众筹已结束，上期快照未找到此编号。核对历史支持者后再归集商品。',None])
            else:
                items.extend(new_items(key,r,rules,issues))
            continue
        if identifier(old['Backer UID'])!=identifier(r['Backer UID']):
            raise ValueError(f'两期 Backer UID 不一致：{key}')
        for field in MONEY:
            a,b=amount(old[field]),amount(r[field])
            if a!=b:
                changes.append([key,field,a,b,b-a])
        if old['Pledged Status']!=r['Pledged Status']:
            changes.append([key,'Pledged Status',old['Pledged Status'],r['Pledged Status'],None])
        if dict(components(old,'pledge'))!=dict(components(r,'pledge')) or pools(old)[0]!=pools(r)[0]:
            issues.append([key,'原商品或升级金额变化','沿用已核金额，核实变动影响',pools(r)[0]-pools(old)[0]])
        old_pm,new_pm=dict(components(old,'pm')),dict(components(r,'pm'))
        additions=[]
        review=False
        for name in sorted(old_pm.keys()|new_pm.keys()):
            delta=new_pm.get(name,ZERO)-old_pm.get(name,ZERO)
            if not delta:
                continue
            changes.append([key,name,old_pm.get(name,ZERO),new_pm.get(name,ZERO),delta])
            if delta<0 or ('pm',name) not in rules:
                issues.append([key,'PM数量减少或缺映射',name,delta])
                review=True
                continue
            for sku,qty,price in rules['pm',name]:
                value=cents(delta*qty*price)
                label=next((h.partition(']')[2].strip() for h in r if h.startswith('[Pledge Manager Addon:') and
                            'Add-on: '+ALIASES.get(h.partition(']')[2].strip(),h.partition(']')[2].strip())==name),name)
                additions.append(dict(zip(ITEM_COLS,[f'{key}-{sku}',key,r['Backer UID'],sku,delta*qty,
                    value,ZERO,value,'PM Add-on: '+label,'新增PM',purchase_month(r,'pm') or '待核',None,None])))
                additions[-1].update({'Pledge Over Time':r.get('Pledge Over Time'),'PM Backer Only':r.get('Pledge Manager Backer Only'),
                    'Pledged Status':r.get('Pledged Status'),'Pledge维度(HKD)':ZERO,'PM维度(HKD)':pools(r)[1],
                    'Allocated Unit Price':price,'KS Fulfillment Status':r.get('Fulfillment Status') or '未提供',
                    '旧版QTY':ZERO,'旧版收入':ZERO,'QTY变动':delta*qty,'收入变动HKD':value,
                    '订单退款HKD(仅提示不参与求和)':sum(amount(r.get(k)) for k in MONEY[-2:]),
                    '退款SKU状态':'退款单独核对','历史记录来源':month+' CSV相对上期定稿新增','PM新增标识':'新增PM'})
        diff = pools(r)[1]-pools(old)[1]-sum(x['Allocated Revenue'] for x in additions)
        if diff:
            issues.append([key,'PM金额池变化待核','检查折扣、升级、加购及非商品金额',diff])
        for item in additions:
            if review or diff:
                item['分摊待核']='是'
            item['新增订单月份']=item['采购所属月份']
            item['加购完成时间']=r.get('Pledge Management At (UTC)')
            additions_for_month.append(item)
    items.extend(sorted(additions_for_month,key=lambda x:(str(x['加购完成时间'] or ''),x['Backer Number'])))
    for item in items:
        key=item['Backer Number']
        if key in report and purchase_month(report[key],'pm')==month:
            item['PM维度(HKD)']=pools(report[key])[1]
        if key in before and key in report and identifier(item.get('Backer UID'))!=identifier(report[key]['Backer UID']):
            issues.append([key,'底稿 UID 与快照不一致','请核对原始支持者编号与底稿 UID',None])
        # Legacy final ledgers may already contain an appended PM line recorded after closing.
        if not item.get('采购所属月份') and item.get('PM新增标识') and key in before:
            item['采购所属月份']=purchase_month(before[key],'pm') or '待核'
        if item.get('采购所属月份') and not item.get('采购日期') and key in report:
            datefield='Pledge Management At (UTC)' if 'PM' in str(item.get('Reward+Add-on来源')).upper() else 'Pledged At (UTC)'
            raw_day=report[key].get(datefield)
            if period(raw_day)==item['采购所属月份']:
                item['采购日期']=date_key(raw_day)
        when=item.get('采购所属月份') or ''
        item['截至月末状态']=('采购时间待核' if when=='待核' else '期后采购' if when>month
                         else '分摊待核' if item.get('分摊待核') else '期内')
        if item['截至月末状态']!='期内':
            changes.append([key,item['截至月末状态'],item['Unique Number'],when,item['Allocated Revenue']])
    return items

def date_key(value):
    if isinstance(value,(int,float)) and 20000<value<90000:
        value=from_excel(value)
    if isinstance(value,(date,datetime)):
        return value.strftime('%Y-%m-%d')
    found=re.match(r'(20\d\d)[-/\.](\d{1,2})[-/\.](\d{1,2})',str(value or ''))
    return f'{found[1]}-{int(found[2]):02}-{int(found[3]):02}' if found else ''

def refund_book(prior,path,items,events,month,issues):
    schema=['Backer Number','登记退款HKD|登记打款金额（HKD）','Refund Reference|refund references']
    prefer=[r'^退款明细$|退款明细_待核']
    sources=[(r,True) for r in try_table(prior,schema,prefer)]
    if path:
        sources.extend((r,False) for r in table(path,schema,prefer))
    merged={}
    for r,old in sources:
        if '类别' in r and r['类别']!='退款登记':
            continue
        b=identifier(r.get('Backer Number'))
        ref=first(r,'Refund Reference','refund references')
        day=first(r,'Refund time','refund time')
        sku=first(r,'Refund SKU','退款SKU')
        kind=first(r,'退款性质','退款构成')
        raw=first(r,'登记退款HKD','登记打款金额（HKD）')
        val=abs(amount(raw)) if raw is not None else None
        rid=(b,str(ref or ''),date_key(day),str(sku or ''),str(kind or ''))
        row=[b,day,ref,first(r,'原币','货币'),first(r,'原币退款金额','refund amount'),val,sku,kind,
             first(r,'退款SKU数量'),r.get('实际退货数量'),r.get('处理状态'),ZERO,None]
        if rid in merged:
            prev=merged[rid]
            if val!=prev[5]:
                issues.append([b,'退款参考号金额变化',ref,val])
                row[12]='退款金额冲突待核'
            elif prev[10] in ('已处理','已入账'):
                row[10]=prev[10]
            elif old or not ref:
                row[12]='退款重复待核'
        merged[rid]=row
    holds=set()
    for r in merged.values():
        b,day,ref,_,_,val,sku,kind=r[:8]
        m=period(day)
        if r[10] in ('已处理','已入账') or m>month:
            r[12]=r[12] or ('已处理' if r[10] in ('已处理','已入账') else '期后退款')
            continue
        if not r[12]:
            relevant=[x for x in items if x['Backer Number']==b and normal_sku(x['SKU'])==normal_sku(sku)]
            shipped=any(e[0]==b+'-'+normal_sku(sku) and date_key(e[3]) and date_key(e[3])<=date_key(day) for e in events)
            confirmed=[x.get('确认收入时间') for x in relevant if x.get('确认收入时间')]
            if not ref or val is None or not date_key(day):
                why='退款凭据不完整'
            elif kind in ('运费','税款','仅退运费','仅退税款'):
                why='单独调整运费或税款'
            elif not relevant or kind not in ('商品','商品退款') or len(relevant)>1:
                why='SKU或退款构成待核'
            elif confirmed and min(confirmed)==m:
                why='同月确认与退款，核对先后'
            elif shipped and confirmed and min(confirmed)<m:
                why='已确认商品收入冲减建议'
                if m==month:
                    r[11]=val
            elif shipped:
                why='已发货，核对待确认金额'
            else:
                why='核对未履约应收或预收及取消数量'
            r[12]=why
        if r[12]!='单独调整运费或税款':
            holds.add(b)
        if r[12]!='已确认商品收入冲减建议':
            issues.append([b,'退款复核',r[12],val])
    return list(merged.values()),holds

PAY_FIELDS={'Gross Amount':'gross amount','Additional Funds':'additional funds','Shipping':'shipping',
 'Tax Collected':'taxes','Refunds':'refunds','Dropped':'dropped','Funds Collected':'funds collected',
 'Tax Settled by Kickstarter':'taxes to be remitted by kickstarter','Kickstarter Fee':'kickstarter fee',
 'Payment Processing Fee':'payment processing fee','Chargebacks':'chargebacks','Total Deductions':'deductions',
 'Net Payment':'total payment'}
def read_batches(path,month,issues,optional=False):
    if not path:
        return {}
    long_rows=try_table(path,['批次标识','结算类型','项目','金额HKD'],['^打款汇总$'])
    batches={}
    if long_rows:
        for r in long_rows:
            k=str(r['批次标识'])
            batch=batches.setdefault(k,{'type':r['结算类型'],'sent':r.get('Sent Date'),'period':r.get('Collection Period'),'fields':{},
                                         'bank_date':r.get('银行到账日期'),'bank':r.get('银行实收HKD')})
            batch['fields'][str(r['项目']).strip().lower()]=amount(r['金额HKD'])
        return batches
    invoice_rows=try_table(path,['Net Payment','Sent Date','Funds Collected','结算类型|Settlement Type'])
    if invoice_rows:
        for r in invoice_rows:
            fields={label:amount(r[k]) for k,label in PAY_FIELDS.items() if r.get(k) is not None}
            typ=first(r,'结算类型','Settlement Type')
            k=str(first(r,'批次标识','Invoice ID') or f"{typ}/{date_key(r['Sent Date'])}/{fields['total payment']}")
            if k in batches:
                raise ValueError(f'结算单批次标识重复：{k}')
            batches[k]=dict(type=typ,sent=r['Sent Date'],period=r.get('Collection Period'),fields=fields)
        return batches
    if path.suffix.lower()=='.csv':
        raise ValueError('结算单登记需要 Settlement Type、Sent Date、Funds Collected、Net Payment 等原单字段')
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        if '打款汇总' in wb.sheetnames:
            grid=list(wb['打款汇总'].values)
            by_label={r[1]:r for r in grid[1:] if len(r)>1 and r[1]}
            if 'Batch ID' in by_label:
                for col,k in enumerate(by_label['Batch ID'][2:],2):
                    if k is None:
                        continue
                    fields={field:amount(by_label[field][col]) for field in PAY_FIELDS.values()
                            if field in by_label and by_label[field][col] is not None}
                    def meta(label):
                        return by_label[label][col] if label in by_label else None
                    batches[str(k)]=dict(type=grid[0][col],sent=meta('Sent Date'),period=meta('Collection Period'),
                                         bank_date=meta('Bank Date'),bank=meta('Bank HKD'),fields=fields)
                return batches
    finally:
        wb.close()
    try:
        records=payouts(path,month,issues)
    except ValueError:
        if optional:
            return {}
        raise
    for col,typ,day,m,field,value,_ in records:
        # Monthly handbooks append batches to the same history columns.
        k=f'历史列{col}/{typ}'
        batch=batches.setdefault(k,dict(type=typ,sent=None,period=None,bank_date=day if m else None,fields={}))
        batch['fields'][str(field).lower().strip()]=value
    return batches

def settlement(prior,path,bank,month,issues):
    batches=read_batches(prior,month,issues,True)
    for k,b in read_batches(path,month,issues).items():
        if k in batches and batches[k]['fields']!=b['fields']:
            issues.append([k,'历史批次金额变化','保留上期，核对原结算单',None])
        else:
            batches[k]=b
    if bank:
        for r in table(bank,['批次标识','银行到账日期','银行实收HKD']):
            k=str(r['批次标识'])
            if k not in batches:
                issues.append([k,'银行流水缺少对应批次',r['银行到账日期'],r['银行实收HKD']])
            else:
                batches[k].update(bank_date=r['银行到账日期'],bank=amount(r['银行实收HKD']))
    rows,checks=[],[]
    for k,b in batches.items():
        f=b['fields']
        for label,v in f.items():
            rows.append([k,b['type'],b['sent'],b['period'],label,v,b.get('bank_date'),b.get('bank')])
        gross=sum(f.get(l,ZERO) for l in ('gross amount','additional funds','shipping','taxes','refunds','dropped'))
        net=f.get('total payment')
        collected=f.get('funds collected')
        deductions=f.get('deductions')
        d1=cents(gross-collected) if collected is not None else None
        d2=cents(collected+deductions-net) if None not in (collected,deductions,net) else None
        d3=cents(net-amount(b['bank'])) if net is not None and b.get('bank') is not None else None
        checks.append([k,b['type'],b['sent'],b.get('bank_date'),collected,deductions,net,d1,d2,b.get('bank'),d3])
        if d1!=ZERO or d2!=ZERO:
            issues.append([k,'原单金额勾稽待核','核对已收资金、扣减合计及净打款',d2 if d2 else d1])
        if d3!=ZERO:
            issues.append([k,'银行到账待核','核对实际入账及币种',d3])
    return rows,checks


def normal_sku(value):
    sku=re.sub(r'\s*[（(](NA|EU)[)）]$','',str(value or '').strip(),flags=re.I)
    return {'A1':'A2','Q1-MIC-2':'A2双话筒','Q1-MIC-1':'A2单话筒','HUB-C1':'C1'}.get(sku,sku)

def warehouse_backer(ref):
    match = re.fullmatch(r'(?:[A-Z]{2}-)?#?(?:KS[# -]?)?(\d+)(?:-\d+)*(?:-RE)?', ref, re.I)
    return match[1] if match else ''

def kickstarter_platform(value):
    return ' '.join(str(value or '').upper().split()) in ('KICKSTARTER', 'BABYLIST TOC')

def confirmed_reason(value):
    text=str(value or '').strip()
    return text if re.search('补发|换货|重发|多发|少发',text) and not re.search('待核|疑似|可能|未匹配|核实补发|原表人工备注|是否',text) else ''

def gucang_ship_rows(path, month, issues, verified):
    if path.suffix.lower() != '.xlsx':
        return None
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '订单列表' not in book.sheetnames:
            return None
        def records(sheet, required):
            sheet.reset_dimensions()
            rows = iter(sheet.values)
            headers = [str(v or '').strip() for v in next(rows, ())]
            if not required.issubset(headers):
                return None
            return (dict(zip(headers, r)) for r in rows)
        orders = records(book['订单列表'], {'订单号','订单参考号','销售平台','出库时间'})
        if orders is None:
            return None
        lookup = {}
        for row in orders:
            if not kickstarter_platform(row['销售平台']):
                continue
            order, ref = identifier(row['订单号']), identifier(row['订单参考号'])
            when = row['出库时间']
            if not period(when):
                issues.append([ref,'缺少有效出库日期',order,None])
                continue
            if period(when) > month:
                continue
            if not order or order in lookup:
                raise ValueError('谷仓订单号为空或重复：'+order)
            lookup[order] = (ref, when, confirmed_reason(row.get('备注')))
        seen, events = set(), []
        for sheet in book:
            if sheet.title == '订单列表':
                continue
            lines = records(sheet, {'订单号','商品编码','实发数量'})
            if lines is None:
                continue
            for row in lines:
                order = identifier(row['订单号'])
                if order not in lookup:
                    continue
                seen.add(order)
                ref, when, reason = lookup[order]
                raw = identifier(row['商品编码'])
                sku, backer = normal_sku(raw), warehouse_backer(ref)
                if verified is not None and reason and sku:
                    verified[order,sku]=reason
                qty = amount(row['实发数量'])
                if qty <= 0:
                    issues.append([ref,'谷仓实发数量待核',order,qty])
                    continue
                events.append([backer+'-'+sku if backer and sku else '',order,ref,when,period(when),raw,sku,qty])
            for order in sorted(lookup.keys()-seen):
                issues.append([lookup[order][0],'谷仓订单缺商品明细',order,None])
            return events
        raise ValueError('谷仓订单列表缺少含订单号、商品编码和实发数量的商品明细表')
    finally:
        book.close()

def ship_rows(path, optional=False, month=None, issues=None, prior_checks=None, verified=None):
    if month:
        joined = gucang_ship_rows(path, month, issues, verified)
        if joined is not None:
            return joined
    schema=['数量|实发数量|仓库实发','UniqueNumber|Unique Number|订单参考号|订单-SKU','商品编码|匹配SKU|订单-SKU']
    rows=(try_table if optional else table)(path,schema,[r'累计发货明细$|^发货明细$'])
    result=[]
    for r in rows:
        if r.get('销售平台') and not kickstarter_platform(r['销售平台']):
            continue
        raw=identifier(first(r,'UniqueNumber','Unique Number','订单-SKU'))
        ref=identifier(first(r,'订单参考号','Backer Number'))
        orig=first(r,'原始SKU/规格','商品编码','匹配SKU')
        raw_match=re.fullmatch(r'(\d+)-(.+)',raw)
        backer=raw_match[1] if raw_match else warehouse_backer(ref)
        sku=normal_sku(orig or (raw_match[2] if raw_match else None))
        when=r.get('出库时间')
        qty=amount(first(r,'实发数量','仓库实发','数量'))
        if qty:
            event=[f'{backer}-{sku}' if backer and sku else '',first(r,'订单号','仓库订单号'),ref,
                   when,period(when) or period(first(r,'所属期间','所属月份')),orig,sku,qty]
            result.append(event)
            if prior_checks is not None and '反查订单已记入发货' in r:
                prior_checks[dispatch_key(event)].append((r['反查订单已记入发货'],first(r,'反查差异','差异')))
    return result

def dispatch_key(r):
    return (identifier(r[1]),r[0],r[7]) if r[1] else (r[0],r[2],str(r[3]),r[5],r[7])

def merge_ship(history,current,issues):
    # Keep the maximum observed multiplicity of each dispatch line across both exports.
    from collections import Counter
    left=Counter(dispatch_key(r) for r in history)
    out=list(current)
    for r in current:
        left[dispatch_key(r)]-=1
    for r in history:
        k=dispatch_key(r)
        if left[k]>0:
            out.append(r)
            left[k]-=1
    return out

def reconcile_dispatch(items,events,month,report,holds,issues,assignments,verified):
    groups=defaultdict(list)
    stats=defaultdict(lambda:[ZERO,ZERO,ZERO,ZERO])
    seq=defaultdict(int)
    reserved={x['采购行ID'] for x in items if x.get('采购行ID')}
    for x in items:
        key=x['Backer Number']+'-'+normal_sku(x['SKU'])
        if not x.get('采购行ID'):
            while True:
                seq[key]+=1
                candidate=f'{key}/{seq[key]}'
                if candidate not in reserved:
                    x['采购行ID']=candidate
                    reserved.add(candidate)
                    break
        x['_priorqty']=first(x,'累计已发QTY','Fulfilled Qty','累计匹配件数')
        x['_when']=None
        x['累计匹配实物件数']=x['累计匹配件数']=x['本月匹配件数']=ZERO
        x['本月可确认商品额HKD']=ZERO
        x['发货匹配记录']=''
        if x['截至月末状态']=='期内':
            groups[key].append(x)
            stats[key][0]+=x['应发QTY']
    def available(key,m,day):
        return [x for x in groups[key] if x['累计匹配件数']<x['应发QTY'] and
                (x.get('采购所属月份') or '')<=m and
                (not x.get('采购日期') or (date_key(day) and x['采购日期']<=date_key(day)))]
    def use(lines,quantity,dispatch,allocations,units_per_pack=1,already_used=ZERO):
        remain=quantity
        for x in lines:
            take=min(remain,x['应发QTY']-x['累计匹配件数'])
            if take<=0:
                continue
            x['累计匹配件数']+=take
            x['累计匹配实物件数']+=take/units_per_pack
            if dispatch[4]==month:
                x['本月匹配件数']+=take
            if not x['_when']:
                x['_when']=dispatch[3]
            x['发货匹配记录']+=' '.join([str(dispatch[1] or dispatch[2] or ''),str(dispatch[3] or ''),f'×{take}；'])
            allocations.append(f"{x['采购行ID']} × {take}")
            assignments.append((len(audit),x['采购行ID'],take,units_per_pack,already_used+(quantity-remain)/units_per_pack))
            remain-=take
            if not remain:
                break
        return quantity-remain
    audit=[]
    notes=[]
    def carry_forward():
        for key,lines in groups.items():
            for x in lines:
                replay=x.get('结账期间')==month
                if replay:
                    opening=amount(x.get('期初已发件数'))
                elif x['记录来源']=='上期定稿' and '累计已发QTY' in x:
                    opening=ZERO if period(x.get('Fulfilled Time'))==month else amount(x['_priorqty'])
                else:
                    opening=x['累计匹配件数']
                x['期初已发件数']=opening
                if x['记录来源']=='上期定稿' and '累计已发QTY' in x:
                    x['_when']=None
                    x['累计匹配实物件数']=opening
                x['累计匹配件数']=opening
                x['结账期间']=month
            stats[key][1]=sum(x['期初已发件数'] for x in lines)
            stats[key][2]=ZERO
    opened=False
    for e in sorted(events,key=lambda v:(v[4] or '9999',str(v[3] or ''),str(v[1] or ''))):
        key,order,ref,when,m,orig,sku,qty=e
        if not opened and (not m or m>=month):
            carry_forward()
            opened=True
        b=key.partition('-')[0]
        matched=equivalent=ZERO
        targets=[]
        detail=[]
        if key and m and m<=month and qty>0:
            exact=use(available(key,m,when),qty,e,targets)
            matched=equivalent=exact
            stats[key][1]+=exact
            if sku=='A2双话筒' and qty>exact:
                other=b+'-A2单话筒'
                singles=available(other,m,when)
                open_qty=sum(x['应发QTY']-x['累计匹配件数'] for x in singles)
                pairs=min(qty-exact,open_qty//2)
                if pairs:
                    used=use(singles,pairs*2,e,targets,2,exact)
                    matched+=pairs
                    equivalent+=used
                    stats[other][1]+=used
                    detail.append(f'仓库双话筒 {pairs} 套，对应底稿单话筒 {used} 支')
            stats[key][2]+=qty-matched
            if qty!=matched:
                detail.append(f'仓库余 {qty-matched} 件未匹配，核实补发、多发或缺少应发记录')
                if any(x.get('Fulfilled Time') and period(x['Fulfilled Time'])<m for x in groups[key]):
                    detail.append('该订单商品往月已有履约记录')
                if ref and ref.upper().endswith('-RE'):
                    detail.append('参考号含 -RE，疑似补发，待核售后凭证')
            if len(targets)>1:
                detail.append('同一出库已按采购行拆分')
            if ref and re.search(r'-\d+$',ref):
                detail.append('拆单参考号归并至 '+b)
        else:
            detail.append('期后出库' if m and m>month else '出库日期、订单或数量待核')
            if not m and key:
                stats[key][3]+=1
        verified_note=verified.get((identifier(order),sku))
        if verified_note and qty>matched and m and m<=month:
            detail=[verified_note]
        if detail:
            notes.append([m,orig,b,order,qty,matched,matched-qty,'；'.join(detail)])
        audit.append([*e,matched,equivalent,matched-qty,'；'.join(targets),'；'.join(detail)])
    if not opened:
        carry_forward()
    for key,lines in groups.items():
        expected,assigned,extra,unknown=stats[key]
        diff=assigned+extra-expected
        for x in lines:
            b=x['Backer Number'];qty=x['应发QTY']
            prev=x.pop('_priorqty')
            first_ship=x.pop('_when')
            historical_time=x.get('Fulfilled Time')
            fully_previously=(historical_time or x.get('Fulfilled') or x.get('历史已发待核')) and (prev is None or amount(prev)>=qty)
            if fully_previously and not x.get('确认收入时间'):
                x['历史已发待核']='是'
            x['数量Check(订单-SKU)']=diff
            gap=qty-x['累计匹配件数']
            if x['本月匹配件数'] or not x.get('数量状态'):
                x['数量状态']='未发完' if gap>0 else '超发' if gap<0 else '已发完'
            r=report.get(b)
            if x.get('确认收入时间'):
                why='历史已确认'
            elif fully_previously:
                why='历史已发，核对入账月份'
            elif not r or b in holds or unknown or qty<=0 or x['Allocated Revenue']!=x['Pledge分摊']+x['PM分摊']:
                why='订单、退款或金额待核'
            elif amount(r['Amount Due']) or not (str(r['Pledged Status'] or '').strip().lower()=='collected' or
                    (str(r.get('Pledge Manager Backer Only')).lower()=='true' and purchase_month(r,'pm') and
                     purchase_month(r,'pm')<=month and amount(r['Pledge Manager Total'])>0)):
                why='收款待核'
            elif diff or x['累计匹配件数']!=qty or not x['本月匹配件数'] or not date_key(first_ship or historical_time):
                why='超发待核' if diff>0 else '待履约或无本期核平记录'
            else:
                why='本月履约已确认'
                x['确认收入时间']=month
                x['本月可确认商品额HKD']=x['Allocated Revenue']
            if not historical_time and first_ship:
                x['Fulfilled Time']=first_ship
            if x['本月匹配件数'] or '累计已发QTY' not in x:
                x['累计已发QTY']=x['累计匹配件数'] or None
            x['确认判断']=why
            x['应收分组月份']=period(x['Fulfilled Time']) or '未发货'
            x['期内应发件数']=qty
            if x['本月匹配件数'] and x['累计匹配件数']>x['本月匹配件数']:
                notes.append([month,x['SKU'],b,x['采购行ID'],None,x['本月匹配件数'],None,
                              f"跨月分批：本月匹配 {x['本月匹配件数']}，累计 {x['累计匹配件数']}，应发 {qty}"])
    for x in items:
        if x['截至月末状态']!='期内':
            x.pop('_priorqty',None);x.pop('_when',None)
            x['期内应发件数']=ZERO
            x['应收分组月份']=x['截至月末状态']
            x['确认判断']=x['截至月末状态']
    return audit,notes

def manual_notes(path):
    if not path or path.suffix.lower()!='.xlsx':
        return []
    wb=load_workbook(path,read_only=True,data_only=True)
    notes=[]
    try:
        for ws in wb:
            if '发货差异' not in ws.title:
                continue
            header=next(ws.values,())
            if len(header)>19 and header[19]=='差异原因及依据':
                for r in ws.values:
                    if isinstance(r[19],str) and r[19].startswith('原表人工备注'):
                        notes.append(list(r[12:20]))
                continue
            left_month=''
            for i,r in enumerate(ws.values,1):
                if isinstance(r[0],str) and re.fullmatch(r'\d+月',r[0]):
                    left_month=r[0]
                for j,v in enumerate(r):
                    if isinstance(v,str) and re.search(r'补发|多发|超发\d|写入发货数量|单话筒转双话筒',v):
                        notes.append([left_month,r[0],None,None,None,None,None,
                                      f'原表人工备注（{ws.title}!{get_column_letter(j+1)}{i}）：{v}'])
    finally:
        wb.close()
    return notes

def mapping_set():
    import json
    built=json.loads(Path(__file__).with_name('kickstarter_mapping.json').read_text(encoding='utf-8'))
    return mapping(built),built

def generate(paths, month, out, progress=None, fee_accounts=None):
    if not re.fullmatch(r'20\d{2}-(0[1-9]|1[0-2])',month):
        raise ValueError('请选择有效的结账月份')
    prior=paths.get('prior')
    report=backers(paths['report'])
    before=backers(paths.get('prior_report') or prior) if prior else {}
    rules,map_rows=mapping_set()
    issues,changes=[],[]
    items=update_items(report,before,historic(prior) if prior else [],rules,month,issues,changes)
    # Retain the complete original snapshot. Only the effective item rows enter the closing balance.
    holds=set()
    for key,r in report.items():
        if str(r.get('Pledged Status') or '').lower().replace('_',' ') in STATUS:
            issues.append([key,'收款状态待核',r['Pledged Status'],None])
            holds.add(key)
        if 'Backing Minimum' in r:
            diff=amount(r['Amount Paid'])+amount(r['Amount Due'])-amount(r['Backing Minimum'])-amount(r['Bonus Support'])
            if diff:
                issues.append([key,'收款辅助核对','Paid＋Due－Backing Minimum－Bonus Support',diff])
        for field in MONEY[-2:]:
            delta=amount(r[field])-amount(before.get(key,{}).get(field))
            if delta:
                known=[x for x in items if x['Backer Number']==key and x.get('确认收入时间')]
                historic_ship=any(x.get('Fulfilled Time') or x.get('Fulfilled') for x in items if x['Backer Number']==key)
                msg=('涉及历史已确认商品，核对网关、SKU及入账期间' if known else
                     '历史有发货，先核对入账记录及退款构成' if historic_ship else '核对未履约应收和网关登记')
                issues.append([key,'快照退款变动',field+'；'+msg,delta])
                holds.add(key)
    missing_confirmation=sum(1 for x in items if x.get('Fulfilled Time') and not x.get('确认收入时间'))
    if missing_confirmation:
        issues.append(['','历史确认月份待核',f'{missing_confirmation} 行有历史发货时间，缺少确认月份；请按历史入账记录补录',None])
    for key,kind,detail,_ in issues:
        if kind in ('原商品或升级金额变化','PM金额池变化待核','PM数量减少或缺映射','金额池待核','底稿 UID 与快照不一致','最新报告缺少历史订单'):
            holds.add(key)
    for x in items:
        if x['Allocated Revenue']!=x['Pledge分摊']+x['PM分摊']:
            issues.append([x['Unique Number'],'历史商品分摊差额','保留定稿数值并复核',
                           x['Allocated Revenue']-x['Pledge分摊']-x['PM分摊']])
    prior_checks=defaultdict(list)
    history=ship_rows(prior,True,prior_checks=prior_checks) if prior else []
    verified={}
    current=ship_rows(paths['ship'],month=month,issues=issues,verified=verified) if paths.get('ship') else []
    events=merge_ship(history,current,issues)
    refunded,refund_holds=refund_book(prior,paths.get('refund'),items,events,month,issues)
    old_dates=[x.get('Fulfilled Time') for x in items]
    assignments=[]
    for source in (prior,paths.get('review')):
        if source:
            reader=table if source==paths.get('review') else try_table
            rows=reader(source,['谷仓订单号|仓库单号或采购行|仓库订单号','仓库SKU|仓库规格 / SKU|SKU','逐单备注|已核差异原因|差异原因及依据'],[r'^发货差异$'])
            for row in rows:
                reason=first(row,'逐单备注','已核差异原因','差异原因及依据')
                if reason and (row.get('已核差异原因') or confirmed_reason(reason)):
                    order=first(row,'谷仓订单号','仓库单号或采购行','仓库订单号')
                    sku=first(row,'仓库SKU','仓库规格 / SKU','SKU')
                    if order and sku:
                        verified[identifier(order),normal_sku(sku)]=str(reason)
    dispatch,notes=reconcile_dispatch(items,events,month,report,holds|refund_holds,issues,assignments,verified)
    for row in dispatch:
        previous=prior_checks.get(dispatch_key(row))
        if previous and row[4] and row[4]<month:
            row[8],row[10]=previous.pop(0)
    payments,checks=settlement(prior,paths.get('payout'),paths.get('bank'),month,issues)
    for k in ('ship','refund','payout'):
        if not paths.get(k):
            issues.append(['','本期资料未提供',{'ship':'仅列历史发货，复核本期出库','refund':'复核本期网关退款','payout':'复核本期新增打款批次'}[k],None])
    if progress:
        progress()
    tag=str(int(month[-2:]))+'月'
    wb=Workbook()
    wb.remove(wb.active)
    new_lines=[x for x in items if x.get('新增订单月份')==month and x['截至月末状态']=='期内']
    order_count=len({(x['Backer Number'],x['加购完成时间']) for x in new_lines})
    order_qty=sum(x['应发QTY'] for x in new_lines)
    order_amount=sum(x['Allocated Revenue'] for x in new_lines)
    problems=[{'类别':'本月新增订单','订单或SKU':x['Backer Number'],'完成时间':x['加购完成时间'],
               'SKU':x['SKU'],'新增件数':x['应发QTY'],'商品额HKD':x['Allocated Revenue'],
               '采购行ID':x['采购行ID']} for x in new_lines]
    problems.extend({'类别':kind,'订单或SKU':key,'备注':why,'涉及金额或数量':v} for key,kind,why,v in issues)
    from kickstarter_receivables import period_activity,prepare_source_rows,receivable_pivots
    activity=period_activity(report,before,items,month,amount,purchase_month,pools)
    problems.extend(activity)
    problems.extend({'类别':'往期对比','订单或SKU':key,'备注':field,'上期值':a,'本期值':b,'变动':d}
                    for key,field,a,b,d in changes)
    problems.extend({'类别':'退款登记','订单或SKU':r[0],'备注':r[-1],**dict(zip(REF_COLS,r))} for r in refunded)
    problems.extend({'类别':'银行及打款核对','订单或SKU':r[0],'备注':'原单净打款及银行实收分别核对',
                     **dict(zip(['批次','类型','平台Sent','银行到账日','已收','扣减','净打款','已收勾稽差','净打款勾稽差','银行实际到账','银行差额'],r))} for r in checks)
    problem=sheet_of_dicts(wb,tag+'问题表',problems,['类别','订单或SKU','备注','涉及金额或数量'])
    eff=[x for x in items if x['截至月末状态']=='期内']
    net=sum(x['Allocated Revenue'] for x in eff)
    posted=sum(x['Allocated Revenue'] for x in eff if x.get('确认收入时间') and x['确认收入时间']<=month)
    summary=[['结账月份',month,'平台报表为累计快照'],['期末有效商品额',net,'历史定稿及期内已确定商品行'],
             ['已登记确认商品额',posted if posted or not missing_confirmation else None,'仅汇总已填确认收入时间；未填的历史入账月份需补核'],
             ['本月已确认商品额',sum(x['Allocated Revenue'] for x in eff if x.get('确认收入时间')==month),'按确认收入时间汇总；运费、税费另列'],
             ['期后采购金额',sum(x['Allocated Revenue'] for x in items if x['截至月末状态']=='期后采购'),'快照保留，按实际采购月份归属'],
             ['月内网关退款HKD',sum((r[5] or ZERO) for r in refunded if period(r[1])==month) if refunded else None,'与平台退款提示分开核对'],
             ['本月商品退款冲减建议',sum(r[11] for r in refunded if period(r[1])==month) if refunded else None,'按实际HKD退款和退款时点判定，财务复核'],
             *[[k,sum(amount(r[k]) for r in report.values()),'最新Backer Report累计'] for k in MONEY]]
    monthly=[x for x in eff if x.get('采购所属月份')==month]
    summary[2:2]=[
        ['本月新增订单（笔）',order_count,'老支持者加购商品；同一支持者同一次 PM 结账计一笔'],
        ['新增商品件数',order_qty,'按新增商品行的应发数量合计'],
        ['新增订单商品额（HKD）',order_amount,'仅加购商品，运费和税款另列'],
        ['本月采购商品额（按实际采购月）',sum(x['Allocated Revenue'] for x in monthly),'包含上期快照已经出现、本期生效的采购'],
        ['其中本次追加商品行',sum(x['Allocated Revenue'] for x in monthly if x['记录来源']!='上期定稿'),'与上期底稿比对；同一采购仅追加一次'],
        ['其中上期已列',sum(x['Allocated Revenue'] for x in monthly if x['记录来源']=='上期定稿'),'原行继承，仅归入实际采购月'],
        ['本期快照缺少的历史Backer数',len(before.keys()-report.keys()) if prior else None,'历史收入保留，核实缺单原因']]
    sums=wb.create_sheet('应收汇总表')
    snapshots,money_fields,charge_fields=prepare_source_rows(report,before,items,month,amount,purchase_month)
    for item in items:
        item['应发-已发CHECK']=item['应发减累计匹配']
    snapshot=sheet_of_dicts(wb,tag+'最新backerreport',snapshots,ORDER)
    ledger_rows=[]
    for x in items:
        row=dict(x)
        for field in row.pop('_空白原值',[]):
            if row[field]==ZERO:
                row[field]=None
        # Retain the manual template's adjacent fulfillment, period, check and status columns.
        fields=list(row)
        fields.remove('应发-已发CHECK')
        fields.insert(fields.index('数量状态') if '数量状态' in fields else len(fields),'应发-已发CHECK')
        ledger_rows.append({k:row[k] for k in fields})
    ledger=sheet_of_dicts(wb,tag+'收入确认定稿',ledger_rows,ITEM_COLS+['应收分组月份','期内应发件数','累计匹配件数'])
    receivable_pivots(wb,sums,snapshot,ledger,month,money_fields,charge_fields,summary)
    ship=write_sheet(wb,tag+'累计发货明细',SHIP_COLS+['反查订单已记入发货','折算底稿件数','反查差异','匹配采购行及件数','差异备注','出库行ID'],
                     ([*row,i] for i,row in enumerate(dispatch,1)))
    sh=wb.create_sheet('发货差异')
    from browser_jobs import pivot
    from sku_order import sku_rank
    if dispatch:
        pivot(wb,sh,'发货',ship,['所属期间','原始SKU/规格'],['实发数量','反查订单已记入发货','反查差异'],sku_rank=sku_rank,
              origin=(1,1),cache_id=501,compact=('KsShip',['实发数量','反查已记入','反查－实发']))
    else:
        sh['A1']='发货（未提供出库记录）'
    if items:
        pivot(wb,sh,'应收',ledger,['应收分组月份','SKU'],['期内应发件数','累计匹配实物件数','累计匹配件数'],sku_rank=sku_rank,
              origin=(1,8),cache_id=502,compact=('KsDue',['应发QTY','累计已发（实物）','折算已发QTY']))
    evidence=manual_notes(prior)+manual_notes(paths.get('ship'))
    prior_comments=defaultdict(list)
    for src_month,spec,_,_,_,_,_,msg in evidence:
        if re.search(r'![CDE]\d+）',msg) and isinstance(spec,str) and '（' in spec:
            prior_comments[src_month,spec].append(msg)
    summaries=defaultdict(list)
    for e in dispatch:
        if e[10] is not None and e[10] < 0 and e[4] and e[4]<=month:
            reason=verified.get((identifier(e[1]),e[6]))
            summaries[e[4],e[5]].append(f"{e[0]} 余 {abs(e[10])} 件"+('（'+reason+'）' if reason else ''))
    m=''
    from openpyxl.styles import Alignment
    for idx in range(3,sh.max_row+1):
        label=sh.cell(idx,1).value
        if period(label):
            m=label
        elif label and label!='总计' and (m,label) in summaries:
            remark='；'.join(summaries[m,label])
            captions=prior_comments.get((str(int(m[-2:]))+'月',label),[]) if m else []
            text='反查未匹配：'+remark
            if captions:
                text+='。'+ '；'.join(dict.fromkeys(captions))
            sh.cell(idx,5,text).alignment=Alignment(wrap_text=True)
            sh.row_dimensions[idx].height=min(120,24+14*(len(text)//45))
        other=sh.cell(idx,8).value
        if other=='A2单话筒':
            physical=sh.cell(idx,10).value or ZERO
            units=sh.cell(idx,11).value or ZERO
            if units>physical:
                double=units-physical
                sh.cell(idx,12,f'其中双话筒 {double:g} 套，抵单话筒 {2*double:g} 支').alignment=Alignment(wrap_text=True)
    this_month=[r for r in dispatch if r[4]==month]
    if this_month:
        shipped=sum(r[7] for r in this_month)
        matched=sum(r[8] for r in this_month)
        sh['E1']=f'{month} 实发 {shipped:g} 件，归入 {matched:g} 件，差额 {matched-shipped:g} 件'
        for col,label,value in [('P','出库期间',month),('Q','本期实发',shipped),('R','本期归入',matched),('S','归入减实发',matched-shipped)]:
            ship[col+'1']=label
            ship[col+'2']=value
    else:
        sh['E1']=month+(' 所传明细中没有本月出库记录' if paths.get('ship') else ' 待补本月仓库出库明细')
    sh['E2']='对应订单及差额'
    sh['L2']='规格折算说明'
    sh.column_dimensions['E'].width=48
    sh.column_dimensions['L'].width=40
    unique_notes=list(dict.fromkeys(tuple(n) for n in notes+evidence))
    nh=['月份','仓库规格 / SKU','Backer','仓库单号或采购行','实发件数','反查件数','差额','差异原因及依据']
    for i,line in enumerate([nh,*unique_notes],1):
        for j,v in enumerate(line,13):
            c=sh.cell(i,j,v)
            if c.data_type=='f':
                c.data_type='s'
    sh.freeze_panes='A3'
    for col,width in {'A':28,'B':16,'C':18,'D':16,'H':28,'I':18,'J':22,'O':18,'P':28,'T':82}.items():
        sh.column_dimensions[col].width=width
    sheet_of_dicts(wb,'SKU Mapping及价格',map_rows,['Mapping Key','SKU','Qty','Reference Unit Price','Stage'])
    batches={}
    for batch,typ,sent,collection,field,value,bank_day,bank_value in payments:
        values=batches.setdefault(batch,{'type':typ,'Sent Date':sent,'Collection Period':collection,
                                         'Bank Date':bank_day,'Bank HKD':bank_value,'Batch ID':batch})
        values[field]=value
    cn=['众筹总额','追加收款','运费','税款','退款','弃单','实际收款','平台代缴税款','平台费','支付手续费','拒付','扣减合计','净打款']
    cols=list(zip(cn,PAY_FIELDS.values()))+[('平台发出日','Sent Date'),('收款期间','Collection Period'),
          ('银行到账日','Bank Date'),('银行实收HKD','Bank HKD'),('批次标识','Batch ID')]
    payout_sheet=write_sheet(wb,'打款汇总',['项目','English',*[b['type'] for b in batches.values()],'累计HKD'],
                [[label,k,*[b.get(k) for b in batches.values()],
                  sum(b.get(k) or ZERO for b in batches.values()) if k in PAY_FIELDS.values() and batches else None]
                 for label,k in cols])
    payout_sheet.freeze_panes='C2'
    if fee_accounts is not None:
        from fee_accounts import write_expenses
        labels = {'kickstarter fee':'平台佣金', 'payment processing fee':'支付手续费',
                  'chargebacks':'拒付'}
        expense = []
        for batch, typ, sent, collection, field, value, bank_day, bank_value in payments:
            if field in labels and value and (period(sent) or period(bank_day)) == month:
                source = '打款汇总 · ' + ('平台发出日' if period(sent) else '银行到账日')
                expense.append((field, -value, 'HKD', batch, source,
                                fee_accounts.match('Kickstarter', field, labels[field])))
        write_expenses(wb, fee_accounts, expense)
    for sheet,color in zip(wb,['FFD800','ABD7B2','BFC8CC','B3D6A8','A9CEB2','43A99E','CCD1D3','B0C4CA']):
        sheet.sheet_properties.tabColor=color
    wb.active=1
    dest=out/f'Kickstarter_{month}_月结.xlsx'
    from kickstarter_formulas import write_formulas,save_with_results
    formulas=write_formulas(wb,ledger,ship,items,dispatch,assignments,old_dates)
    save_with_results(wb,dest,formulas)
    return dict(month=month,file=str(dest),summary=f'{month} · 本月新增订单 {order_count} 笔，新增商品 {order_qty:g} 件，商品额 HKD {order_amount:,.2f}',
                total=f'{net:,.2f}',review=len(issues),skuMapping=map_rows)
