"""Write the Amazon base sheets using the October settlement layout."""
from collections import Counter, defaultdict
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import json
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as col, quote_sheetname
from amazon import FIELDS, MONEY, ZERO, MONTHS, UNIT_PRICES, KIT_PRICES
from sop import compact
from tiktok import safe_cell, cache_sheets
from browser_jobs import pivot
from workbook_notes import front
from sku_order import MODELS, sku_rank

HERE=Path(__file__).parent
D=lambda v: Decimal(str(v or 0))


def account_label(value):
    if not isinstance(value,str):return value
    return value.replace('销售费用','平台销售佣金').replace('客服代理费CSBA','CSBA客户服务费')


def classify(cat,typ,field,value,channel,description,dimensions):
    if typ in ('Order','Refund'):
        ref=typ=='Refund'
        if field=='product sales':
            label='收入-'+('FBA' if channel=='Amazon' else 'FBM')+'-'+('商品退款' if ref else '商品销售')
        elif field=='selling fees':
            return '平台销售佣金｜'+('佣金返还净额待拆' if ref else {'Amazon':'FBA销售佣金','Seller':'FBM销售佣金'}.get(channel,'履约渠道待核'))
        elif field=='fba fees':return 'FBA配送处理费｜'+('正向配送' if value<0 else '正向配送费用退回')
        elif field=='other transaction fees':
            return 'CSBA客户服务费｜' if channel=='Seller' or 'CSBA' in str(description).upper() else '其他交易费｜净额待核'
        elif field=='marketplace withheld tax':return '代扣代缴销售税｜'
        elif field in ('product sales tax','shipping credits tax','giftwrap credits tax','promotional rebates tax','Regulatory Fee','Tax On Regulatory Fee'):
            label={'product sales tax':'商品销售税','shipping credits tax':'运费销售税','giftwrap credits tax':'礼品包装销售税','promotional rebates tax':'促销折扣税','Regulatory Fee':'监管费','Tax On Regulatory Fee':'监管费税'}[field]
            return label+'｜'+('退回' if ref else '收取')
        elif field=='promotional rebates':label='收入-促销折扣'+('转回' if ref else '')
        elif field=='shipping credits':label='收入-客户运费'+('退款' if ref else '')
        elif field=='gift wrap credits':label='收入-礼品包装费'+('退款' if ref else '')
        else:return cat+'｜'+field
        return label+'｜'+label
    if typ=='Liquidations' and field!='product sales':return '清算手续费｜'+field
    if cat=='FBA仓储费' and description:return cat+'｜月度仓储费'
    cat=account_label(cat)
    return cat+'｜'+(cat if cat+'｜'+cat in dimensions and cat+'｜' not in dimensions else '')


PENDING_REFUND = '平台销售佣金｜佣金返还净额待拆'
GROSS_REFUND = '平台销售佣金｜销售佣金返还'
REFUND_ADMIN = '退款管理费｜退款管理费'
REFUND_PDF = ('Selling fee refunds', 'Refund administration fees')


def refund_allocation(data, prepared, srcmap, raw_ref, basis, row, fx):
    """Keep identified original commissions separate from month-level PDF allocations."""
    originals = defaultdict(list)
    for source, sale in srcmap.items():
        if sale['type'] == 'Order':
            originals[sale['order id'], compact(sale['sku'])].append((sale, source))
    for sale in data.get('priorSales', []):
        if sale['type'] == 'Order':
            originals[sale['order id'], compact(sale['sku'])].append((sale, None))
    counts = defaultdict(int)
    for d in srcmap.values():
        if d['type'] == 'Refund' and d['selling fees']:
            counts[d['order id'], compact(d['sku'])] += 1

    row(basis, 9, ['退款订单','原销售佣金绝对额','原销售依据','本期退款佣金净额','已归退款管理费'], 0)
    parts, pending = {}, []
    next_row = 10
    known_gross = known_admin = ZERO
    for n, x, d, model in prepared:
        net = D(d['selling fees'])
        if d['type'] != 'Refund' or not net:
            continue
        key = d['order id'], compact(x['originalSku'])
        if counts[key] == 1 and len(originals[key]) == 1:
            sale, source = originals[key][0]
            fee = -D(sale['selling fees'])
            if fee >= net > 0 and -D(d['product sales']) == D(sale['product sales']) > 0 and abs(D(d['quantity'])) == D(sale['quantity']):
                i = next_row
                next_row += 1
                row(basis, i, [d['order id'], fee, sale.get('_source','本期交易 CSV'), None, None])
                if source is not None:
                    fx(basis, i, 2, f'-{raw_ref}!{col(FIELDS.index("selling fees")+1)}{source}', fee)
                fx(basis, i, 4, f'二次整理!AB{n}', net)
                fx(basis, i, 5, f'ROUND(D{i}-B{i},2)', net-fee)
                parts[n] = [(GROSS_REFUND, fee, f'分摊依据!B{i}'), (REFUND_ADMIN, net-fee, f'分摊依据!E{i}')]
                known_gross += fee
                known_admin += net-fee
                continue
        pending.append((n, d['order id'], model, net))

    usd_format = '#,##0.00;[Red](#,##0.00);0.00'
    for i in range(10, next_row):
        for j in (2, 4, 5):
            basis.cell(i,j).number_format = usd_format
    if not pending:
        return parts, None
    controls = []
    for label in REFUND_PDF:
        hits = [r[4] for r in data['pdfLines'] if r[0] == 'Expenses' and r[1] == label]
        controls.append(D(hits[0]) if len(hits) == 1 and hits[0] is not None else None)
    net_total = sum(item[3] for item in pending)
    top = next_row + 1
    gross, admin, pool = top+1, top+2, top+3
    first, last = pool+3, pool+2+len(pending)
    row(basis, top, ['退款费用月度分摊','PDF 金额','已逐笔归集','应补金额','来源或检查'], 0)
    gaps = []
    for i, label, known, column, control in zip((gross,admin), REFUND_PDF, (known_gross,known_admin), ('B','E'), controls):
        gap = None if control is None else control-known
        gaps.append(gap)
        row(basis, i, [label,None,None,None,'PDF逐项核对 C列减已逐笔归集金额'])
        # Only the imported PDF amount is referenced. The post-allocation ledger never feeds this calculation.
        pdf_range = 'PDF逐项核对!$B:$B'
        value_range = pdf_range.replace('$B','$C')
        fx(basis,i,2,f'IF(COUNTIFS({pdf_range},A{i},{value_range},"<>")=1,SUMIF({pdf_range},A{i},{value_range}),"")', control if control is not None else '')
        fx(basis,i,3,f'SUM({column}10:{column}{next_row-1})' if next_row>10 else 'SUM(0)',known)
        fx(basis,i,4,f'IF(ISNUMBER(B{i}),ROUND(B{i}-C{i},2),"")',gap if gap is not None else '')
    allowed = (None not in gaps and gaps[0]>=0 and gaps[1]<=0 and
               all(item[3]>0 for item in pending) and sum(gaps)==net_total)
    row(basis,pool,['本期待分摊净额',None,'是否可以分摊',None,'两个应补金额合计等于待分摊净额时分摊'])
    fx(basis,pool,2,f'SUM(B{first}:B{last})',net_total)
    fx(basis,pool,4,f'IF(AND(COUNT(D{gross}:D{admin})=2,D{gross}>=0,D{admin}<=0,MIN(B{first}:B{last})>0,ROUND(SUM(D{gross}:D{admin})-B{pool},2)=0),"可分摊","待复核")','可分摊' if allowed else '待复核')
    row(basis,first-1,['订单号','待分摊净额','分入佣金返还','分入退款管理费','剩余待分摊','SKU（导出时）'],0)
    cumulative = previous = ZERO
    for i,(n,order_id,model,net) in enumerate(pending,first):
        cumulative += net
        allocated = (gaps[0]*cumulative/net_total).quantize(Decimal('.01'),rounding=ROUND_HALF_UP) if allowed else ZERO
        credit = allocated-previous
        charge = net-credit if allowed else ZERO
        row(basis,i,[order_id,None,None,None,None,model])
        fx(basis,i,2,f'二次整理!AB{n}',net)
        # Differences of cumulative rounded shares allocate the last cent exactly once.
        prior = f'-SUM(C${first}:C{i-1})' if i>first else ''
        fx(basis,i,3,f'IF($D${pool}="可分摊",ROUND($D${gross}*SUM(B${first}:B{i})/$B${pool},2){prior},0)',credit)
        fx(basis,i,4,f'IF($D${pool}="可分摊",ROUND(B{i}-C{i},2),0)',charge)
        fx(basis,i,5,f'ROUND(B{i}-SUM(C{i}:D{i}),2)',net-credit-charge)
        parts[n]=[(GROSS_REFUND,credit,f'分摊依据!C{i}'),(REFUND_ADMIN,charge,f'分摊依据!D{i}'),
                  (PENDING_REFUND,net-credit-charge,f'分摊依据!E{i}')]
        previous = allocated
    for i in (gross,admin):
        for j in (2,3,4):
            basis.cell(i,j).number_format = usd_format
    basis.cell(pool,2).number_format = usd_format
    basis.cell(pool,4).number_format = 'General'
    for i in range(first,last+1):
        for j in (2,3,4,5):
            basis.cell(i,j).number_format = usd_format
    for letter,width in [('A',32),('B',21),('C',27),('D',23),('E',46),('F',25)]:
        basis.column_dimensions[letter].width=max(width,basis.column_dimensions[letter].width or 0)
    return parts, top


def amazon_fee_account(catalog, key, group, description, platform='Amazon'):
    def lookup(*args,**kwargs):
        result=catalog.match(platform,*args,**kwargs)
        if platform!='Amazon' and result[5]=='底表无匹配':
            code,name,_,parent,detail,status,source=catalog.match('Amazon',*args,**kwargs)
            return code,name,platform,parent,detail,status,('沿用美国站 '+source if source else '')
        return result
    label, sub = key.split('｜', 1)
    if group != 'Expenses':
        return None
    detail = {
        '广告费': '推广服务费',
        '退款管理费': '退款处理费',
        '月度订阅费': '固定月度服务费',
        '优惠券参与费用': '优惠券参与费',
        '促销变动费': '优惠券参与费',
        '退货运费-FBM客户退回预付标签': '退货标签费',
        '退货运费-FBM标签费调整': '退货标签费',
    }.get(label, label)
    if label == '平台销售佣金':
        if '净额待拆' in sub:
            return lookup(key)
        detail = '销售佣金退回' if '返还' in sub else '平台佣金'
    if label.startswith('FBA移除单-'):
        detail = 'FBA库内管理费'
    hint = {'基于优惠券绩效的费用': '优惠券绩效费', '促销变动费': '促销变动费',
            '优惠券参与费用': '优惠券参与费'}.get(label, '')
    return lookup(key, detail, hint, summary=description or '')


def write(data,dest,fee_accounts=None):
    site=data.get('site','US')
    currency=data.get('currency','USD')
    platform='Amazon' if site=='US' else f'Amazon（{site}）'
    wb=load_workbook(HERE/'amazon-base.xlsx')
    wb['费用及收支明细']['K1']='金额'+currency
    schema=json.loads((HERE/'amazon-schema.json').read_text('utf8'))
    profile=data.get('templateProfile',{})
    dimensions={account_label(r[0]):[account_label(v) for v in r] for r in [*schema['dimensions'],*profile.get('dimensions',[])]}
    schema['pdf']={account_label(k):v for k,v in schema['pdf'].items()}
    schema['pdf']['信用卡扣款｜']=['Transfers','Charges to credit card and other debt recovery','不适用']
    dimensions.setdefault('信用卡扣款｜',['信用卡扣款｜','信用卡扣款','','资金往来','资金往来','资金往来','信用卡扣款','信用卡扣款','信用卡扣款或欠款收回'])
    schema['matrix_order']=[account_label(k) for k in schema['matrix_order']]
    from amazon_maintenance import write_sheet
    bundle_sheet=wb.create_sheet('组合分摊')
    bundle_rows=[[kit,k,n,D(price) if price else None] for kit,parts in data.get('bundleRules',{}).items()
                 for k,n,price in (parts or [('',None,'')])]
    write_sheet(bundle_sheet,'组合分摊',[])
    month=data['month'][:7];abbr=next(k.title() for k,v in MONTHS.items() if v==int(month[-2:]))
    raw=wb['原始结算'];raw.title=month[:4]+abbr+'CustomUnifiedTransaction'
    sales=wb['销售订单'];sales.title=month.replace('-','.')+'销售订单'
    cache=defaultdict(dict)
    styles={}
    for s in wb:
        head=10 if s in (raw,wb['二次整理']) else 1
        styles[s.title]=[list(c._style for c in s[head+i]) for i in range(3)]
        s.delete_rows(head+1,2)
    def row(s,n,items,style=1):
        sample=styles[s.title][style]
        for j,v in enumerate(items,1):
            c=safe_cell(s,n,j,v);c._style=sample[min(j-1,len(sample)-1)]
    def fx(s,r,c,expr,value):
        cell=s.cell(r,c);cell.value='='+expr;cache[s.title][cell.coordinate]=value
    def totalrow(s,n,label,first,last,starts=2):
        row(s,n,[label]+[None]*(last-1),2)
        for j in range(first,last+1):
            l=col(j);fx(s,n,j,f'SUM({l}{starts}:{l}{n-1})',sum((D(cache[s.title].get(l+str(i),s.cell(i,j).value)) for i in range(starts,n)),ZERO))
    bundle_cells={}
    for i,values in enumerate(bundle_rows,2):
        kit,component,units,price=values
        row(bundle_sheet,i,values)
        if component:bundle_cells[kit,component]=i
        if price:
            fx(bundle_sheet,i,5,f'C{i}*D{i}',units*price)
            total=sum((D(p)*n for _,n,p in data['bundleRules'][kit]),ZERO)
            if all(p for _,_,p in data['bundleRules'][kit]):
                start=i-next(j for j,part in enumerate(data['bundleRules'][kit]) if part[0]==component)
                stop=start+len(data['bundleRules'][kit])-1
                fx(bundle_sheet,i,6,f'E{i}/SUM(E${start}:E${stop})',units*price/total)
    bundle_sheet['E1']='分摊基数';bundle_sheet['F1']='分摊比例'
    for cell in bundle_sheet['F'][1:]:
        cell.number_format='0.0000%'
    for cell in bundle_sheet['D'][1:]:
        cell.number_format='#,##0.00'
    price_list=wb.create_sheet('折前单价表')
    price_list.append(['产品', '折前价格（USD）', '用途'])
    for item, price in sorted(UNIT_PRICES.items(),key=lambda p:sku_rank(p[0])):
        price_list.append([item, D(price), '单品价 × 每套数量作为分摊基数'])
    for item, price in KIT_PRICES.items():
        price_list.append([item, D(price), '套装标价，实际入账金额取结算单'])
    price_list.append(['满1200get X1', None, '活动说明，赠品以订单明细为准'])
    for c in price_list[1]:
        c._style=copy(bundle_sheet['A1']._style)
    for c in price_list['B'][1:]:
        c.number_format='#,##0.00'
    for letter, width in [('A',24),('B',22),('C',47)]:
        price_list.column_dimensions[letter].width=width
    price_list.freeze_panes='A2'
    bundle_sheet.auto_filter.ref=bundle_sheet.dimensions
    h=len(data['pre'])+1
    for s in (raw,wb['二次整理']):
        if h!=10:
            labels=[c.value for c in s[10]];s.delete_rows(1,10);row(s,h,labels,0)
        for i,values in enumerate(data['pre'],1):row(s,i,values,0)
        s.freeze_panes='A'+str(h+1)
    for i,values in enumerate(data['rawRows'],h+1):row(raw,i,values)
    if data.get('originalCsv'):
        source_csv=wb.create_sheet('交易CSV原文')
        for i,values in enumerate(data['originalCsv'],1):
            for j,v in enumerate(values,1):
                safe_cell(source_csv,i,j,v)
                if i==h:
                    source_csv.cell(i,j)._style=copy(raw.cell(i,j)._style)
                    source_csv.column_dimensions[col(j)].width=max(22,len(v)+3)
        source_csv.freeze_panes=f'A{h+1}'
        source_csv.auto_filter.ref=f'A{h}:{col(source_csv.max_column)}{source_csv.max_row}'
    raw.auto_filter.ref=f'A{h}:AF{raw.max_row}'
    ref=quote_sheetname(raw.title)
    srcmap={i:dict(zip(FIELDS,r)) for i,r in enumerate(data['rawRows'],h+1)}
    lines=[*data['detail'],*data['held']]
    modelset={x['model'] or '未分配' for x in lines}
    models=sorted([*MODELS,*sorted(modelset-set(MODELS)-{'未分配'})],key=sku_rank)+['未分配']
    s=wb['匹配表']
    maps={(r[0],str(r[1] or '')):[r[2],r[3]] for r in profile.get('rules',[])}
    for typ,desc,cat in data['maps']:maps.setdefault((typ,desc or ''),[cat,'本期匹配'])
    for i,((typ,desc),(cat,note)) in enumerate(maps.items(),2):
        row(s,i,[typ,desc,None,cat,note]);fx(s,i,3,f'A{i}&B{i}',typ+desc)
    aliases=dict(profile.get('sku',{}))
    for x in lines:
        sku=x['assigned']
        if sku and x['model'].removeprefix('Vine计划-') not in ('组合金额待分摊','未匹配'):aliases[compact(sku)]=x['model'].removeprefix('Vine计划-')
    for sku,model in {'Musichub1-A-FBM':'C1','Musichub1-A-FBA':'C1','B0HFJ84MG5':'A1','R1&T2-S-FBM':'R1+T2'}.items():aliases.setdefault(sku,model)
    display={compact(value):value for value in profile.get('display',[])}
    display.update({'Musichub1-A-FBM':'Music hub1-A-FBM','Musichub1-A-FBA':'Music hub1-A-FBA'})
    s.cell(1,20,'去空格匹配键');s.cell(1,21,'匹配结果')
    for i,(sku,model) in enumerate(aliases.items(),2):
        s.cell(i,8,display.get(sku,sku));s.cell(i,9,model)
        fx(s,i,20,f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(CLEAN(H{i})," ",""),CHAR(160),""),"　","")',sku)
        fx(s,i,21,f'I{i}',model)
    s.column_dimensions['T'].width=30;s.column_dimensions['U'].width=16
    alias_end=len(aliases)+1
    det=wb['二次整理']; prepared=[]; linegroups=defaultdict(list)
    split_counts=Counter(x['line'] for x in lines if x.get('ratio') is not None)
    for i,x in enumerate(lines,h+1):
        d=dict(zip(FIELDS,x['raw']));orig=srcmap[x['line']];source=x['line']
        model=x['model'] or '未分配';m=x['assigned'] or ''
        row(det,i,[*x['raw'][:5],model,x['cat'],x['raw'][5],x['qty'],*x['raw'][7:],source,x['basis'],x.get('ratio',1),x['originalSku']])
        if m and compact(m) in aliases and not x['vine'] and model==aliases[compact(m)]:
            key=f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(CLEAN(E{i})," ",""),CHAR(160),""),"　","")'
            if compact(d.get('sku'))!=compact(m):
                key='"'+compact(m).replace('"','""')+'"'
            fx(det,i,6,f'IFERROR(VLOOKUP({key},匹配表!$T$2:$U${alias_end},2,FALSE),"未匹配")',model)
        mapped_end=len(maps)+1
        # LOOKUP with two comparisons respects long descriptions and literal wildcard characters.
        fx(det,i,7,f'IFERROR(LOOKUP(2,1/((匹配表!$A$2:$A${mapped_end}=C{i})*(匹配表!$B$2:$B${mapped_end}=H{i})),匹配表!$D$2:$D${mapped_end}),"待匹配")',x['cat'])
        if d['type']=='Order' and x['qty'] is not None and x['shipment']!='补发':
            quantity=f'{ref}!G{source}'
            if (x.get('bundle'),m) in bundle_cells and x.get('units')==bundle_sheet.cell(bundle_cells[x['bundle'],m],3).value:
                quantity+='*组合分摊!C'+str(bundle_cells[x['bundle'],m])
            elif x.get('units'):quantity+='*'+str(x['units'])
            if x['qty']==D(orig['quantity'])*(x.get('units') or 1):fx(det,i,9,quantity,x['qty'])
        elif d['type']=='Refund' and x['qty'] and x['qty']==-abs(D(orig['quantity'])):
            fx(det,i,9,f'-ABS({ref}!G{source})',x['qty'])
        for j,k in enumerate(FIELDS,1):
            out=j if j<=5 else j+2
            if k=='quantity':continue
            if k=='sku' and (x.get('bundle') or d[k]!=orig[k]):continue
            if k=='order id' and d[k]!=orig[k]:continue
            cell=f'{ref}!{col(j)}{source}'
            if k in MONEY:
                if k=='total':
                    fx(det,i,out,f'ROUND(SUM(Q{i}:AE{i}),2)',d[k]);continue
                if x.get('bundle') and x.get('ratio') is not None:
                    prior=linegroups[source]
                    last_component=len(prior)+1==split_counts[source]
                    expr=(cell+'-'+ '-'.join(f'{col(out)}{n}' for n in prior) if last_component else cell+f'*AK{i}')
                    fx(det,i,out,'ROUND('+expr+',2)',d[k] or 0)
                elif not x.get('bundle'):fx(det,i,out,'ROUND('+cell+',2)',d[k] or 0)
            else:fx(det,i,out,f'IF({cell}="","",{cell})',d[k] or '')
        linegroups[source].append(i)
        if x.get('ratio') is not None and (x.get('bundle'),m) in bundle_cells and bundle_sheet.cell(bundle_cells[x['bundle'],m],6).value:
            fx(det,i,37,'组合分摊!F'+str(bundle_cells[x['bundle'],m]),x['ratio'])
        prepared.append((i,x,d,model))
    end=det.max_row;det.auto_filter.ref=f'A{h}:AL{end}'
    fields=data['salesFields']
    row(sales,1,fields,0)
    for i,values in enumerate(data['sales'],2):row(sales,i,values)
    vine=wb['vine计划'];row(vine,1,[*fields,'结算匹配'],0)
    status={(compact(r[2]),compact(r[1])):r[11] for r in data['vine']}
    selected=[(r,status[(compact(r[fields.index('amazon-order-id')]),compact(r[fields.index('sku')]))]) for r in data['sales'] if (compact(r[fields.index('amazon-order-id')]),compact(r[fields.index('sku')])) in status]
    for i,(record,flag) in enumerate(selected,2):row(vine,i,[*record,flag])
    if not selected:row(vine,2,['本期无已识别的 Vine 销售行' if data['hasSales'] else '待补销售订单报告'])
    basis=wb['分摊依据']
    row(basis,2,['价格取自本期「组合分摊」中所有折扣前的单品价格。'])
    row(basis,3,['单品SKU','所有折扣前单价','每套数量','分摊基数','分摊比例','依据'],0)
    for i,k in enumerate(('R1','T2'),4):
        j=bundle_cells.get(('R1&T2-S-FBM',k))
        row(basis,i,[k,None,None,None,None,data['priceSource']])
        if j:
            for target,source in [(2,4),(3,3),(4,5),(5,6)]:
                c=bundle_sheet.cell(j,source)
                if c.value is not None:
                    fx(basis,i,target,'组合分摊!'+c.coordinate,cache[bundle_sheet.title].get(c.coordinate,c.value))
    basis['H1']='适用月份';basis['I1']=month
    row(basis,7,['逐金额列四舍五入到两位小数，最后一行承接尾差。'])
    refund_parts, bridge_row = refund_allocation(data, prepared, srcmap, ref, basis, row, fx)
    visible=wb['费用及收支明细']
    ledger=wb.copy_worksheet(visible);ledger.title='费用计算底表'
    styles[ledger.title]=styles[visible.title]
    visible.delete_cols(8,visible.max_column-7)
    visible.cell(1,8,'科目编码');visible.cell(1,9,'科目名称')
    visible.column_dimensions['H'].width=18;visible.column_dimensions['I'].width=32
    contributions=[]
    sums=defaultdict(lambda:defaultdict(Decimal)); bystate=defaultdict(lambda:defaultdict(Decimal))
    pdfsum=defaultdict(Decimal); directions={}; sku_total=defaultdict(Decimal)
    for n,x,d,model in prepared:
        for k in MONEY[:-1]:
            amount=d[k]
            if not amount:continue
            cat=x['cat'];typ=d['type'];key=classify(cat,typ,k,amount,d['fulfillment'],d['description'],dimensions)
            parts=[(key,amount,None)]
            if key==PENDING_REFUND:
                parts=refund_parts.get(n,parts)
            for key,value,expr in parts:
                pdf_key=key
                if key in (GROSS_REFUND,PENDING_REFUND):
                    channel={'Amazon':'FBA','Seller':'FBM'}.get(d['fulfillment'],'履约渠道待核')
                    key=key.replace('｜','｜'+channel,1)
                label,sub=key.split('｜',1)
                if key not in dimensions and k in ('Regulatory Fee','Tax On Regulatory Fee','shipping credits tax','giftwrap credits tax','promotional rebates tax'):
                    dimensions[key]=[key,label,sub,'税','一、收入端','代收代付','销售税',label,'依原始税费字段和交易方向归集']
                if key not in dimensions and cat=='FBA费用调整-退货损坏赔偿':
                    dimensions[key]=[key,label,sub,'赔偿','七、履约与售后损耗','偶发性','物流赔偿',label,'库存退货损坏赔偿']
                if key=='其他交易费｜净额待核':
                    dimensions[key]=[key,label,sub,'平台费用','五、平台/渠道过路费','待复核','其他交易费',label,'原始交易未提供费用子项']
                if key not in dimensions:
                    known=next((v for v in dimensions.values() if v[1]==label),None)
                    dimensions[key]=[key,label,sub,*((known[3:8]) if known else ['待复核','待复核','待复核','待复核',label]),'本期新增子项']
                group,pdfname,direction=schema['pdf'].get(pdf_key,(None,None,'不适用'))
                if key in ('其他交易费｜净额待核','CSBA客户服务费｜') and k=='other transaction fees':group,pdfname='Expenses','Other transaction fees' if value<0 else 'Other transaction fee refunds'
                if pdf_key==PENDING_REFUND:group,pdfname='Expenses','佣金返还及退款管理费净额待拆'
                if cat=='FBA费用调整-退货损坏赔偿':group,pdfname='Income','FBA inventory credit'
                if k in ('Regulatory Fee','Tax On Regulatory Fee','shipping credits tax','giftwrap credits tax','product sales tax','promotional rebates tax') and typ in ('Order','Refund'):
                    group,pdfname='Tax','Tax refunded' if typ=='Refund' else 'Tax collected'
                if not group:group,pdfname='待核',label
                contributions.append((x,n,d,model,k,key,value,expr,group,pdfname,direction))
                sums[key][model]+=value;bystate[key][d['Transaction Status'] or '状态缺失']+=value
                pdfsum[pdfname]+=value;directions[key]=direction;sku_total[model]+=value
    for i,item in enumerate(dimensions.values(),2):
        for j,val in enumerate(item,11):safe_cell(s,i,j,val)
    s.auto_filter.ref=f'A1:S{s.max_row}'
    lookup=f'匹配表!$K$2:$S${len(dimensions)+1}'
    line_accounts = []
    fee_rows = []
    accounts = profile.get('accounts', {})
    if fee_accounts is not None:
        from fee_accounts import write_expenses
        choices = defaultdict(set)
        for x, n, d, model, field, key, value, expr, group, pdfname, direction in contributions:
            mapped = amazon_fee_account(fee_accounts, key, group, d['description'], platform)
            if mapped and mapped[5] == '底表无匹配' and key in accounts:
                code, name = accounts[key]
                if code and name:
                    mapped = (code, name, platform, '', '', '维护表补充，重分类待确认', '科目映射')
            line_accounts.append(mapped[:2] if mapped else ('', ''))
            if mapped:
                choices[key].add(mapped[:2])
                fee_rows.append((key, -value, currency, d['order id'], f'交易CSV!{x["line"]}', mapped))
        accounts = {key: next(iter(pairs)) if len(pairs) == 1 else ('', '') for key, pairs in choices.items()}
        fee_pending = write_expenses(wb, fee_accounts, fee_rows)
    account_keys=sorted(accounts if fee_accounts is not None else set(sums)|set(accounts))
    account_rows=[[key,*accounts.get(key,('',''))] for key in account_keys]
    account_ws=wb.create_sheet('科目映射')
    write_sheet(account_ws,'科目映射',account_rows)
    for j,header in enumerate(('归集键（会计）','科目编码','科目名称'),23):s.cell(1,j,header)
    account_index={key:i for i,key in enumerate(account_keys,2)}
    for i,values in enumerate(account_rows,2):
        for j,val in enumerate(values,23):safe_cell(s,i,j,val)
    data['maintenance']={'SKU映射':[[display.get(k,k),v] for k,v in sorted(aliases.items())],
                         '科目映射':account_rows,
                         '交易映射':[[t,desc,cat if cat!='待确认' else ''] for (t,desc),(cat,_) in maps.items()],
                         '组合分摊':bundle_rows}
    missing={compact(x['assigned']) for x in lines if x['assigned'] and x['model'].removeprefix('Vine计划-')=='未匹配'}
    for sku in sorted(missing-set(aliases)):data['maintenance']['SKU映射'].append([sku,''])
    allocation_notes=defaultdict(set)
    for r,(x,n,d,model,k,key,v,expr,group,pdfname,direction) in enumerate(contributions,2):
        dim=dimensions[key]
        row(ledger,r,[x['line'],n,d['order id'],x['originalSku'],None,d['Transaction Status'],group,pdfname,None,direction,None,k,x['basis'],x.get('bundle'),None,None,None,None,None,None,key])
        notes=[]
        if k=='selling fees' and n in refund_parts:
            source=refund_parts[n][0][2].split('!')[1][1:]
            if len(refund_parts[n])==3:
                reason='退款费用按月度 PDF 两类目差额和各行待分摊净额占比分摊'
            else:
                reason='整笔退款按已匹配的原销售佣金还原，退款净额减原佣金绝对额计入退款管理费'
            notes.append(f'{reason}，见「分摊依据」第 {source} 行。')
            allocation_notes[key,model].add(reason+'，逐笔依据见「费用计算底表」M 列及「分摊依据」。')
        if x.get('bundle') and x.get('ratio') is not None:
            notes.append(f'组合 {x["bundle"]} 分给 {model}，按拆件基数占比 {x["ratio"]:.4%} 计算，末件承接尾差。原始结算第 {x["line"]} 行，二次整理第 {n} 行。')
            allocation_notes[key,model].add('含组合商品分摊，按拆件基数占比分配，末件承接尾差。原始行号、比例和归属见「费用计算底表」A、E、M 列及「二次整理」AK 列。')
        if notes:
            ledger.cell(r,13).value='；'.join(filter(None,[str(x['basis'] or ''),*notes]))
        if not expr and key.split('｜')[0]==x['cat'] and x['cat']!='订单':
            sub=key.split('｜',1)[1]
            suffix=f'&"｜"&二次整理!G{n}' if sub==x['cat'] else '&"｜'+sub.replace('"','""')+'"'
            fx(ledger,r,21,f'二次整理!G{n}'+suffix,key)
        fx(ledger,r,5,f'二次整理!F{n}',model)
        fx(ledger,r,11,'ROUND('+(expr or '二次整理!'+col(FIELDS.index(k)+3)+str(n))+',2)',v)
        for pos,di in [(9,1),(15,3),(16,4),(17,5),(18,6),(19,7),(20,2)]:
            fx(ledger,r,pos,f'VLOOKUP(U{r},{lookup},{di+1},FALSE)',dim[di] or 0)
        for j,val in enumerate([x['line'],n,d['order id'],x['originalSku'],model,d['Transaction Status'],group],1):
            letter=col(j)
            fx(visible,r,j,f'IF(费用计算底表!{letter}{r}="","",费用计算底表!{letter}{r})',val or '')
        if fee_accounts is not None:
            for j, val in zip((8, 9), line_accounts[r-2]):
                safe_cell(visible, r, j, val)
        else:
            for j,letter,val in zip((8,9),'BC',accounts.get(key,('',''))):
                addr=f'科目映射!{letter}{account_index[key]}'
                fx(visible,r,j,f'IF({addr}="","",{addr})',val)
    last=ledger.max_row;ledger.auto_filter.ref=f'A1:U{last}'
    visible.auto_filter.ref=f'A1:I{last}'
    amt=f'费用计算底表!$K$2:$K${last}'
    keyrange=f'费用计算底表!$U$2:$U${last}'
    modelrange=f'费用计算底表!$E$2:$E${last}'
    state_range=f'费用计算底表!$F$2:$F${last}'
    summary=wb['汇总'];states=['Released','Deferred',*sorted({state for a in bystate.values() for state in a}-{'Released','Deferred'})]
    row(summary,1,['明细科目','业务子项','全量'+currency,*states],0)
    for i,(key,per) in enumerate(bystate.items(),2):
        row(summary,i,[*key.split('｜'),None,*([None]*len(states))])
        match=f'{keyrange},A{i}&"｜"&B{i}'
        fx(summary,i,3,f'SUMIFS({amt},{match})',sum(per.values()))
        for j,state in enumerate(states,4):fx(summary,i,j,f'SUMIFS({amt},{match},{state_range},{col(j)}$1)',per[state])
    rr=summary.max_row+1;totalrow(summary,rr,'合计（含平台打款）',3,3+len(states))
    row(summary,rr+1,['原始结算合计']);fx(summary,rr+1,3,f'SUM({ref}!AD{h+1}:AD{raw.max_row})',data['totals'][0])
    row(summary,rr+2,['差额']);fx(summary,rr+2,3,f'ROUND(C{rr}-C{rr+1},2)',sum(sku_total.values())-data['totals'][0])
    matrix=wb['费用按SKU汇总'];freight=wb['运输费汇总']
    total_label='合计' if site=='US' else '合计'+currency
    row(matrix,1,[*list(next(matrix.values))[:7],*models,total_label],0)
    row(freight,1,['明细科目','业务子项','运输方向',*models,'合计'],0)
    def amounts(ws,r,start,key):
        criterion='"'+key.replace('"','""')+'"'
        for j,model in enumerate(models,start):
            fx(ws,r,j,f'SUMIFS({amt},{keyrange},{criterion},{modelrange},{col(j)}$1)',sums[key][model])
        final=start+len(models)
        fx(ws,r,final,f'SUM({col(start)}{r}:{col(final-1)}{r})',sum(sums[key].values()))
    ordered=[k for k in schema['matrix_order'] if k in dimensions]
    for key in dimensions:
        if key in ordered:continue
        related=[i for i,k in enumerate(ordered) if dimensions[k][1]==dimensions[key][1]]
        if not related:related=[i for i,k in enumerate(ordered) if dimensions[k][3]==dimensions[key][3]]
        ordered.insert(related[-1]+1 if related else len(ordered),key)
    for i,key in enumerate(ordered,2):
        dim=dimensions[key];row(matrix,i,[None]*(len(models)+8))
        for j,di in enumerate((3,4,5,6,7,1,2),1):
            fx(matrix,i,j,'VLOOKUP("'+key.replace('"','""')+f'",{lookup},{di+1},FALSE)',dim[di] or '')
        amounts(matrix,i,8,key)
        for j,model in enumerate(models,8):
            notes=allocation_notes.get((key,model))
            if notes:
                comment=Comment(f'{model} · {key.replace("｜"," / ")}。'+' '.join(sorted(notes)),'月结程序')
                comment.width=345;comment.height=125
                matrix.cell(i,j).comment=comment
        direction=directions.get(key,schema['pdf'].get(key,[None,None,'不适用'])[2])
        if direction!='不适用':
            r=freight.max_row+1;row(freight,r,[dim[1],dim[2],direction,*([None]*(len(models)+1))]);amounts(freight,r,4,key)
    for ws,start in [(matrix,8),(freight,4)]:
        for j in range(start,start+len(models)+1):ws.column_dimensions[col(j)].width=18
    # Build the native pivot from numeric source cells before restoring the source formulas.
    matrix_formulas=[(c,c.value) for cells in matrix.iter_rows(min_row=2) for c in cells if c.data_type=='f']
    for c,_ in matrix_formulas:c.value=cache[matrix.title][c.coordinate]
    native=wb['Sheet1']
    pivot(wb,native,'费用按 SKU 查询',matrix,['价值链细分节点','标准费用大类','平台原始费用类型','业务子项'],models+[total_label],cache_id=1200)
    for c,expr in matrix_formulas:c.value=expr
    totalrow(matrix,matrix.max_row+1,'合计（含平台打款）',8,8+len(models))
    matrix.auto_filter.ref=f'A1:{col(8+len(models))}{matrix.max_row-1}'
    if abs(sum(sku_total.values())-data['totals'][0])>Decimal('.001'):raise ArithmeticError('费用矩阵与交易 CSV 合计不符')
    income=wb['收入确认底稿']
    active_models=[m for m in models if m in MODELS or any(x[3]==m and x[1]['cat']=='订单' for x in prepared)]
    for scope in ['全量',*states]:
        top=income.max_row+1
        for model in active_models:
            r=income.max_row+1;row(income,r,[model,scope,*([None]*27)])
            group=[(x,d) for _,x,d,m in prepared if m==model and x['cat']=='订单' and (scope=='全量' or d['Transaction Status']==scope)]
            def sm(k):return sum((D(d[k]) for _,d in group),ZERO)
            q=sum((D(x['qty']) for x,d in group),ZERO)
            prod=sm('product sales');promo=sm('promotional rebates');ship=sm('shipping credits');gift=sm('gift wrap credits')
            taxes=[sm(k) for k in ['product sales tax','shipping credits tax','giftwrap credits tax','promotional rebates tax','Regulatory Fee','Tax On Regulatory Fee']]
            collected=sum(taxes[:4])+taxes[5];withheld=sm('marketplace withheld tax')
            netincome=prod+promo+ship+gift
            amounts4=[sm(k) for k in ('selling fees','fba fees','other transaction fees','other')]
            calc=netincome+taxes[4]+collected+withheld+sum(amounts4)
            result=[q,prod,promo,prod+promo,ship,gift,netincome,*taxes,collected,withheld,collected+withheld,*amounts4,calc,sm('total'),calc-sm('total')]
            result.extend(sum((D(d[k]) for _,d in group if d['type']==kind),ZERO) for k in ['shipping credits','gift wrap credits'] for kind in ('Order','Refund'))
            idx=0 if scope=='全量' else 1;origin=2 if idx==0 else 9
            for j,(exp,num) in enumerate(zip(schema['income_formulas'][idx],result),3):
                exp=Translator(exp,origin=f'{col(j)}{origin}').translate_formula(f'{col(j)}{r}')
                exp=exp.replace('$192','$'+str(end)).replace('$11:','$'+str(h+1)+':')
                fx(income,r,j,exp[1:],num)
        r=income.max_row+1;totalrow(income,r,'合计',3,29,top);income.cell(r,2,scope)
    checks=wb['分摊核对']
    for r,(source,d) in enumerate(srcmap.items(),2):
        grouped=linegroups[source];row(checks,r,[source,d['order id'],d['sku'],None,*([None]*len(MONEY))])
        bound=f'二次整理!$AI${h+1}:$AI${end}'
        fx(checks,r,4,f'COUNTIF({bound},A{r})',len(grouped))
        for j,k in enumerate(MONEY,5):
            c=col(FIELDS.index(k)+3);original=col(FIELDS.index(k)+1)
            delta=sum((D(prepared[n-h-1][2][k]) for n in grouped),ZERO)-D(d[k])
            if delta:raise ArithmeticError(f'原始交易第 {source} 行 {k} 分摊差额 {delta}')
            fx(checks,r,j,f'ROUND(SUMIF({bound},A{r},二次整理!${c}${h+1}:${c}${end})-{ref}!{original}{source},2)',delta)
    pdf=wb['PDF逐项核对'];unresolved=[]
    taxnames={'Product, shipping, gift wrap taxes and regulatory fee collected':'Tax collected','Product, shipping, gift wrap taxes and regulatory fee refunded':'Tax refunded','Amazon Obligated Tax and Regulatory Fee Withheld':'Tax withheld'}
    if bridge_row:
        pdf.cell(1,6,'分摊备注')._style=copy(pdf.cell(1,5)._style)
        pdf.column_dimensions['F'].width=88
    from pdf_browser import MX_TAX, LAYOUT
    labels=set(MX_TAX).union(*(items for _,_,_,items in LAYOUT))
    shown=set()
    for record in data['pdfLines']:
        group,name,_,_,control,*_=record
        if group not in ('Income','Expenses','Tax','Transfers'):continue
        if name not in labels:continue
        label=taxnames.get(name,name);shown.add(label)
        actual=pdfsum[label]
        if not actual and control==0 and not (bridge_row and name in REFUND_PDF):continue
        r=pdf.max_row+1;row(pdf,r,[group,label,control,None,None])
        fx(pdf,r,4,f'SUMIFS({amt},费用计算底表!$H$2:$H${last},B{r})',actual)
        if bridge_row and name in REFUND_PDF:
            b=bridge_row+1+REFUND_PDF.index(name)
            known=D(cache[basis.title][f'C{b}'])
            amount=actual-known
            note=f'原已归集 {known:,.2f}，本次分摊 {amount:+,.2f}，分摊后 {actual:,.2f}。见「分摊依据」第 {b} 行。'
            fx(pdf,r,6,f'"原已归集 "&TEXT(分摊依据!C{b},"#,##0.00")&"，本次分摊 "&TEXT(D{r}-分摊依据!C{b},"+#,##0.00;-#,##0.00;0.00")&"，分摊后 "&TEXT(D{r},"#,##0.00")&"。见「分摊依据」第 {b} 行。"',note)
        if control is not None:
            diff=actual-D(control);fx(pdf,r,5,f'ROUND(D{r}-C{r},2)',diff)
            if diff:unresolved.append((label,diff))
        else:unresolved.append((label,'PDF 未识别'))
    for label,value in pdfsum.items():
        if label not in shown and (value or (bridge_row and label=='佣金返还及退款管理费净额待拆')):
            r=pdf.max_row+1;row(pdf,r,['待核',label,None,None,None])
            fx(pdf,r,4,f'SUMIFS({amt},费用计算底表!$H$2:$H${last},B{r})',value)
            if bridge_row and label=='佣金返还及退款管理费净额待拆':
                pdf.cell(r,6,'此行显示分摊后的余额。两项类目差额与原待摊净额不符时保留待摊。')
            if value:unresolved.append((label,value))
    if pdf.max_row>1:
        r=pdf.max_row+1;totalrow(pdf,r,'合计',3,4)
        if data['pdfLines']:fx(pdf,r,5,f'ROUND(D{r}-C{r},2)',cache[pdf.title]['D'+str(r)]-cache[pdf.title]['C'+str(r)])
    notes=wb['处理说明'];row(notes,1,[site+' '+month+' 月结处理说明（'+currency+'）'],0)
    for r,msg in enumerate([
        '底稿版式及费用归集沿用十月模板。结算来源 '+data['csvName'],
        '购买时间按美国太平洋时间核对月份。销售订单资料：'+str(data['salesName'] or '未提供'),
        'SKU 匹配时移除空白字符。原始 SKU 保留在原始结算和二次整理 AL 列。',
        '清算费用按 ASIN 匹配，普通 SonicGlass 销售 SKU 沿用匹配表简称。',
        '组合按美区折前单价乘数量计算比例，不做汇兑，逐金额列保留两位小数，末件承接尾差。套装标价见「折前单价表」。',
        '费用按SKU汇总列出全部收支、税费及平台打款。无订单或 SKU 依据的公共费用列入未分配。',
        f'原始交易 {len(srcmap)} 行，拆分后 {len(prepared)} 行。结算净额 {data["totals"][0]:,.2f} {currency}。分摊核对逐字段差额均为零。',
        *(['退款费用按本月 PDF 的佣金返还、退款管理费分别减去已归集额。两项差额与待摊净额相等时，按各退款行净额占比分摊；逐行金额为月度分摊结果，见「分摊依据」。'] if bridge_row else []),
        *[f'{k}（{v} {currency}）需复核，见 PDF逐项核对。' for k,v in unresolved],
    ],2):row(notes,r,[msg])
    # Write the audit tabs once, directly from the prepared data.
    for name, records, headers, widths in (
        ('售后月度核对', data['after']['summary'],
         ['原订单号', '卖家 SKU', '原销售渠道', '本月货款状态', 'FBM申请件', '平台送达件', 'FBA实收件', '谷仓实收件', '商品退款笔数', '仅费用退款笔数', '买家口径重算 USD', '退款卖家净扣 USD', '保障索赔净变动 USD', '库存赔付净变动 USD', '其他月份的实物或申请记录', '关联补发凭据（跨期参考）', '历史订单页退款 USD（整单）', '历史复核说明（跨期参考）'],
         [31, 28, 19, 38, 17, 17, 17, 17, 18, 18, 23, 23, 23, 23, 48, 50, 29, 90]),
        ('售后实物与申请', data['after']['events'],
         ['事件日期', '原订单号', '卖家 SKU', '事件', '件数', '申请表列示退款 USD', 'RMA / LPN / 谷仓单 / 运单', '证据来源', '原因、仓况或核对依据'],
         [19, 31, 28, 18, 15, 26, 34, 32, 80]),
        ('退款与索赔逐笔', data['after']['money'],
         ['结算CSV源行', '入账时间', '原订单号', '卖家 SKU', '结算编号', '状态', '款项性质', '商品额（带符号）', '优惠前含税含运费冲减', '含税促销回冲', '买家口径重算 USD', '退款卖家净扣 USD', '原始余额变动 USD'],
         [16, 30, 31, 28, 22, 18, 22, 24, 28, 21, 24, 24, 24]),
        ('订单号与发货匹配', data['matchAudit'],
         ['来源', '来源行号', '原始单号 / 参考号', '来源 SKU / 商品编码', '归并订单号', '发货类型', '匹配的销售 SKU', '匹配结果', '来源数量', '谷仓是否退货', '拆出组件', '组件实发件数'],
         [24, 15, 36, 30, 32, 22, 30, 24, 16, 18, 20, 20]),
        ('历史流水核对', data['comparison'],
         ['核对结果', '月报源行', '历史源行', '入账时间', '交易类型', '订单号 / 参考号', 'SKU', '结算净额 USD', '月报状态', '历史状态', '月报结算编号', '历史结算编号', '月报释放日期', '历史释放日期'],
         [32, 16, 16, 32, 24, 30, 29, 20, 18, 18, 22, 22, 26, 26]),
        ('销售订单拆件', data['splitSales'],
         ['销售来源行', '原订单号', '归并订单号', '发货类型', '商品状态', '原 SKU', '原行购买数量（套/包）', '组件 SKU', '每套件数', '组件实物数量', '来源月份'],
         [16, 30, 30, 20, 20, 26, 26, 20, 16, 20, 18]),
    ):
        if not records and name in ('订单号与发货匹配','历史流水核对','销售订单拆件'):
            continue
        ws=wb.create_sheet(name)
        ws.append([label.replace('USD',currency) for label in headers])
        for j,width in enumerate(widths,1):
            ws.column_dimensions[col(j)].width=width
        for i,values in enumerate(records,2):
            for j,value in enumerate(values,1):
                if value is not None:
                    safe_cell(ws,i,j,float(value) if isinstance(value,Decimal) else value)
        ws.freeze_panes='A2'
    control=matrix.cell(matrix.max_row,8+len(models)).coordinate
    rules=[('结算净额',data['csvName']+' · total','全量行逐笔求和，含平台打款，以费用矩阵右下角核对。',data['totals'][0],currency,matrix.title+'!'+control),
           ('SKU 匹配','匹配表 H:I、原始结算 sku','去空格后精确匹配，清算 ASIN 单独区分。','',None,'匹配表!H1'),
           ('组合分摊','组合分摊 C:F、原始结算所有金额列','按各组件单价乘件数的比例分摊，末行承接尾差。逐行逐金额核对。',None,None,'分摊核对!A1')]
    if bridge_row:
        rules.append(('退款费用差额分摊','PDF逐项核对 C 列、分摊依据逐笔原佣金、二次整理 AB 列',
                      '按月用 PDF 两个类目各减已归集金额。两项差额之和等于待拆净额时，按各行净额占比拆分佣金返还，退款管理费取该行余数。订单行是分摊结果。差额不符则保留待分摊。',
                      None,currency,f'分摊依据!A{bridge_row}'))
    cleanrow=next((i for i,item in enumerate(ordered,2) if item=='清算费用｜'),None)
    if cleanrow and 'A1' in models:
        addr=col(8+models.index('A1'))+str(cleanrow)
        rules.append(('A1 清算费用','费用计算底表 K（金額）、U（归集键）、E（商品简称）',
                      'SUMIFS 按归集键“清算费用｜”和本列 SKU 加总明细 K 列。每笔 K 列引用二次整理金额，二次整理再引用原始结算。',
                      sums['清算费用｜']['A1'],currency,'费用按SKU汇总!'+addr))
    problems=[(kind,key,msg,None,None,'按来源单据核对',notes.title+'!A1') for kind,line,key,msg in data['notes'] if kind in ('待核对','待补资料') and (site!='US' or not ('PDF' in str(key) or str(key)==str(data['pdfName'])))]
    missing_accounts=sum(not code or not name for _,code,name in account_rows)
    if fee_accounts is not None and fee_pending:
        problems.append(('会计科目映射','科目编码及名称',f'{fee_pending} 类项目待确认。',None,None,'核对销售费用科目底表 D/E/AA/AB/AC','费用科目汇总!A1'))
    if fee_accounts is None and missing_accounts:
        problems.append(('会计科目映射','科目编码及名称',f'{missing_accounts} 个本期归集键待维护。',None,None,'下载并回传维护表','科目映射!A1'))
    problems.extend(('PDF核对',label,'PDF项目与可归类的交易金额需核实。',value,currency,'核对退款佣金、拆分及原始PDF。','PDF逐项核对!A1') for label,value in unresolved)
    if not data['pdfLines']:problems.append(('PDF核对',data['pdfName'],'缺少可比 PDF 项目。',None,None,'查看原 PDF','PDF逐项核对!A1'))
    front(wb,f'Amazon（{site}） · {month} {currency}',rules,problems)
    wb.active=wb.index(matrix)
    for ws in wb:ws.sheet_view.tabSelected=(ws==matrix)
    dest=Path(dest);stage=dest.with_name('amazon-template-stage.xlsx')
    wb.save(stage)
    try:cache_sheets(stage,dest,wb,cache)
    finally:stage.unlink(missing_ok=True)
    return len(problems)
