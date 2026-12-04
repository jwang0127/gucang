"""Write the Amazon base sheets using the October settlement layout."""
from collections import defaultdict
from copy import copy
from decimal import Decimal
from pathlib import Path
import json
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as col, quote_sheetname
from amazon import FIELDS, MONEY, ZERO, MONTHS
from sop import compact
from tiktok import safe_cell, cache_sheets
from browser_jobs import pivot
from workbook_notes import front

HERE=Path(__file__).parent
D=lambda v: Decimal(str(v or 0))
MODELS=['A2','C1','R1','T2','S1','X1']


def classify(cat,typ,field,value,channel,description,dimensions):
    if typ in ('Order','Refund'):
        ref=typ=='Refund'
        if field=='product sales':
            label='收入-'+('FBA' if channel=='Amazon' else 'FBM')+'-'+('商品退款' if ref else '商品销售')
        elif field=='selling fees':
            return '销售费用｜'+('佣金返还净额待拆' if ref else 'FBA销售佣金' if channel=='Amazon' else 'FBM销售佣金')
        elif field=='fba fees':return 'FBA配送处理费｜'+('正向配送' if value<0 else '正向配送费用退回')
        elif field=='other transaction fees':return '其他交易费｜净额待核'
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
    return cat+'｜'+(cat if cat+'｜'+cat in dimensions and cat+'｜' not in dimensions else '')


def write(data,dest,extra=None):
    wb=load_workbook(HERE/'amazon-base.xlsx')
    schema=json.loads((HERE/'amazon-schema.json').read_text('utf8'))
    profile=data.get('templateProfile',{})
    dimensions={r[0]:list(r) for r in [*schema['dimensions'],*profile.get('dimensions',[])]}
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
    h=len(data['pre'])+1
    for s in (raw,wb['二次整理']):
        if h!=10:
            labels=[c.value for c in s[10]];s.delete_rows(1,10);row(s,h,labels,0)
        for i,values in enumerate(data['pre'],1):row(s,i,values,0)
        s.freeze_panes='A'+str(h+1)
    for i,values in enumerate(data['rawRows'],h+1):row(raw,i,values)
    raw.auto_filter.ref=f'A{h}:AF{raw.max_row}'
    ref=quote_sheetname(raw.title)
    srcmap={i:dict(zip(FIELDS,r)) for i,r in enumerate(data['rawRows'],h+1)}
    lines=[*data['detail'],*data['held']]
    modelset={x['model'] or '未分配' for x in lines}
    models=[*MODELS,*sorted(modelset-set(MODELS)-{'未分配'}),'未分配']
    s=wb['匹配表']
    maps={(r[0],str(r[1] or '')):[r[2],r[3]] for r in profile.get('rules',[])}
    for typ,desc,cat in data['maps']:maps.setdefault((typ,desc or ''),[cat,'本期匹配'])
    for i,((typ,desc),(cat,note)) in enumerate(maps.items(),2):
        row(s,i,[typ,desc,None,cat,note]);fx(s,i,3,f'A{i}&B{i}',typ+desc)
    aliases=dict(profile.get('sku',{}))
    for x in lines:
        sku=x['assigned']
        if sku and x['model'] not in ('组合金额待分摊','未匹配'):aliases[compact(sku)]=x['model'].removeprefix('Vine计划-')
    aliases.update({'Musichub1-A-FBM':'C1','Musichub1-A-FBA':'C1','B0HFJ84MG5':'A1','R1&T2-S-FBM':'R1+T2'})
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
            if x.get('bundle') and m in ('R1','T2'):quantity+='*分摊依据!C'+('4' if m=='R1' else '5')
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
                    expr=(cell+'-'+ '-'.join(f'{col(out)}{n}' for n in prior) if prior else cell+f'*AK{i}')
                    fx(det,i,out,'ROUND('+expr+',2)',d[k] or 0)
                elif not x.get('bundle'):fx(det,i,out,'ROUND('+cell+',2)',d[k] or 0)
            else:fx(det,i,out,f'IF({cell}="","",{cell})',d[k] or '')
        linegroups[source].append(i)
        if x.get('ratio') is not None and x['assigned'] in ('R1','T2'):
            fx(det,i,37,'分摊依据!E'+('4' if x['assigned']=='R1' else '5'),x['ratio'])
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
    basis=wb['分摊依据'];price_profile=data.get('allocationProfile') or profile;prices=price_profile.get('prices',{})
    row(basis,2,['每套 R1、T2 各 1 件，按折扣前单品价格分摊。'])
    row(basis,3,['单品SKU','折扣前单价','每套数量','分摊基数','分摊比例','依据'],0)
    for i,k in enumerate(('R1','T2'),4):
        v=D(prices[k]) if k in prices else None
        row(basis,i,[k,v,1,None,None,price_profile.get('name','待补模板价格')])
        if v and len(prices)==2:
            fx(basis,i,4,f'B{i}*C{i}',v);fx(basis,i,5,f'D{i}/SUM($D$4:$D$5)',v/sum(map(D,prices.values())))
    if prices:
        for i,model in enumerate(('R1','T2'),4):
            # A local source cell is preferable when the base price can be verified in this month's sales report.
            if not all(k in fields for k in ('sku','item-price','quantity','currency','item-status')):continue
            hits=[j for j,record in enumerate(data['sales'],2)
                  if data['sku'].get(compact(record[fields.index('sku')]))==model and
                  record[fields.index('currency')]=='USD' and record[fields.index('item-status')]=='Shipped' and
                  D(record[fields.index('quantity')])==1 and D(record[fields.index('item-price')])==D(prices[model])]
            if hits:
                cell=col(fields.index('item-price')+1)+str(hits[0])
                fx(basis,i,2,quote_sheetname(sales.title)+'!'+cell,D(prices[model]))
                basis.cell(i,6).value=price_profile.get('name','')+'；本期同价销售订单 '+cell
    row(basis,7,['逐金额列四舍五入到美分，最后一行承接尾差。'])
    # A full refund can be split only when the single original sale and commission are documented.
    originals=defaultdict(list)
    for d in [*srcmap.values(),*data.get('priorSales',[])]:
        if d['type']=='Order':originals[d['order id'],compact(d['sku'])].append(d)
    refunds=defaultdict(int)
    for d in srcmap.values():
        if d['type']=='Refund' and d['selling fees']:refunds[d['order id'],compact(d['sku'])]+=1
    ledger=wb['费用及收支明细']; contributions=[]; refunds_used=[]
    sums=defaultdict(lambda:defaultdict(Decimal)); bystate=defaultdict(lambda:defaultdict(Decimal))
    pdfsum=defaultdict(Decimal); directions={}; sku_total=defaultdict(Decimal)
    for n,x,d,model in prepared:
        for k in MONEY[:-1]:
            amount=d[k]
            if not amount:continue
            cat=x['cat'];typ=d['type'];key=classify(cat,typ,k,amount,d['fulfillment'],d['description'],dimensions)
            parts=[(key,amount,None)]
            pair=(d['order id'],compact(x['originalSku']))
            if key=='销售费用｜佣金返还净额待拆' and refunds[pair]==1 and len(originals[pair])==1:
                sale=originals[pair][0];fee=-D(sale['selling fees'])
                if fee>=amount>0 and -D(d['product sales'])==D(sale['product sales'])>0 and abs(D(d['quantity']))==D(sale['quantity']):
                    evidence_row=10+len(refunds_used);refunds_used.append((d['order id'],fee,sale.get('_source','本期交易 CSV')))
                    parts=[('销售费用｜销售佣金返还',fee,f'分摊依据!B{evidence_row}')]
                    if fee!=amount:parts.append(('退款管理费｜退款管理费',amount-fee,f'二次整理!AB{n}-分摊依据!B{evidence_row}'))
            for key,value,expr in parts:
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
                group,pdfname,direction=schema['pdf'].get(key,(None,None,'不适用'))
                if key=='其他交易费｜净额待核':group,pdfname='Expenses','Other transaction fees' if value<0 else 'Other transaction fee refunds'
                if key=='销售费用｜佣金返还净额待拆':group,pdfname='Expenses','佣金返还及退款管理费净额待拆'
                if cat=='FBA费用调整-退货损坏赔偿':group,pdfname='Income','FBA inventory credit'
                if k in ('Regulatory Fee','Tax On Regulatory Fee','shipping credits tax','giftwrap credits tax','product sales tax','promotional rebates tax') and typ in ('Order','Refund'):
                    group,pdfname='Tax','Tax refunded' if typ=='Refund' else 'Tax collected'
                if not group:group,pdfname='待核',label
                contributions.append((x,n,d,model,k,key,value,expr,group,pdfname,direction))
                sums[key][model]+=value;bystate[key][d['Transaction Status'] or '状态缺失']+=value
                pdfsum[pdfname]+=value;directions[key]=direction;sku_total[model]+=value
    row(basis,9,['退款订单','原销售佣金绝对额','依据'],0)
    for i,record in enumerate(refunds_used,10):row(basis,i,record)
    for i,item in enumerate(dimensions.values(),2):
        for j,val in enumerate(item,11):safe_cell(s,i,j,val)
    s.auto_filter.ref=f'A1:S{s.max_row}'
    lookup=f'匹配表!$K$2:$S${len(dimensions)+1}'
    for r,(x,n,d,model,k,key,v,expr,group,pdfname,direction) in enumerate(contributions,2):
        dim=dimensions[key]
        row(ledger,r,[x['line'],n,d['order id'],x['originalSku'],None,d['Transaction Status'],group,pdfname,None,direction,None,k,x['basis'],x.get('bundle'),None,None,None,None,None,None,key])
        if not expr and key.split('｜')[0]==x['cat'] and x['cat']!='订单':
            sub=key.split('｜',1)[1]
            suffix=f'&"｜"&二次整理!G{n}' if sub==x['cat'] else '&"｜'+sub.replace('"','""')+'"'
            fx(ledger,r,21,f'二次整理!G{n}'+suffix,key)
        fx(ledger,r,5,f'二次整理!F{n}',model)
        fx(ledger,r,11,'ROUND('+(expr or '二次整理!'+col(FIELDS.index(k)+3)+str(n))+',2)',v)
        for pos,di in [(9,1),(15,3),(16,4),(17,5),(18,6),(19,7),(20,2)]:
            fx(ledger,r,pos,f'VLOOKUP(U{r},{lookup},{di+1},FALSE)',dim[di] or 0)
    last=ledger.max_row;ledger.auto_filter.ref=f'A1:U{last}'
    amt=f'费用及收支明细!$K$2:$K${last}'
    keyrange=f'费用及收支明细!$U$2:$U${last}'
    modelrange=f'费用及收支明细!$E$2:$E${last}'
    state_range=f'费用及收支明细!$F$2:$F${last}'
    summary=wb['汇总'];states=['Released','Deferred',*sorted({state for a in bystate.values() for state in a}-{'Released','Deferred'})]
    row(summary,1,['明细科目','业务子项','全量USD',*states],0)
    for i,(key,per) in enumerate(bystate.items(),2):
        row(summary,i,[*key.split('｜'),None,*([None]*len(states))])
        match=f'{keyrange},A{i}&"｜"&B{i}'
        fx(summary,i,3,f'SUMIFS({amt},{match})',sum(per.values()))
        for j,state in enumerate(states,4):fx(summary,i,j,f'SUMIFS({amt},{match},{state_range},{col(j)}$1)',per[state])
    rr=summary.max_row+1;totalrow(summary,rr,'合计（含平台打款）',3,3+len(states))
    row(summary,rr+1,['原始结算合计']);fx(summary,rr+1,3,f'SUM({ref}!AD{h+1}:AD{raw.max_row})',data['totals'][0])
    row(summary,rr+2,['差额']);fx(summary,rr+2,3,f'ROUND(C{rr}-C{rr+1},2)',sum(sku_total.values())-data['totals'][0])
    matrix=wb['费用按SKU汇总'];freight=wb['运输费汇总']
    row(matrix,1,[*list(next(matrix.values))[:7],*models,'合计'],0)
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
        direction=directions.get(key,schema['pdf'].get(key,[None,None,'不适用'])[2])
        if direction!='不适用':
            r=freight.max_row+1;row(freight,r,[dim[1],dim[2],direction,*([None]*(len(models)+1))]);amounts(freight,r,4,key)
    for ws,start in [(matrix,8),(freight,4)]:
        for j in range(start,start+len(models)+1):ws.column_dimensions[col(j)].width=18
    # Build the native pivot from numeric source cells before restoring the source formulas.
    matrix_formulas=[(c,c.value) for cells in matrix.iter_rows(min_row=2) for c in cells if c.data_type=='f']
    for c,_ in matrix_formulas:c.value=cache[matrix.title][c.coordinate]
    native=wb['Sheet1']
    pivot(wb,native,'费用按 SKU 查询',matrix,['价值链细分节点','标准费用大类','平台原始费用类型','业务子项'],models+['合计'],cache_id=1200)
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
    shown=set()
    for record in data['pdfLines']:
        group,name,_,_,control,*_=record
        if group not in ('Income','Expenses','Tax','Transfers'):continue
        if name.startswith('已识别') or name in ('项目合计','合计') or name not in [x for _,_,_,items in __import__('pdf_fields').LAYOUT for x in items]:continue
        label=taxnames.get(name,name);shown.add(label)
        actual=pdfsum[label]
        if not actual and not control:continue
        r=pdf.max_row+1;row(pdf,r,[group,label,control,None,None])
        fx(pdf,r,4,f'SUMIFS({amt},费用及收支明细!$H$2:$H${last},B{r})',actual)
        if control is not None:
            diff=actual-D(control);fx(pdf,r,5,f'ROUND(D{r}-C{r},2)',diff)
            if diff:unresolved.append((label,diff))
    for label,value in pdfsum.items():
        if value and label not in shown:
            r=pdf.max_row+1;row(pdf,r,['待核',label,None,None,None])
            fx(pdf,r,4,f'SUMIFS({amt},费用及收支明细!$H$2:$H${last},B{r})',value)
            unresolved.append((label,value))
    if pdf.max_row>1:
        r=pdf.max_row+1;totalrow(pdf,r,'合计',3,4)
        if data['pdfLines']:fx(pdf,r,5,f'ROUND(D{r}-C{r},2)',cache[pdf.title]['D'+str(r)]-cache[pdf.title]['C'+str(r)])
    notes=wb['处理说明'];row(notes,1,[month+' 月结处理说明'],0)
    for r,msg in enumerate([
        '底稿版式及费用归集沿用十月模板。结算来源 '+data['csvName'],
        '购买时间按美国太平洋时间核对月份。销售订单资料：'+str(data['salesName'] or '未提供'),
        'SKU 匹配时移除空白字符。原始 SKU 保留在原始结算和二次整理 AL 列。',
        'B0HFJ84MG5 清算费用归 A1。普通 SonicGlass 销售 SKU 沿用匹配表简称。',
        'R1&T2-S-FBM 每套拆成 R1、T2 各一行。逐金额列按分摊依据比例取整到美分，末行承接尾差。',
        '费用按SKU汇总列出全部收支、税费及平台打款。无订单或 SKU 依据的公共费用列入未分配。',
        f'原始交易 {len(srcmap)} 行，拆分后 {len(prepared)} 行。结算净额 {data["totals"][0]:,.2f} USD。分摊核对逐字段差额均为零。',
        *[f'{k}（{v} USD）需复核，见 PDF逐项核对。' for k,v in unresolved],
    ],2):row(notes,r,[msg])
    for name in ('售后月度核对','售后实物与申请','退款与索赔逐笔','订单号与发货匹配','历史流水核对','销售订单拆件'):
        if extra is None or name not in extra:continue
        orig=extra[name];ws=wb.create_sheet(name)
        for vals in orig.values:ws.append(vals)
        for k,dim in orig.column_dimensions.items():ws.column_dimensions[k].width=dim.width
        ws.freeze_panes='A2'
    control=matrix.cell(matrix.max_row,8+len(models)).coordinate
    rules=[('结算净额',data['csvName']+' · total','全量行逐笔求和，含平台打款，以费用矩阵右下角核对。',data['totals'][0],'USD',matrix.title+'!'+control),
           ('SKU 匹配','匹配表 H:I、原始结算 sku','去空格后精确匹配，清算 ASIN 单独区分。','',None,'匹配表!H1'),
           ('组合分摊','分摊依据 B4:B5、原始结算所有金额列','R1 与 T2 各一件，按参考单价分摊，末行承接尾差。逐行逐金额核对。',None,None,'分摊核对!A1')]
    cleanrow=next((i for i,item in enumerate(ordered,2) if item=='清算费用｜'),None)
    if cleanrow and 'A1' in models:
        addr=col(8+models.index('A1'))+str(cleanrow)
        rules.append(('A1 清算费用','费用及收支明细 K（金額）、U（归集键）、E（商品简称）',
                      'SUMIFS 按归集键“清算费用｜”和本列 SKU 加总明细 K 列。每笔 K 列引用二次整理金额，二次整理再引用原始结算。',
                      sums['清算费用｜']['A1'],'USD','费用按SKU汇总!'+addr))
    problems=[(kind,key,msg,None,None,'按来源单据核对',notes.title+'!A1') for kind,line,key,msg in data['notes'] if kind in ('待核对','待补资料') and not ('PDF' in str(key) or str(key)==str(data['pdfName']))]
    problems.extend(('PDF核对',label,'PDF项目与可归类的交易金额需核实。',value,'USD','核对退款佣金、拆分及原始PDF。','PDF逐项核对!A1') for label,value in unresolved)
    if not data['pdfLines']:problems.append(('PDF核对',data['pdfName'],'缺少可比 PDF 项目。',None,None,'查看原 PDF','PDF逐项核对!A1'))
    front(wb,'Amazon · '+month,rules,problems)
    wb.active=wb.index(matrix)
    for ws in wb:ws.sheet_view.tabSelected=(ws==matrix)
    dest=Path(dest);stage=dest.with_name('amazon-template-stage.xlsx')
    wb.save(stage)
    try:cache_sheets(stage,dest,wb,cache)
    finally:stage.unlink(missing_ok=True)
    return len(problems)
