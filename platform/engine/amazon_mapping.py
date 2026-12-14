"""Load reusable mapping rules without carrying prior-period transactions into the output."""
from decimal import Decimal
from pathlib import Path
from openpyxl import load_workbook
from sop import compact


def reference(path):
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        for name in ('匹配表','分摊依据'):
            if name not in wb:raise ValueError('Amazon 底稿缺少「'+name+'」')
        rows=list(wb['匹配表'].values)
        if list(rows[0][7:9])!=['SKU','商品简称']:raise ValueError('底稿匹配表 H:I 应为 SKU、商品简称')
        sku={}; rules=[]; dimensions=[]
        for row in rows[1:]:
            if row[7] and row[8]:
                k=compact(row[7])
                if k in sku and sku[k]!=row[8]:raise ValueError('底稿同一 SKU 的简称冲突：'+k)
                sku[k]=row[8]
            if row[0] and row[3]:rules.append([row[0],str(row[1] or ''),row[3],row[4]])
            if len(row)>=19 and row[10]:dimensions.append(list(row[10:19]))
        p=wb['分摊依据']
        prices={str(p.cell(i,1).value):str(p.cell(i,2).value) for i in (4,5) if p.cell(i,2).value}
        if '折扣前' not in str(p.cell(3,2).value) or set(prices)!={'R1','T2'} or any(Decimal(x)<=0 for x in prices.values()):prices={}
        from amazon_maintenance import read_tables, merge_tables
        profile= dict(bundleMonth=p['I1'].value if p['H1'].value=='适用月份' else None,name=Path(path).name,display=[r[7] for r in rows[1:] if r[7] and r[8]],sku=sku,rules=rules,dimensions=dimensions,prices=prices)
        if '科目映射' in wb or '组合分摊' in wb:
            merge_tables(profile,read_tables(wb,[s for s in ('科目映射','组合分摊') if s in wb]))
        return profile
    finally:wb.close()


def apply(config,profile):
    rules={(r[0],r[1] or ''):r[2] for r in config['rules']}
    rules.update({(r[0],r[1] or ''):r[2] for r in profile.get('rules',[])})
    config['rules']=[[*k,v] for k,v in rules.items()]
    config['sku'].update({compact(k):v for k,v in profile.get('sku',{}).items()})
    for sku,model in {'Musichub1-A-FBM':'C1','Musichub1-A-FBA':'C1','B0HFJ84MG5':'A1'}.items():config['sku'].setdefault(sku,model)
    config['component_sets']['R1&T2-S-FBM']=['R1','T2']
    for kit,parts in profile.get('bundleRules',{}).items():
        config['component_sets'][kit]=[sku for sku,qty,_ in parts for _ in range(qty)]
    config['template_profile']=profile


def refund_evidence(path, raw_rows, domain='amazon.com'):
    # Read only original sales that a refund in the selected settlement needs.
    keys={(r[3],compact(r[4])) for r in raw_rows if r[2]=='Refund'}
    book=load_workbook(path,read_only=True,data_only=True)
    try:
        source=next((s for s in book if 'customunifiedtransaction' in s.title.lower()),None)
        if source is None:return []
        rows=iter(source.values)
        header=next((row for row in rows if 'date/time' in row and 'total' in row),None)
        if not header:return []
        found=[]
        for values in rows:
            original=dict(zip(header,values))
            if str(original.get('marketplace') or 'amazon.com').lower().removeprefix('www.')!=domain:continue
            if original.get('type')=='Order' and (original['order id'],compact(original['sku'])) in keys:
                original['_source']=Path(path).name+' · '+source.title+' · 同订单号及 SKU 的 selling fees'
                for key in ('selling fees','product sales','quantity'):
                    original[key]=Decimal(str(original[key] or 0))
                found.append(original)
        return found
    finally:book.close()
