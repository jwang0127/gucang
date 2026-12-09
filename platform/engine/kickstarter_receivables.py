"""Month-end allocations and four native receivables pivots."""
from collections import defaultdict
from openpyxl.styles import Font
from openpyxl.pivot import cache as pc, table as pt


def period_activity(report, before, items, month, amount, purchase_month, pools):
    added = defaultdict(int)
    for line in items:
        if line['截至月末状态']=='期内' and line.get('采购所属月份')==month and line['记录来源']!='上期定稿':
            added[line['Backer Number']] += line['PM分摊']
    activity = []
    for key,row in report.items():
        previous = before.get(key,{})
        when = purchase_month(row,'pm')
        total = amount(row.get('Pledge Manager Total'))
        delta = total-amount(previous.get('Pledge Manager Total'))
        if when != month and (not before or not delta):
            continue
        activity.append(dict(类别='PM结账',订单或SKU=key,采购月份=when or '待核',
            完成时间=row.get('Pledge Management At (UTC)'),最新PM总额=total,相对上期PM变动=delta if before else None,
            运费=amount(row.get('Shipping Amount')),税款=amount(row.get('Tax')),
            PM商品池=pools(row)[1],本期追加商品行金额=added[key],
            备注='本月结账' if when==month else '期后结账' if when and when>month else '非本月或日期待核'))
    return activity


def prepare_source_rows(report,before,items,month,amount,purchase_month):
    """Attach order charges once and keep monetary source cells numeric in Excel."""
    charges={'Bonus Support':'Bonus Support(订单仅一次)','Shipping Amount':'Shipping(订单仅一次)','Tax':'Tax(订单仅一次)'}
    grouped=defaultdict(list)
    for item in items:
        grouped[item['Backer Number']].append(item)
    for key,lines in grouped.items():
        r=report.get(key)
        base=next((x for x in lines if x['截至月末状态']=='期内'),None)
        for x in lines:
            x['Late Pledge']=x.get('Late Pledge') or (r or {}).get('Late Pledge') or 'false'
            x['待发货筛选']='未发货' if x['截至月末状态']=='期内' and not x.get('Fulfilled Time') else '其他'
            x['已确认所属月']=x.get('确认收入时间') if x['截至月末状态']=='期内' else None
            x['应发减累计匹配']=x['期内应发件数']-amount(x.get('累计已发QTY'))
            for raw,field in charges.items():
                if x['记录来源']=='上期定稿' and field in x and (raw=='Bonus Support' or not r or purchase_month(r,'pm')!=month):
                    if x[field] is not None:
                        x[field]=amount(x[field])
                    continue
                if r is not None:
                    use=before.get(key,{}) if raw!='Bonus Support' and purchase_month(r,'pm')>month else r
                    x[field]=amount(use.get(raw)) if x is base else 0
                else:
                    x[field]=amount(x.get(field))
    money=['Backing Minimum','Bonus Support','Pledge Amount','Amount Due','Amount Paid','Pledge Manager Total',
           'Reward Upgrade Amount','Shipping Amount','Tax']
    snapshots=[]
    for r in report.values():
        typed=dict(r)
        for k in money:
            if k not in typed or typed[k] in (None,''):
                typed[k]=None
            else:
                typed[k]=amount(typed[k])
        snapshots.append(typed)
    return snapshots,money,list(charges.values())


def receivable_pivots(wb,sheet,snapshot,ledger,month,money,charges,summary):
    from browser_jobs import pivot
    def add(title,source,keys,fields,selection,top,idx):
        if source.max_row==1:
            sheet.cell(top,1,title+'（暂无明细）')
            return top+4
        from sku_order import sku_rank
        pivot(wb,sheet,title,source,keys,fields,list(selection),selected=selection,origin=(top,1),cache_id=idx,sku_rank=sku_rank)
        table=sheet._pivots[-1]
        # Excel needs a selectable empty month even before Finance posts the first row.
        for page in table.pageFields:
            field=table.cache.cacheFields[page.fld]
            value=selection[field.name]
            if page.item is None:
                shared=field.sharedItems
                index=len(shared._fields)
                shared._fields.append(pc.Text(v=value))
                table.pivotFields[page.fld].items.append(pt.FieldItem(x=index))
                page.item=index
        return sheet.max_row+3
    top=add('Backer Report 累计应收（HKD）',snapshot,'Reward Title',money,{},1,611)
    fields=['期内应发件数',*charges,'Allocated Revenue','Pledge分摊','PM分摊']
    top=add('未发货商品',ledger,'SKU',fields,{'待发货筛选':'未发货'},top,612)
    top=add('本月已确认商品',ledger,['Late Pledge','SKU'],fields,{'已确认所属月':month},top,613)
    add('本月已确认数量核对',ledger,'SKU',['Allocated Revenue','期内应发件数','累计已发QTY','应发减累计匹配'],
        {'已确认所属月':month},top,614)
    for i,row in enumerate([['月结核对','金额或期间','口径'],*summary],1):
        for j,value in enumerate(row,12):
            sheet.cell(i,j,value)
    sheet['L1'].font=Font(bold=True)
    sheet.column_dimensions['L'].width=33
    sheet.column_dimensions['M'].width=20
    sheet.column_dimensions['N'].width=62

