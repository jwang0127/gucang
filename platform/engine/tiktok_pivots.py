"""Native Excel queries for the source tabs of a TikTok income export."""
from decimal import Decimal

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.pivot import cache as pc, table as pt
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries

from browser_jobs import pivot, sheet
from tiktok import MONEY, TEXT_FIELDS, columns, dec, find, idfield, key, normalized, read_date, required, text
from tiktok import UNKNOWN_TYPE, transaction_type, transaction_type_column


def amount(v):
    if v is None or text(v) in ('', '/', '-'):
        return None
    return dec(v)


def month(v):
    return read_date(v).strftime('%Y-%m') if text(v) not in ('', '/', '-') else '日期待核'


def financial_columns(ws, first, last):
    # Keep the original order and distinguish repeated fee names.
    seen = set()
    result = {}
    for col in range(first, last + 1):
        label = text(ws.cell(1, col).value)
        k = key(label)
        if not label or idfield(label) or k in TEXT_FIELDS or any(x in k for x in ('重量','weight','日期','date')):
            continue
        values = [r[0] for r in ws.iter_rows(min_row=2, min_col=col, max_col=col, values_only=True)]
        if any(v not in (None,'','-','/') and not isinstance(v,(int,float,Decimal)) for v in values):
            continue
        caption = label if k not in seen else f'{label}（{get_column_letter(col)}列）'
        seen.add(k)
        result[col] = caption
    return result


def empty_view(target, src, title, dims, measures, serial, start):
    names=list(next(src.values))
    keys=[names.index(d) for d in dims]
    values=[names.index(m) for m in measures]
    cache=pc.CacheDefinition(cacheSource=pc.CacheSource(type='worksheet',
        worksheetSource=pc.WorksheetSource(sheet=src.title,ref=src.dimensions)),recordCount=0,
        cacheFields=[pc.CacheField(name=h,sharedItems=pc.SharedItems()) for h in names])
    target.cell(start,1,title+' · 本期无记录')
    for j,h in enumerate([*dims,*measures],1):target.cell(start+2,j,h)
    target.cell(start+3,1,'总计')
    p=pt.TableDefinition(name='TikTok'+str(serial),cacheId=serial,dataCaption='值',
        location=pt.Location(ref=f'A{start+2}:{get_column_letter(len(keys)+len(values))}{start+3}',
                             firstHeaderRow=0,firstDataRow=1,firstDataCol=len(keys)),
        pivotFields=[pt.PivotField(axis='axisRow' if i in keys else None,dataField=i in values,showAll=False) for i in range(len(names))],
        rowFields=[pt.RowColField(x=i) for i in keys], rowItems=[pt.RowColItem(t='grand',x=[pt.Index()])],
        colFields=[pt.RowColField(x=-2)] if len(values)>1 else [],
        colItems=[pt.RowColItem(i=j,x=[pt.Index()]) for j in range(len(values))],
        dataFields=[pt.DataField(name='合计 · '+h,fld=i,numFmtId=1 if h=='记录数' else 43) for h,i in zip(measures,values)])
    p.cache=cache
    target.add_pivot(p)


def add_source_views(wb, originals, detail, stm, report, pay, orders, last, currency):
    front = wb.create_sheet('透视汇总', 0)
    steps = wb.create_sheet('操作步骤', 1)
    steps.append(['底表','操作及汇总口径','查询位置'])
    top = 1
    serial = 1000

    def guide(src, rule, dest, row=1):
        steps.append([src,rule,dest.title])
        c = steps.cell(steps.max_row,3)
        c.hyperlink = '#'+quote_sheetname(dest.title)+'!A'+str(row)
        c.style = 'Hyperlink'

    def view(src, title, dims, measures, filters=(), selected=None, main=False, compact=False):
        nonlocal top, serial
        target = front if main else wb.create_sheet(title+'透视')
        start = top if main else 1
        serial += 1
        if src.max_row == 1:
            empty_view(target,src,title,dims,measures,serial,start)
        else:
            section = ('TikTok'+str(serial),['合计 · '+m for m in measures]) if compact else None
            pivot(wb,target,title,src,dims,measures,filters,selected,origin=(start,1),cache_id=serial,compact=section)
            table = target._pivots[-1]
            if compact:
                reference=table.cache.cacheSource.worksheetSource
                del src.tables[reference.name]
                reference.name=None
                reference.sheet=src.title
                reference.ref=src.dimensions
                src.auto_filter.ref=src.dimensions
                table.cache.refreshOnLoad=False
            left,head,right,end = range_boundaries(table.location.ref)
            for j,field in enumerate(table.dataFields):
                numeric = measures[j]
                integer = numeric in ('核算数量','原始数量','记录数','条目数','Quantity','Return Quantity','Sku Quantity of return')
                field.numFmtId = 1 if integer else 43
                for row in range(head+1,end+1):
                    target.cell(row,left+table.location.firstDataCol+j).number_format = '0' if integer else MONEY
            if main:
                # Allow all groups to expand when the default Type filter is cleared.
                indices = [list(next(src.values)).index(d) for d in dims]
                groups = {tuple(row[i] for i in indices) for row in src.iter_rows(min_row=2,values_only=True)}
                top = max(end,head+len(groups)+1)+4
        if main and top<=start:
            top=start+4
        target.sheet_view.showGridLines=False
        return target,start

    dc=columns(detail)
    sku=required(dc,'商品简称'); typ=transaction_type_column(detail)
    dt=required(dc,'结算日期'); qty=required(dc,'数量'); net=required(dc,'结算总金额')
    qty_checked=required(dc,'核算数量')
    money=financial_columns(detail,net,last)
    money.pop(typ, None)
    preferred=[net,required(dc,'总收入','总成交额'),required(dc,'享受商家折扣后小计'),required(dc,'享受商家折扣后的退款小计'),required(dc,'总费用')]
    priority=list(dict.fromkeys([*preferred,*money]))
    ids=[required(dc,'订单ID/调整单ID'),required(dc,'SKU ID'),required(dc,'结算单 ID')]
    data=[]; active=set()
    for idx,row in enumerate(detail.iter_rows(min_row=2,values_only=True),2):
        if not any(text(v) for v in row):continue
        nums=[amount(row[i-1]) for i in priority]
        active.update(i for i,v in zip(priority,nums) if v)
        kind=transaction_type(row[typ-1] if typ else None)
        data.append([month(row[dt-1]),row[sku-1],kind,*[row[i-1] for i in ids],idx,row[qty-1],row[qty_checked-1],*nums])
    src=sheet(wb,'订单明细透视底表',['结算月份','商品简称','交易类型','订单或调整单号','SKU ID','结算单 ID','源行号','原始数量','核算数量',*[money[i] for i in priority]],data)
    selected=next((r[2] for r in data if key(r[2]) in ('order','订单')),None)
    if any(r[2] == UNKNOWN_TYPE for r in data):
        selected=None  # Do not hide unresolved transactions behind the default Order filter.
    target,start=view(src,'订单明细 · '+currency,['结算月份','商品简称'],['核算数量',*[money[i] for i in priority if i in active or i in preferred]],['交易类型'],{'交易类型':selected} if selected else None,main=True)
    guide(detail.title,'结算日期转为日期，数量转为数值。商品名称后加商品简称，按实际结算月份和简称汇总。零收入行保留原始数量，核算件数留空。已核实的退款按负件数计入。金额保留平台正负号，使用千分位会计格式。',target,start)
    guide(detail.title,'仅清理无表头且整列为空的分隔列。Additional Information 列宽设为 25。默认展示主要指标及本期发生的金额字段，其他金额字段可在 Excel 字段列表中勾选。双击汇总数可查看订单、SKU、结算单和源行号。',src)
    info=find(dc,'Additional Information')
    if info:detail.column_dimensions[get_column_letter(info)].width=25
    detail.column_dimensions[get_column_letter(sku)].width=18

    for source,title,date_name,amt_name in [(stm,'结算单','结算日期',None),(pay,'平台付款','付款开始日期','付款金额')]:
        cols=columns(source)
        datecol=required(cols,date_name);pid=required(cols,'付款 ID')
        vals=({required(cols,amt_name):text(source.cell(1,required(cols,amt_name)).value)} if amt_name else financial_columns(source,1,source.max_column))
        sid=find(cols,'结算单 ID'); extra=[sid] if sid else []
        rows=[[month(row[datecol-1]),row[pid-1],*[row[i-1] for i in extra],n,*[amount(row[i-1]) for i in vals]]
              for n,row in enumerate(source.iter_rows(min_row=2,values_only=True),2) if any(text(x) for x in row)]
        src=sheet(wb,title+'透视底表',['月份','付款 ID',*(['结算单 ID'] if sid else []),'源行号',*vals.values()],rows)
        target,start=view(src,title,['月份','付款 ID'],list(vals.values()),main=True,compact=True)
        guide(source.title,'将'+date_name+'转为日期，按月份和付款 ID 分组求和。展开月份可查每个付款 ID，双击金额可查源行。跨期及未匹配付款见「付款核对」。',target,start)

    checks=wb['付款核对']
    dest,start=view(checks,'付款差额',['付款 ID'],['结算应付','平台付款金额','付款减应付'],['核对情况'],main=True)
    guide(checks.title,'按付款 ID 比较结算应付与平台付款。付款减应付保留正负号，可筛核对情况，再回查本期未配对的付款 ID。',dest,start)

    metrics=[];parents={}
    for row in report:
        cells=[c for c in row if text(c.value)]
        if len(cells)<2 or not isinstance(cells[-1].value,(int,float,Decimal)):continue
        label=cells[0]
        parents={k:v for k,v in parents.items() if k<label.column}
        parents[label.column]=text(label.value)
        metrics.append([' / '.join(parents.values()),label.row,cells[-1].value])
    src=sheet(wb,'报告指标底表',['指标路径','源行号','报告金额'],metrics)
    report_view,_=view(src,'报告指标',['指标路径','源行号'],['报告金额'])
    if metrics:
        # Parent totals and child components belong to different reporting levels.
        p=report_view._pivots[-1]
        _,head,right,end=range_boundaries(p.location.ref)
        report_view.delete_rows(end)
        p.location.ref=f'A{head}:{get_column_letter(right)}{end-1}'
        p.rowItems=p.rowItems[:-1]
        p.rowGrandTotals=p.colGrandTotals=False
    guide(report.title,'读取每条指标右侧的报告金额，保留项目层级和原始行号。上级小计与下级明细分别展示，关闭跨层级总计。',report_view)

    for raw in originals:
        if raw in (detail,stm,pay,report):continue
        if key(raw.title) in ('fees explanation','fee explanation','费用说明'):
            rows=[]
            label='未标注字段'
            for n,row in enumerate(raw.iter_rows(min_row=3,values_only=True),3):
                if not any(text(v) for v in row):continue
                label=text(row[0]) or label
                explanation=' '.join(text(v) for v in row[1:] if text(v))
                rows.append([label,explanation or None,n,1])
            src=sheet(wb,'费用词典底表',['字段','说明','源行号','条目数'],rows)
            dest,_=view(src,'费用词典',['字段'],['条目数'])
            guide(raw.title,'按字段查询说明条数，双击数字查看平台解释和源行号。',dest)
        else:
            cols=[c for c in raw[1] if text(c.value)]
            if not cols:continue
            names=[text(c.value) for c in cols]
            values=[];amounts=[h for h in names if 'amount' in key(h) or '金额' in h]
            for n,row in enumerate(raw.iter_rows(min_row=2,values_only=True),2):
                if any(text(v) for v in row):
                    values.append([*(amount(row[c.column-1]) if h in amounts else row[c.column-1] for h,c in zip(names,cols)),n,1])
            src=sheet(wb,raw.title[:24]+'查询底表',names+['源行号','记录数'],values)
            dest,_=view(src,raw.title[:24],[names[0]],amounts+['记录数'])
            guide(raw.title,'按首列查询记录数及金额。仅有表头时标记本期无记录。',dest)

    if orders is not None:
        cols=columns(orders)
        dimensions=[required(cols,'SKU ID'),required(cols,'Order ID','订单号','订单ID')]
        status=find(cols,'Order Status','订单状态')
        measures=[i for h in ('Quantity','数量','Sku Quantity of return','SKU Subtotal After Discount','SKU折后小计','折后金额') if (i:=find(cols,h))]
        measures=list(dict.fromkeys(measures))
        labels=[orders.cell(1,i).value for i in measures]
        records=[]
        for n,row in enumerate(orders.iter_rows(min_row=2,values_only=True),2):
            if not text(row[dimensions[1]-1]):continue
            records.append([*[row[i-1] for i in dimensions],row[status-1] if status else None,n,1,*[amount(row[i-1]) for i in measures]])
        src=sheet(wb,'全部订单透视底表',['SKU ID','订单号','订单状态','源行号','记录数',*labels],records)
        dest,_=view(src,'全部订单',['SKU ID'],['记录数',*labels],['订单状态'])
        guide(orders.title,'按 SKU 汇总导入的订单行、数量与折后小计，可筛订单状态，双击查订单号。',dest)
    if '退货退款底表' in wb:
        src=wb['退货退款底表']
        dest,_=view(src,'退货退款',['SKU ID','Return Status'],['Return Quantity'],['匹配本期结算','Return Type'])
        guide('退货退款订单','汇总全部导入售后行的退货件数。可筛售后类型及是否匹配本期结算，双击查售后单号和原始行号。',dest)
    if '实收流水底表' in wb:
        src=wb['实收流水底表']
        dest,_=view(src,'银行实收',['币种','付款 ID'],['实收金额'])
        if src.max_row>1 and len({r[1] for r in list(src.values)[1:]})>1:
            p=dest._pivots[-1];_,h,r,e=range_boundaries(p.location.ref);dest.delete_rows(e)
            p.location.ref=f'A{h}:{get_column_letter(r)}{e-1}';p.rowItems=p.rowItems[:-1];p.rowGrandTotals=p.colGrandTotals=False
        guide('银行或网关实收流水','按币种和付款 ID 汇总实收金额，逐笔差额见「实收核对」。',dest)
    for n,desc in [('结算透视','按商品简称汇总收入、费用、调整和净额。'),('费用项目透视','按费用项目汇总，可筛 SKU 和币种。')]:
        if n in wb:guide(wb[n]._pivots[0].cache.cacheSource.worksheetSource.sheet,desc,wb[n])
    from tiktok import format_sheet
    format_sheet(steps,[29,94,26])
    for row in list(steps.rows)[1:]:
        row[1].alignment=Alignment(wrap_text=True,vertical='center')
        steps.row_dimensions[row[0].row].height=52
    directory=front.cell(2,1,'全部底表查询与操作步骤 →')
    directory.hyperlink='#'+quote_sheetname(steps.title)+'!A1'
    directory.style='Hyperlink'
    front.freeze_panes='C2'
    for target in wb:
        for p in target._pivots:
            if p.name.startswith(('TikTok','Analysis10')):
                l,h,r,e=range_boundaries(p.location.ref)
                target.row_dimensions[h].height=46
                for c in target[h][l-1:r]:
                    c.alignment=Alignment(wrap_text=True,vertical='center')
                if p.rowItems and p.rowItems[-1].t=='grand':
                    for c in target[e][l-1:r]:
                        c.fill=PatternFill('solid',fgColor='DCE9EF')
                        c.font=Font(bold=True,color='203D4C')
    front.column_dimensions['A'].width=32
