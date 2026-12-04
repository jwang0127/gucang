"""Read the same pivot sources and saved filters used by the TikTok workbook."""
from openpyxl import load_workbook


def dashboard(wb):
    if not all(name in wb for name in ('透视汇总', '订单明细透视底表', '操作步骤', '待解决问题')):
        raise ValueError('请选择含「透视汇总」的 TikTok 月结工作簿。原始 income 账单请从「导入结算」生成。')
    from tiktok_review import classify
    if '已核实项目' not in wb:
        classify(wb)
    views = []
    for target in [wb['透视汇总'], *(s for s in wb if s.title != '透视汇总')]:
        for pivot in target._pivots:
            src = wb[pivot.cache.cacheSource.worksheetSource.sheet]
            fields = list(pivot.cache.cacheFields)
            rows = iter(src.values)
            headers = list(next(rows))
            filters = {}
            for page in pivot.pageFields or ():
                field = fields[page.fld]
                filters[field.name] = None if page.item is None else field.sharedItems._fields[page.item].v
            views.append(dict(source=src.title, main=target.title=='透视汇总', headers=headers,
                              dims=[fields[f.x].name for f in pivot.rowFields],
                              measures=[fields[f.fld].name for f in pivot.dataFields],
                              integers=[fields[f.fld].name for f in pivot.dataFields if f.numFmtId==1],
                              filters=filters, grand=pivot.colGrandTotals is not False,
                              rows=list(rows)))
    if not views:
        raise ValueError('这份工作簿中没有可查询的透视底表。')
    ledger = wb['结算透视底表']
    period, _, _, currency = list(next(ledger.iter_rows(min_row=2, values_only=True)))[:4]
    return dict(month=period,currency=currency,views=views,steps=list(wb['操作步骤'].values),
                logic=list(wb['操作逻辑'].values)[2:], verified=list(wb['已核实项目'].values)[2:], issues=list(wb['待解决问题'].values)[2:])


def read_dashboard(path):
    wb = load_workbook(path, data_only=True)
    try:
        if '透视汇总' not in wb and {'汇总','付款核对','结算透视底表','全部订单'} <= set(wb.sheetnames):
            from tiktok import columns, required, normalized
            from tiktok_pivots import add_source_views
            originals={normalized(s.title):s for s in wb}
            primary=['order details','statements','reports','payments']
            if not all(k in originals for k in primary):
                raise ValueError('请选择完整的 TikTok 月结工作簿。')
            detail,statement,report,pay=[originals[k] for k in primary]
            last=required(columns(detail),'商品简称')-1
            ledger=wb['结算透视底表']
            currency=ledger.cell(2,4).value
            extras=['reserve','reserve details','fees explanation','fee explanation','费用说明']
            add_source_views(wb,[originals[k] for k in primary+extras if k in originals],detail,statement,report,pay,
                             wb['全部订单'] if wb['全部订单'].max_row>1 else None,last,currency)
            if '售后核对' in wb and wb['售后核对'].max_row>1:
                from browser_jobs import pivot
                src=wb['售后核对']
                target=wb.create_sheet('已匹配售后透视')
                pivot(wb,target,'已匹配本期结算的售后',src,['SKU ID','Return Status'],['Return Quantity'],cache_id=1500)
                wb['操作步骤'].append(['售后核对','旧版文件仅保存匹配本期结算的售后行。查询完整售后需用原始退货文件重新生成。',target.title])
        return dashboard(wb)
    finally:
        wb.close()
