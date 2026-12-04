"""Front matter for monthly exports. Values describe the current generation run."""
from math import ceil
from unicodedata import east_asian_width

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.hyperlink import Hyperlink


def joined(*parts):
    return ' · '.join(str(v) for v in parts if v is not None and v != '')


def page(wb, title, at, caption, columns, widths, rows, color):
    ws = wb.create_sheet(title, at)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_title_rows = '1:3'
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for r, text in [(1, title), (2, caption)]:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(columns))
        cell = ws.cell(r, 1, text)
        cell.font = Font(name='Microsoft YaHei', size=15 if r == 1 else 10, bold=r == 1, color=color)
        ws.row_dimensions[r].height = 28 if r == 1 else 24
    ws.append(columns)
    for cell in ws[3]:
        cell.fill = PatternFill('solid', fgColor=color)
        cell.font = Font(name='Microsoft YaHei', bold=True, color='FFFFFF')
    ws.row_dimensions[3].height = 24
    for r, row in enumerate(rows, 4):
        lines = 1
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c, value)
            if isinstance(value, str):
                cell.data_type = 's'
                length = lambda s: sum(2 if east_asian_width(ch) in 'WF' else 1 for ch in s)
                lines = max(lines, sum(max(1,ceil(length(s)/(widths[c-1]-3))) for s in value.split('\n')))
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            color_text = '20334A'
            if c == len(columns) and isinstance(value,str) and '!' in value:
                target, addr = value.rsplit('!',1)
                if target in wb.sheetnames and wb[target].sheet_state == 'visible':
                    cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'"+target.replace("'","''")+"'!"+addr)
                    color_text = '165D9D'
            cell.font = Font(name='Microsoft YaHei', size=10, color=color_text)
            if r % 2 == 0:
                cell.fill = PatternFill('solid', fgColor='F0F5F7')
        ws.row_dimensions[r].height = min(409, max(30, lines*17+8))
    ws.freeze_panes = 'B4'
    ws.auto_filter.ref = f'A3:{get_column_letter(len(columns))}{ws.max_row}'
    return ws


def pivot_examples(wb):
    for ws in wb:
        for pivot in ws._pivots:
            fields = pivot.cache.cacheFields
            source = pivot.cache.cacheSource.worksheetSource
            source_name = source.sheet or next((sh.title for sh in wb if source.name in sh.tables),source.name)
            left,top,right,bottom = range_boundaries(pivot.location.ref)
            dims = [fields[f.x].name for f in pivot.rowFields]
            filters = []
            for f in pivot.pageFields or []:
                field = fields[f.fld]
                value = '全部' if f.item is None else getattr(field.sharedItems._fields[f.item],'v','空白')
                filters.append(f'{field.name} = {value}')
            row = top+1
            offset = pivot.location.firstDataCol
            if row > bottom:
                continue
            keys = [str(ws.cell(row,c).value or '空白') for c in range(left,left+offset)]
            for j,measure in enumerate(pivot.dataFields):
                col = left+offset+j
                if col > right:
                    continue
                result = ws.cell(row,col)
                if result.value is None or result.data_type=='f':
                    continue
                yield (ws.title+' · '+measure.name,source_name+' · '+fields[measure.fld].name,
                       '按'+'、'.join(dims)+'分组求和。'+('筛选 '+'，'.join(filters)+'。' if filters else '')+
                       '本表首个分组：'+' / '.join(keys)+'。',result.value,'见指标',ws.title+'!'+result.coordinate)


def front(wb, label, rules, issues):
    issues = list(issues)
    rules=[*rules,*pivot_examples(wb)]
    page(wb,'操作逻辑',0,label+'　｜　本次生成的取数、计算与回查路径。点击末列可跳到可见的结果页。',
         ['结果指标','来源表及字段','筛选、匹配和计算步骤','本次结果','单位','结果位置'],
         [25,46,70,22,12,28],rules,'184D52')
    page(wb,'待解决问题',1,label+'　｜　'+(f'{len(issues)} 条待跟进记录。涉及金额可能重叠，请按来源逐项核对。' if issues else '本次已执行的检查未发现待解决问题。'),
         ['问题类别','单号、SKU 或对象','发现及影响','涉及数值','单位','下一步核对','回查位置'],
         [22,34,58,18,11,45,26],issues or [('检查结果','','本次已执行的检查未发现待解决问题。',None,'','','')],'814823')
    wb.active = 0
    for ws in wb:
        ws.sheet_view.tabSelected = ws == wb.active
    for view in wb.views:
        view.firstSheet = 0


def records(ws):
    it = iter(ws.values)
    headers = next(it, ())
    for idx,row in enumerate(it,2):
        yield f'{ws.title}!A{idx}', dict(zip(headers,row))


def stock(wb, data):
    month = data['month']
    balance = data['余额']
    def total(field):
        return sum(r[field] for r in balance) if balance and all(r.get(field) is not None for r in balance) else None
    files = data.get('文件',{})
    def source(key, fields):
        return joined(files.get(key),fields)
    rules = []
    for field,parts in [('期末良品','良品可售 + 良品待出库/预占'),('期末不良','不良品可售 + 不良品待出库/预占')]:
        rules.append((field,source('closing','物理仓快照 · '+parts),'在所选快照中按物理仓和 SKU 相加，再汇总全部仓库。',total(field),'件','库存总览!A1'))
    for field in ['期初良品','期初不良']:
        rules.append((field,'余额底表 · 期末实存；库存动态列表 · 操作时间、商品品质、变动量',
                      '在同一物理仓、SKU 和品质内，以期末实存减本月带符号的流水净变动。',total(field),'件','余额底表!A1'))
    sent=[r for r in data['业务'] if r['操作']=='出库单签出' and r['数量']]+data.get('发货流水补列',[])
    for name,key,rows,fields,method,dest in [
        ('入库上架','inbound',[r for r in data['业务'] if r['操作']=='入库上架'],'商品信息 · 商品上架总数；海外签收信息 · 上架数、上架更新时间','按入库单号及 SKU 对齐箱明细。箱数合计与商品上架总数一致且日期齐全时按箱归月，否则按整单上架时间。','入库汇总'),
        ('订单发货','orders',sent,'订单列表 · 出库时间；商品信息 · 实发数量；签出流水 · 变动量','按出库时间归月并加总实发数量。缺失的签出明细依库存流水补列，来源见发货底表的数量依据。','发货'),
        ('退货上架','returns',[r for r in data['退货历史'] if r['月份']==month],'退货商品信息 · 上架数量；退货列表 · 上架时间、完成时间','筛选本月上架或完成的退货记录，按实际收货仓、SKU 与退货分类汇总上架数量。','退货')]:
        rules.append((name,source(key,fields),method,sum(r['数量'] for r in rows),'件',dest+'!A1'))
    rules.append(('实际发货单数','发货底表 · 单号','对本月订单实发及流水补列记录按单号去重。',len({r['单号'] for r in sent if r['单号']}),'单','发货!A1'))
    issues=[]
    for loc,r in records(wb['单据对照']):
        if r.get('状态') and r['状态']!='数量一致':
            issues.append((r['状态'],joined(r.get('单号'),r.get('SKU'),r.get('物理仓')),joined(r.get('操作'),'业务量减库存流水量',r.get('业务来源'),r.get('动态来源')),r.get('业务减动态'),'件','按单号、SKU、仓库查业务单及操作流水，退货另核品质。',loc))
    for loc,r in records(wb['余额底表']):
        if r.get('状态') in ('余额差','期初负数待核') or '缺' in str(r.get('状态','')):
            issues.append((r['状态'],joined(r.get('物理仓'),r.get('SKU')),f"期初良品 {r.get('期初良品')}，期初不良 {r.get('期初不良')}。"+joined(r.get('期初检查')),None,'','核对期初、期末快照及两者之间的流水。',loc))
    for loc,r in records(wb['导入提示']):
        if r.get('类别'):
            issues.append((r['类别'],r.get('来源'),r.get('说明'),None,'','按提示核对原表的日期、字段和导出范围。',loc))
    for table in ['发货底表','退货底表','入库底表']:
        for loc,r in records(wb[table]):
            if r.get('月份')==month and any(s in str(r.get('分类','')) for s in ['待核','待确认']):
                issues.append((r['分类'],joined(r.get('单号'),r.get('SKU')),joined(r.get('物理仓'),r.get('商品行'),r.get('库存动态来源')),r.get('数量'),'件','按单号回查平台订单、调拨或退货凭据，确认用途或来源。',loc))
    front(wb,'谷仓库存 · '+month,rules,issues)


def fee(wb, data, dest, end):
    rules=[]
    for i,cur in enumerate(data['currencies']):
        for j,(group,label,*amounts) in enumerate(data['groups'],4):
            rules.append((label,group+' · Total Charges(Tax Excl.)、Currency','取本月各账期该费用页的未税金额，保留扣费与返还符号，仅加总 '+cur+'。原文件和行号在「汇总」。',amounts[i],cur,f'{dest}!{get_column_letter(i+4)}{j}'))
        rules.append(('费用合计','汇总 · 费用类别、未税净额、币种','在本币种内合计各费用类别，再与各账期 Summary 的 Subtotal 核对。',sum(r[2+i] for r in data['groups']),cur,f'{dest}!{get_column_letter(i+4)}{end}'))
    issues=[]
    for loc,r in records(wb['账期核对']):
        name=r['核对项目']
        if name=='发票 / 账单含税小计':
            rules.append(('发票与含税账单差额',joined(r['账单号'],'发票清单 · 票面金额；Summary · Subtotal、VAT'),'按账单号、币种汇总票面金额，减账单未税小计和 VAT。缺少有效发票时结果留空。',r['差额'],r['币种'],loc))
        if r['状态']!='相符':
            issues.append((r['状态'],r['账单号'],joined(name,'账单金额 '+str(r['账单金额']),'核对金额 '+str(r['核对金额']) if r['核对金额'] is not None else '核对金额待补'),r['差额'],r['币种'],'核对对应账期、币种、收费页及发票。',loc))
    if '归属复核' in wb:
        rules.append(('平台和 SKU 归属','汇总 · 业务单号、关联单号、源表行；归属复核 · 最终依据','按单号关联库存、订单或补充资料。按实际分摊依据拆分原行金额，并核对拆分合计等于原行。',None,'','归属复核!A1'))
    for loc,r in records(wb['待确认']):
        issues.append(('待确认',r['事项或单号'],joined(r['来源'],r['说明']),r['涉及金额'],r['币种'],'按该行说明补对应业务凭据，并复核费用归属。',loc))
    front(wb,'谷仓费用 · '+data['month'],rules,issues)


def amazon(wb, data):
    csv=data['csvName']
    rules=[]
    for row,label,fields,method in [
        (11,'结算净额','total','加总账期 CSV 中全部交易的 total，包含已释放及递延交易。'),
        (10,'转账净额','type、total','筛选 Transfer 和 Debt，按原符号加总 total。'),
        (12,'不含转账净额','type、total','从全部结算净额扣除转账净额。'),
        (9,'税费净额','各税费字段','按原始符号加总销售税、运费税、包装税及平台代扣税等税项，再与 PDF Tax 对照。')]:
        cell=wb['处理说明'][f'C{row}']
        rules.append((label,joined(csv,fields),method,cell.value,'USD',f'处理说明!C{row}'))
    rules.extend([
        ('分类汇总',joined(csv,'type、description、other transaction fees、other、total'),'按交易类型和说明匹配科目，再按科目分别加总三列。三列各自代表不同口径。',None,'USD','汇总!A2'),
        ('SKU 费用归属','费用及收支明细 · 源行号、金额字段、归属 SKU、金额 USD','按原始金额字段拆出费用及收支。用 SKU 或订单证据确认归属，按明细科目与商品汇总；缺证据的行保留未分配。',None,'USD','费用按SKU汇总!A1'),
        ('PDF 项目差额',data['pdfName']+' · 平台项目；交易 CSV · 对应收支字段','按 PDF 项目比较 CSV 识别合计与 PDF 控制额。差额和匹配状态逐项列示。',None,'USD','PDF逐项核对!A1')])
    issues=[]
    for i,(kind,line,key,msg) in enumerate(data['notes'],15):
        if kind in ('待核对','待补资料'):
            issues.append((kind,joined(key,('CSV 第 '+str(line)+' 行') if line else ''),msg,None,'','按处理说明回查对应订单、结算字段或缺少的报告。',f'处理说明!A{i}'))
    for loc,r in records(wb['PDF逐项核对']):
        if r['核对状态'] not in ('一致','相符'):
            issues.append(('PDF 项目待核',joined(r['项目组'],r['平台项目']),r['核对状态'],r['差额'],'USD','对照 PDF 原项目与 CSV 字段，检查识别范围及借贷符号。',loc))
    front(wb,'Amazon · '+str(data['month'])[:7],rules,issues)


def tiktok(wb, source, detail, currency, cache):
    rules=[]
    from tiktok import columns, required
    revenue_col=required(columns(wb[detail]),'总收入','总成交额')
    revenue=wb[detail].cell(1,revenue_col).value
    method='按商品简称加总原始收入，包含退款的负数。'
    if revenue=='总成交额':
        method+='逐行核对总成交额等于折后销售小计加上带负号的折后退款小计。'
    lookup={'收入':(revenue,method),'费用合计':('总费用','将原始带符号总费用取反，按商品简称、费用项目汇总，包含待归类差额。'),
            '订单结算净额':('结算总金额','按商品简称加总每行的结算总金额，再合计全部 SKU。'),
            '调整':('调整','加总原始调整金额，保留正负号。'),'另列运费（费用外）':('另列运费（收支）','加总独立列在总费用以外的运费。'),
            '收支与订单差额':(revenue+'、总费用、调整、另列运费、结算总金额','收入加带符号费用、调整及另列运费，再减订单结算净额。')}
    summ=wb['汇总']
    for cell, in summ.iter_rows(min_col=1,max_col=1):
        if cell.value in lookup and 'B'+str(cell.row) in cache[summ.title]:
            field,method=lookup[cell.value]
            rules.append((cell.value,joined(source,detail+' · '+field),method,cache[summ.title]['B'+str(cell.row)],currency,'汇总!B'+str(cell.row)))
    rules.extend([('核算数量',detail+' · 订单ID/调整单ID、SKU ID、数量、收入、退款金额','按订单和 SKU 匹配订单导出及售后证据，核定正向销售或退款件数。数量待核保留空值。',None,'件','汇总!B1'),
                  ('结算单核对',detail+' · 结算总金额；Statements · Settlement Amount','按结算单 ID 配对，明细净额减结算单金额。',None,currency,'结算核对!A1'),
                  ('付款核对','Statements · 应付额；Payments · 付款金额','按付款 ID 配对，平台付款减结算应付。应付额缺失时使用结算金额。',None,currency,'付款核对!A1')])
    issues=[]
    for loc,r in records(wb['异常说明']):
        if r['类型']!='已核实运费':
            issues.append((r['类型'],joined(r['订单号'],r['SKU'],r['结算单 ID'],r['付款 ID']),r['处理结论／待核事项'],r['金额'],currency if r['金额'] is not None else '',joined('核对',r['证据或来源']),loc))
    front(wb,'TikTok · '+source,rules,issues)


def walmart(wb, files, date):
    rules=[]
    audit=list(records(wb['打款核对']))
    values={r['项目']:r['金额（USD）'] for _,r in audit}
    methods={'本期交易净额':'仅加总本期 CSV 的 Payable to Partner from Sale。v1 先按交易及订单行归集 Amount，Reserve 和 PaymentSummary 单独核对。',
             '期初余额':'取本期结算单的期初余额，保留正负号。','备用金变动':'取本期结算单的备用金变动，退还为正，扣留为负。',
             '可结算余额':'本期交易净额 + 期初余额 + 备用金变动。','预计付款':'可结算余额为正时按余额付款，否则为零。',
             '预计付款减结算单付款':'预计付款减 PDF 的实际付款金额。'}
    for loc,r in audit:
        key=r['项目']
        if key in methods:
            src=r['依据'] if key in ('本期交易净额','期初余额','备用金变动') else '打款核对 · 本期交易净额、期初余额、备用金变动及结算单付款'
            rules.append((key,src,methods[key],r['金额（USD）'],'USD',loc))
    rules.append(('两张 SKU 透视','结算明细 · Partner Item ID、Adjustment Description、Transaction Type、金额及件数',
                  '上表按 SKU、下表按 SKU 和调整说明求和，各自使用表上方的交易类型筛选。净销售额等于 Gross Sales Revenue 加 Refunded Retail Sales。',None,'','汇总!A1'))
    issues=[]
    for loc,r in audit:
        key=r['项目']
        if ('差额' in key or key=='预计付款减结算单付款') and r['金额（USD）']:
            issues.append(('付款核对差额',key,r['依据'],r['金额（USD）'],'USD','对照 CSV PaymentSummary 与 PDF，核对期初、备用金及实际付款。',loc))
        if key=='其中已归入 SKU 的上期调整' and values['期初余额'] and 'prior' not in files:
            issues.append(('期初余额未分摊','期初余额',r['依据'],values['期初余额'],'USD','核对上期结算单。负数结转可补对应上期 CSV 追查订单和 SKU。',loc))
    for loc,r in records(wb['结算明细']):
        if not r.get('Partner Item ID') and r.get('Payable to Partner from Sale'):
            issues.append(('SKU 缺失',joined(r.get('Walmart.com Order #'),r.get('Adjustment Description')),joined(r.get('来源文件'),r.get('源行号')),r.get('Payable to Partner from Sale'),'USD','按订单或调整说明核对能否归入具体商品。',loc))
    front(wb,'Walmart · '+date.isoformat(),rules,issues)
