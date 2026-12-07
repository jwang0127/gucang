"""Keep the per-purchase warehouse allocation visible and recalculable in Excel."""
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
import re
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl.utils.datetime import to_excel


def excel_date(value):
    if isinstance(value, (date, datetime, int, float)):
        return value
    try:
        return datetime.fromisoformat(str(value).replace('/', '-'))
    except ValueError:
        return value


def write_formulas(wb, ledger, ship, items, dispatch, assignments, old_dates):
    cache = defaultdict(dict)

    def formula(sheet, coordinate, expression, result):
        cell = sheet[coordinate]
        if isinstance(result, (date, datetime)):
            cell.number_format = 'yyyy-mm-dd hh:mm:ss'
            result = to_excel(result, wb.epoch)
        cache[sheet.title][coordinate] = result
        cell.value = '=' + expression

    touched = {x['采购行ID'] for x in items if x.get('本月匹配件数') and not x.get('确认收入时间')}
    if not touched:
        return cache
    cols = {c.value: c.column_letter for c in ledger[1]}
    # Same summary layout as the manual ledger. Older workbooks have only the historical check.
    audit = [a for a in assignments if a[1] in touched]
    # Keep helper rows aligned with the source sheet's filter/sort by using a separate table
    # beneath the audit notes on 发货差异. Source lookups use the immutable dispatch line ID.
    detail = wb['发货差异']
    first = detail.max_row + 3
    for j,label in enumerate(('归集采购行ID','来源出库行ID','归入底稿件数','归集出库时间','有效采购行ID'),1):
        detail.cell(first,j,label)
    for n,e in enumerate(dispatch,2):
        day = excel_date(e[3])
        if isinstance(day, (date,datetime)):
            ship.cell(n,4).value = day
            ship.cell(n,4).number_format = 'yyyy-mm-dd hh:mm:ss'
    src = "'" + ship.title + "'!"
    end = len(dispatch)+1
    lookup = lambda col,n: f'INDEX({src}${col}$2:${col}${end},MATCH(B{n},{src}$N$2:$N${end},0))'
    for i,(event,key,qty,factor,offset) in enumerate(audit, first+1):
        detail.cell(i,1,key)
        detail.cell(i,2,event+1)
        formula(detail,'C'+str(i),f'IFERROR(MAX(0,MIN({qty},({lookup("H",i)}-{offset})*{factor})),0)',qty)
        when = excel_date(dispatch[event][3])
        formula(detail,'D'+str(i),f'IFERROR(IF({lookup("D",i)}="","",{lookup("D",i)}),"")',when or '')
        formula(detail,'E'+str(i),f'IF(C{i}>0,A{i},"")',key)
    bot = first + len(audit)
    source = "'" + detail.title + "'!"
    def rng(letter):
        return f'{source}${letter}${first+1}:${letter}${bot}'
    for n,x in enumerate(items,2):
        if x['采购行ID'] not in touched:
            continue
        def cell(label):
            return cols[label]+str(n)
        key = cell('采购行ID')
        q = cell('累计已发QTY')
        check = cell('应发-已发CHECK')
        formula(ledger,q,f'SUMIF({rng("A")},{key},{rng("C")})',x['累计匹配件数'])
        if not old_dates[n-2] and x.get('Fulfilled Time'):
            formula(ledger,cell('Fulfilled Time'),f'IFERROR(INDEX({rng("D")},MATCH({key},{rng("E")},0)),"")',excel_date(x['Fulfilled Time']))
        diff = x['应发QTY']-x['累计匹配件数']
        formula(ledger,check,f'ROUND({cell("应发QTY")}-{q},2)',diff)
        # The existing group-level status also surfaces unallocated over-shipments.
        group = cell('数量Check(订单-SKU)')
        formula(ledger,cell('数量状态'),f'IF({group}>0,"超发",IF({group}<0,"未发完",IF({check}>0,"未发完",IF({check}<0,"超发","已发完"))))',
                '超发' if x['数量Check(订单-SKU)']>0 else '未发完' if x['数量Check(订单-SKU)']<0 or diff>0 else '已发完')
    return cache


def save_with_results(wb, dest, cache):
    if not cache:
        wb.save(dest)
        return
    tmp = Path(dest).with_suffix('.tmp')
    wb.save(tmp)
    sheets = {f'xl/worksheets/sheet{wb.sheetnames.index(name)+1}.xml':values for name,values in cache.items()}
    # openpyxl writes formulas without cached values. Preserve their results for
    # the next month's data_only import, including when the file was never opened.
    pattern = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)>(<f>[^<]*</f>)(?:<v\s*/>|<v></v>)</c>')
    try:
        with ZipFile(tmp) as zin, ZipFile(dest,'w',ZIP_DEFLATED) as zout:
            for name in zin.namelist():
                data = zin.read(name)
                if name in sheets:
                    values = dict(sheets[name])
                    def fill(match):
                        address,attrs,f = match.groups()
                        if address not in values:
                            return match[0]
                        v = values.pop(address)
                        t = ' t="str"' if isinstance(v,str) else ''
                        return f'<c r="{address}"{attrs}{t}>{f}<v>{escape(str(v))}</v></c>'
                    data = pattern.sub(fill,data.decode('utf8')).encode('utf8')
                    if values:
                        raise ValueError('公式计算结果未完整写入：'+next(iter(values)))
                zout.writestr(name,data)
    finally:
        tmp.unlink()

