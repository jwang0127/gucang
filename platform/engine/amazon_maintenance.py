"""Round-trip Amazon accounting mappings and pre-discount component prices."""
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from sop import compact

HEADERS = {
    'SKU映射': ('SKU','商品简称'),
    '科目映射': ('归集键','科目编码','科目名称'),
    '交易映射': ('交易类型','原始说明','费用明细'),
    '组合分摊': ('组合SKU','组件SKU','每套数量','所有折扣前单价（USD）'),
}


def read_tables(book, names):
    tables = {}
    for name in names:
        sheet = book[name]
        sheet.reset_dimensions()
        rows = iter(sheet.values)
        headers = HEADERS[name]
        if tuple(next(rows, ())[:len(headers)]) != headers:
            raise ValueError('请保留维护表原始表头：'+name)
        table = {}
        for i, row in enumerate(rows, 2):
            row = [str(v).strip() if v is not None else '' for v in row[:len(headers)]]
            row += ['']*(len(headers)-len(row))
            if not any(row):continue
            if not row[0]:raise ValueError(f'{name} 第 {i} 行缺少标识')
            key = tuple(row[:2]) if name in ('交易映射','组合分摊') else row[0]
            if key in table and table[key]!=row:raise ValueError(f'{name} 第 {i} 行映射冲突')
            table[key]=row
        tables[name]=list(table.values())
    return tables


def merge_tables(profile, tables):
    sku=profile.setdefault('sku',{})
    for code,model in tables.get('SKU映射',[]):
        if model:sku[compact(code)]=model
    accounts=profile.setdefault('accounts',{})
    for key,code,name in tables.get('科目映射',[]):
        if bool(code)!=bool(name):raise ValueError('科目编码、名称请成对填写：'+key)
        if code:accounts[key]=[code,name]
    rules={(r[0],r[1] or ''):r for r in profile.get('rules',[])}
    for typ,desc,category in tables.get('交易映射',[]):
        if category:rules[typ,desc]=[typ,desc,category,'维护表']
    profile['rules']=list(rules.values())
    bundles=defaultdict(list)
    for kit,component,quantity,price in tables.get('组合分摊',[]):
        if not component and not price:continue
        if not component:raise ValueError('请填写组件 SKU：'+kit)
        try:
            n=Decimal(quantity)
            p=Decimal(price) if price else None
            if not n.is_finite() or not 0<n<=1000 or n!=int(n) or (p is not None and (not p.is_finite() or p<=0)):
                raise ValueError()
        except (InvalidOperation, ValueError):raise ValueError('请填写正整数数量及正数折前单价：'+kit+' / '+component)
        bundles[compact(kit)].append([compact(component),int(n),price])
    for kit,parts in bundles.items():
        if len({sku for sku,_,_ in parts})!=len(parts):raise ValueError('组合内重复组件：'+kit)
        if any(p for _,_,p in parts) and len(parts)<2:raise ValueError('组合至少需要两种组件：'+kit)
    profile.setdefault('bundleRules',{}).update(bundles)
    return profile


def read(path, profile, site='US'):
    book=load_workbook(path,read_only=True,data_only=True)
    try:
        if any(name not in book for name in HEADERS):raise ValueError('请选择从 Amazon 月结结果下载的映射与分摊维护表')
        if '本期' not in book:raise ValueError('维护表缺少适用月份')
        if (book['本期']['B2'].value or 'US')!=site:raise ValueError('维护表与当前站点不一致')
        profile['bundleMonth']=str(book['本期']['B1'].value)
        profile['maintenanceMonth']=profile['bundleMonth']
        return merge_tables(profile,read_tables(book,HEADERS))
    finally:book.close()


def write_sheet(sheet, name, rows):
    sheet.append(HEADERS[name])
    for values in rows:
        sheet.append(values)
        for c in sheet[sheet.max_row]:
            if c.data_type=='f':c.data_type='s'
    for c in sheet[1]:c.font=Font(bold=True,color='184D52')
    for i,w in enumerate({'SKU映射':[35,24],'科目映射':[48,20,32],'交易映射':[25,65,32],'组合分摊':[32,25,18,30]}[name],1):
        sheet.column_dimensions[get_column_letter(i)].width=w
    if name=='科目映射':
        for c in sheet['B']:c.number_format='@'
    sheet.freeze_panes='A2'
    sheet.auto_filter.ref=sheet.dimensions


def export(data, dest):
    wb=Workbook()
    wb.remove(wb.active)
    for name,rows in data['maintenance'].items():
        sheet=wb.create_sheet(name)
        write_sheet(sheet,name,rows)
        status_col=len(HEADERS[name])+1
        sheet.cell(1,status_col,'维护状态')
        sheet.column_dimensions[get_column_letter(status_col)].width=16
        for i,values in enumerate(rows,2):
            ready=bool(values[-1]) and (name!='科目映射' or bool(values[1]))
            sheet.cell(i,status_col,'已填写' if ready else '待维护')
        sheet.auto_filter.ref=sheet.dimensions
    wb.create_sheet('本期').append(['适用月份',data['month'][:7]])
    wb['本期'].append(['适用站点',data.get('site','US')])
    wb.save(dest)
