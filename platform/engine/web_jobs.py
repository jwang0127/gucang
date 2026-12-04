from copy import copy
from datetime import date,datetime
from decimal import Decimal
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
from openpyxl.utils import get_column_letter,range_boundaries
import amazon
import tiktok

def json_value(v):
    if isinstance(v,Decimal):return float(v)
    if isinstance(v,datetime):return v.isoformat(sep=' ')
    if isinstance(v,date):return v.isoformat()
    raise TypeError(type(v).__name__)

def prepare_job(mode,files,progress=None):
    paths={k:Path(v) for k,v in files.items()}
    profile=json.loads(paths['rules'].read_text('utf-8-sig')) if 'rules' in paths else {}
    if not isinstance(profile,dict):raise ValueError('规则文件应为 JSON 对象')
    if mode=='tiktok':
        tiktok.SKU_IDS.update(profile.get('tiktok',{}).get('sku',{}))
        tiktok.VERIFIED_SHIPPING.update(tuple(s) for s in profile.get('tiktok',{}).get('shipping',[]))
        return tiktok.generate(paths['income'],paths.get('orders'),Path('/job'),paths.get('bank'),paths.get('returns'),progress=progress,with_view=True,history_path=paths.get('history'))
    if 'amazon' in profile:
        # Only shop-level mapping fields are user-configurable; typed source columns are fixed.
        for field in ('sku','bundles','rules','component_sets','packs','models','expense_dimensions'):
            if field in profile['amazon']:amazon.CFG[field]=profile['amazon'][field]
    data=amazon.prepare(paths['csv'],paths['pdf'],paths.get('sales'),Path('/job'),paths.get('evidence'),archive=paths.get('archive'))
    if 'rules' in paths:
        import hashlib
        data['hashes'][paths['rules'].name]=hashlib.sha256(paths['rules'].read_bytes()).hexdigest()
    return data

def write_amazon(commands,data,dest):
    wb=Workbook();wb.remove(wb.active)
    for kind,name,*args in commands:
        if kind=='sheet':
            wb.create_sheet(name);continue
        ws=wb[name]
        if kind=='write':
            r,c,rows=args
            for i,row in enumerate(rows,r):
                for j,v in enumerate(row,c):
                    if v is not None:tiktok.safe_cell(ws,i,j,v)
            continue
        if kind=='widths':
            for i,w in enumerate(args[0],1):ws.column_dimensions[get_column_letter(i)].width=w
            continue
        if kind=='freeze':
            ws.freeze_panes='A'+str(args[0]+1);continue
        addr=args[0]
        lo,top,hi,bottom=range_boundaries(addr)
        if top>bottom or lo>hi:continue
        if kind=='formulas':
            for i,line in enumerate(args[1],top):
                for j,v in enumerate(line,lo):ws.cell(i,j).value=v
            continue
        if kind=='width':
            ws.column_dimensions[get_column_letter(lo)].width=args[1];continue
        for row in ws.iter_rows(min_row=top,max_row=bottom,min_col=lo,max_col=hi):
            for cell in row:
                if kind=='format':cell.number_format=args[1]
                elif kind in ('fill','band'):
                    cell.fill=PatternFill('solid',fgColor='214D49' if kind=='band' else args[1].lstrip('#'))
                    if kind=='band':cell.font=Font(name='Microsoft YaHei',bold=True,color='FFFFFF')
                elif kind=='bold':
                    f=copy(cell.font);f.bold=args[1];cell.font=f
        if kind=='band':ws.row_dimensions[top].height=23
    wb.active=wb.sheetnames.index('汇总')
    wb.calculation.fullCalcOnLoad=True
    # Cache the detail formulas so readers without a calculation engine can still audit the classification.
    from collections import defaultdict
    cache=defaultdict(dict)
    start=len(data['pre'])+2
    for i,r in enumerate(data['detail'],start):
        cache['二次整理']['F'+str(i)]=r['model'];cache['二次整理']['G'+str(i)]=r['cat']
    for i,(typ,desc,category) in enumerate(data['maps'],2):cache['匹配表']['C'+str(i)]=typ+(desc or '')
    categories=defaultdict(lambda:[Decimal(0)]*3)
    measures=[data['fields'].index(k) for k in ('other transaction fees','other','total')]
    for line in data['detail']+data['held']:
        for j,idx in enumerate(measures):categories[line['cat']][j]+=Decimal(str(line['raw'][idx] or 0))
    for i,cat in enumerate(data['categories'],3):
        for c,v in zip('BCD',categories[cat]):cache['汇总'][c+str(i)]=v
    for j,c in enumerate('BCD'):cache['汇总'][c+str(3+len(data['categories']))]=sum(v[j] for v in categories.values())
    from browser_jobs import pivot
    ledger=wb["费用及收支明细"]
    pivot(wb,wb.create_sheet("结算透视"),"Amazon 收支明细（USD）",ledger,"明细科目",["金额 USD"],["归属 SKU","交易类型","交易状态"])
    from workbook_notes import amazon as add_notes
    add_notes(wb,data)
    temp=dest.with_name('base.xlsx');wb.save(temp)
    tiktok.cache_sheets(temp,dest,wb,cache)

