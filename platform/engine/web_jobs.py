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

def prepare_job(mode,files,progress=None,fee_accounts=None):
    paths={k:Path(v) for k,v in files.items()}
    profile=json.loads(paths['rules'].read_text('utf-8-sig')) if 'rules' in paths else {}
    if not isinstance(profile,dict):raise ValueError('规则文件应为 JSON 对象')
    if mode=='tiktok':
        tiktok.SKU_IDS.update(profile.get('tiktok',{}).get('sku',{}))
        tiktok.VERIFIED_SHIPPING.update(tuple(s) for s in profile.get('tiktok',{}).get('shipping',[]))
        return tiktok.generate(paths['income'],paths.get('orders'),Path('/job'),paths.get('bank'),paths.get('returns'),progress=progress,history_path=paths.get('history'),fee_accounts=fee_accounts)
    from amazon_mapping import reference,apply
    from amazon_market import MARKETS, SHARED_SKUS
    site=MARKETS[mode][0]
    amazon.CFG=json.loads((amazon.HERE/'匹配规则.json').read_text('utf8'))
    amazon.CFG['mode']=mode
    base=reference(paths['template']) if 'template' in paths else (json.loads(paths['saved_template'].read_text('utf8')) if 'saved_template' in paths else {})
    if 'maintenance' in paths:
        from amazon_maintenance import read
        base=read(paths['maintenance'],base,site)
        base.setdefault('name','本机维护表')
    if 'amazon' in profile:
        # Only shop-level mapping fields are user-configurable; typed source columns are fixed.
        for field in ('sku','bundles','rules','component_sets','packs','models','expense_dimensions'):
            if field in profile['amazon']:amazon.CFG[field]=profile['amazon'][field]
    if site!='US':
        base['sku']={**SHARED_SKUS,**amazon.CFG['sku'],**base.get('sku',{})}
    apply(amazon.CFG,base)
    amazon.CFG['maintenance_upload']='maintenance' in paths
    data=amazon.prepare(paths['csv'],paths['pdf'],paths.get('sales'),Path('/job'),paths.get('evidence'),archive=paths.get('archive'),reference_book=paths.get('template'))
    if 'rules' in paths:
        import hashlib
        data['hashes'][paths['rules'].name]=hashlib.sha256(paths['rules'].read_bytes()).hexdigest()
    data['templateProfile']=base
    return data

def write_amazon(commands,data,dest,fee_accounts=None):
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
    from amazon_template import write
    return write(data, dest, extra=wb, fee_accounts=fee_accounts)
