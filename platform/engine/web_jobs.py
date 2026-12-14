from datetime import date,datetime
from decimal import Decimal
import json
from pathlib import Path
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

def export_amazon(data, fee_accounts, keep_profile):
    from amazon_template import write
    from amazon_maintenance import export
    label = 'Amazon（'+data['site']+'）'
    period = data['month'][:7]
    dest = Path('/job')/(label+period.replace('-','.')+' OK.xlsx')
    maintenance = dest.with_name(label+' '+period+' 映射与分摊维护表.xlsx')
    review = write(data, dest, fee_accounts=fee_accounts)
    export(data, maintenance)
    # Keep the full transaction and audit data in Python. Only small metadata crosses to JS.
    order_col = data['fields'].index('order id')
    return json.dumps(dict(file=str(dest),maintenancePath=str(maintenance),month=period,
        templateProfile=data['templateProfile'] if keep_profile else None,
        orderIds=list(dict.fromkeys(str(row[order_col]) for row in data['rawRows'] if row[order_col])),
        summary=f"{period} · {len(data['rawRows'])} 条结算明细",
        total=f"{data['currency']} {data['totals'][0]:.2f}",review=review),
        default=json_value,ensure_ascii=False)
