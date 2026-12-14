"""Package only reviewed Python modules and the public field schema."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo
from base64 import b64encode
from io import BytesIO

root = Path(__file__).resolve().parent
files = ('shopify_imports.py', 'shopify_orders.py', 'shopify_web.py', 'shopify_gateway.py', 'web_jobs.py', 'kickstarter.py', 'kickstarter_receivables.py', 'kickstarter_formulas.py', 'kickstarter_mapping.json', 'walmart.py', 'amazon.py', 'amazon_market.py', 'amazon_template.py', 'amazon_mapping.py', 'amazon_maintenance.py', 'amazon-base.xlsx', 'amazon-schema.json', 'Los_Angeles.tzif', 'pdf_browser.py', 'pdf_fields.py', 'tiktok.py', 'tiktok_pivots.py', 'tiktok_view.py', 'tiktok_review.py',
         'sop.py', 'aftersales.py', '匹配规则.json')
files += ('sku_order.py', 'tiktok_template.py', 'tiktok-layout.zip')
payload = BytesIO()
with ZipFile(payload, 'w', ZIP_DEFLATED) as archive:
    for name in files:
        # Keep the download cache valid after a checkout or an unchanged rebuild.
        path = root / 'engine' / name
        content = path.read_bytes()
        if path.suffix in ('.py', '.json'):
            content = content.replace(b'\r\n', b'\n')
        archive.writestr(ZipInfo(name), content, compress_type=ZIP_DEFLATED)
(root / 'app-data.js').write_text(
    "globalThis.platformArchive='" + b64encode(payload.getvalue()).decode('ascii') + "';", encoding='utf8')

# The old startup.js remains available to cached HTML documents.
import runpy
runpy.run_path(str(root.parent/'build_pages.py'),run_name='__main__')
