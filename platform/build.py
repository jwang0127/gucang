"""Package only reviewed Python modules and the public field schema."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from base64 import b64encode
from io import BytesIO
import hashlib
import re

root = Path(__file__).resolve().parent
files = ('shopify_imports.py', 'shopify_orders.py', 'shopify_web.py', 'shopify_gateway.py', 'web_jobs.py', 'kickstarter.py', 'kickstarter_receivables.py', 'kickstarter_formulas.py', 'kickstarter_mapping.json', 'walmart.py', 'amazon.py', 'amazon_market.py', 'amazon_template.py', 'amazon_mapping.py', 'amazon_maintenance.py', 'amazon-base.xlsx', 'amazon-schema.json', 'Los_Angeles.tzif', 'pdf_browser.py', 'pdf_fields.py', 'tiktok.py', 'tiktok_pivots.py', 'tiktok_view.py', 'tiktok_review.py',
         'sop.py', 'aftersales.py', '匹配规则.json')
files += ('sku_order.py', 'tiktok_template.py', 'tiktok-layout.zip')
payload = BytesIO()
with ZipFile(payload, 'w', ZIP_DEFLATED) as archive:
    for name in files:
        archive.write(root / 'engine' / name, name)
(root / 'app-data.js').write_text(
    "globalThis.platformArchive='" + b64encode(payload.getvalue()).decode('ascii') + "';", encoding='utf8')

# Once the form is interactive, all platform-specific code is already available.
# Keep app-data.js available for pages opened before this release.
entry = "\n".join((root / name).read_text("utf8") for name in
                  ("app-data.js", "amazon-layout.js", "client.js"))
(root / "startup.js").write_bytes(entry.encode("utf8"))
version = hashlib.sha256(entry.encode("utf8")).hexdigest()[:12]
page = root / "index.html"
html, count = re.subn(r'<script src="(?:client|startup)\.js\?v=[^"]+"></script>',
                      f'<script src="startup.js?v={version}"></script>', page.read_text("utf8"))
if count != 1:
    raise ValueError("平台入口脚本未找到")
page.write_text(html, encoding="utf8")
