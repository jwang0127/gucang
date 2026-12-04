"""Package only reviewed Python modules and the public field schema."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from base64 import b64encode
from io import BytesIO

root = Path(__file__).resolve().parent
files = ('web_jobs.py', 'kickstarter.py', 'kickstarter_mapping.json', 'walmart.py', 'amazon.py', 'pdf_browser.py', 'pdf_fields.py', 'tiktok.py',
         'sop.py', 'aftersales.py', '匹配规则.json')
payload = BytesIO()
with ZipFile(payload, 'w', ZIP_DEFLATED) as archive:
    for name in files:
        archive.write(root / 'engine' / name, name)
(root / 'app-data.js').write_text(
    "globalThis.platformArchive='" + b64encode(payload.getvalue()).decode('ascii') + "';", encoding='utf8')
