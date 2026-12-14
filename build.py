"""Rebuild the browser's local Python application archive from public source files."""
import base64
import argparse
import hashlib
import runpy
import gzip
import io
import json
import re
import tarfile
from urllib.request import urlopen
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import et_xmlfile
import openpyxl
import pypdf

root = Path(__file__).resolve().parent
parser = argparse.ArgumentParser()
parser.add_argument("--runtime", type=Path, help="已下载的 Pyodide 0.27.7 npm 软件包")
args = parser.parse_args()
if args.runtime:
    runtime = args.runtime.read_bytes()
else:
    with urlopen("https://registry.npmjs.org/pyodide/-/pyodide-0.27.7.tgz", timeout=60) as response:
        runtime = response.read()
checksum = base64.b64encode(hashlib.sha512(runtime).digest()).decode()
if checksum != "RUSVJlhQdfWfgO9hVHCiXoG+nVZQRS5D9FzgpLJ/VcgGBLSAKoPL8kTiOikxbHQm1kRISeWUBdulEgO26qpSRA==":
    raise ValueError("Pyodide 运行时与发布包校验值不符")
with tarfile.open(fileobj=io.BytesIO(runtime)) as packed:
    assets = {}
    for name in ("pyodide.js", "pyodide.asm.js", "pyodide.asm.wasm", "python_stdlib.zip", "pyodide-lock.json"):
        assets[name] = base64.b64encode(packed.extractfile("package/" + name).read()).decode("ascii")
# The downloaded HTML contains the same dashboard as the web viewer and runs offline.
viewer = root / "app/browser"
report = (viewer / "report-view.html").read_text("utf-8")
report = re.sub(r'<link rel="stylesheet" href="([\w.-]+)\?[^"]+">',
                lambda m: "<style>" + (viewer / m[1]).read_text("utf-8") + "</style>", report)
report = re.sub(r'<script src="([\w.-]+)\?[^"]+"></script>',
                lambda m: "<script>" + (viewer / m[1]).read_text("utf-8") + "</script>", report)
(root / "app/report.html").write_text(report, encoding="utf-8")
buffer = io.BytesIO()
with ZipFile(buffer, "w", ZIP_DEFLATED) as archive:
    for package in (et_xmlfile, openpyxl, pypdf):
        directory = Path(package.__file__).parent
        for path in sorted(directory.rglob("*.py")):
            archive.write(path, "lib/" + path.relative_to(directory.parent).as_posix())
        for info in directory.parent.glob(directory.name + "-*.dist-info"):
            for path in sorted(info.rglob("*")):
                if path.is_file() and ("license" in str(path.relative_to(info)).lower() or path.name == "METADATA"):
                    archive.write(path, "lib/" + path.relative_to(directory.parent).as_posix())
    for rel in ("app/fees.py", "app/reconcile.py", "app/containers.py", "app/feishu_review.py", "app/report.html", "app/browser/browser_jobs.py", "app/browser/fee_board.py", "app/browser/fee_accounts.py", "app/browser/fee_rules.json", "app/browser/fee_evidence.py", "app/browser/pivot_editor.py", "app/browser/workbook_notes.py"):
        archive.write(root / rel, "app/" + Path(rel).name)
assets["app.zip"] = base64.b64encode(buffer.getvalue()).decode("ascii")
(root / "app/browser/engine-data.js").write_text("globalThis.gcAssets=" + json.dumps(assets) + ";", encoding="utf-8")

# The single script also works from file://. The website fetches compact,
# content-addressed parts so changing the billing rules can reuse the runtime.
parts_dir = root / "app/browser/engine"
parts_dir.mkdir(exist_ok=True)
manifest = {}
for name, encoded in assets.items():
    compressed = gzip.compress(base64.b64decode(encoded), compresslevel=9, mtime=0)
    version = hashlib.sha256(compressed).hexdigest()[:20]
    filename = f"{name}.{version}.bin"
    (parts_dir / filename).write_bytes(compressed)
    manifest[name] = {"file": filename, "size": len(compressed)}
(parts_dir / "manifest.js").write_text("globalThis.gcEngineParts=" + json.dumps(manifest) + ";\n", encoding="utf-8")

runpy.run_path(str(root/"build_pages.py"),run_name="__main__")
