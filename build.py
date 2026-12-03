"""Rebuild the browser's local Python application archive from public source files."""
import base64
import io
import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import et_xmlfile
import openpyxl
import pypdf

root = Path(__file__).resolve().parent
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
    for rel in ("app/fees.py", "app/reconcile.py", "app/report.html", "app/browser/browser_jobs.py"):
        archive.write(root / rel, "app/" + Path(rel).name)
assets = {"app.zip": base64.b64encode(buffer.getvalue()).decode("ascii")}
(root / "app/browser/engine-data.js").write_text("globalThis.gcAssets=" + json.dumps(assets) + ";", encoding="utf-8")
