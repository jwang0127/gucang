"""Pack the optional OCR runtime for both HTTPS and file:// use."""
import argparse
import base64
import gzip
import hashlib
import json
import shutil
from pathlib import Path

parser = argparse.ArgumentParser()
parser.add_argument("core", type=Path, help="tesseract.js-core 7.0.0 package")
parser.add_argument("english", type=Path, help="eng.traineddata from tesseract-ocr/tessdata_fast")
args = parser.parse_args()
model = args.english.read_bytes()
if hashlib.sha256(model).hexdigest() != "7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2":
    raise ValueError("Unexpected English model checksum")
out = Path(__file__).resolve().parent / "app/browser/ocr"
out.mkdir(exist_ok=True)
assets = {"code": (args.core/"tesseract-core-lstm.js").read_bytes(),
          "wasm": (args.core/"tesseract-core-lstm.wasm").read_bytes(), "english": model}
packed = {key: base64.b64encode(gzip.compress(data, mtime=0)).decode() for key,data in assets.items()}
notice = "// tesseract.js-core 7.0.0 and tesseract-ocr/tessdata_fast (eng), Apache-2.0. See LICENSE.\n"
(out/"assets.js").write_text(notice+"globalThis.gcOcrAssets="+json.dumps(packed)+";\n",encoding="utf-8")
shutil.copyfile(args.core/"LICENSE",out/"LICENSE")
