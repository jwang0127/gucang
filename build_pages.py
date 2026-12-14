"""Inline the small page UI, with exact CSP hashes. Workers still load the engine on demand."""
import base64
import hashlib
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parent


def build_page(folder, name='index'):
    html = (folder/(name+'.template.html')).read_text('utf8')
    if 'ARCHIVE_VERSION' in html:
        wrapper = (folder/'app-data.js').read_text('ascii')
        archive = base64.b64decode(wrapper.split("'")[1],validate=True)
        (folder/'platform.bin').write_bytes(archive)
        digest = hashlib.sha256(archive).hexdigest()
        html = html.replace('ARCHIVE_VERSION',digest).replace('ARCHIVE_BYTES',str(len(archive)))
    for element,pattern,sep in (
            ('style', r'<link rel="stylesheet" href="([^"?]+)(?:\?[^"]*)?">', '\n'),
            ('script', r'<script src="([^"?]+)(?:\?[^"]*)?"></script>', '\n;\n')):
        paths = re.findall(pattern, html)
        if not paths:
            raise ValueError('Missing '+element+' files')
        body = sep.join((folder/p).read_text('utf8').rstrip() for p in paths)
        if '</'+element in body.lower():
            raise ValueError('Closing tag in '+element+' source')
        sha = base64.b64encode(hashlib.sha256(body.encode('utf8')).digest()).decode()
        directive = element+'-src '
        html = html.replace(directive,directive+"'sha256-"+sha+"' ",1)
        first = re.search(pattern,html)
        html = html[:first.start()]+f'<{element}>{body}</{element}>'+re.sub(pattern,'',html[first.end():])
    (folder/(name+'.html')).write_bytes(html.encode('utf8'))


if __name__=='__main__':
    build_page(ROOT, 'warehouse')
    for folder in (ROOT, ROOT/'platform'):
        build_page(folder)
