"""Stable display order, independent of quantity, price and allocation order."""
import re
from unicodedata import normalize

MODELS = ('T2', 'R1', 'S1', 'X1', 'C1', 'A2')


def mic_variant(*hints):
    """Use explicit single/dual evidence only. Never infer a pack from order qty."""
    found = set()
    for hint in hints:
        v = normalize('NFKC', str(hint or '')).upper()
        if re.search(r'单(?:支|个)?(?:话筒|麦克风)|\bSINGLE\s*MIC|(?<![A-Z0-9])1\s*MIC(?:ROPHONE)?S?\b|MIC[-_ ]?1(?!\d)', v):
            found.add('A2单话筒')
        if re.search(r'双(?:支|个)?(?:话筒|麦克风)|\bDUAL\s*MIC|(?<![A-Z0-9])2\s*MIC(?:ROPHONE)?S?\b|MIC[-_ ]?2(?!\d)', v):
            found.add('A2双话筒')
    return next(iter(found)) if len(found) == 1 else None


def sku_rank(value):
    s = normalize('NFKC', str(value or '')).strip().upper()
    mic = mic_variant(s)
    if mic:
        return 6 if mic == 'A2单话筒' else 7
    if re.search('话筒|麦克风|MICROPHONE|^MIC', s):
        return 8
    for n, name in enumerate(MODELS):
        if re.search(r'(?<![A-Z0-9])'+name+r'(?![0-9])', s):
            return n
    if s in ('HUB','MUSIC HUB','MUSICHUB') or s.startswith('MUSICHUB1'):
        return 4
    if re.match(r'^A1(?!\d)', s):
        return 5
    return 99 if s in ('','未分配','待分配','未匹配','(空白)') else 9
