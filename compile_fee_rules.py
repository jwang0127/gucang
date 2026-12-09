"""Compile a reviewed local chart into the minimal browser lookup tables.

Run with the workbook path and an ISO revision date. Review the distinct account
labels before publishing. No source workbook, voucher descriptions or amounts
belong in the repository.
"""
from datetime import date
import argparse
import json
from pathlib import Path
import re

from app.browser.fee_accounts import FeeAccounts


def compile_rules(chart, version):
    # Each source line refers to one D/E/AA/AB/AC rule. Keep the line number so
    # the audit trail is identical to a local upload, even for duplicate rules.
    rows = {}
    for col, index in enumerate((chart.details, chart.summaries, chart.items)):
        for (_, token), entries in index.items():
            if col and not re.fullmatch('[a-f0-9]{64}', token):
                raise ValueError('Unexpected unhashed description')
            for rule, number in entries:
                entry = rows.setdefault(number, [rule, None, None])
                if entry[0] != rule:
                    raise ValueError(f'Conflicting source data at row {number}')
                if col:
                    entry[col] = token
    rules = sorted({row[0] for row in rows.values()})
    for rule in rules:
        if any(re.search(r'https?://|@|\d{9,}|[\r\n]', value) for value in rule):
            raise ValueError('Review account labels before publishing')
    lookup = {rule: i for i, rule in enumerate(rules)}
    sources = [[n, lookup[r], summary, item] for n, (r, summary, item) in sorted(rows.items())]
    return {'version': version.isoformat(), 'rules': rules, 'sources': sources}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('version', type=date.fromisoformat)
    args = parser.parse_args()
    data = compile_rules(FeeAccounts(args.workbook), args.version)
    target = Path(__file__).parent / 'app/browser/fee_rules.json'
    target.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf8')
    print(len(data['rules']), 'rules,', len(data['sources']), 'source rows')
