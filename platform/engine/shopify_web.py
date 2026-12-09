"""Run a Shopify month close in the browser's isolated, per-job filesystem."""
import json
import re
import shutil
from pathlib import Path

from openpyxl import load_workbook
from shopify_imports import SOURCES, read_report
from shopify_orders import (_read_gateway_sheet_rows, load_gateway_data,
                            generate_accounting_voucher, load_ok_xlsm_as_snapshot,
                            process_month, write_accounting_voucher)


def configuration(path, site):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '站点配置' not in book:
            raise ValueError('文件缺少「站点配置」工作表。')
        cfg = book['站点配置']
        if str(cfg['B1'].value).strip().upper() != site:
            raise ValueError('工作簿站点与当前入口不一致，请检查「站点配置」B1。')
        month = str(cfg['B3'].value or '').strip()
        if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', month):
            raise ValueError('请在「站点配置」B3 填写结算月，格式为 YYYY-MM。')
        return month, set(book.sheetnames)
    finally:
        book.close()


def previous_items(paths, site, month):
    periods = {}
    for role, path in paths.items():
        if role != 'prior' and not role.startswith('prior_'):
            continue
        is_book = path.suffix.lower() != '.json'
        if is_book:
            period, sheets = configuration(path, site)
            if '订单明细' not in sheets:
                raise ValueError('往月定稿缺少「订单明细」。')
            items = load_ok_xlsm_as_snapshot(path, site, period)
        else:
            snap = json.loads(path.read_text('utf-8-sig'))
            if not isinstance(snap, dict) or snap.get('site') != site:
                raise ValueError('往月快照与本站不符。')
            period, items = snap.get('settlement_month'), snap.get('items')
            if not isinstance(items, dict) or not all(isinstance(row,dict) for row in items.values()):
                raise ValueError('快照缺少订单明细。')
        if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', str(period)) or period >= month:
            raise ValueError('请选择结算月之前的历史定稿或最终快照。')
        bucket = periods.setdefault(period,{})
        if is_book in bucket:
            raise ValueError(f'{period} 有多个同类历史文件，请保留一个定稿版本。')
        bucket[is_book] = items
    if not periods:
        raise ValueError('请选择历史定稿或最终快照，首次建账请勾选首次。')
    merged = {}
    for period in sorted(periods):
        versions = periods[period]
        merged.update(versions[True] if True in versions else versions[False])
    return merged


def export_fees(book, site, month, catalog):
    from fee_accounts import write_expenses
    platform = f'Shopify（{site}）'
    _, gateway = load_gateway_data(*_read_gateway_sheet_rows(book), site)
    expense = []
    for ref, records in gateway.items():
        for record in records:
            day = record['date']
            if not day or day.strftime('%Y-%m') != month:
                continue
            for label, value, currency in record.get('fees', ()):
                if not value:
                    continue
                detail = '平台佣金' if label == 'Shopify Payments Fee' else '网关手续费'
                expense.append((label, value, currency or '待核', ref, record['source_file'],
                                catalog.match(platform, label, detail)))
    for title in ('费用科目明细', '费用科目汇总'):
        if title in book:
            del book[title]
    write_expenses(book, catalog, expense)


def generate(paths, site, action, first_month, folder, progress, keep_voucher=False, fee_accounts=None):
    source = paths['book']
    month, sheets = configuration(source, site)
    required = {'简称映射'} if action == 'process' else {'订单明细','按订单汇总'}
    if action == 'process':
        for role, name in SOURCES.items():
            if role not in paths and name not in sheets:
                raise ValueError(f'请上传{name}底稿，或在工作簿中提供「{name}」工作表。')
    if required - sheets:
        raise ValueError('工作簿缺少：'+'、'.join(sorted(required-sheets)))
    currency = 'USD' if site == 'US' else 'CAD'
    prior = previous_items(paths, site, month) if action == 'process' and not first_month else {}
    suffix = '月结草稿' if action == 'process' else '审核定稿'
    dest = folder / f'Shopify（{site}）{month} {suffix}.xlsx'
    shutil.copyfile(source, dest)
    if 'discounts' in paths:
        shutil.copyfile(paths['discounts'], folder / 'Discounts_Export_current.xlsx')
    missing = []
    if action == 'process':
        tables = {name:read_report(paths[role],name) for role,name in SOURCES.items() if role in paths}
        _, _, missing, matched_site = process_month(str(dest), prior, tables)
    # Read original formula caches before an Excel writer invalidates them.
    voucher_source = dest if action == 'process' else source
    fee_export = (lambda book: export_fees(book, site, month, fee_accounts)) if fee_accounts else None
    progress()
    if action == 'finalize' and keep_voucher:
        if '会计凭证底稿' not in sheets:
            raise ValueError('工作簿缺少已审核的「会计凭证底稿」，请改选重算凭证。')
        book = load_workbook(source, keep_vba=False)
        if fee_export:
            fee_export(book)
        book.save(dest)
        book.close()
    else:
        _, voucher = generate_accounting_voucher(str(voucher_source), settle_month=month)
        write_accounting_voucher(str(dest), voucher, site, fee_export=fee_export)
    snap_path = None
    if action == 'finalize':
        items = load_ok_xlsm_as_snapshot(source)
        snap_path = folder / f'snapshot_{site}_{month}.json'
        snap_path.write_text(json.dumps(dict(site=site, currency=currency, settlement_month=month,
                                            items=items), ensure_ascii=False), encoding='utf8')
    book = load_workbook(source if action=='finalize' and keep_voucher else dest, read_only=True, data_only=True)
    try:
        rows = [r for r in book['按订单汇总'].iter_rows(min_row=3,values_only=True) if r[0]]
        total = sum(float(r[12] or 0) for r in rows)
        voucher_total = sum(float(r[3] or 0) for r in book['会计凭证底稿'].iter_rows(min_row=3,values_only=True) if r[1])
    finally:
        book.close()
    message = f'{month} · {len(rows)} 个订单 · 订单实收 {currency} {total:,.2f} · 凭证实收 {currency} {voucher_total:,.2f}'
    if action == 'process':
        for role, name in SOURCES.items():
            label = 'Shopify 订单' if role=='orders' else name
            source_name = paths[role].name if role in paths else f'工作簿「{name}」'
            count = f'（本站有效流水 {matched_site[name]} 条）' if name in matched_site else ''
            message += f' · {label}：{source_name}{count}'
    if missing:
        message += ' · 未提供匹配规则的折扣码：'+'、'.join(missing)
    return dict(file=str(dest), summary=message, snapshot=str(snap_path) if snap_path else None)
