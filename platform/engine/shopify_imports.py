"""Read standalone gateway exports and retain the chosen evidence in the draft."""
import csv
import io
from itertools import chain
from openpyxl import load_workbook


SOURCES = {'orders':'原始数据', 'paypal': 'PayPal', 'payoneer': 'Payoneer'}
FIELDS = {
    '原始数据': [(name,) for name in ('Name','Financial Status','Currency','Total','Lineitem quantity',
                                      'Lineitem name','Lineitem price','Paid at','Outstanding Balance','Refunded Amount','Payment References')],
    'PayPal': [('日期', 'Date'), ('類型', '类型', 'Type'), ('貨幣', '货币', 'Currency'),
               ('總額', '总额', 'Gross'), ('自訂編號', '自定义编号', 'Custom Number')],
    'Payoneer': [(name,) for name in ('storeName','postingType','merchantTransactionId',
                                      'originalAmount','originalAmountCurrency','billingAmount','payoutDate')],
}


def header_map(row, channel):
    headers = [str(v).strip().lstrip('\ufeff') if v is not None else '' for v in row]
    clean = {v.casefold().replace(' ', ''): i for i, v in enumerate(headers)}
    for names in FIELDS[channel]:
        index = next((clean[n.casefold().replace(' ', '')] for n in names
                      if n.casefold().replace(' ', '') in clean), None)
        if index is None:
            return None
        headers[index] = names[0]
    return headers


def read_table(rows, channel):
    rows = iter(rows)
    for _ in range(30):
        row = next(rows, None)
        if row is None:
            break
        headers = header_map(row, channel)
        if headers:
            data = []
            for row in rows:
                if any(v is not None and v != '' for v in row) and not header_map(row, channel):
                    data.append(list(row[:len(headers)]))
            return headers, data
    return None


def read_report(path, channel):
    if path.suffix.lower()=='.csv':
        raw = path.read_bytes()
        encodings = ('utf-16',) if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else ('utf-8-sig','gb18030','big5')
        for encoding in encodings:
            try:
                text = raw.decode(encoding)
            except UnicodeError:
                continue
            for delimiter in (',','\t',';'):
                result = read_table(csv.reader(io.StringIO(text,newline=''),delimiter=delimiter),channel)
                if result is not None:
                    return result
    elif path.suffix.lower() == '.xlsx':
        book = load_workbook(path,read_only=True,data_only=True)
        try:
            sheets = [s for s in book if s.title.casefold()==channel.casefold()] or book.worksheets
            matches = [table for s in sheets if (table := read_table(s.values,channel)) is not None]
            if len(matches)==1:
                return matches[0]
            if len(matches)>1:
                raise ValueError(f'{channel} 底稿包含多张流水表，请把本期工作表命名为 {channel}。')
        finally:
            book.close()
    expected = '、'.join(aliases[0] for aliases in FIELDS[channel])
    raise ValueError(f'{path.name} 未找到 {channel} 交易流水表头。请检查是否含 {expected}。')


def apply_source_tables(book, tables):
    for name, (headers, rows) in tables.items():
        sheet = book[name] if name in book else book.create_sheet(name)
        sheet.delete_rows(1,sheet.max_row)
        for i, values in enumerate(chain([headers],rows),1):
            for j, value in enumerate(values,1):
                if value is None or value == '':
                    continue
                cell = sheet.cell(i,j,value)
                if isinstance(value,str):
                    cell.data_type = 's'
