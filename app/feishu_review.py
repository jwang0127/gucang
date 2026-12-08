"""Look up exact business identifiers in the two reconciliation registers."""
import csv
import re
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

SOURCES = {
    "samples": ("样机申请统计", ("单号", "单号2")),
    "cases": ("全平台退货管理", ("订单号", "退件参考号", "退货跟踪号")),
}
DOCUMENT_FIELDS = ("订单号", "退货单号", "平台单号", "平台订单号", "订单参考号", "退货单参考号",
                   "原订单参考号", "参考号", "跟踪号", "物流跟踪号", "退货跟踪号", "运单号")


def identifiers(values):
    for value in values:
        if isinstance(value, (tuple, list)):
            yield from identifiers(value)
            continue
        text = re.sub(r"\[([^\]]+)\]\(https?://[^)]*\)", r"\1", str(value or ""), flags=re.I)
        for token in re.split(r"[\s,，;；、/：:]+", text.upper().strip()):
            token = token.lstrip("#")
            if len(token) >= 4 and re.fullmatch(r"[A-Z0-9_-]+", token) and re.search(r"\d", token):
                yield token


def read_export(path, fields):
    path = Path(path)
    def records(rows):
        for number, row in enumerate(rows, 1):
            header = [str(x or "").strip() for x in row]
            if set(fields) <= set(header):
                for line, data in enumerate(rows, number + 1):
                    yield str(line), dict(zip(header, data))
                return
            if number >= 12:
                break
        raise ValueError("缺少表头：" + "、".join(fields))
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            yield from records(iter(csv.reader(stream)))
    else:
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet in book:
                sheet.reset_dimensions()
                header_area = sheet.iter_rows(max_row=12, values_only=True)
                if any(set(fields) <= set(row) for row in header_area):
                    yield from records(iter(sheet.values))
                    return
            raise ValueError("缺少表头：" + "、".join(fields))
        finally:
            book.close()


class Registers:
    def __init__(self):
        self.index = {}
        self.errors = {}

    def load(self, key, rows):
        index = defaultdict(set)
        for location, record in rows:
            for token in identifiers(record.get(f) for f in SOURCES[key][1]):
                index[token].add(str(location))
        self.index[key] = index

    def check(self, values):
        keys = set(identifiers(values))
        result = {}
        matches = 0
        for key, (name, _) in SOURCES.items():
            if key not in self.index:
                result[name] = self.errors.get(key, "未提供")
                continue
            hits = sorted({r for token in keys for r in self.index[key].get(token, ())})
            result[name] = "、".join(hits) or "未匹配"
            matches += len(hits)
        if len(self.index) != len(SOURCES):
            status = "待补飞书来源"
        elif matches:
            status = "有登记，核对商品和实收"
        else:
            status = "两表已查，待补业务凭证"
        return {"查证进度": status, **result}


def from_files(config):
    sources = Registers()
    for key, (_, fields) in SOURCES.items():
        if config.get(key):
            try:
                sources.load(key, read_export(config[key], fields))
            except Exception as exc:
                sources.errors[key] = "读取失败：" + str(exc)
    return sources
