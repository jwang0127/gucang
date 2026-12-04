"""Build a user-selected Excel pivot from the exported workbook's actual source rows."""
from io import BytesIO
from pathlib import PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import range_boundaries
from openpyxl.styles.numbers import BUILTIN_FORMATS
from browser_jobs import pivot, sheet

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def source_options(filename):
    with ZipFile(filename) as archive:
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels.findall(REL+"Relationship")}
        book = ET.fromstring(archive.read("xl/workbook.xml"))
        caches = {}
        for entry in book.iter(NS+"pivotCache"):
            path = targets[entry.get(RID)]
            path = path.lstrip("/") if path.startswith("/") else str(PurePosixPath("xl") / path)
            cache = ET.fromstring(archive.read(path))
            src = cache.find(".//"+NS+"worksheetSource")
            if src is None or not src.get("ref") or not src.get("sheet"):
                continue
            names = [f.get("name") for f in cache.find(NS+"cacheFields")]
            left, _, right, _ = range_boundaries(src.get("ref"))
            caches[entry.get("cacheId")] = (src.get("sheet"),src.get("ref"),names[:right-left+1])
        options = {}
        for path in archive.namelist():
            if not path.startswith("xl/pivotTables/pivotTable") or not path.endswith(".xml"):
                continue
            definition = ET.fromstring(archive.read(path))
            source = caches.get(definition.get("cacheId"))
            if not source:
                continue
            name, ref, fields = source
            if not all(fields) or len(set(fields))!=len(fields):
                continue
            item = options.setdefault((name,ref),dict(name=name,ref=ref,fields=fields,measures=[]))
            for field in definition.iter(NS+"dataField"):
                i=int(field.get("fld"))
                if i<len(fields) and fields[i] not in item["measures"]:
                    item["measures"].append(fields[i])
        return [item for item in options.values() if item["measures"]]


def export(filename, selection, dest, progress=None):
    options=source_options(filename)
    opt=next(x for x in options if x["name"]==selection["source"] and x["ref"]==selection["ref"])
    key,measure=selection["group"],selection["value"]
    if key not in opt["fields"] or measure not in opt["measures"] or key==measure:
        raise ValueError("请选择不同的分组字段和数值字段。")
    fmt_id=int(selection["format"])
    if fmt_id not in (1,2,3,4):
        raise ValueError("请选择支持的数字格式。")
    left,top,right,bottom=range_boundaries(opt["ref"])
    original=load_workbook(filename,read_only=True,data_only=True)
    try:
        data=original[opt["name"]].iter_rows(min_row=top+1,max_row=bottom,min_col=left,max_col=right,values_only=True)
        wb=Workbook()
        display=wb.active
        display.title="自定义透视"
        trace="原工作表行号"
        while trace in opt["fields"]:
            trace+="（原表）"
        base=sheet(wb,"透视底表",[*opt["fields"],trace],([*row,i] for i,row in enumerate(data,top+1)))
        parent_rules = list(original['操作逻辑'].values)[3:] if '操作逻辑' in original else []
        parent_issues = list(original['待解决问题'].values)[3:] if '待解决问题' in original else []
    finally:
        original.close()
    if progress:progress("group","正在按所选字段汇总明细…")
    pivot(wb,display,key+" / "+measure,base,key,[measure])
    display["A2"]="来源："+selection["file"]+" / "+opt["name"]+" / "+opt["ref"]
    if display._pivots:
        table=display._pivots[0]
        table.preserveFormatting=True
        table.dataFields[0].numFmtId=fmt_id
        for row in display.iter_rows(min_row=5,min_col=2,max_col=2):
            row[0].number_format=BUILTIN_FORMATS[fmt_id]
    if progress:progress("export","正在写入底表和自定义透视表…")
    from workbook_notes import front
    reference = selection["file"]+" / "
    rules = [(key+"分组汇总",reference+opt["name"]+"!"+opt["ref"],
              "复制指定范围的明细，按「"+key+"」分组，对「"+measure+"」求和。底表末列保留原工作表行号。",None,"","自定义透视!A1")]
    rules.extend((*row[:-1],reference+str(row[-1] or "")) for row in parent_rules)
    issues = [(*row[:-1],reference+str(row[-1] or "")) for row in parent_issues if row[0]!="检查结果"]
    if not parent_issues:
        issues.append(("原报告未附问题清单",selection["file"],"当前导出只重新汇总选定底表。",None,"","请回查原工作簿的核对记录。",""))
    front(wb,"自定义透视 · "+selection["file"],rules,issues)
    wb.save(dest)

