"""Read explicit container numbers and link freight references without allocating quantities twice."""
import re
from collections import defaultdict
from itertools import islice

FIELDS=("集装箱号","海柜号","货柜号","柜号","集装箱号码","Container No.","Container No")
REFS=("入库单号","入库单参考号","合同编号","报关单号","国际货运单号","跟踪号")
PATTERN=re.compile(r"(?<![A-Z0-9])([A-Z]{3}[UJZ])[ -]?(\d{7})(?![A-Z0-9])")


def tokens(value):
    return {a+b for a,b in PATTERN.findall(str(value or "").upper())}


class Freight:
    def __init__(self):
        self.proofs=defaultdict(set)
        self.refs=defaultdict(set)

    def read(self, table, *, embedded=False):
        for sheet in table.book:
            if embedded and not any(k in sheet.title for k in ("FOB","报关","出口")):continue
            if embedded and "未来镜" in sheet.title:continue
            sheet.reset_dimensions()
            it=iter(sheet.values)
            for i,row in enumerate(islice(it,10),1):
                headers=[str(x or "").strip() for x in row]
                if any(h in FIELDS for h in headers):break
            else:continue
            for n,values in enumerate(it,i+1):
                row=dict(zip(headers,values))
                ids=set().union(*(tokens(row.get(k)) for k in FIELDS))
                for c in ids:
                    self.proofs[c].add(f"{table.path.name} / {sheet.title}!{n}")
                for k in REFS:
                    ref=str(row.get(k) or "").strip().upper()
                    if ref:self.refs[k,ref].update(ids)

    def identify(self,head,item):
        ids=set()
        method=""
        for fields,label in ((FIELDS,"入库柜号字段"),(("跟踪号","国际货运单号","入库单参考号","备注"),"入库关联字段")):
            ids=set().union(*(tokens(r.get(k)) for r in (item,head) for k in fields))
            if ids:method=label;break
        linked=set()
        for k in REFS:
            for r in (head,item):
                linked.update(self.refs.get((k,str(r.get(k) or "").strip().upper()),()))
        freight_id=str(head.get("跟踪号") or "")
        if not ids and linked:ids=linked;method="FOB同号回填"
        if len(ids)>1 or (linked and ids!=linked):
            return "多柜待分配","关联柜号："+"/".join(sorted(ids|linked)),freight_id
        if not ids:return "未列柜号","快递入仓" if head.get("运输方式")=="快递" else "待核实",freight_id
        c=next(iter(ids))
        proof="；".join(sorted(self.proofs.get(c,())))
        return c,method+("；"+proof if proof else "；FOB待匹配"),freight_id
