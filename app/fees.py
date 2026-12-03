import calendar
import hashlib
import json
import re
import warnings
from collections import defaultdict
from datetime import datetime, timedelta
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader

HERE = Path(__file__).resolve().parent
KNOWN = {"invoices": {}, "labels": {}}
INBOUND, STORAGE, ORDER, RETURN, VAS = BASE_GROUPS = (
    "Inbound Fees", "Warehouse Storage Service Fees", "Order Fees", "Return Fees", "VAS and IVAS"
)
CLAIM = "Claim and Refund"
GROUPS = (*BASE_GROUPS, CLAIM)
DOC = dict(zip(GROUPS, ["Inbound Order ID", "Storage Fee Reference ID", "Order ID", "Return Order ID", "VAS Order ID", "VAS Order ID"]))
NAMES = dict(zip(GROUPS, ["入库仓储费", "仓储服务费", "正向物流费", "逆向物流费", "增值服务费", "理赔及返还费用"]))
CHANNEL = {"OTHER": "KOL样机", "BABYLIST TOB": "线下渠道", "BABYLIST TOC": "Kickstarter",
           **{v: v for v in ("SHOPIFY", "AMAZON", "TIKTOK", "WALMART")}}
AMOUNT = "Total Charges(Tax Excl.)"
PENDING = "待确认"
ZERO = Decimal(0)
OVERSEAS_SKU = {"A1": "A2"}
warnings.filterwarnings("ignore", message="Workbook contains no default style", category=UserWarning)


def money(value):
    amount = Decimal(str(value).replace(",", ""))
    if not amount.is_finite():
        raise ValueError(f"金额无效：{value}")
    return amount


def values(sheet):
    sheet.reset_dimensions()
    return list(sheet.values)


def field(row, index):
    return row[index] if index < len(row) else None


def invoices(folder, on_file=None, scan_dir=None):
    records = []
    for path in sorted(folder.rglob("*")):
        if not path.is_file() or path.suffix.lower() != ".pdf":
            continue
        if on_file:
            on_file(path.name)
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        name = re.fullmatch(r"(?:INVOICE-)?([\w]+)-([A-Z]{3})", path.stem, re.I)
        number, currency = (name[1], name[2].upper()) if name else ("", "")
        if re.fullmatch(r"FPG\d+(?:_\d+)?",path.stem,re.I):
            number = ""
        amount, basis = "", "扫描件，请核对票面 TOTAL"
        scan = {}
        if digest in KNOWN["invoices"]:
            number, currency, amount = KNOWN["invoices"][digest]
            basis = "与导入的已核发票完全一致"
        else:
            try:
                pages = PdfReader(path).pages
                body = "\n".join(page.extract_text() or "" for page in pages)
                numbers = set(re.findall(r"\bINVOICE\s*(?:#|NO\.?)\s*[: ]*\s*([A-Z0-9-]*\d[A-Z0-9-]*)\b", body, re.I))
                if len(numbers)==1:
                    number = numbers.pop()
                hits = re.findall(r"\bTOTAL\s*:\s*\(([A-Z]{3})\)\s*(?:[A-Z]*\$)?\s*([\d,]+\.\d{2})\b", body, re.I)
                if len(hits) == 1:
                    currency, amount = hits[0]
                    basis = "PDF 票面 TOTAL"
                if scan_dir and len(pages)==1 and not (number and currency and amount):
                    page=pages[0]
                    objects=page["/Resources"].get("/XObject",{})
                    if hasattr(objects,"get_object"):
                        objects=objects.get_object()
                    images=[obj.get_object() for obj in objects.values() if obj.get_object().get("/Subtype")=="/Image"]
                    if len(images)==1 and images[0].get("/Filter") in ("/DCTDecode", ["/DCTDecode"]):
                        scan_dir.mkdir(exist_ok=True)
                        picture=scan_dir/(digest+".jpg")
                        picture.write_bytes(images[0].get_data())
                        scan=dict(scanImage=str(picture),rotation=page.rotation)
            except Exception:
                basis = "PDF 无法提取，请打开核实"
        records.append(dict(file=str(path), digest=digest, number=number, currency=currency.upper(), **scan,
                            verifiedBill=KNOWN.get("billIds",{}).get(digest,""),
                            amount=amount.replace(",", ""), basis=basis))
    return records


def load_bills(folder, *, read_details=True, on_file=None):
    bills = []
    for path in sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower()==".xlsx"):
        if path.name.startswith("~$"):
            continue
        if on_file:
            on_file(path.name)
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            if "Summary" not in book.sheetnames:
                continue
            summary = values(book["Summary"])
            meta = {r[0]: field(r, 1) for r in summary if r}
            if not meta.get("Billing ID"):
                continue
            dates = str(meta["Billing Cycle"]).split(" to ")
            start, end = [datetime.strptime(d, "%m/%d/%Y").date() for d in dates]
            if end < start or start.strftime("%Y-%m") != end.strftime("%Y-%m"):
                raise ValueError(f"{path.name} 的账期跨月或顺序异常，请先核实。")
            pos = next(i for i,r in enumerate(summary) if r[0] == "Fulfillment Services Fee")
            cols = {str(v): i for i,v in enumerate(summary[pos]) if i and v}
            if not cols or not all(re.fullmatch("[A-Z]{3}", c) for c in cols):
                raise ValueError(f"{path.name} 无法识别币种")
            details = []
            parent = ""
            for row in summary[pos+2:]:
                label = row[0]
                if label in GROUPS or label in ("VAT Adjustment", "Subtotal"):
                    parent = label
                if not label or not parent:
                    continue
                amounts = {c:money(field(row,i) or 0) for c,i in cols.items()}
                taxes = {c:money(field(row,i+1) or 0) for c,i in cols.items()}
                details.append((parent,label,amounts,taxes))
                if label == "Subtotal":
                    break
            if not details or details[-1][1] != "Subtotal":
                raise ValueError(f"{path.name} 缺少 Subtotal")
            tabs = {}
            for ws in book:
                if ws.title not in (*GROUPS,"Transaction"):
                    if ws.title not in ("Instructions","Summary"):
                        raise ValueError(f"{path.name} 出现新工作表 {ws.title}，请核实其费用口径。")
                    continue
                if not read_details:
                    continue
                rr = values(ws)
                if not rr:
                    continue
                header = rr[0]
                if ws.title in GROUPS and not {AMOUNT,"Currency",DOC[ws.title]}.issubset(header):
                    raise ValueError(f"{path.name} / {ws.title} 缺少金额、币种或单号列")
                tabs[ws.title] = [(i,dict(zip(header,row))) for i,row in enumerate(rr[1:],2) if any(v is not None for v in row)]
            bills.append(dict(path=path, id=meta["Billing ID"], client=(meta.get("Client ID"),meta.get("Account ID")),
                              start=start,end=end,summary=details,tabs=tabs,sheets=book.sheetnames))
        finally:
            book.close()
    if not bills:
        raise ValueError("所选文件夹中没有含 Billing ID 的谷仓账单。请选择含 Summary 工作表的谷仓原始账单 Excel。")
    bills.sort(key=lambda b:b["start"])
    if len({(b["start"].strftime("%Y-%m"),b["client"]) for b in bills}) != 1:
        raise ValueError("选入了不同月份或账户的账单，请选择一个账户的一个月份。")
    if len({b["id"] for b in bills}) != len(bills) or any(a["end"] >= b["start"] for a,b in zip(bills,bills[1:])):
        raise ValueError("账单编号重复或账期重叠，请移除重复输入后重试。")
    return bills


def inventory_index(root):
    index = defaultdict(set)
    if not root:
        return index
    # Use the latest completed run of each inventory month.
    latest = {}
    for path in sorted(root.glob("*/*/data.json"),key=lambda p:p.stat().st_mtime):
        latest[path.parent.parent.name] = path
    for path in latest.values():
        data = json.loads(path.read_text("utf-8-sig"))
        for row in data.get("业务", []) + data.get("退货历史", []):
            doc, platform = row["单号"], row.get("平台")
            if row["操作"] == "入库上架":
                if row.get("SKU"):
                    index[(INBOUND,doc)].add(row["SKU"])
            elif platform and platform not in ("未列平台","待确认"):
                if row["操作"] == "出库单签出":
                    index[(ORDER,doc)].add(platform)
                elif row["操作"] == "售后上架":
                    index[(RETURN,doc)].add(platform)
                    if row.get("原出库单"):
                        index[(ORDER,row["原出库单"])].add(platform)
    return index


def associated_order(group, row):
    return row.get("Associated order number" if group == CLAIM else "Associated Order No.")


def classify(group, row, index):
    if group == STORAGE:
        return "仓储", "仓储", "按仓计费"
    doc = row[DOC[group]]
    if group == ORDER:
        label = row.get("Platform") or PENDING
        basis = "账单 Platform"
    else:
        candidates = index.get((group,doc), set())
        if group != INBOUND and not candidates:
            candidates = index.get((ORDER,associated_order(group, row)),set())
        sample = KNOWN["labels"].get(group, {}).get(doc)
        if group == INBOUND:
            candidates = {OVERSEAS_SKU.get(s,s) for s in candidates}
            sample = OVERSEAS_SKU.get(sample,sample)
        if sample:
            label, basis = sample, "历史核对资料同单号"
            if candidates and candidates != {sample}:
                basis += "；库存关联值有差异：" + " / ".join(sorted(candidates))
        elif len(candidates)==1:
            label, basis = next(iter(candidates)), "关联订单或库存单据"
        else:
            label = PENDING
            basis = ("多项匹配：" + " / ".join(sorted(candidates))) if candidates else "缺关联单据"
    if group == INBOUND:
        return label,label,basis
    return label,CHANNEL.get(label,PENDING),basis


def prepare(folder, inventory, reviewed, on_file=None):
    bills = load_bills(folder, on_file=on_file)
    groups_in_use = list(BASE_GROUPS)
    if any(CLAIM in b["sheets"] or any(label == CLAIM and any(amounts.values())
           for _, label, amounts, _ in b["summary"]) for b in bills):
        groups_in_use.append(CLAIM)
    month = bills[0]["start"].strftime("%Y-%m")
    currencies = list(dict.fromkeys(c for b in bills for c in b["summary"][-1][2]))
    index = inventory_index(inventory)
    for b in bills:
        for _,row in b["tabs"].get(ORDER,[]):
            if row.get("Platform"): index[(ORDER,row["Order ID"])].add(row["Platform"])
    pdfs = invoices(folder, on_file)
    corrections = {r["digest"]:r for r in reviewed}
    pdfrows, checks, issues = [], [], []
    invoice_totals, counts, incomplete = defaultdict(Decimal),defaultdict(int),set()
    seen_ids,seen_files = set(),set()
    for pdf in pdfs:
        if pdf["digest"] in corrections:
            review = corrections[pdf["digest"]]
            if any(str(pdf[k]) != str(review[k]) for k in ("amount","currency","number")):
                fields={k:str(review[k]).strip() for k in ("amount","currency","number")}
                basis="扫描票面识别" if review.get("ocrFields")==fields else "人工核对票面"
                pdf.update(fields,basis=basis)
        path = Path(pdf["file"])
        owners = [b for b in bills if b["path"].parent in path.parents]
        if len(bills)==1 and not owners: owners=bills
        billid = owners[0]["id"] if len(owners)==1 else None
        review=corrections.get(pdf["digest"],{})
        if "billId" in review:
            billid=review["billId"] or None
            if billid and billid not in {b["id"] for b in bills}:
                raise ValueError(f"{path.name} 选择的账单已更改，请重新读取。")
        key = billid,pdf["currency"]
        amount = money(pdf["amount"]) if pdf["amount"] else None
        if pdf["digest"] in seen_files or (pdf["number"] and pdf["number"].upper() in seen_ids):
            raise ValueError(f"重复发票 {path.name}，请移除重复文件后重试。")
        seen_files.add(pdf["digest"]);seen_ids.add(pdf["number"].upper())
        missing = [label for label,ok in (("对应账单",billid),("票面发票号",pdf["number"]),
                   ("币种",key[1] in currencies),("票面金额",amount is not None)) if not ok]
        if missing:
            issues.append([path.name,"发票待核","待核字段："+"、".join(missing)])
            for bid in ([billid] if billid else [b["id"] for b in bills]):
                for cur in ([key[1]] if key[1] in currencies else currencies):
                    incomplete.add((bid,cur))
        if amount is not None: invoice_totals[key] += amount
        counts[key] += 1
        pdfrows.append([billid or PENDING, pdf["number"] or PENDING,pdf["currency"] or PENDING,amount,pdf["basis"],str(path)])
    raw = defaultdict(list)
    detail, summary, catalog = [],[],[]
    totals,bytype = defaultdict(Decimal),defaultdict(Decimal)
    for b in bills:
        bid = b["id"]
        for title in b["sheets"]:
            catalog.append([b["path"].name,bid,str(b["start"]),str(b["end"]),title,str(b["path"])])
        for group,rows in b["tabs"].items():
            for line,row in rows:
                rec = {"来源文件":b["path"].name,"源表行":line,"账单号":bid}
                if group != "Transaction":
                    cur = row["Currency"]
                    if cur not in currencies: raise ValueError(f"{bid} / {group} 第 {line} 行币种异常：{cur}")
                    amt = money(row[AMOUNT])
                    label,channel,basis = classify(group,row,index)
                    totals[bid,group,cur] += amt
                    bytype[group,label,channel,cur] += amt
                    rec.update({"商品编码" if group == INBOUND else "归属":label,"记账渠道":channel,"归属依据":basis})
                    if group == INBOUND:
                        doc = row[DOC[group]]
                        rec["库存匹配SKU"] = " / ".join(sorted(index.get((group,doc),set()))) or PENDING
                        rec["海外原商品编码"] = KNOWN["labels"].get(INBOUND,{}).get(doc,rec["库存匹配SKU"])
                    detail.append([bid,group,row[DOC[group]],associated_order(group, row),row.get("Warehouse"),row.get("Charge Time"),
                                   row.get("Fee Type"),row.get("Fee Detail",row.get("Fee Details")),label,channel,amt,cur,b["path"].name,line])
                    if PENDING in (label,channel) or "差异" in basis:
                        issues.append([f"{bid} / {group}!{line}",str(row[DOC[group]]),basis+("；样表折算商品：" if group==INBOUND else "；渠道：")+channel,cur,amt])
                raw[group].append(dict(rec,**row))
        expected = {}
        for parent,label,amounts,taxes in b["summary"]:
            summary.append([bid,parent,label,*[amounts.get(c,0) for c in currencies],*[taxes.get(c,0) for c in currencies]])
            if parent==label: expected[label]=amounts
        for cur in currencies:
            for group in groups_in_use:
                exp = expected.get(group,{}).get(cur,ZERO)
                act = totals[bid,group,cur]
                checks.append([bid,group,cur,exp,act,act-exp,"相符" if act==exp else "有差额"])
            exp = expected["Subtotal"].get(cur,ZERO)
            act = sum(totals[bid,g,cur] for g in groups_in_use)
            checks.append([bid,"费用明细 / 账单小计",cur,exp,act,act-exp,"相符" if act==exp else "有差额，核查调整项"])
            key = bid,cur
            gross = exp+b["summary"][-1][3].get(cur,ZERO)
            actual = invoice_totals[key] if counts[key] and key not in incomplete else None
            checks.append([bid,"发票 / 账单含税小计",cur,gross,actual,actual-gross if actual is not None else None,
                           ("相符" if actual==gross else "有差额") if actual is not None else "待核发票"])
    first,last=bills[0]["start"],bills[-1]["end"]
    if first.day!=1 or last.day!=calendar.monthrange(first.year,first.month)[1] or any(a["end"]+timedelta(days=1)!=b["start"] for a,b in zip(bills,bills[1:])):
        issues.append([month,"账期未覆盖整月","已按实际导入账期统计，请补齐后再月结。"])
    groups = [[g,NAMES[g],*[sum(totals[b["id"],g,c] for b in bills) for c in currencies]] for g in groups_in_use]
    breakdown=build_breakdown(month,currencies,raw,detail,bytype)
    return dict(month=month,currencies=currencies,groups=groups,breakdown=breakdown,checks=checks,pdfs=pdfrows,
                issues=issues,raw=raw,detail=detail,summary=summary,catalog=catalog)



def build_breakdown(month,currencies,raw,detail,bytype):
    breakdown=[]
    channels = ["OTHER","AMAZON","BABYLIST TOB","BABYLIST TOC","SHOPIFY","TIKTOK","WALMART"]
    def sort_key(key):
        group, label, channel = key
        return GROUPS.index(group), channels.index(label) if label in channels else len(channels), label, channel
    for g,l,ch in sorted({key[:3] for key in bytype},key=sort_key):
        note=""
        if g == INBOUND:
            matching = [r for r in raw[g] if r["商品编码"] == l]
            if any("A1" in r["海外原商品编码"].split(" / ") for r in matching):
                note = "海外 A1 按实际商品 A2 记账"
                if any("差异" in r["归属依据"] for r in matching):
                    note += "；单据差异见「待确认」"
        fee=NAMES[g]
        if g==VAS:
            fee="逆向物流费" if all("intercept" in str(r[7]).lower() for r in detail if r[1]==VAS and r[8]==l) else fee
        memo = f"谷仓{month.replace('-', '.')} {fee}"
        if g != STORAGE: memo += " " + ch
        breakdown.append([g,l,ch,*[bytype[g,l,ch,c] for c in currencies],memo,note])
    return breakdown
