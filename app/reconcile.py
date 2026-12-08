"""谷仓导出月结。工作簿只读，所有计算保留来源工作表和行号。"""
import calendar
import json
import re
import sys
import tempfile
import os
from collections import defaultdict
from contextlib import ExitStack
from datetime import date, datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from containers import Freight
from feishu_review import DOCUMENT_FIELDS, from_files

APP = Path(__file__).resolve().parent
FLOW = "库存动态"
IN, OUT, RET = "入库上架", "出库单签出", "售后上架"
GOOD, BAD = "良品", "不良品"
UNKNOWN = "物理仓待确认"
SKU = ("商品编码", "SKU", "仓库SKU")
WH = ("物理仓", "物理仓-仓库名称", "物理仓名称")
SHIP_ID, RET_ID, IN_ID = "订单号", "退货单号", "入库单号"


def txt(x):
    return "" if x is None else str(x).strip()


def pick(row, *names):
    return next((row[n] for n in names if txt(row.get(n))), None)


def num(v):
    if v is None or txt(v) == "":
        return None
    try:
        n = float(txt(v).replace(",", ""))
        return int(n) if n.is_integer() else None
    except (ValueError, OverflowError):
        return None


def return_item(row, head, origin):
    return {"单号":txt(row.get(RET_ID)), "原出库单":txt(head.get(SHIP_ID)),
            "SKU":txt(row.get("商品编码")), "实物SKU":txt(pick(row,"实际上架SKU","实际商品编码","更换商品编码","商品编码")),
            "申报":num(row.get("退货数量")), "实收":num(row.get("实收数量")), "上架":num(row.get("上架数量")),
            "更新":txt(head.get("更新时间")), "平台":txt(head.get("销售平台")),
            "操作":RET, "商品行":origin}


def day(v):
    if isinstance(v, (date, datetime)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and 25000 < v < 90000:
        return from_excel(v).strftime("%Y-%m-%d")
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", txt(v))
    if m:
        try:
            return date(*map(int, m.groups())).isoformat()
        except ValueError:
            pass
    return ""


def wh(v):
    v = txt(v)
    m = re.fullmatch(r"[^\[【]*[\[【]([^\]】]+)[\]】]", v)
    return m.group(1) if m else v


def source(r):
    return r["_row"]


class Tables:
    def __init__(self, path):
        self.path = Path(path)
        self.book = load_workbook(self.path, read_only=True, data_only=True)

    def get(self, names, requirements, optional=False):
        # Prefer the original export tab over analytics and copied summaries.
        candidates = sorted(self.book.worksheets, key=lambda s: names.index(s.title) if s.title in names else 999)
        for sheet in candidates:
            if sheet.title not in names and len(candidates) > 1:
                continue
            sheet.reset_dimensions()  # Some OMS exports declare A1 despite containing a full table.
            it = iter(sheet.values)
            for i in range(5):
                header = [txt(v) for v in next(it, ())]
                if not all(any(v in header for v in group) for group in requirements):
                    continue
                return [dict({k: v for k, v in zip(header, row) if k},
                             _row=f"{self.path.name} / {sheet.title}!{n}")
                        for n, row in enumerate(it, i + 2) if any(txt(v) for v in row)]
        if optional:
            return None
        fields = "、".join("/".join(g) for g in requirements)
        raise ValueError(f"{self.path.name} 中找不到符合格式的工作表（{' / '.join(names)}）。必需列为 {fields}。")


def usage(r):
    p = txt(r.get("销售平台")).upper()
    typ = txt(r.get("订单类型")).upper()
    if "FBA" in typ or txt(r.get("Shipment ID")).upper().startswith("FBA"):
        return "FBA补货"
    if "调拨" in typ or "移仓" in typ:
        return "调拨用途待核"
    if "展会" in typ or "样品" in typ or "国内一件代发" in typ:
        return "展会或样机"
    if p == "OTHER":
        return "KOL发货"
    if p == "TIKTOK":
        a = pick(r, "订单金额", "实付金额", "支付金额", "订单实付金额")
        try:
            value = float(txt(a).replace(",", ""))
        except ValueError:
            return "TikTok金额待核"
        return "KOL发货" if value == 0 else ("销售候选" if value > 0 else "用途待核")
    if p in {"SHOPIFY", "AMAZON", "BABYLIST TOC", "BABYLIST TOB", "WALMART", "KICKSTARTER", "EBAY"}:
        return "销售候选"
    return "用途待核"


def run(config, registers=None):
    month = config["month"]
    first = date.fromisoformat(month + "-01")
    prev = (first - timedelta(days=1)).strftime("%Y-%m")
    end = date(first.year, first.month, calendar.monthrange(first.year, first.month)[1])
    base = Path(config["output"]).resolve()
    base.mkdir(exist_ok=True, parents=True)
    issues, business, moves, checks, balances = [], [], [], [], []
    snapshot_notes = {}
    def warn(kind, ref, why):
        issues.append({"类别":kind, "来源":ref, "说明":why})

    def snap(table, period, cutoff):
        filename_dates = re.findall(r"(?<!\d)(20\d{6})(?!\d)", table.path.stem)
        cols = [("良品可售",), ("良品待出库/预占","良品预占"), ("不良品可售",), ("不良品待出库/预占","不良品预占")]
        rows = table.get(["sheet1","Sheet1","物理仓库存","物理仓库存查询","物理仓库存快照"],[SKU,WH,*cols])
        result = {}
        asof, updates = set(), []
        date_fields = ("快照日期","库存截止日期","库存归属日期","库存日期")
        for r in rows:
            k = wh(pick(r,*WH)), txt(pick(r,*SKU))
            if not all(k):
                if any(txt(pick(r,*c)) for c in cols) and k[1] not in {"合计","总计"}:
                    warn("快照缺少键", source(r), period+"：未纳入余额")
                continue
            vals = [num(pick(r,*c)) for c in cols]
            if None in vals or k in result:
                raise ValueError(f"{period}快照 {k} 的四项数量不全或仓/SKU重复。请核查 {source(r)}")
            result[k] = [vals[0]+vals[1], vals[2]+vals[3],source(r)]
            if any(f in r for f in date_fields):
                asof.add(day(pick(r,*date_fields)))
            updated=day(r.get("更新时间"))
            if updated:updates.append(updated)
        if not result:
            raise ValueError(period+"快照没有有效仓库和 SKU。")
        expected=cutoff.isoformat()
        reason=""
        if asof and asof!={expected}:
            reason="表内快照日期与所需月末不一致或有空值"
        elif period=="期初" and not asof and len(filename_dates)==1 and filename_dates[0]!=cutoff.strftime("%Y%m%d"):
            reason=f"文件名日期为 {filename_dates[0]}，表内没有独立的快照日期"
        if reason and period=="期末":
            warn("期末快照日期提示",table.path.name,f"{reason}。按用户选作期末的物理仓快照计算。")
            return result
        if reason:
            if updates:reason+=f"；最新行更新时间为 {max(updates)}"
            snapshot_notes[period]=f"待补 {expected} 的{period}快照。{reason}。"
            warn(period+"快照待补",table.path.name,snapshot_notes[period])
            return {}
        return result

    with ExitStack() as stack:
        def table(kind):
            t = Tables(config[kind]); stack.callback(t.book.close); return t
        closing = snap(table("closing"),"期末",end)
        opening = {}
        if config.get("opening"):
            opening = snap(table("opening"),"期初",first-timedelta(days=1))
        elif (base/prev/"本月快照.json").is_file():
            opening = {(w,s):v for w,s,v in json.loads((base/prev/"本月快照.json").read_text("utf-8"))}
        by_doc = defaultdict(set)
        doc_wh = defaultdict(set)
        flow_sum = defaultdict(int)
        flow_ref = defaultdict(list)
        flow_qual = defaultdict(int)
        stock_delta = defaultdict(int)
        flow_dates = defaultdict(set)
        flow_rows = table("flow").get(["库存动态列表","库存动态"],[("操作单号",),("操作类型",),SKU,WH,("商品品质",),("变动量",),("操作时间",)])
        for r in flow_rows:
            d = day(r.get("操作时间"))
            doc, op, sku = (txt(pick(r,*x)) for x in [("操作单号",),("操作类型",),SKU])
            if not d:
                if doc: warn("动态缺日期",source(r),"未纳入当月流水")
                continue
            w,q,n = wh(pick(r,*WH)),txt(r.get("商品品质")),num(r.get("变动量"))
            if w and doc and sku:
                by_doc[op,doc,sku].add(w)
                doc_wh[op,doc].add(w)
                flow_dates[op,doc,sku].add(d[:7])
            if d[:7]!=month: continue
            if not all((w,q,sku,doc,op)) or n is None or q not in (GOOD,BAD):
                raise ValueError("本月流水缺字段、品质未知或数量无效："+source(r))
            key = op,doc,w,sku
            flow_sum[key]+=n; flow_ref[key].append(source(r)); flow_qual[(*key,q)]+=n
            stock_delta[w,sku,q]+=n
            moves.append({"操作时间":str(r.get("操作时间")),"日期":d,"物理仓":w,"SKU":sku,"操作":op,"单号":doc,"品质":q,"变动量":n,"备注":txt(r.get("备注")),"来源":source(r)})

        docs_sum, doc_refs, doc_quality = defaultdict(int),defaultdict(list),defaultdict(int)
        doc_dates = defaultdict(set)
        undated_items = defaultdict(list)
        def heads(rows, idcol, fields):
            result = {}
            for r in rows:
                k = txt(r.get(idcol))
                if not k:continue
                if k in result and any(txt(r.get(f))!=txt(result[k].get(f)) for f in fields):
                    raise ValueError(f"同一单号的表头冲突 {k}：{source(r)}")
                result[k]=r
            return result

        order_profiles = {}
        prior_returns = []
        def add(op,h,r,dt,qty,category,platform="",orig="",quality=None,reported=""):
            idfield = {OUT:SHIP_ID,RET:RET_ID,IN:IN_ID}[op]
            doc,sku=txt(r.get(idfield)),txt(pick(r,"实际上架SKU","实际商品编码",*SKU))
            if op==RET:
                sku=txt(pick(r,"实际上架SKU","实际商品编码","更换商品编码",*SKU))
            d=day(dt)
            if not d and op in (IN,RET) and (op,doc,sku) in by_doc:
                warehouse=wh(pick(r,*WH,"上架物理仓") or pick(h,*WH,"上架物理仓"))
                matching=by_doc[op,doc,sku]
                if warehouse or len(matching)==1:
                    undated_items[op,doc,warehouse or next(iter(matching)),sku].append((qty,source(r)))
            if d:doc_dates[op,doc,sku].add(d[:7])
            if not d:
                if qty or (qty is None and doc):
                    warn("业务日期待核",source(r),f"{doc}，{sku}，缺实际日期；保留待核，未入月。")
                return
            historical=op==RET and d[:7]<month
            if d[:7]!=month and not historical:return
            if not doc or not sku or qty is None or qty<0:
                raise ValueError("本月业务行缺少单号、SKU 或有效数量："+source(r))
            w=wh(pick(r,*WH,"上架物理仓") or pick(h,*WH,"上架物理仓"))
            basis="单据物理仓"
            if not w:
                candidates=by_doc[op,doc,sku] or doc_wh[op,doc]
                w=next(iter(candidates)) if len(candidates)==1 else UNKNOWN
                basis=("同单同SKU动态补仓" if by_doc[op,doc,sku] else "同单唯一动态仓补仓") if w!=UNKNOWN else "缺独立仓信息"
            key=op,doc,w,sku
            signed=-qty if op==OUT else qty
            if not historical and (qty or key in flow_sum):
                docs_sum[key]+=signed;doc_refs[key].append(source(r))
            if quality and not historical:
                for q,n in quality.items():doc_quality[(*key,q)]+=n
            extra={}
            if op==OUT:
                extra={"平台单号":txt(pick(h,"平台单号","平台订单号")), "参考号":txt(pick(h,"参考号","订单参考号"))}
            if op==IN:
                container,basis_fob,tracking=freight.identify(h,r)
                extra={"上架时间":str(dt),"海柜号":container,"柜号依据":basis_fob,"原跟踪号":tracking}
            (prior_returns if historical else business).append({**extra,"月份":d[:7],"日期":d,"操作":op,"物理仓":w,"单号":doc,"SKU":sku,"数量":qty,
                             "分类":category,"平台":platform or "未列平台","原出库单":orig,"仓库依据":basis,
                             "申报SKU":reported,"商品行":source(r),"单头":source(h) if h else ""})

        ot=table("orders")
        oh=ot.get(["订单列表","出库单列表"],[(SHIP_ID,),("出库时间",),("销售平台",)])
        extra=None
        if config.get("orders_extra"):
            extra=table("orders_extra")
            extra_heads=extra.get(["订单列表","出库单列表"],[(SHIP_ID,),("出库时间",),("销售平台",)])
            def month_orders(rows):
                return len({txt(r.get(SHIP_ID)) for r in rows if day(r.get("出库时间"))[:7]==month})
            if month_orders(extra_heads)>month_orders(oh):
                ot,extra=extra,ot
                oh,extra_heads=extra_heads,oh
        om=heads(oh,SHIP_ID,["出库时间","物理仓","销售平台","订单类型","订单金额","实付金额","支付金额"])
        items=ot.get(["商品信息","订单商品信息"],[(SHIP_ID,),SKU,("实发数量",)],True)
        if items is None:
            items=ot.get(["订单列表","出库单列表"],[(SHIP_ID,),SKU,("实发数量",)])
        if extra:
            carry=heads([r for r in extra_heads if day(r.get("出库时间"))[:7]==month
                        and not day(om.get(txt(r.get(SHIP_ID)),{}).get("出库时间"))],
                        SHIP_ID,["出库时间","物理仓","销售平台","订单类型"])
            lines=extra.get(["商品信息","订单商品信息","订单列表","出库单列表"],[(SHIP_ID,),SKU,("实发数量",)])
            items=[r for r in items if txt(r.get(SHIP_ID)) not in carry]
            items.extend(r for r in lines if txt(r.get(SHIP_ID)) in carry)
            om.update(carry)
        order_profiles={k:(usage(v),txt(v.get("销售平台")).upper()) for k,v in om.items()}
        item_counts=defaultdict(int)
        for r in items:
            doc=txt(r.get(SHIP_ID));h=om.get(doc,{})
            item_counts[doc]+=1
            cat,p=order_profiles.get(doc,("用途待核",""))
            add(OUT,h,r,h.get("出库时间"),num(r.get("实发数量")),cat,p)
        order_audit=[]
        for doc,h in om.items():
            shipped=day(h.get("出库时间"))
            order_audit.append({"单号":doc,"创建日期":day(h.get("创建时间")),"出库日期":shipped,
                                "出库归属":shipped[:7] or "无有效出库日期","订单状态":txt(h.get("订单状态")),
                                "物理仓":wh(pick(h,*WH)) or UNKNOWN,"商品行数":item_counts[doc],"来源":source(h)})
        signed=[r for r in moves if r["操作"]==OUT]
        # Supplement only orders with no in-month shipping detail. The independent
        # document comparison below must continue using the original document rows.
        documented={r["单号"] for r in business if r["操作"]==OUT and r["数量"]>0}
        supplements=[]
        for move in signed:
            doc=move["单号"]
            if doc in documented or not move["变动量"]:
                continue
            h=om.get(doc,{})
            category,platform=order_profiles.get(doc,("用途待核",""))
            supplements.append({"月份":month,"日期":move["日期"],"操作":OUT,"物理仓":move["物理仓"],
                                "单号":doc,"SKU":move["SKU"],"数量":-move["变动量"],"分类":category,
                                "平台":platform or "待补订单·平台待核","平台单号":txt(pick(h,"平台单号","平台订单号")),
                                "参考号":txt(pick(h,"参考号","订单参考号")),"数量依据":"库存动态签出",
                                "库存动态来源":move["来源"],"商品行":"","单头":source(h) if h else ""})
        def order_count(rows):return len({r["单号"] for r in rows})
        order_scope=(f"导入合计 {len(om)} 单、{len(items)} 商品行；按出库日期归入本月 {sum(r['出库归属']==month for r in order_audit)} 单。"
                     f"本月动态签出 {order_count(signed)} 单、{-sum(r['变动量'] for r in signed)} 件。")
        if supplements:
            order_scope+=f"已按签出流水补列 {order_count(supplements)} 单、{sum(r['数量'] for r in supplements)} 件；平台以订单证据为准。"
            warn("发货订单覆盖不足",ot.path.name,order_scope)
        rt=table("returns")
        rh=rt.get(["退货列表"],[(RET_ID,),("完成时间","上架时间")])
        rm=heads(rh,RET_ID,["完成时间","上架时间",SHIP_ID,"退货类型","销售平台"])
        ri=rt.get(["退货商品信息","退货列表"],[(RET_ID,),SKU,("上架数量",)])
        if config.get("returns_extra"):
            extra=table("returns_extra")
            more=extra.get(["退货列表"],[(RET_ID,),("完成时间","上架时间")])
            flow_ids={r["单号"] for r in moves if r["操作"]==RET}
            extra_items=extra.get(["退货商品信息","退货列表"],[(RET_ID,),SKU,("上架数量",)])
            month_ids={txt(r.get(RET_ID)) for r in extra_items if day(r.get("上架时间"))[:7]==month}
            covered=flow_ids|month_ids
            additional=heads([r for r in more if txt(r.get(RET_ID)) not in rm and
                (txt(r.get(RET_ID)) in covered or day(pick(r,"上架时间","完成时间"))[:7]==month)],
                RET_ID,["完成时间","上架时间",SHIP_ID,"退货类型","销售平台"])
            rm.update(additional)
            ri.extend(r for r in extra_items if txt(r.get(RET_ID)) in additional)
        return_evidence=[return_item(r,rm.get(txt(r.get(RET_ID)),{}),source(r)) for r in ri if txt(r.get(RET_ID))]
        for r in ri:
            doc=txt(r.get(RET_ID));h=rm.get(doc,{})
            orig=txt(h.get(SHIP_ID));cat,p=order_profiles.get(orig,("",""))
            p=p or txt(h.get("销售平台")).upper()
            typ=txt(h.get("退货类型"));n=num(r.get("上架数量"))
            if "服务商" in typ:rc="服务商退货"
            elif cat=="KOL发货" or (not cat and p=="OTHER"):rc="KOL退货"
            elif cat=="销售候选" or (not cat and p in {"AMAZON","SHOPIFY","WALMART","BABYLIST TOC"} and typ=="客户退货"):rc="客户退货"
            else:rc="归属待核"
            bad=num(r.get("不良品上架数量"));good=num(pick(r,"良品上架数","良品上架数量"))
            if good is None and bad is not None and n is not None:good=n-bad
            quality=None
            if n is not None and good is not None and bad is not None and min(good,bad)>=0 and good+bad==n:
                quality={GOOD:good,BAD:bad}
            elif n and day(pick(h,"上架时间","完成时间")).startswith(month):
                warn("退货品质无法核验",source(r),"上架总量仍核对；良品和不良品拆分不完整。")
            add(RET,h,r,pick(r,"上架时间") or pick(h,"上架时间","完成时间"),n,rc,p,orig,quality,txt(r.get("商品编码")))

        it=table("inbound")
        freight=Freight()
        freight.read(it,embedded=True)
        if config.get("fob"):freight.read(table("fob"))
        ih=it.get(["海外仓储入库信息","入库单列表","入库单信息"],[(IN_ID,),("上架时间","实际上架时间")])
        im=heads(ih,IN_ID,["上架时间","物理仓-仓库名称"])
        detail=it.get(["商品信息","入库商品信息","入库单列表"],[(IN_ID,),SKU,("商品上架总数",)])
        boxes=it.get(["海外签收信息"],[(IN_ID,),SKU,("上架数",),("上架更新时间",)],True)
        if config.get("inbound_extra"):
            earlier=table("inbound_extra")
            freight.read(earlier,embedded=True)
            older=earlier.get(["海外仓储入库信息","入库单列表","入库单信息"],[(IN_ID,),("上架时间","实际上架时间")])
            needed={r["单号"] for r in moves if r["操作"]==IN}-set(im)
            added=heads([r for r in older if txt(r.get(IN_ID)) in needed],IN_ID,["上架时间","物理仓-仓库名称"])
            im.update(added)
            parts=earlier.get(["商品信息","入库商品信息","入库单列表"],[(IN_ID,),SKU,("商品上架总数",)])
            detail.extend(r for r in parts if txt(r.get(IN_ID)) in added)
            cartons=earlier.get(["海外签收信息"],[(IN_ID,),SKU,("上架数",),("上架更新时间",)],True)
            boxes=(boxes or [])+[r for r in cartons or [] if txt(r.get(IN_ID)) in added]
        receipt=defaultdict(list)
        for r in boxes or []:receipt[txt(r.get(IN_ID)),txt(pick(r,*SKU))].append(r)
        totals=defaultdict(list)
        for r in detail:totals[txt(r.get(IN_ID)),txt(pick(r,*SKU))].append(r)
        for key,rs in totals.items():
            h=im.get(key[0],{});br=receipt.get(key,[])
            ns=[num(r.get("商品上架总数")) for r in rs]
            bns=[num(r.get("上架数")) for r in br]
            use=br and None not in ns and None not in bns and sum(ns)==sum(bns) and all(day(r.get("上架更新时间")) for r,n in zip(br,bns) if n)
            raw=txt(h.get("入库来源"))
            cat=raw if raw and raw not in {"常规入库","标准入库单"} else "发货来源待确认"
            if use and any(bns):
                for r,n in zip(br,bns):
                    if n:add(IN,h,r,r.get("上架更新时间"),n,cat)
            else:
                for r,n in zip(rs,ns):
                    if n!=0 or (IN,*key) in by_doc:add(IN,h,r,pick(r,"实际上架时间","上架时间") or pick(h,"实际上架时间","上架时间"),n,cat)
                if br and any(ns) and day(h.get("上架时间")).startswith(month):
                    warn("入库使用整单上架月",source(rs[0]),"箱明细与商品总数或日期未能齐核；跨月拆批待复核。")

    same_f,same_b=defaultdict(list),defaultdict(list)
    for (op,doc,w,sku),n in flow_sum.items():same_f[op,doc,w].append((sku,n,shortrefs(flow_ref[op,doc,w,sku])))
    for (op,doc,w,sku),n in docs_sum.items():same_b[op,doc,w].append((sku,n,shortrefs(doc_refs[op,doc,w,sku])))
    for key in sorted(set(docs_sum)|{k for k in flow_sum if k[0] in (IN,OUT,RET)}):
        op,doc,w,sku=key;f,b=flow_sum.get(key),docs_sum.get(key)
        refs=doc_refs[key]
        undated=undated_items.get(key,[])
        if b is None and undated and all(qty==0 for qty,_ in undated) and not (doc_dates[op,doc,sku]-{month}):
            b=0;refs=[ref for _,ref in undated]
        delta=(b or 0)-(f or 0)
        if b is None: status="仅库存动态有"
        elif f is None:status="仅业务单有"
        elif delta:status="数量差"
        elif op==RET and (*key,GOOD) in doc_quality and any(doc_quality[(*key,q)]!=flow_qual[(*key,q)] for q in (GOOD,BAD)):status="退货品质差"
        else:status="数量一致"
        other=(flow_dates[op,doc,sku] if f is None else doc_dates[op,doc,sku])-{month}
        peers=(same_f if f is None else same_b)[op,doc,w] if b is None or f is None else []
        hint="；".join(f"{s} × {abs(n)}（{ref}）" for s,n,ref in peers if s!=sku)
        checks.append({"状态":status,"物理仓":w,"操作":op,"单号":doc,"SKU":sku,"业务带符号量":b,"动态带符号量":f,
                       "业务减动态":delta,"同单另一侧SKU":hint,"其他发生月":"、".join(sorted(other)),"业务来源":shortrefs(refs),"动态来源":shortrefs(flow_ref[key])})
    if opening and opening.keys()==closing.keys() and any(stock_delta.values()) and all(opening[k][:2]==closing[k][:2] for k in opening):
        warn("两期快照数量相同",Path(config["closing"]).name,"上月末与本月末各仓各 SKU 数量相同，但当月有流水变动。请核实快照所选期间。")
    if registers is None:
        registers = from_files(config)
    for row in checks:
        doc = row["单号"]
        header = rm.get(doc, {}) if row["操作"] == RET else om.get(doc, {})
        keys = [doc, *(header.get(k) for k in DOCUMENT_FIELDS)]
        row.update(registers.check(keys))
        if row["状态"] == "数量一致" and row["查证进度"] != "有登记，核对商品和实收":
            row["查证进度"] = "数量已核平"
    for w,s in sorted(set(opening)|set(closing)|{(w,s) for w,s,q in stock_delta}):
        prior=opening.get((w,s))
        end_good,end_bad,closing_source=closing.get((w,s),(0,0,"所选完整物理仓快照无此仓/SKU，按 0 计"))
        good_change,bad_change=(stock_delta[w,s,q] for q in (GOOD,BAD))
        begin_good,begin_bad=end_good-good_change,end_bad-bad_change
        good_diff=begin_good-prior[0] if prior else None
        bad_diff=begin_bad-prior[1] if prior else None
        status=("余额差" if good_diff or bad_diff else "已对平") if prior else ("期初负数待核" if min(begin_good,begin_bad)<0 else "期初倒推")
        balances.append({"物理仓":w,"SKU":s,"期初良品":begin_good,"期初不良":begin_bad,
                         "良品净变动":good_change,"不良净变动":bad_change,"期末良品":end_good,"期末不良":end_bad,
                         "良品差":good_diff,"不良差":bad_diff,"状态":status,"期初来源":"期末实存减当月流水净变动",
                         "期末来源":closing_source,"上期快照良品":prior[0] if prior else None,
                         "上期快照不良":prior[1] if prior else None,"上期快照来源":prior[2] if prior else None,"期初检查":"负数待核" if min(begin_good,begin_bad)<0 else "非负"})
    negatives=sum(min(r["期初良品"],r["期初不良"])<0 for r in balances)
    if negatives:
        warn("倒推期初有负数",Path(config["closing"]).name,f"{negatives} 个仓库与 SKU 组合倒推后出现负数，请核对期末快照及流水覆盖。")
    out=base/month
    out.mkdir(exist_ok=True)
    history=[]
    archived=set()
    for f in sorted(base.glob("????-??/退货归档.json")):
        if f.parent.name<month:
            archived.add(f.parent.name)
            history.extend(json.loads(f.read_text("utf-8")))
    history.extend(r for r in prior_returns if r["月份"] not in archived)
    current_returns=[r for r in business if r["操作"]==RET]
    payload={"month":month,"发货流水补列":supplements,"退货商品依据":return_evidence,"订单范围说明":order_scope,"订单导入明细":order_audit,"快照提示":snapshot_notes,"余额":balances,"单据":checks,"流水":moves,"业务":business,"提示":issues,
             "退货历史":history+current_returns,"文件":{k:Path(config[k]).name for k in ("closing","opening","flow","orders","returns","inbound","fob","orders_extra","inbound_extra","returns_extra","samples","cases") if config.get(k)}}
    if not any([moves,business]):warn("当月无流水及业务","所选月份","请检查导出期间与筛选条件。")
    # Each run has its own files; earlier results and accounting entries remain available.
    dest=Path(tempfile.mkdtemp(prefix=datetime.now().strftime("核对_%H%M%S_"),dir=out))
    raw=json.dumps(payload,ensure_ascii=False,separators=(",",":"))
    (dest/"data.json").write_text(raw,"utf-8")
    html=(APP/"report.html").read_text("utf-8").replace("/*__DATA__*/null",raw.replace("<","\\u003c"))
    (dest/"月结对照.html").write_text(html,"utf-8")
    for name,val in [("本月快照",[[*k,v] for k,v in closing.items()]),("退货归档",current_returns)]:
        if name=="本月快照" and not closing:continue
        with tempfile.NamedTemporaryFile(mode="w",encoding="utf-8",dir=out,delete=False) as tmp:
            json.dump(val,tmp,ensure_ascii=False)
        os.replace(tmp.name,out/(name+".json"))
    return dest


def shortrefs(values):
    if not values:return ""
    # Compact consecutive item references without losing any row numbers.
    groups=defaultdict(list)
    for v in values:
        prefix,n=v.rsplit("!",1);groups[prefix].append(int(n))
    return "；".join(f"{p}!"+",".join(map(str,rows)) for p,rows in groups.items())


if __name__=="__main__":
    conf=json.loads(Path(sys.argv[1]).read_text("utf-8-sig"))
    try:
        print(run(conf))
    except Exception as error:
        print(str(error),file=sys.stderr);sys.exit(1)
