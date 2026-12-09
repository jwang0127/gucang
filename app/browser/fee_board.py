"""Read the same billing outputs for the monthly browser workspace."""
from collections import defaultdict
from decimal import Decimal
from openpyxl import load_workbook
import fees
import reconcile


def cents(value):
    scaled = Decimal(str(value or 0)) * 100
    if scaled != scaled.to_integral_value():
        raise ValueError("费用含不足一分的金额，请先核实原表。")
    return int(scaled)


def records(book, name):
    rows = fees.values(book[name])
    return [dict(zip(rows[0], row)) for row in rows[1:] if any(v is not None for v in row)]


LEDGER_FIELDS=["账单号","费用类别","业务单号","关联单号","仓库","计费时间","费用类型","费用明细","平台或SKU","记账归属","未税净额","币种","来源文件","源表行"]


def make_board(month, currencies, lines, raw, summary, invoice, partial):
    rows=[]
    for r in lines:
        bill, group, line = r["账单号"], r["费用类别"], r["源表行"]
        source = raw.get((bill,group,line), {})
        rows.append(dict(bill=bill,group=group,line=line,file=r["来源文件"],
                         doc=str(r["业务单号"] or ""),related=str(r["关联单号"] or ""),
                         feeDetail=str(source.get("Fee Detail") or ""),ref=str(source.get("Reference No.") or ""),rawSku=str(source.get("SKU") or ""),
                         orderType=source.get("Order Type"), origin=source.get("Warehouse Code"), destination=source.get("Destination Country"),
                         label=r["平台或SKU"] or "",channel=r["记账归属"] or "",item=r["费用类型"] or "",
                         warehouse=r["仓库"] or "",currency=r["币种"],cents=cents(r["未税净额"])))
    services=defaultdict(lambda:[0]*len(currencies))
    sources=[]
    for i,(bill,group,item,*amounts) in enumerate(summary,2):
        vals=[cents(v) for v in amounts[:len(currencies)]]
        sources.append([bill,group,item,i,*vals])
        for j,v in enumerate(vals):services[group,item][j]+=v
    return dict(month=month,currencies=currencies,rows=rows,sourceSummary=sources,
                services=[[g,k,*v] for (g,k),v in services.items()],names=fees.NAMES,channels=fees.CHANNEL,
                invoice=invoice,partial=partial)


def from_prepared(data):
    raw={(r["账单号"],g,r["源表行"]):r for g in fees.GROUPS for r in data["raw"].get(g,())}
    return make_board(data["month"],data["currencies"],(dict(zip(LEDGER_FIELDS,r)) for r in data["detail"]),
                      raw,data["summary"],[r[6] for r in data["checks"] if r[1]=="发票 / 账单含税小计"],
                      any(r[1]=="账期未覆盖整月" for r in data["issues"]))


def read(path):
    book=load_workbook(path,read_only=True,data_only=True)
    try:
        if not {"账单基础数据","汇总","summary","账期核对","待确认"}.issubset(book.sheetnames):
            raise ValueError("请选择本工具生成的谷仓费用合并 Excel。原始账单请从「费用合并」导入。")
        months={str(r["账期开始"])[:7] for r in records(book,"账单基础数据")}
        if len(months)!=1:raise ValueError("工作簿需要包含同一月份的账单。")
        summary=records(book,"summary")
        currencies=[k.split()[0] for k in summary[0] if isinstance(k,str) and k.endswith(" total charges")]
        raw={(r["账单号"],g,r["源表行"]):r for g in fees.GROUPS if g in book for r in records(book,g)}
        return make_board(months.pop(),currencies,records(book,"汇总"),raw,
                          ([r["账单号"],r["上级类别"],r["收费项目"],*[r[c+" total charges"] for c in currencies]] for r in summary),
                          [r["状态"] for r in records(book,"账期核对") if r["核对项目"]=="发票 / 账单含税小计"],
                          any(r["事项或单号"]=="账期未覆盖整月" for r in records(book,"待确认")))
    finally:
        book.close()


def sku_summary(wb,front,board,parts,sheet,pivot):
    groups=list(dict.fromkeys([fees.ORDER,fees.RETURN,*[r["group"] for r in board["rows"]]]))
    measures=[(g,c) for g in groups for c in board["currencies"]]
    names=[board["names"].get(g,g)+" "+c for g,c in measures]
    if len(board["rows"])!=len(parts):raise ValueError("分摊与原账单行数不一致")
    rows=[]
    for r,split in zip(board["rows"],parts):
        if not split or any(type(p["amount"])!=int or p["amount"]*r["cents"]<0 for p in split) or sum(p["amount"] for p in split)!=r["cents"]:
            raise ValueError(f'{r["bill"]} / {r["group"]}!{r["line"]} 分摊与原账单不符')
        j=measures.index((r["group"],r["currency"]))
        for p in split:
            amounts=[None]*len(names)
            amounts[j]=p["amount"]/100
            rows.append([p["sku"],r["group"],r["currency"],r["doc"],r["related"],r["bill"],r["file"],r["line"],
                         p["channel"],p["method"],p["basis"],*amounts])
    rows.sort(key=lambda r:(r[0]=="待分摊",r[0]))
    source=sheet(wb,"汇总分摊底表",["SKU","费用大类","币种","业务单号","关联单号","账单号","原文件","原表行","渠道","归属方式","分摊依据",*names],rows)
    pivot(wb,front,board["month"]+"  SKU 费用汇总",source,"SKU",names,cache_id=107)
    front["A2"]="未税原币金额。正向取 Order Fees，逆向取 Return Fees。双击金额可查来源单据。"
    front.freeze_panes="B5"
    for row in front.iter_rows(min_row=5,min_col=2,max_col=len(names)+1):
        for cell in row:cell.number_format='#,##0.00;[Red](#,##0.00);0.00'
    return front.max_row+5


def write_accounts(wb, catalog, board, parts=None):
    from fee_accounts import write_expenses, key
    labels = {fees.ORDER:'物流费-正向', fees.RETURN:'物流费-逆向', fees.STORAGE:'仓储费'}
    rows = []
    for index, row in enumerate(board['rows']):
        splits = parts[index] if parts is not None else [{'amount': row['cents'], 'channel': row['channel']}]
        for split in splits:
            channel = split['channel']
            if row['group'] == fees.INBOUND:
                platform = '入库待确认'
            elif row['group'] == fees.STORAGE or key(channel) in ('kol样机', 'other'):
                platform = '公摊'
            elif key(channel) == 'shopify':
                platform = 'Shopify公摊'
            else:
                platform = channel or '待确认'
            label = labels.get(row['group'], '')
            original = row['item'] or row['group']
            if row['group'] == fees.INBOUND:
                original += ' / ' + channel
            mapped = catalog.match(platform, original, label, summary=row['feeDetail'])
            rows.append((original, Decimal(split['amount']) / 100, row['currency'], row['doc'],
                         f'{row["file"]} / {row["group"]}!{row["line"]}', mapped))
    return write_expenses(wb, catalog, rows)


def export(board, parts, out, sheet, pivot, catalog=None):
    from openpyxl import Workbook
    wb = Workbook()
    front = wb.active
    front.title = "summary 汇总"
    next_row=sku_summary(wb,front,board,parts,sheet,pivot)
    skus = wb.create_sheet("SKU透视")
    currencies = board["currencies"]
    ledger, allocations = [], []
    headers = ["账单号", "费用大类", "业务单号", "关联单号", "平台参考号", "仓库", "收费项目",
               "原平台或商品", "记账归属", "记账摘要", "币种", "原账单文件", "原表行"]
    def measures(amount, currency):
        return [amount / 100 if c == currency else 0 for c in currencies]
    if len(board["rows"]) != len(parts):
        raise ValueError("SKU 归属与账单行数不一致，请刷新。")
    for r, split in zip(board["rows"], parts):
        total = r["cents"]
        if not split or any(type(p["amount"]) is not int or p["amount"] * total < 0 for p in split) or sum(p["amount"] for p in split) != total:
            raise ValueError(f'{r["bill"]} / {r["group"]}!{r["line"]} 的分摊金额与原账单不符。')
        channel = split[0]["channel"]
        memo = f'谷仓{board["month"].replace("-", ".")} {board["names"].get(r["group"], r["group"])} {channel}'
        base = [r["bill"],r["group"],r["doc"],r["related"],r["ref"],r["warehouse"],r["item"],
                r["label"],channel,memo,r["currency"],r["file"],r["line"]]
        ledger.append(base + measures(total, r["currency"]))
        for p in split:
            allocations.append(base + [r["rawSku"],p["productText"],p["evidence"],p["sku"],p["method"],p["basis"]] + measures(p["amount"], r["currency"]))
    source = sheet(wb,"费用底表",headers+currencies,ledger)
    sku_source = sheet(wb,"SKU分摊底表",headers+["账单SKU原文","关联SKU与件数","关联单据依据","SKU","归属方式","分摊依据"]+currencies,allocations)
    summary = board["sourceSummary"]
    with_children = {(r[0],r[1]) for r in summary if r[1] != r[2]}
    children = [[bill, group, item, line, *[v/100 for v in amounts]]
                for bill,group,item,line,*amounts in summary
                if group != "Subtotal" and (item != group or (bill,group) not in with_children)]
    service = sheet(wb,"收费子项底表",["账单号","费用大类","收费项目","合并表summary行",*currencies],children)
    pivot(wb,front,"费用大类 · 未税",source,"费用大类",currencies,origin=(next_row,1),cache_id=101)
    pivot(wb,front,"收费子项 · 账单 Summary",service,["费用大类","收费项目"],currencies,
          origin=(next_row, len(currencies)+5),cache_id=102)
    pivot(wb,front,"平台及记账归属",source,["费用大类","原平台或商品","记账归属"],currencies,
          origin=(next_row+10+len({r[1] for r in ledger}),1),cache_id=103)
    pivot(wb,skus,"SKU 费用归属",sku_source,["SKU","费用大类","记账归属"],currencies,["仓库","归属方式"],cache_id=104)
    skus.freeze_panes="B6"
    checks=[]
    for bill,g,item,line,*target in summary:
        if g!=item or g=="VAT Adjustment":continue
        actual=[sum(r["cents"] for r in board["rows"] if r["bill"]==bill and (g=="Subtotal" or r["group"]==g) and r["currency"]==c) for c in currencies]
        for c,expected,amt in zip(currencies,target,actual):
            checks.append([bill,g,c,expected/100,amt/100,(amt-expected)/100])
    sheet(wb,"账单汇总校验",["账单号","原表项目","币种","Summary未税","费用底表","差额"],checks)
    for table in (source,sku_source,service):
        for row in table.iter_rows(min_row=2,min_col=table.max_column-len(currencies)+1):
            for cell in row:cell.number_format='#,##0.00;[Red](#,##0.00);–'
    linked = []
    seen_links = set()
    for r, split in zip(board["rows"], parts):
        ctx = split[0]
        for sku, qty in ctx["products"]:
            key = (r["group"], r["doc"], r["bill"], r["line"], sku)
            if key in seen_links:continue
            seen_links.add(key)
            linked.append([sku,qty,r["group"],r["doc"],r["related"],r["ref"],r["bill"],r["file"],r["line"],ctx["evidence"]])
    sheet(wb,"费用行商品关联",["关联 SKU","单据件数（按单去重）","费用大类","谷仓单号","关联原单","平台参考号","账单号","原账单文件","原表行","商品依据"],linked)
    return_rows=[]
    receipts={}
    for r,split in zip(board["rows"],parts):
        if r["group"]!=fees.RETURN:continue
        info=split[0]
        for p in split:
            return_rows.append([p["sku"],r["item"],p["returnLevel"],r["doc"],r["related"],r["bill"],r["file"],r["line"],p["basis"],*measures(p["amount"],r["currency"])])
        if info["claims"]:
            for line in info["claims"]:
                receipts[r["doc"],line["商品行"]]=[r["doc"],line.get("原出库单") or r["related"],line["SKU"],line["实物SKU"],
                    line["申报"],line["实收"],line["上架"],info["returnLevel"],line["商品行"]]
        else:
            for sku,_ in info["products"]:
                receipts[r["doc"],sku]=[r["doc"],r["related"],sku,None,None,None,None,info["returnLevel"],info["evidence"]]
    return_source=sheet(wb,"退货费用底表",["SKU","退货收费项目","证据层级","退货单号","关联原单","账单号","原账单文件","原表行","归属依据",*currencies],return_rows)
    sheet(wb,"退货商品对照",["退货单号","原出库单号","关联或申报SKU","退单实物编码","申报件数","实收件数","上架件数","证据层级","原表行"],receipts.values())
    pivot(wb,wb.create_sheet("退货费用按SKU",3),"退货费用按 SKU",return_source,["SKU","退货收费项目","证据层级"],currencies,cache_id=106)
    shipping_costs(wb, board, parts, sheet, pivot)
    if catalog is not None:
        write_accounts(wb, catalog, board, parts)
    wb.save(out)


def order_rows(path, filename):
    book = load_workbook(path,read_only=True,data_only=True)
    try:
        is_return = "退货商品信息" in book.sheetnames
        head,items,key = ("退货列表","退货商品信息","退货单号") if is_return else ("订单列表","商品信息","订单号")
        if head not in book or items not in book:
            raise ValueError(f"{filename} 缺少订单列表和商品信息，请导入谷仓订单或退货原表。")
        headers={str(r.get(key) or "").strip():r for r in records(book,head)}
        output=[]
        item_rows=fees.values(book[items])
        for i,values in enumerate(item_rows[1:],2):
            row=dict(zip(item_rows[0],values))
            doc=str(row.get(key) or "").strip()
            sku=str((row.get("更换商品编码") if is_return else "") or row.get("商品编码") or "").strip()
            n=row.get("上架数量" if is_return else "实发数量")
            if not doc or not sku:continue
            if not is_return and (not n or Decimal(str(n))<=0):continue
            h=headers.get(doc,{})
            if is_return:
                evidence=reconcile.return_item(row,h,f"{filename} / {items}!{i}")
                evidence["数量"]=evidence["上架"] or 0
                output.append(evidence)
                continue
            output.append({"单号":doc,"平台单号":str(h.get("平台单号") or "").strip(),"参考号":str(h.get("订单参考号") or "").strip(),
                           "平台":str(h.get("销售平台") or "").strip(),"SKU":sku,"数量":int(n),
                           "操作":"售后上架" if is_return else "出库单签出","商品行":f"{filename} / {items}!{i}"})
        return output
    finally:
        book.close()



def shipping_costs(wb, board, parts, sheet, pivot):
    from openpyxl.utils import get_column_letter
    currencies = board["currencies"]
    by_order = defaultdict(list)
    for r, split in zip(board["rows"],parts):
        if r["group"] == fees.ORDER:
            by_order[r["doc"], r["currency"]].append((r,split))
    # A parcel can incur many service charges, even across two billing periods.
    rows = []
    for (doc,cur),records in by_order.items():
        totals=defaultdict(int)
        profiles=set()
        complete=True
        for r,split in records:
            context=split[0]
            profiles.add(tuple(sorted((s,n) for s,n in context["products"])))
            for p in split:
                totals[p["sku"]]+=p["amount"]
                if p["sku"]=="待分摊" or p["conflict"]:complete=False
        items=dict(next(iter(profiles))) if len(profiles)==1 else {}
        complete=bool(complete and items and set(totals)<=set(items) and all(n and n>0 for n in items.values()))
        sources="、".join(f'{r["bill"]} / Order Fees!{r["line"]}' for r,_ in records)
        for sku in sorted(set(items)|set(totals)):
            n=items.get(sku,0); amount=totals.get(sku,0)
            rows.append([doc,cur,sku,n,amount/100,"可计单件" if complete else "整票待核",sources,
                         *[n if complete and c==cur else 0 for c in currencies],
                         *[amount/100 if complete and c==cur else 0 for c in currencies]])
    measures=[c+"计费件数" for c in currencies]+[c+"可比发货费" for c in currencies]
    src=sheet(wb,"发货单件底表",["谷仓单号","币种","SKU","关联件数","已归属或待分摊金额","纳入均价","原表行",*measures],rows)
    target=wb.create_sheet("SKU单件发货费",2)
    pivot(wb,target,"SKU 单件发货费 · 完整归属的账单出库单",src,"SKU",measures,cache_id=105)
    target["A2"]="分母按仓单、SKU、币种去重；整票尚有待分摊或数量差异时，整票排除。"
    for j,c in enumerate(currencies):
        index=2+len(measures)+j
        target.cell(4,index,c+" / 件")
        target.column_dimensions[get_column_letter(index)].width=18
        for i in range(5,target.max_row+1):
            qty=get_column_letter(2+j)+str(i)
            amount=get_column_letter(2+len(currencies)+j)+str(i)
            target.cell(i,index,f'=IF({qty}=0,"",{amount}/{qty})').number_format='0.00'
