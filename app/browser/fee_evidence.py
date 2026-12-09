"""Attribute billing rows to the documents selected in the fee workflow."""
from collections import Counter, defaultdict
from decimal import Decimal
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col
from openpyxl.pivot import table as pt
from openpyxl.worksheet.table import Table
import fee_board
import fees

INBOUND, RENT, ORDER, RETURN, VAS = ("Inbound Fees", "Warehouse Storage Service Fees",
                                    "Order Fees", "Return Fees", "VAS and IVAS")
RENT_FIELDS = {"Storage Fee":"仓租金额(不含税)", "Peak season storage surcharge":"旺季附加费(不含税)",
               "Overage Storage Surcharge":"超库龄附加费(不含税)", "Oversize Storage Surcharge":"超尺寸附加费(不含税)"}
TAX_ITEMS = {"仓储费":"Storage Fee","旺季仓储附加费":"Peak season storage surcharge",
             "旺季附加费":"Peak season storage surcharge","超库龄附加费":"Overage Storage Surcharge","超尺寸附加费":"Oversize Storage Surcharge"}
def decimal(value):
    return Decimal(str(value or 0))

def allocate(amount, weights, *, use_row_order=False):
    weights={sku:v for sku,v in weights.items() if v>0}
    units=sum(weights.values())
    exact={sku:Decimal(abs(amount))*v/units for sku,v in weights.items()}
    shares={sku:int(v) for sku,v in exact.items()}
    order={k:i for i,k in enumerate(weights)}
    for sku in sorted(shares,key=lambda k:(shares[k]-exact[k],order[k] if use_row_order else k))[:abs(amount)-sum(shares.values())]:
        shares[sku]+=1
    return {k:(-v if amount<0 else v) for k,v in shares.items()}

def read_sources(paths,board):
    docs={}
    rent={}
    transfers={}
    conflicts=set()
    needed={x for row in board["rows"] for x in (row["doc"],row["related"]) if x}
    catalog=[]
    rent_rows=[];tax_rows=[]
    def save(key,value,store):
        if key in store and store[key][0]!=value[0]:conflicts.add(key)
        else:store[key]=value
    for path in paths:
        book=load_workbook(path,read_only=True,data_only=True)
        label=path.name
        try:
            if "仓租明细" in book:
                rows=fee_board.records(book,"仓租明细")
                collected=defaultdict(lambda:defaultdict(Counter))
                refs=defaultdict(lambda:defaultdict(list))
                taxes=defaultdict(dict)
                for n,r in enumerate(rows,2):
                    doc=str(r.get("单号") or r.get("仓租单号") or ""); sku=r.get("商品编码")
                    rent_rows.append([doc,r.get("仓库"),r.get("计费时间"),sku,r.get("数量"),r.get("计费币种"),*[r.get(f) for f in RENT_FIELDS.values()],label,n,"本账期" if doc in needed else "其他账期"])
                    if doc not in needed or not sku:continue
                    curr=r["计费币种"]
                    for item,f in RENT_FIELDS.items():
                        weight=decimal(r[f])
                        if weight:
                            key=(curr,item);collected[doc][key][sku]+=weight
                            refs[doc][(key,sku)].append(n)
                if "附加税费明细" in book:
                    for n,r in enumerate(fee_board.records(book,"附加税费明细"),2):
                        doc=r.get("仓租单号");item=TAX_ITEMS.get(r.get("税金基费费用项"))
                        tax_rows.append([doc,r.get("税金项"),r.get("税金基费费用项"),r.get("税金基费金额"),r.get("税率(%)"),r.get("税金金额"),label,n])
                        if doc in needed and item:
                            taxes[doc][item]=(decimal(r["税金金额"]),n)
                for doc,amounts in collected.items():
                    save(doc,((amounts,{k:v[0] for k,v in taxes[doc].items()}),label,refs[doc],taxes[doc]),rent)
                role="仓租 SKU 明细"
            elif "退货商品信息" in book or "订单列表" in book:
                is_ret="退货商品信息" in book
                role="退货列表" if is_ret else "订单列表"
                rows=fee_board.order_rows(path,label)
                grouped=defaultdict(list)
                for r in rows:
                    if r["单号"] in needed:grouped[r["单号"]].append(r)
                for doc,lines in grouped.items():
                    q=Counter();platforms={r["平台"] for r in lines if r.get("平台")}
                    for r in lines:q[r["SKU"]]+=decimal(r.get("申报" if is_ret else "数量"))
                    if len(platforms)>1 or (is_ret and any(r.get("实物SKU") and r["实物SKU"]!=r["SKU"] for r in lines)):
                        conflicts.add(doc)
                    save(doc,((q,next(iter(platforms),"")), "；".join(r["商品行"] for r in lines)),docs)
            elif "商品信息" in book:
                role="入库单列表";grouped=defaultdict(Counter);refs=defaultdict(list)
                incoming={}
                if "海外仓储入库信息" in book:
                    for n,r in enumerate(fee_board.records(book,"海外仓储入库信息"),2):
                        outbound=str(r.get("跟踪号") or "").strip()
                        if outbound in needed and r.get("入库单状态")=="海外上架完成":
                            incoming[r["入库单号"]]=(outbound,str(r.get("目的仓（区域）") or ""),f"{label} / 海外仓储入库信息!{n}")
                for n,r in enumerate(fee_board.records(book,"商品信息"),2):
                    if "入库单号" not in r:raise ValueError(f"{label} 缺少入库单号。")
                    doc=r["入库单号"]
                    if doc in needed or doc in incoming:
                        grouped[doc][r["商品编码"]]+=decimal(r["商品上架总数"])
                        refs[doc].append(f"{label} / 商品信息!{n}")
                for doc,q in grouped.items():
                    ref="；".join(refs[doc])
                    if doc in needed:save(doc,((q,""),ref),docs)
                    if doc in incoming:
                        outbound,region,header=incoming[doc]
                        save(outbound,((doc,region,q),header+"；"+ref),transfers)
            else:raise ValueError(f"无法识别 {label} 的业务类型，请选择订单、退货、入库或仓租明细。")
            catalog.append([role,label])
        finally:book.close()
    return docs,rent,transfers,conflicts,catalog,rent_rows,tax_rows

def compute(board,parts,paths):
    docs,rent,transfers,conflicts,catalog,rent_rows,tax_rows=read_sources(paths,board)
    views=[]
    for row,original in zip(board["rows"],parts,strict=True):
        g,doc,cur,item,amt=(row[k] for k in ("group","doc","currency","item","cents"))
        p=original[0];lookup=row["related"] if g in (VAS,"Claim and Refund") else doc
        platform=p.get("platform") or row["label"] or "待确认";channel=p["channel"]
        q={};ev=p["basis"];method=p["method"];kind="费用";shares=None
        if g==RENT:
            kind="加拿大 HST" if "HST" in row.get("feeDetail","").upper() else "仓租原费"
            method="待补仓租 SKU 明细";ev=doc;shares={"待补仓租明细":amt}
            if doc in rent and doc not in conflicts:
                (amounts,_),file,refs,taxes=rent[doc];key=(cur,item);q=amounts.get(key,{})
                raw=sum(q.values());tax=taxes.get(item)
                ok=(tax and tax[0]*100==amt) if kind=="加拿大 HST" else abs(raw*100-amt)<=Decimal("1")
                if raw>0 and ok:
                    shares=allocate(amt,q);method="按同单同费项 SKU 税基" if kind=="加拿大 HST" else "仓租 SKU 原费"
                    ev={k:file+" / 仓租明细!"+",".join(map(str,refs[key,k]))+(f"；附加税费明细!{tax[1]}" if kind=="加拿大 HST" else "") for k in shares}
                elif amt:method="仓租明细与账单费项待核"
        elif lookup in conflicts:
            shares={"待分摊":amt};method="同单的商品、数量或平台有冲突，请核对原单";ev=docs[lookup][1] if lookup in docs else lookup
        elif lookup in docs:
            (q,pl),ev=docs[lookup]
            if pl:
                platform=pl;channel=board["channels"].get(pl,fees.PENDING)
            if g==RETURN and not pl and row["related"] in docs and row["related"] not in conflicts:
                (_,orig_platform),order_ref=docs[row["related"]]
                if orig_platform in board["channels"]:
                    platform=orig_platform;channel=board["channels"][platform];ev+="；原订单渠道 "+order_ref
            if g==ORDER and channel==fees.PENDING and str(row.get("orderType") or "").casefold()=="transfer order":
                if doc in transfers:
                    (inbound,region,received),receipt_ref=transfers[doc]
                    if str(row.get("origin") or "").startswith("US") and row.get("destination")=="CA" and region.startswith("CA[") and q and q==received:
                        channel="美仓转加拿大仓";ev+="；目的仓入库 "+inbound+" · "+receipt_ref
            if g==VAS:
                shares={"按渠道归集":amt};method="Associated Order No 查订单平台"
            elif g=="Claim and Refund" and len(q)==1:
                shares={next(iter(q)):amt};method="关联出库单唯一 SKU"
            elif g==fees.CLAIM:
                shares={"待分摊":amt};method="原出库单含多个 SKU，需理赔明细确认受损商品"
                ev+="；候选商品 "+" / ".join(sorted(q))
            elif g in (INBOUND,ORDER,RETURN):
                method={INBOUND:"按入库单上架件数",ORDER:"按订单实发件数",RETURN:"按退货单申报件数"}[g]
                if q and all(v>0 for v in q.values()):shares=allocate(amt,q,use_row_order=g==RETURN)
                elif g==INBOUND and len(q)==1:
                    shares={next(iter(q)):amt};method="单一入库 SKU；单据上架数为零"
                else:shares={"待分摊":amt};method="商品件数待补"
        elif g==VAS:
            shares={"按渠道归集":amt};method="按现有单据渠道" if channel!="待确认" else "待补关联出库单"
        if shares is None:
            result=[(s["sku"],s["amount"],s["method"],s["basis"],dict(s["products"]).get(s["sku"]),sum(v or 0 for _,v in s["products"])) for s in original]
        else:
            result=[(sku,value,method,ev[sku] if isinstance(ev,dict) else ev,q.get(sku),sum(q.values())) for sku,value in shares.items()]
        if g==RETURN and lookup not in docs and p.get("returnLevel")=="仅原发货单":
            result=[("待分摊",amt,"待补退货单确认退回商品",ev,None,0)]
        if g==INBOUND:platform=channel="入库"
        if g==RENT:platform=channel="仓储"
        assert sum(v[1] for v in result)==amt
        for sku,value,how,why,weight,total in result:
            views.append([g,platform,channel,sku,doc,row["related"],item,kind,cur,weight,total,how,why,row["file"],row["line"],amt/100,*[value/100 if c==cur else 0 for c in board["currencies"]]])
    return views,catalog,rent_rows,tax_rows

def review_reason(row):
    group,platform,channel,sku=row[:4]
    how=row[11]
    if str(sku).startswith("待"):
        if group==RENT and how=="待补仓租 SKU 明细":
            return "缺仓租 SKU 明细，请按仓租单号和实际计费日期补导"
        if group==RETURN and how=="待分摊":
            return "缺退货商品或件数，请按退货单号补导跨期退货列表"
        if group==INBOUND and how=="待分摊":
            return "缺入库商品或上架件数，请按入库单号补导跨期入库列表"
        return how+" · "+str(row[12])
    if group in (ORDER,RETURN,VAS) and channel in ("",None,fees.PENDING):
        if group==VAS:return "待查 Associated Order No 对应订单的平台及渠道"
        if group==ORDER and platform=="OTHER-API":return "渠道待核，如属调拨请补目的仓入库回单以核对跟踪号和商品件数"
        return "待查订单平台及记账渠道（"+str(platform)+"）"
    return ""


def reconcile(data,board,views):
    """Feed the final evidence back into every derived field; retain native bill columns."""
    by_line=defaultdict(list)
    for r in views:by_line[r[13],r[0],r[14]].append(r)
    native={(r["账单号"],g,r["源表行"]):r for g in fees.GROUPS for r in data["raw"].get(g,())}
    original={r[0]:r for r in data["issues"]}
    line_refs=set()
    pending=defaultdict(list)
    audit=[]
    totals=defaultdict(Decimal)
    for line in data["detail"]:
        bill,g,doc=line[:3];file,n=line[12:14];cur=line[11]
        ref=f"{bill} / {g}!{n}";line_refs.add(ref)
        rows=by_line[file,g,n];j=16+board["currencies"].index(cur)
        if not rows or sum(fee_board.cents(r[j]) for r in rows)!=fee_board.cents(line[10]):
            raise ValueError(f"{ref} 分摊未平，请核对账单源行。")
        rec=native[bill,g,n]
        skus=list(dict.fromkeys(str(r[3]) for r in rows))
        if g==INBOUND:
            label=" / ".join(dict.fromkeys(fees.OVERSEAS_SKU.get(k,k) for k in skus))
            channel=label
            rec["海外原商品编码"]=" / ".join(skus)
        else:
            label=rows[0][1];channel=rows[0][2]
        basis="；".join(dict.fromkeys(r[11]+" · "+str(r[12]) for r in rows))
        rec["商品编码" if g==INBOUND else "归属"]=label
        rec["记账渠道"]=channel;rec["归属依据"]=basis
        line[8:10]=[label,channel]
        totals[g,label,channel,cur]+=line[10]
        reasons=set()
        for r in rows:
            reason=review_reason(r)
            if reason:
                pending[g,doc,cur,reason].append((ref,decimal(r[j])))
                reasons.add(reason)
        if ref in original:
            audit.append([ref,doc,original[ref][2],"待确认" if reasons else "已归属",label,channel," / ".join(skus),cur,line[10],basis])
    issues=[r for r in data["issues"] if r[0] not in line_refs]
    for (g,doc,cur,reason),items in pending.items():
        refs=list(dict.fromkeys(ref for ref,_ in items))
        issues.append(["；".join(refs),doc,reason,cur,sum(v for _,v in items)])
    for bill,group,cur,expected,actual,diff,status in data["checks"]:
        if status!="相符" and (expected or actual or diff):
            issues.append([bill,group,status+"，请核对本账期"+cur+"金额",cur,expected if actual is None else diff])
    data["issues"]=issues
    data["breakdown"]=fees.build_breakdown(data["month"],board["currencies"],data["raw"],data["detail"],totals)
    return audit


# The approved summary has one compact row-label column and one column per currency.
SUMMARY_SECTIONS=[
    ("BillSummary","Fulfillment Services Fee  |  大项汇总"),
    ("BillItems","Fulfillment Services Fee  |  大项及费用明细"),
    ("InboundSku","Inbound Fees  |  入库费按 SKU"),
    ("OrderSku","Order Fees  |  正向物流费按平台、SKU"),
    ("ReturnSku","Return Fees  |  逆向物流费按平台、SKU"),
    ("InterceptChannel","VAS and IVAS  |  拦截费按渠道"),
    ("RentSku","Warehouse Storage Service Fees  |  仓租按 SKU"),
]

def section_bar(ws,row,start,end,title,color,height,size=11):
    ws.merge_cells(start_row=row,start_column=start,end_row=row,end_column=end)
    cell=ws.cell(row,start,title)
    cell.fill=PatternFill("solid",fgColor=color)
    cell.font=Font(name="Microsoft YaHei",bold=True,color="FFFFFF",size=size)
    cell.alignment=Alignment(vertical="center")
    ws.row_dimensions[row].height=height


def compact_pivot(ws,source,top,left,section,title,labels,measures,keys,fields,maps,cache,pivotfields,totals,cache_id,sku_rank=None):
    name,currencies=section
    source_table=Table(displayName="Data"+name,ref=source.dimensions)
    source.auto_filter.ref=None  # The Excel table owns its filter.
    source.add_table(source_table)
    cache.cacheSource.worksheetSource.ref=None
    cache.cacheSource.worksheetSource.sheet=None
    cache.cacheSource.worksheetSource.name=source_table.displayName
    cache.refreshOnLoad=True  # Populate Excel drill-through records from the embedded source table.
    ordered=[]
    for depth,k in enumerate(keys):
        values=list(maps[k])
        if sku_rank and labels[depth] in ('SKU','原始SKU/规格'):
            values.sort(key=sku_rank)
        elif labels[depth]!="费用大项":values.sort(key=lambda v:str(v))
        order={v:i for i,v in enumerate(values)};ordered.append(order)
        field=pivotfields[k];field.compact=True;field.outline=True;field.defaultSubtotal=True;field.subtotalTop=True
        field.items=[pt.FieldItem(x=maps[k][v]) for v in values]+[pt.FieldItem(t="default")]
    width=len(currencies)
    section_bar(ws,top,left,left+width,title,"305668",22)
    caption=" / ".join(labels)
    for j,text in enumerate([caption,*currencies]):
        h=ws.cell(top+1,left+j,text);h.fill=PatternFill("solid",fgColor="DCE9EF");h.font=Font(bold=True,color="203D4C")
    row=top+2;rowitems=[];number_format='#,##0.00;(#,##0.00);"-"'
    def amounts(line,vals,bold):
        for j,v in enumerate(vals,1):
            c=ws.cell(line,left+j,round(v,2));c.number_format=number_format
            if bold:c.font=Font(bold=True,color="203D4C")
    parents=defaultdict(list)
    for path,vals in totals.items():parents[path[0]].append((path,vals))
    for parent in ordered[0]:
        children=parents[parent]
        if not children:continue
        nested=len(keys)>1
        cell=ws.cell(row,left,parent)
        if nested:cell.font=Font(bold=True,color="203D4C")
        amounts(row,[sum(vals[i] for _,vals in children) for i in range(width)],nested)
        rowitems.append(pt.RowColItem(x=[pt.Index(v=ordered[0][parent])]))
        row+=1
        if nested:
            for path,vals in sorted(children,key=lambda x:ordered[1][x[0][1]]):
                c=ws.cell(row,left,path[1]);c.alignment=Alignment(indent=1)
                amounts(row,vals,False)
                rowitems.append(pt.RowColItem(r=1,x=[pt.Index(v=ordered[1][path[1]])]));row+=1
    ws.cell(row,left,"总计").font=Font(bold=True,color="203D4C")
    amounts(row,[sum(r[i] for r in totals.values()) for i in range(width)],True)
    for j in range(width+1):ws.cell(row,left+j).fill=PatternFill("solid",fgColor="DCE9EF")
    rowitems.append(pt.RowColItem(t="grand",x=[pt.Index()]))
    num_id=ws.cell(row,left+1)._style.numFmtId
    table=pt.TableDefinition(name=name,cacheId=cache_id,dataCaption="值",compact=True,outline=True,
        compactData=True,outlineData=True,rowHeaderCaption=caption,gridDropZones=False,
        createdVersion=8,updatedVersion=8,minRefreshableVersion=3,indent=0,
        location=pt.Location(ref=f"{col(left)}{top+1}:{col(left+width)}{row}",firstHeaderRow=0,firstDataRow=1,firstDataCol=1),
        pivotFields=pivotfields,rowFields=[pt.RowColField(x=k) for k in keys],rowItems=rowitems,
        colFields=[pt.RowColField(x=-2)] if width>1 else [],
        colItems=[pt.RowColItem(i=i,x=[pt.Index(v=i)]) for i in range(width)],
        dataFields=[pt.DataField(name=c,fld=f,baseField=0,baseItem=0,numFmtId=num_id) for c,f in zip(currencies,fields)],
        pivotTableStyleInfo=pt.PivotTableStyle(name="PivotStyleMedium9",showRowHeaders=True,showColHeaders=True))
    table.cache=cache;ws.add_pivot(table)
    return row+2


def layout(wb,front,board,views,catalog,rent_rows,tax_rows,sheet,pivot):
    cur=board["currencies"];src=board["sourceSummary"]
    major=[];items=[];has_children={(r[0],r[1]) for r in src if r[1]!=r[2]}
    for bill,g,item,line,*values in src:
        if g=="Subtotal":continue
        row=[g,item,bill,line,*[v/100 for v in values]]
        if g==item:major.append(row)
        if g!=item or (bill,g) not in has_children:items.append(row)
    h=["费用大项","费用子项","账单号","合并summary行",*cur]
    common=["费用大项","原始平台","渠道","SKU","业务单号","关联出库单","收费项目","费用性质","币种","权重","同单权重","分摊方式","业务依据","账单文件","源表行","原行净额",*cur]
    blocks=[]
    def block(name,title,fields,rows,head,left,top,i):
        currency_headers={"USD":"美元金额","CAD":"加元金额"}
        source_measures=[currency_headers.get(c,c+"金额") for c in cur]
        srcsheet=sheet(wb,name,head[:-len(cur)]+source_measures,rows)
        pivot_name,section_title=SUMMARY_SECTIONS[i]
        if not rows:
            section_bar(front,top,left,left+len(cur),section_title+" · 本期无记录","305668",22)
            return top+3
        following=pivot(wb,front,section_title,srcsheet,fields,source_measures,origin=(top,left),cache_id=120+i,compact=(pivot_name,cur))
        idx=[head.index(k) for k in fields]
        sums=defaultdict(lambda:[0]*len(cur))
        for row in rows:
            for j,val in enumerate(row[-len(cur):]):sums[tuple(row[k] for k in idx)][j]+=round(val*100)
        blocks.append({"title":title,"fields":fields,"rows":[[*k,*v] for k,v in sums.items()]})
        return following
    right=len(cur)+3
    end=right+len(cur)
    year,month=board["month"].split("-")
    section_bar(front,1,1,end,f"{year}年{int(month)}月  |  谷仓履约费用","2B4551",33,17)
    front.merge_cells(start_row=2,start_column=1,end_row=2,end_column=end)
    count=len({r["bill"] for r in board["rows"]})
    front["A2"]=f"{count} 期账单合并 · 原币列示 · 展开平台可查 SKU，双击金额可查底表记录"
    front.row_dimensions[2].height=24
    front.sheet_view.showGridLines=False;front.sheet_view.zoomScale=85
    front.column_dimensions["A"].width=40
    front.column_dimensions[col(right-1)].width=4
    front.column_dimensions[col(right)].width=46
    for i in range(1,len(cur)+1):
        for c in (1+i,right+i):front.column_dimensions[col(c)].width=17
    l=block("大项底表","Fulfillment Services Fee · 大项汇总",["费用大项"],major,h,1,4,0)
    rr=block("费项底表","账单收费子项",["费用大项","费用子项"],items,h,right,4,1)
    for i,(g,name,fields,side) in enumerate([(INBOUND,"入库",["SKU"],0),(ORDER,"正向",["原始平台","SKU"],0),(RETURN,"逆向",["原始平台","SKU"],0),(VAS,"拦截",["渠道"],1),(RENT,"仓租",["SKU"],1)],2):
        nextrow=block(name+"底表",name+"费用 · "+" × ".join(fields),fields,[r for r in views if r[0]==g],common,right if side else 1,rr if side else l,i)
        if side:rr=nextrow
        else:l=nextrow
    others=[r for r in views if r[0] not in (INBOUND,ORDER,RETURN,VAS,RENT)]
    if others:sheet(wb,"其他费用底表",common,others)
    balances=[]
    for group in dict.fromkeys(r[0] for r in major):
        for j,c in enumerate(cur):
            billed=sum(round(r[-len(cur)+j]*100) for r in major if r[0]==group)
            match=[r for r in views if r[0]==group]
            allocated=sum(round(r[-len(cur)+j]*100) for r in match)
            missing=sum(round(r[-len(cur)+j]*100) for r in match if review_reason(r))
            balances.append([group,c,billed/100,(allocated-missing)/100,missing/100,(allocated-billed)/100])
    sheet(wb,"分币种核对",["费用大项","币种","Summary金额","已归属","待补","明细减账单"],balances)
    sheet(wb,"费用合并资料",["资料类型","已选文件"],catalog or [["业务单据","本次未选择，详见底表依据"]])
    if rent_rows:sheet(wb,"仓租SKU原始行",["仓租单号","仓库","计费日期","SKU","数量","币种","基础仓租","旺季附加","超库龄附加","超尺寸附加","文件","原表行","账单范围"],rent_rows)
    if tax_rows:sheet(wb,"仓租税费依据",["仓租单号","费用名称","计税项目","税基","税率（%）","税额","文件","原表行"],tax_rows)
    missing_rent={r[4] for r in views if r[0]==RENT and review_reason(r)}
    if missing_rent:
        front.merge_cells(start_row=rr,start_column=right,end_row=rr+1,end_column=end)
        note=front.cell(rr,right,f"有 {len(missing_rent)} 张仓租单尚待确认 SKU 归属。金额列在仓租透视表的待补行，单号和原因见「待确认」。")
        note.alignment=Alignment(wrap_text=True,vertical="center")
        note.fill=PatternFill("solid",fgColor="FFE8CF")
    front.freeze_panes="A3"
    return blocks



def read_report(path):
    """Rebuild the on-screen pivots from either approved ledger schema."""
    import re
    book=load_workbook(path,read_only=True,data_only=True)
    try:
        names=["大项底表","费项底表","入库底表","正向底表","逆向底表","拦截底表","仓租底表"]
        if any(name not in book for name in names):
            raise ValueError("请选择含大项、入库、正向、逆向、拦截与仓租底表的费用汇总工作簿。")
        title=str(book.worksheets[0]["A1"].value or "")
        month=re.search(r"(20[0-9]{2})[年-]([01][0-9])",title)
        if month:
            month="-".join(month.groups())
        elif "账单基础数据" in book:
            months={str(r.get("账期开始"))[:7] for r in fee_board.records(book,"账单基础数据")}
            month=next(iter(months)) if len(months)==1 else None
        if not month or not re.fullmatch(r"20[0-9]{2}-(0[1-9]|1[0-2])",month):
            raise ValueError("未找到唯一账期，无法归入对应月份。")
        blocks=[]
        titles=["Fulfillment Services Fee · 大项汇总","账单收费子项","入库费用 · SKU","正向费用 · 原始平台 × SKU",
                "逆向费用 · 原始平台 × SKU","拦截费用 · 渠道","仓租费用 · SKU"]
        fields=[["费用大项"],["费用大项","收费子项"],["SKU"],["原始平台","SKU"],["原始平台","SKU"],["渠道"],["SKU"]]
        for name,title,keys in zip(names,titles,fields):
            rows=iter(fees.values(book[name]));header=next(rows)
            header=[{"美元金额":"USD","加元金额":"CAD","费用子项":"收费子项"}.get(k,k[:3] if isinstance(k,str) and re.fullmatch(r"[A-Z]{3}金额",k) else k) for k in header]
            if name==names[0]:
                currencies=[k for k in header if isinstance(k,str) and re.fullmatch(r"[A-Z]{3}",k) and k!="SKU"]
                if not currencies:raise ValueError("大项底表缺少原币金额列。")
            ix=[header.index(k) for k in keys];ixc=[header.index(c) for c in currencies]
            sums=defaultdict(lambda:[0]*len(ixc))
            for r in rows:
                if not r or not r[0]:continue
                group=tuple(r[n] for n in ix)
                for j,n in enumerate(ixc):sums[group][j]+=fee_board.cents(r[n])
            blocks.append({"title":title,"fields":keys,"rows":[[*k,*v] for k,v in sums.items()]})
        return dict(month=month,blocks=blocks,currencies=currencies)
    finally:book.close()
