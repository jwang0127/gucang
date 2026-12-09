import json
import hashlib
import os
import re
import shutil
from functools import partial
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col
from openpyxl.pivot import table as pt, cache as pc, record as pr
import workbook_notes
import fee_board
import fee_evidence
import fees
import reconcile

ROOT=Path("/job")
HISTORY=Path("/history")
NUM='#,##0.00;[Red](#,##0.00);0.00'


def header(ws,r=1):
    for cell in ws[r]:
        cell.fill=PatternFill("solid",fgColor="184D52")
        cell.font=Font(name="Microsoft YaHei",color="FFFFFF",bold=True)
    ws.row_dimensions[r].height=24


def sheet(wb,title,headers,rows):
    ws=wb.create_sheet(title)
    ws.append(headers)
    widths=[max(12,len(str(k))+6) for k in headers]
    for line,row in enumerate(rows,2):
        ws.append([float(v) if isinstance(v,Decimal) else v for v in row])
        for i,v in enumerate(row):
            if isinstance(v,str):
                if v.startswith("="):ws.cell(line,i+1).data_type="s"
                widths[i]=max(widths[i],min(58,len(v)+7))
    header(ws);ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
    for i,w in enumerate(widths,1):ws.column_dimensions[col(i)].width=w
    return ws


def write_cache_relationships(cache, archive, manifest):
    # openpyxl 3.1.x reads records.path before copying the assigned cache ID
    # to its records. Bind them before it serializes the relationship target.
    cache.records._id = cache._id
    pc.CacheDefinition._write_rels(cache, archive, manifest)


def pivot(wb,target,title,source,key,measures,filters=(),selected=None,chart=False, origin=(1,1), cache_id=None, compact=None, sku_rank=None):
    """Create a native Excel pivot with source records and cached visible totals."""
    top,left=origin
    def cell(r,c,value):
        return target.cell(top+r-1,left+c-1,value)
    allrows=iter(source.values);names=list(next(allrows));data=list(allrows)
    if not data:
        target.append(["本期无记录"]);return
    row_names=[key] if isinstance(key,str) else list(key)
    keys=[names.index(name) for name in row_names]
    fields=[names.index(m) for m in measures];pages=[names.index(m) for m in filters]
    dims={*keys,*pages};maps=[{} for _ in names]
    cachefields=[];pivotfields=[]
    for i,name in enumerate(names):
        if i in dims:
            m=maps[i]
            for row in data:
                val=row[i]
                if val not in m:m[val]=len(m)
            items=[pc.Missing() if v is None else pc.Text(v=str(v)) for v in m]
            shared=pc.SharedItems(_fields=items,containsBlank=True if None in m else None)
            pf=pt.PivotField(axis="axisRow" if i in keys else "axisPage",outline=False,compact=False,
                          items=[pt.FieldItem(x=j) for j in range(len(m))],
                          showAll=False,defaultSubtotal=False)
        else:
            shared=pc.SharedItems() if i not in fields else pc.SharedItems(containsNumber=True,containsString=False,containsSemiMixedTypes=False)
            pf=pt.PivotField(dataField=i in fields,showAll=False)
        cachefields.append(pc.CacheField(name=name,sharedItems=shared));pivotfields.append(pf)
    cache=pc.CacheDefinition(cacheSource=pc.CacheSource(type="worksheet",worksheetSource=pc.WorksheetSource(sheet=source.title,ref=source.dimensions)),
                             cacheFields=cachefields,recordCount=len(data),createdVersion=6,refreshedVersion=6)
    def record(i,v):
        if i in dims:return pr.Index(v=maps[i][v])
        if v is None:return pr.Missing()
        if isinstance(v,(float,int,Decimal)):return pr.Number(v=float(v))
        return pr.Text(v=str(v))
    cache.records=pr.RecordList(r=[pr.Record(_fields=[record(i,v) for i,v in enumerate(row)]) for row in data])
    cache._write_rels=partial(write_cache_relationships,cache)
    selected=selected or {}
    totals=defaultdict(lambda:[0]*len(fields))
    for row in data:
        if all(row[names.index(f)]==v for f,v in selected.items()):
            for j,i in enumerate(fields):totals[tuple(row[k] for k in keys)][j]+=row[i] or 0
    if sku_rank and row_names[-1] in ('SKU','原始SKU/规格'):
        totals=dict(sorted(totals.items(),key=lambda pair:(tuple(map(str,pair[0][:-1])),sku_rank(pair[0][-1]))))
    if compact:
        return fee_evidence.compact_pivot(target,source,top,left,compact,title,row_names,measures,keys,fields,maps,cache,pivotfields,totals,cache_id,sku_rank)
    cell(1,1,title).font=Font(size=16,bold=True,color="184D52")
    for j,p in enumerate(pages,3):
        cell(j,1,names[p]);cell(j,2,selected.get(names[p],"(全部)"))
    start=4+len(pages)
    for j,name in enumerate([*row_names,*measures],1):cell(start,j,name)
    for j in range(len(keys)+len(fields)):
        heading=cell(start,j+1,None);heading.fill=PatternFill("solid",fgColor="274463");heading.font=Font(color="FFFFFF",bold=True)
    for i,(label,vals) in enumerate(totals.items(),start+1):
        for j,v in enumerate((*label,*vals),1):cell(i,j,v)
    end=start+len(totals)+1
    cell(end,1,"总计")
    offset=len(keys)+1
    for j in range(len(fields)):cell(end,offset+j,sum(r[j] for r in totals.values()))
    for r in range(start+1,end+1):
        for j in range(len(fields)):
            cell(r,offset+j,None).number_format=BUILTIN_FORMATS[1 if chart else 4]
    target.column_dimensions[col(left)].width=39
    for j in range(2,len(keys)+len(fields)+1):target.column_dimensions[col(left+j-1)].width=24
    table=pt.TableDefinition(name="Analysis"+str(cache_id or wb.index(target)+1),cacheId=cache_id or wb.index(target)+1,dataCaption="值",createdVersion=6,updatedVersion=6,
        preserveFormatting=True,compact=False,outline=False,compactData=False,location=pt.Location(ref=f"{col(left)}{top+start-1}:{col(left+len(keys)+len(fields)-1)}{top+end-1}",firstHeaderRow=1,firstDataRow=1,firstDataCol=len(keys),
                             rowPageCount=len(pages),colPageCount=1 if pages else 0),
        pivotFields=pivotfields,rowFields=[pt.RowColField(x=k) for k in keys],
        rowItems=[pt.RowColItem(x=[pt.Index(v=maps[k][v]) for k,v in zip(keys,group)]) for group in totals]+[pt.RowColItem(t="grand",x=[pt.Index()])],
        colFields=[pt.RowColField(x=-2)] if len(fields)>1 else [],
        colItems=[pt.RowColItem(i=j,x=[pt.Index()]) for j in range(len(fields))],
        pageFields=[pt.PageField(fld=p,item=maps[p].get(selected.get(names[p])) if names[p] in selected else None,hier=-1) for p in pages],
        dataFields=[pt.DataField(name="合计 · "+names[i],fld=i,baseField=0,baseItem=0,numFmtId=4 if not chart else 1) for i in fields],
        pivotTableStyleInfo=pt.PivotTableStyle(name="PivotStyleMedium9",showRowHeaders=True,showColHeaders=True))
    table.cache=cache;target.add_pivot(table)
    if chart and totals:
        ch=BarChart();ch.title=title;ch.add_data(Reference(target,min_col=offset,max_col=len(keys)+len(fields),min_row=start,max_row=end-1),titles_from_data=True)
        ch.set_categories(Reference(target,min_col=1,min_row=start+1,max_row=end-1));target.add_chart(ch,col(max(7,left+len(keys)+len(fields)+1))+"3")


def fee_book(data,out,progress=None,*,board=None,parts=None,sources=(),catalog=None):
    wb=Workbook();front=wb.active;front.title="summary 汇总"
    cur=data["currencies"];groups=data["groups"]
    top=1
    blocks=[]
    if board is not None:
        views,source_files,rent_rows,tax_rows=fee_evidence.compute(board,parts,sources)
        audit=fee_evidence.reconcile(data,board,views)
        source_files.extend([["账单",fn] for fn in dict.fromkeys(r["file"] for r in board["rows"])])
        source_files.extend([["发票",r[5]] for r in data["pdfs"]])
        blocks=fee_evidence.layout(wb,front,board,views,source_files,rent_rows,tax_rows,sheet,pivot)
        front=wb.create_sheet("记账汇总")
    front.cell(top,1,data["month"]+"  谷仓费用合并").font=Font(size=19,bold=True,color="184D52")
    heading=top+2
    for j,k in enumerate(["费用类别","记账用途",None,*cur],1):front.cell(heading,j,k)
    header(front,heading)
    detail=data["detail"];size=max(2,len(detail)+1)
    cached={}
    def formula(r,j,criteria,cc,value):
        ref=col(j)+str(r)
        tests=",".join(f"'汇总'!${c}$2:${c}${size},{val}" for c,val in [*criteria,("L",cc)])
        front[ref]=f"=ROUND(SUMIFS('汇总'!$K$2:$K${size},{tests}),2)"
        cached[ref]=value;front[ref].number_format=NUM
    for r,(g,name,*amts) in enumerate(groups,heading+1):
        front.cell(r,1,g);front.cell(r,2,name)
        for i,a in enumerate(amts):formula(r,i+4,[("B","$A"+str(r))],col(i+4)+"$"+str(heading),a)
    end=heading+1+len(groups)
    front.cell(end,1,"费用合计")
    for i,c in enumerate(cur):
        cc=col(i+4);ref=cc+str(end);front[ref]=f"=SUM({cc}{heading+1}:{cc}{end-1})";cached[ref]=sum(r[2+i] for r in groups);front[ref].number_format=NUM
    b=end+3
    for j,k in enumerate(["费用类别","平台或商品编码","记账归属",*cur,"记账摘要","核对备注"],1):front.cell(b,j,k)
    header(front,b)
    for r,row in enumerate(data["breakdown"],b+1):
        for j,val in enumerate(row,1):front.cell(r,j,val)
        for i in range(len(cur)):
            formula(r,i+4,[("B",f"$A{r}"),("I",f"$B{r}"),("J",f"$C{r}")],col(i+4)+"$"+str(b),row[3+i])
    for i,w in enumerate([38,30,22,*([16]*len(cur)),44,62],1):front.column_dimensions[col(i)].width=w
    if board is None:front.freeze_panes="D4"
    hdr=fee_board.LEDGER_FIELDS
    ledger=sheet(wb,"汇总",hdr+cur,[r+[r[10] if r[11]==c else 0 for c in cur] for r in detail])
    sheet(wb,"summary",["账单号","上级类别","收费项目",*[c+" total charges" for c in cur],*[c+" VAT" for c in cur]],data["summary"])
    for name in (*fees.GROUPS,"Transaction"):
        if progress:
            progress("export","正在写入工作表 · "+name)
        lines=data["raw"].get(name,[]);keys=list(dict.fromkeys(k for row in lines for k in row)) or ["来源文件","源表行","账单号"]
        sheet(wb,name,keys,([r.get(k) for k in keys] for r in lines))
    sheet(wb,"账单基础数据",["来源文件","账单号","账期开始","账期结束","原工作表","文件路径"],data["catalog"])
    sheet(wb,"发票清单",["账单号","发票号码","币种","票面金额","金额依据","PDF 文件"],data["pdfs"])
    sheet(wb,"账期核对",["账单号","核对项目","币种","账单金额","核对金额","差额","状态"],data["checks"])
    if board is not None:
        sheet(wb,"归属复核",["账单源行","业务单号","初筛提示","复核结果","平台或商品","渠道或记账商品","关联SKU","币种","原行金额","最终依据"],audit)
    sheet(wb,"待确认",["来源","事项或单号","说明","币种","涉及金额"],data["issues"])
    pivot(wb,wb.create_sheet("费用透视"),"费用透视",ledger,"费用类别",cur,["平台或SKU","仓库"])
    if catalog is not None:
        # reconcile() has already replaced the initial channel with the final evidence.
        fee_board.write_accounts(wb, catalog, fee_board.from_prepared(data))
    # Keep the original consolidated bill tabs beside the cover, in billing order.
    for dest,name in enumerate(("汇总","summary",*fees.GROUPS),1):
        wb.move_sheet(name, offset=dest-wb.index(wb[name]))
    if progress:
        progress("export","正在保存 Excel 和透视表…")
    workbook_notes.fee(wb,data,front.title,end)
    wb.save(out)
    if cached:
        if progress:
            progress("export","正在写入公式结果并打包下载文件…")
        tmp=out.with_suffix(".tmp")
        with ZipFile(out) as src,ZipFile(tmp,"w",ZIP_DEFLATED) as dest:
            for entry in src.infolist():
                content=src.read(entry)
                if entry.filename==f"xl/worksheets/sheet{wb.index(front)+1}.xml":
                    s=content.decode()
                    for ref,value in cached.items():
                        s=re.sub(r'(<c r="'+ref+r'"[^>]*><f>[^<]*</f>)(?:<v\s*/>|<v></v>)',lambda m:m[1]+"<v>"+str(value)+"</v>",s)
                    content=s.encode()
                elif entry.filename.startswith("xl/pivotTables/pivotTable") and entry.filename.endswith(".xml"):
                    # Excel uses this extension to retain a single currency header on refresh.
                    if any(f'name="{name}"'.encode() in content.split(b">",1)[0] for name,_ in fee_evidence.SUMMARY_SECTIONS):
                        values_row=(b'<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}">'
                                    b'<x14:pivotTableDefinition xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" hideValuesRow="1"/>'
                                    b'</ext></extLst>')
                        content=content.replace(b"</pivotTableDefinition>",values_row+b"</pivotTableDefinition>")
                dest.writestr(entry,content)
        os.replace(tmp,out)
    return blocks


def stock_book(data,out):
    wb=Workbook();wb.remove(wb.active)
    overview,received,ship,ret=[wb.create_sheet(n) for n in ("库存总览","入库汇总","发货","退货")]
    def source(name,rows,fallback):
        cols=list(dict.fromkeys(k for r in rows for k in r)) if rows else fallback
        return sheet(wb,name,cols,([r.get(k) for k in cols] for r in rows))
    balances=source("余额底表",data["余额"],["物理仓","SKU","期末良品","期末不良","状态"])
    shipment_rows=[dict(r,数量依据="订单实发",库存动态来源="") for r in data["业务"] if r["操作"]==reconcile.OUT and r["数量"]]
    shipment_rows.extend(data.get("发货流水补列",[]))
    sent=source("发货底表",shipment_rows,["月份","物理仓","平台","分类","SKU","数量","数量依据"])
    returns=source("退货底表",data["退货历史"],["月份","物理仓","平台","分类","SKU","数量"])
    receipts=source("入库底表",[r for r in data["业务"] if r["操作"]==reconcile.IN and r["数量"]],["SKU","上架时间","海柜号","物理仓","数量"])
    for name,rows in [("单据对照",data["单据"]),("其他库存变动",[r for r in data["流水"] if r["操作"] not in (reconcile.IN,reconcile.OUT,reconcile.RET)]),("导入提示",data["提示"])]:
        source(name,rows,["说明"])
    amounts=["良品净变动","不良净变动"] if data.get("快照提示",{}).get("期末") else ["期末良品","期末不良","期初良品","期初不良","良品净变动","不良净变动"]
    pivot(wb,overview,"库存总览 / "+data["month"],balances,"物理仓",amounts,["SKU","状态"],chart=True)
    overview["A2"]="期初 = 期末实存 − 当月净变动。期末取所选完整物理仓快照；原表未列的仓与 SKU 组合按零计。"
    pivot(wb,received,"入库汇总",receipts,["SKU","上架时间","海柜号","物理仓"],["数量"],chart=True)
    pivot(wb,ship,"各平台发货",sent,["SKU","平台"],["数量"],["物理仓","分类","数量依据"],chart=True)
    ship["A2"]=data["订单范围说明"]
    if any(r["月份"]==data["month"] for r in data["退货历史"]):
        pivot(wb,ret,"各渠道退货",returns,["SKU","分类"],["数量"],["月份","物理仓"],{"月份":data["month"]},chart=True)
    else:
        ret["A1"]=data["month"]+" 本月无退货单上架记录"
    for ws in wb:
        if ws.title not in ("库存总览","入库汇总","发货","退货","单据对照","余额底表","导入提示"):ws.sheet_state="hidden"
    workbook_notes.stock(wb,data)
    wb.save(out)


def unpack_fee_archives(folder, progress):
    archives = sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() == ".zip")
    if not archives:
        return
    seen = {hashlib.sha256(p.read_bytes()).digest() for p in folder.rglob("*")
            if p.is_file() and p.suffix.lower() in (".xlsx", ".pdf")}
    remaining = 256 * 1024 * 1024
    for path in archives:
        if progress:
            progress("scan","正在解压 · "+path.name)
        dest = path.with_name(path.name + "（解压）")
        while dest.exists():
            dest = dest.with_name(dest.name + "_")
        try:
            with ZipFile(path) as archive:
                for entry in archive.infolist():
                    rel = Path(entry.filename.replace("\\","/"))
                    if entry.is_dir() or rel.suffix.lower() not in (".pdf",".xlsx") or rel.name.startswith(("~$","._")):
                        continue
                    if rel.is_absolute() or ".." in rel.parts or ":" in str(rel):
                        raise ValueError(f"{path.name} 内的文件路径无效。")
                    remaining -= entry.file_size
                    if remaining < 0:
                        raise ValueError("压缩包解压后超过 256 MB，请只选择本月的账单与发票。")
                    content = archive.read(entry)
                    digest = hashlib.sha256(content).digest()
                    if digest in seen:
                        continue
                    seen.add(digest)
                    target = dest / rel
                    if target.exists():
                        raise ValueError(f"{path.name} 内有同名但内容不同的文件：{rel}。请分开导入。")
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(content)
        except BadZipFile as exc:
            raise ValueError(f"{path.name} 无法解压，请重新下载。") from exc


_prepared=None


def handle(cmd,progress=None):
    global _prepared
    mode=cmd["mode"]
    catalog = None
    if mode in ('fee', 'finish-fee', 'pivot-board'):
        from fee_accounts import FeeAccounts
        catalog = FeeAccounts(Path('/mapping') / cmd['feeMapping'] if cmd.get('feeMapping') else None)
    if mode=="pivot-board":
        name=cmd["board"]["month"]+" 谷仓费用与SKU透视.xlsx"
        out=Path("/tmp")/name
        fee_board.export(cmd["board"],cmd["parts"],out,sheet,pivot,catalog)
        return {"files":[[str(out),name]]}
    if mode=="read-report":
        return fee_evidence.read_report(Path("/tmp/fee-board.xlsx"))
    if mode=="read-orders":
        return {"orders":fee_board.order_rows(Path("/tmp/fee-board.xlsx"),cmd["filename"])}
    if mode=="read-board":
        return {"board":fee_board.read(Path("/tmp/fee-board.xlsx"))}
    if mode=="scan":
        folder=ROOT/"input"
        unpack_fee_archives(folder,progress)
        def scan_file(name):
            if progress:
                progress("scan","正在读取 · "+name)
        bills=[]
        for bill in fees.load_bills(folder,read_details=False,on_file=scan_file):
            _,_,net,tax=bill["summary"][-1]
            gross={cur:str(net[cur]+tax.get(cur,0)) for cur in net}
            bills.append({"id":bill["id"],"directory":str(bill["path"].parent),"gross":gross})
        records=fees.invoices(folder,scan_file,ROOT/"scans")
        # 谷仓扫描票文件名是申请单号，拆票共用同一申请单。
        owners=defaultdict(set)
        for listing in folder.rglob("*.xlsx"):
            if not listing.name.startswith("对账单发票"):
                continue
            wb=load_workbook(listing,read_only=True,data_only=True)
            try:
                for ws in wb:
                    ws.reset_dimensions()
                    rows=iter(ws.values)
                    headers=next(rows,())
                    if not {"发票申请单号","账单号"}.issubset(headers):
                        continue
                    app_col,bill_col=headers.index("发票申请单号"),headers.index("账单号")
                    for row in rows:
                        if len(row)>max(app_col,bill_col) and row[app_col] and row[bill_col]:
                            owners[str(row[app_col]).strip()].add(str(row[bill_col]).strip())
            finally:
                wb.close()
        for rec in records:
            application=re.sub(r"_\d+$","",Path(rec["file"]).stem)
            candidates=owners.get(application,set())
            if not rec["verifiedBill"] and len(candidates)==1:
                rec["verifiedBill"]=next(iter(candidates))
        return {"invoices":records,"bills":bills}
    if mode in ("fee","prepare-fee"):
        def merge_file(name):
            if progress:
                progress("merge","正在核对 · "+name)
        data=fees.prepare(ROOT/"input",HISTORY,cmd.get("review",[]),on_file=merge_file)
        if mode=="prepare-fee":
            board=fee_board.from_prepared(data)
            _prepared=(data,board)
            return {"board":board}
    if mode in ("fee","finish-fee"):
        if mode=="finish-fee":
            if _prepared is None:raise ValueError("请重新读取费用账单。")
            data,board=_prepared
        if progress:
            progress("export","正在生成汇总和费用明细…")
        name=data["month"]+" 谷仓费用合并.xlsx"
        if mode=="finish-fee":
            blocks=fee_book(data,ROOT/name,progress,board=board,parts=cmd["parts"],sources=sorted(Path("/evidence").glob("*/*.xlsx")),catalog=catalog)
            _prepared=None
        else:fee_book(data,ROOT/name,progress,catalog=catalog)
        return {**({"board":fee_board.from_prepared(data)} if mode=="fee" else {"blocks":blocks}),"files":[[str(ROOT/name),name]],"totals":" · ".join(c+" "+format(sum(r[j+2] for r in data["groups"]),",.2f") for j,c in enumerate(data["currencies"])),"issues":len(data["issues"])}
    cfg={k:str(ROOT/"input"/k/file) for k,file in cmd["inputs"].items()}
    cfg.update(month=cmd["month"],output=str(HISTORY))
    if progress:progress("match","正在核对库存动态与入库、发货、退货单据…")
    registers = reconcile.from_files(cfg)
    register_rows = {key: {token: sorted(lines) for token, lines in by_key.items()} for key, by_key in registers.index.items()}
    dest=reconcile.run(cfg, registers);data=json.loads((dest/"data.json").read_text())
    if progress:progress("export","正在生成月结透视 Excel…")
    stock_book(data,dest/"月结透视.xlsx")
    history={}
    for p in [dest.parent/"本月快照.json",dest.parent/"退货归档.json",dest/"data.json"]:
        if p.is_file():history[p.relative_to(HISTORY).as_posix()]=p.read_text()
    return {"files":[[str(dest/n),n] for n in ["月结对照.html","月结透视.xlsx","data.json"]],"history":history,"month":data["month"],"register_rows":register_rows}
