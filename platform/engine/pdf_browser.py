"""Read labeled values from Amazon's US text PDFs; report unsupported scans for review."""
import calendar
import re
from datetime import date
from decimal import Decimal
from pypdf import PdfReader
from pypdf.errors import PdfReadError
from pdf_fields import LAYOUT, totals

AMOUNT=re.compile(r'-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{2})?')
def read_summary(path,period,tmp):
    try:page=PdfReader(str(path)).pages[0]
    except (PdfReadError,IndexError) as err:raise ValueError('无法打开 PDF') from err
    boxes=[]
    objects=page.get('/Resources',{}).get('/XObject',{})
    if hasattr(objects,'get_object'):objects=objects.get_object()
    width,height=float(page.mediabox.width),float(page.mediabox.height)
    def visit(op,args,cm,tm):
        if op!=b'Do' or args[0] not in objects:return
        obj=objects[args[0]]
        if obj.get('/Subtype')!='/Form':return
        value=page.extract_xform_text(obj).strip()
        if value:boxes.append((cm[4]/width*1188,(1-cm[5]/height)*918,value))
    native=page.extract_text(visitor_operand_before=visit)
    period_line=re.search(r'Account activity from[^\r\n]+',native,re.I)
    if not period_line:raise ValueError('未读取到账期；请在原 PDF 复核')
    dates=re.findall(r'([a-z]{3})\s+(\d{1,2}),?\s+(20\d{2})',period_line[0],re.I)
    months={m.lower():i for i,m in enumerate(calendar.month_abbr) if m}
    bounds=[date(int(y),months[m.lower()],int(d)) for m,d,y in dates if m.lower() in months]
    if len(bounds)!=2:raise ValueError('无法确认 PDF 账期')
    if bounds!=[period,period.replace(day=calendar.monthrange(period.year,period.month)[1])]:
        raise ArithmeticError('PDF 与交易 CSV 的账期不一致')
    if not re.search(r'All amounts in USD\b',native,re.I):raise ValueError('无法确认 PDF 币种为 USD')
    values=[]
    for label in ('Income','Expenses','Tax','Transfers'):
        labels=[y for x,y,s in boxes if x<160 and 145<y<245 and s==label]
        nums=[s for x,y,s in boxes if x>920 and len(labels)==1 and abs(y-labels[0])<4 and AMOUNT.fullmatch(s)]
        if len(nums)!=1:raise ValueError('PDF 汇总金额待核：'+label)
        values.append(Decimal(nums[0].replace(',','')))
    return values,boxes

def reconcile(boxes,rows,summary):
    calc=totals(rows);result=[]
    for (group,(left,top,right,bottom),(a,b),labels),ctrl in zip(LAYOUT,summary):
        values=[]
        for label in labels:
            ys=[y for x,y,s in boxes if left-12<=x<a-20 and top-6<=y<=bottom+6 and s.casefold()==label.casefold()]
            sides=[]
            for lo,hi in [(a-26,b-26),(b-26,right)]:
                hits=[Decimal(s.replace(',','')) for x,y,s in boxes if lo<=x<hi and len(ys)==1 and abs(y-ys[0])<=4 and AMOUNT.fullmatch(s)]
                sides.append(hits[0] if len(hits)==1 else None)
            amt=sum(v for v in sides if v is not None) if any(v is not None for v in sides) else None
            values.append(amt)
            expect=None if label in ('Selling fee refunds','Refund administration fees') else calc[label]
            diff=expect-amt if expect is not None and amt is not None else None
            result.append([group,label,*sides,amt,expect,diff,'一致' if diff==0 else '待核对'])
        total=sum(values) if None not in values else None
        result.append([group,'明细对一级总额',None,None,ctrl,total,None if total is None else total-ctrl,'一致' if total==ctrl else '待核对'])
    return result

