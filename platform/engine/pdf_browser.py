"""Read labeled values from North American Amazon text PDFs; report unsupported scans for review."""
import calendar
import re
from datetime import date
from decimal import Decimal
from pypdf import PdfReader
from pypdf.errors import PdfReadError
from pdf_fields import LAYOUT, totals
from amazon_market import currency as statement_currency, MONTHS

AMOUNT=re.compile(r'-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{2})?')

# Keep a shared set of accounting keys for the workbook, with local labels for PDF lookup.
MX_LABELS = [
    ['Venta de producto realizada por el vendedor','Reembolsos de venta de producto realizada por el vendedor',
     'Ventas de producto FBA','Reembolsos de venta de producto FBA','Crédito de inventario del FBA',None,None,
     'Créditos de envío','Reembolsos de crédito de envío','Créditos por envoltorio de regalo',
     'Reembolsos de crédito de envoltorio de regalo','Descuentos promocionales','Reembolsos de descuento promocional',
     'Reclamos de A-to-z Guarantee','Reintegros','Reembolso por envío de Amazon','SAFE-T reimbursement'],
    ['Tarifas de venta realizadas por el vendedor','Tarifas de venta FBA','Reembolsos de tarifa de venta',
     'Tarifas de transacción FBA','Reembolsos de tarifas de transacción FBA','Tarifas de otra transacción',
     'Reembolsos de tarifas de otras transacciones','Tarifas de inventario y de servicios de Logística de Amazon',
     'Compras de etiqueta de envío','Reembolsos de etiqueta de envío','Ajustes en la etiqueta de envío del transportista',
     'Tarifas de servicio','Tarifas de administración de reembolso','Ajustes','Costo de la publicidad',
     'Reembolso para el promotor',None,None,None],
    ['Impuestos de producto, envío y envoltura para regalo retenidos',
     'Impuestos de producto, envío y envoltura para regalo reembolsados',
     'Impuesto al valor agregado (IVA) obligatorio de Amazon retenido'],
    ['Transferencias a cuenta bancaria','Transferencias con error a cuenta bancaria',None,
     'Cargos a tarjeta de crédito y otros tipos de recuperación de deuda'],
]
CA_LABELS = {
    'Product sales (non-FBA)': 'Seller fulfilled product sales',
    'Product sale refunds (non-FBA)': 'Seller fulfilled product sale refunds',
    'SAFE-T reimbursement': None, 'Receivables Deductions': None,
    'Amazon Shipping Charge Adjustments': None, 'Disburse to Amazon Gift Card balance': None,
    LAYOUT[2][3][0]: 'Product, shipping and gift wrap taxes collected',
    LAYOUT[2][3][1]: 'Product, shipping and gift wrap taxes refunded',
    LAYOUT[2][3][2]: 'Amazon obligated tax withheld',
}
MX_TAX = ['Impuesto sobre la Renta retenido','Ajuste del IVA del producto']


def read_summary(path,period,tmp,currency='USD'):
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
    declared=statement_currency(native)
    if declared and declared!=currency:
        raise ArithmeticError(f'PDF 币种为 {declared}，当前站点需要 {currency}')
    spanish='Actividad de la cuenta desde' in native
    period_line=re.search(r'(?:Account activity from|Actividad de la cuenta desde)[^\r\n]+',native,re.I)
    if not period_line:raise ValueError('未读取到账期；请在原 PDF 复核')
    dates=re.findall(r'([a-z]{3})\s+(\d{1,2}),?\s+(20\d{2})',period_line[0],re.I)
    months={m.lower():i for i,m in enumerate(calendar.month_abbr) if m}
    if spanish:months.update({m:i for i,m in enumerate(MONTHS,1)})
    bounds=[date(int(y),months[m.lower()],int(d)) for m,d,y in dates if m.lower() in months]
    if len(bounds)!=2:raise ValueError('无法确认 PDF 账期')
    if bounds!=[period,period.replace(day=calendar.monthrange(period.year,period.month)[1])]:
        raise ArithmeticError('PDF 与交易 CSV 的账期不一致')
    if not declared:raise ValueError('无法确认 PDF 币种')
    values=[]
    for label in (('Ingresos','Gastos','Impuesto','Transferencias') if spanish else ('Income','Expenses','Tax','Transfers')):
        labels=[y for x,y,s in boxes if x<160 and 145<y<245 and s==label]
        nums=[s for x,y,s in boxes if x>920 and len(labels)==1 and abs(y-labels[0])<4 and AMOUNT.fullmatch(s)]
        if len(nums)!=1:raise ValueError('PDF 汇总金额待核：'+label)
        values.append(Decimal(nums[0].replace(',','')))
    return values,boxes

def reconcile(boxes,rows,summary,currency='USD'):
    calc=totals(rows);result=[]
    spanish=any(s=='Ingresos' for _,_,s in boxes)
    for index,((group,(left,top,right,bottom),(a,b),labels),ctrl) in enumerate(zip(LAYOUT,summary)):
        names=dict(zip(labels,MX_LABELS[index])) if spanish else CA_LABELS if currency=='CAD' else {}
        if spanish and group=='Tax':
            labels=labels+MX_TAX
            bottom=790
        if currency=='CAD' and group=='Transfers':top=665
        values=[]
        for label in labels:
            printed=names.get(label,label)
            if printed is None:continue
            ys=[y for x,y,s in boxes if left-12<=x<a-20 and top-6<=y<=bottom+6 and s.casefold()==printed.casefold()]
            sides=[]
            for lo,hi in [(a-26,b-26),(b-26,right)]:
                hits=[Decimal(s.replace(',','')) for x,y,s in boxes if lo<=x<hi and len(ys)==1 and abs(y-ys[0])<=5 and AMOUNT.fullmatch(s)]
                sides.append(hits[0] if len(hits)==1 else None)
            amt=sum(v for v in sides if v is not None) if any(v is not None for v in sides) else None
            values.append(amt)
            expect=None if label in ('Selling fee refunds','Refund administration fees') else calc[label]
            if expect is None and amt==0 and not calc['佣金返还及退款管理费净额']:expect=0
            diff=expect-amt if expect is not None and amt is not None else None
            result.append([group,label,*sides,amt,expect,diff,'一致' if diff==0 else '待核对'])
        total=sum(values) if None not in values else None
        result.append([group,'明细对一级总额',None,None,ctrl,total,None if total is None else total-ctrl,'一致' if total==ctrl else '待核对'])
    return result

