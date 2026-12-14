"""Normalize North American statement dialects before applying shared accounting rules."""
import re

MARKETS = {
    'amazon': ('US', 'USD', 'amazon.com'),
    'amazon-ca': ('CA', 'CAD', 'amazon.ca'),
    'amazon-mx': ('MX', 'MXN', 'amazon.com.mx'),
}
# Shared product aliases verified against the US and MX reference workbooks.
# Keep the dedicated liquidation and bundle rules in amazon_mapping.
SHARED_SKUS = {
    'VWS-H-X1-FBM':'X1','VWS-H-X1':'X1','Record-S-R1':'R1',
    'Gallery-S-T2':'T2','Gallery-S-T2-FBA':'T2','Cabinet-S-S1':'S1',
    'SonicGlass-S-A1':'A2','SonicGlass-S-A1-FBM2':'A2','SonicGlass-S-A1-FBA':'A2',
    'B0FXGBN8Z6':'T2','B0H4PNGSPR':'C1',
}
MONTHS = 'ene feb mar abr may jun jul ago sep oct nov dic'.split()
HEADERS = {
    'gift wrap credits tax': 'giftwrap credits tax',
    'fecha/hora': 'date/time', 'id. de liquidación': 'settlement id', 'tipo': 'type',
    'id. de pedido': 'order id', 'id. del pedido': 'order id', 'descripción': 'description', 'cantidad': 'quantity',
    'tipo de cuenta': 'account type', 'cumplimiento': 'fulfillment',
    'ciudad del pedido': 'order city', 'estado del pedido': 'order state',
    'código postal del pedido': 'order postal', 'modelo de recaudación de impuestos': 'tax collection model',
    'ventas de productos': 'product sales', 'impuesto de ventas de productos': 'product sales tax',
    'créditos de envío': 'shipping credits', 'impuesto de abono de envío': 'shipping credits tax',
    'créditos por envoltorio de regalo': 'gift wrap credits',
    'impuesto de créditos de envoltura': 'giftwrap credits tax',
    'tarifa reglamentaria': 'Regulatory Fee', 'impuesto sobre tarifa reglamentaria': 'Tax On Regulatory Fee',
    'descuentos promocionales': 'promotional rebates', 'impuesto de reembolsos promocionales': 'promotional rebates tax',
    'impuesto de retenciones en la plataforma': 'marketplace withheld tax',
    'tarifas de venta': 'selling fees', 'tarifas fba': 'fba fees',
    'tarifas de otra transacción': 'other transaction fees', 'otro': 'other',
    'estado de la transacción': 'Transaction Status', 'fecha de liberación de la transacción': 'Transaction Release Date',
}
TYPES = {'pedido':'Order','reembolso':'Refund','tarifa de servicio':'Service Fee',
         'transferencia':'Transfer','deuda':'Debt','ajuste':'Adjustment','tarifas de amazon':'Amazon Fees',
         'amazon fees':'Amazon Fees','servicios de envío':'Shipping Services'}
DESCRIPTIONS = {'suscripción':'Subscription','coupon participation fee':'Coupon Participation Fee',
                'coupon performance based fee':'Coupon Performance Based Fee',
                'tarifa de participación en cupones':'Coupon Participation Fee','costo de la publicidad':'Cost of Advertising'}


def normalize(d):
    d.setdefault('account type','')
    d['type'] = TYPES.get(d['type'].casefold(),d['type'])
    if d['type'] in ('Amazon Fees','Service Fee'):
        d['description'] = DESCRIPTIONS.get(d['description'].casefold(),d['description'])
    if 'Transaction Status' in d:
        state=d['Transaction Status']
        d['Transaction Status']={'lanzado':'Released','diferido':'Deferred','liberado':'Released'}.get(state.casefold(),state)
    if d['fulfillment'].casefold()=='vendedor':
        d['fulfillment']='Seller'


def columns(header, fields):
    names={v.casefold():v for v in fields}
    return [HEADERS.get(v.strip().casefold(),names.get(v.strip().casefold(),v)) for v in header]


def currency(text):
    match=re.search(r'(?:all amounts in|todos los importes en)\s+([a-z]{3})\b',text,re.I)
    return match[1].upper() if match else None
