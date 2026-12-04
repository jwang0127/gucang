"""Read the English US statement's debit and credit columns independently."""
from collections import defaultdict
from decimal import Decimal
from difflib import SequenceMatcher
import re



LAYOUT = [
    ('Income',(29,330,590,590),[387,489],[
        'Product sales (non-FBA)','Product sale refunds (non-FBA)','FBA product sales','FBA product sale refunds',
        'FBA inventory credit','FBA liquidation proceeds','FBA Liquidations proceeds adjustments',
        'Shipping credits','Shipping credit refunds','Gift wrap credits','Gift wrap credit refunds',
        'Promotional rebates','Promotional rebate refunds','A-to-z Guarantee claims','Chargebacks',
        'Amazon Shipping Reimbursement Adjustments','SAFE-T reimbursement']),
    ('Expenses',(604,326,1164,621),[967,1067],[
        'Seller fulfilled selling fees','FBA selling fees','Selling fee refunds','FBA transaction fees','FBA transaction fee refunds',
        'Other transaction fees','Other transaction fee refunds','FBA inventory and inbound services fees','Shipping label purchases',
        'Shipping label refunds','Carrier shipping label adjustments','Service fees','Refund administration fees',
        'Adjustments','Cost of Advertising','Refund for Advertiser','Liquidations fees','Receivables Deductions',
        'Amazon Shipping Charge Adjustments']),
    ('Tax',(608,702,1164,754),[959,1066],[
        'Product, shipping, gift wrap taxes and regulatory fee collected','Product, shipping, gift wrap taxes and regulatory fee refunded',
        'Amazon Obligated Tax and Regulatory Fee Withheld']),
    ('Transfers',(30,718,590,782),[384,487],[
        'Transfers to bank account','Failed transfers to bank account','Disburse to Amazon Gift Card balance','Charges to credit card and other debt recovery'])
]


def totals(rows):
    values=defaultdict(Decimal)
    for d in rows:
        t=d['type']
        if t in ('Order','Refund'):
            fba=d['fulfillment']=='Amazon'
            product=('FBA product sales' if fba else 'Product sales (non-FBA)') if t=='Order' else (
                'FBA product sale refunds' if fba else 'Product sale refunds (non-FBA)')
            values[product]+=d['product sales'] or 0
            for key,sale,refund in [('shipping credits','Shipping credits','Shipping credit refunds'),
                    ('gift wrap credits','Gift wrap credits','Gift wrap credit refunds'),
                    ('promotional rebates','Promotional rebates','Promotional rebate refunds')]:
                values[sale if t=='Order' else refund]+=d[key] or 0
            if t=='Order':
                values['FBA selling fees' if fba else 'Seller fulfilled selling fees']+=d['selling fees'] or 0
            else:
                values['佣金返还及退款管理费净额']+=d['selling fees'] or 0
            for k,negative,positive in [('fba fees','FBA transaction fees','FBA transaction fee refunds'),
                       ('other transaction fees','Other transaction fees','Other transaction fee refunds')]:
                amount=d[k] or 0
                values[negative if amount<=0 else positive]+=amount
        elif t=='Liquidations':
            values['FBA liquidation proceeds']+=d['product sales'] or 0
            values['Liquidations fees']+=(d['total'] or 0)-(d['product sales'] or 0)
        elif t=='Adjustment' and (d['description'] or '').startswith('FBA Inventory Reimbursement'):
            label='Adjustments' if d['description']=='FBA Inventory Reimbursement - General Adjustment' else 'FBA inventory credit'
            values[label]+=d['total']
        elif t in ('Amazon Fees','Amazon Fees - Correction','Amazon Fees - Reversal','Service Fee'):
            label=d['description']
            values[label if label in ('Cost of Advertising','Refund for Advertiser') else 'Service fees']+=d['total']
        elif t in ('FBA Inventory Fee','FBA Transaction fees'):
            label='FBA transaction fees' if (d['description'] or '').startswith('FBA Customer Returns Fee') else 'FBA inventory and inbound services fees'
            values[label]+=d['total']
        elif t=='Shipping Services':
            if d['description']=='Adjustment': values['Carrier shipping label adjustments']+=d['total']
            elif d['description']=='ReturnPostageBilling':
                values['Shipping label purchases' if d['total']<=0 else 'Shipping label refunds']+=d['total']
        elif t=='Transfer': values['Transfers to bank account']+=d['total']
        elif t=='Debt': values['Charges to credit card and other debt recovery']+=d['total']
        taxes=sum(d[k] or 0 for k in ['product sales tax','shipping credits tax','giftwrap credits tax','promotional rebates tax','Regulatory Fee','Tax On Regulatory Fee'])
        values[LAYOUT[2][3][0 if taxes>=0 else 1]]+=taxes
        values[LAYOUT[2][3][2]]+=d['marketplace withheld tax'] or 0
    return values


def clean(s):
    return re.sub('[^a-z0-9]','',s.lower()).replace('0','o')


def number(s):
    s=re.sub(r'^[·•−–—]', '-',s)
    s=re.sub(r'^\.(?=[\d,]+\.\d{2}$)','-',s)
    if not re.fullmatch(r'-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{2})?',s):
        raise ValueError('OCR金额待核')
    return Decimal(s.replace(',',''))


