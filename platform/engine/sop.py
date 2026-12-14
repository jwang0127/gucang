"""US settlement rules and cent-exact audit views for SOP V1.0."""
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import re
from functools import lru_cache
from sku_order import mic_variant

ZERO = Decimal(0)
CENT = Decimal('0.01')


def compact(value):
    return ''.join(str(value or '').split())


def shipment(identifier):
    value = compact(identifier)
    plain = value.replace('#', '')
    amazon = re.fullmatch(r'(\d{3}-\d{7}-\d{7})((?:-(?:\d+|RE))*)', plain, re.I)
    if amazon and amazon[2]:
        tags = amazon[2].upper().split('-')[1:]
        return amazon[1], '补发' if 'RE' in tags else '多件分开发货'
    if plain.upper().endswith('-RE'):
        return plain[:-3], '补发'
    return value, '普通'


def return_base(identifier):
    return shipment(identifier)[0].replace('#', '')


class SkuCatalog:
    def __init__(self, config, warehouse_codes):
        self.models = {compact(k): v for k, v in config['sku'].items()}
        self.explicit = {compact(k): tuple(v) for k, v in config['component_sets'].items()}
        self.packs = config['packs']
        self.pack_codes = {code: code for code in self.packs}
        self.bundle_parts = defaultdict(set)
        for bundle in config['bundles']:
            parts = tuple(compact(p['sku']) for p in bundle['components'] for _ in range(p['units']))
            self.bundle_parts[compact(bundle['sku'])].add(parts)
        self.codes = set(self.models.values()) | {p for parts in self.explicit.values() for p in parts}
        for sku, codes in warehouse_codes.items():
            if len(codes) == 1:
                code = next(iter(codes))
                self.models.setdefault(sku, code)
                if code in self.packs:
                    self.pack_codes.setdefault(sku, code)
            self.codes.update(code for code in codes if '+' not in code and '&' not in code)
        for code in self.codes:
            self.models.setdefault(code, code)
        for sku, code in self.pack_codes.items():
            self.models[sku] = mic_variant(code) or self.packs[code]['model']

    @lru_cache(maxsize=2048)
    def parts(self, sku):
        plans = self.bundle_parts.get(sku)
        if plans:
            return next(iter(plans)) if len(plans) == 1 else ()
        if sku in self.explicit:
            return self.explicit[sku]
        if not sku or sku in self.models:
            return ()
        # Accept only a single complete reading using known component codes.
        ways = {len(sku): [()]}
        for i in range(len(sku)-1, -1, -1):
            found = []
            for code in self.codes:
                if sku.startswith(code, i):
                    found.extend((code, *tail) for tail in ways.get(i+len(code), ()))
                    if len(found) > 1:
                        break
            ways[i] = found[:2]
        return ways[0][0] if len(ways[0]) == 1 and len(ways[0][0]) > 1 else ()

    def unit_counts(self, sku):
        parts = self.parts(sku)
        if not parts and sku in self.pack_codes:
            parts = (sku,)
        counts = defaultdict(int)
        for part in parts:
            code = self.pack_codes.get(part, part)
            counts[code] += self.packs[code]['units'] if code in self.packs else 1
        return counts


class ReturnOrderIndex:
    """Keep the original sale identities so a cleaned reference can never break a tie."""
    def __init__(self):
        self.exact = defaultdict(set)
        self.cleaned = defaultdict(set)

    def add(self, identifier, lookup_sku, sale):
        if not identifier or not lookup_sku or not all(sale):
            return
        identifier = compact(identifier)
        base = return_base(identifier)
        for sku in (lookup_sku, ''):
            self.exact[identifier, sku].add(sale)
            if base:
                self.cleaned[base, sku].add(sale)

    def find(self, identifier, sku):
        identifier = compact(identifier)
        result = self.exact.get((identifier, sku or ''))
        if result:
            return result, '原号匹配'
        result = self.cleaned.get((return_base(identifier), sku or ''))
        return (result, '去标记匹配') if result else (set(), '未匹配')


def refund(row, orders, sales, count, currency='USD'):
    amount = row['product sales'] or ZERO
    if amount == 0:
        return 0, '无商品退款金额，数量记 0'
    qty = abs(row['quantity'] or ZERO)
    if len(orders)==1:
        order = orders[0]
        price,units = order['item-price'],order['quantity']
        evidence = f'销售明细第 {order["_来源行"]} 行，原单商品金额 {price} {currency}，数量 {units}'
    elif not orders and len(sales)==1:
        price,units = sales[0]['product sales'],sales[0]['quantity']
        evidence = f'结算中同订单号和 SKU 的唯一销售行，商品金额 {price} {currency}，数量 {units}'
    else:
        return None,'REFUND_QTY_REVIEW：缺少唯一原订单行，请核对退货数量'
    if count==1 and price and units and amount<0:
        if qty==units and -amount==price:
            return -qty, evidence+'；全额商品退款'
        if units==qty==1 and -amount<price:
            return 0,evidence+f'；单件仅退商品金额 {-amount} {currency}，按部分金额退款记 0'
    return None,evidence+'；涉及多次退款、多件部分退货或金额不符，请确认实际退货件数'


def allocate(records, fields, money, month, configs, catalog, note):
    idx={k:fields.index(k) for k in ['sku','order id','quantity',*money]}
    result, held, checks=[],[],[]
    for r in records:
        raw=r['raw']
        sku=r['assigned'] or ''
        parts=catalog.parts(sku)
        if not parts and sku in catalog.pack_codes:
            code, units = next(iter(catalog.unit_counts(sku).items()))
            qty = None if r['qty'] is None else r['qty'] * units
            result.append(dict(r, qty=qty, assigned=code, units=units, basis='麦克风按实物个数折算'))
            continue
        if not parts and not any(c['sku']==sku for c in configs) and (sku in catalog.models or '&' not in sku):
            result.append(r)
            continue
        plans=[c for c in configs if c['sku']==sku and c['period']==month.strftime('%Y-%m')
               and c['currency']=='USD' and (r.get('matchedOrder') or raw[idx['order id']]) in c['orders']]
        if len(plans)!=1:
            if parts:
                has_amount = any(raw[idx[k]] for k in money)
                if has_amount:
                    held.append(dict(r, qty=0, model='组合金额待分摊', basis='组件价格待补'))
                    note('待核对',r['line'],sku,'已按组件拆件。原行金额列在「组合金额待分摊」，待补组件价格。')
                for part, units in catalog.unit_counts(sku).items():
                    line=raw.copy()
                    for field in money:
                        line[idx[field]]=None
                    line[idx['total']]=ZERO
                    line[idx['sku']]=part
                    model=('Vine计划-' if r['vine'] else '')+catalog.models[part]
                    result.append(dict(r,raw=line,qty=None if r['qty'] is None else r['qty']*units,
                                       assigned=part,model=model,basis='组合拆件',bundle=sku,units=units))
                continue
            note('待核对',r['line'],sku,'BUNDLE_PRICE_MISSING：缺少适用的组成或同币种有效价格，保留原套，成本件数待核')
            result.append(dict(r,qty=None,model=('Vine计划-' if r['vine'] else '')+'未匹配'))
            continue
        plan=plans[0]
        parts=plan['components']
        bases=[Decimal(p['price'])*p['units'] for p in parts]
        if len(parts)<2 or any(b<=0 for b in bases):
            raise ValueError('组合配置的单价及组成数量必须为正')
        allocated=[]
        remaining={k:raw[idx[k]] for k in money}
        for j,(part,base) in enumerate(zip(parts,bases)):
            line=raw.copy()
            for k in money[:-1]:
                v=raw[idx[k]]
                if v is not None:
                    amount=remaining[k] if j==len(parts)-1 else (v*base/sum(bases)).quantize(CENT,rounding=ROUND_HALF_UP)
                    line[idx[k]]=amount
                    remaining[k]-=amount
            line[idx['total']]=sum((line[idx[k]] or ZERO for k in money[:-1]),ZERO)
            line[idx['sku']]=part['sku']
            code=catalog.pack_codes.get(part['sku'])
            units=part['units'] * (catalog.packs[code]['units'] if code else 1)
            qty=None if r['qty'] is None else r['qty']*units
            model=catalog.models[part['sku']] if code else part['model']
            allocated.append(dict(r,raw=line,assigned=part['sku'],model=('Vine计划-' if r['vine'] else '')+model,
                                  qty=qty,basis='组合拆分',bundle=sku,ratio=base/sum(bases),price=part['price'],units=units))
        for k in money:
            source=raw[idx[k]]
            total=sum((a['raw'][idx[k]] or ZERO for a in allocated),ZERO)
            diff=total-(source or ZERO)
            if diff:
                raise ValueError(f'ALLOCATION_DIFF：源行 {r["line"]}，字段 {k}，差额 {diff}')
            checks.append([r['line'],sku,k,source,total,diff,plan['source']])
        result.extend(allocated)
    return result,held,checks


def reports(lines,fields,money,note):
    components=[]
    fees=defaultdict(Decimal)
    statuses=defaultdict(Decimal)
    bridges=defaultdict(lambda:defaultdict(Decimal))
    freight=defaultdict(Decimal)
    unknown=set()
    raw_total=ZERO
    def movement(k,cat,v):
        if cat.startswith('退货运费'): return '逆向退货标签及调整'
        if cat!='订单': return cat
        if k=='selling fees': return '销售佣金' if v<0 else '佣金返还（净额）'
        if k=='fba fees': return '正向配送费' if v<0 else '正向配送费冲回'
        if k=='shipping credits': return '客户运费收取' if v>0 else '客户运费退回'
        if cat=='订单' and k=='other transaction fees': return '其他交易费（净额，性质待核）'
        if cat=='订单': return k
        return cat
    for line in lines:
        d=dict(zip(fields,line['raw']))
        cat=line['cat']
        state=(d.get('Transaction Status') or '状态缺失').strip()
        if state not in ('Released','Deferred') and state not in unknown:
            note('待核对',line['line'],state,'未知交易状态已单列，请核实报告口径')
            unknown.add(state)
        sku=line['assigned'] or '未分配'
        model=line['model'] or '未分配'
        statuses[cat,state]+=d['total']
        raw_total+=d['total']
        for k in money[:-1]:
            v=d[k]
            if not v: continue
            item=movement(k,cat,v)
            if cat=='FBA仓储费' and not d['description']: item+='（子项待补）'
            components.append([line['line'],d['order id'],state,sku,model,cat,d['type'],d['description'],k,item,v,line['basis']])
            is_fee=(k in ('selling fees','fba fees','other transaction fees') or
                    (d['type'] not in ('Order','Refund','Transfer','Debt','Liquidations') and k=='other'))
            if is_fee: fees[cat,item,d['type'],k,sku,model,state]+=v
            if (cat=='订单' and k in ('fba fees','shipping credits')) or cat.startswith('退货运费') or cat=='FBA配送处理费':
                freight[item,sku,state]+=v
        if d['type'] not in ('Order','Refund'): continue
        for scope in ('全量',state):
            group=bridges[sku,model,scope]
            group['qty']+=line['qty'] or ZERO
            group['pending']+=int(line['qty'] is None)
            for k in money: group[k]+=d[k] or ZERO
            for k in ('shipping credits','gift wrap credits'):
                v=d[k] or ZERO
                group[k+('收取' if v>=0 else '退回')]+=v
    if sum((row[10] for row in components),ZERO)!=raw_total:
        raise ValueError('收支明细与结算总额不一致')
    if sum(statuses.values(),ZERO)!=raw_total:
        raise ValueError('状态分项与全量不一致')
    income=[]
    for (sku,model,scope),g in sorted(bridges.items()):
        net=g['product sales']+g['promotional rebates']
        calculated=sum((g[k] for k in money[:-1]),ZERO)
        income.append([sku,model,scope,g['qty'],g['pending'],g['product sales'],g['promotional rebates'],net,
                       g['shipping credits收取'],g['shipping credits退回'],g['shipping credits'],
                       g['gift wrap credits收取'],g['gift wrap credits退回'],g['gift wrap credits'],
                       net+g['shipping credits']+g['gift wrap credits'],
                       *[g[k] for k in money if k not in ('product sales','promotional rebates','shipping credits','gift wrap credits','total')],
                       calculated,g['total'],calculated-g['total']])
    states=['Released','Deferred',*sorted(unknown)]
    status_rows=[]
    for cat in sorted({key[0] for key in statuses}):
        amounts=[statuses[cat,s] for s in states]
        status_rows.append([cat,sum(amounts,ZERO),*amounts])
    status_rows.append(['合计',raw_total,*[sum((v for (c,s),v in statuses.items() if s==state),ZERO) for state in states]])
    return dict(components=components, fees=[[*key,v] for key,v in sorted(fees.items())],
                freight=[[*key,v] for key,v in sorted(freight.items())],income=income,states=states,status=status_rows)
