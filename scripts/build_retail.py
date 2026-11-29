"""Allure retail laundry customers: MFlow customer export + old CustomerList.xlsx, de-duplicated by mobile.
Every row keeps its outlet(s) so one outlet's list can be pulled any time.
Usage (module): build(uploads_dir) -> (rows, cols, stats)"""
import os, re, glob, difflib, collections, datetime
import openpyxl

COLS = ['retail_id', 'customer_name', 'other_names', 'mobile', 'mobile_problem', 'email', 'primary_outlet', 'all_outlets', 'outlet_codes',
        'mflow_customer_codes', 'mflow_total_sales_inr', 'mflow_invoice_count', 'first_invoice', 'last_invoice', 'gstin_company', 'address',
        'in_mflow', 'in_old_customerlist', 'times_listed', 'also_in_equipment_master']

def mobile10(raw):
    d = re.sub(r'\D', '', str(raw or ''))
    if len(d) == 12 and d.startswith('91'): d = d[2:]
    elif len(d) == 11 and d.startswith('0'): d = d[1:]
    elif len(d) == 13 and d.startswith('091'): d = d[3:]
    return d if len(d) == 10 and d[0] in '6789' else ''

def outlet_name(raw):
    """'060 - Chungam' / 'BR-5| Chungam' -> 'Chungam'"""
    s = str(raw or '').strip()
    if not s: return '', ''
    code = ''
    m = re.match(r'^\s*(BR\s*-\s*\d+|[A-Z]?\d{2,6})\s*[-|]+\s*(.*)$', s, re.I)
    if m: code, s = m.group(1).upper().replace(' ', ''), m.group(2)
    if s.upper() == 'AREACODE': return '', ''
    else:
        m = re.match(r'^\s*(BR-\d+)\s*\|\s*(.*)$', s, re.I)
        if m: code, s = m.group(1).upper(), m.group(2)
    s = re.sub(r'\s+', ' ', s).strip(' -|')
    return s, code

def key(n):
    n = n.lower()
    n = re.sub(r'\(.*?\)', '', n)
    n = re.sub(r'collection point|express|retail|laundry', '', n)
    return re.sub(r'[^a-z]', '', n)

def build(UP):
    stats = {}
    # ---- MFlow export
    f = glob.glob(os.path.join(UP, '*MFlow_All_Customers*.xlsx'))[0]
    wb = openpyxl.load_workbook(f, read_only=True)
    ws = wb['Customers']
    hdr = None; mrows = []
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] == 'Customer ID': hdr = r
            continue
        if r[0] is None: continue
        mrows.append(dict(zip(hdr, r)))
    stats['mflow_rows'] = len(mrows)
    # canonical outlet names come from MFlow
    canon = {}
    for d in mrows:
        n, c = outlet_name(d['Franchise / Outlet'])
        if n and key(n): canon.setdefault(key(n), n)
    def canon_outlet(n):
        k = key(n)
        if not k: return n
        if k in canon: return canon[k]
        best = difflib.get_close_matches(k, list(canon), n=1, cutoff=0.82)
        if best: return canon[best[0]]
        canon[k] = n
        return n
    C = collections.OrderedDict()
    def entry(k):
        if k not in C:
            C[k] = dict(names=[], mobile='', raw_mobile='', email='', outlets=collections.Counter(), codes=set(), mcodes=[], sales=0.0, inv=0,
                        first=None, last=None, gst='', addr='', in_m=False, in_old=False, n=0)
        return C[k]
    for d in mrows:
        mob = mobile10(d['Phone'])
        k = mob or ('m:' + str(d['Customer ID']))
        e = entry(k)
        e['mobile'] = mob; e['n'] += 1; e['in_m'] = True
        if not mob: e['raw_mobile'] = str(d['Phone'] or '')
        nm = str(d['Customer Name'] or '').strip()
        if nm and nm.lower() not in [x.lower() for x in e['names']]: e['names'].append(nm)
        if d.get('Email') and not e['email']: e['email'] = str(d['Email'])
        out = str(d['Franchise / Outlet'] or '')
        addr = str(d['Address'] or '')
        src = re.search(r'\[Source:\s*([^\]]+)\]', addr)
        if out in ('Unassigned (Factory)', 'MFlow Demo Outlet', 'Franchise ID 999999', 'ZOHO TEST') and src: out = src.group(1)
        if out not in ('Unassigned (Factory)', 'MFlow Demo Outlet', 'Franchise ID 999999', 'ZOHO TEST', ''):
            n, c = outlet_name(out)
            n = canon_outlet(n)
            if n: e['outlets'][n] += 2  # MFlow assignment weighs more than old list
            if c: e['codes'].add(c)
        if d.get('Customer Code'): e['mcodes'].append(str(d['Customer Code']))
        e['sales'] += float(d['Total Sales (INR)'] or 0); e['inv'] += int(d['Invoice Count'] or 0)
        for fld, fn in (('first', min), ('last', max)):
            v = d['First Invoice (IST)' if fld == 'first' else 'Last Invoice (IST)']
            if isinstance(v, datetime.datetime): e[fld] = v if e[fld] is None else fn(e[fld], v)
        if d.get('GSTIN') or d.get('Company Name'): e['gst'] = ' / '.join(str(x) for x in (d.get('Company Name'), d.get('GSTIN')) if x)
        clean_addr = re.sub(r'\[Source:[^\]]*\]', '', addr).strip(' ,')
        if clean_addr and not e['addr']: e['addr'] = clean_addr
    # ---- old CustomerList.xlsx
    f = glob.glob(os.path.join(UP, '*CustomerList*.xlsx'))[0]
    wb = openpyxl.load_workbook(f, read_only=True)
    old = 0
    for r in wb.active.iter_rows(min_row=3, values_only=True):
        outlet, name, addr, mob = (str(x).strip() if x is not None else '' for x in r[3:7])
        if not (outlet or name or mob): continue
        old += 1
        m10 = mobile10(mob)
        k = m10 or ('o:' + name.lower() + '|' + outlet)
        e = entry(k)
        e['mobile'] = m10 or e['mobile']; e['in_old'] = True; e['n'] += 1
        if not m10 and not e['raw_mobile']: e['raw_mobile'] = mob
        if name and name.lower() not in [x.lower() for x in e['names']]: e['names'].append(name)
        n, c = outlet_name(outlet)
        n = canon_outlet(n)
        if n: e['outlets'][n] += 1
        if c: e['codes'].add(c)
        if addr and not e['addr']: e['addr'] = addr
    stats['old_rows'] = old
    rows = []
    for i, e in enumerate(C.values(), 1):
        outs = [o for o, _ in e['outlets'].most_common()]
        rows.append(dict(retail_id=f'ALR-{i:06d}', customer_name=e['names'][0] if e['names'] else '', other_names=', '.join(e['names'][1:4]),
                         mobile='+91' + e['mobile'] if e['mobile'] else '',
                         mobile_problem='' if e['mobile'] else ('Not a valid Indian mobile: ' + e['raw_mobile'] if e['raw_mobile'] else 'No mobile'),
                         email=e['email'], primary_outlet=outs[0] if outs else 'Unassigned', all_outlets=', '.join(outs), outlet_codes=', '.join(sorted(e['codes'])),
                         mflow_customer_codes=', '.join(e['mcodes'][:5]), mflow_total_sales_inr=round(e['sales'], 2) if e['sales'] else '',
                         mflow_invoice_count=e['inv'] or '', first_invoice=e['first'].strftime('%Y-%m-%d') if e['first'] else '',
                         last_invoice=e['last'].strftime('%Y-%m-%d') if e['last'] else '', gstin_company=e['gst'], address=e['addr'][:200],
                         in_mflow='Yes' if e['in_m'] else '', in_old_customerlist='Yes' if e['in_old'] else '', times_listed=e['n'], also_in_equipment_master=''))
    rows.sort(key=lambda r: (r['primary_outlet'] == 'Unassigned', r['primary_outlet'].lower(), -(r['mflow_total_sales_inr'] or 0), r['customer_name'].lower()))
    for i, r in enumerate(rows, 1): r['retail_id'] = f'ALR-{i:06d}'
    stats['unique'] = len(rows)
    stats['with_mobile'] = sum(1 for r in rows if r['mobile'])
    stats['outlets'] = collections.Counter(r['primary_outlet'] for r in rows)
    return rows, COLS, stats
