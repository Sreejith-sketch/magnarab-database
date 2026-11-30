"""Add the 30 Nov 2026 UAE PDFs (Sales visit-progress sheet + 3 sales-visit maps) to the
equipment master list, incrementally: existing master_ids stay the same, new rows get the next ids.
Usage: python3 -I add_pdf_uae.py <master_csv_in> <pdf_dir with visits.json, legend_all.json> <sales_snapshot.json> <out_dir>
"""
import sys, os, re, csv, json, unicodedata, collections

MIN, PD, SALES_JSON, OUT = sys.argv[1:5]
os.makedirs(OUT, exist_ok=True)

STOP = set('llc l c fze fzco fz fzc co company est establishment trading ltd limited the and pvt private group '
           'services service dmcc llp inc plc sole proprietorship one person spc wll w ll uae dubai abu dhabi sharjah'.split())
def norm_name(s):
    if not s: return ''
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().lower().replace('&', ' and ')
    s = re.sub(r'[^a-z0-9]+', ' ', s)
    r = ' '.join(t for t in s.split() if t not in STOP)
    return r if len(r) >= 4 else ''

def norm_phone(s):
    s = (s or '').strip()
    if not s: return ''
    plus = s.startswith('+')
    d = re.sub(r'\D', '', s)
    if plus and d.startswith('9710'): d = '971' + d[4:]
    if not plus:
        if d.startswith('00'): d = d[2:]
        elif d.startswith('0') and len(d) == 10 and d[1] == '5': d = '971' + d[1:]
        elif len(d) == 9 and d[0] == '5': d = '971' + d
        elif d.startswith('0') and len(d) == 9: d = '971' + d[1:]
        elif len(d) == 8: return ''  # local number without country code: unknown country
    if len(d) < 8 or len(d) > 15: return ''
    return '+' + d

CC = {'971': 'United Arab Emirates', '91': 'India', '968': 'Oman', '974': 'Qatar', '966': 'Saudi Arabia', '965': 'Kuwait', '973': 'Bahrain'}
GCC = {'Oman', 'Qatar', 'Saudi Arabia', 'Kuwait', 'Bahrain'}
def region(c):
    if not c: return 'Unknown'
    if c == 'United Arab Emirates': return 'UAE'
    if c in GCC: return 'GCC'
    if c == 'India': return 'India'
    if c.startswith('Africa'): return 'Africa'
    return 'Other international'

KW = [
    ('Suppliers & Vendors', r'\b(supplier|vendor|manufactur|chemical|detergent|spare parts|shipping|freight|logistic|forwarder|cargo|equipment trading|equipmet trading)\b'),
    ('Laundries', r'(laundr|laundy|dry ?clean|drycleaning|launderette|laundromat|\bwash|linen|ironing|\bpress(ing)?\b|tailor|\bsteam|dhobi|cleaners\b|garment care|dobi)'),
    ('Hospitals UAE', r'(hospital(?!ity))'),
    ('Healthcare (clinics & other)', r'(clinic|medical|health|pharma|dental|diagnostic|polyclinic)'),
    ('Hotels & Hospitality', r'(hotel|resort|hospitality|suites|\binn\b|fairmont|sofitel|waldorf|conrad|westin|meridien|mandarin|shangri|anantara|rixos|pullman|mercure|novotel|ibis|intercontinental|atlantis|marriott|hilton|rotana|hyatt|jumeirah|sheraton|radisson|movenpick|kempinski|ritz|four seasons|catering|restaurant|kitchen|club|spa\b|apartments|residence|emirates flight)'),
    ('Schools & Education', r'(school|university|college|academy|nursery)'),
    ('Staff Accommodation & Camps', r'(camp\b|camps|accommodation|accomodation|labou?r|workers? (village|city)|staff village|labotel|dormitor)'),
    ('Facilities & Contracting', r'(facilit|\bfm\b|real estate|propert|construct|contract|engineering|maintenance|technical services|infrastructure|developer|cleaning services|security)'),
]
def kw_cat(t):
    t = (t or '').lower()
    for cat, rx in KW:
        if re.search(rx, t): return cat
    return ''
UAE_TAB = {'Laundries': 'UAE - Laundries', 'Hotels & Hospitality': 'UAE - Hotels & Hospitality', 'Hospitals UAE': 'UAE - Hospitals',
           'Healthcare (clinics & other)': 'UAE - Healthcare other', 'Staff Accommodation & Camps': 'UAE - Camps & Staff Accom',
           'Schools & Education': 'UAE - Schools & Education', 'Facilities & Contracting': 'UAE - Facilities & Contracting',
           'Other business': 'UAE - Other business', 'Malls': 'UAE - Other business', 'Individuals & unknown': 'UAE - Individuals & unknown'}
TAB_ORDER = ['UAE - Laundries', 'UAE - Hotels & Hospitality', 'UAE - Hospitals', 'UAE - Healthcare other', 'UAE - Camps & Staff Accom', 'UAE - Schools & Education',
             'UAE - Facilities & Contracting', 'UAE - Other business', 'UAE - Individuals & unknown', 'India - equipment', 'Elsewhere - equipment', 'Suppliers & Vendors']

# ---------- source records from the PDFs ----------
SRC = []
EMIRATES = {'Dubai', 'Abu Dhabi', 'Al Ain', 'Sharjah', 'Ajman', 'Umm Al Quwain', 'Ras Al Khaimah', 'Fujairah'}
SEC_COUNTRY = {'Qatar': 'Qatar', 'Bahrain': 'Bahrain', 'Oman': 'Oman', 'Saudi Arabia': 'Saudi Arabia', 'India': 'India', 'Africa': 'Africa (country not given)'}
sec = None
for x in json.load(open(os.path.join(PD, 'visits.json'))):
    if x['kind'] == 'hdr':
        sec = re.split(r' (Monday|Tuesday|Wednesday|Thursday|Friday)| \d+$', x['text'])[0].strip(); continue
    if x['kind'] != 'row' or not x['name'] or re.search(r'\btest\b|btest', x['name'], re.I): continue
    ph = norm_phone(x['phone'])
    if sec in EMIRATES: country, city = 'United Arab Emirates', sec
    elif sec.startswith('UAE'): country, city = 'United Arab Emirates', ''
    elif sec in SEC_COUNTRY: country, city = SEC_COUNTRY[sec], ''
    else:
        city = ''
        country = next((CC[k] for k in sorted(CC, key=len, reverse=True) if ph and ph[1:].startswith(k)), '')
    pc = next((CC[k] for k in sorted(CC, key=len, reverse=True) if ph and ph[1:].startswith(k)), '')
    if pc: country = pc
    if country != 'United Arab Emirates': city = ''
    SRC.append(dict(src='Sales visit-progress sheet (WA0165, 12 Oct 2026)', section=sec, name=x['name'].strip(), phone=ph, raw_phone=x['phone'],
                    city=city, country=country, kind='', ref=''))
SHEET = {'dxb': ('Dubai', 'Dubai map DXB-02 (WA0140, 17 Oct 2026)'), 'auh': ('Abu Dhabi', 'Abu Dhabi map AD-01 (WA0129, 17 Oct 2026)'),
         'ne': (None, 'Ajman/UAQ/RAK/Fujairah map NE-03 (WA0148, 17 Oct 2026)')}
KIND = {'M': 'Malls', 'H': 'Hotels & Hospitality', 'L': 'Laundries', 'C': 'Staff Accommodation & Camps'}
for x in json.load(open(os.path.join(PD, 'legend_all.json'))):
    city, src = SHEET[x['sheet']]
    if x['sheet'] == 'ne':
        city = ('Ajman' if x['y'] < 1446 else 'Umm Al Quwain') if x['x'] < 400 else ('Ras Al Khaimah' if x['y'] < 481 else 'Fujairah')
    nm = re.sub(r'\s*\(off sheet\)\s*$', '', x['name']).strip()
    SRC.append(dict(src=src, section=city, name=nm, phone='', raw_phone='', city=city, country='United Arab Emirates', kind=KIND[x['code'][0]], ref=x['code']))

GENERIC = set('labour labor camp camps accommodation accomodation staff workers worker for rent employee village residential city main the of and male '
              'laundry laundries dry clean cleaning cleaners cleaner automatic hotel hotels mall malls best new al'.split())
def is_generic(nm):
    return not [t for t in norm_name(nm).split() if t not in GENERIC] if norm_name(nm) else True

# ---------- existing master ----------
rows = list(csv.DictReader(open(MIN, encoding='utf-8-sig')))
COLS = list(rows[0].keys())
by_phone, by_name = collections.defaultdict(set), collections.defaultdict(set)
for i, r in enumerate(rows):
    for p in [r['phone']] + [q.strip() for q in r['other_phones'].split(',')]:
        if p: by_phone[p].add(i)
    for n in (r['company'], r['zoho_books_name'], r['contact_name'] if not r['company'] else ''):
        if norm_name(n): by_name[norm_name(n)].add(i)
names_sorted = sorted(by_name)
SALES = json.load(open(SALES_JSON))
SALES_NAME = {norm_name(s['company_name']) for s in SALES if norm_name(s['company_name'])}

# phones shared by several different names inside the PDF are switchboards: don't use them to match
pdf_phone_names = collections.defaultdict(set)
for s in SRC:
    if s['phone']: pdf_phone_names[s['phone']].add(norm_name(s['name']) or s['name'].lower())

def match(s):
    n = norm_name(s['name'])
    if n and (not is_generic(s['name']) or not s['ref']):
        if n in by_name: return min(by_name[n]), 'name'
        if s['ref'] and len(s['name']) >= 33:  # map legend names are cut at ~35 characters
            import bisect
            k = bisect.bisect_left(names_sorted, n)
            if k < len(names_sorted) and names_sorted[k].startswith(n): return min(by_name[names_sorted[k]]), 'name (truncated)'
    if s['phone'] and s['phone'] in by_phone and len(pdf_phone_names[s['phone']]) == 1:
        toks = {t for t in n.split() if t not in GENERIC}
        for i in sorted(by_phone[s['phone']]):
            other = ' '.join(norm_name(rows[i][f]) for f in ('company', 'contact_name', 'zoho_books_name', 'notes'))
            if not toks or toks & set(other.split()): return i, 'phone'
    return None, ''

def add_src(r, s):
    tag = s['src'] + (f" [{s['ref']}]" if s['ref'] else '')
    if tag not in r['sources']: r['sources'] = (r['sources'] + ' | ' + tag).strip(' |')[:600]
    r['records_merged'] = str(int(r['records_merged'] or 1) + 1)

stats = collections.Counter(); log = []; new = {}
next_id = max(int(r['master_id'].split('-')[1]) for r in rows) + 1
for s in SRC:
    i, how = match(s)
    if i is not None:
        r = rows[i]; filled = []
        if s['phone'] and s['phone'] != r['phone'] and s['phone'] not in r['other_phones']:
            if not r['phone']:
                r['phone'] = s['phone']; r['phone_status'] = 'OK' if not r['phone_status'].startswith('Damaged') else 'OK (another saved number was damaged)'; filled.append('phone')
            else:
                r['other_phones'] = ', '.join(x for x in [r['other_phones'], s['phone']] if x); filled.append('other phone')
        if s['city'] and not r['city'] and s['ref']: r['city'] = s['city']; filled.append('city')
        if s['country'] and not r['country']:
            r['country'] = s['country']; r['region'] = region(s['country']); filled.append('country')
        add_src(r, s)
        stats['matched by ' + how] += 1
        if filled: stats['matched + gaps filled'] += 1
        log.append(dict(source=s['src'], section=s['section'], ref=s['ref'], name=s['name'], phone=s['phone'], result='Already in database (' + how + ')',
                        master_id=r['master_id'], db_company=r['company'] or r['contact_name'], filled=', '.join(filled)))
        if s['phone']: by_phone[s['phone']].add(i)
        continue
    # new: merge duplicates inside the PDFs too
    n = norm_name(s['name'])
    key = ('n', s['name'].lower(), s['city']) if not is_generic(s['name']) and not (s['ref'] and len(s['name']) >= 33) else ('x', s['name'], s['ref'], s['city'])
    if s['phone'] and len(pdf_phone_names[s['phone']]) == 1 and ('p', s['phone']) in new: key = ('p', s['phone'])
    if key in new:
        r = new[key]
        if s['phone'] and not r['phone']: r['phone'] = s['phone']; r['phone_status'] = 'OK'
        add_src(r, s); stats['duplicate inside the PDFs'] += 1
        log.append(dict(source=s['src'], section=s['section'], ref=s['ref'], name=s['name'], phone=s['phone'], result='Duplicate inside the PDFs', master_id=r['master_id'], db_company=r['company'], filled=''))
        continue
    cat = s['kind'] or kw_cat(s['name']) or ('Other business' if re.search(r'\b(llc|l\.l\.c|trading|est|group|company|co\.|services|solutions|office)\b', s['name'], re.I) else 'Individuals & unknown')
    reg = region(s['country'])
    if cat == 'Suppliers & Vendors': tab = cat
    elif reg == 'India': tab = 'India - equipment'
    elif reg in ('GCC', 'Africa', 'Other international'): tab = 'Elsewhere - equipment'
    else: tab = UAE_TAB[cat]
    in_sales = 'Company in Sales' if n in SALES_NAME else ''
    sug = []
    if tab != 'Suppliers & Vendors' and reg in ('UAE', 'GCC', 'Unknown') and not in_sales: sug.append('Add to Sales (customer/lead)')
    if s['phone'].startswith('+9715'): sug.append('Add to WORK My Contacts')
    if not s['phone']: sug.append('Find phone (Google Maps)')
    note = (f"Map ref {s['ref']} ({s['kind']})" if s['ref'] else f"Sales visit sheet section: {s['section']}") + (' · name cut short on the map' if s['ref'] and len(s['name']) >= 33 else '')
    r = {c: '' for c in COLS}
    r.update(master_id=f'MAG-{next_id:05d}', category=tab, segment=cat, company=s['name'], phone=s['phone'], phone_status='OK' if s['phone'] else 'No phone',
             city=s['city'], country=s['country'], region=reg, in_sales=in_sales, systems='Sales' if in_sales else 'None', suggested_next='; '.join(sug),
             notes=note, sources=s['src'] + (f" [{s['ref']}]" if s['ref'] else ''), records_merged='1')
    next_id += 1; new[key] = r
    if s['phone'] and len(pdf_phone_names[s['phone']]) == 1: new[('p', s['phone'])] = r
    stats['new'] += 1
    log.append(dict(source=s['src'], section=s['section'], ref=s['ref'], name=s['name'], phone=s['phone'], result='New', master_id=r['master_id'], db_company='', filled=''))

added = list({id(v): v for v in new.values()}.values())
allrows = rows + added
with open(os.path.join(OUT, 'magnarab_master_contacts.csv'), 'w', newline='', encoding='utf-8-sig') as fh:
    w = csv.DictWriter(fh, COLS); w.writeheader(); [w.writerow(r) for r in allrows]
LC = ['source', 'section', 'ref', 'name', 'phone', 'result', 'master_id', 'db_company', 'filled']
with open(os.path.join(OUT, 'pdf_uae_30nov_match_log.csv'), 'w', newline='', encoding='utf-8-sig') as fh:
    w = csv.DictWriter(fh, LC); w.writeheader(); [w.writerow(r) for r in log]
json.dump({'rows': allrows, 'cols': COLS, 'tabs': TAB_ORDER}, open(os.path.join(OUT, 'master_rows.json'), 'w'))
print('pdf records', len(SRC), dict(stats), 'new rows', len(added), 'total', len(allrows))
bys = collections.defaultdict(collections.Counter)
for l in log: bys[l['source'].split(' (')[0]][l['result'].split(' (')[0]] += 1
for k, v in bys.items(): print(' ', k, dict(v))
print(collections.Counter(r['category'] for r in added))
