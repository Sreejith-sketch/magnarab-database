"""Build the MAGNARAB master customer database.
Reads uploads + earlier project files + system snapshots, merges and de-duplicates,
assigns a category and tags each row with the systems it is in.
Usage: python3 -I build_master.py <uploads_dir> <sys_dir> <out_dir>
"""
import sys, os, re, csv, json, glob, unicodedata, collections
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import medilife

UP, SYS, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
PF = '/mnt/project-files/'
os.makedirs(OUT, exist_ok=True)

def up(pat):
    return glob.glob(os.path.join(UP, pat))[0]

# ---------------- normalisers ----------------
STOP = set('llc l c fze fzco fz fzc co company est establishment trading ltd limited the and pvt private group '
           'services service dmcc llp inc plc sole proprietorship one person spc wll w ll uae dubai abu dhabi sharjah'.split())
def norm_name(s):
    if not s: return ''
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().lower()
    s = s.replace('&', ' and ')
    s = re.sub(r'[^a-z0-9]+', ' ', s)
    toks = [t for t in s.split() if t not in STOP]
    r = ' '.join(toks)
    return r if len(r) >= 4 else ''

def clean(v):
    if v is None: return ''
    v = str(v).strip()
    return '' if v.lower() in ('none', 'nan', '-', '—', 'n/a') else v

def norm_email(e):
    e = clean(e).lower().strip(' ;,<>')
    return e if re.match(r'^[^@\s]+@[^@\s]+\.[a-z]{2,}$', e) else ''

def norm_phone(s, default_cc=None):
    """returns (phone, problem)"""
    s = clean(s)
    if not s: return '', ''
    if re.search(r'\d[.,]?\d*E\+?\d+', s, re.I): return '', 'BROKEN by Excel (' + s + ')'
    if s.upper().startswith('BROKEN') or s.upper().startswith('CHECK'): return '', s
    plus = s.startswith('+')
    d = re.sub(r'\D', '', s)
    if not d: return '', ''
    if not plus:
        if d.startswith('00'): d = d[2:]
        elif default_cc == '91' and len(d) == 10: d = '91' + d
        elif d.startswith('0') and len(d) == 10 and d[1] == '5': d = '971' + d[1:]
        elif len(d) == 9 and d[0] == '5': d = '971' + d
        elif d.startswith('0') and len(d) == 9: d = '971' + d[1:]
        elif d.startswith('0') and len(d) == 11 and default_cc == '91': d = '91' + d[1:]
    if len(d) < 8 or len(d) > 15: return '', 'CHECK: ' + s
    return '+' + d, ''

FREE = set('gmail.com yahoo.com hotmail.com outlook.com live.com icloud.com aol.com msn.com rediffmail.com ymail.com yahoo.co.in yahoo.in emirates.net.ae eim.ae me.com mail.com protonmail.com gmx.com hotmail.co.uk yahoo.co.uk'.split())
def domain(e):
    if '@' not in e: return ''
    d = e.split('@')[1]
    return '' if d in FREE else d

AFRICA = set('south africa nigeria kenya tanzania ghana uganda ethiopia egypt morocco zambia zimbabwe botswana namibia rwanda mozambique angola cameroon senegal ivory coast cote d\'ivoire algeria tunisia libya sudan malawi mauritius madagascar'.split(' ')) | {'south africa', 'ivory coast'}
GCC = {'Oman', 'Qatar', 'Saudi Arabia', 'Kuwait', 'Bahrain'}
CC = {'971': 'United Arab Emirates', '91': 'India', '968': 'Oman', '974': 'Qatar', '966': 'Saudi Arabia', '965': 'Kuwait', '973': 'Bahrain',
      '27': 'South Africa', '234': 'Nigeria', '254': 'Kenya', '255': 'Tanzania', '233': 'Ghana', '256': 'Uganda', '251': 'Ethiopia', '20': 'Egypt',
      '92': 'Pakistan', '94': 'Sri Lanka', '961': 'Lebanon', '962': 'Jordan', '44': 'United Kingdom', '1': 'USA/Canada', '880': 'Bangladesh', '977': 'Nepal', '63': 'Philippines'}
TLD = {'ae': 'United Arab Emirates', 'in': 'India', 'om': 'Oman', 'qa': 'Qatar', 'sa': 'Saudi Arabia', 'kw': 'Kuwait', 'bh': 'Bahrain', 'za': 'South Africa', 'ng': 'Nigeria', 'ke': 'Kenya', 'tz': 'Tanzania', 'gh': 'Ghana', 'eg': 'Egypt', 'pk': 'Pakistan', 'lk': 'Sri Lanka', 'lb': 'Lebanon', 'jo': 'Jordan', 'uk': 'United Kingdom'}
def norm_country(c):
    c = clean(c)
    if not c: return ''
    l = c.lower().strip()
    if l in ('uae', 'u.a.e', 'united arab emirates', 'dubai', 'abu dhabi', 'sharjah', 'ajman', 'al_ain', 'al ain', 'sharjah_ajman', 'ras al khaimah', 'fujairah', 'umm al quwain', 'abu_dhabi', 'northern_emirates', 'rak'): return 'United Arab Emirates'
    if 'emirates' in l: return 'United Arab Emirates'
    if l in ('africa', 'african'): return 'Africa (country not given)'
    if l == 'outside_uae': return ''
    if l == 'oman': return 'Oman'
    return c.strip().title() if c.islower() else c.strip()
def infer_country(rec):
    c = norm_country(rec.get('country'))
    if c: return c
    for p in (rec.get('phone'), rec.get('phone2')):
        if p:
            d = p[1:]
            for k in sorted(CC, key=len, reverse=True):
                if d.startswith(k): return CC[k]
    e = rec.get('email', '')
    if e:
        t = e.rsplit('.', 1)[-1]
        if t in TLD: return TLD[t]
    w = rec.get('website', '')
    m = re.search(r'\.([a-z]{2})(?:/|$)', w or '')
    if m and m.group(1) in TLD: return TLD[m.group(1)]
    return ''
def region(c):
    if not c: return 'Unknown'
    if c == 'United Arab Emirates': return 'UAE'
    if c in GCC: return 'GCC'
    if c == 'India': return 'India'
    if c.lower() in AFRICA or c.startswith('Africa'): return 'Africa'
    return 'Other international'

# ---------------- category ----------------
KW = [
    ('Suppliers & Vendors', r'\b(supplier|vendor|manufactur|electrolux|girbau|primus|miele|jensen|kannegiesser|ipso|unimac|speed queen|chemical|detergent|spare parts|shipping|freight|logistic|forwarder|cargo)\b'),
    ('Laundries', r'(laundr|dry ?clean|drycleaning|launderette|laundromat|lavanderia|\bwash|linen|ironing|\bpress(ing)?\b|tailor|\bsteam|dhobi|cleaners\b|garment care)'),
    ('Hospitals UAE', r'(hospital(?!ity))'),
    ('Healthcare (clinics & other)', r'(clinic|medical|health|healthcare|pharma|dental|diagnostic|polyclinic|surgery|care centre|rehab|laborator)'),
    ('Hotels & Hospitality', r'(hotel|resort|hospitality|suites|\binn\b|fairmont|sofitel|waldorf|astoria|conrad|westin|regis|meridien|\btaj\b|oberoi|ritzcarlton|mandarin|shangri|anantara|banyan|rixos|armani|bulgari|pullman|mercure|swissotel|millennium|dusit|centara|novotel|ibis|intercontinental|raffles|atlantis|address downtown|emaar hospitality|marriott|hilton|rotana|hyatt|jumeirah|accor|sheraton|radisson|movenpick|m.venpick|kempinski|ritz|four seasons|catering|restaurant|f&b|club|spa\b|apartments|residence|tourism|cruise|airline|aviation|emirates flight|newrest|adnh)'),
    ('Schools & Education', r'(school|university|college|academy|nursery|education|institute|campus|kindergarten)'),
    ('Staff Accommodation & Camps', r'(camp\b|camps|accommodation|accomodation|labou?r|workers? village|staff village|labotel|housing|dormitor)'),
    ('Facilities & Contracting', r'(facilit|\bfm\b|real estate|propert|construct|contract|engineering|mep|maintenance|technical services|interior|building|developer|cleaning services|security)'),
]
SEG_MAP = {
    'laundry & dry-cleaning': 'Laundries', 'laundry': 'Laundries', 'laundry service': 'Laundries', 'dry cleaners': 'Laundries', 'dry-cleaners': 'Laundries', 'commercial_laundry': 'Laundries', 'new_investment': 'Laundries',
    'hospitality': 'Hotels & Hospitality', 'hotels': 'Hotels & Hospitality', 'hotel': 'Hotels & Hospitality',
    'healthcare': 'Healthcare (clinics & other)', 'hospital': 'Hospitals UAE', 'hospitals': 'Hospitals UAE',
    'staff accommodation': 'Staff Accommodation & Camps', 'camps': 'Staff Accommodation & Camps',
    'facilities & real estate': 'Facilities & Contracting', 'construction & contracting': 'Facilities & Contracting',
    'supplier / trade partner': 'Suppliers & Vendors', 'supplier / trade': 'Suppliers & Vendors', 'supplier': 'Suppliers & Vendors', 'channel_partners': 'Suppliers & Vendors',
    'education': 'Schools & Education', 'schools': 'Schools & Education',
}
def kw_cat(text):
    t = (text or '').lower()
    for cat, rx in KW:
        if re.search(rx, t): return cat
    return ''

# ---------------- load records ----------------
R = []
def add(src, **k):
    rec = {f: clean(k.get(f)) for f in ('company', 'contact', 'title', 'website', 'city', 'country', 'address', 'seg', 'industry', 'note', 'sysref')}
    rec['src'] = src
    rec['email'] = norm_email(k.get('email'))
    cc = k.get('cc')
    p1, prob1 = norm_phone(k.get('phone'), cc)
    p2, prob2 = norm_phone(k.get('phone2'), cc)
    if not p1 and p2: p1, p2 = p2, ''
    rec['phone'], rec['phone2'] = p1, p2
    rec['phone_problem'] = '; '.join(x for x in (prob1, prob2, clean(k.get('phone_problem'))) if x)
    rec['flags'] = k.get('flags', {})
    R.append(rec)
    return rec

# 1 earlier merged email list (Zoho Full Data + Contacts 1 + Apollo export + 500 + India)
wb = openpyxl.load_workbook(PF + 'contact-list/MAGNARAB_Master_Email_List_v2_classified.xlsx', read_only=True)
ws = wb['Master List']; hdr = None
for r in ws.iter_rows(values_only=True):
    if hdr is None: hdr = r; continue
    d = dict(zip(hdr, r))
    if (d.get('segment_v2') or '') == 'Junk': continue
    seg = d.get('segment_v2') or d.get('segment')
    add('Email list Nov 2026 [' + clean(d.get('sources')) + ']', company=d.get('company'), contact=' '.join(x for x in (clean(d.get('first_name')), clean(d.get('last_name'))) if x),
        title=d.get('title'), email=d.get('email'), phone=d.get('phone'), website=d.get('website'), city=d.get('city'), country=d.get('country'),
        address=d.get('address'), seg='' if seg == 'Unclassified' else seg, industry=d.get('industry'),
        flags={'apollo_export': 'Apollo export' in clean(d.get('sources'))})

# 2 sreejith1975 Apollo export (all sheets, incl. rows without email)
f = up('*sreejith1975*.xlsx')
wb = openpyxl.load_workbook(f, read_only=True)
for ws in wb.worksheets:
    hdr = None
    for r in ws.iter_rows(values_only=True):
        if hdr is None: hdr = [clean(h) for h in r]; continue
        d = dict(zip(hdr, r))
        comp = d.get('Company Name') or d.get('Company Name for Emails')
        if not clean(comp) and not clean(d.get('Email')): continue
        seg = {'Hotel': 'Hospitality', 'Hospita': 'Healthcare', 'Laundry': 'Laundry', 'Staff Accomodation': 'Staff Accommodation'}.get(ws.title, d.get('Category'))
        if seg == 'Hospital': seg = 'Healthcare'
        ind = clean(d.get('Industry'))
        if ws.title == 'Staff Accomodation' and ind in ('education management', 'higher education', 'primary/secondary education'): seg = 'Education'
        add('Apollo export sreejith1975.xlsx / ' + ws.title, company=comp, contact=' '.join(x for x in (clean(d.get('First Name')), clean(d.get('Last Name'))) if x),
            title=d.get('Title'), email=d.get('Email'), phone=d.get('Corporate Phone'), website=d.get('Website'), city=d.get('Company City'),
            country=d.get('Company Country'), address=d.get('Company Address'), seg=seg, industry=ind, flags={'apollo_export': True})

# 3 500 hospitality / healthcare / laundry
wb = openpyxl.load_workbook(up('*500_Hospitality*.xlsx'), read_only=True)
for ws in wb.worksheets:
    hdr = None
    for r in ws.iter_rows(values_only=True):
        if hdr is None: hdr = [clean(h) for h in r]; continue
        d = dict(zip(hdr, r))
        if not clean(d.get('Company Name')): continue
        loc = clean(d.get('Location'))
        add('500 Hospitality_Healthcare_Laundry.xlsx', company=d.get('Company Name'), website=d.get('Website'), address=d.get('Company Address'),
            phone=d.get('Company Phone'), email=d.get('E-mail'), seg=d.get('Niche'), country=loc,
            cc='91' if loc.lower() == 'india' else None)

# 4 India laundries
wb = openpyxl.load_workbook(up('*India*.xlsx'), read_only=True)
ws = wb.worksheets[0]; hdr = None
for r in ws.iter_rows(values_only=True):
    if hdr is None: hdr = [clean(h) for h in r]; continue
    d = dict(zip(hdr, r))
    if not clean(d.get('Company Name')): continue
    add('1000 laundries India.xlsx', company=d.get('Company Name'), address=d.get('Address'), website=d.get('Website'), email=d.get('Email'),
        phone=d.get('Phone Number'), seg='Laundry', country='India', cc='91')

# 5 Africa laundries
wb = openpyxl.load_workbook(up('*African*.xlsx'), read_only=True)
ws = wb.worksheets[0]; hdr = None
for r in ws.iter_rows(values_only=True):
    if hdr is None: hdr = [clean(h) for h in r]; continue
    d = dict(zip(hdr, r))
    if not clean(d.get('Company Name')): continue
    addr = clean(d.get('Company Address'))
    ctry = addr.split(',')[-1].strip() if addr else ''
    ctry = re.sub(r'^\d+\s*', '', ctry)
    if not ctry or any(ch.isdigit() for ch in ctry): ctry = 'Africa'
    add('1000 African Laundry.xlsx', company=d.get('Company Name'), address=addr, website=d.get('Website'), phone=('+' + clean(d.get('Phone'))) if clean(d.get('Phone')) and not clean(d.get('Phone')).startswith('+') else d.get('Phone'),
        email=d.get('E-mail'), seg='Laundry', country=ctry)

# 6 Zoho Full Data csv (emails)
with open(up('*Zoho_Full_Data*.csv'), encoding='utf-8', errors='replace') as fh:
    for d in csv.DictReader(fh):
        if norm_email(d.get('Email')): add('Zoho Full Data.csv', email=d.get('Email'), seg=d.get('Department'))

# 7 MediLife PDF: hospitals only
for h in medilife.parse(up('*MediLife*.txt')):
    em = h['emirate']
    add('UAE_Healthcare_Prospects_MediLife.pdf (hospitals only)', company=h['company'], phone=h['phone'], website=h['website'],
        city='' if em == 'Emirate not known' else em, country='United Arab Emirates', seg='Hospital',
        note=('MediLife PDF status: ' + h['medilife_status'] + (f"; {h['branches']} branches" if h['branches'] else '')), flags={'company_level': True})

# 8 phone contacts (Google contacts export, cleaned 29 Nov)
wb = openpyxl.load_workbook(PF + 'phone-contacts/MAGNARAB_Phone_Contacts_v2_classified.xlsx', read_only=True)
ws = wb['All contacts']; hdr = None
SKIP_CAT = {'Personal', 'Junk', 'Group / internal', 'Service provider'}
for r in ws.iter_rows(values_only=True):
    if hdr is None: hdr = r; continue
    d = dict(zip(hdr, r))
    if d.get('category') in SKIP_CAT or d.get('action') == 'Delete': continue
    nm = clean(d.get('name')) or clean(d.get('original_name'))
    phones = [p.strip() for p in re.split(r'[;,|]', clean(d.get('phones_clean'))) if p.strip()]
    emails = [e.strip() for e in re.split(r'[;,| ]', clean(d.get('emails'))) if e.strip()]
    if not nm and not phones and not emails and not clean(d.get('phone_problem')): continue
    add('Phone contacts export', contact=nm, company=d.get('company') or d.get('Organization Name'), title=d.get('Organization Title'),
        phone=phones[0] if phones else '', phone2=phones[1] if len(phones) > 1 else '', email=emails[0] if emails else '',
        phone_problem=d.get('phone_problem'), seg=d.get('segment'), note=clean(d.get('category')) and 'Phone-contact category: ' + clean(d.get('category')),
        country=d.get('country_label'))

# 9 Apollo UAE laundry unlock (858 people)
wb = openpyxl.load_workbook(PF + 'apollo-uae-laundry/UAE_Laundry_Apollo_Enriched.xlsx', read_only=True)
for t in ('Tier1 Decision-makers', 'Tier2 Supervisors', 'Tier3 Hotel-FM top'):
    ws = wb[t]; hdr = None
    for r in ws.iter_rows(values_only=True):
        if hdr is None: hdr = r; continue
        d = dict(zip(hdr, r))
        seg = clean(d.get('Segment'))
        add('Apollo UAE laundry unlock Nov 2026 / ' + t, contact=d.get('Name'), title=d.get('Title'), company=d.get('Company (Apollo)'),
            email=d.get('Email') if clean(d.get('Usable email')) == 'Yes' else '', phone=d.get('Company phone'), website=d.get('Company domain'),
            city=d.get('City'), country='United Arab Emirates', seg='Laundry' if seg.startswith('A.') else ('Hospitality' if seg.startswith('B.') else ''),
            note=f"Apollo tier {d.get('Tier')} · {seg} · email {clean(d.get('Email status'))}", sysref='apollo:' + clean(d.get('Apollo ID')),
            flags={'apollo': True, 'shared_phone': True})

# 10 Zoho Books (MAGNARAB org) contacts snapshot, 29 Nov 2026
ZB = []
with open(PF + 'contact-list/classification/zoho_books_contacts.csv', encoding='utf-8') as fh:
    for d in csv.DictReader(fh):
        ZB.append(d)
        add('Zoho Books (' + d['contact_type'] + ')', company=d['company_name'] or d['contact_name'], contact='' if d['company_name'] in ('', d['contact_name']) else d['contact_name'],
            email=d['email'], phone=d['mobile'] or d['phone'], phone2=d['phone'] if d['mobile'] else '',
            seg='Supplier' if d['contact_type'] == 'vendor' else '', note=f"Zoho Books {d['contact_type']} · {d['status']}" + (f" · receivable {d['outstanding_receivable_amount']}" if d['outstanding_receivable_amount'] not in ('', '0', '0.0', '0.00') else ''),
            sysref='zoho:' + d['contact_type'], flags={'zoho': d['contact_type'], 'company_level': not d['email']})

# 11 sales.magnarab.com customers (no phones / emails in the connector)
SALES = json.load(open(os.path.join(SYS, 'sales_customers.json')))
SALES += [dict(customer_id=i, company_name=n, contact_person=c, location=l, segment=s, quotation_count=1, latest_quotation_status='prepared', latest_quotation_date=dt)
          for i, n, c, l, s, dt in [(3480001, 'Naturals Club And Resort', 'Mr. Abdul Hafeez', 'outside_uae', 'hotels', '2026-11-28'), (3510001, 'Lama Laundry', 'Ms. Mariam', 'al_ain', 'new_investment', '2026-11-28'),
                                    (3540001, 'Sahraa Al Amal Technical Services LLC', 'Sunil Priyantha Punchihewa', 'dubai', 'channel_partners', '2026-11-29'), (3570001, 'Alwaab Laundry', 'Mr. Shahjahan', 'Doha, Qatar', 'others', '2026-11-29'),
                                    (3600001, 'Alaidi Alnaaema Auto Laundry', None, 'sharjah_ajman', 'commercial_laundry', '2026-11-29')]]
for s in SALES:
    loc = clean(s.get('location'))
    ctry = loc.split(',')[-1].strip() if ',' in loc else loc
    q = s.get('quotation_count') or 0
    add('sales.magnarab.com customers', company=s['company_name'], contact=s.get('contact_person'), country=ctry, city=loc.split(',')[0] if ',' in loc else '',
        seg='' if s.get('segment') == 'others' else s.get('segment'), note=f"Sales: {q} quote(s)" + (f", latest {s.get('latest_quotation_date')} {s.get('latest_quotation_status')}" if q else ''),
        sysref='sales:' + str(s['customer_id']), flags={'sales': True, 'company_level': True})

# 12 work.magnarab.com customers / sites
WORKC = [w for w in json.load(open(os.path.join(SYS, 'work_customers.json')))
         if not re.search(r'vitest|\buat\b|\btest\b|magnarab', w['customer_name'], re.I)]
for w in WORKC:
    addr = clean(w.get('site_address_or_area'))
    m = re.search(r'(\+?\d[\d  -]{7,}\d)', addr)
    em = re.search(r'[\w.+-]+@[\w-]+\.[\w.]+', addr)
    add('work.magnarab.com customers', company=w['customer_name'], address=addr.replace('\n', ', '), phone=m.group(1) if m else '', email=em.group(0) if em else '',
        country=w.get('country'), note=f"WORK: {w.get('machines_recorded') or 0} machine(s)" + (', active PPM' if w.get('active_ppm_contract') else '') + (f", last service {w['last_service_job_date']}" if w.get('last_service_job_date') else ''),
        sysref='work:customer', flags={'work_customer': True, 'company_level': True})

# 13 WORK My Contacts (Sreejith) snapshot + Apollo company lines written on 29 Nov
MYC = json.load(open(PF + 'phone-contacts/work_my_contacts_snapshot.json'))['contacts'] + json.load(open(PF + 'apollo-uae-laundry/work_mycontacts_company_lines.json'))
MYC_PHONES = set()
for c in MYC:
    p, _ = norm_phone(c.get('phone'))
    if p: MYC_PHONES.add(p)
    nm = clean(c.get('name'))
    if re.fullmatch(r'\+?\d+', nm or ''): nm = ''
    add('work.magnarab.com My Contacts', contact=nm if nm != clean(c.get('company')) else '', company=c.get('company'), phone=c.get('phone'),
        note=(clean(c.get('note')).split('\n')[0])[:160], sysref='work:mycontacts', flags={'work_mycontacts': True, 'shared_phone': bool(c.get('company'))})

print('records loaded', len(R), collections.Counter(r['src'].split(' [')[0].split(' / ')[0] for r in R))

# ---------------- de-duplicate (union-find) ----------------
par = list(range(len(R)))
def find(i):
    while par[i] != i:
        par[i] = par[par[i]]; i = par[i]
    return i
def union(a, b):
    a, b = find(a), find(b)
    if a != b: par[max(a, b)] = min(a, b)
for r in R:
    r['nname'] = norm_name(r['company'])
    r['person'] = bool(r['contact']) and norm_name(r['contact']) != r['nname']
by_email = collections.defaultdict(list)
for i, r in enumerate(R):
    if r['email']: by_email[r['email']].append(i)
for ids in by_email.values():
    for j in ids[1:]: union(ids[0], j)
# phone: link only where the number belongs to one email-cluster at most (shared switchboards don't merge people)
by_phone = collections.defaultdict(list)
for i, r in enumerate(R):
    for p in (r['phone'], r['phone2']):
        if p: by_phone[p].append(i)
for p, ids in by_phone.items():
    email_clusters = {find(i) for i in ids if R[i]['email']}
    persons = {norm_name(R[i]['contact']) for i in ids if R[i]['person'] and not R[i]['email']}
    noemail = [i for i in ids if not R[i]['email']]
    if len(email_clusters) <= 1 and len(persons) <= 1:
        for j in ids[1:]: union(ids[0], j)
    elif len(persons) <= 1 and len(email_clusters) == 0:
        for j in noemail[1:]: union(noemail[0], j)
# company name: company-level rows (no email, no person) with same normalised name
by_name = collections.defaultdict(list)
for i, r in enumerate(R):
    if r['nname'] and not r['email'] and not r['person']: by_name[(r['nname'])].append(i)
for ids in by_name.values():
    for j in ids[1:]: union(ids[0], j)

clusters = collections.defaultdict(list)
for i in range(len(R)): clusters[find(i)].append(i)
print('clusters', len(clusters))

# ---------------- system lookups ----------------
ZB_EMAIL = {norm_email(z['email']): z for z in ZB if norm_email(z['email'])}
ZB_PHONE = {}
ZB_NAME = {}
ZB_DOM = {}
for z in ZB:
    for p in (z['phone'], z['mobile']):
        pp, _ = norm_phone(p)
        if pp: ZB_PHONE[pp] = z
    for n in (z['company_name'], z['contact_name']):
        if norm_name(n): ZB_NAME.setdefault(norm_name(n), z)
    d = domain(norm_email(z['email']))
    if d: ZB_DOM.setdefault(d, z)
SALES_NAME = {}
for s in SALES:
    if norm_name(s['company_name']): SALES_NAME.setdefault(norm_name(s['company_name']), s)
WORK_NAME = {norm_name(w['customer_name']): w for w in WORKC if norm_name(w['customer_name'])}

PRIO = ['Zoho Books', 'work.magnarab.com customers', 'sales.magnarab.com', 'UAE_Healthcare', 'Apollo UAE', 'Apollo export', 'Phone contacts', 'work.magnarab.com My', 'Email list', '500 ', '1000 ', 'Zoho Full']
def prio(r):
    for k, p in enumerate(PRIO):
        if r['src'].startswith(p): return k
    return 99

rows = []
for root, ids in clusters.items():
    recs = sorted((R[i] for i in ids), key=prio)
    def pick(f):
        for r in recs:
            if r[f]: return r[f]
        return ''
    m = {f: pick(f) for f in ('company', 'contact', 'title', 'email', 'website', 'city', 'address', 'industry')}
    phones = []
    for r in recs:
        for p in (r['phone'], r['phone2']):
            if p and p not in phones: phones.append(p)
    probs = sorted({r['phone_problem'] for r in recs if r['phone_problem']})
    m['phone'] = phones[0] if phones else ''
    m['phone_2'] = ', '.join(phones[1:4])
    m['phone_status'] = 'OK' if phones else ('Damaged / needs re-export: ' + '; '.join(probs) if probs else 'No phone')
    if phones and probs: m['phone_status'] = 'OK (another saved number was damaged: ' + '; '.join(probs)[:120] + ')'
    m['country'] = ''
    for r in recs:
        c = infer_country(r)
        if c: m['country'] = c; break
    m['region'] = region(m['country'])
    nnames = {r['nname'] for r in recs if r['nname']}
    emails = {r['email'] for r in recs if r['email']}
    doms = {domain(e) for e in emails if domain(e)}
    # --- systems
    zb = next((r for r in recs if r['flags'].get('zoho')), None)
    zbt = ''
    zmatch = None
    if zb: zbt = 'Yes (' + zb['flags']['zoho'] + ')'
    else:
        zmatch = next((ZB_EMAIL[e] for e in emails if e in ZB_EMAIL), None) or next((ZB_PHONE[p] for p in phones if p in ZB_PHONE), None)
        if zmatch: zbt = 'Yes (' + zmatch['contact_type'] + ')'
        else:
            zmatch = next((ZB_NAME[n] for n in nnames if n in ZB_NAME), None) or next((ZB_DOM[d] for d in doms if d in ZB_DOM), None)
            if zmatch: zbt = 'Company in Zoho (' + zmatch['contact_type'] + ')'
    zname = (zb and zb['company']) or (zmatch and (zmatch['company_name'] or zmatch['contact_name'])) or ''
    srec = next((r for r in recs if r['flags'].get('sales')), None)
    if srec: sales = 'Yes'
    else:
        sm = next((SALES_NAME[n] for n in nnames if n in SALES_NAME), None)
        sales = 'Company in Sales' if sm else ''
    wc = any(r['flags'].get('work_customer') for r in recs) or any(n in WORK_NAME for n in nnames)
    wm = any(r['flags'].get('work_mycontacts') for r in recs) or any(p in MYC_PHONES for p in phones)
    work = ', '.join(x for x in ('Customer/site' if wc else '', 'My Contacts' if wm else '') if x)
    ap = any(r['flags'].get('apollo') for r in recs)
    ape = any(r['flags'].get('apollo_export') for r in recs)
    apollo = 'Yes (unlocked Nov 2026)' if ap else ('Apollo export' if ape else '')
    systems = ', '.join(x for x, y in (('Zoho Books', zbt), ('Sales', sales), ('WORK', work), ('Apollo', apollo)) if y) or 'None'
    # --- category
    segs = [r['seg'].lower() for r in recs if r['seg']]
    cat = ''
    if zb and zb['flags']['zoho'] == 'vendor' or (zmatch and zmatch['contact_type'] == 'vendor' and zbt.startswith('Yes')): cat = 'Suppliers & Vendors'
    text = ' '.join([m['company'], m['contact'], m['title'], m['industry'], m['website'], m['email'].split('@')[-1] if m['email'] else ''] + [r['company'] + ' ' + r['contact'] for r in recs])
    kc = kw_cat(m['company'] + ' ' + m['website']) or kw_cat(text)
    if not cat:
        if any(s in ('hospital', 'hospitals') for s in segs) or (kc == 'Hospitals UAE') or re.search(r'hospital(?!ity)', m['email'].split('@')[-1] if m['email'] else ''): cat = 'Hospitals UAE'
    if not cat and kc == 'Laundries': cat = 'Laundries'
    if not cat:
        for s in segs:
            if s in SEG_MAP: cat = SEG_MAP[s]; break
    if not cat: cat = kc
    if cat == 'Hospitals UAE' and m['region'] not in ('UAE', 'Unknown'): cat = 'Healthcare (clinics & other)'
    BIZ = r'\b(llc|l\.l\.c|est|trading|co|company|group|fze|fzco|centre|center|international|services|solutions|industries|enterprises|ltd|limited|corporation|corp|holding|holdings|general|technical|global|systems|middle east|gulf|emirates|factory|store|stores|shop|mart|market|motors|auto)\b'
    if not cat:
        nm = m['company']
        looks_person = bool(nm) and not re.search(BIZ, nm, re.I) and (re.match(r'^(mr|ms|mrs|miss|dr|eng|engr)\b\.?', nm, re.I) or len(nm.split()) <= 3) and not domain(m['email'])
        cat = 'Other business' if ((nm and not looks_person) or domain(m['email'])) else 'Individuals & unknown'
    UAE_TAB = {'Laundries': 'UAE - Laundries', 'Hotels & Hospitality': 'UAE - Hotels & Hospitality', 'Hospitals UAE': 'UAE - Hospitals',
               'Healthcare (clinics & other)': 'UAE - Healthcare other', 'Staff Accommodation & Camps': 'UAE - Camps & Staff Accom',
               'Schools & Education': 'UAE - Schools & Education', 'Facilities & Contracting': 'UAE - Facilities & Contracting',
               'Other business': 'UAE - Other business', 'Individuals & unknown': 'UAE - Individuals & unknown'}
    if cat == 'Hospitals UAE' and m['region'] not in ('UAE', 'Unknown'): cat = 'Healthcare (clinics & other)'
    if cat == 'Suppliers & Vendors': tab = cat
    elif m['region'] == 'India': tab = 'India - equipment'
    elif m['region'] in ('GCC', 'Africa', 'Other international'): tab = 'Elsewhere - equipment'
    else: tab = UAE_TAB[cat]
    # --- suggested home
    sug = []
    if m['region'] in ('UAE', 'GCC', 'Unknown') and tab != 'Suppliers & Vendors':
        if not sales and (m['company'] or zbt): sug.append('Add to Sales (customer/lead)')
        if m['phone'] and m['phone'].startswith('+9715') and not wm: sug.append('Add to WORK My Contacts')
    if m['email'] and not apollo and not zbt.startswith('Yes') and tab not in ('Suppliers & Vendors', 'UAE - Individuals & unknown'):
        sug.append('Apollo email outreach')
    if 'Damaged' in m['phone_status']: sug.insert(0, 'Fix phone number first')
    notes = ' | '.join(dict.fromkeys(r['note'] for r in recs if r['note']))[:400]
    srcs = ' | '.join(dict.fromkeys(r['src'] for r in recs))
    rows.append(dict(category=tab, segment=cat, company=m['company'], email_domain=domain(m['email']), contact_name=m['contact'], title=m['title'], email=m['email'],
                     phone=m['phone'], other_phones=m['phone_2'], phone_status=m['phone_status'], website=m['website'], city=m['city'], country=m['country'],
                     region=m['region'], address=m['address'][:250], in_sales=sales, in_work=work, in_zoho_books=zbt, zoho_books_name=zname, in_apollo=apollo,
                     systems=systems, suggested_next='; '.join(sug), notes=notes, sources=srcs[:500], records_merged=len(recs)))

TAB_ORDER = ['UAE - Laundries', 'UAE - Hotels & Hospitality', 'UAE - Hospitals', 'UAE - Healthcare other', 'UAE - Camps & Staff Accom', 'UAE - Schools & Education',
             'UAE - Facilities & Contracting', 'UAE - Other business', 'UAE - Individuals & unknown', 'India - equipment', 'Elsewhere - equipment', 'Suppliers & Vendors']
rows.sort(key=lambda r: (TAB_ORDER.index(r['category']), (r['company'] or r['contact_name'] or r['email']).lower()))
for n, r in enumerate(rows, 1): r['master_id'] = f'MAG-{n:05d}'
COLS = ['master_id', 'category', 'segment', 'company', 'email_domain', 'contact_name', 'title', 'email', 'phone', 'other_phones', 'phone_status', 'website', 'city', 'country', 'region',
        'in_sales', 'in_work', 'in_zoho_books', 'zoho_books_name', 'in_apollo', 'systems', 'suggested_next', 'notes', 'address', 'sources', 'records_merged']
json.dump({'rows': rows, 'cols': COLS, 'tabs': TAB_ORDER, 'records_loaded': len(R),
           'src_counts': collections.Counter(r['src'].split(' [')[0].split(' / ')[0] for r in R)}, open(os.path.join(OUT, 'master_rows.json'), 'w'))
print('master rows', len(rows))
print(collections.Counter(r['category'] for r in rows))
print(collections.Counter(r['systems'] for r in rows).most_common(12))
