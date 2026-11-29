"""Write the Excel workbook and CSVs from master_rows.json + the retail CustomerList.
Usage: python3 -I build_outputs.py <uploads_dir> <out_dir>"""
import sys, os, re, csv, json, glob, collections, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

UP, OUT = sys.argv[1], sys.argv[2]
D = json.load(open(os.path.join(OUT, 'master_rows.json')))
rows, COLS, TABS = D['rows'], D['cols'], D['tabs']
TODAY = '29 Nov 2026'

# ---------- Allure retail laundry customers (MFlow export + old CustomerList) ----------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_retail
rrows, RCOLS, RST = build_retail.build(UP)
raw = RST['mflow_rows'] + RST['old_rows']
b2b_phones = set()
for r in rows:
    for p in [r['phone']] + [x.strip() for x in r['other_phones'].split(',') if x.strip()]:
        b2b_phones.add(p)
for r in rrows:
    if r['mobile'] and r['mobile'] in b2b_phones: r['also_in_equipment_master'] = 'Yes'
print('retail', {k: v for k, v in RST.items() if k != 'outlets'})
# one CSV per outlet for quick retrieval
od = os.path.join(OUT, 'allure_by_outlet'); os.makedirs(od, exist_ok=True)
for f in glob.glob(os.path.join(od, '*.csv')): os.remove(f)
byo = collections.defaultdict(list)
for r in rrows: byo[r['primary_outlet']].append(r)
for o_, lst in byo.items():
    fn = re.sub(r'[^A-Za-z0-9]+', '_', o_).strip('_') or 'Unassigned'
    with open(os.path.join(od, fn + '.csv'), 'w', newline='', encoding='utf-8-sig') as fh:
        w = csv.DictWriter(fh, RCOLS); w.writeheader(); [w.writerow(x) for x in lst]

# ---------- CSVs ----------
with open(os.path.join(OUT, 'magnarab_master_contacts.csv'), 'w', newline='', encoding='utf-8-sig') as fh:
    w = csv.DictWriter(fh, COLS); w.writeheader(); [w.writerow({c: r[c] for c in COLS}) for r in rows]
with open(os.path.join(OUT, 'allure_retail_laundry_customers.csv'), 'w', newline='', encoding='utf-8-sig') as fh:
    w = csv.DictWriter(fh, RCOLS); w.writeheader(); [w.writerow(r) for r in rrows]

# ---------- Excel ----------
HDR = Font(bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor='1F4E3D'); BOLD = Font(bold=True)
WID = dict(master_id=11, category=20, segment=20, company=34, email_domain=20, contact_name=24, title=24, email=32, phone=16, other_phones=18, phone_status=22,
           website=22, city=14, country=18, region=10, in_sales=16, in_work=20, in_zoho_books=22, zoho_books_name=28, in_apollo=18, systems=26,
           suggested_next=34, notes=40, address=36, sources=40, records_merged=9,
           retail_id=12, customer_name=24, other_names=20, mobile=15, mobile_problem=22, area_address=30, outlets=36, outlet_count=8, times_listed=8, also_in_b2b_master=10)
out = openpyxl.Workbook()
def sheet(title, cols, data, note=None):
    ws = out.create_sheet(title[:31])
    start = 1
    if note:
        ws.cell(1, 1, note).font = Font(italic=True, color='555555'); start = 2
    for j, c in enumerate(cols, 1):
        x = ws.cell(start, j, c); x.font = HDR; x.fill = FILL
        ws.column_dimensions[get_column_letter(j)].width = WID.get(c, 16)
    for i, r in enumerate(data, start + 1):
        for j, c in enumerate(cols, 1):
            v = r.get(c, '')
            if v != '' and v is not None: ws.cell(i, j, v)
    ws.freeze_panes = ws.cell(start + 1, 5 if 'company' in cols else 3)
    ws.auto_filter.ref = f'A{start}:{get_column_letter(len(cols))}{start + len(data)}'
    return ws

ws = out.active; ws.title = 'Read me'
SYS = [('In Sales', lambda r: bool(r['in_sales'])), ('In WORK', lambda r: bool(r['in_work'])), ('In Zoho Books', lambda r: bool(r['in_zoho_books'])),
       ('In Apollo', lambda r: bool(r['in_apollo'])), ('In no system', lambda r: r['systems'] == 'None')]
lines = [
    ('MAGNARAB master contact database', BOLD),
    (f'Built {TODAY} from {D["records_loaded"]:,} source records, merged into {len(rows):,} unique contacts, plus {len(rrows):,} Allure retail laundry customers (MFlow + old customer list) on their own tab, kept separate from equipment customers.', None),
    ('', None),
    ('How to read it', BOLD),
    ('One row = one unique contact (a person, or a company line when no person is known). Equipment customers and prospects are split into UAE tabs by segment, then India, then Elsewhere (GCC, Africa, rest of world); suppliers have their own tab. The "In ..." tabs show the same rows by system. Allure retail laundry customers are a separate list on the last tab.', None),
    ('in_sales: "Yes" = this customer record exists in sales.magnarab.com; "Company in Sales" = the company name matches a Sales customer but this person is not stored there.', None),
    ('in_work: "Customer/site" = a WORK customer/site with this name; "My Contacts" = the phone number is in Sreejith\'s WORK My Contacts.', None),
    ('in_zoho_books: "Yes (customer/vendor)" = matched on the Zoho Books contact itself, its email or phone; "Company in Zoho" = matched on company name or email domain only.', None),
    ('in_apollo: "Yes (unlocked Nov 2026)" = one of the 858 UAE laundry people unlocked; "Apollo export" = came from the sreejith1975 Apollo export.', None),
    ('suggested_next: where the row could go next. Nothing has been written to Sales, WORK, Zoho Books or Apollo; this file is read-only research.', None),
    ('phone_status: "Damaged / needs re-export" = the phone export saved the number in Excel scientific notation (e.g. 9.71501E+11); the real digits are lost and were NOT guessed.', None),
    ('UAE tabs include contacts whose country is unknown (most MAGNARAB contacts are UAE). Country comes from the source, else the phone code, else the email/web domain.', None),
    ('', None),
    ('De-duplication rules', BOLD),
    ('1. Same email = same contact. 2. Same phone = same contact, except company switchboards shared by several people (those people stay separate). 3. Company-only rows (Sales, WORK, Zoho, MediLife, no person) with the same cleaned company name are merged.', None),
    ('records_merged shows how many source rows were folded into each row; sources lists them.', None),
    ('', None),
    ('Sources used', BOLD),
]
for k, v in sorted(D['src_counts'].items(), key=lambda x: -x[1]): lines.append((f'{v:>7,}  {k}', None))
lines += [('', None), ('Notes', BOLD),
          ('MediLife PDF: only the 216 hospitals were taken; clinics, medical centres and pharmacies were left out. Its "existing customer" status refers to MediLife\'s Zoho, not MAGNARAB\'s, and is kept in notes.', None),
          ('Zoho Books: MAGNARAB org contacts snapshot of 29 Nov 2026 (1,528 customers, 837 vendors). Sales: all 5,605 active customers. WORK: 364 real customers/sites (149 test records skipped) + 5,681 My Contacts rows.', None),
          ('Phone-contact rows tagged Personal, Junk, Group/internal or Service provider were left out.', None),
          ('Google Maps segment lists (schools, camps etc.): not found in the Claude artifacts this account can open; send the link or file and they will be added to the Schools & Education and Staff Accommodation & Camps tabs.', None)]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(i, 1, t)
    if f: c.font = f
ws.column_dimensions['A'].width = 160

# summary
ws = out.create_sheet('Summary')
hdr = ['Category', 'Unique contacts', 'With email', 'With good phone', 'Damaged phone'] + [s for s, _ in SYS]
for j, h in enumerate(hdr, 1):
    c = ws.cell(1, j, h); c.font = HDR; c.fill = FILL; ws.column_dimensions[get_column_letter(j)].width = 16 if j > 1 else 30
for i, t in enumerate(TABS + ['TOTAL'], 2):
    sub = rows if t == 'TOTAL' else [r for r in rows if r['category'] == t]
    vals = [t, len(sub), sum(1 for r in sub if r['email']), sum(1 for r in sub if r['phone']), sum(1 for r in sub if 'Damaged' in r['phone_status'])] + [sum(1 for r in sub if fn(r)) for _, fn in SYS]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v)
        if t == 'TOTAL': c.font = BOLD
ws.cell(len(TABS) + 4, 1, 'Allure retail laundry customers (separate list)').font = BOLD
ws.cell(len(TABS) + 4, 2, len(rrows))
ws2 = out.create_sheet('Allure outlets')
for j, h in enumerate(['Outlet', 'Customers', 'With mobile', 'In MFlow', 'MFlow sales INR'], 1):
    c = ws2.cell(1, j, h); c.font = HDR; c.fill = FILL; ws2.column_dimensions[get_column_letter(j)].width = 22
for i, (o_, lst) in enumerate(sorted(byo.items(), key=lambda x: -len(x[1])), 2):
    for j, v in enumerate([o_, len(lst), sum(1 for x in lst if x['mobile']), sum(1 for x in lst if x['in_mflow']), round(sum(x['mflow_total_sales_inr'] or 0 for x in lst), 2)], 1): ws2.cell(i, j, v)
ws.cell(len(TABS) + 5, 1, 'Systems combination'); ws.cell(len(TABS) + 5, 2, 'Contacts')
for k, (combo, n) in enumerate(collections.Counter(r['systems'] for r in rows).most_common(), len(TABS) + 6):
    ws.cell(k, 1, combo); ws.cell(k, 2, n)

for t in TABS:
    sheet(t, COLS, [r for r in rows if r['category'] == t])
for s, fn in SYS:
    sheet(s, COLS, [r for r in rows if fn(r)])
sheet('Phone numbers to fix', COLS, [r for r in rows if 'Damaged' in r['phone_status'] or 'another saved number' in r['phone_status']],
      note='Numbers saved by Excel in scientific notation. Re-export the phone contacts as vCard/CSV without opening in Excel, then these can be filled in.')
sheet('Allure retail customers', RCOLS, rrows,
      note=f'Allure retail laundry customers (separate from equipment customers). MFlow customer export 29 Nov 2026 ({RST["mflow_rows"]:,} rows) + old CustomerList.xlsx ({RST["old_rows"]:,} rows), de-duplicated by mobile into {len(rrows):,} customers across {len(byo)} outlets. Filter primary_outlet / all_outlets for one outlet.')
path = os.path.join(OUT, 'MAGNARAB_Master_Customer_Database.xlsx')
out.save(path)
print('saved', path, os.path.getsize(path))
