import sys, os, json, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import build_retail
UP, OUT, DEST = sys.argv[1:4]
D = json.load(open(os.path.join(OUT, 'master_rows.json')))
rows, TABS = D['rows'], D['tabs']
HDR = Font(bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor='1F4E3D')
TEXT = {'phone', 'other_phones', 'mobile', 'outlet_codes', 'mflow_customer_codes'}
def sheet(wb, title, cols, data):
    ws = wb.create_sheet(title[:31])
    for j, c in enumerate(cols, 1):
        x = ws.cell(1, j, c); x.font = HDR; x.fill = FILL
        ws.column_dimensions[get_column_letter(j)].width = 14 if c not in ('company', 'customer_name', 'email', 'notes', 'all_outlets', 'address') else 30
    for i, r in enumerate(data, 2):
        for j, c in enumerate(cols, 1):
            v = r.get(c, '')
            if v in ('', None): continue
            cell = ws.cell(i, j, str(v) if c in TEXT else v)
            if c in TEXT: cell.number_format = '@'
    ws.freeze_panes = 'B2'; ws.auto_filter.ref = f'A1:{get_column_letter(len(cols))}{len(data)+1}'
# 1 equipment
EC = ['master_id', 'category', 'segment', 'company', 'contact_name', 'title', 'email', 'phone', 'other_phones', 'phone_status', 'website', 'city', 'country', 'region',
      'in_sales', 'in_work', 'in_zoho_books', 'zoho_books_name', 'in_apollo', 'notes']
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Summary'
ws.append(['Tab', 'Rows']); [setattr(c, 'font', Font(bold=True)) for c in ws[1]]
cnt = collections.Counter(r['category'] for r in rows)
for t in TABS: ws.append([t, cnt[t]])
ws.append(['TOTAL', len(rows)]); ws.append([]); ws.append(['MAGNARAB equipment customers & prospects, de-duplicated, 29 Nov 2026. Phone numbers are text in international format (+971...). in_* columns show which system the contact is already in.'])
ws.column_dimensions['A'].width = 34
for t in TABS: sheet(wb, t, EC, [r for r in rows if r['category'] == t])
wb.save(os.path.join(DEST, 'MAGNARAB_Equipment_Customers_for_Sales_and_WORK.xlsx'))
# 2 allure
rr, RC, st = build_retail.build(UP)
eq = set(r['phone'] for r in rows if r['phone'])
for r in rr: r['also_in_equipment_master'] = 'Yes' if r['mobile'] in eq else ''
AC = ['retail_id', 'customer_name', 'other_names', 'mobile', 'mobile_problem', 'email', 'primary_outlet', 'all_outlets', 'outlet_codes', 'mflow_customer_codes',
      'mflow_total_sales_inr', 'mflow_invoice_count', 'first_invoice', 'last_invoice', 'address', 'in_mflow', 'in_old_customerlist']
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Outlets'
ws.append(['Outlet', 'Customers', 'With mobile', 'MFlow sales INR']); [setattr(c, 'font', Font(bold=True)) for c in ws[1]]
by = collections.defaultdict(list)
for r in rr: by[r['primary_outlet']].append(r)
for o, l in sorted(by.items(), key=lambda x: -len(x[1])): ws.append([o, len(l), sum(1 for x in l if x['mobile']), round(sum(x['mflow_total_sales_inr'] or 0 for x in l), 2)])
ws.column_dimensions['A'].width = 32
sheet(wb, 'Customers', AC, rr)
wb.save(os.path.join(DEST, 'Allure_Retail_Customers_for_MFlow.xlsx'))
print(len(rows), len(rr), st['with_mobile'])
