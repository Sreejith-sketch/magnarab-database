"""Rebuild MAGNARAB_Master_Customer_Database.xlsx and the Sales/WORK equipment Excel from the current CSVs
(no original uploads needed). Usage: python3 -I rebuild_from_csv.py <master_rows.json dir> <master-database dir> <out_dir> <extra_sources.json>"""
import sys, os, csv, json, types, collections
J, MD, OUT, EXTRA = sys.argv[1:5]
os.makedirs(OUT, exist_ok=True)
SD = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SD)
def build(_):
    rows = list(csv.DictReader(open(os.path.join(MD, 'allure_retail_laundry_customers.csv'), encoding='utf-8-sig')))
    cols = list(rows[0].keys())
    for r in rows:
        r['mflow_total_sales_inr'] = float(r['mflow_total_sales_inr']) if r['mflow_total_sales_inr'] else ''
        r['also_in_equipment_master'] = ''
    return rows, cols, {'mflow_rows': 153763, 'old_rows': 125745, 'with_mobile': sum(1 for r in rows if r['mobile'])}
sys.modules['build_retail'] = types.SimpleNamespace(build=build)
D = json.load(open(os.path.join(J, 'master_rows.json')))
ex = json.load(open(EXTRA))
D['records_loaded'] = ex['records_loaded']; D['src_counts'] = ex['src_counts']
json.dump(D, open(os.path.join(OUT, 'master_rows.json'), 'w'))
for name in ('build_outputs.py', 'build_manus.py'):
    src = open(os.path.join(SD, name)).read().replace("TODAY = '29 Nov 2026'", "TODAY = '30 Nov 2026 (UAE map + visit-sheet PDFs added)'")
    src = src.replace('de-duplicated, 29 Nov 2026.', 'de-duplicated, updated 30 Nov 2026.')
    sys.argv = [name, '-', OUT, OUT]
    exec(compile(src, name, 'exec'), {'__name__': '__main__', '__file__': os.path.join(SD, name)})
