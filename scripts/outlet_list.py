"""Print or save the Allure customer list for one outlet.
Usage: python3 scripts/outlet_list.py Chungam [out.csv]"""
import csv, sys
name = sys.argv[1].lower()
rows = [r for r in csv.DictReader(open('allure-retail/allure_retail_laundry_customers.csv', encoding='utf-8-sig'))
        if name in r['all_outlets'].lower()]
out = sys.argv[2] if len(sys.argv) > 2 else None
w = csv.DictWriter(open(out, 'w', newline='', encoding='utf-8-sig') if out else sys.stdout, ['customer_name', 'mobile', 'primary_outlet', 'all_outlets', 'mflow_total_sales_inr', 'last_invoice'], extrasaction='ignore')
w.writeheader(); [w.writerow(r) for r in rows]
print(f'{len(rows)} customers', file=sys.stderr)
