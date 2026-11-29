# MAGNARAB database (private)

Customer and contact data for MAGNARAB. **Keep this repository private**: it holds personal phone numbers and emails.

Built 29 Nov 2026. Rebuilt from the scripts in `scripts/`.

## Files
| Path | What it is |
|---|---|
| `MAGNARAB_Master_Customer_Database.xlsx` | Everything in one workbook: equipment customers by tab (UAE by segment, India, Elsewhere, Suppliers), views by system (Sales, WORK, Zoho Books, Apollo, none), phone numbers to fix, Allure retail customers and an outlet summary |
| `equipment/magnarab_master_contacts.csv` | 23,070 de-duplicated equipment customers, prospects and suppliers, tagged with `in_sales`, `in_work`, `in_zoho_books`, `in_apollo` |
| `allure-retail/allure_retail_laundry_customers.csv` | 136,589 Allure retail laundry customers (MFlow export + old CustomerList), de-duplicated by mobile, with outlet and MFlow sales |
| `allure-retail/by-outlet/<Outlet>.csv` | The same retail list, one file per primary outlet (e.g. `Chungam.csv`) |
| `snapshots/` | Read-only snapshots of Sales and WORK customer lists used for tagging |

## One outlet's customers
`python3 scripts/outlet_list.py Chungam chungam.csv` (matches any outlet the customer used, not just the primary one), or open `allure-retail/by-outlet/Chungam.csv`.

## Rules
- Equipment list: same email = same contact; same phone = same contact unless it is a shared company switchboard; company-only rows merged by cleaned name.
- Retail list: same 10-digit Indian mobile = same customer; outlet names from MFlow, old branch names mapped to them.
- Phone numbers damaged by Excel (scientific notation) are flagged, never guessed.
- Nothing here was written back to Sales, WORK, Zoho Books, Apollo or MFlow.
