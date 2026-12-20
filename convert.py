# Usage: python convert.py Employee_Verification_Portal.xlsx
# Reads the 'Users' sheet and writes data.json (Aadhar masked). Upload data.json to GitHub after each update.
import sys, json, re, openpyxl
src = sys.argv[1] if len(sys.argv) > 1 else 'Employee_Verification_Portal.xlsx'
ws = openpyxl.load_workbook(src, data_only=True)['Users']
def s(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).strip()
def mask(a):
    d = re.sub(r'\D', '', s(a))
    return 'XXXX XXXX ' + d[-4:] if len(d) >= 4 else ''
out = {}
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    photo = s(r[12])
    out[s(r[0])] = dict(empId=s(r[5]) or s(r[0]), name=s(r[1]), father=s(r[2]), designation=s(r[3]),
        dob=s(r[4]), address=s(r[6]), office=s(r[7]), aadhar=mask(r[8]), phone=s(r[9]), email=s(r[10]),
        status=s(r[11]), photo=photo if photo.startswith('https://') else '')
json.dump(out, open('data.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print(len(out), 'employees written to data.json')
