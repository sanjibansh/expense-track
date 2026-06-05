import openpyxl

wb = openpyxl.load_workbook('employee_supabase.xlsx')
ws = wb['employees']

headers = [cell.value for cell in ws[1]]

rows = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if not any(row):
        continue
    rows.append(row)

def fmt(val):
    if val is None:
        return 'NULL'
    if isinstance(val, (int, float)):
        return str(val)
    s = str(val).replace("'", "''")
    return f"'{s}'"

insert_rows = []
for row in rows:
    vals = ', '.join(fmt(v) for v in row)
    insert_rows.append(f'({vals})')

cols = ', '.join(headers)
sql = f'INSERT INTO employees ({cols}) VALUES\n' + ',\n'.join(insert_rows) + ';'

with open('insert_employees.sql', 'w', encoding='utf-8') as f:
    f.write(sql)

print("SQL written to insert_employees.sql")
print(f"Total rows: {len(rows)}")
