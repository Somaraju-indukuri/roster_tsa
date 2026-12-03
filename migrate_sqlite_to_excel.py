"""Run while both dashboards are stopped: python migrate_sqlite_to_excel.py path/to/timeoff.sqlite3"""
import argparse,sqlite3,json
from pathlib import Path
from server import workbook, save_workbook, EXCEL
p=argparse.ArgumentParser();p.add_argument('database');args=p.parse_args()
source=Path(args.database).resolve()
if not source.is_file():raise SystemExit('Source database not found.')
if EXCEL.exists():raise SystemExit('Time_Off.xlsx already exists. Back it up and move it aside before migration.')
con=sqlite3.connect(f'{source.as_uri()}?mode=ro',uri=True);con.row_factory=sqlite3.Row
rows=list(con.execute('SELECT * FROM requests ORDER BY submitted'));con.close()
wb=workbook()
for q in rows:
 wb['Requests'].append([q['id'],q['name'],q['start'],q['end'],q['type'],q['dates'],q['note'],q['submitted'],q['status'],len(json.loads(q['dates']))])
wb['Requests'].auto_filter.ref=f"A1:J{wb['Requests'].max_row}";save_workbook(wb);wb.close()
print(f'Migrated {len(rows)} requests to {EXCEL}. Source SQLite database was not changed.')
