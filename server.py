from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from datetime import date, datetime, timedelta, timezone
from collections import Counter
import calendar, json, re, csv, argparse, uuid, os, io, threading, tempfile, shutil
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill

ROOT=Path(__file__).resolve().parent
ROSTERS=Path(os.environ.get('ROSTER_FOLDER',str(ROOT/'rosters')))
MONTHS={m.lower():i for i,m in enumerate(calendar.month_name) if m}
MONTHS.update({m[:3].lower():i for m,i in MONTHS.items()})
WORK_CODES={'WD'}

def month_for(title):
    for token in re.findall(r'[A-Za-z]+',title.lower()):
        if token in MONTHS:return MONTHS[token]
        if token.startswith('novemb'):return 11
    return None

def iso(y,m,d):
    try:return date(y,m,int(d)).isoformat()
    except (ValueError,TypeError):return None

def sheet_year(title,file):
    for label in (title,file):
        full=re.search(r'(?<!\d)(20\d{2})(?!\d)',label)
        if full:return int(full.group(1))
        short=re.search(r'(?<!\d)(2[0-9])(?!\d)',label)
        if short:return 2000+int(short.group(1))
    return 2026

def shift_times(text):
    # Accept both "IST 10:30 PM – 7:30 AM" and "12PM IST - 9PM IST".
    if 'IST' not in text.upper():return None
    values=re.findall(r'(\d{1,2}(?::\d{2})?)\s*([AP]M)',text,re.I)
    if len(values)<2:return None
    result=[]
    for clock,ampm in values[:2]:
        if ':' not in clock:clock+=':00'
        result.append(datetime.strptime(clock+ampm.upper(),'%I:%M%p').strftime('%H:%M'))
    return result

def dataset():
    shifts={};holidays={};warnings=[];calendar_years=set();empty_years=set()
    files=sorted((p for p in ROSTERS.glob('*.xlsx') if not p.name.startswith('~$')),key=lambda p:(p.stat().st_mtime,p.name))
    for file in files:
        try:wb=load_workbook(file,read_only=True,data_only=True)
        except Exception as e:warnings.append(f'{file.name}: {e}');continue
        for sheet in wb:
            year=sheet_year(sheet.title,file.name);rows=list(sheet.values)
            if 'calendar' in sheet.title.lower():
                count=0
                for row in rows[1:]:
                    if len(row)<5:continue
                    month=MONTHS.get(str(row[0] or '').strip().lower());day=iso(year,month,row[1]) if month else None
                    if day and row[3]:
                        holidays[day]={'date':day,'name':str(row[3]).strip(),'type':str(row[4] or '').strip(),'source':file.name};count+=1
                (calendar_years if count else empty_years).add(year)
                continue
            month=month_for(sheet.title)
            if not rows or not month:continue
            header=rows[0]
            starts=[i for i in range(len(header)-1) if str(header[i] or '').strip().lower() in ('name','pport') and 'role' in str(header[i+1] or '').lower()]
            if 0 not in starts:starts.insert(0,0)
            for segment,base in enumerate(starts):
                stop=starts[segment+1] if segment+1<len(starts) else len(header)
                dates=[(i,iso(year,month,v)) for i,v in enumerate(header) if base+6<=i<stop and isinstance(v,(int,float)) and iso(year,month,v)]
                team='General';start=end=None
                for row in rows[2:]:
                    def cell(i):return str(row[i] or '').strip() if 0<=i<len(row) else ''
                    candidates=[base] if base==0 else [base,base-1,base+1]
                    heading=next((cell(i) for i in candidates if cell(i).lower().startswith('team ') or (shift_times(cell(i)) and not cell(i+1))),None)
                    if heading:
                        team=re.split(r'\s+[—–-]\s+',heading)[0].strip() if heading.lower().startswith('team ') else 'General'
                        times=shift_times(heading);start,end=times if times else (None,None)
                        continue
                    actual=next((i for i in candidates if cell(i) and cell(i+1) and cell(i+2) and cell(i+3).lower() in ('india','us','usa','united states','poland')),None)
                    if actual is None:continue
                    name,role,pattern,location,product,manager=[cell(actual+j) for j in range(6)]
                    if name.lower() in ('name','pport'):continue
                    role=role.replace('\n',' ');personal=shift_times(name)
                    if ('problem management' in file.stem.lower() and role.casefold()!='problem management') or ('tech support lead' in file.stem.lower() and role.casefold()!='incident manager'):
                        warning=f'{file.name} / {sheet.title}: contains {role} rows; displayed under their actual role and deduplicated against its dedicated workbook.'
                        if warning not in warnings:warnings.append(warning)
                    name=re.split(r'\s*\(\s*IST\b',name,flags=re.I)[0].strip()
                    group=('Command Center' if 'command center' in file.stem.lower() else 'Support Engineer' if 'support engineering' in file.stem.lower() else 'IT Monitoring' if 'it monitoring' in file.stem.lower() else 'Dev Ops Support' if 'dev ops' in file.stem.lower() else 'Problem Management' if 'problem management' in file.stem.lower() else 'Tech Support Lead' if 'tech support lead' in file.stem.lower() else re.sub(r'\s*(?:January|February|March|April|May|June|July|August|September|October|November|December).*','',sheet.title,flags=re.I))
                    # Role-specific records repeated in another workbook use the owning role's section.
                    if role.casefold()=='it monitoring':group='IT Monitoring'
                    elif role.casefold()=='problem management':group='Problem Management'
                    elif role.casefold()=='incident manager':group='Tech Support Lead'
                    preferred=('monitoring' in file.stem.lower() if group=='IT Monitoring' else 'problem management' in file.stem.lower() if group=='Problem Management' else 'tech support lead' in file.stem.lower() if group=='Tech Support Lead' else True)
                    for index,day in dates:
                        code=cell(index).upper()
                        if code not in ('WD','H','SL','PL','CL','L','CO','LEAVE'):continue
                        item={'date':day,'name':name,'role':role,'team':team,'group':group,'shift':pattern,'location':location,'product':product,'manager':manager,'code':code,'start':personal[0] if personal else start,'end':personal[1] if personal else end,'source':file.name,'sheet':sheet.title,'_preferred':preferred}
                        key=(day,name.casefold(),role.casefold())
                        if key in shifts and shifts[key]['_preferred'] and not preferred:continue
                        shifts[key]=item
        wb.close()
    override=Path(os.environ.get('ROSTER_HOLIDAYS_FILE',str(ROOT/'holidays.csv')))
    if override.exists():
        with override.open(encoding='utf-8-sig',newline='') as stream:
            for row in csv.DictReader(stream):
                try:day=date.fromisoformat(row['date'].strip()).isoformat()
                except (ValueError,KeyError):warnings.append('holidays.csv: invalid date');continue
                holidays[day]={'date':day,'name':row.get('name','').strip(),'type':row.get('type','National').strip(),'source':'holidays.csv'};calendar_years.add(int(day[:4]))
    for y in sorted(empty_years-calendar_years):warnings.append(f'{y} holiday calendar is empty. Add approved holidays before calculating {y} holiday credits.')
    for r in shifts.values():r.pop('_preferred',None)
    return {'rows':sorted(shifts.values(),key=lambda r:(r['date'],r['group'],r['team'],r['name'])),'holidays':sorted(holidays.values(),key=lambda h:h['date']),'warnings':warnings,'files':[p.name for p in files]}

EXCEL=Path(os.environ.get('ROSTER_TIMEOFF_EXCEL',str(ROOT/'Time_Off.xlsx')))
LOCK=threading.RLock()
HEADERS=['Request ID','Resource Name','Start Date','End Date','Leave Type','Scheduled WD Dates','Note','Submitted At','Status','WD Days']

def save_workbook(wb):
    EXCEL.parent.mkdir(parents=True,exist_ok=True)
    handle,path=tempfile.mkstemp(suffix='.xlsx',dir=EXCEL.parent);os.close(handle)
    try:
        wb.save(path)
        if EXCEL.exists():shutil.copy2(EXCEL,EXCEL.with_suffix('.backup.xlsx'))
        os.replace(path,EXCEL)
    finally:
        if os.path.exists(path):os.unlink(path)

def workbook():
    if EXCEL.exists():
        wb=load_workbook(EXCEL)
        if 'Requests' not in wb.sheetnames or [c.value for c in wb['Requests'][1]]!=HEADERS:
            wb.close();raise ValueError('Time_Off.xlsx Requests headers have changed. Restore the template headers.')
        return wb
    wb=Workbook();ws=wb.active;ws.title='Requests';ws.append(HEADERS);ws.freeze_panes='A2';ws.auto_filter.ref='A1:J1'
    for c in ws[1]:c.fill=PatternFill('solid',fgColor='325F96');c.font=Font(color='FFFFFF',bold=True)
    for col,width in [('A',36),('B',32),('C',15),('D',15),('E',20),('F',60),('G',40),('H',28),('I',16),('J',12)]:ws.column_dimensions[col].width=width
    resources=wb.create_sheet('Resources');resources.append(['Resource Name'])
    for name in sorted({r['name'] for r in dataset()['rows']}):resources.append([name])
    resources.column_dimensions['A'].width=42;resources.freeze_panes='A2'
    notes=wb.create_sheet('Instructions');notes.append(['Time Off storage'])
    for line in ['Submit and cancel through the dashboard.','Close Excel before dashboard submissions; do not edit this file while the server runs.','Requests stores the authoritative records; Resources lists names from the supplied rosters.','Recorded requests affect coverage and balances; Cancelled requests are retained for history.','WD Days counts rostered workdays only. Dates are stored in ISO format.','The dashboard calculates estimated balances from rosters, holidays and these requests.','Back up Time_Off.xlsx. The previous version is saved as Time_Off.backup.xlsx.']:notes.append([line])
    notes.column_dimensions['A'].width=110
    save_workbook(wb)
    return wb

def rows_from(wb):
    result=[]
    for values in wb['Requests'].iter_rows(min_row=2,values_only=True):
        if not values[0]:continue
        key,name,start,end,kind,dates,note,submitted,status,_=(list(values)+[None]*10)[:10]
        result.append({'id':str(key),'name':str(name),'start':str(start),'end':str(end),'type':str(kind),'dates':json.loads(dates or '[]'),'note':str(note or ''),'submitted':str(submitted or ''),'status':str(status)})
    return sorted(result,key=lambda q:q['submitted'],reverse=True)

def requests():
    with LOCK:
        wb=workbook()
        try:return rows_from(wb)
        finally:wb.close()

def excel_export():
    with LOCK:
        wb=workbook()
        try:
            stream=io.BytesIO();wb.save(stream);return stream.getvalue()
        finally:wb.close()

def cancel_timeoff(key,actor=None):
    if actor!='pradeep.varma':raise PermissionError('Only Pradeep Varma can cancel requests.')
    with LOCK:
        wb=workbook()
        try:
            for row in wb['Requests'].iter_rows(min_row=2):
                if row[0].value==key and row[8].value=='Recorded':
                    row[8].value='Cancelled'
                    if 'Cancellation Audit' not in wb.sheetnames:
                        audit=wb.create_sheet('Cancellation Audit');audit.append(['Request ID','Resource Name','Cancelled By','Cancelled At'])
                    else:audit=wb['Cancellation Audit']
                    audit.append([key,row[1].value,'Pradeep Varma',datetime.now(timezone.utc).isoformat()])
                    save_workbook(wb);return
            raise ValueError('Request not found or already cancelled.')
        finally:wb.close()

def with_timeoff():
    data=dataset(); data['timeoff']=requests()
    today=datetime.now(timezone(timedelta(hours=5, minutes=30), 'IST')).date().isoformat()
    year=today[:4]; data['balanceYear']=year
    leave={(q['name'].strip().casefold(),d) for q in data['timeoff'] if q['status']=='Recorded' for d in q['dates']}
    holidays={h['date'] for h in data['holidays'] if h['type'].lower()=='national'}
    balances=[]
    for name in sorted({r['name'] for r in data['rows']}):
        credits={r['date'] for r in data['rows'] if r['name']==name and r['code']=='WD' and r['date'] in holidays and r['date']<=today and r['date'].startswith(year) and (name.strip().casefold(),r['date']) not in leave}
        debit={d for q in data['timeoff'] if q['name'].strip().casefold()==name.strip().casefold() and q['status']=='Recorded' and q['type']=='Comp off' for d in q['dates'] if d.startswith(year)}
        used=sum(d<=today for d in debit); reserved=sum(d>today for d in debit)
        balances.append({'name':name,'credits':len(credits),'used':used,'reserved':reserved,'available':len(credits)-used-reserved})
    data['balances']=balances
    data['holidayExclusions']=[{'name':q['name'],'date':d,'leaveType':q['type'],'requestId':q['id']} for q in data['timeoff'] if q['status']=='Recorded' for d in q['dates'] if d in holidays]
    return data

def submit_timeoff(payload):
    data=dataset(); name=payload.get('name');kind=payload.get('type')
    if name not in {r['name'] for r in data['rows']}:raise ValueError('Select a resource from the roster.')
    if kind not in ('Casual leave','Sick leave','Comp off','National holiday'):raise ValueError('Select a valid leave type.')
    try:start=date.fromisoformat(payload.get('start',''));end=date.fromisoformat(payload.get('end',''))
    except (ValueError,TypeError):raise ValueError('Enter valid start and end dates.')
    if end<start or (end-start).days>366:raise ValueError('End date must be on or after start, within 366 days.')
    dates=sorted({r['date'] for r in data['rows'] if r['name']==name and r['code']=='WD' and start.isoformat()<=r['date']<=end.isoformat()})
    if not dates:raise ValueError('No scheduled WD dates for this resource in that range. Upload the relevant roster first.')
    if kind=='National holiday':
        national={h['date'] for h in data['holidays'] if h['type'].casefold()=='national'}
        if any(d not in national for d in dates):raise ValueError('National Holiday requests must cover scheduled WD dates on approved National holidays only. Check the Holiday Calendar or choose another leave type.')
    note=str(payload.get('note','')).strip()[:500]
    with LOCK:
        wb=workbook()
        try:
            for q in rows_from(wb):
                if q['name'].strip().casefold()==name.strip().casefold() and q['status']=='Recorded' and set(q['dates'])&set(dates):raise ValueError('A recorded request already overlaps a scheduled day in this range.')
            key=uuid.uuid4().hex
            wb['Requests'].append([key,name,start.isoformat(),end.isoformat(),kind,json.dumps(dates),note,datetime.now().astimezone().isoformat(),'Recorded',len(dates)])
            wb['Requests'].auto_filter.ref=f"A1:J{wb['Requests'].max_row}"
            save_workbook(wb)
        finally:wb.close()
    return {'id':key,'days':len(dates)}

if __name__=='__main__':
    from app import app
    p=argparse.ArgumentParser();p.add_argument('--host',default='127.0.0.1');p.add_argument('--port',type=int,default=8765);args=p.parse_args()
    print(f'Dashboard: http://{args.host}:{args.port}',flush=True)
    app.run(host=args.host,port=args.port,debug=False)
