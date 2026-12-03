import sys, tempfile, unittest, importlib, os
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import server

class DashboardTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  cls.temp=tempfile.TemporaryDirectory()
  os.environ['ROSTER_ADMIN_CONFIG']=str(Path(cls.temp.name)/'admin.json')
  os.environ.pop('DASHBOARD_PASSWORD',None);os.environ.pop('DASHBOARD_REQUIRE_LOGIN',None)
  import admin_auth
  cls.password='test-only-long-admin-passphrase'
  admin_auth.create_config(cls.password)
  import app
  cls.web=app.app;cls.web.config.update(TESTING=True,SESSION_COOKIE_SECURE=False)
  cls.original_datetime=server.datetime
  from datetime import datetime, timezone
  class FixedDatetime(datetime):
   @classmethod
   def now(cls,tz=None):return cls(2026,11,25,12,tzinfo=timezone.utc).astimezone(tz)
  server.datetime=FixedDatetime
  cls.rows=server.dataset()
 @classmethod
 def tearDownClass(cls):
  server.datetime=cls.original_datetime;cls.temp.cleanup()
 def setUp(self):
  server.EXCEL=Path(self.temp.name)/(self._testMethodName+'.xlsx')
  self.client=self.web.test_client()
 def sample(self):
  return next(r for r in self.rows['rows'] if r['date']=='2026-10-02' and r['code']=='WD')
 def balance(self,name):return next(b for b in server.with_timeoff()['balances'] if b['name']==name)
 def test_imports_years_groups_and_rotations(self):
  self.assertEqual(len(self.rows['files']),6)
  self.assertEqual(len(self.rows['rows']),3907)
  self.assertIn('2027-01-31',{r['date'] for r in self.rows['rows']})
  self.assertNotIn('2026-01-31',{r['date'] for r in self.rows['rows']})
  self.assertTrue(any('2027 holiday calendar is empty' in s for s in self.rows['warnings']))
  self.assertEqual(len({(r['date'],r['name'].casefold(),r['role'].casefold()) for r in self.rows['rows']}),len(self.rows['rows']))
  r=next(r for r in self.rows['rows'] if r['date']=='2026-12-01' and r['name']=='Pradeep Varma')
  self.assertEqual((r['start'],r['end']),('12:00','21:00'))
  r=next(r for r in self.rows['rows'] if r['date']=='2026-11-28' and r['name']=='Uday Surapalli')
  self.assertEqual(r['team'],'Team A1')
 def test_holiday_leave_removes_credit_for_all_leave_types(self):
  row=self.sample();initial=self.balance(row['name'])['credits']
  self.assertGreater(initial,0)
  for kind in ['Annual leave','Sick leave','Comp off','Other time off']:
   with self.subTest(kind=kind):
    res=self.client.post('/api/timeoff',json={'name':row['name'],'start':row['date'],'end':row['date'],'type':kind})
    self.assertEqual(res.status_code,201)
    self.assertEqual(self.balance(row['name'])['credits'],initial-1)
    self.assertTrue(any(q['date']==row['date'] and q['name']==row['name'] for q in server.with_timeoff()['holidayExclusions']))
    server.cancel_timeoff(res.json['id'],actor='pradeep.varma')
    self.assertEqual(self.balance(row['name'])['credits'],initial)
 def test_cancellation_requires_admin_session(self):
  row=self.sample();result=self.client.post('/api/timeoff',json={'name':row['name'],'start':row['date'],'end':row['date'],'type':'Annual leave'}).json
  request_id=result['id']
  self.assertEqual(self.client.post('/api/timeoff/cancel',json={'id':request_id,'name':'Pradeep Varma','actor':'pradeep.varma'}).status_code,403)
  self.assertEqual(self.client.post('/api/admin/login',json={'password':'wrong'}).status_code,401)
  self.assertEqual(self.client.post('/api/admin/login',json={'password':self.password}).status_code,200)
  self.assertTrue(self.client.get('/api/admin/status').json['can_cancel'])
  other=self.web.test_client()
  self.assertEqual(other.post('/api/timeoff/cancel',json={'id':request_id}).status_code,403)
  self.assertEqual(self.client.post('/api/timeoff/cancel',json={'id':request_id}).status_code,200)
  self.assertEqual(server.requests()[0]['status'],'Cancelled')
  wb=server.load_workbook(server.EXCEL)
  self.assertIn('Cancellation Audit',wb.sheetnames)
  self.assertEqual(wb['Cancellation Audit'].cell(2,3).value,'Pradeep Varma');wb.close()
  self.client.post('/api/admin/logout',json={})
  self.assertFalse(self.client.get('/api/admin/status').json['can_cancel'])
  self.assertEqual(self.client.post('/api/timeoff/cancel',json={'id':request_id}).status_code,403)
 def test_overlap_export_persistence_and_private_files(self):
  row=self.sample();payload={'name':row['name'],'start':row['date'],'end':row['date'],'type':'Sick leave'}
  self.assertEqual(self.client.post('/api/timeoff',json=payload).status_code,201)
  self.assertEqual(self.client.post('/api/timeoff',json=payload).status_code,400)
  self.assertEqual(len(server.requests()),1)
  res=self.client.get('/api/timeoff/export');self.assertEqual(res.status_code,200);self.assertTrue(res.data.startswith(b'PK'))
  self.assertEqual(self.client.get('/admin.json').status_code,404)
  self.assertEqual(self.client.post('/api/admin/login',json={'password':self.password},headers={'Origin':'https://evil.example'}).status_code,403)
 def test_core_cancellation_denies_missing_actor(self):
  with self.assertRaises(PermissionError):server.cancel_timeoff('any')

if __name__=='__main__':unittest.main()
