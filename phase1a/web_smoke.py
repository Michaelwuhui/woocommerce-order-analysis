import sys,os,socket
from pathlib import Path
sys.path.insert(0,os.getcwd())
sys.path.append(str(Path(__file__).parent))
from test_pg import SQL
import psycopg
from test_pg import connect
if not __debug__ or os.environ.get('WOO_DB_HOST')!='127.0.0.1' or os.environ.get('WOO_DB_PORT')!=os.environ.get('PGPORT'):
 raise RuntimeError('synthetic test only')
with connect() as db:
 db.execute(SQL)
 db.execute("grant select on all tables in schema public to woo_analysis_app")
 db.execute("alter role woo_analysis_app password '"+os.environ['PGPASSWORD']+"'")
 db.execute("update public.orders set warehouse_id=11 where id='7-101'")
 db.execute("insert into shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug) values('7-101',101,'https://example.invalid','998877665544332211009988','inpost')")
 db.execute("update public.users set role='user',can_view_shipping=true where id in (10,11,18)")
 db.execute("update public.users set role='admin',username='admin' where id=42")
 db.execute("update public.orders set billing='{}',shipping='{}',line_items='[]',shipping_lines='[]',meta_data='[]',coupon_lines='[]',total=1,currency='PLN' ")
 db.execute("update public.sites set manager='fixture'")
def check(event, args):
 if event=='socket.connect':
  address=args[1]
  if not isinstance(address,tuple) or address[0]!='127.0.0.1' or address[1]!=int(os.environ['PGPORT']):
   raise RuntimeError('test blocked external I/O')
sys.addaudithook(check)
import app
import auto_confirm
from unittest.mock import patch
from unittest.mock import Mock
import requests
notes=Mock(status_code=200)
notes.json.return_value=[]
def get_local_notes(url, **kwargs):
 from flask import session
 assert session['_user_id']=='42' and url.startswith('https://example.invalid/') and url.endswith('/notes')
 return notes
requests.get=Mock(side_effect=get_local_notes)
with app.app.app_context():
 c=app.get_db_connection()
 with patch.object(auto_confirm.requests,'put') as send:
  assert auto_confirm._complete_remote({'id':7,'api_status':'ok'},'7-101',c)[0]==False
  send.assert_not_called()
 c.close()
 print('guard auto-confirm ok')
app.app.config.update(TESTING=True)
for user in (10,11,18,42):
 with app.app.test_client() as c:
  with c.session_transaction() as s:s['_user_id']=str(user);s['_fresh']=True
  for path in ['/api/order/7-101','/api/order/7-99','/orders','/api/shipping/shipped','/api/shipping/pending','/api/shipping/find-by-tracking?q=998877665544332211009988','/api/reconciliation/statements','/api/reconciliation/summary-stats?partner_id=1&year=2026&month=12','/api/reconciliation/orders?partner_id=1&year=2026&month=12','/api/sales-board/exports','/api/shipping/export/dpd','/api/shipping/export/inpost','/customers','/shipping','/partner-reconciliation','/api/reconciliation/statements/71/export','/api/reconciliation/statements/71/snapshot-orders','/api/reconciliation/statements/71']:
   r=c.get(path)
   expected=200
   if path in ('/api/shipping/export/dpd','/api/shipping/export/inpost'):
    expected=404
   if user!=42:
    assert b'998877665544332211009988' not in r.data and b'7-101' not in r.data
    if path=='/api/order/7-101':
     expected=404
    if path in ('/api/sales-board/exports','/api/reconciliation/statements/71/export'):
     expected=403
    if user==18 and (path.startswith('/api/reconciliation/') or path=='/partner-reconciliation'):
     expected=403
   elif path=='/api/order/7-101' or 'find-by-tracking' in path:
    assert b'998877665544332211009988' in r.data
   assert r.status_code==expected,(user,path,r.status_code,expected)
   print('RESULT',user,path.split('?')[0],r.status_code,len(r.data),bool(b'998877665544332211009988' in r.data or b'7-101' in r.data))
  if user==42:
   response=c.post('/api/shipping/ship',json={'order_id':'7-101','carrier_slug':'inpost','tracking_number':'998877665544332211009988'})
   print('manual',response.status_code)
   assert response.status_code==409
  if user!=42:assert c.post('/api/shipping/ship',json={}).status_code==403
  if user!=42:requests.get.assert_not_called()
