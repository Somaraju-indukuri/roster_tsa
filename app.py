import os, hmac, io, time, threading
from datetime import timedelta
from functools import wraps
from pathlib import Path
from urllib.parse import urlsplit
from flask import Flask, request, jsonify, send_file, Response, session
from server import with_timeoff, submit_timeoff, cancel_timeoff, excel_export
from admin_auth import load_config, verify, ADMIN_ID, ADMIN_NAME

app=Flask(__name__)
app.config.update(MAX_CONTENT_LENGTH=10000,SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Strict',SESSION_COOKIE_SECURE=os.environ.get('DASHBOARD_COOKIE_SECURE','0')=='1',PERMANENT_SESSION_LIFETIME=timedelta(minutes=30))
config=load_config()
# Without a configured administrator, cancellation is disabled. Restart after setup.
app.secret_key=config['session_secret'] if config else os.urandom(48)
USERNAME=os.environ.get('DASHBOARD_USERNAME','roster')
PASSWORD=os.environ.get('DASHBOARD_PASSWORD','')
if PASSWORD and (len(PASSWORD)<16 or PASSWORD=='REPLACE_WITH_A_UNIQUE_LONG_PASSWORD'):
    raise RuntimeError('Set a unique DASHBOARD_PASSWORD of at least 16 characters.')
if os.environ.get('DASHBOARD_REQUIRE_LOGIN')=='1' and not PASSWORD:
    raise RuntimeError('Cloud deployment requires DASHBOARD_PASSWORD.')
ATTEMPTS={};ATTEMPT_LOCK=threading.Lock()

def authenticated(fn):
    @wraps(fn)
    def wrapper(*args,**kwargs):
        if PASSWORD:
            c=request.authorization
            if not c or not hmac.compare_digest((c.username or '').encode(),USERNAME.encode()) or not hmac.compare_digest((c.password or '').encode(),PASSWORD.encode()):
                return Response('Sign in to view the roster.',401,{'WWW-Authenticate':'Basic realm="Acxiom RC Roster", charset="UTF-8"'})
        return fn(*args,**kwargs)
    return wrapper

@app.before_request
def same_origin_writes():
    if request.method=='POST':
        if not request.is_json:return jsonify(error='JSON request required.'),415
        origin=request.headers.get('Origin')
        if origin and urlsplit(origin).netloc!=request.host:return jsonify(error='Cross-site submission denied.'),403

@app.after_request
def response_headers(response):
    response.headers['Cache-Control']='no-store';response.headers['X-Content-Type-Options']='nosniff';response.headers['X-Frame-Options']='DENY';response.headers['Referrer-Policy']='same-origin'
    return response

@app.get('/healthz')
def health():return jsonify(status='ok')

@app.get('/')
@app.get('/index.html')
@authenticated
def dashboard():return send_file(Path(__file__).parent/'index.html')

@app.get('/api/admin/status')
@authenticated
def admin_status():return jsonify(configured=bool(config),can_cancel=session.get('admin_id')==ADMIN_ID,admin_name=ADMIN_NAME)

@app.post('/api/admin/login')
@authenticated
def login():
    if not config:return jsonify(error='Admin is not configured. Ask Pradeep to run configure_admin.py on the host and restart.'),503
    body=request.get_json()
    if not isinstance(body,dict):return jsonify(error='Invalid request.'),400
    identity=request.remote_addr or 'unknown';now=time.monotonic()
    with ATTEMPT_LOCK:
        recent=[t for t in ATTEMPTS.get(identity,[]) if now-t<300]
        if len(recent)>=5:return jsonify(error='Too many attempts. Try again in 5 minutes.'),429
        ATTEMPTS[identity]=recent+[now]
    if not verify(str(body.get('password',''))):return jsonify(error='Administrator sign-in failed.'),401
    with ATTEMPT_LOCK:ATTEMPTS.pop(identity,None)
    session.clear();session['admin_id']=ADMIN_ID;session.permanent=True
    return jsonify(can_cancel=True,admin_name=ADMIN_NAME)

@app.post('/api/admin/logout')
@authenticated
def logout():session.clear();return jsonify(can_cancel=False)

@app.get('/api/data')
@authenticated
def data():return jsonify(with_timeoff())

@app.post('/api/timeoff')
@authenticated
def timeoff():
    body=request.get_json()
    if not isinstance(body,dict):return jsonify(error='Invalid request.'),400
    try:return jsonify(submit_timeoff(body)),201
    except (ValueError,TypeError) as error:return jsonify(error=str(error)),400

@app.post('/api/timeoff/cancel')
@authenticated
def cancel():
    if session.get('admin_id')!=ADMIN_ID:return jsonify(error='Only Pradeep Varma can cancel requests. Administrator sign-in is required.'),403
    body=request.get_json()
    if not isinstance(body,dict):return jsonify(error='Invalid request.'),400
    try:cancel_timeoff(str(body.get('id','')),actor=session['admin_id'])
    except ValueError as error:return jsonify(error=str(error)),400
    return jsonify(status='Cancelled',cancelled_by=ADMIN_NAME)

@app.get('/api/timeoff/export')
@authenticated
def export():return send_file(io.BytesIO(excel_export()),as_attachment=True,download_name='Time_Off.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.errorhandler(500)
def error(_):return jsonify(error='Unable to save or load the workbook. Close Time_Off.xlsx in Excel and check the server logs.'),500

if __name__=='__main__':
    import argparse
    p=argparse.ArgumentParser();p.add_argument('--host',default='127.0.0.1');p.add_argument('--port',type=int,default=8765);args=p.parse_args()
    print(f'Dashboard: http://{args.host}:{args.port}',flush=True)
    app.run(host=args.host,port=args.port,debug=False)
