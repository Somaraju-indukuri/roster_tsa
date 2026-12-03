"""Administrator credentials are configured on the host, never selected from a resource list."""
import json, os, secrets
from pathlib import Path
from werkzeug.security import generate_password_hash, check_password_hash
ADMIN_ID='pradeep.varma'
ADMIN_NAME='Pradeep Varma'
CONFIG=Path(os.environ.get('ROSTER_ADMIN_CONFIG',str(Path(__file__).parent/'admin.json')))

def load_config():
    if not CONFIG.exists():return None
    config=json.loads(CONFIG.read_text(encoding='utf-8'))
    if not config.get('password_hash') or not config.get('session_secret'):raise RuntimeError('Invalid admin.json. Run configure_admin.py on the host.')
    return config

def create_config(password):
    if len(password)<16:raise ValueError('Use a unique password of at least 16 characters.')
    CONFIG.parent.mkdir(parents=True,exist_ok=True)
    config={'admin_id':ADMIN_ID,'display_name':ADMIN_NAME,'password_hash':generate_password_hash(password),'session_secret':secrets.token_hex(48)}
    with CONFIG.open('x',encoding='utf-8') as stream:json.dump(config,stream,indent=2)
    try:CONFIG.chmod(0o600)
    except OSError:pass
    return config

def verify(password):
    config=load_config()
    return bool(config and check_password_hash(config['password_hash'],password))
