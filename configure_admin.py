import getpass
from admin_auth import CONFIG,create_config
if CONFIG.exists():
    raise SystemExit(f'Administrator is already configured at {CONFIG}. Keep this file private. To reset the password, stop the service, back up and move this file aside, then run setup again.')
print('Set up cancellation access for Pradeep Varma. Do not share this password with employees.')
password=getpass.getpass('New administrator password (16+ characters): ')
if password!=getpass.getpass('Confirm password: '):raise SystemExit('Passwords did not match.')
try:create_config(password)
except ValueError as error:raise SystemExit(str(error))
print('Administrator configured. Start the dashboard and use Pradeep admin sign-in.')
