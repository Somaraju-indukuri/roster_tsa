# Cloud deployment — Excel storage and Pradeep administrator cancellation

This package is not deployed to a cloud account. The app uses Flask/Gunicorn and one writable Excel workbook. Docker Compose supplies a Caddy HTTPS proxy and persistent storage. Run a single app instance, with the supplied one worker and four threads; never run multiple replicas writing this workbook.

## Deploy
1. Upload this folder to a Linux VM with Docker and Docker Compose.
2. Point a hostname's DNS to the VM. Allow ports 80 and 443; restrict SSH administration to your admin network.
3. Copy `.env.example` to `.env`; set DOMAIN (hostname only), DASHBOARD_USERNAME and a unique DASHBOARD_PASSWORD (16+ characters). This is the shared employee access login, distinct from Pradeep's administrator password.
4. Run `docker compose build`.
5. Pradeep runs `docker compose run --rm dashboard python configure_admin.py` interactively to set his administrator password. It is stored as a hash in /data/admin.json on the persistent volume. Do not distribute that file or password.
6. If moving an existing Excel workbook, first stop the old service and copy its Time_Off.xlsx to the host. Run `docker compose create dashboard`, then `docker compose cp /PATH/TO/Time_Off.xlsx dashboard:/data/Time_Off.xlsx`, followed by `docker compose run --rm --user root dashboard chown 10001:10001 /data/Time_Off.xlsx`. Do not replace an existing workbook without a backup.
7. Run `docker compose up -d`; check `docker compose ps` and `docker compose logs --tail=100`. Caddy obtains a certificate after DNS resolves correctly. Visit https://YOUR-DOMAIN and use the shared employee login. Pradeep additionally signs in in the Time Off admin panel when cancellation is required.

## Persistent files
Keep /data/Time_Off.xlsx, /data/Time_Off.backup.xlsx and /data/admin.json. Do not run `docker compose down -v`, which deletes the named volumes. Back up the workbook by stopping the app (`docker compose stop dashboard`), then `docker compose cp dashboard:/data/Time_Off.xlsx ./Time_Off-backup.xlsx`, followed by `docker compose start dashboard`. Back up admin.json securely too. Upload future workbooks into rosters/ and refresh the dashboard; no rebuild is required. Approved holiday overrides go in holidays.csv. Do not expose roster or data folders via public static hosting.

## Other container platforms
Build with the Dockerfile; expose port 8080 via the platform's HTTPS endpoint and mount persistent writable storage at /data. Set DASHBOARD_USERNAME and DASHBOARD_PASSWORD as secrets. The image requires the shared access password. Run configure_admin.py in an interactive one-off job using the same volume BEFORE starting the app. ROSTER_ADMIN_CONFIG defaults to /data/admin.json in the image. Mount rosters/ at /app/rosters and holidays.csv at /app/holidays.csv for future updates, or set ROSTER_FOLDER / ROSTER_HOLIDAYS_FILE.

DASHBOARD_COOKIE_SECURE=1 is already set in Docker so admin cookies work over HTTPS only. Use the public HTTPS URL, not the localhost HTTP diagnostic port, for administrator sign-in. The health endpoint /healthz is intentionally unauthenticated and exposes no personal data. Shared employee access does not provide per-employee identity verification; Pradeep cancellation access uses a separate signed browser session and has a server-side permission check.
