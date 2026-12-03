FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 ROSTER_TIMEOFF_EXCEL=/data/Time_Off.xlsx ROSTER_ADMIN_CONFIG=/data/admin.json DASHBOARD_REQUIRE_LOGIN=1 DASHBOARD_COOKIE_SECURE=1
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt && useradd --uid 10001 --create-home dashboard && mkdir /data && chown dashboard:dashboard /data
COPY --chown=dashboard:dashboard app.py server.py admin_auth.py configure_admin.py index.html holidays.csv ./
COPY --chown=dashboard:dashboard rosters ./rosters
USER dashboard
EXPOSE 8080
CMD ["gunicorn", "--bind", "0.0.0.0:8080", "--workers", "1", "--threads", "4", "--timeout", "120", "--access-logfile", "-", "--error-logfile", "-", "app:app"]
