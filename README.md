# Acxiom RC Support Roster — updated Excel edition (25 November 2026)

## Changes
- Bundles the six newly supplied workbooks, with schedules through 31 January 2027.
- Reads year from each sheet, independent roster blocks placed side by side, and standalone IST shift headings.
- Recorded time off on a National holiday removes that date from comp off eligibility. This applies to Annual leave, Sick leave, Comp off and Other time off. It updates the candidate list and estimated credits immediately; future holiday credits remain unearned until the holiday date. Cancelling a request restores the eligibility, subject to the roster.
- Cancellation is restricted to the password-authenticated Pradeep Varma administrator session. Choosing a name never grants cancellation access. Every successful cancellation is recorded in the workbook's Cancellation Audit sheet.
- Time off remains Excel-backed; no SQLite database is used by the running dashboard.

## Start locally on Windows
1. Extract into a NEW folder. Install Python 3.10+.
2. Open Command Prompt in that folder and run `python -m pip install -r requirements.txt`.
3. If you have an existing Time_Off.xlsx, stop the old dashboard and copy that workbook into this folder BEFORE starting. Keep your old backup. Do not copy the old roster folder: the six bundled files replace it.
4. Double-click start_windows.bat. On first use it asks you to create a unique administrator password (at least 16 characters). Pradeep must configure and keep this password; never share it with employees. The hashed password and session secret are stored in admin.json on the host. There is no default password.
5. Open http://127.0.0.1:8765. In Time Off, expand 'Pradeep Varma · Cancellation administrator', enter the password and sign in. Only that browser session sees the cancellation buttons. Sign out when finished; the session expires after 30 minutes.

To set up administrator access separately, run `python configure_admin.py` and restart the service. If setup is not completed, employees can submit requests but nobody can cancel them. For password reset, stop the service, back up and move admin.json aside, rerun setup and restart. Protect the server folder and backups: people with direct write access to the workbook can still change its contents outside the dashboard. This is an administrator credential for Pradeep, not organizational SSO identity verification.

## Excel storage and migration
Time_Off.xlsx is created on first data load if it does not exist. Its Requests columns stay compatible with the previous Excel edition. Preserve it and admin.json on upgrades. Close the workbook in Microsoft Excel while the dashboard runs, since Windows may lock it. Each write keeps Time_Off.backup.xlsx. Use one application instance/worker; do not run the old and new dashboard against the same workbook simultaneously.

For old SQLite requests, before first launch run `python migrate_sqlite_to_excel.py "C:\path\to\timeoff.sqlite3"`. It preserves the original database and refuses to overwrite an existing workbook.

Browser validation note: Python endpoint/regression tests and JavaScript syntax checks passed. A graphical browser was unavailable in the build environment; the Docker/cloud deployment has not been run against a live cloud account.

## Source coverage and gaps
The 2027 holiday calendar sheets are EMPTY. No 2027 holidays are invented: supply your approved calendar using the workbook calendar sheet or holidays.csv (date,name,type). The app displays a warning until a 2027 calendar is provided. The attached Command Center workbook contains July, August and October–January; it does not contain a September sheet. Only supplied schedules are shown.

The Problem Management December sheet contains IT Monitoring role rows also present in the IT Monitoring workbook. Those names remain in IT Monitoring and are deduplicated using the dedicated role source; they are not relabelled as Problem Management. The Tech Support Lead January sheet contains a Problem Management row also present in its dedicated workbook; it is deduplicated into Problem Management. No missing staffing is inferred. Review these source inconsistencies when confirming coverage.

Credits use past National-holiday WD dates, excluding all recorded time off on those dates; used/reserved Comp off is then deducted. H days never earn holiday credits. Floater holidays, opening balances, carry forward and attendance confirmation are not inferred. The balance panel uses the current IST calendar year; the candidate tab follows the selected reference year. No manager approval process is introduced.

## Sharing and cloud hosting
For LAN use run `python app.py --host 0.0.0.0 --port 8765`. Everyone uses one host so all requests share one workbook. Before exposing externally, use the Docker/HTTPS deployment described in DEPLOYMENT.md. Employees may still select their own resource name for submission; only cancellations require the separate administrator session. Default local access is unauthenticated viewing/submission; optional DASHBOARD_USERNAME and DASHBOARD_PASSWORD enable a shared access login.

## Future rosters
Place new compatible .xlsx files in rosters/ and click Refresh files. Use a year in the sheet name (for example January 27). Exact duplicate person/date/role entries are deduplicated; the dedicated role workbook takes precedence for repeated IT Monitoring, Problem Management and Tech Support Lead entries. Times follow the IST headings; the same live instant appears in IST and US Central.

## Verification
`python tests/test_dashboard.py` checks updated import years, rotated November blocks, holiday credit removal for all leave types, unauthorized cancellation rejection, authenticated cancellation and audit history, logout, overlap rejection, Excel export and persistence. It uses temporary workbooks and test-only credentials, not production data.
