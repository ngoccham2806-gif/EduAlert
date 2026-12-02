# EduAlert

EduAlert is a teacher-facing early-warning website for reviewing attendance and midterm-score data by course. The Flask website reads Excel files, applies the project's illustrative risk rules, stores confirmed uploads and email history in SQLite, and supports reviewing or exporting analyzed results.

Risk rules are decision-support examples, not official conclusions about a student's ability or circumstances:

- Attendance: 0–1 absences is safe, 2 is yellow, and 3 or more is red.
- Midterm score: below 3 indicates retake risk, 3 to below 5 indicates exam-ban risk, and 5 or more is safe.
- A student violating both attendance and score criteria is counted once as **Cảnh báo nghiêm trọng**.

## Requirements

- Python 3.10 or later.
- Windows PowerShell or another terminal.
- Packages in `requirements.txt`.

The test workbook uses fictional names and reserved test email addresses. Automated tests use a mock SMTP server and never connect to a real email server.

## Install on Windows

Open PowerShell in the project directory:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Gunicorn is included only for non-Windows installs because it is the production
WSGI server used by Render. Local Windows development continues to use Flask's
development server as shown below.

If PowerShell prevents environment activation, run Python through the environment directly:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Configure teacher login

For one teacher account, set credentials in the same PowerShell window used to start the site:

```powershell
$env:EDUALERT_SECRET_KEY = "replace-with-a-long-random-secret"
$env:EDUALERT_TEACHER_EMAIL = "teacher@tc.gmail.com"
$env:EDUALERT_TEACHER_NAME = "Đặng Chúc An"
$env:EDUALERT_TEACHER_PASSWORD = "choose-a-strong-password"
.\.venv\Scripts\python.exe .\web_app.py
```

Sign in using the configured email address and EduAlert password. The email is the unique account/data-isolation key; the display name is only shown in the interface. SMTP sender configuration is separate and is entered on **Cài đặt tài khoản**. Never put passwords in source code.

For multiple teacher accounts, the optional `EDUALERT_TEACHER_ACCOUNTS` environment variable accepts a JSON email-to-password mapping. An account may instead use an object with `password` and `name` values:

```powershell
$env:EDUALERT_SECRET_KEY = "replace-with-a-long-random-secret"
$env:EDUALERT_TEACHER_ACCOUNTS = '{"teacher-a@tc.gmail.com":{"password":"strong-password-a","name":"Giảng viên A"},"teacher-b@tc.gmail.com":{"password":"strong-password-b","name":"Giảng viên B"}}'
.\.venv\Scripts\python.exe .\web_app.py
```

Choose a long, unique secret key and keep credentials out of source control and screenshots. The built-in Flask development server is intended for local development and classroom demonstrations, not public production hosting. Do not enable debug mode on an exposed network.

Open <http://127.0.0.1:5000> and sign in with the configured teacher account. The application creates the `instance` directory and its SQLite files automatically:

- `instance/edualert_data.sqlite3` stores validated Excel upload snapshots.
- `instance/email_history.sqlite3` stores email delivery attempts.

Both databases contain a `teacher_id` on each record and queries are scoped to the logged-in account. Keep the `instance` directory backed up; do not delete it if you want to retain history. `sinh_vien.json` is not used as the website database and is not modified by the website.

## Use the website

1. Sign in, open **Tải dữ liệu Excel**, upload an `.xlsx` or `.xlsm` workbook, select its sheet, map the six required columns, and confirm the valid data.
2. Open **Phân tích sinh viên** or **Danh sách cảnh báo**. Choose a course, optionally select an earlier upload, search by student ID/name, filter status, or open a student ID for its detail page.
3. Use **Lịch sử tải Excel** to reopen a previously confirmed upload. The Dashboard summarizes the latest analyzed upload for each of your courses; selecting a course and upload lets you inspect older results.
4. Use **Xuất Excel** to download warning students matching the current search, course, upload, and status filters.
5. To send real mail, first ask your institution for its SMTP host, port, and approved STARTTLS credentials. Configure these on **Cài đặt tài khoản**, review the recipient list and each message on **Gửi email cảnh báo**, and explicitly confirm sending. Students with a safe status and addresses under `.invalid` are excluded. SMTP credentials remain in server memory for the active session and are cleared at logout or process shutdown.
6. Open **Lịch sử gửi email** to review sent, failed, and in-progress attempts. A deliberate selection is required to resend a message for the same student, course, and alert period.

The website counts email attempts, including explicit resends, in its success/failure Dashboard totals.

## Test workbook and automated checks

`tests/fixtures/edualert_test_cases.xlsx` has two sheets:

- **Valid scenarios** contains safe, yellow, red, retake-risk, exam-ban-risk, combined serious-risk, and boundary cases.
- **Invalid scenarios** contains a missing email, invalid absence values, invalid/out-of-range scores, and duplicate IDs.

Run the test suite from the project directory:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

The integration test substitutes a mock SMTP server. It verifies successful and failed mock deliveries and SQLite history without sending real messages.

## Prepare a Render deployment

The Render Blueprint is in `render.yaml`. It targets the Flask instance
`web_app:app`, runs Gunicorn with one worker, and mounts a 1 GB persistent disk
at `/var/data` for both SQLite databases. A persistent disk requires a paid
Render web-service plan and incurs service and storage charges; review current
Render pricing before creating the service.

To deploy manually:

1. Make a private GitHub repository and check that no real student workbook,
   exported report, database, `.env`, or credential is tracked. `.gitignore`
   excludes these files, but it does not remove anything already committed.
   The test workbook is fictional and explicitly allowed.
2. Push only reviewed application code and the fictional test fixture. Do not
   push `instance/`, `sinh_vien.json`, real Excel files, or SQLite files.
3. In Render, choose **New → Blueprint** and select the repository containing
   `render.yaml`. Review the paid `starter` service and persistent-disk costs
   before confirming creation.
4. Enter `EDUALERT_TEACHER_EMAIL` and `EDUALERT_TEACHER_PASSWORD` when prompted.
   Render generates `EDUALERT_SECRET_KEY`; keep all secret values in Render's
   environment settings, not in Git. The display name is configured in the
   Blueprint as `Đặng Chúc An`.
5. After reviewing the settings, manually create/deploy the Blueprint. The
   health check uses `/login`. Open the resulting `onrender.com` URL and test
   login and Excel processing with the fictional workbook before using student
   data.

The app already supports `EDUALERT_DATA_DB` and
`EDUALERT_EMAIL_HISTORY_DB`; the Blueprint points both files to the persistent
disk. Keep one service instance and one Gunicorn worker for this version:
temporary Excel previews and SMTP settings are stored in process memory, and
SQLite is not intended for concurrent multi-instance deployment. Persistent
disks preserve files across restarts and deploys, but do not replace backups.
The databases currently use SQLite-specific code. Moving to PostgreSQL would
require an application/database-layer migration; setting only a
`DATABASE_URL` is not sufficient.

### SMTP on Render

The existing SMTP integration remains unchanged and still uses STARTTLS. SMTP
credentials are entered through the website and held in process memory; they
are not included in the Blueprint and must be configured again after a process
restart. Confirm that Render and the institution's SMTP server permit outbound
connections on the institution-approved host and port before relying on mail
delivery. Do not use real student addresses for the first check: use a
controlled test mailbox, review the recipient list, and explicitly confirm
sending. If direct SMTP egress is unavailable, use an institution-approved
email delivery API in a separately reviewed change rather than weakening
security or silently changing the existing SMTP behavior.

## Run the website test fixture manually

Upload the workbook in the browser. Choose **Valid scenarios** and map its columns to inspect classification, or choose **Invalid scenarios** to see validation errors. The invalid sheet is intentionally rejected and is not saved as an analyzed batch.

## Troubleshooting

- **Login page says credentials are not configured:** set the login environment variables in the same PowerShell session and restart the website.
- **Excel upload reports missing/invalid fields:** use the invalid sheet only to verify error reporting; use **Valid scenarios** to continue analysis.
- **No previous course data appears:** ensure the upload reached the successful confirmation step; an upload is persisted only after all mapped rows pass validation.
- **Email authentication fails:** verify the institution-approved SMTP host, port, STARTTLS support, sender domain, and application password. Use tests for software behavior; do not test against real student addresses.
