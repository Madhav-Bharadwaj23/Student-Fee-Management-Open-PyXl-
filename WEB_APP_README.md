# FeeTrack — Student Fee Management Web App

A Flask web interface built around the workbook structure and fee-management rules from `Student Fee Project/mainfile.py`.

## Features
- Admin-only login (credentials supplied as environment variables)
- Student registration and directory search
- Academic-year fee structure and discount validation
- Partial fee payments with due validation
- Payment IDs and Excel receipt worksheets
- Fee status reports and Excel workbook download
- OpenPyXL workbook storage

## Run locally
```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
set ADMIN_PASSWORD=choose-a-strong-password
set SECRET_KEY=replace-with-a-long-random-secret
python app.py
```
Open http://127.0.0.1:5000/login. Default username is `admin`; set `ADMIN_USERNAME` to change it.

## Deploy
The included `render.yaml` configures a Render web service with a persistent disk mounted at `/var/data`. Persistent disks require a paid Render instance. Do not deploy real student/payment data on an ephemeral free filesystem.

Set strong `ADMIN_PASSWORD` and `SECRET_KEY` values in the service environment. Keep the workbook out of Git; `.gitignore` excludes Excel files and local instance data.

## Existing workbook
To migrate existing records, securely copy your own `Student_Fee_Management.xlsx` into the persistent data directory as `/var/data/Student_Fee_Management.xlsx`. Verify the workbook is the correct version and contains no unintended personal data before deployment.

## Security and scope
This is a college project application, not a certified financial or school ERP system. Use test data until you have reviewed access controls, backups, audit requirements, and applicable privacy obligations. The application has a single admin account and CSRF token checks on form submissions.
