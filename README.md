# Oracle Patient Report Email Agent

This agent runs both Oracle queries, creates one Excel workbook, and sends the workbook through Gmail SMTP.

The workbook contains these sheets:

- Expired Patients
- Admitted Over 5 Days

The sender template is set to atifshams6767@gmail.com.

The second query uses Oracle date literal DATE '2026-06-01' instead of '01-jun-2026' so the report does not depend on Oracle language/date settings.

## Files

- patient_report_agent.py - the automation script
- requirements.txt - Python packages to install
- config.env.example - settings template
- run_agent.bat - simple Windows runner
- schedule_daily_task.ps1 - optional Windows daily schedule setup

## Setup

Open a terminal in this folder and run these commands:

    python -m venv .venv
    .\.venv\Scripts\python -m pip install -r requirements.txt
    copy config.env.example config.env
    notepad config.env

Fill in config.env with:

- Oracle username, password, and DSN
- Gmail App Password for atifshams6767@gmail.com
- recipient email addresses

## Gmail Email Settings

The default SMTP settings are:

    SMTP_HOST=smtp.gmail.com
    SMTP_PORT=465
    GMAIL_USER=atifshams6767@gmail.com
    GMAIL_FROM=atifshams6767@gmail.com

For GMAIL_APP_PASSWORD, use a Gmail App Password. Do not use your normal Gmail password. In Gmail, App Passwords usually require 2-Step Verification to be enabled first.

## Test Without Oracle Or Email

This creates a sample workbook and confirms the Excel generation works:

    .\.venv\Scripts\python patient_report_agent.py --mock-data --skip-email

## Test With Oracle But Without Email

    .\.venv\Scripts\python patient_report_agent.py --skip-email

## Run Fully

    .\.venv\Scripts\python patient_report_agent.py

## Schedule Daily On Windows

After setup succeeds, create a daily Windows scheduled task:

    powershell -ExecutionPolicy Bypass -File .\schedule_daily_task.ps1 -Time 07:30

You can change 07:30 to the time you want the report to run.

## Oracle DSN Examples

Common DSN examples:

    10.0.0.15:1521/HISDB
    server-name:1521/service_name
    (DESCRIPTION=(ADDRESS=(PROTOCOL=TCP)(HOST=10.0.0.15)(PORT=1521))(CONNECT_DATA=(SERVICE_NAME=HISDB)))

If thin mode does not work in your Oracle environment, install Oracle Instant Client and set ORACLE_CLIENT_LIB_DIR in config.env.
