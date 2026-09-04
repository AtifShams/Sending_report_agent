# Oracle Patient Report Email Agent

This agent runs both Oracle queries, creates one Excel workbook, and sends the workbook through Microsoft Graph.

The workbook contains these sheets:

- Expired Patients
- Admitted Over 5 Days

The sender is the signed-in Microsoft 365 account used during Outlook authentication.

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
- Microsoft Entra application client ID and tenant ID
- recipient email addresses

## Microsoft 365 Email Settings

The agent authenticates with Microsoft Entra ID using the Microsoft Graph `Mail.Send` permission. Set `OUTLOOK_INTERACTIVE=true` or pass `--interactive` to use browser sign-in; otherwise, the agent uses device-code authentication when no cached token exists.

The app registration must allow public client flows and have delegated `Mail.Send` permission with consent granted.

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
