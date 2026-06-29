from __future__ import annotations

import argparse
import os
import smtplib
import sys
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

EXPIRED_PATIENTS_SQL = """
SELECT Reg_No,
       MIDDLE_NAME,
       FIRST_NAME,
       LAST_NAME,
       DEATH_INFO_ENTRY_TIMESTAMP Death_DateTime
FROM MMILV1_060310.OP_REGISTRATION
WHERE DEATH_FLAG = 'Y'
  AND TRUNC(DEATH_INFO_ENTRY_TIMESTAMP) >= TRUNC(SYSDATE) - 1
  AND TRUNC(DEATH_INFO_ENTRY_TIMESTAMP) < TRUNC(SYSDATE)
"""

LONG_STAY_PATIENTS_SQL = """
SELECT a.ADMISSION_NO,
       a.ADMISSION_DT,
       a.REG_NO,
       r.FIRST_NAME Patient_Name,
       TRUNC(SYSDATE) - TRUNC(a.ADMISSION_DT) days
FROM MMILV1_060310.IP_ADMISSION a
LEFT JOIN MMILV1_060310.OP_REGISTRATION r ON a.REG_NO = r.REG_NO
WHERE TRUNC(a.ADMISSION_DT) > DATE '2026-06-01'
  AND a.DIS_TIMESTAMP IS NULL
  AND TRUNC(SYSDATE) - TRUNC(a.ADMISSION_DT) > 5
"""


@dataclass(frozen=True)
class SheetSpec:
    key: str
    name: str
    sql: str
    columns: tuple[tuple[str, str], ...]


SHEETS = (
    SheetSpec(
        key="expired",
        name="Expired Patients",
        sql=EXPIRED_PATIENTS_SQL,
        columns=(
            ("REG_NO", "Reg No"),
            ("MIDDLE_NAME", "Middle Name"),
            ("FIRST_NAME", "First Name"),
            ("LAST_NAME", "Last Name"),
            ("DEATH_DATETIME", "Death Date/Time"),
        ),
    ),
    SheetSpec(
        key="long_stay",
        name="Admitted Over 5 Days",
        sql=LONG_STAY_PATIENTS_SQL,
        columns=(
            ("ADMISSION_NO", "Admission No"),
            ("ADMISSION_DT", "Admission Date"),
            ("REG_NO", "Reg No"),
            ("PATIENT_NAME", "Patient Name"),
            ("DAYS", "Days"),
        ),
    ),
)


@dataclass(frozen=True)
class Settings:
    oracle_user: str | None
    oracle_password: str | None
    oracle_dsn: str | None
    oracle_client_lib_dir: str | None
    gmail_user: str | None
    gmail_app_password: str | None
    gmail_from: str | None
    recipients: tuple[str, ...]
    cc: tuple[str, ...]
    smtp_host: str
    smtp_port: int
    mail_subject: str
    mail_body: str
    output_dir: Path


def load_env_file(path: Path) -> None:
    if not path.exists():
        return

    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        os.environ.setdefault(key, value)


def env_text(name: str, default: str = "") -> str:
    return os.getenv(name, default).replace("\\n", "\n").strip()


def split_addresses(value: str | None) -> tuple[str, ...]:
    if not value:
        return ()
    return tuple(address.strip() for address in value.split(",") if address.strip())


def require_env(name: str) -> str:
    value = os.getenv(name, "").strip()
    if not value:
        raise RuntimeError(f"Missing required setting: {name}")
    return value


def load_settings(config_path: Path, skip_db: bool, skip_email: bool) -> Settings:
    load_env_file(config_path)

    script_dir = Path(__file__).resolve().parent
    output_dir = Path(os.getenv("REPORT_OUTPUT_DIR", script_dir / "reports"))
    if not output_dir.is_absolute():
        output_dir = script_dir / output_dir

    oracle_user = os.getenv("ORACLE_USER")
    oracle_password = os.getenv("ORACLE_PASSWORD")
    oracle_dsn = os.getenv("ORACLE_DSN")

    if not skip_db:
        oracle_user = require_env("ORACLE_USER")
        oracle_password = require_env("ORACLE_PASSWORD")
        oracle_dsn = require_env("ORACLE_DSN")

    gmail_user = os.getenv("GMAIL_USER")
    gmail_app_password = os.getenv("GMAIL_APP_PASSWORD")
    gmail_from = os.getenv("GMAIL_FROM") or gmail_user
    recipients = split_addresses(os.getenv("REPORT_RECIPIENTS"))
    cc = split_addresses(os.getenv("REPORT_CC"))

    if not skip_email:
        gmail_user = require_env("GMAIL_USER")
        gmail_app_password = require_env("GMAIL_APP_PASSWORD")
        gmail_from = os.getenv("GMAIL_FROM") or gmail_user
        recipients = split_addresses(require_env("REPORT_RECIPIENTS"))

    return Settings(
        oracle_user=oracle_user,
        oracle_password=oracle_password,
        oracle_dsn=oracle_dsn,
        oracle_client_lib_dir=os.getenv("ORACLE_CLIENT_LIB_DIR") or None,
        gmail_user=gmail_user,
        gmail_app_password=gmail_app_password,
        gmail_from=gmail_from,
        recipients=recipients,
        cc=cc,
        smtp_host=os.getenv("SMTP_HOST", "smtp.gmail.com"),
        smtp_port=int(os.getenv("SMTP_PORT", "465")),
        mail_subject=env_text("MAIL_SUBJECT", "Expired & Over Admitted Patient Report  - {run_date}"),
        mail_body=env_text(
            "MAIL_BODY",
            "Dear Team,\n\nPlease find attached the list of expired and admitted over 5 days patient report.\n\nRegards,\nAutomation Agent",
        ),
        output_dir=output_dir,
    )


def fetch_dataframe(connection, sql: str) -> pd.DataFrame:
    cursor = connection.cursor()
    try:
        cursor.execute(sql)
        columns = [column[0] for column in cursor.description]
        rows = cursor.fetchall()
        return pd.DataFrame.from_records(rows, columns=columns)
    finally:
        cursor.close()


def fetch_oracle_reports(settings: Settings) -> dict[str, pd.DataFrame]:
    try:
        import oracledb
    except ImportError as exc:
        raise RuntimeError(
            "The oracledb package is not installed. Run: python -m pip install -r requirements.txt"
        ) from exc

    if settings.oracle_client_lib_dir:
        oracledb.init_oracle_client(lib_dir=settings.oracle_client_lib_dir)

    connection = oracledb.connect(
        user=settings.oracle_user,
        password=settings.oracle_password,
        dsn=settings.oracle_dsn,
    )

    try:
        return {sheet.key: fetch_dataframe(connection, sheet.sql) for sheet in SHEETS}
    finally:
        connection.close()


def mock_reports() -> dict[str, pd.DataFrame]:
    yesterday = datetime.now() - timedelta(days=1)
    return {
        "expired": pd.DataFrame(
            [
                {
                    "REG_NO": "R-10001",
                    "MIDDLE_NAME": "A",
                    "FIRST_NAME": "Sample",
                    "LAST_NAME": "Patient",
                    "DEATH_DATETIME": yesterday.replace(hour=10, minute=15, second=0, microsecond=0),
                }
            ]
        ),
        "long_stay": pd.DataFrame(
            [
                {
                    "ADMISSION_NO": "A-90001",
                    "ADMISSION_DT": date.today() - timedelta(days=8),
                    "REG_NO": "R-20002",
                    "PATIENT_NAME": "Example Name",
                    "DAYS": 8,
                }
            ]
        ),
    }


def prepare_sheet_dataframe(frame: pd.DataFrame, spec: SheetSpec) -> pd.DataFrame:
    source_by_upper = {column.upper(): column for column in frame.columns}
    output = pd.DataFrame()

    for source_column, display_column in spec.columns:
        actual_column = source_by_upper.get(source_column.upper())
        output[display_column] = frame[actual_column] if actual_column else pd.Series(dtype="object")

    return output


def style_worksheet(worksheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin_gray = Side(style="thin", color="D9E2F3")
    border = Border(bottom=thin_gray)

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")
            if isinstance(cell.value, datetime):
                cell.number_format = "yyyy-mm-dd hh:mm:ss"
            elif isinstance(cell.value, date):
                cell.number_format = "yyyy-mm-dd"

    for column_cells in worksheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 35)


def create_excel_report(frames: dict[str, pd.DataFrame], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    run_date = datetime.now().strftime("%Y%m%d")
    report_path = output_dir / f"patient_report_{run_date}.xlsx"

    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        for spec in SHEETS:
            sheet_frame = prepare_sheet_dataframe(frames.get(spec.key, pd.DataFrame()), spec)
            sheet_frame.to_excel(writer, sheet_name=spec.name, index=False)
            style_worksheet(writer.sheets[spec.name])

    return report_path


def render_template(template: str) -> str:
    now = datetime.now()
    yesterday = now.date() - timedelta(days=1)
    return template.format(
        run_date=now.date().isoformat(),
        run_datetime=now.strftime("%Y-%m-%d %H:%M:%S"),
        previous_date=yesterday.isoformat(),
    )


def create_email(settings: Settings, report_path: Path) -> EmailMessage:
    message = EmailMessage()
    message["From"] = settings.gmail_from
    message["To"] = ", ".join(settings.recipients)
    if settings.cc:
        message["Cc"] = ", ".join(settings.cc)
    message["Subject"] = render_template(settings.mail_subject)
    message.set_content(render_template(settings.mail_body))

    message.add_attachment(
        report_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=report_path.name,
    )
    return message


def send_email(settings: Settings, report_path: Path) -> None:
    message = create_email(settings, report_path)
    with smtplib.SMTP_SSL(settings.smtp_host, settings.smtp_port, timeout=60) as smtp:
        smtp.login(settings.gmail_user, settings.gmail_app_password)
        smtp.send_message(message)


def summarize_counts(frames: dict[str, pd.DataFrame]) -> Iterable[str]:
    for spec in SHEETS:
        yield f"{spec.name}: {len(frames.get(spec.key, pd.DataFrame()))} rows"


def parse_args() -> argparse.Namespace:
    script_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Create and email the daily Oracle patient report.")
    parser.add_argument("--config", type=Path, default=script_dir / "config.env", help="Path to config.env")
    parser.add_argument("--skip-email", action="store_true", help="Create the workbook without sending email")
    parser.add_argument("--mock-data", action="store_true", help="Create a sample workbook without Oracle")
    parser.add_argument("--output-dir", type=Path, help="Override the report output folder")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    settings = load_settings(config_path=args.config, skip_db=args.mock_data, skip_email=args.skip_email)
    output_dir = args.output_dir or settings.output_dir

    frames = mock_reports() if args.mock_data else fetch_oracle_reports(settings)
    report_path = create_excel_report(frames, output_dir)

    for line in summarize_counts(frames):
        print(line)
    print(f"Created workbook: {report_path}")

    if args.skip_email:
        print("Email skipped.")
    else:
        send_email(settings, report_path)
        print(f"Email sent to: {', '.join(settings.recipients)}")

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
