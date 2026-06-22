import argparse
import logging
import mimetypes
import os
import re
import smtplib
import ssl
from dataclasses import dataclass
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from typing import Iterable

try:
    from openpyxl import load_workbook
except ImportError:  # pragma: no cover
    load_workbook = None


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_RECIPIENT = "sminde@algoanalytics.com"
SOP_DIR = BASE_DIR / "sop_attachments"
LOG_DIR = BASE_DIR / "logs"
SUPPORTED_SOP_EXTENSIONS = (".pdf", ".docx", ".doc")
BLOCKED_SENDER_EMAILS = {"srakshitha@algoanalytics.com"}


@dataclass(frozen=True)
class Drill:
    unit: str
    name: str
    source_file: Path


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


def unit_name_from_file(path: Path) -> str:
    stem = path.stem.replace("_", " ").replace("-", " ")
    match = re.search(r"unit\s*([ivx]+|\d+)", stem, flags=re.IGNORECASE)
    if match:
        return f"Unit {match.group(1).upper()}"
    return stem


def discover_unit_files(patterns: Iterable[str]) -> list[Path]:
    files: list[Path] = []
    for pattern in patterns:
        for path in BASE_DIR.glob(pattern.strip()):
            if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"}:
                files.append(path)
    return sorted(set(files))


def cell_is_yes(value: object) -> bool:
    return isinstance(value, str) and value.strip().lower() in {"yes", "y"}


def read_excel_drills(path: Path, run_date: date) -> list[Drill]:
    if load_workbook is None:
        raise RuntimeError("openpyxl is required to read Excel files. Install it with: python -m pip install openpyxl")

    workbook = load_workbook(path, data_only=True)
    drills: list[Drill] = []
    unit = unit_name_from_file(path)

    for sheet in workbook.worksheets:
        month_columns: list[tuple[int, datetime]] = []
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, datetime) and cell.value.month == run_date.month:
                    month_columns.append((cell.column, cell.value))
            if month_columns:
                break

        if not month_columns:
            continue

        exact_year_columns = [(column, value) for column, value in month_columns if value.year == run_date.year]
        columns_to_check = exact_year_columns or month_columns

        for row in range(1, sheet.max_row + 1):
            row_type = sheet.cell(row, 4).value
            drill_name = sheet.cell(row, 3).value
            if not isinstance(row_type, str) or row_type.strip().lower() != "plan":
                continue
            if not drill_name:
                continue

            if any(cell_is_yes(sheet.cell(row, column).value) for column, _ in columns_to_check):
                drills.append(Drill(unit=unit, name=str(drill_name).strip(), source_file=path))

    return drills


def read_monthly_drills(path: Path, run_date: date) -> list[Drill]:
    return read_excel_drills(path, run_date)


def find_sop(drill_name: str) -> Path | None:
    if not SOP_DIR.exists():
        return None

    for extension in SUPPORTED_SOP_EXTENSIONS:
        sop = SOP_DIR / f"{drill_name}{extension}"
        if sop.is_file():
            return sop

    return None


def build_message(sender: str, recipients: list[str], run_date: date, drills: list[Drill]) -> EmailMessage:
    month_label = run_date.strftime("%B %Y")
    message = EmailMessage()
    message["From"] = sender
    message["To"] = ", ".join(recipients)
    message["Subject"] = f"Mock Drill Plan for {month_label}"

    lines = [
        "Dear Team,",
        "",
        f"Please find below the planned mock drill(s) for {month_label}.",
        "",
    ]

    missing_sops: list[str] = []
    for index, drill in enumerate(drills, start=1):
        sop = find_sop(drill.name)
        lines.append(f"{index}. {drill.unit}: {drill.name}")
        if sop:
            lines.append(f"   SOP attached: {sop.name}")
        else:
            lines.append("   SOP attachment: not found")
            missing_sops.append(f"{drill.unit}: {drill.name}")

    if missing_sops:
        lines.extend(
            [
                "",
                "Note: SOP attachment was not found for:",
                *[f"- {item}" for item in missing_sops],
            ]
        )

    lines.extend(["", "Regards,", "EHS Automation"])
    message.set_content("\n".join(lines))

    attached_paths: set[Path] = set()
    for drill in drills:
        sop = find_sop(drill.name)
        if not sop or sop in attached_paths:
            continue
        content_type, _ = mimetypes.guess_type(sop.name)
        maintype, subtype = (content_type or "application/octet-stream").split("/", 1)
        message.add_attachment(
            sop.read_bytes(),
            maintype=maintype,
            subtype=subtype,
            filename=sop.name,
        )
        attached_paths.add(sop)

    return message


def send_email(message: EmailMessage) -> None:
    smtp_server = os.environ.get("SMTP_HOST", "sharadaindustries.mithiskyconnect.com")
    smtp_port = int(os.environ.get("SMTP_PORT", "465"))
    smtp_user = os.environ.get("SMTP_USER") or message["From"]
    smtp_password = os.environ.get("SMTP_PASSWORD")
    use_ssl = os.environ.get("SMTP_USE_SSL", "true").strip().lower() in {"1", "true", "yes", "y"}
    use_tls = os.environ.get("SMTP_USE_TLS", "false").strip().lower() in {"1", "true", "yes", "y"}

    sender = message["From"]
    recipients = [email.strip() for email in message["To"].split(",") if email.strip()]

    if sender.lower() in BLOCKED_SENDER_EMAILS or smtp_user.lower() in BLOCKED_SENDER_EMAILS:
        raise RuntimeError(f"{sender} is blocked as a sender. Use alerts@sharadaindustries.com.")
    if not recipients:
        raise RuntimeError("No email recipient found.")
    if not smtp_password:
        raise RuntimeError("Set SMTP_PASSWORD in .env before sending email.")

    context = ssl.create_default_context()
    context.minimum_version = ssl.TLSVersion.TLSv1_2

    try:
        logging.info("Connecting to SMTP server %s:%s", smtp_server, smtp_port)

        if use_ssl:
            smtp_connection = smtplib.SMTP_SSL(smtp_server, smtp_port, context=context, timeout=30)
        else:
            smtp_connection = smtplib.SMTP(smtp_server, smtp_port, timeout=30)

        with smtp_connection as server:
            if use_tls and not use_ssl:
                server.starttls(context=context)
            server.login(smtp_user, smtp_password)
            server.sendmail(sender, recipients, message.as_string())

        logging.info("Email sent successfully")

    except Exception as e:
        logging.exception("Email sending failed")
        raise RuntimeError(f"Email sending failed: {e}")

def configure_logging() -> None:
    LOG_DIR.mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.FileHandler(LOG_DIR / "email_automation.log", encoding="utf-8"),
            logging.StreamHandler(),
        ],
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Send monthly mock drill email with SOP attachments.")
    parser.add_argument("--date", help="Run date in YYYY-MM-DD format. Defaults to today.")
    parser.add_argument("--force", action="store_true", help="Send even when the run date is not the 1st.")
    parser.add_argument("--dry-run", action="store_true", help="Print email preview without sending.")
    parser.add_argument("--recipient", action="append", help="Recipient email. Can be used multiple times.")
    parser.add_argument(
        "--unit-file",
        action="append",
        help="Specific unit schedule file to read. Can be used multiple times.",
    )
    return parser.parse_args()


def main() -> int:
    load_env_file(BASE_DIR / ".env")
    configure_logging()
    args = parse_args()
    run_date = datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else date.today()

    if run_date.day != 1 and not args.force:
        logging.info("Today is %s. No email sent because this runs only on the 1st.", run_date.isoformat())
        return 0

    if args.unit_file:
        unit_files = [Path(file).resolve() for file in args.unit_file]
    else:
        env_files = os.environ.get("UNIT_FILES")
        patterns = env_files.split(";") if env_files else ["Mock Drill Plan - Unit*.xlsx"]
        unit_files = discover_unit_files(patterns)

    if not unit_files:
        logging.warning("No unit schedule files found.")
        return 0

    drills: list[Drill] = []
    for unit_file in unit_files:
        monthly_drills = read_monthly_drills(unit_file, run_date)
        logging.info("Found %s drill(s) in %s.", len(monthly_drills), unit_file.name)
        drills.extend(monthly_drills)

    if not drills:
        logging.info("No drills planned for %s.", run_date.strftime("%B %Y"))
        return 0

    recipients = args.recipient or os.environ.get("EMAIL_RECIPIENTS", DEFAULT_RECIPIENT).split(";")
    recipients = [recipient.strip() for recipient in recipients if recipient.strip()]
    sender = os.environ.get("SMTP_FROM") or os.environ.get("SMTP_USER")
    if args.dry_run and not sender:
        sender = "ehs.automation@example.com"
    if not sender:
        raise RuntimeError("Set SMTP_FROM or SMTP_USER in .env before sending email.")

    message = build_message(sender, recipients, run_date, drills)

    if args.dry_run:
        print("DRY RUN - email not sent")
        print(f"To: {message['To']}")
        print(f"Subject: {message['Subject']}")
        print()
        print(message.get_body(preferencelist=("plain",)).get_content())
        attachment_count = len(list(message.iter_attachments()))
        print(f"Attachments: {attachment_count}")
        return 0

    send_email(message)
    logging.info("Email sent to %s for %s.", ", ".join(recipients), run_date.strftime("%B %Y"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
