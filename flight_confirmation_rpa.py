#!/usr/bin/env python3
"""TravelTech Solutions flight-booking confirmation automation.

This optimized implementation replaces the supplied platform-neutral RPA
pseudocode. It validates Excel data, produces timestamped output, sends secure
HTML confirmation emails (or performs a safe dry run), and records detailed
transaction-level exceptions without exposing credentials.
"""

from __future__ import annotations

import argparse
import html
import json
import logging
import os
import re
import smtplib
import ssl
import sys
import time
import uuid
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


REQUIRED_COLUMNS = (
    "BookingReference",
    "PassengerName",
    "Email",
    "FlightNumber",
    "DepartureDate",
    "Origin",
    "Destination",
    "BookingStatus",
    "TotalAmount",
    "Currency",
)
EMAIL_PATTERN = re.compile(r"^[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}$", re.IGNORECASE)
SUPPORTED_STATUSES = {"CONFIRMED", "PENDING", "CANCELLED", "CANCELED"}
CONFIRMED_STATUS = "CONFIRMED"


class ConfigurationError(RuntimeError):
    """Raised when required configuration is missing or inconsistent."""


class DataValidationError(ValueError):
    """Raised when the input workbook structure is invalid."""


@dataclass
class BookingRecord:
    source_row: int
    booking_reference: str
    passenger_name: str
    email: str
    flight_number: str
    departure_date: datetime
    origin: str
    destination: str
    booking_status: str
    total_amount: Decimal
    currency: str
    email_delivery_status: str = "Not attempted"


@dataclass
class RowException:
    source_row: int
    booking_reference: str
    errors: list[str] = field(default_factory=list)


@dataclass
class RunMetrics:
    rows_read: int = 0
    valid_records: int = 0
    invalid_records: int = 0
    duplicate_records: int = 0
    confirmations_eligible: int = 0
    emails_sent: int = 0
    emails_dry_run: int = 0
    email_failures: int = 0
    total_confirmed_amount: Decimal = Decimal("0.00")


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Process and confirm flight bookings.")
    parser.add_argument(
        "--config",
        default="traveltech_rpa_config.json",
        help="Path to the JSON configuration file.",
    )
    return parser.parse_args()


def load_config(config_path: Path) -> dict[str, Any]:
    if not config_path.is_file():
        raise ConfigurationError(f"Configuration file not found: {config_path}")
    try:
        config = json.loads(config_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ConfigurationError(f"Invalid JSON in configuration: {exc}") from exc

    for key in ("input_workbook", "input_sheet", "output_directory", "smtp", "email"):
        if key not in config:
            raise ConfigurationError(f"Missing configuration key: {key}")

    config["_base_directory"] = str(config_path.resolve().parent)
    return config


def resolve_path(base_directory: Path, configured_path: str) -> Path:
    path = Path(configured_path)
    return path if path.is_absolute() else (base_directory / path).resolve()


def configure_logging(log_directory: Path, run_id: str) -> tuple[logging.LoggerAdapter, Path]:
    log_directory.mkdir(parents=True, exist_ok=True)
    log_path = log_directory / f"flight_confirmation_{datetime.now():%Y%m%d_%H%M%S}.log"

    logger = logging.getLogger("traveltech.flight_confirmation")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)s | run_id=%(run_id)s | %(message)s"
    )

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(formatter)
    logger.addHandler(stream_handler)

    return logging.LoggerAdapter(logger, {"run_id": run_id}), log_path


def clean_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def safe_excel_text(value: str) -> str:
    """Prevent untrusted text from being interpreted as an Excel formula."""
    return f"'{value}" if value.startswith(("=", "+", "-", "@")) else value


def parse_departure_date(value: Any) -> datetime:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    text_value = clean_text(value)
    for pattern in ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%m/%d/%Y %H:%M", "%m/%d/%Y"):
        try:
            return datetime.strptime(text_value, pattern)
        except ValueError:
            continue
    raise ValueError("DepartureDate must be a valid Excel date or supported date string")


def parse_amount(value: Any) -> Decimal:
    try:
        amount = Decimal(str(value).replace(",", "").replace("$", "").strip())
    except (InvalidOperation, AttributeError) as exc:
        raise ValueError("TotalAmount must be numeric") from exc
    if not amount.is_finite() or amount < 0:
        raise ValueError("TotalAmount must be a nonnegative finite number")
    return amount.quantize(Decimal("0.01"))


def read_records(
    workbook_path: Path,
    sheet_name: str,
    logger: logging.LoggerAdapter,
) -> tuple[list[dict[str, Any]], int]:
    if not workbook_path.is_file():
        raise DataValidationError(f"Input workbook not found: {workbook_path}")

    workbook = load_workbook(workbook_path, data_only=True, read_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise DataValidationError(
                f"Sheet '{sheet_name}' not found. Available sheets: {', '.join(workbook.sheetnames)}"
            )
        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(values_only=True)
        try:
            headers = [clean_text(value) for value in next(rows)]
        except StopIteration as exc:
            raise DataValidationError("Input worksheet is empty") from exc

        missing = [column for column in REQUIRED_COLUMNS if column not in headers]
        if missing:
            raise DataValidationError(f"Missing required columns: {', '.join(missing)}")

        header_index = {name: headers.index(name) for name in REQUIRED_COLUMNS}
        raw_records: list[dict[str, Any]] = []
        for source_row, row in enumerate(rows, start=2):
            if not any(value is not None and clean_text(value) for value in row):
                continue
            raw_records.append(
                {column: row[index] if index < len(row) else None for column, index in header_index.items()}
                | {"_source_row": source_row}
            )
        logger.info("Workbook read completed | rows=%d | sheet=%s", len(raw_records), sheet_name)
        return raw_records, len(raw_records)
    finally:
        workbook.close()


def validate_record(raw: dict[str, Any], seen_references: set[str]) -> tuple[BookingRecord | None, RowException | None, bool]:
    source_row = int(raw["_source_row"])
    booking_reference = clean_text(raw.get("BookingReference")).upper()
    errors: list[str] = []
    duplicate = False

    required_text = {
        "BookingReference": booking_reference,
        "PassengerName": clean_text(raw.get("PassengerName")),
        "Email": clean_text(raw.get("Email")),
        "FlightNumber": clean_text(raw.get("FlightNumber")).upper(),
        "Origin": clean_text(raw.get("Origin")).upper(),
        "Destination": clean_text(raw.get("Destination")).upper(),
        "BookingStatus": clean_text(raw.get("BookingStatus")).upper(),
        "Currency": clean_text(raw.get("Currency")).upper(),
    }
    for field_name, value in required_text.items():
        if not value:
            errors.append(f"{field_name} is required")

    if required_text["Email"] and not EMAIL_PATTERN.fullmatch(required_text["Email"]):
        errors.append("Email format is invalid")
    if required_text["BookingStatus"] and required_text["BookingStatus"] not in SUPPORTED_STATUSES:
        errors.append(f"BookingStatus must be one of {sorted(SUPPORTED_STATUSES)}")
    if booking_reference and booking_reference in seen_references:
        errors.append("Duplicate BookingReference")
        duplicate = True

    try:
        departure_date = parse_departure_date(raw.get("DepartureDate"))
    except ValueError as exc:
        errors.append(str(exc))
        departure_date = datetime.min

    try:
        total_amount = parse_amount(raw.get("TotalAmount"))
    except ValueError as exc:
        errors.append(str(exc))
        total_amount = Decimal("0.00")

    if errors:
        return None, RowException(source_row, booking_reference or "(missing)", errors), duplicate

    seen_references.add(booking_reference)
    return (
        BookingRecord(
            source_row=source_row,
            booking_reference=booking_reference,
            passenger_name=required_text["PassengerName"],
            email=required_text["Email"],
            flight_number=required_text["FlightNumber"],
            departure_date=departure_date,
            origin=required_text["Origin"],
            destination=required_text["Destination"],
            booking_status=required_text["BookingStatus"],
            total_amount=total_amount,
            currency=required_text["Currency"],
        ),
        None,
        False,
    )


def validate_records(raw_records: Iterable[dict[str, Any]]) -> tuple[list[BookingRecord], list[RowException], int]:
    valid: list[BookingRecord] = []
    exceptions: list[RowException] = []
    seen_references: set[str] = set()
    duplicate_count = 0

    for raw in raw_records:
        record, exception, duplicate = validate_record(raw, seen_references)
        duplicate_count += int(duplicate)
        if record:
            valid.append(record)
        elif exception:
            exceptions.append(exception)

    valid.sort(key=lambda item: item.total_amount, reverse=True)
    return valid, exceptions, duplicate_count


def build_email(record: BookingRecord, sender: str, subject_template: str) -> EmailMessage:
    message = EmailMessage()
    message["From"] = sender
    message["To"] = record.email
    message["Subject"] = subject_template.format(
        booking_reference=record.booking_reference,
        flight_number=record.flight_number,
        origin=record.origin,
        destination=record.destination,
        departure_date=record.departure_date.strftime("%Y-%m-%d"),
    )

    plain_body = (
        f"Hello {record.passenger_name},\n\n"
        f"Your booking {record.booking_reference} is confirmed.\n"
        f"Flight: {record.flight_number}\n"
        f"Route: {record.origin} to {record.destination}\n"
        f"Departure: {record.departure_date:%B %d, %Y at %I:%M %p}\n"
        f"Total: {record.currency} {record.total_amount:,.2f}\n\n"
        "Please review your itinerary before travel.\n\nTravelTech Solutions"
    )
    message.set_content(plain_body)

    safe = {name: html.escape(value) for name, value in {
        "passenger": record.passenger_name,
        "reference": record.booking_reference,
        "flight": record.flight_number,
        "origin": record.origin,
        "destination": record.destination,
        "currency": record.currency,
    }.items()}
    html_body = f"""
    <html><body style="font-family:Arial,sans-serif;color:#17223b">
      <h2 style="color:#1261a0">Flight booking confirmed</h2>
      <p>Hello {safe['passenger']},</p>
      <p>Your booking <strong>{safe['reference']}</strong> is confirmed.</p>
      <table cellpadding="6" cellspacing="0" style="border-collapse:collapse">
        <tr><td><strong>Flight</strong></td><td>{safe['flight']}</td></tr>
        <tr><td><strong>Route</strong></td><td>{safe['origin']} to {safe['destination']}</td></tr>
        <tr><td><strong>Departure</strong></td><td>{record.departure_date:%B %d, %Y at %I:%M %p}</td></tr>
        <tr><td><strong>Total</strong></td><td>{safe['currency']} {record.total_amount:,.2f}</td></tr>
      </table>
      <p>Please review your itinerary before travel.</p>
      <p>TravelTech Solutions</p>
    </body></html>
    """
    message.add_alternative(html_body, subtype="html")
    return message


def resolve_secret(env_name: str, dry_run: bool) -> str:
    value = os.environ.get(env_name, "").strip()
    if not value and not dry_run:
        raise ConfigurationError(f"Required environment variable is not set: {env_name}")
    return value


def send_message_with_retry(
    message: EmailMessage,
    smtp_config: dict[str, Any],
    dry_run: bool,
    logger: logging.LoggerAdapter,
) -> str:
    if dry_run:
        logger.info("DRY RUN | confirmation prepared | recipient=%s", message["To"])
        return "Dry run - prepared"

    host = resolve_secret(smtp_config["host_env"], dry_run)
    username = resolve_secret(smtp_config["username_env"], dry_run)
    password = resolve_secret(smtp_config["password_env"], dry_run)
    port = int(smtp_config.get("port", 587))
    timeout = int(smtp_config.get("timeout_seconds", 30))
    max_retries = max(1, int(smtp_config.get("max_retries", 3)))
    use_ssl = bool(smtp_config.get("use_ssl", False))
    starttls = bool(smtp_config.get("starttls", True))
    context = ssl.create_default_context()

    for attempt in range(1, max_retries + 1):
        try:
            if use_ssl:
                with smtplib.SMTP_SSL(host, port, timeout=timeout, context=context) as server:
                    server.login(username, password)
                    server.send_message(message)
            else:
                with smtplib.SMTP(host, port, timeout=timeout) as server:
                    server.ehlo()
                    if starttls:
                        server.starttls(context=context)
                        server.ehlo()
                    server.login(username, password)
                    server.send_message(message)
            logger.info("Confirmation sent | recipient=%s", message["To"])
            return "Sent"
        except (smtplib.SMTPException, OSError) as exc:
            logger.warning(
                "Email attempt failed | recipient=%s | attempt=%d/%d | error=%s",
                message["To"],
                attempt,
                max_retries,
                type(exc).__name__,
            )
            if attempt == max_retries:
                raise
            time.sleep(min(2 ** (attempt - 1), 8))
    raise RuntimeError("Unreachable retry state")


def add_cc_bcc(message: EmailMessage, email_config: dict[str, Any]) -> None:
    cc = [clean_text(value) for value in email_config.get("cc", []) if clean_text(value)]
    bcc = [clean_text(value) for value in email_config.get("bcc", []) if clean_text(value)]
    if cc:
        message["Cc"] = ", ".join(cc)
    if bcc:
        message["Bcc"] = ", ".join(bcc)


def write_output_workbook(
    records: list[BookingRecord],
    exceptions: list[RowException],
    metrics: RunMetrics,
    output_path: Path,
    run_id: str,
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    processed = workbook.active
    processed.title = "ProcessedBookings"
    headers = list(REQUIRED_COLUMNS) + ["EmailDeliveryStatus", "SourceRow"]
    processed.append(headers)
    for record in records:
        processed.append([
            safe_excel_text(record.booking_reference),
            safe_excel_text(record.passenger_name),
            safe_excel_text(record.email),
            safe_excel_text(record.flight_number),
            record.departure_date,
            safe_excel_text(record.origin),
            safe_excel_text(record.destination),
            record.booking_status,
            float(record.total_amount),
            record.currency,
            record.email_delivery_status,
            record.source_row,
        ])

    exception_sheet = workbook.create_sheet("Exceptions")
    exception_sheet.append(["SourceRow", "BookingReference", "ValidationErrors"])
    for exception in exceptions:
        exception_sheet.append([
            exception.source_row,
            safe_excel_text(exception.booking_reference),
            safe_excel_text("; ".join(exception.errors)),
        ])

    summary = workbook.create_sheet("RunSummary")
    summary.append(["Metric", "Value"])
    summary_rows = [
        ("Run ID", run_id),
        ("Completed At", datetime.now()),
        ("Rows Read", metrics.rows_read),
        ("Valid Records", metrics.valid_records),
        ("Invalid Records", metrics.invalid_records),
        ("Duplicate Records", metrics.duplicate_records),
        ("Confirmations Eligible", metrics.confirmations_eligible),
        ("Emails Sent", metrics.emails_sent),
        ("Emails Prepared in Dry Run", metrics.emails_dry_run),
        ("Email Failures", metrics.email_failures),
        ("Confirmed Booking Amount", float(metrics.total_confirmed_amount)),
    ]
    for row in summary_rows:
        summary.append(row)

    header_fill = PatternFill("solid", fgColor="1261A0")
    header_font = Font(color="FFFFFF", bold=True)
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        for column_cells in sheet.columns:
            max_length = min(max(len(str(cell.value or "")) for cell in column_cells) + 2, 45)
            sheet.column_dimensions[column_cells[0].column_letter].width = max(12, max_length)

    for cell in processed["E"][1:]:
        cell.number_format = "yyyy-mm-dd hh:mm"
    for cell in processed["I"][1:]:
        cell.number_format = '$#,##0.00'
    summary["B2"].number_format = "yyyy-mm-dd hh:mm:ss"
    summary["B12"].number_format = '$#,##0.00'

    workbook.save(output_path)


def execute(config: dict[str, Any]) -> tuple[Path, Path, RunMetrics]:
    run_id = str(uuid.uuid4())
    base_directory = Path(config["_base_directory"])
    output_directory = resolve_path(base_directory, config["output_directory"])
    logger, log_path = configure_logging(output_directory / "logs", run_id)
    logger.info("Flight confirmation automation started")

    workbook_path = resolve_path(base_directory, config["input_workbook"])
    dry_run = bool(config.get("dry_run", True))
    raw_records, rows_read = read_records(workbook_path, config["input_sheet"], logger)
    records, exceptions, duplicate_count = validate_records(raw_records)

    metrics = RunMetrics(
        rows_read=rows_read,
        valid_records=len(records),
        invalid_records=len(exceptions),
        duplicate_records=duplicate_count,
    )
    logger.info(
        "Validation completed | valid=%d | invalid=%d | duplicates=%d",
        metrics.valid_records,
        metrics.invalid_records,
        metrics.duplicate_records,
    )

    smtp_config = config["smtp"]
    email_config = config["email"]
    sender = resolve_secret(smtp_config["sender_env"], dry_run) or "dry-run@traveltech.example"
    subject_template = email_config.get(
        "subject_template",
        "Flight confirmation {booking_reference}: {origin} to {destination}",
    )

    for record in records:
        if record.booking_status != CONFIRMED_STATUS:
            record.email_delivery_status = f"Not sent - status {record.booking_status}"
            continue
        metrics.confirmations_eligible += 1
        metrics.total_confirmed_amount += record.total_amount
        message = build_email(record, sender, subject_template)
        add_cc_bcc(message, email_config)
        try:
            record.email_delivery_status = send_message_with_retry(
                message, smtp_config, dry_run, logger
            )
            if dry_run:
                metrics.emails_dry_run += 1
            else:
                metrics.emails_sent += 1
        except (smtplib.SMTPException, OSError) as exc:
            metrics.email_failures += 1
            record.email_delivery_status = f"Failed - {type(exc).__name__}"
            logger.exception(
                "Confirmation failed after retries | booking_reference=%s",
                record.booking_reference,
            )

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = output_directory / f"ProcessedFlightBookings_{timestamp}.xlsx"
    write_output_workbook(records, exceptions, metrics, output_path, run_id)
    logger.info(
        "Automation completed | output=%s | eligible=%d | sent=%d | dry_run=%d | failures=%d",
        output_path.name,
        metrics.confirmations_eligible,
        metrics.emails_sent,
        metrics.emails_dry_run,
        metrics.email_failures,
    )
    return output_path, log_path, metrics


def main() -> int:
    arguments = parse_arguments()
    try:
        config = load_config(Path(arguments.config))
        output_path, log_path, metrics = execute(config)
        print(f"Output workbook: {output_path}")
        print(f"Run log: {log_path}")
        print(
            f"Summary: {metrics.valid_records} valid, {metrics.invalid_records} invalid, "
            f"{metrics.confirmations_eligible} confirmation(s) eligible"
        )
        return 0 if metrics.email_failures == 0 else 1
    except (ConfigurationError, DataValidationError) as exc:
        print(f"Fatal configuration/data error: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:  # Last-resort boundary; full traceback is intentional here.
        logging.exception("Unexpected fatal error")
        print(f"Unexpected fatal error: {type(exc).__name__}", file=sys.stderr)
        return 3


if __name__ == "__main__":
    raise SystemExit(main())
