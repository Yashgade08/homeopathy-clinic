"""Appointment validation, booking workflow, and WhatsApp link builders."""

from __future__ import annotations

import hashlib
import re
import secrets
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote

import pandas as pd

import config
import database

EXCEL_COLUMNS: List[str] = [
    "Appointment ID",
    "Booking Timestamp",
    "Patient Name",
    "Age",
    "Gender",
    "Mobile Number",
    "Email",
    "Health Concern",
    "Appointment Date",
    "Appointment Time",
    "Visit Type",
    "Additional Notes",
    "Appointment Status",
]

_EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")
_INDIAN_MOBILE_RE = re.compile(r"^[6-9]\d{9}$")
_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z\s.'\-]{1,99}$")


def generate_appointment_id(booking_date: Optional[date] = None) -> str:
    """Generate a unique human-readable appointment request ID."""
    stamp = (booking_date or date.today()).strftime("%Y%m%d")
    suffix = secrets.token_hex(3).upper()
    return f"DMG-{stamp}-{suffix}"


def normalize_indian_mobile(raw_mobile: str) -> str:
    """Normalize an Indian phone input to a 10-digit mobile string if possible."""
    digits = re.sub(r"\D", "", raw_mobile or "")
    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[2:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    return digits


def is_valid_indian_mobile(raw_mobile: str) -> bool:
    """Return True if input corresponds to a valid 10-digit Indian mobile number."""
    return bool(_INDIAN_MOBILE_RE.match(normalize_indian_mobile(raw_mobile)))


def is_valid_email(email: str) -> bool:
    """Validate optional email address."""
    cleaned = (email or "").strip()
    if not cleaned:
        return True
    return len(cleaned) <= 254 and bool(_EMAIL_RE.match(cleaned))


def compute_submission_hash(
    patient_name: str,
    mobile_number: str,
    appointment_date: str,
    appointment_time: str,
    health_concern: str,
) -> str:
    """Build a deterministic SHA-256 fingerprint to prevent duplicate submissions."""
    canonical = "|".join(
        [
            re.sub(r"\s+", " ", (patient_name or "").strip().lower()),
            normalize_indian_mobile(mobile_number),
            (appointment_date or "").strip(),
            (appointment_time or "").strip().lower(),
            (health_concern or "").strip().lower(),
        ]
    )
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


def validate_appointment_input(payload: Dict[str, Any]) -> Tuple[List[str], Dict[str, Any]]:
    """Validate raw appointment form values.

    Returns (errors, cleaned_data).
    """
    errors: List[str] = []

    patient_name = re.sub(r"\s+", " ", str(payload.get("patient_name", "")).strip())
    if not patient_name:
        errors.append("Patient full name is required.")
    elif not _NAME_RE.match(patient_name):
        errors.append(
            "Please enter a valid patient name (letters, spaces, apostrophes, dots, or hyphens only; 2–100 characters)."
        )

    age_raw = payload.get("age")
    age_val: Optional[int] = None
    if age_raw is None or str(age_raw).strip() == "":
        errors.append("Patient age is required.")
    else:
        try:
            age_val = int(age_raw)
            if age_val < 0 or age_val > 120:
                errors.append("Please enter a reasonable age between 0 and 120 years (use 0 for infants under 1 year).")
        except (TypeError, ValueError):
            errors.append("Age must be a whole number.")

    gender = str(payload.get("gender", "")).strip()
    if gender not in config.GENDER_OPTIONS:
        errors.append("Please select a valid gender option.")

    raw_mobile = str(payload.get("mobile_number", "")).strip()
    normalized_mobile = normalize_indian_mobile(raw_mobile)
    if not raw_mobile:
        errors.append("Mobile number is required.")
    elif not _INDIAN_MOBILE_RE.match(normalized_mobile):
        errors.append(
            "Please enter a valid 10-digit Indian mobile number (starting with 6, 7, 8, or 9; optional +91 prefix allowed)."
        )

    email = str(payload.get("email", "")).strip()
    if not is_valid_email(email):
        errors.append("Please enter a valid email address or leave the field blank.")

    health_concern = str(payload.get("health_concern", "")).strip()
    if not health_concern:
        errors.append("Please select the health concern or reason for visit.")

    appt_date_raw = payload.get("appointment_date")
    appt_date: Optional[date] = None
    if isinstance(appt_date_raw, date):
        appt_date = appt_date_raw
    elif isinstance(appt_date_raw, str) and appt_date_raw.strip():
        try:
            appt_date = date.fromisoformat(appt_date_raw.strip())
        except ValueError:
            appt_date = None

    if appt_date is None:
        errors.append("Please select a valid preferred appointment date.")
    elif appt_date < date.today():
        errors.append("Preferred appointment date cannot be in the past.")

    appointment_time = str(payload.get("appointment_time", "")).strip()
    if not appointment_time:
        errors.append("Please select a preferred appointment time window.")

    visit_type = str(payload.get("visit_type", "")).strip()
    if visit_type not in config.VISIT_TYPES:
        errors.append("Please specify whether this is a First Visit or Follow-up.")

    additional_notes = str(payload.get("additional_notes", "")).strip()
    if len(additional_notes) > 500:
        errors.append("Additional notes must be 500 characters or fewer.")

    privacy_consent = bool(payload.get("privacy_consent", False))
    if not privacy_consent:
        errors.append("Please confirm the privacy notice consent before submitting your request.")

    cleaned = {
        "patient_name": patient_name,
        "age": age_val if age_val is not None else 0,
        "gender": gender,
        "mobile_number": normalized_mobile,
        "email": email,
        "health_concern": health_concern,
        "appointment_date": appt_date.isoformat() if appt_date else "",
        "appointment_time": appointment_time,
        "visit_type": visit_type,
        "additional_notes": additional_notes,
        "privacy_consent": privacy_consent,
    }
    return errors, cleaned


def create_booking_request(
    payload: Dict[str, Any],
    db_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Validate and permanently store a new appointment booking request."""
    errors, cleaned = validate_appointment_input(payload)
    if errors:
        return {
            "success": False,
            "error_type": "validation",
            "errors": errors,
            "appointment": None,
        }

    submission_hash = compute_submission_hash(
        cleaned["patient_name"],
        cleaned["mobile_number"],
        cleaned["appointment_date"],
        cleaned["appointment_time"],
        cleaned["health_concern"],
    )

    existing = database.find_active_by_hash(submission_hash, db_path=db_path)
    if existing:
        return {
            "success": False,
            "error_type": "duplicate",
            "errors": [
                (
                    f"An active booking request ({existing['appointment_id']}) with the "
                    "same patient name, mobile number, concern, date, and preferred time "
                    "already exists. Please contact the clinic if you need to modify it."
                )
            ],
            "appointment": existing,
        }

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    # Retry once or twice in the extremely unlikely event of an ID collision.
    for _ in range(3):
        appointment_id = generate_appointment_id()
        record = {
            **cleaned,
            "appointment_id": appointment_id,
            "booking_timestamp": now_str,
            "status": "Pending",
            "submission_hash": submission_hash,
        }
        inserted, reason = database.insert_appointment(record, db_path=db_path)
        if inserted:
            return {
                "success": True,
                "error_type": None,
                "errors": [],
                "appointment": record,
            }
        if reason == "duplicate_request":
            existing_after = database.find_active_by_hash(submission_hash, db_path=db_path)
            return {
                "success": False,
                "error_type": "duplicate",
                "errors": [
                    "A matching active booking request has already been received. "
                    "Duplicate submission prevented."
                ],
                "appointment": existing_after,
            }

    return {
        "success": False,
        "error_type": "system",
        "errors": ["Could not save the booking request due to a temporary conflict. Please try again."],
        "appointment": None,
    }


def rows_to_dataframe(rows: List[Dict[str, Any]]) -> pd.DataFrame:
    """Convert raw SQLite appointment rows into a clean display DataFrame."""
    if not rows:
        return pd.DataFrame(columns=EXCEL_COLUMNS)

    formatted = [
        {
            "Appointment ID": row.get("appointment_id", ""),
            "Booking Timestamp": row.get("booking_timestamp", ""),
            "Patient Name": row.get("patient_name", ""),
            "Age": int(row.get("age", 0)),
            "Gender": row.get("gender", ""),
            "Mobile Number": str(row.get("mobile_number", "")),
            "Email": row.get("email", "") or "",
            "Health Concern": row.get("health_concern", ""),
            "Appointment Date": row.get("appointment_date", ""),
            "Appointment Time": row.get("appointment_time", ""),
            "Visit Type": row.get("visit_type", ""),
            "Additional Notes": row.get("additional_notes", "") or "",
            "Appointment Status": row.get("status", "Pending"),
        }
        for row in rows
    ]
    return pd.DataFrame(formatted, columns=EXCEL_COLUMNS)


def get_appointments_dataframe(
    search: str = "",
    status: str = "All",
    exact_date: Optional[str] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    db_path: Optional[Path] = None,
) -> pd.DataFrame:
    """Fetch filtered appointments directly as a formatted Pandas DataFrame."""
    rows = database.fetch_appointments(
        search=search,
        status=status,
        exact_date=exact_date,
        date_from=date_from,
        date_to=date_to,
        db_path=db_path,
    )
    return rows_to_dataframe(rows)


def build_whatsapp_booking_message(record: Dict[str, Any]) -> str:
    """Compose a polite WhatsApp message referencing a booking request."""
    return (
        f"Hello {config.CLINIC_NAME},\n\n"
        f"I have submitted an appointment request with the following details:\n"
        f"- Request ID: {record.get('appointment_id', '')}\n"
        f"- Patient Name: {record.get('patient_name', '')}\n"
        f"- Preferred Date: {record.get('appointment_date', '')}\n"
        f"- Preferred Time: {record.get('appointment_time', '')}\n"
        f"- Visit Type: {record.get('visit_type', '')}\n"
        f"- Concern: {record.get('health_concern', '')}\n\n"
        f"Please let me know once the slot is confirmed. Thank you."
    )


def build_whatsapp_url(message: str = "") -> str:
    """Build a WhatsApp URL using configured clinic digits when available."""
    digits = re.sub(r"\D", "", config.WHATSAPP_NUMBER_DIGITS or "")
    encoded = quote(message.strip()) if message else ""
    if digits:
        return f"https://wa.me/{digits}?text={encoded}" if encoded else f"https://wa.me/{digits}"
    return f"https://wa.me/?text={encoded}" if encoded else "https://wa.me/"


def format_display_date(iso_date: str) -> str:
    """Format YYYY-MM-DD as a warm readable date like '25 Dec 2026'."""
    try:
        return date.fromisoformat(iso_date).strftime("%d %b %Y")
    except (TypeError, ValueError):
        return iso_date or ""
