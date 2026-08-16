
from pathlib import Path
import base64
import csv
import hashlib
import json
import os
import re
import secrets
import threading
from datetime import datetime

import cv2
import numpy as np
import fitz
# HANG FIX: removed DOM MutationObserver feedback loops from injected UI patches.
from flask import Flask, jsonify, render_template, request, send_file, abort, session, redirect, url_for
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright
from pyzbar.pyzbar import decode as pyzbar_decode
from werkzeug.utils import secure_filename
from jinja2 import TemplateNotFound


# ============================================================
# APP / PATHS
# ============================================================

BASE = Path(__file__).resolve().parent
APP_DATA = Path(os.getenv("APP_DATA", str(BASE / "data")))
USERS_FILE = APP_DATA / "users.json"

APP_DATA.mkdir(parents=True, exist_ok=True)

COMPANIES = {
    "MEPCO": {
        "url": os.getenv("MEPCO_BILL_URL", "https://bill.pitc.com.pk/mepcobill"),
        "phase": "single+three",
    },
    "IESCO": {
        "url": os.getenv("IESCO_BILL_URL", "https://bill.pitc.com.pk/iescobill"),
        "phase": "three",
    },
}

STATUS_OPTIONS = [
    "Not Fetched",
    "Pending",
    "Fetched",
    "Issue",
    "Re-fetch",
]

app = Flask(__name__)
app.secret_key = os.getenv(
    "SECRET_KEY",
    "change-this-secret-before-company-deployment",
)

lock = threading.Lock()


# ============================================================
# USER AUTHENTICATION
# ============================================================

def _load_users():
    if not USERS_FILE.exists():
        return {}
    try:
        data = json.loads(USERS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_users(users):
    USERS_FILE.write_text(
        json.dumps(users, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def _password_hash(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        str(password).encode("utf-8"),
        salt.encode("utf-8"),
        180_000,
    )
    return salt, digest.hex()


def _password_matches(password, stored):
    if not isinstance(stored, dict):
        return False

    salt = stored.get("salt", "")
    expected = stored.get("hash", "")

    if not salt or not expected:
        return False

    _, actual = _password_hash(password, salt)
    return secrets.compare_digest(actual, expected)


def normalize_username(value):
    return str(value or "").strip().lower()


def valid_username(value):
    return bool(
        re.fullmatch(
            r"[a-zA-Z0-9_.-]{3,32}",
            str(value or "").strip(),
        )
    )


def current_username():
    return session.get("username", "")


def user_root(username=None):
    username = normalize_username(
        username or current_username()
    )

    if not username:
        return None

    safe = secure_filename(username) or "user"
    root = APP_DATA / "users" / safe
    root.mkdir(parents=True, exist_ok=True)
    return root


def user_paths(username=None):
    root = user_root(username)

    if root is None:
        return None

    data = root / "data"
    bills = root / "fetched_bills"
    output = root / "output"

    data.mkdir(parents=True, exist_ok=True)
    bills.mkdir(parents=True, exist_ok=True)
    output.mkdir(parents=True, exist_ok=True)

    return {
        "root": root,
        "data": data,
        "bills": bills,
        "output": output,
        "master": data / "sites.csv",
        "state": data / "fetched_bills.json",
        "history": data / "bill_history.json",
    }


def login_user(username):
    session.clear()
    session["authenticated"] = True
    session["username"] = normalize_username(username)


def logout_user():
    session.clear()


# ============================================================
# DATA HELPERS
# ============================================================

def clean_ref(value):
    if value is None:
        return ""

    return (
        str(value)
        .split("/", 1)[0]
        .replace(" ", "")
        .strip()
    )


def money(value):
    try:
        return float(
            str(value or "")
            .replace(",", "")
            .replace("PKR ", "")
            .strip()
        )
    except Exception:
        return 0.0


def safe_number(value):
    try:
        text = str(value or "").replace(",", "").strip()

        if not text:
            return None

        return float(text)
    except Exception:
        return None


def format_number(value):
    number = safe_number(value)

    if number is None:
        return "N/A"

    return (
        int(number)
        if number.is_integer()
        else round(number, 2)
    )


def normalize_issue_day(value):
    """
    Store ONLY the recurring issuance day.

    Examples:
        26
        26 Jul 2026 -> 26
        26/07/2026 -> 26

    Month/year are intentionally discarded.
    """
    text = str(value or "").strip()

    if not text:
        return ""

    if re.fullmatch(r"\d{1,2}", text):
        day = int(text)
        return str(day) if 1 <= day <= 31 else ""

    patterns = [
        r"^(\d{1,2})[/-]\d{1,2}[/-]\d{2,4}$",
        r"^(\d{1,2})\s+[A-Za-z]{3,9}\s+\d{2,4}$",
        r"^(\d{1,2})[/-][A-Za-z]{3,9}[/-]\d{2,4}$",
    ]

    for pattern in patterns:
        match = re.match(pattern, text, re.I)

        if match:
            day = int(match.group(1))
            return str(day) if 1 <= day <= 31 else ""

    match = re.match(r"^(\d{1,2})", text)

    if match:
        day = int(match.group(1))
        return str(day) if 1 <= day <= 31 else ""

    return ""


def _ensure_user_files(username=None):
    paths = user_paths(username)

    if paths is None:
        return None

    # IMPORTANT: initialize files directly here.
    # Do NOT call save_sites/save_bills/save_history from this function,
    # because those functions call _ensure_user_files() themselves and
    # would recurse indefinitely.
    if not paths["master"].exists() or paths["master"].stat().st_size <= 100:
        seed = BASE / "data" / "sites.csv"
        if seed.exists() and seed.stat().st_size > 100:
            paths["master"].write_bytes(seed.read_bytes())
        else:
            paths["master"].write_text(
                "company,site_name,reference_number,issue_date,issue_day,location,expected_fetch_day,status\n",
                encoding="utf-8",
            )

    if not paths["state"].exists():
        paths["state"].write_text("[]", encoding="utf-8")

    if not paths["history"].exists():
        paths["history"].write_text("[]", encoding="utf-8")

    return paths


def load_sites(username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return []

    try:
        with paths["master"].open(
            encoding="utf-8-sig",
            newline="",
        ) as file:
            rows = []
            reader = csv.DictReader(file)

            for row in reader:
                ref = clean_ref(
                    row.get("reference_number")
                )

                if not ref:
                    continue

                issue_date = (
                    row.get("issue_date")
                    or row.get("issue_day")
                    or ""
                ).strip()

                issue_day = normalize_issue_day(
                    row.get("issue_day")
                    or issue_date
                    or row.get("expected_fetch_day")
                    or ""
                )

                status = (
                    row.get("status")
                    or "Not Fetched"
                ).strip()

                if status == "Issue / Re-fetch":
                    status = "Issue"

                if status not in STATUS_OPTIONS:
                    status = "Not Fetched"

                company = (
                    row.get("company")
                    or "MEPCO"
                ).upper().strip()

                if company not in COMPANIES:
                    company = "MEPCO"

                rows.append({
                    "company": company,
                    "site_name": (
                        row.get("site_name")
                        or ""
                    ).strip(),
                    "reference_number": ref,
                    "issue_date": issue_date or issue_day,
                    "issue_day": issue_day,
                    "location": (
                        row.get("location")
                        or ""
                    ).strip(),
                    "expected_fetch_day": (
                        row.get("expected_fetch_day")
                        or issue_day
                    ).strip(),
                    "status": status,
                })

            return rows

    except Exception:
        return []


def save_sites(rows, username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return

    fields = [
        "company",
        "site_name",
        "reference_number",
        "issue_date",
        "issue_day",
        "location",
        "expected_fetch_day",
        "status",
    ]

    with paths["master"].open(
        "w",
        encoding="utf-8",
        newline="",
    ) as file:
        writer = csv.DictWriter(
            file,
            fieldnames=fields,
        )
        writer.writeheader()

        for row in rows:
            issue_date = (
                row.get("issue_date")
                or row.get("issue_day")
                or ""
            ).strip()

            issue_day = normalize_issue_day(
                row.get("issue_day")
                or issue_date
                or row.get("expected_fetch_day")
                or ""
            )

            data = dict(row)
            data["issue_day"] = issue_day
            data["issue_date"] = issue_date or issue_day
            data["expected_fetch_day"] = (
                data.get("expected_fetch_day")
                or issue_day
            )
            data["status"] = (
                data.get("status")
                or "Not Fetched"
            )

            writer.writerow({
                key: data.get(key, "")
                for key in fields
            })


def load_bills(username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return []

    try:
        data = json.loads(
            paths["state"].read_text(
                encoding="utf-8"
            )
        )

        return data if isinstance(data, list) else []

    except Exception:
        return []


def save_bills(rows, username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return

    paths["state"].write_text(
        json.dumps(
            rows,
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )


def load_history(username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return []

    try:
        data = json.loads(
            paths["history"].read_text(
                encoding="utf-8"
            )
        )

        return data if isinstance(data, list) else []

    except Exception:
        return []


def save_history(rows, username=None):
    paths = _ensure_user_files(username)

    if paths is None:
        return

    paths["history"].write_text(
        json.dumps(
            rows,
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )


def add_history(bill, username=None):
    username = username or current_username()

    rows = load_history(username)

    key = (
        clean_ref(
            bill.get("reference_number")
        ),
        str(
            bill.get("bill_month", "")
        ).strip(),
        str(
            bill.get("issue_date", "")
        ).strip(),
    )

    if not any(
        (
            clean_ref(
                row.get("reference_number")
            ),
            str(
                row.get("bill_month", "")
            ).strip(),
            str(
                row.get("issue_date", "")
            ).strip(),
        ) == key
        for row in rows
    ):
        rows.append(dict(bill))
        save_history(
            rows,
            username,
        )


# ============================================================
# ONE-TIME LEGACY DATA MIGRATION
# ============================================================

def _migrate_existing_local_data():
    """
    Preserve the old single-user build.

    Existing global files are copied into the legacy "admin" account
    on the first run of this account-enabled build.

    New employee accounts still start completely empty.
    """
    users = _load_users()

    legacy_username = normalize_username(
        os.getenv(
            "LEGACY_USERNAME",
            "admin",
        )
    )

    legacy_password = os.getenv(
        "APP_PASSWORD",
        "admin123",
    )

    changed = False

    if legacy_username not in users:
        salt, password_hash = _password_hash(
            legacy_password
        )

        users[legacy_username] = {
            "salt": salt,
            "hash": password_hash,
            "created_at": datetime.now().isoformat(
                timespec="seconds"
            ),
            "migrated_legacy_data": True,
        }

        changed = True

    if changed:
        _save_users(users)

    target = user_paths(
        legacy_username
    )

    if target is None:
        return

    old_files = {
        "master": APP_DATA / "sites.csv",
        "state": APP_DATA / "fetched_bills.json",
        "history": APP_DATA / "bill_history.json",
    }

    for key, source in old_files.items():
        destination = target[key]

        if source.exists() and not destination.exists():
            try:
                destination.write_bytes(
                    source.read_bytes()
                )
            except Exception:
                pass


_migrate_existing_local_data()


# ============================================================
# QR / TAX EXTRACTION
# ============================================================

def taxes(qr_text):
    if not qr_text:
        return "", ""

    patterns = [
        r"-----\s*TAXES\s*=.*?"
        r"(?=-----\s*(?:TAXES\s+ON\s+FPA|FPA\s+DETAILS)|\Z)",

        r"TAXES\s*=.*?"
        r"(?=TAXES\s+ON\s+FPA|FPA\s+DETAILS|$)",
    ]

    section = ""

    for pattern in patterns:
        match = re.search(
            pattern,
            qr_text,
            re.S | re.I,
        )

        if match:
            section = match.group(0)
            break

    if not section:
        return "", ""

    gst = re.search(
        r"\bGST\s*:\s*"
        r"([0-9]+(?:\.[0-9]+)?)",
        section,
        re.I,
    )

    itax = re.search(
        r"\bITAX\s*:\s*"
        r"([0-9]+(?:\.[0-9]+)?)",
        section,
        re.I,
    )

    return (
        gst.group(1) if gst else "",
        itax.group(1) if itax else "",
    )


def decode_qr(data_url):
    try:
        _, encoded = data_url.split(
            ",",
            1,
        )

        array = np.frombuffer(
            base64.b64decode(encoded),
            np.uint8,
        )

        image = cv2.imdecode(
            array,
            cv2.IMREAD_GRAYSCALE,
        )

    except Exception:
        return ""

    if image is None:
        return ""

    enlarged_cubic = cv2.resize(
        image,
        None,
        fx=4,
        fy=4,
        interpolation=cv2.INTER_CUBIC,
    )

    enlarged_nearest = cv2.resize(
        image,
        None,
        fx=4,
        fy=4,
        interpolation=cv2.INTER_NEAREST,
    )

    attempts = [
        image,
        enlarged_nearest,
        enlarged_cubic,
    ]

    try:
        _, otsu = cv2.threshold(
            enlarged_cubic,
            0,
            255,
            cv2.THRESH_BINARY + cv2.THRESH_OTSU,
        )
        attempts.append(otsu)
    except Exception:
        pass

    try:
        adaptive = cv2.adaptiveThreshold(
            enlarged_cubic,
            255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY,
            31,
            5,
        )
        attempts.append(adaptive)
    except Exception:
        pass

    detector = cv2.QRCodeDetector()

    for current in attempts:
        try:
            decoded, _, _ = (
                detector.detectAndDecode(
                    current
                )
            )

            if (
                decoded
                and "REF NO:" in decoded.upper()
            ):
                return decoded

        except Exception:
            pass

        try:
            for result in pyzbar_decode(
                current
            ):
                decoded = result.data.decode(
                    "utf-8",
                    errors="ignore",
                )

                if (
                    decoded
                    and "REF NO:" in decoded.upper()
                ):
                    return decoded

        except Exception:
            pass

    try:
        detected, points = detector.detect(
            enlarged_cubic
        )

        if detected and points is not None:
            decoded, _, _ = detector.decode(
                enlarged_cubic,
                points,
            )

            if (
                decoded
                and "REF NO:" in decoded.upper()
            ):
                return decoded

    except Exception:
        pass

    return ""


def _extract_iesco_qr_text(page):
    """
    IESCO's hidden QR payload is more reliable than decoding
    the visible canvas. MEPCO keeps the visible canvas path.
    """
    candidates = []

    try:
        box = page.locator(
            "#charges_qrcode_1"
        )

        if box.count():
            value = box.text_content(
                timeout=5000
            ) or ""

            if value.strip():
                candidates.append(value)

    except Exception:
        pass

    try:
        candidates.append(
            page.content()
        )
    except Exception:
        pass

    for raw in candidates:
        cleaned = re.sub(
            r"<[^>]+>",
            " ",
            raw or "",
        )

        cleaned = re.sub(
            r"&nbsp;",
            " ",
            cleaned,
            flags=re.I,
        )

        cleaned = re.sub(
            r"\s+",
            " ",
            cleaned,
        )

        match = re.search(
            r"-----\s*CONSUMER DETAILS\s*-----.*?"
            r"-----\s*BILL CALC\s*-----.*?"
            r"(?=-----\s*TAXES\s+ON\s+FPA|$)",
            cleaned,
            re.S | re.I,
        )

        if (
            match
            and re.search(
                r"\bGST\s*:\s*\d",
                match.group(0),
                re.I,
            )
        ):
            return match.group(0)

        match = re.search(
            r"-----\s*TAXES\s*=.*?"
            r"(?=-----\s*TAXES\s+ON\s+FPA|"
            r"-----\s*FPA\s+DETAILS|$)",
            cleaned,
            re.S | re.I,
        )

        if (
            match
            and re.search(
                r"\b(?:GST|ITAX)\s*:\s*\d",
                match.group(0),
                re.I,
            )
        ):
            return match.group(0)

    return ""


def _wait_for_bill_content(page, company):
    deadline = (
        datetime.now().timestamp()
        + 30
    )

    last_text = ""

    while (
        datetime.now().timestamp()
        < deadline
    ):
        try:
            last_text = page.locator(
                "body"
            ).inner_text(
                timeout=5000
            )
        except Exception:
            last_text = ""

        upper = last_text.upper()

        if (
            "REFERENCE NO" in upper
            or "REFERENCE NUMBER" in upper
            or "BILL MONTH" in upper
        ):
            return last_text

        page.wait_for_timeout(
            1000
        )

    return last_text


def _extract_first(patterns, text):
    if isinstance(patterns, str):
        patterns = [patterns]

    for pattern in patterns:
        match = re.search(
            pattern,
            text,
            re.S | re.I,
        )

        if match:
            return (
                match.group(1)
                .strip()
                .upper()
            )

    return ""


# ============================================================
# BILL FETCH
# ============================================================

def fetch_bill(ref, company):
    company = (
        company or "MEPCO"
    ).strip().upper()

    config = COMPANIES.get(company)

    if not config:
        raise RuntimeError(
            f"Unsupported company: {company}"
        )

    ref = clean_ref(ref)

    if not ref:
        raise RuntimeError(
            "Reference number is empty."
        )

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=True
        )

        page = browser.new_page(
            viewport={
                "width": 1440,
                "height": 1200,
            }
        )

        try:
            response = page.goto(
                config["url"],
                wait_until="domcontentloaded",
                timeout=60000,
            )

            if response is not None and response.status == 503:
                raise RuntimeError(
                    f"{company} / PITC returned HTTP 503. "
                    "The bill portal server is temporarily unavailable; "
                    "this is an external portal/server issue, not a dashboard issue."
                )

            search_box = page.locator(
                "#searchTextBox"
            )

            search_box.wait_for(
                state="visible",
                timeout=30000,
            )

            search_box.fill(ref)

            button = page.locator(
                "#btnSearch"
            )

            button.wait_for(
                state="visible",
                timeout=30000,
            )

            button.click()

            try:
                page.wait_for_load_state(
                    "domcontentloaded",
                    timeout=60000,
                )
            except Exception:
                pass

            page.wait_for_timeout(
                2500
            )

            text = _wait_for_bill_content(
                page,
                company,
            )

            upper_text = text.upper()

            # IMPORTANT:
            # Do not require /general or /industrial.
            # IESCO can successfully render the bill at a
            # different final URL.
            if not (
                "REFERENCE NO" in upper_text
                or "REFERENCE NUMBER" in upper_text
                or "BILL MONTH" in upper_text
            ):
                raise RuntimeError(
                    f"{company} bill page did not load. "
                    f"The portal opened but bill content "
                    f"was not detected. Current URL: "
                    f"{page.url}"
                )

            def rx(patterns):
                return _extract_first(
                    patterns,
                    text,
                )

            reference = clean_ref(
                rx([
                    r"REFERENCE\s+NO[^\n]*\n\s*(\d{10,})",
                    r"REFERENCE\s+NUMBER[^\n]*\n\s*(\d{10,})",
                    r"REFERENCE\s+NO\s*[:\-]?\s*(\d{10,})",
                ])
            ) or ref

            bill_month = rx([
                r"BILL\s+MONTH.*?"
                r"([A-Z]{3}\s+\d{2,4})"
                r"\s+READING\s+DATE",

                r"BILL\s+MONTH[^A-Z0-9]*"
                r"([A-Z]{3}\s+\d{2,4})",
            ])

            issue_date = rx([
                r"ISSUE\s+DATE.*?\n\s*"
                r"(\d{1,2}\s+[A-Z]{3}\s+\d{2,4})",

                r"ISSUE\s+DATE\s*[:\-]?\s*"
                r"(\d{1,2}[\-/][A-Z0-9]{2,9}[\-/]\d{2,4})",
            ])

            due_date = rx([
                r"DUE\s+DATE.*?\n\s*"
                r"(\d{1,2}\s+[A-Z]{3}\s+\d{2,4})",

                r"DUE\s+DATE\s*[:\-]?\s*"
                r"(\d{1,2}[\-/][A-Z0-9]{2,9}[\-/]\d{2,4})",
            ])

            units = rx([
                r"\bUNITS\s*\n\s*(\d+)",
                r"\bUNITS\s*[:\-]?\s*(\d+)",
            ])

            mdi = rx([
                r"\b(?:CURR\s*)?MDI\s*\n\s*"
                r"([0-9]+(?:\.[0-9]+)?)",

                r"\b(?:CURR\s*)?MDI\s*[:\-]?\s*"
                r"([0-9]+(?:\.[0-9]+)?)",
            ])

            kvarh = rx([
                r"\bKVARH\s*\n\s*"
                r"([0-9]+(?:\.[0-9]+)?)",

                r"\bKVARH\s*[:\-]?\s*"
                r"([0-9]+(?:\.[0-9]+)?)",
            ])

            payable_section = re.search(
                r"PAYABLE\s+WITHIN\s+DUE\s+DATE(.*?)"
                r"L\.?P\.?\s+SURCHARGE",
                text,
                re.S | re.I,
            )

            numbers = (
                re.findall(
                    r"(\d[\d,]*)",
                    payable_section.group(1),
                )
                if payable_section
                else []
            )

            payable = (
                numbers[-1]
                if numbers
                else ""
            )

            lp_section = re.search(
                r"L\.?P\.?\s+SURCHARGE.*?"
                r"PAYABLE\s+AFTER\s+DUE\s+DATE(.*?)"
                r"(?=BILL\s+MONTH)",
                text,
                re.S | re.I,
            )

            lp_values = []
            payable_dates = []

            if lp_section:
                for line in (
                    lp_section.group(1)
                    .splitlines()
                ):
                    value = line.strip()

                    if re.fullmatch(
                        r"\d[\d,]*",
                        value,
                    ):
                        lp_values.append(
                            value
                        )

                    date_match = re.match(
                        r"^(Till|After)\s+"
                        r"(\d{1,2}-[A-Z]{3}-\d{2,4})$",
                        value,
                        re.I,
                    )

                    if date_match:
                        payable_dates.append(
                            f"{date_match.group(1).title()} "
                            f"{date_match.group(2).upper()}"
                        )

            # ---------------- QR / TAXES ----------------

            qr_data = ""

            if company == "IESCO":
                qr_data = _extract_iesco_qr_text(
                    page
                )

            # Fallback for IESCO and primary path for MEPCO.
            if not qr_data:
                qr = page.locator(
                    "#charges_qrcode_1 canvas"
                )

                if qr.count() == 0:
                    raise RuntimeError(
                        f"{company} Charges QR was not found."
                    )

                try:
                    qr.wait_for(
                        state="attached",
                        timeout=30000,
                    )
                except Exception:
                    pass

                try:
                    qr_data_url = (
                        qr.first.evaluate(
                            "canvas => "
                            "canvas.toDataURL('image/png')"
                        )
                    )

                    qr_data = decode_qr(
                        qr_data_url
                    )

                except Exception:
                    qr_data = ""

            if not qr_data:
                raise RuntimeError(
                    f"{company} Charges QR was found, "
                    f"but its data could not be read."
                )

            gst, itax = taxes(
                qr_data
            )

            if not gst or not itax:
                raise RuntimeError(
                    f"{company} GST/ITAX not found "
                    f"in QR TAXES section."
                )

            filename = secure_filename(
                f"{company}_{reference}.pdf"
            )

            # Temporary PDF is written beside app.py.
            # It is moved immediately into the current
            # employee's private folder.
            temp_path = (
                BASE / filename
            )

            page.emulate_media(
                media="print"
            )

            page.pdf(
                path=str(temp_path),
                format="A4",
                print_background=True,
                margin={
                    "top": "8mm",
                    "right": "8mm",
                    "bottom": "8mm",
                    "left": "8mm",
                },
            )

            total_amount = (
                lp_values[3]
                if len(lp_values) > 3
                else ""
            )

            return {
                "company": company,
                "reference_number": reference,
                "bill_month": bill_month,
                "issue_date": issue_date,
                "due_date": due_date,
                "payable_within_due_date": (
                    payable.replace(",", "")
                ),
                "lp_surcharge_01": (
                    lp_values[0].replace(",", "")
                    if len(lp_values) > 0
                    else ""
                ),
                "lp_surcharge_02": (
                    lp_values[2].replace(",", "")
                    if len(lp_values) > 2
                    else ""
                ),
                "payable_after_due_date_01": (
                    payable_dates[0]
                    if len(payable_dates) > 0
                    else ""
                ),
                "payable_after_due_date_02": (
                    payable_dates[1]
                    if len(payable_dates) > 1
                    else ""
                ),
                "total_amount": (
                    total_amount.replace(
                        ",",
                        "",
                    )
                ),
                "units": units,
                "mdi": mdi,
                "kvarh": kvarh,
                "gst": gst,
                "itax": itax,
                "pdf_name": filename,
                "_temp_pdf": str(
                    temp_path
                ),
                "fetched_at": (
                    datetime.now().isoformat(
                        timespec="seconds"
                    )
                ),
                "status": "Fetched",
                "error": "",
            }

        finally:
            browser.close()



# ============================================================
# MASTER PITC FETCH
# ============================================================

MASTER_PITC_URL = os.getenv(
    "MASTER_PITC_URL",
    "https://bill.pitc.com.pk/pitc/url_access/",
)

MASTER_COMPANY_PATHS = {
    "mepcobill": "MEPCO",
    "iescobill": "IESCO",
    "fescobill": "FESCO",
    "pescobill": "PESCO",
    "lescobill": "LESCO",
    "gepcoBill": "GEPCO",
    "hescobill": "HESCO",
    "sepcoBill": "SEPCO",
    "qescobill": "QESCO",
    "tescobill": "TESCO",
}


def _master_company_from_page(page, text=""):
    url = str(getattr(page, "url", "") or "").lower()
    for path, company in MASTER_COMPANY_PATHS.items():
        if path.lower() in url:
            return company

    upper = str(text or "").upper()
    for company in (
        "MEPCO", "IESCO", "FESCO", "PESCO", "LESCO",
        "GEPCO", "HESCO", "SEPCO", "QESCO", "TESCO",
    ):
        if company in upper:
            return company
    return "PITC"


def _extract_master_qr_text(page):
    """Try PITC's common hidden QR payload and rendered canvas QR."""
    candidates = []

    # Some PITC bills expose the QR payload in the DOM.
    for selector in (
        "#charges_qrcode_1",
        "#charges_qrcode_1 canvas",
        "[id*='charges_qrcode']",
    ):
        try:
            locator = page.locator(selector)
            if locator.count():
                for index in range(min(locator.count(), 4)):
                    try:
                        value = locator.nth(index).text_content(timeout=3000) or ""
                        if value.strip():
                            candidates.append(value)
                    except Exception:
                        pass
        except Exception:
            pass

    # Keep the existing IESCO-specific hidden payload path as a fallback.
    try:
        iesco = _extract_iesco_qr_text(page)
        if iesco:
            candidates.insert(0, iesco)
    except Exception:
        pass

    for raw in candidates:
        cleaned = re.sub(r"<[^>]+>", " ", raw or "")
        cleaned = re.sub(r"&nbsp;", " ", cleaned, flags=re.I)
        cleaned = re.sub(r"\s+", " ", cleaned)
        if re.search(r"\bGST\s*:\s*\d", cleaned, re.I) or re.search(
            r"\bITAX\s*:\s*\d", cleaned, re.I
        ):
            return cleaned

    # Finally inspect every canvas on the bill and try QR decoding.
    try:
        canvases = page.locator("canvas")
        for index in range(min(canvases.count(), 12)):
            try:
                data_url = canvases.nth(index).evaluate(
                    "canvas => canvas.toDataURL('image/png')"
                )
                decoded = decode_qr(data_url)
                if decoded:
                    return decoded
            except Exception:
                pass
    except Exception:
        pass

    return ""


def fetch_master_bill(ref):
    """Fetch any PITC-supported bill using only the master URL + reference."""
    ref = clean_ref(ref)
    if not ref:
        raise RuntimeError("Reference number is empty.")

    target_url = MASTER_PITC_URL.rstrip("/") + "/" + ref

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        page = browser.new_page(
            viewport={"width": 1440, "height": 1200}
        )
        try:
            response = page.goto(
                target_url,
                wait_until="domcontentloaded",
                timeout=90000,
            )
            if response is not None and response.status >= 500:
                raise RuntimeError(
                    f"PITC master portal returned HTTP {response.status}. "
                    "The external bill portal is temporarily unavailable; "
                    "please try again later."
                )
            page.wait_for_timeout(2500)
            text = _wait_for_bill_content(page, "MASTER")
            upper = text.upper()

            if not (
                "REFERENCE NO" in upper
                or "REFERENCE NUMBER" in upper
                or "BILL MONTH" in upper
                or "CONSUMER DETAIL" in upper
            ):
                raise RuntimeError(
                    "Master PITC link opened, but bill content was not detected. "
                    f"Current URL: {page.url}"
                )

            def rx(patterns):
                return _extract_first(patterns, text)

            reference = clean_ref(rx([
                r"REFERENCE\s+NO[^\n]*\n\s*(\d{10,})",
                r"REFERENCE\s+NUMBER[^\n]*\n\s*(\d{10,})",
                r"REFERENCE\s+NO\s*[:\-]?\s*(\d{10,})",
            ])) or ref

            bill_month = rx([
                r"BILL\s+MONTH.*?([A-Z]{3}\s+\d{2,4})\s+READING\s+DATE",
                r"BILL\s+MONTH[^A-Z0-9]*([A-Z]{3}\s+\d{2,4})",
            ])

            issue_date = rx([
                r"ISSUE\s+DATE.*?\n\s*(\d{1,2}\s+[A-Z]{3}\s+\d{2,4})",
                r"ISSUE\s+DATE\s*[:\-]?\s*(\d{1,2}[\-/][A-Z0-9]{2,9}[\-/]\d{2,4})",
            ])

            due_date = rx([
                r"DUE\s+DATE.*?\n\s*(\d{1,2}\s+[A-Z]{3}\s+\d{2,4})",
                r"DUE\s+DATE\s*[:\-]?\s*(\d{1,2}[\-/][A-Z0-9]{2,9}[\-/]\d{2,4})",
            ])

            units = rx([
                r"\bUNITS\s*\n\s*(\d+)",
                r"\bUNITS\s*[:\-]?\s*(\d+)",
            ])

            payable_section = re.search(
                r"PAYABLE\s+WITHIN\s+DUE\s+DATE(.*?)L\.?P\.?\s+SURCHARGE",
                text,
                re.S | re.I,
            )
            payable_numbers = (
                re.findall(r"(\d[\d,]*)", payable_section.group(1))
                if payable_section
                else []
            )
            payable = payable_numbers[-1] if payable_numbers else ""

            lp_section = re.search(
                r"L\.?P\.?\s+SURCHARGE.*?PAYABLE\s+AFTER\s+DUE\s+DATE(.*?)"
                r"(?=BILL\s+MONTH|$)",
                text,
                re.S | re.I,
            )
            lp_values = []
            payable_dates = []
            if lp_section:
                for line in lp_section.group(1).splitlines():
                    value = line.strip()
                    if re.fullmatch(r"\d[\d,]*", value):
                        lp_values.append(value)
                    date_match = re.match(
                        r"^(Till|After)\s+(\d{1,2}-[A-Z]{3}-\d{2,4})$",
                        value,
                        re.I,
                    )
                    if date_match:
                        payable_dates.append(
                            f"{date_match.group(1).title()} {date_match.group(2).upper()}"
                        )

            company = _master_company_from_page(page, text)

            qr_data = _extract_master_qr_text(page)
            gst, itax = taxes(qr_data)

            # The master fetch must still save the bill if QR decoding is unavailable;
            # GST/ITAX remain blank rather than blocking the complete PDF fetch.
            filename = secure_filename(
                f"MASTER_{company}_{reference}.pdf"
            )
            temp_path = BASE / filename

            page.emulate_media(media="print")
            page.pdf(
                path=str(temp_path),
                format="A4",
                print_background=True,
                margin={
                    "top": "8mm",
                    "right": "8mm",
                    "bottom": "8mm",
                    "left": "8mm",
                },
            )

            return {
                "company": company,
                "source": "MASTER PITC",
                "reference_number": reference,
                "bill_month": bill_month,
                "issue_date": issue_date,
                "due_date": due_date,
                "payable_within_due_date": payable.replace(",", ""),
                "lp_surcharge_01": lp_values[0].replace(",", "") if len(lp_values) > 0 else "",
                "lp_surcharge_02": lp_values[2].replace(",", "") if len(lp_values) > 2 else "",
                "payable_after_due_date_01": payable_dates[0] if len(payable_dates) > 0 else "",
                "payable_after_due_date_02": payable_dates[1] if len(payable_dates) > 1 else "",
                "total_amount": lp_values[3].replace(",", "") if len(lp_values) > 3 else "",
                "units": units,
                "gst": gst,
                "itax": itax,
                "pdf_name": filename,
                "_temp_pdf": str(temp_path),
                "fetched_at": datetime.now().isoformat(timespec="seconds"),
                "status": "Fetched",
                "error": "" if gst and itax else "GST/ITAX QR data was not decoded; PDF was still fetched.",
            }
        finally:
            browser.close()


def move_fetched_pdf_to_user(
    bill,
    username=None,
):
    username = (
        username or current_username()
    )

    paths = user_paths(
        username
    )

    temp_path = Path(
        bill.get("_temp_pdf", "")
    )

    filename = secure_filename(
        bill.get("pdf_name", "")
    )

    if not filename:
        return

    destination = (
        paths["bills"] / filename
    )

    try:
        if temp_path.exists():
            if destination.exists():
                destination.unlink()

            temp_path.replace(
                destination
            )

    finally:
        bill.pop(
            "_temp_pdf",
            None,
        )


# ============================================================
# COMPARISON / STATS
# ============================================================

def bill_sort_key(bill):
    issue = str(
        bill.get("issue_date", "")
    ).strip()

    for fmt in (
        "%d %b %y",
        "%d %b %Y",
        "%d-%b-%y",
        "%d-%b-%Y",
    ):
        try:
            return datetime.strptime(
                issue,
                fmt,
            )
        except Exception:
            pass

    month = str(
        bill.get("bill_month", "")
    ).strip()

    for fmt in (
        "%b %y",
        "%b %Y",
    ):
        try:
            return datetime.strptime(
                month,
                fmt,
            )
        except Exception:
            pass

    return datetime.min


def company_filtered_history(
    company="ALL",
    username=None,
):
    """
    Return ONLY fetched bills belonging to the requested company.

    Older history records may not have a company field. In that case the
    company is resolved from the current user's Sites table by reference
    number. We never default an unknown record to MEPCO, because that can
    mix IESCO data into MEPCO statistics.
    """
    company = (company or "ALL").upper().strip()
    if company not in {"ALL", *COMPANIES.keys()}:
        return []

    username = username or current_username()

    site_company = {}
    for site in load_sites(username):
        ref = clean_ref(site.get("reference_number"))
        comp = str(site.get("company") or "").upper().strip()
        if ref and comp in COMPANIES:
            site_company[ref] = comp

    records = [dict(row) for row in load_history(username)]
    current = [dict(row) for row in load_bills(username)]

    existing_keys = {
        (
            clean_ref(row.get("reference_number")),
            str(row.get("bill_month", "")).strip(),
            str(row.get("issue_date", "")).strip(),
        )
        for row in records
    }

    for bill in current:
        key = (
            clean_ref(bill.get("reference_number")),
            str(bill.get("bill_month", "")).strip(),
            str(bill.get("issue_date", "")).strip(),
        )
        if key not in existing_keys:
            records.append(bill)
            existing_keys.add(key)

    filtered = []

    for row in records:
        if str(row.get("status") or "").strip() != "Fetched":
            continue

        ref = clean_ref(row.get("reference_number"))
        stored_company = str(row.get("company") or "").upper().strip()

        resolved_company = site_company.get(ref)
        if resolved_company not in COMPANIES:
            resolved_company = (
                stored_company
                if stored_company in COMPANIES
                else ""
            )

        # Unknown company is excluded rather than guessed as MEPCO.
        if not resolved_company:
            continue

        row["company"] = resolved_company

        if company == "ALL" or resolved_company == company:
            filtered.append(row)

    return filtered


def comparison_rows(records):
    grouped = {}

    for bill in records:
        ref = clean_ref(
            bill.get(
                "reference_number"
            )
        )

        if ref:
            grouped.setdefault(
                ref,
                [],
            ).append(
                dict(bill)
            )

    output = []

    for ref, history in grouped.items():
        history.sort(
            key=bill_sort_key
        )

        previous = None

        for current in history:
            current_units = safe_number(
                current.get("units")
            )

            current_amount = safe_number(
                current.get("total_amount")
            )

            if previous is None:
                previous_units = None
                previous_amount = None
                unit_difference = "N/A"
                amount_difference = "N/A"
                comparison_status = "First Bill"

            else:
                previous_units = safe_number(
                    previous.get("units")
                )

                previous_amount = safe_number(
                    previous.get(
                        "payable_within_due_date"
                    )
                )

                if (
                    current_units is None
                    or previous_units is None
                ):
                    unit_difference = "N/A"
                    comparison_status = (
                        "N/A - Missing Units"
                    )

                else:
                    unit_difference = (
                        current_units
                        - previous_units
                    )

                    if unit_difference > 50:
                        comparison_status = (
                            "RED - 50+ Extra Units"
                        )

                    elif unit_difference > 0:
                        comparison_status = (
                            "Extra Units < 50"
                        )

                    elif unit_difference < 0:
                        comparison_status = (
                            "Units Reduced"
                        )

                    else:
                        comparison_status = (
                            "No Unit Difference"
                        )

                if (
                    current_amount is None
                    or previous_amount is None
                ):
                    amount_difference = "N/A"

                else:
                    amount_difference = (
                        current_amount
                        - previous_amount
                    )

            output.append({
                "company": current.get(
                    "company",
                    "",
                ),
                "site_name": current.get(
                    "site_name",
                    "",
                ),
                "reference_number": ref,
                "bill_month": (
                    current.get(
                        "bill_month",
                        "",
                    )
                    or "N/A"
                ),
                "issue_date": (
                    current.get(
                        "issue_date",
                        "",
                    )
                    or "N/A"
                ),
                "previous_bill_month": (
                    previous.get(
                        "bill_month",
                        "",
                    )
                    if previous
                    else "N/A"
                ),
                "previous_units": format_number(
                    previous_units
                ),
                "current_units": format_number(
                    current_units
                ),
                "unit_difference": (
                    format_number(
                        unit_difference
                    )
                    if isinstance(
                        unit_difference,
                        (int, float),
                    )
                    else unit_difference
                ),
                "previous_amount": format_number(
                    previous_amount
                ),
                "current_amount": format_number(
                    current_amount
                ),
                "amount_difference": (
                    format_number(
                        amount_difference
                    )
                    if isinstance(
                        amount_difference,
                        (int, float),
                    )
                    else amount_difference
                ),
                "comparison_status": (
                    comparison_status
                ),
            })

            previous = current

    return output


def stats_payload(
    company="ALL",
    username=None,
):
    company = (
        company or "ALL"
    ).upper()

    bills = company_filtered_history(
        company,
        username,
    )

    by_month = {}
    by_site = {}
    by_company = {}

    for bill in bills:
        month = (
            bill.get(
                "bill_month"
            )
            or "Unknown"
        )

        site = (
            bill.get(
                "site_name"
            )
            or bill.get(
                "reference_number"
            )
        )

        comp = str(
            bill.get(
                "company",
                "MEPCO",
            )
        ).upper()

        by_month.setdefault(
            month,
            {
                "amount": 0,
                "units": 0,
                "count": 0,
            },
        )

        by_month[month][
            "amount"
        ] += money(
            bill.get(
                "payable_within_due_date"
            )
        )

        by_month[month][
            "units"
        ] += money(
            bill.get(
                "units"
            )
        )

        by_month[month][
            "count"
        ] += 1

        by_site.setdefault(
            site,
            {
                "amount": 0,
                "units": 0,
                "months": [],
                "company": comp,
            },
        )

        by_site[site][
            "amount"
        ] += money(
            bill.get(
                "payable_within_due_date"
            )
        )

        by_site[site][
            "units"
        ] += money(
            bill.get(
                "units"
            )
        )

        by_site[site][
            "months"
        ].append({
            "month": month,
            "amount": money(
                bill.get(
                    "payable_within_due_date"
                )
            ),
            "units": money(
                bill.get(
                    "units"
                )
            ),
        })

        by_company.setdefault(
            comp,
            {
                "count": 0,
                "amount": 0,
                "units": 0,
            },
        )

        by_company[comp][
            "count"
        ] += 1

        by_company[comp][
            "amount"
        ] += money(
            bill.get(
                "payable_within_due_date"
            )
        )

        by_company[comp][
            "units"
        ] += money(
            bill.get(
                "units"
            )
        )

    total_amount = sum(
        money(
            row.get(
                "payable_within_due_date"
            )
        )
        for row in bills
    )

    total_units = sum(
        money(
            row.get(
                "units"
            )
        )
        for row in bills
    )

    current_fetched = [
        row
        for row in load_bills(
            username
        )
        if row.get("status")
        == "Fetched"
        and (
            company == "ALL"
            or str(
                row.get(
                    "company",
                    "MEPCO",
                )
            ).upper()
            == company
        )
    ]

    return {
        "company": company,
        "fetched_count": len(bills),
        "ready_count": len(
            current_fetched
        ),
        "total_amount": total_amount,
        "total_units": total_units,
        "average_amount": (
            total_amount / len(bills)
            if bills
            else 0
        ),
        "monthly": by_month,
        "sites": by_site,
        "companies": by_company,
    }


# ============================================================
# ISSUANCE-DATE REMINDERS
# ============================================================

def issuance_reminders(username=None, company="ALL"):
    """Recurring monthly issuance-day reminders, optionally filtered by company."""
    company = (company or "ALL").upper().strip()
    if company not in {"ALL", *COMPANIES.keys()}:
        company = "ALL"

    rows = load_sites(username)
    grouped = {}

    for site in rows:
        site_company = str(site.get("company") or "MEPCO").upper().strip()
        if site_company not in COMPANIES:
            continue
        if company != "ALL" and site_company != company:
            continue

        day = normalize_issue_day(
            site.get("issue_day") or
            site.get("issue_date") or
            site.get("expected_fetch_day")
        )
        if not day:
            continue

        day_int = int(day)
        item = grouped.setdefault(day_int, {
            "day": day_int,
            "count": 0,
            "companies": {},
            "sites": [],
        })
        item["count"] += 1
        item["companies"][site_company] = item["companies"].get(site_company, 0) + 1
        item["sites"].append({
            "site_name": site.get("site_name", ""),
            "company": site_company,
            "reference_number": site.get("reference_number", ""),
            "status": site.get("status", "Not Fetched"),
            "issue_day": day_int,
        })

    return [grouped[key] for key in sorted(grouped)]


def today_issuance_reminder(username=None, company="ALL"):
    """Return today's expected bills plus the next upcoming reminder days."""
    company = (company or "ALL").upper().strip()
    if company not in {"ALL", *COMPANIES.keys()}:
        company = "ALL"
    today_day = datetime.now().day
    items = issuance_reminders(username, company)
    today = next((item for item in items if item.get("day") == today_day), None)
    upcoming = [item for item in items if item.get("day", 0) > today_day][:6]
    return {
        "today": today_day,
        "company": company,
        "count": today.get("count", 0) if today else 0,
        "companies": today.get("companies", {}) if today else {},
        "sites": today.get("sites", []) if today else [],
        "has_today": bool(today),
        "upcoming": upcoming,
    }


# ============================================================
# EXCEL EXPORT
# ============================================================

def _style_header(sheet):
    fill = PatternFill(
        "solid",
        fgColor="1F4E78",
    )

    font = Font(
        color="FFFFFF",
        bold=True,
    )

    side = Side(
        style="thin",
        color="D9E2F3",
    )

    border = Border(
        left=side,
        right=side,
        top=side,
        bottom=side,
    )

    for cell in sheet[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border

    return border


def _style_data(
    sheet,
    border,
):
    for row in sheet.iter_rows(
        min_row=2
    ):
        for cell in row:
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = border


def make_excel(
    bills,
    username=None,
):
    paths = user_paths(
        username
    )

    output_file = (
        paths["output"]
        / (
            "Electricity_Bill_Report_"
            f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        )
    )

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Bill Data"

    headers = [
        "Company",
        "Site Name",
        "Reference Number",
        "Bill Month",
        "Due Date",
        "Payable Within Due Date",
        "Total Amount (Payable Within Due Date)",
        "Units (KWH)",
        "MDI",
        "KVARH",
        "GST (PKR)",
        "ITAX (PKR)",
        "Status",
    ]

    sheet.append(
        headers
    )

    border = _style_header(
        sheet
    )

    for bill in bills:
        sheet.append([
            bill.get(
                "company",
                "",
            ),
            bill.get(
                "site_name",
                "",
            ),
            bill.get(
                "reference_number",
                "",
            ),
            bill.get(
                "bill_month",
                "",
            ),
            bill.get(
                "due_date",
                "",
            ),
            bill.get(
                "payable_within_due_date",
                "",
            ),
            bill.get(
                "total_amount",
                "",
            ),
            bill.get(
                "units",
                "",
            ),
            bill.get(
                "mdi",
                "",
            ),
            bill.get(
                "kvarh",
                "",
            ),
            bill.get(
                "gst",
                "",
            ),
            bill.get(
                "itax",
                "",
            ),
            bill.get(
                "status",
                "",
            ),
        ])

    _style_data(
        sheet,
        border,
    )

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = (
        sheet.dimensions
    )
    sheet.sheet_view.showGridLines = False

    widths = [
        12,
        26,
        22,
        14,
        16,
        24,
        18,
        14,
        12,
        12,
        14,
        14,
        15,
    ]

    for index, width in enumerate(
        widths,
        1,
    ):
        sheet.column_dimensions[
            get_column_letter(index)
        ].width = width

    workbook.save(
        output_file
    )

    return output_file


def _try_datetime(value, fmt):
    try:
        datetime.strptime(value, fmt)
        return True
    except Exception:
        return False


def make_comparison_excel(company="ALL", username=None):
    """Create a month-end workbook from persistent fetched-bill history.

    History is retained per reference + bill month + issue date, so the
    workbook can compare August with September, October, etc. without
    overwriting previous months.
    """
    paths = user_paths(username)
    company = (company or "ALL").upper()
    records = company_filtered_history(company, username)
    rows = comparison_rows(records)

    output_file = paths["output"] / (
        "Electricity_Bill_Comparison_"
        f"{company}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Monthly Summary"

    # Month-end management summary: count, units and the amount customers
    # actually see as payable within the due date.
    monthly = {}
    for row in records:
        month = str(row.get("bill_month") or "N/A").strip() or "N/A"
        item = monthly.setdefault(month, {"count": 0, "units": 0.0, "payable": 0.0})
        item["count"] += 1
        item["units"] += money(row.get("units"))
        item["payable"] += money(row.get("payable_within_due_date"))

    summary_headers = [
        "Company", "Bill Month", "Bill Count", "Total Units (KWH)",
        "Payable Within Due Date (PKR)", "Average Payable (PKR)"
    ]
    summary.append(summary_headers)
    border = _style_header(summary)
    for month in sorted(monthly.keys(), key=lambda m: next((datetime.strptime(str(m).strip(), fmt) for fmt in ("%b %y", "%b %Y") if _try_datetime(str(m).strip(), fmt)), datetime.min)):
        item = monthly[month]
        summary.append([
            company,
            month,
            item["count"],
            format_number(item["units"]),
            format_number(item["payable"]),
            format_number(item["payable"] / item["count"] if item["count"] else 0),
        ])
    _style_data(summary, border)
    summary.freeze_panes = "A2"
    summary.auto_filter.ref = summary.dimensions
    summary.sheet_view.showGridLines = False
    for i, w in enumerate([14, 16, 12, 20, 30, 24], 1):
        summary.column_dimensions[get_column_letter(i)].width = w

    # Detailed site-by-month comparison. This is the sheet to use at month
    # end when checking all 66 MEPCO sites against their previous bill.
    detail = workbook.create_sheet("Site Comparison")
    detail_headers = [
        "Company", "Site Name", "Reference Number", "Bill Month",
        "Previous Bill Month", "Previous Units", "Current Units", "Unit Difference",
        "Previous Payable Within Due Date", "Current Payable Within Due Date",
        "Payable Difference", "Comparison Status"
    ]
    detail.append(detail_headers)
    detail_border = _style_header(detail)
    for row in rows:
        detail.append([
            row["company"], row["site_name"], row["reference_number"], row["bill_month"],
            row["previous_bill_month"], row["previous_units"], row["current_units"],
            row["unit_difference"], row["previous_amount"], row["current_amount"],
            row["amount_difference"], row["comparison_status"]
        ])
    _style_data(detail, detail_border)
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions
    detail.sheet_view.showGridLines = False
    for i, w in enumerate([14,26,22,14,20,16,16,18,30,30,20,28], 1):
        detail.column_dimensions[get_column_letter(i)].width = w

    # Per-site sheets remain useful for the 66-site month-end review.
    grouped = {}
    for row in rows:
        grouped.setdefault(row["reference_number"], []).append(row)
    for index, (ref, site_rows) in enumerate(grouped.items(), start=1):
        site_name = site_rows[0]["site_name"] or ref
        safe_name = re.sub(r"[\[\]:*?/\\]", "", site_name).strip() or "Site"
        sheet_name = f"{index:02d}_{safe_name}"[:31]
        sh = workbook.create_sheet(sheet_name)
        sh.append(detail_headers)
        b = _style_header(sh)
        for row in site_rows:
            sh.append([
                row["company"], row["site_name"], row["reference_number"], row["bill_month"],
                row["previous_bill_month"], row["previous_units"], row["current_units"],
                row["unit_difference"], row["previous_amount"], row["current_amount"],
                row["amount_difference"], row["comparison_status"]
            ])
        _style_data(sh, b)
        sh.freeze_panes = "A2"
        sh.auto_filter.ref = sh.dimensions
        sh.sheet_view.showGridLines = False
        for i, w in enumerate([14,26,22,14,20,16,16,18,30,30,20,28], 1):
            sh.column_dimensions[get_column_letter(i)].width = w

    workbook.save(output_file)
    return output_file


@app.post("/api/excel")
def excel():
    username = current_username()

    rows = [
        bill
        for bill in load_bills(
            username
        )
        if bill.get(
            "status"
        ) == "Fetched"
    ]

    if not rows:
        return jsonify(
            error=(
                "No fetched bills "
                "to export."
            )
        ), 400

    output_file = make_excel(
        rows,
        username,
    )

    return jsonify(
        ok=True,
        file=output_file.name,
    )


@app.post(
    "/api/comparison-excel"
)
def comparison_excel():
    username = current_username()

    company = (
        request.args.get(
            "company"
        )
        or "ALL"
    ).upper()

    if (
        company != "ALL"
        and company not in COMPANIES
    ):
        return jsonify(
            error="Unsupported company."
        ), 400

    records = company_filtered_history(
        company,
        username,
    )

    if not records:
        return jsonify(
            error=(
                f"No fetched {company} bill "
                f"history is available "
                f"for comparison."
            )
        ), 400

    output_file = (
        make_comparison_excel(
            company,
            username,
        )
    )

    return jsonify(
        ok=True,
        file=output_file.name,
        company=company,
    )


@app.get("/api/download/pdf/<path:name>")
def download_pdf(name):
    path = user_paths(current_username())["output"] / secure_filename(name)
    if not path.exists():
        # The merged PDF is generated in output/. Keep the alias explicit so
        # the frontend can use a clear URL without duplicating files.
        abort(404)
    return send_file(path, mimetype="application/pdf", as_attachment=True)


@app.get("/api/download/excel/<path:name>")
def download_excel(name):
    path = user_paths(current_username())["output"] / secure_filename(name)
    if not path.exists():
        abort(404)
    return send_file(
        path,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
    )


@app.get(
    "/api/download/<path:name>"
)
def download(name):
    path = (
        user_paths(
            current_username()
        )["output"]
        / secure_filename(
            name
        )
    )

    if not path.exists():
        abort(404)

    return send_file(
        path,
        as_attachment=True,
    )


@app.post("/api/clear")
def clear():
    username = current_username()
    paths = user_paths(
        username
    )

    save_bills(
        [],
        username,
    )

    for pdf_file in (
        paths["bills"].glob(
            "*.pdf"
        )
    ):
        try:
            pdf_file.unlink()
        except Exception:
            pass

    rows = load_sites(
        username
    )

    for row in rows:
        row["status"] = (
            "Not Fetched"
        )

    save_sites(
        rows,
        username,
    )

    return jsonify(
        ok=True,
        sites=rows,
        bills=[],
    )


# ============================================================
# STATS / REMINDERS
# ============================================================

@app.get("/api/stats")
def stats():
    company = (
        request.args.get(
            "company"
        )
        or "ALL"
    ).upper()

    if (
        company != "ALL"
        and company not in COMPANIES
    ):
        return jsonify(
            error="Unsupported company."
        ), 400

    return jsonify(
        stats_payload(
            company,
            current_username(),
        )
    )


@app.get("/api/reminders")
def reminders():
    company = (request.args.get("company") or "ALL").upper().strip()
    if company != "ALL" and company not in COMPANIES:
        return jsonify(error="Unsupported company."), 400
    username = current_username()
    return jsonify({
        "company": company,
        "items": issuance_reminders(username, company),
        "today": today_issuance_reminder(username, company),
    })


@app.get("/api/reminders/today")
def reminders_today():
    company = (request.args.get("company") or "ALL").upper().strip()
    if company != "ALL" and company not in COMPANIES:
        return jsonify(error="Unsupported company."), 400
    return jsonify(today_issuance_reminder(current_username(), company))


@app.get("/api/reminders/<int:day>")
def reminder_day(day):
    company = (request.args.get("company") or "ALL").upper().strip()
    if company != "ALL" and company not in COMPANIES:
        return jsonify(error="Unsupported company."), 400
    items = issuance_reminders(current_username(), company)

    found = next(
        (
            item
            for item in items
            if item["day"] == day
        ),
        None,
    )

    if found is None:
        return jsonify({
            "day": day,
            "count": 0,
            "companies": {},
            "sites": [],
        })

    return jsonify(
        found
    )


# ============================================================
# HEALTH CHECK
# ============================================================

@app.get("/api/health")
def health():
    return jsonify({
        "ok": True,
        "user": current_username(),
        "companies": list(
            COMPANIES.keys()
        ),
        "message": (
            "MEPCO and IESCO bill "
            "fetching backend is ready."
        ),
    })


# ============================================================
# UI RESPONSE LAYERS
# ============================================================
# The dashboard now uses dedicated templates/static files, so the older
# response-rewriting UI patches are intentionally disabled.
@app.after_request
def no_legacy_ui_patch(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    return response


# ============================================================
# START SERVER
# ============================================================


# ============================================================
# DEPLOYMENT / COMPLETE API ROUTES
# ============================================================
USERNAME = os.getenv("APP_USERNAME", "admin")
PASSWORD = os.getenv("APP_PASSWORD", "admin123")

@app.route("/login", methods=["GET", "POST"])
def private_login():
    if request.method == "POST":
        if request.form.get("username", "") == USERNAME and request.form.get("password", "") == PASSWORD:
            session.clear()
            session["authenticated"] = True
            session["username"] = USERNAME
            return redirect(url_for("index"))
        return render_template("login.html", error="Invalid username or password.")
    return render_template("login.html")

@app.get("/logout")
def private_logout():
    session.clear()
    return redirect(url_for("private_login"))

@app.before_request
def enforce_private_access():
    if request.path in {"/login", "/logout"} or request.path.startswith("/static/") or session.get("authenticated"):
        return None
    return redirect(url_for("private_login"))

@app.get("/")
def index():
    return render_template("index.html", companies=list(COMPANIES.keys()), statuses=STATUS_OPTIONS, username=current_username())

@app.get("/api/sites")
def api_sites():
    return jsonify(load_sites(current_username()))

@app.post("/api/sites")
def api_add_site():
    p = request.get_json() or {}
    company = (p.get("company") or "MEPCO").upper().strip()
    name = (p.get("site_name") or "").strip()
    ref = clean_ref(p.get("reference_number"))
    issue = (p.get("issue_date") or "").strip()
    if company not in COMPANIES:
        return jsonify(error="Unsupported company."), 400
    if not name or not ref:
        return jsonify(error="Company, site name and reference number are required."), 400
    rows = load_sites(current_username())
    if any(clean_ref(x.get("reference_number")) == ref for x in rows):
        return jsonify(error="This reference number already exists."), 409
    rows.append({"company": company, "site_name": name, "reference_number": ref, "issue_date": issue, "issue_day": normalize_issue_day(issue), "location": (p.get("location") or "").strip(), "expected_fetch_day": normalize_issue_day(issue), "status": "Not Fetched"})
    save_sites(rows, current_username())
    return jsonify(ok=True, sites=rows)

@app.delete("/api/sites/<path:ref>")
def api_delete_site(ref):
    save_sites([x for x in load_sites(current_username()) if clean_ref(x.get("reference_number")) != clean_ref(ref)], current_username())
    return jsonify(ok=True)

@app.post("/api/import-csv")
def api_import_csv():
    f = request.files.get("file")
    if not f:
        return jsonify(error="CSV file required."), 400
    try:
        text = f.stream.read().decode("utf-8-sig")
        reader = csv.DictReader(text.splitlines())
        rows = load_sites(current_username())
        existing = {clean_ref(x.get("reference_number")) for x in rows}
        added = 0
        for r in reader:
            ref = clean_ref(r.get("reference_number") or r.get("Reference Number"))
            name = (r.get("site_name") or r.get("Site Name") or "").strip()
            company = (r.get("company") or r.get("Company") or "MEPCO").upper().strip()
            issue = (r.get("issue_date") or r.get("Issue Date") or "").strip()
            if ref and name and ref not in existing and company in COMPANIES:
                rows.append({"company": company, "site_name": name, "reference_number": ref, "issue_date": issue, "issue_day": normalize_issue_day(issue), "location": (r.get("location") or r.get("Location") or "").strip(), "expected_fetch_day": normalize_issue_day(issue), "status": "Not Fetched"})
                existing.add(ref); added += 1
        save_sites(rows, current_username())
        return jsonify(ok=True, added=added, total=len(rows), sites=rows)
    except Exception as e:
        return jsonify(error=str(e)), 400

@app.get("/api/bills")
def api_bills():
    return jsonify(load_bills(current_username()))

@app.post("/api/status/<path:ref>")
def api_status(ref):
    p = request.get_json() or {}
    st = p.get("status")
    if st not in STATUS_OPTIONS:
        return jsonify(error="Invalid status."), 400
    rows = load_bills(current_username())
    found = False
    for b in rows:
        if clean_ref(b.get("reference_number")) == clean_ref(ref):
            b["status"] = st; found = True
    if not found:
        return jsonify(error="Bill not found. Fetch the bill first."), 404
    save_bills(rows, current_username())
    return jsonify(ok=True, bills=rows)

@app.post("/api/fetch/<path:ref>")
def api_fetch(ref):
    ref = clean_ref(ref)
    site = next((x for x in load_sites(current_username()) if clean_ref(x.get("reference_number")) == ref), None)
    if not site:
        return jsonify(error="Site not found."), 404
    try:
        with lock:
            b = fetch_bill(ref, site.get("company", "MEPCO"))
            b["site_name"] = site.get("site_name", "")
            b["site_issue_date"] = site.get("issue_date", "")
            move_fetched_pdf_to_user(b, current_username())
            add_history(b, current_username())
            rows = [x for x in load_bills(current_username()) if clean_ref(x.get("reference_number")) != ref]
            rows.append(b)
            save_bills(rows, current_username())
            sites = load_sites(current_username())
            for s in sites:
                if clean_ref(s.get("reference_number")) == ref:
                    s["status"] = "Fetched"
            save_sites(sites, current_username())
        return jsonify(ok=True, bill=b)
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500

@app.post("/api/master-fetch")
def api_master_fetch():
    p = request.get_json() or {}
    ref = clean_ref(p.get("reference_number"))
    if not ref:
        return jsonify(error="Reference number is required."), 400
    try:
        with lock:
            b = fetch_master_bill(ref)
            b["site_name"] = (p.get("site_name") or "").strip() or f"Master {b.get('company','PITC')} {ref}"
            move_fetched_pdf_to_user(b, current_username())
            add_history(b, current_username())
            rows = [x for x in load_bills(current_username()) if clean_ref(x.get("reference_number")) != ref]
            rows.append(b)
            save_bills(rows, current_username())
        return jsonify(ok=True, bill=b)
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500

@app.get("/api/pdf/<path:name>")
def api_pdf(name):
    p = user_paths(current_username())["bills"] / secure_filename(name)
    if not p.exists(): abort(404)
    return send_file(p, mimetype="application/pdf", as_attachment=False)

@app.delete("/api/bills/<path:ref>")
def api_delete_bill(ref):
    ref = clean_ref(ref)
    rows = load_bills(current_username())
    keep = []
    removed = False
    for b in rows:
        if clean_ref(b.get("reference_number")) == ref and b.get("status") == "Fetched":
            removed = True
            p = user_paths(current_username())["bills"] / secure_filename(b.get("pdf_name", ""))
            if p.exists(): p.unlink()
        else:
            keep.append(b)
    if not removed:
        return jsonify(error="Fetched bill not found."), 404
    save_bills(keep, current_username())
    sites = load_sites(current_username())
    for s in sites:
        if clean_ref(s.get("reference_number")) == ref:
            s["status"] = "Not Fetched"
    save_sites(sites, current_username())
    return jsonify(ok=True, bills=keep)

@app.delete("/api/ready/<path:ref>")
def api_delete_ready(ref):
    return api_delete_bill(ref)

@app.post("/api/merge-pdf")
def api_merge_pdf():
    rows = [b for b in load_bills(current_username()) if b.get("status") == "Fetched"]
    if not rows:
        return jsonify(error="No fetched bills ready for PDF."), 400
    out = user_paths(current_username())["output"] / f"Electricity_Bills_Merged_{datetime.now():%Y%m%d_%H%M%S}.pdf"
    merged = fitz.open()
    for b in rows:
        p = user_paths(current_username())["bills"] / secure_filename(b.get("pdf_name", ""))
        if p.exists():
            d = fitz.open(p); merged.insert_pdf(d); d.close()
    if not merged.page_count:
        merged.close(); return jsonify(error="No bill PDFs found."), 400
    merged.save(out); merged.close()
    return jsonify(ok=True, file=out.name)

@app.post("/api/excel")
def api_excel():
    rows = [b for b in load_bills(current_username()) if b.get("status") == "Fetched"]
    if not rows:
        return jsonify(error="No fetched bills to export."), 400
    return jsonify(ok=True, file=make_excel(rows, current_username()).name)

@app.post("/api/comparison-excel")
def api_comparison_excel():
    company = (request.args.get("company") or "ALL").upper()
    return jsonify(ok=True, file=make_comparison_excel(company, current_username()).name)

@app.get("/api/download/<path:name>")
def api_download(name):
    p = user_paths(current_username())["output"] / secure_filename(name)
    if not p.exists(): abort(404)
    return send_file(p, as_attachment=True)

@app.get("/api/download/excel/<path:name>")
def api_download_excel(name):
    return api_download(name)

@app.get("/api/download/pdf/<path:name>")
def api_download_pdf(name):
    return api_download(name)

@app.get("/api/health")
def api_health():
    return jsonify(ok=True, message="MEPCO Bill Automation is online.", user=current_username(), companies=list(COMPANIES.keys()))

# Production server: Render/other hosts provide PORT. Local use remains 5000.
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5000")), debug=False)
