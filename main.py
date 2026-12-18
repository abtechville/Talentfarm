import html
import logging
import math
import os
import re
import shutil
import tempfile
import threading
import time
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

import gdown
import openpyxl
from fastapi import FastAPI, HTTPException, Query
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger("attendance_portal")

BASE_DIR = Path(__file__).resolve().parent
INDEX_HTML_PATH = BASE_DIR / "index.html"
ASSETS_DIR = BASE_DIR / "assets"

DRIVE_FOLDER_ID = "1bAFfQaTPAHwEBzQD-EP2-1YenusKcV6h"
DRIVE_FOLDER_URL = f"https://drive.google.com/drive/folders/{DRIVE_FOLDER_ID}"
SYNC_INTERVAL_SECONDS = 10
SYNC_COOLDOWN_SECONDS = 8.0

IS_VERCEL = bool(os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"))
BLANK_MARKERS = {"", "nan", "none", "null", "no data", "n/a", "na"}

PROFILE_COLUMN_MAP = [
    ("student", "Student"),
    ("email", "Email"),
    ("roll_no", "Roll No."),
    ("id", "ID"),
    ("college", "College"),
    ("course", "Course"),
    ("branch", "Branch"),
    ("section", "Section"),
    ("year", "Year"),
    ("semester", "Semester"),
    ("ps_id", "PS ID"),
    ("ps_name", "PS Name"),
    ("team", "Team"),
]


def resolve_sheets_dir() -> Path:
    """Use /tmp on serverless read-only environments (e.g. Vercel), else local sheets/."""
    if IS_VERCEL:
        return Path(tempfile.gettempdir()) / "talentfarm" / "sheets"

    local_dir = BASE_DIR / "sheets"
    try:
        local_dir.mkdir(parents=True, exist_ok=True)
        return local_dir
    except OSError:
        return Path(tempfile.gettempdir()) / "talentfarm" / "sheets"


SHEETS_DIR = resolve_sheets_dir()


class AttendanceStore:
    """Thread-safe in-memory store for session metadata and student attendance records."""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self.loaded: bool = False
        self.last_synced_epoch: float = 0.0
        self.sessions: list[str] = []
        self.session_defaults: dict[str, dict[str, float]] = {}
        self.students: dict[str, dict[str, Any]] = {}
        self.email_index: dict[str, list[str]] = {}
        self.roll_index: dict[str, list[str]] = {}

    def replace(
        self,
        sessions: list[str],
        session_defaults: dict[str, dict[str, float]],
        students: dict[str, dict[str, Any]],
        email_index: dict[str, list[str]],
        roll_index: dict[str, list[str]],
    ) -> None:
        with self._lock:
            self.sessions = sessions
            self.session_defaults = session_defaults
            self.students = students
            self.email_index = email_index
            self.roll_index = roll_index
            self.loaded = True
            self.last_synced_epoch = time.time()

    def is_loaded(self) -> bool:
        with self._lock:
            return self.loaded

    def get_sessions(self) -> list[str]:
        with self._lock:
            return list(self.sessions)

    def get_student_count(self) -> int:
        with self._lock:
            return len(self.students)

    def _count_present(self, key: str) -> int:
        attendance_map = self.students[key]["attendance"]
        return sum(
            1
            for sess in self.sessions
            if attendance_map.get(sess, {}).get("sessions_attended", 0.0) > 0
        )

    def search(self, query: str, selected_key: str | None = None, combined: bool = False) -> dict[str, Any]:
        cleaned_query = query.strip()
        if not cleaned_query:
            return {
                "found": False,
                "query": query,
                "match_type": None,
                "has_duplicates": False,
                "duplicate_type": None,
                "combined": False,
                "selected_key": None,
                "matches": [],
                "profile": None,
                "summary": None,
                "sessions": [],
            }

        q_lower = cleaned_query.lower()
        q_roll = normalize_roll_lookup(cleaned_query)

        with self._lock:
            matched_keys: list[str] = []
            match_type = "exact"
            has_duplicates = False
            duplicate_type: str | None = None

            if q_lower in self.email_index:
                matched_keys = list(self.email_index[q_lower])
                if len(matched_keys) > 1:
                    has_duplicates = True
                    duplicate_type = "email"
                else:
                    roll_val = self.students[matched_keys[0]]["profile"]["roll_no"].lower()
                    if roll_val and roll_val in self.roll_index:
                        for sibling_key in self.roll_index[roll_val]:
                            if sibling_key not in matched_keys:
                                matched_keys.append(sibling_key)
                        if len(matched_keys) > 1:
                            has_duplicates = True
                            duplicate_type = "roll"
            elif q_roll in self.roll_index:
                matched_keys = list(self.roll_index[q_roll])
                if len(matched_keys) > 1:
                    has_duplicates = True
                    duplicate_type = "roll"
            else:
                match_type = "partial"
                candidates: list[tuple[int, str, str]] = []
                for key, record in self.students.items():
                    profile = record["profile"]
                    email_val = profile["email"].lower()
                    roll_val = profile["roll_no"].lower()
                    id_val = profile["id"].lower()

                    if q_lower in email_val or q_roll in roll_val or q_lower == id_val:
                        rank = 0 if (email_val.startswith(q_lower) or roll_val.startswith(q_roll)) else 1
                        candidates.append((rank, profile["student"].lower(), key))

                candidates.sort(key=lambda item: (item[0], item[1]))
                matched_keys = [item[2] for item in candidates[:15]]
                if len(matched_keys) > 1:
                    distinct_rolls = {
                        self.students[k]["profile"]["roll_no"].lower()
                        for k in matched_keys
                        if self.students[k]["profile"]["roll_no"]
                    }
                    distinct_emails = {
                        self.students[k]["profile"]["email"].lower()
                        for k in matched_keys
                        if self.students[k]["profile"]["email"]
                    }
                    if len(distinct_rolls) == 1:
                        has_duplicates = True
                        duplicate_type = "roll"
                    elif len(distinct_emails) == 1:
                        has_duplicates = True
                        duplicate_type = "email"

            if not matched_keys:
                return {
                    "found": False,
                    "query": cleaned_query,
                    "match_type": None,
                    "has_duplicates": False,
                    "duplicate_type": None,
                    "combined": False,
                    "selected_key": None,
                    "matches": [],
                    "profile": None,
                    "summary": None,
                    "sessions": [],
                }

            active_key = selected_key if (selected_key and selected_key in matched_keys) else matched_keys[0]
            return self._build_student_payload(
                matched_keys=matched_keys,
                active_key=active_key,
                query=cleaned_query,
                match_type=match_type,
                has_duplicates=has_duplicates,
                duplicate_type=duplicate_type,
                combined=combined and has_duplicates,
            )

    def _build_student_payload(
        self,
        matched_keys: list[str],
        active_key: str,
        query: str,
        match_type: str,
        has_duplicates: bool,
        duplicate_type: str | None,
        combined: bool,
    ) -> dict[str, Any]:
        target_keys = matched_keys if combined else [active_key]

        raw_profile = dict(self.students[active_key]["profile"])
        if combined:
            emails = []
            rolls = []
            names = []
            for k in target_keys:
                p = self.students[k]["profile"]
                if p["email"] and p["email"] not in emails:
                    emails.append(p["email"])
                if p["roll_no"] and p["roll_no"] not in rolls:
                    rolls.append(p["roll_no"])
                if p["student"] and p["student"] not in names:
                    names.append(p["student"])
            if emails:
                raw_profile["email"] = ", ".join(emails)
            if rolls:
                raw_profile["roll_no"] = ", ".join(rolls)
            if names:
                raw_profile["student"] = ", ".join(names)
            for field, _ in PROFILE_COLUMN_MAP:
                if not raw_profile[field]:
                    for k in target_keys:
                        if self.students[k]["profile"][field]:
                            raw_profile[field] = self.students[k]["profile"][field]
                            break

        profile = {
            field: (raw_profile[field] if raw_profile[field] else "N/A")
            for field, _ in PROFILE_COLUMN_MAP
        }

        session_rows: list[dict[str, Any]] = []
        sessions_present = 0
        total_hours = 0.0
        attended_hours = 0.0

        for session_name in self.sessions:
            defaults = self.session_defaults.get(
                session_name, {"total_sessions": 1.0, "session_hours": 0.0}
            )
            entries = [
                self.students[k]["attendance"].get(session_name)
                for k in target_keys
                if self.students[k]["attendance"].get(session_name) is not None
            ]

            if entries:
                sess_attended = max(e["sessions_attended"] for e in entries)
                sess_total = max(e["total_sessions"] for e in entries) or defaults["total_sessions"]
                sess_hours = max(e["session_hours"] for e in entries) or defaults["session_hours"]
                att_hours = max(e["attended_hours"] for e in entries)
            else:
                sess_attended = 0.0
                sess_total = defaults["total_sessions"]
                sess_hours = defaults["session_hours"]
                att_hours = 0.0

            is_present = sess_attended > 0
            if is_present:
                sessions_present += 1

            total_hours += sess_hours
            attended_hours += att_hours

            session_rows.append(
                {
                    "session_name": session_name,
                    "present": is_present,
                    "sessions_attended": format_number(sess_attended),
                    "total_sessions": format_number(sess_total),
                    "session_hours": round(sess_hours, 2),
                    "attended_hours": round(att_hours, 2),
                }
            )

        total_sessions_count = len(self.sessions)
        sessions_absent = total_sessions_count - sessions_present
        attendance_pct = (
            round((sessions_present / total_sessions_count) * 100, 1)
            if total_sessions_count > 0
            else 0.0
        )

        matches = [
            {
                "key": k,
                "student": self.students[k]["profile"]["student"] or "N/A",
                "email": self.students[k]["profile"]["email"] or "N/A",
                "roll_no": self.students[k]["profile"]["roll_no"] or "N/A",
                "sessions_present": self._count_present(k),
                "total_sessions": total_sessions_count,
            }
            for k in matched_keys
        ]

        return {
            "found": True,
            "query": query,
            "match_type": match_type,
            "has_duplicates": has_duplicates,
            "duplicate_type": duplicate_type,
            "combined": combined,
            "selected_key": active_key,
            "matches": matches,
            "profile": profile,
            "summary": {
                "total_sessions": total_sessions_count,
                "sessions_present": sessions_present,
                "sessions_absent": sessions_absent,
                "attendance_percentage": attendance_pct,
                "total_hours": round(total_hours, 2),
                "attended_hours": round(attended_hours, 2),
            },
            "sessions": session_rows,
        }


store = AttendanceStore()
sync_lock = threading.Lock()
_last_sync_monotonic = 0.0
_bg_stop_event = threading.Event()


def clean_session_name(filename: str) -> str:
    """Derive a clean session name from a downloaded .xlsx filename."""
    name = html.unescape(filename)
    name = re.sub(r"\.xlsx$", "", name, flags=re.IGNORECASE).strip()
    name = re.sub(r"\(\d+\)", "", name)
    name = name.strip(" ,_")
    name = re.sub(r"\s+", " ", name)
    return name


def sanitize_filename(title: str) -> str:
    """Sanitize a Drive file title into a safe local .xlsx filename."""
    cleaned = html.unescape(title).strip()
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", cleaned)
    if not cleaned.lower().endswith(".xlsx"):
        cleaned = f"{cleaned}.xlsx"
    return cleaned


def clean_cell(val: Any) -> str:
    """Normalize a spreadsheet cell value to a trimmed string, treating blanks/markers as empty."""
    if val is None:
        return ""
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if val.is_integer():
            return str(int(val))
    text = str(val).strip()
    if text.lower() in BLANK_MARKERS:
        return ""
    return text


def normalize_name_key(val: str) -> str:
    """Normalize student name for composite identity keys."""
    return re.sub(r"\s+", " ", val.strip()).lower()


def normalize_roll_lookup(val: str) -> str:
    """Normalize a roll number string for indexing and searching."""
    text = val.strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text.lower()


def normalize_roll(val: Any) -> str:
    """Normalize a Roll No. cell value, stripping trailing .0 from numeric values."""
    text = clean_cell(val)
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def normalize_email(val: Any) -> str:
    """Normalize an Email cell value to lowercase."""
    return clean_cell(val).lower()


def parse_number(val: Any, default: float = 0.0) -> float:
    """Safely parse numeric cells, returning default for blank/invalid values."""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        num = float(val)
        return default if math.isnan(num) or math.isinf(num) else num

    text = clean_cell(val)
    if not text:
        return default
    text = text.replace("%", "").replace(",", "").strip()
    try:
        num = float(text)
        return default if math.isnan(num) or math.isinf(num) else num
    except ValueError:
        return default


def format_number(val: float) -> int | float:
    """Return int when whole number, otherwise rounded float."""
    rounded = round(val, 2)
    return int(rounded) if rounded.is_integer() else rounded


def _download_single_sheet(download_url: str, dest_path: Path) -> Path | None:
    dl_req = urllib.request.Request(download_url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(dl_req, timeout=60) as file_resp:
        data = file_resp.read()
    if data:
        dest_path.write_bytes(data)
        logger.info("Downloaded sheet: %s (%d bytes)", dest_path.name, len(data))
        return dest_path
    return None


def _download_via_drive_embedded(target_dir: Path) -> list[Path]:
    """Download all spreadsheets/xlsx files in parallel using Google Drive's public folder view."""
    folder_view_url = f"https://drive.google.com/embeddedfolderview?id={DRIVE_FOLDER_ID}#list"
    req = urllib.request.Request(
        folder_view_url,
        headers={"User-Agent": "Mozilla/5.0"},
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        page_html = resp.read().decode("utf-8", errors="replace")

    entries = page_html.split('<div class="flip-entry"')[1:]
    jobs: list[tuple[str, Path]] = []

    for entry in entries:
        id_match = re.search(r'id="entry-([^"]+)"', entry)
        href_match = re.search(r'href="([^"]+)"', entry)
        title_match = re.search(r'class="flip-entry-title">([^<]+)</div>', entry)
        if not (id_match and title_match):
            continue

        file_id = id_match.group(1)
        href = href_match.group(1) if href_match else ""
        title = html.unescape(title_match.group(1)).strip()

        if "docs.google.com/spreadsheets" in href:
            download_url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
        else:
            download_url = f"https://drive.google.com/uc?export=download&id={file_id}"

        dest_path = target_dir / sanitize_filename(title)
        jobs.append((download_url, dest_path))

    if not jobs:
        return []

    downloaded: list[Path] = []
    with ThreadPoolExecutor(max_workers=min(8, len(jobs))) as pool:
        futures = [pool.submit(_download_single_sheet, url, path) for url, path in jobs]
        for fut in as_completed(futures):
            path = fut.result()
            if path is not None:
                downloaded.append(path)

    return downloaded


def sync_drive_sheets(force: bool = False) -> dict[str, Any]:
    """Download all .xlsx attendance sheets from the public Google Drive folder into SHEETS_DIR."""
    global _last_sync_monotonic

    with sync_lock:
        now = time.monotonic()
        if not force and _last_sync_monotonic > 0 and (now - _last_sync_monotonic) < SYNC_COOLDOWN_SECONDS:
            existing_files = sorted(p.name for p in SHEETS_DIR.glob("*.xlsx"))
            return {"synced_files": len(existing_files), "files": existing_files, "skipped": True}

        SHEETS_DIR.mkdir(parents=True, exist_ok=True)
        staging_dir = Path(tempfile.mkdtemp(prefix="talentfarm_sync_"))
        downloaded_files: list[Path] = []

        try:
            try:
                logger.info("Syncing folder %s via Google Drive export...", DRIVE_FOLDER_ID)
                downloaded_files = _download_via_drive_embedded(staging_dir)
            except Exception as exc:
                logger.warning("Embedded Drive sync failed (%s); falling back to gdown.", exc)

            if not downloaded_files:
                logger.info("Syncing folder %s via gdown...", DRIVE_FOLDER_ID)
                result = gdown.download_folder(
                    url=DRIVE_FOLDER_URL,
                    output=str(staging_dir),
                    quiet=True,
                    use_cookies=False,
                )
                if result:
                    downloaded_files = [
                        p for p in staging_dir.rglob("*.xlsx") if p.is_file() and p.stat().st_size > 0
                    ]

            if not downloaded_files:
                raise RuntimeError("No .xlsx files could be downloaded from the Google Drive folder.")

            for existing in SHEETS_DIR.glob("*.xlsx"):
                existing.unlink()

            copied_names: list[str] = []
            for src in downloaded_files:
                dest = SHEETS_DIR / src.name
                shutil.copy2(src, dest)
                copied_names.append(dest.name)

            _last_sync_monotonic = time.monotonic()
            logger.info("Synced %d sheet(s) into %s", len(copied_names), SHEETS_DIR)
            return {"synced_files": len(copied_names), "files": sorted(copied_names), "skipped": False}
        finally:
            shutil.rmtree(staging_dir, ignore_errors=True)


def _parse_single_workbook(xlsx_path: Path) -> dict[str, Any] | None:
    """Parse one .xlsx sheet into lightweight row records."""
    session_name = clean_session_name(xlsx_path.name)
    if not session_name:
        return None

    wb = None
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            return None

        col_idx = {
            str(col).strip(): idx
            for idx, col in enumerate(header_row)
            if col is not None and str(col).strip()
        }

        email_i = col_idx.get("Email")
        roll_i = col_idx.get("Roll No.")
        total_sess_i = col_idx.get("Total Sessions")
        sess_att_i = col_idx.get("Sessions Attended")
        sess_hrs_i = col_idx.get("Session Hours")
        att_hrs_i = col_idx.get("Attended Hours")
        profile_indices = [
            (field, col_idx.get(col_name))
            for field, col_name in PROFILE_COLUMN_MAP
        ]

        sheet_total_sessions = 1.0
        sheet_session_hours = 0.0
        parsed_rows: list[tuple[str, str, dict[str, str], float, float, float, float]] = []

        for raw_row in rows_iter:
            row_len = len(raw_row)
            email = normalize_email(raw_row[email_i]) if email_i is not None and email_i < row_len else ""
            roll_no = normalize_roll(raw_row[roll_i]) if roll_i is not None and roll_i < row_len else ""

            if not email and not roll_no:
                continue

            row_profile: dict[str, str] = {}
            for field, idx in profile_indices:
                if field == "email":
                    row_profile[field] = email
                elif field == "roll_no":
                    row_profile[field] = roll_no
                elif idx is not None and idx < row_len:
                    row_profile[field] = clean_cell(raw_row[idx])
                else:
                    row_profile[field] = ""

            total_sess = parse_number(
                raw_row[total_sess_i] if total_sess_i is not None and total_sess_i < row_len else None,
                default=1.0,
            )
            sess_att = parse_number(
                raw_row[sess_att_i] if sess_att_i is not None and sess_att_i < row_len else None,
                default=0.0,
            )
            sess_hrs = parse_number(
                raw_row[sess_hrs_i] if sess_hrs_i is not None and sess_hrs_i < row_len else None,
                default=0.0,
            )
            att_hrs = parse_number(
                raw_row[att_hrs_i] if att_hrs_i is not None and att_hrs_i < row_len else None,
                default=0.0,
            )

            if total_sess > 0:
                sheet_total_sessions = total_sess
            if sess_hrs > 0 and sheet_session_hours == 0.0:
                sheet_session_hours = sess_hrs

            parsed_rows.append((email, roll_no, row_profile, total_sess, sess_att, sess_hrs, att_hrs))

        return {
            "session_name": session_name,
            "total_sessions": sheet_total_sessions,
            "session_hours": sheet_session_hours,
            "rows": parsed_rows,
        }
    except Exception as exc:
        logger.error("Failed to read %s: %s", xlsx_path.name, exc)
        return None
    finally:
        if wb is not None:
            wb.close()


def load_sheets_into_memory() -> dict[str, Any]:
    """Parse all .xlsx files in SHEETS_DIR and build unified Email and Roll No. indices."""
    try:
        SHEETS_DIR.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        logger.warning("Could not create sheets directory %s: %s", SHEETS_DIR, exc)
        store.replace(sessions=[], session_defaults={}, students={}, email_index={}, roll_index={})
        return {"total_sessions": 0, "total_students": 0, "sessions": []}

    xlsx_files = sorted(SHEETS_DIR.glob("*.xlsx"), key=lambda p: clean_session_name(p.name).lower())
    if not xlsx_files:
        store.replace(sessions=[], session_defaults={}, students={}, email_index={}, roll_index={})
        return {"total_sessions": 0, "total_students": 0, "sessions": []}

    with ThreadPoolExecutor(max_workers=min(4, len(xlsx_files))) as pool:
        parsed_sheets = list(pool.map(_parse_single_workbook, xlsx_files))

    sessions: list[str] = []
    session_defaults: dict[str, dict[str, float]] = {}
    students: dict[str, dict[str, Any]] = {}
    email_index: dict[str, list[str]] = {}
    roll_index: dict[str, list[str]] = {}

    for sheet in parsed_sheets:
        if sheet is None:
            continue

        session_name = sheet["session_name"]
        if session_name not in sessions:
            sessions.append(session_name)

        session_defaults[session_name] = {
            "total_sessions": sheet["total_sessions"],
            "session_hours": sheet["session_hours"],
        }

        for email, roll_no, row_profile, total_sess, sess_att, sess_hrs, att_hrs in sheet["rows"]:
            roll_key = roll_no.lower()
            name_key = normalize_name_key(row_profile.get("student", ""))

            if email or roll_key:
                primary_key = f"{email}||{roll_key}||{name_key}"
                # Merge earlier partial keys (missing roll or missing email) only when unambiguous.
                if email and roll_key:
                    email_only_key = f"{email}||||{name_key}"
                    roll_only_key = f"||{roll_key}||{name_key}"
                    if email_only_key in students and len(email_index.get(email, [])) == 1 and primary_key not in students:
                        students[primary_key] = students.pop(email_only_key)
                        email_index[email] = [primary_key]
                    elif roll_only_key in students and len(roll_index.get(roll_key, [])) == 1 and primary_key not in students:
                        students[primary_key] = students.pop(roll_only_key)
                        roll_index[roll_key] = [primary_key]
            else:
                continue

            if primary_key not in students:
                students[primary_key] = {
                    "profile": {field: "" for field, _ in PROFILE_COLUMN_MAP},
                    "attendance": {},
                }

            profile = students[primary_key]["profile"]
            for field, val in row_profile.items():
                if val and not profile[field]:
                    profile[field] = val

            if email:
                keys_for_email = email_index.setdefault(email, [])
                if primary_key not in keys_for_email:
                    keys_for_email.append(primary_key)

            if roll_key:
                keys_for_roll = roll_index.setdefault(roll_key, [])
                if primary_key not in keys_for_roll:
                    keys_for_roll.append(primary_key)

            existing_att = students[primary_key]["attendance"].get(session_name)
            if existing_att is None:
                students[primary_key]["attendance"][session_name] = {
                    "sessions_attended": sess_att,
                    "total_sessions": total_sess,
                    "session_hours": sess_hrs,
                    "attended_hours": att_hrs,
                }
            else:
                existing_att["sessions_attended"] = max(existing_att["sessions_attended"], sess_att)
                existing_att["total_sessions"] = max(existing_att["total_sessions"], total_sess)
                existing_att["session_hours"] = max(existing_att["session_hours"], sess_hrs)
                existing_att["attended_hours"] = max(existing_att["attended_hours"], att_hrs)

    store.replace(
        sessions=sessions,
        session_defaults=session_defaults,
        students=students,
        email_index=email_index,
        roll_index=roll_index,
    )
    logger.info("Loaded %d session(s) and %d unique record(s).", len(sessions), len(students))
    return {
        "total_sessions": len(sessions),
        "total_students": len(students),
        "sessions": sessions,
    }


def _sync_and_load(force: bool = False) -> dict[str, Any]:
    sync_result = {"skipped": False}
    try:
        sync_result = sync_drive_sheets(force=force)
    except Exception as exc:
        logger.warning("Drive sync failed (%s). Falling back to cached sheets if present.", exc)

    if sync_result.get("skipped") and store.is_loaded():
        sessions = store.get_sessions()
        return {
            "total_sessions": len(sessions),
            "total_students": store.get_student_count(),
            "sessions": sessions,
            "skipped": True,
        }

    stats = load_sheets_into_memory()
    stats["skipped"] = False
    return stats


def _background_sync_loop() -> None:
    """Periodically sync sheets from Google Drive in the background every SYNC_INTERVAL_SECONDS."""
    while not _bg_stop_event.wait(SYNC_INTERVAL_SECONDS):
        try:
            _sync_and_load(force=True)
        except Exception as exc:
            logger.warning("Background sync iteration failed: %s", exc)


async def ensure_loaded() -> None:
    if not store.is_loaded():
        await run_in_threadpool(_sync_and_load, True)


@asynccontextmanager
async def lifespan(_: FastAPI):
    await run_in_threadpool(_sync_and_load, True)
    bg_thread = None
    if not IS_VERCEL:
        _bg_stop_event.clear()
        bg_thread = threading.Thread(target=_background_sync_loop, daemon=True, name="drive-bg-sync")
        bg_thread.start()
    try:
        yield
    finally:
        _bg_stop_event.set()
        if bg_thread is not None and bg_thread.is_alive():
            bg_thread.join(timeout=1.0)


app = FastAPI(title="Session Attendance Lookup Portal", lifespan=lifespan)


@app.get("/")
async def serve_frontend():
    if INDEX_HTML_PATH.exists():
        return FileResponse(
            INDEX_HTML_PATH,
            media_type="text/html",
            headers={"Cache-Control": "no-cache, no-store, must-revalidate"},
        )
    return HTMLResponse("<h1>index.html not found</h1>", status_code=500)


@app.get("/assets/{filename}")
async def serve_asset(filename: str):
    assets_root = ASSETS_DIR.resolve()
    target = (ASSETS_DIR / filename).resolve()
    if target.parent != assets_root or not target.is_file():
        raise HTTPException(status_code=404, detail="Asset not found")
    return FileResponse(target)


@app.get("/api/sessions")
async def list_sessions() -> dict[str, Any]:
    await ensure_loaded()
    sessions = store.get_sessions()
    return {
        "total_sessions": len(sessions),
        "sessions": sessions,
    }


@app.get("/api/search")
async def search_student(
    q: str = Query(..., min_length=1, description="Roll No. or Email ID"),
    key: str | None = Query(None, description="Specific duplicate record key"),
    combined: bool = Query(False, description="Combine attendance across duplicate records"),
) -> dict[str, Any]:
    await ensure_loaded()
    return store.search(q, selected_key=key, combined=combined)


@app.post("/api/sync")
async def manual_sync() -> JSONResponse:
    try:
        stats = await run_in_threadpool(_sync_and_load, False)
        return JSONResponse(
            status_code=200,
            content={
                "status": "ok",
                "message": f"Synced {stats['total_sessions']} sessions ({stats['total_students']} records).",
                **stats,
            },
        )
    except Exception as exc:
        logger.exception("Background sync failed")
        return JSONResponse(
            status_code=500,
            content={
                "status": "error",
                "message": f"Sync failed: {exc}",
            },
        )
