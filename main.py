import html
import logging
import math
import os
import re
import shutil
import tempfile
import threading
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

import gdown
import openpyxl
from fastapi import FastAPI, Query
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger("attendance_portal")

BASE_DIR = Path(__file__).resolve().parent
INDEX_HTML_PATH = BASE_DIR / "index.html"

DRIVE_FOLDER_ID = "1bAFfQaTPAHwEBzQD-EP2-1YenusKcV6h"
DRIVE_FOLDER_URL = f"https://drive.google.com/drive/folders/{DRIVE_FOLDER_ID}"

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
    if os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"):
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
        self.sessions: list[str] = []
        self.session_defaults: dict[str, dict[str, float]] = {}
        self.students: dict[str, dict[str, Any]] = {}
        self.roll_index: dict[str, str] = {}

    def replace(
        self,
        sessions: list[str],
        session_defaults: dict[str, dict[str, float]],
        students: dict[str, dict[str, Any]],
        roll_index: dict[str, str],
    ) -> None:
        with self._lock:
            self.sessions = sessions
            self.session_defaults = session_defaults
            self.students = students
            self.roll_index = roll_index
            self.loaded = True

    def is_loaded(self) -> bool:
        with self._lock:
            return self.loaded

    def get_sessions(self) -> list[str]:
        with self._lock:
            return list(self.sessions)

    def get_student_count(self) -> int:
        with self._lock:
            return len(self.students)

    def search(self, query: str) -> dict[str, Any]:
        cleaned_query = query.strip()
        if not cleaned_query:
            return {
                "found": False,
                "query": query,
                "match_type": None,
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

            if q_lower in self.students:
                matched_keys = [q_lower]
            elif q_roll in self.roll_index:
                matched_keys = [self.roll_index[q_roll]]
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

            if not matched_keys:
                return {
                    "found": False,
                    "query": cleaned_query,
                    "match_type": None,
                    "matches": [],
                    "profile": None,
                    "summary": None,
                    "sessions": [],
                }

            primary_key = matched_keys[0]
            return self._build_student_payload(
                primary_key=primary_key,
                matched_keys=matched_keys,
                query=cleaned_query,
                match_type=match_type,
            )

    def _build_student_payload(
        self,
        primary_key: str,
        matched_keys: list[str],
        query: str,
        match_type: str,
    ) -> dict[str, Any]:
        record = self.students[primary_key]
        raw_profile = record["profile"]
        attendance_map = record["attendance"]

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
            entry = attendance_map.get(session_name)

            if entry is not None:
                sess_attended = entry["sessions_attended"]
                sess_total = entry["total_sessions"] or defaults["total_sessions"]
                sess_hours = entry["session_hours"] if entry["session_hours"] > 0 else defaults["session_hours"]
                att_hours = entry["attended_hours"]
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
                "student": self.students[k]["profile"]["student"] or "N/A",
                "email": self.students[k]["profile"]["email"] or "N/A",
                "roll_no": self.students[k]["profile"]["roll_no"] or "N/A",
            }
            for k in matched_keys
        ]

        return {
            "found": True,
            "query": query,
            "match_type": match_type,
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


def sync_drive_sheets() -> dict[str, Any]:
    """Download all .xlsx attendance sheets from the public Google Drive folder into SHEETS_DIR."""
    with sync_lock:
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

            logger.info("Synced %d sheet(s) into %s", len(copied_names), SHEETS_DIR)
            return {"synced_files": len(copied_names), "files": sorted(copied_names)}
        finally:
            shutil.rmtree(staging_dir, ignore_errors=True)


def load_sheets_into_memory() -> dict[str, Any]:
    """Parse all .xlsx files in SHEETS_DIR and build unified Email and Roll No. indices."""
    try:
        SHEETS_DIR.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        logger.warning("Could not create sheets directory %s: %s", SHEETS_DIR, exc)
        store.replace(sessions=[], session_defaults={}, students={}, roll_index={})
        return {"total_sessions": 0, "total_students": 0, "sessions": []}

    xlsx_files = sorted(SHEETS_DIR.glob("*.xlsx"), key=lambda p: clean_session_name(p.name).lower())

    sessions: list[str] = []
    session_defaults: dict[str, dict[str, float]] = {}
    students: dict[str, dict[str, Any]] = {}
    roll_index: dict[str, str] = {}

    for xlsx_path in xlsx_files:
        session_name = clean_session_name(xlsx_path.name)
        if not session_name:
            continue

        wb = None
        try:
            wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                continue

            col_idx = {
                str(col).strip(): idx
                for idx, col in enumerate(header_row)
                if col is not None and str(col).strip()
            }

            if session_name not in sessions:
                sessions.append(session_name)

            sheet_total_sessions = 1.0
            sheet_session_hours = 0.0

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

            for raw_row in rows_iter:
                row_len = len(raw_row)
                email = normalize_email(raw_row[email_i]) if email_i is not None and email_i < row_len else ""
                roll_no = normalize_roll(raw_row[roll_i]) if roll_i is not None and roll_i < row_len else ""

                if not email and not roll_no:
                    continue

                roll_key = roll_no.lower()
                if email and email in students:
                    primary_key = email
                elif roll_key and roll_key in roll_index:
                    existing_key = roll_index[roll_key]
                    if email and existing_key.startswith("roll:"):
                        students[email] = students.pop(existing_key)
                        for rk, target in list(roll_index.items()):
                            if target == existing_key:
                                roll_index[rk] = email
                        primary_key = email
                    else:
                        primary_key = existing_key
                else:
                    primary_key = email if email else f"roll:{roll_key}"

                if primary_key not in students:
                    students[primary_key] = {
                        "profile": {field: "" for field, _ in PROFILE_COLUMN_MAP},
                        "attendance": {},
                    }

                profile = students[primary_key]["profile"]
                for field, idx in profile_indices:
                    if field == "email":
                        val = email
                    elif field == "roll_no":
                        val = roll_no
                    elif idx is not None and idx < row_len:
                        val = clean_cell(raw_row[idx])
                    else:
                        val = ""

                    if val and not profile[field]:
                        profile[field] = val

                if roll_no:
                    roll_index[roll_key] = primary_key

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

            session_defaults[session_name] = {
                "total_sessions": sheet_total_sessions,
                "session_hours": sheet_session_hours,
            }
        except Exception as exc:
            logger.error("Failed to read %s: %s", xlsx_path.name, exc)
        finally:
            if wb is not None:
                wb.close()

    store.replace(
        sessions=sessions,
        session_defaults=session_defaults,
        students=students,
        roll_index=roll_index,
    )
    logger.info("Loaded %d session(s) and %d unique student(s).", len(sessions), len(students))
    return {
        "total_sessions": len(sessions),
        "total_students": len(students),
        "sessions": sessions,
    }


def _sync_and_load() -> dict[str, Any]:
    try:
        sync_drive_sheets()
    except Exception as exc:
        logger.warning("Drive sync failed (%s). Falling back to cached sheets if present.", exc)
    return load_sheets_into_memory()


async def ensure_loaded() -> None:
    if not store.is_loaded():
        await run_in_threadpool(_sync_and_load)


@asynccontextmanager
async def lifespan(_: FastAPI):
    await run_in_threadpool(_sync_and_load)
    yield


app = FastAPI(title="Session Attendance Lookup Portal", lifespan=lifespan)


@app.get("/")
async def serve_frontend():
    if INDEX_HTML_PATH.exists():
        return FileResponse(INDEX_HTML_PATH, media_type="text/html")
    return HTMLResponse("<h1>index.html not found</h1>", status_code=500)


@app.get("/api/sessions")
async def list_sessions() -> dict[str, Any]:
    await ensure_loaded()
    sessions = store.get_sessions()
    return {
        "total_sessions": len(sessions),
        "sessions": sessions,
    }


@app.get("/api/search")
async def search_student(q: str = Query(..., min_length=1, description="Roll No. or Email ID")) -> dict[str, Any]:
    await ensure_loaded()
    return store.search(q)


@app.post("/api/sync")
async def manual_sync() -> JSONResponse:
    try:
        await run_in_threadpool(sync_drive_sheets)
        stats = await run_in_threadpool(load_sheets_into_memory)
        return JSONResponse(
            status_code=200,
            content={
                "status": "ok",
                "message": f"Synced {stats['total_sessions']} sessions ({stats['total_students']} students).",
                **stats,
            },
        )
    except Exception as exc:
        logger.exception("Manual sync failed")
        return JSONResponse(
            status_code=500,
            content={
                "status": "error",
                "message": f"Sync failed: {exc}",
            },
        )
