# Session Attendance Lookup Portal

Full-stack web application built with **FastAPI** and **Tailwind CSS + Vanilla JS** that automatically syncs session attendance sheets from Google Drive, merges ~7,700+ student records in memory, and lets students search their complete attendance breakdown by **Roll Number** or **Email ID**.

## Setup & Run

> **Note:** Dependencies are already installed in `.venv` for this workspace.

1. Activate the virtual environment and install dependencies (if setting up fresh):

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

2. Start the server:

```powershell
.\.venv\Scripts\python.exe -m uvicorn main:app --reload --port 8000
<!--  -->```

3. Open in your browser:

```
http://localhost:8000
```

## API Endpoints

- `GET /` — Serves `index.html`.
- `GET /api/sessions` — Returns `{ total_sessions, sessions }`.
- `GET /api/search?q=<roll_no_or_email>` — Searches by exact Roll No., exact Email, or partial fallback match.
- `POST /api/sync` — Re-downloads the latest sheets from the Google Drive folder into `sheets/` and reloads the in-memory index.
