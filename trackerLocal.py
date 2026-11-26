import os
import re
import base64
import sqlite3
from datetime import datetime
from typing import Optional, Literal
from bs4 import BeautifulSoup
from pydantic import BaseModel, Field, field_validator
from rapidfuzz import fuzz
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import ollama

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build


# --- CONFIGURATION ---
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]
GMAIL_QUERY = (
    'after:2024/11/27 ("application" OR "applied" OR "interview" OR '
    '"assessment" OR "round" OR "unfortunately" OR "next steps" OR "candidacy")'
)
DB_PATH = "jobs.db"
EXCEL_PATH = "job_applications.xlsx"
OLLAMA_MODEL = "qwen3.5:9b-mlx"


# --- STRUCTURED OUTPUT SCHEMA ---
class EmailExtraction(BaseModel):
    is_job_application_related: bool = False
    company_name: str = "Unknown"
    job_role: str = "Unknown Role"
    job_id: Optional[str] = None
    status: Literal["Applied", "Round 2 / Assessment", "Interview", "Offer", "Rejected"] = "Applied"
    action_summary: str = ""

    @field_validator("company_name", mode="before")
    @classmethod
    def clean_company(cls, v):
        return str(v).strip() if v else "Unknown"

    @field_validator("job_role", mode="before")
    @classmethod
    def clean_role(cls, v):
        return str(v).strip() if v else "Unknown Role"

    @field_validator("action_summary", mode="before")
    @classmethod
    def clean_summary(cls, v):
        return str(v).strip() if v else ""

    @field_validator("status", mode="before")
    @classmethod
    def fallback_status(cls, v):
        valid = {"Applied", "Round 2 / Assessment", "Interview", "Offer", "Rejected"}
        return v if v in valid else "Applied"



# --- 1. DATABASE SETUP ---
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS raw_emails (
            msg_id TEXT PRIMARY KEY,
            thread_id TEXT,
            email_date TEXT,
            subject TEXT,
            is_relevant INTEGER,
            company TEXT,
            role TEXT,
            job_id TEXT,
            status TEXT,
            action_summary TEXT
        )
    """)
    conn.commit()
    return conn


# --- 2. GMAIL AUTH & FETCH ---
def get_gmail_service():
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        with open("token.json", "w") as token:
            token.write(creds.to_json())
    return build("gmail", "v1", credentials=creds)


def extract_body(payload) -> str:
    if "parts" in payload:
        for part in payload["parts"]:
            if part["mimeType"] == "text/plain" and "data" in part["body"]:
                return base64.urlsafe_b64decode(part["body"]["data"]).decode("utf-8", errors="ignore")
            elif part["mimeType"] == "text/html" and "data" in part["body"]:
                html = base64.urlsafe_b64decode(part["body"]["data"]).decode("utf-8", errors="ignore")
                return BeautifulSoup(html, "html.parser").get_text(separator=" ", strip=True)
            elif "parts" in part:
                text = extract_body(part)
                if text:
                    return text
    elif "body" in payload and "data" in payload["body"]:
        raw = base64.urlsafe_b64decode(payload["body"]["data"]).decode("utf-8", errors="ignore")
        return BeautifulSoup(raw, "html.parser").get_text(separator=" ", strip=True)
    return ""


def fetch_unprocessed_ids(service, conn):
    c = conn.cursor()
    c.execute("SELECT msg_id FROM raw_emails")
    processed = {row[0] for row in c.fetchall()}

    all_ids = []
    page_token = None
    while True:
        res = service.users().messages().list(
            userId="me", q=GMAIL_QUERY, pageToken=page_token, maxResults=500
        ).execute()
        for m in res.get("messages", []):
            if m["id"] not in processed:
                all_ids.append(m["id"])
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return all_ids


# --- 3. LOCAL OLLAMA EXTRACTION ---
def classify_email_local(msg_data) -> Optional[EmailExtraction]:
    prompt = (
        "You are a strict JSON data extractor. Output ONLY a single valid JSON object—no markdown, no explanation, no intro text.\n"
        "Use these exact keys:\n"
        '{"is_job_application_related": boolean, "company_name": string, "job_role": string, "job_id": string or null, '
        '"status": "Applied" | "Round 2 / Assessment" | "Interview" | "Offer" | "Rejected", "action_summary": string}\n\n'
        "Rules:\n"
        "- is_job_application_related: true ONLY for real job application confirmations, test/OA invites, interviews, offers, or rejections. false for job alerts, newsletters, or college circulars.\n"
        "- company_name: clean hiring company name (e.g. 'Stripe', not 'Stripe via Greenhouse').\n"
        "- job_role: exact role applied for, or 'Unknown Role' if missing.\n"
        "- job_id: requisition/job ID if present, else null.\n\n"
        f"Subject: {msg_data['subject']}\n"
        f"Date: {msg_data['date']}\n"
        f"Body:\n{msg_data['body'][:1500]}"
    )
    try:
        response = ollama.chat(
            model=OLLAMA_MODEL,
            messages=[{"role": "user", "content": prompt}],
            format="json",
            think=False,
            options={"temperature": 0.0},
        )
        raw_text = response.message.content.strip()
        # Extract JSON object even if the model wraps it in markdown or extra text
        match = re.search(r"\{.*\}", raw_text, re.DOTALL)
        if not match:
            raise ValueError(f"No JSON object found in response: {raw_text[:80]}")
        return EmailExtraction.model_validate_json(match.group(0))
    except Exception as e:
        print(f"Error on {msg_data['id']}: {e}")
        return None


def process_all(service, conn, msg_ids):
    total = len(msg_ids)
    batch_size = 50

    for i in range(0, total, batch_size):
        chunk = msg_ids[i : i + batch_size]
        raw_batch = []

        def callback(request_id, response, exception):
            if exception is None and response:
                headers = {h["name"].lower(): h["value"] for h in response["payload"]["headers"]}
                internal_ts = int(response.get("internalDate", 0)) / 1000
                iso_date = datetime.fromtimestamp(internal_ts).strftime("%Y-%m-%d")
                raw_batch.append({
                    "id": response["id"],
                    "thread_id": response["threadId"],
                    "date": iso_date,
                    "subject": headers.get("subject", ""),
                    "body": extract_body(response["payload"]),
                })

        batch = service.new_batch_http_request(callback=callback)
        for mid in chunk:
            batch.add(service.users().messages().get(userId="me", id=mid, format="full"))
        batch.execute()

        c = conn.cursor()
        for idx, msg_data in enumerate(raw_batch, start=1):
            parsed = classify_email_local(msg_data)
            if parsed is None:
                continue
            c.execute(
                """INSERT OR REPLACE INTO raw_emails VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    msg_data["id"],
                    msg_data["thread_id"],
                    msg_data["date"],
                    msg_data["subject"],
                    1 if parsed.is_job_application_related else 0,
                    parsed.company_name.strip(),
                    parsed.job_role.strip(),
                    parsed.job_id.strip().upper() if parsed.job_id else None,
                    parsed.status,
                    parsed.action_summary.strip(),
                ),
            )
            if (i + idx) % 25 == 0 or (i + idx) == total:
                conn.commit()
                print(f"Processed {i + idx} / {total} emails...")
        conn.commit()


# --- 4. MATCHING & CONSOLIDATION ---
def consolidate_applications(conn):
    c = conn.cursor()
    c.execute("""
        SELECT msg_id, thread_id, email_date, company, role, job_id, status, action_summary
        FROM raw_emails
        WHERE is_relevant = 1
        ORDER BY email_date ASC
    """)
    rows = c.fetchall()

    STATUS_RANK = {
        "Applied": 1,
        "Round 2 / Assessment": 2,
        "Interview": 3,
        "Rejected": 4,
        "Offer": 5,
    }

    applications = []

    for msg_id, thread_id, email_date, company, role, job_id, status, summary in rows:
        norm_comp = re.sub(r"[^a-z0-9]", "", company.lower())
        matched_app = None

        # Tier 1: Exact Gmail Thread ID match
        for app in applications:
            if thread_id in app["threads"]:
                matched_app = app
                break

        # Tier 2: Company + Job ID match
        if not matched_app and job_id:
            for app in applications:
                if app["norm_comp"] == norm_comp and app["job_id"] == job_id:
                    matched_app = app
                    break

        # Tier 3: Fuzzy Company + Role match within 120 days
        if not matched_app:
            for app in applications:
                if app["norm_comp"] == norm_comp:
                    days_diff = abs(
                        (datetime.strptime(email_date, "%Y-%m-%d") - datetime.strptime(app["applied_date"], "%Y-%m-%d")).days
                    )
                    if days_diff <= 120 and (
                        fuzz.token_sort_ratio(role.lower(), app["role"].lower()) >= 75
                        or role == "Unknown Role"
                        or app["role"] == "Unknown Role"
                    ):
                        matched_app = app
                        break

        if matched_app:
            matched_app["threads"].add(thread_id)
            if not matched_app["job_id"] and job_id:
                matched_app["job_id"] = job_id
            if matched_app["role"] == "Unknown Role" and role != "Unknown Role":
                matched_app["role"] = role
            if STATUS_RANK[status] >= STATUS_RANK[matched_app["status"]] or email_date >= matched_app["last_date"]:
                matched_app["status"] = status
                matched_app["notes"] = f"[{email_date}] {summary}"
                matched_app["last_date"] = email_date
        else:
            applications.append({
                "norm_comp": norm_comp,
                "company": company,
                "role": role,
                "job_id": job_id,
                "applied_date": email_date,
                "last_date": email_date,
                "status": status,
                "notes": f"[{email_date}] {summary}",
                "threads": {thread_id},
            })

    applications.sort(key=lambda x: x["applied_date"], reverse=True)
    return applications


# --- 5. EXPORT TO EXCEL ---
def export_to_excel(applications):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Job Tracker"

    headers = [
        "S.No.",
        "Company Name",
        "Job Role",
        "Job ID",
        "Applied Date",
        "Status",
        "Notes / Next Action",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    STATUS_COLORS = {
        "Rejected": "FEE2E2",
        "Round 2 / Assessment": "FEF3C7",
        "Interview": "DBEAFE",
        "Offer": "D1FAE5",
        "Applied": "F3F4F6",
    }

    for idx, app in enumerate(applications, start=1):
        row = [
            idx,
            app["company"],
            app["role"],
            app["job_id"] or "N/A",
            app["applied_date"],
            app["status"],
            app["notes"],
        ]
        ws.append(row)
        status_cell = ws.cell(row=idx + 1, column=6)
        fill_hex = STATUS_COLORS.get(app["status"], "FFFFFF")
        status_cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
        status_cell.font = Font(bold=True)

    col_widths = [8, 24, 34, 16, 15, 22, 55]
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(applications) + 1}"

    wb.save(EXCEL_PATH)
    print(f"Saved {len(applications)} consolidated applications to {EXCEL_PATH}")


def main():
    conn = init_db()
    service = get_gmail_service()
    print("Scanning Gmail for matching messages...")
    new_ids = fetch_unprocessed_ids(service, conn)
    print(f"Found {len(new_ids)} new emails to process.")
    if new_ids:
        process_all(service, conn, new_ids)
    apps = consolidate_applications(conn)
    export_to_excel(apps)
    conn.close()


if __name__ == "__main__":
    main()