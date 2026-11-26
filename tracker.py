import os
import re
import time
import base64
import sqlite3
from datetime import datetime
from typing import Optional, Literal, List
from bs4 import BeautifulSoup
from pydantic import BaseModel, Field
from rapidfuzz import fuzz
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from google import genai

# --- CONFIGURATION ---
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]
GMAIL_QUERY = (
    'after:2024/11/27 ("application" OR "applied" OR "interview" OR '
    '"assessment" OR "round" OR "unfortunately" OR "next steps" OR "candidacy")'
)
DB_PATH = "jobs.db"
EXCEL_PATH = "job_applications.xlsx"
EMAILS_PER_API_CALL = 15       # Bundles 15 emails into 1 request (218 calls total for 3,262 emails)
SECONDS_BETWEEN_CALLS = 13.0   # Strictly stays under 5 RPM free-tier limit

client = genai.Client()


# --- STRUCTURED OUTPUT SCHEMA ---
class SingleEmailResult(BaseModel):
    msg_id: str = Field(description="Exact msg_id provided in the input for this email.")
    is_job_application_related: bool = Field(
        description="True ONLY if this is an actual job application confirmation, test/OA invite, interview round, offer, or rejection. False for job alerts, LinkedIn newsletters, or spam."
    )
    company_name: str = Field(
        description="Clean hiring company name (e.g., 'Stripe', not 'Stripe via Greenhouse')."
    )
    job_role: str = Field(
        description="Job title/role applied for (e.g., 'Software Engineer Intern'). Use 'Unknown Role' if not stated."
    )
    job_id: Optional[str] = Field(
        default=None,
        description="Requisition or Job ID (e.g., 'JR10482', 'REQ-991'). Null if none present.",
    )
    status: Literal["Applied", "Round 2 / Assessment", "Interview", "Offer", "Rejected"]
    action_summary: str = Field(
        description="Short 1-line note of what happened or what to do next (e.g., 'Application submitted', 'Round 2 HackerRank invite — check deadline', 'Rejected after screening')."
    )


class BatchExtraction(BaseModel):
    results: List[SingleEmailResult]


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


# --- 3. RATE-SAFE BATCH LLM EXTRACTION ---
def classify_chunk_with_retry(chunk_data):
    prompt_blocks = []
    for item in chunk_data:
        prompt_blocks.append(
            f"--- EMAIL START ---\n"
            f"msg_id: {item['id']}\n"
            f"Date: {item['date']}\n"
            f"Subject: {item['subject']}\n"
            f"Body: {item['body'][:1200]}\n"
            f"--- EMAIL END ---"
        )
    full_prompt = (
        f"Analyze these {len(chunk_data)} emails and return one structured result per msg_id:\n\n"
        + "\n\n".join(prompt_blocks)
    )

    for attempt in range(5):
        try:
            response = client.models.generate_content(
                model="gemini-3.8-flash",
                contents=full_prompt,
                config={
                    "response_mime_type": "application/json",
                    "response_schema": BatchExtraction,
                    "temperature": 0.0,
                },
            )
            parsed = BatchExtraction.model_validate_json(response.text)
            return parsed.results
        except Exception as e:
            err_str = str(e)
            if "429" in err_str or "503" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                wait_sec = 30 * (attempt + 1)
                print(f"Rate limit / high demand hit. Sleeping {wait_sec}s before retry...")
                time.sleep(wait_sec)
            else:
                print(f"Unexpected error on batch: {e}")
                return []
    return []


def process_all(service, conn, msg_ids):
    total = len(msg_ids)
    for i in range(0, total, EMAILS_PER_API_CALL):
        chunk_ids = msg_ids[i : i + EMAILS_PER_API_CALL]
        raw_batch = {}

        def callback(request_id, response, exception):
            if exception is None and response:
                headers = {h["name"].lower(): h["value"] for h in response["payload"]["headers"]}
                internal_ts = int(response.get("internalDate", 0)) / 1000
                iso_date = datetime.fromtimestamp(internal_ts).strftime("%Y-%m-%d")
                raw_batch[response["id"]] = {
                    "id": response["id"],
                    "thread_id": response["threadId"],
                    "date": iso_date,
                    "subject": headers.get("subject", ""),
                    "body": extract_body(response["payload"]),
                }

        batch = service.new_batch_http_request(callback=callback)
        for mid in chunk_ids:
            batch.add(service.users().messages().get(userId="me", id=mid, format="full"))
        batch.execute()

        if not raw_batch:
            continue

        start_t = time.time()
        results = classify_chunk_with_retry(list(raw_batch.values()))

        c = conn.cursor()
        for res in results:
            orig = raw_batch.get(res.msg_id)
            if not orig:
                continue
            c.execute(
                """INSERT OR REPLACE INTO raw_emails VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    orig["id"],
                    orig["thread_id"],
                    orig["date"],
                    orig["subject"],
                    1 if res.is_job_application_related else 0,
                    res.company_name.strip(),
                    res.job_role.strip(),
                    res.job_id.strip().upper() if res.job_id else None,
                    res.status,
                    res.action_summary.strip(),
                ),
            )
        conn.commit()

        done = min(i + EMAILS_PER_API_CALL, total)
        print(f"Processed {done} / {total} emails...")

        # Pace requests to stay strictly under 5 RPM free tier
        elapsed = time.time() - start_t
        if done < total and elapsed < SECONDS_BETWEEN_CALLS:
            time.sleep(SECONDS_BETWEEN_CALLS - elapsed)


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