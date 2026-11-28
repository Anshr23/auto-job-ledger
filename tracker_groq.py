import os
import re
import time
import base64
import sqlite3
from datetime import datetime
from typing import Optional, Literal, List
from bs4 import BeautifulSoup
from pydantic import BaseModel, Field, field_validator
from rapidfuzz import fuzz
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from groq import Groq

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

# Each model gets its own 200K tokens/day & 8K tokens/min free quota on your key
MODELS = [
    "openai/gpt-oss-20b",
    "qwen/qwen3.8-27b",
    "openai/gpt-oss-120b",
]
EMAILS_PER_API_CALL = 8        # ~1,800 tokens per request
SECONDS_BETWEEN_CALLS = 18.0   # Stays strictly under 8,000 TPM per model

if not os.environ.get("GROQ_API_KEY"):
    raise RuntimeError("GROQ_API_KEY is not set! Run: export GROQ_API_KEY='gsk_...' first.")

client = Groq()


# --- STRUCTURED OUTPUT SCHEMA ---
class SingleEmailResult(BaseModel):
    msg_id: str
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

    @field_validator("job_id", mode="before")
    @classmethod
    def clean_job_id(cls, v):
        if not v:
            return None
        s = str(v).strip().upper()
        return None if s in {"", "NONE", "NULL", "N/A", "NA"} else s

    @field_validator("action_summary", mode="before")
    @classmethod
    def clean_summary(cls, v):
        return str(v).strip() if v else ""

    @field_validator("status", mode="before")
    @classmethod
    def fallback_status(cls, v):
        valid = {"Applied", "Round 2 / Assessment", "Interview", "Offer", "Rejected"}
        return v if v in valid else "Applied"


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
            if part.get("mimeType") == "text/plain" and "data" in part.get("body", {}):
                return base64.urlsafe_b64decode(part["body"]["data"]).decode("utf-8", errors="ignore")
        for part in payload["parts"]:
            if part.get("mimeType") == "text/html" and "data" in part.get("body", {}):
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


# --- 3. GROQ BATCH EXTRACTION WITH AUTO-MODEL FALLBACK ---
current_model_idx = 0


def classify_chunk_with_retry(chunk_data):
    global current_model_idx

    prompt_blocks = []
    for item in chunk_data:
        prompt_blocks.append(
            f"--- EMAIL ---\n"
            f"msg_id: {item['id']}\n"
            f"From: {item['sender']}\n"
            f"Date: {item['date']}\n"
            f"Subject: {item['subject']}\n"
            f"Body: {item['body'][:800]}"
        )

    system_msg = (
        "You extract job application tracking data from emails and output ONLY valid JSON.\n"
        'Return JSON in this exact format: {"results": [{"msg_id": "...", "is_job_application_related": true/false, '
        '"company_name": "...", "job_role": "...", "job_id": null or "...", '
        '"status": "Applied"|"Round 2 / Assessment"|"Interview"|"Offer"|"Rejected", "action_summary": "..."}]}\n'
        "Rules:\n"
        "- is_job_application_related: true ONLY for actual personal job/internship applications, OAs/tests, interviews, offers, or rejections. False for job alerts, newsletters, marketing, or bank emails.\n"
        "- company_name: clean hiring company name (e.g., 'Stripe', not 'Stripe via Greenhouse').\n"
        "- job_role: exact role applied for, or 'Unknown Role' if omitted.\n"
        "- job_id: requisition/job ID if present, else null."
    )
    user_msg = f"Extract 1 object per email ({len(chunk_data)} total):\n\n" + "\n\n".join(prompt_blocks)

    parse_attempts = 0
    tpd_cycles = 0

    while True:
        model_name = MODELS[current_model_idx]
        try:
            kwargs = {
                "model": model_name,
                "messages": [
                    {"role": "system", "content": system_msg},
                    {"role": "user", "content": user_msg},
                ],
                "response_format": {"type": "json_object"},
                "temperature": 0.0,
            }
            if "gpt-oss" in model_name:
                kwargs["reasoning_effort"] = "low"

            response = client.chat.completions.create(**kwargs)
            raw_json = response.choices[0].message.content
            match = re.search(r"\{.*\}", raw_json, re.DOTALL)
            if not match:
                raise ValueError("No JSON object returned")
            parsed = BatchExtraction.model_validate_json(match.group(0))
            return parsed.results
        except Exception as e:
            err_str = str(e)
            status_code = getattr(e, "status_code", None)

            if status_code == 404 or "model_not_found" in err_str:
                raise RuntimeError(f"Invalid model {model_name}: {err_str}")

            if "tokens per day" in err_str.lower() or "tpd" in err_str.lower():
                next_idx = (current_model_idx + 1) % len(MODELS)
                print(f"TPD limit on {model_name}. Switching to {MODELS[next_idx]}...")
                current_model_idx = next_idx
                tpd_cycles += 1
                if tpd_cycles >= len(MODELS):
                    print("All models at TPD cap. Sleeping 5 minutes for rolling quota reset...")
                    time.sleep(300)
                    tpd_cycles = 0
                else:
                    time.sleep(5)
                continue

            if status_code in (429, 503) or "rate_limit" in err_str.lower():
                print(f"TPM rate limit on {model_name}. Sleeping 30s...")
                time.sleep(30)
            else:
                parse_attempts += 1
                if parse_attempts >= 5:
                    print(f"Skipping unparseable batch after 5 attempts on {model_name}: {e}")
                    return []
                print(f"Parse retry ({parse_attempts}/5) on {model_name}: {e}")
                time.sleep(3)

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
                    "sender": headers.get("from", ""),
                    "subject": headers.get("subject", ""),
                    "body": extract_body(response["payload"]),
                }

        batch = service.new_batch_http_request(callback=callback)
        for mid in chunk_ids:
            batch.add(service.users().messages().get(userId="me", id=mid, format="full"))
        batch.execute()

        if not raw_batch:
            continue

        batch_items = list(raw_batch.values())
        start_t = time.time()
        results = classify_chunk_with_retry(batch_items)

        c = conn.cursor()
        for idx, res in enumerate(results):
            orig = raw_batch.get(res.msg_id)
            if not orig and len(results) == len(batch_items):
                orig = batch_items[idx]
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
                    res.company_name,
                    res.job_role,
                    res.job_id,
                    res.status,
                    res.action_summary,
                ),
            )
        conn.commit()

        done = min(i + EMAILS_PER_API_CALL, total)
        print(f"[{MODELS[current_model_idx]}] Processed {done} / {total} emails...")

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
        if not company or company.strip().lower() in {"unknown", "n/a", "none", ""}:
            continue

        norm_comp = re.sub(r"[^a-z0-9]", "", company.lower())
        if not norm_comp:
            continue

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
        if not matched_app and role != "Unknown Role":
            for app in applications:
                if app["norm_comp"] == norm_comp and app["role"] != "Unknown Role":
                    days_diff = abs(
                        (
                            datetime.strptime(email_date, "%Y-%m-%d")
                            - datetime.strptime(app["applied_date"], "%Y-%m-%d")
                        ).days
                    )
                    if days_diff <= 120 and fuzz.token_sort_ratio(role.lower(), app["role"].lower()) >= 78:
                        matched_app = app
                        break

        if matched_app:
            matched_app["threads"].add(thread_id)
            if not matched_app["job_id"] and job_id:
                matched_app["job_id"] = job_id
            if matched_app["role"] == "Unknown Role" and role != "Unknown Role":
                matched_app["role"] = role

            if STATUS_RANK[status] > STATUS_RANK[matched_app["status"]]:
                matched_app["status"] = status
                matched_app["notes"] = f"[{email_date}] {summary}"
                matched_app["last_date"] = email_date
            elif STATUS_RANK[status] == STATUS_RANK[matched_app["status"]] and email_date >= matched_app["last_date"]:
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