# Inbox-to-Offer: Automated Gmail Job Application Tracker

An automated, crash-safe Python pipeline that scans thousands of Gmail messages, extracts structured application metadata using LLMs (Google Gemini or local Ollama), reconciles multi-stage recruiting threads via 3-tier entity resolution, and exports a color-coded Excel tracker.

---

## How It Works

1. **Targeted Ingestion (Gmail API):** Queries Gmail using read-only OAuth 2.0 (`gmail.readonly`) with ATS-aware keyword filters to pull only relevant recruiting emails while ignoring general inbox noise.
2. **Structured LLM Extraction:** Strips HTML payloads down to clean text and passes batched emails through **Gemini** (with Pydantic schema validation) or local **Ollama** to classify genuine application events (`Applied`, `Round 2 / Assessment`, `Interview`, `Offer`, `Rejected`) and filter out job board digests/newsletters.
3. **3-Tier Entity Resolution (SQLite):** Links separate emails belonging to the same application lifecycle across different ATS sender domains (`greenhouse.io`, `lever.co`, `workday`, `ashbyhq.com`) using:
   - **Tier 1:** Exact Gmail `Thread-ID` matching
   - **Tier 2:** `Normalized(Company) + Requisition/Job ID` matching
   - **Tier 3:** Fuzzy `Company + Role Title` matching (`RapidFuzz`) within a 120-day window
4. **Incremental Checkpointing & Excel Export:** Stores processed `Message-ID`s in a local SQLite database (`jobs.db`) so interrupted runs resume seamlessly, and generates a formatted `.xlsx` tracker (`job_applications.xlsx`) with status-based color coding and auto-filters.

---

## Output Schema (`job_applications.xlsx`)

| Column | Description |
| :--- | :--- |
| **S.No.** | Row index sorted by most recent application date |
| **Company Name** | Cleaned hiring company name (stripped of ATS wrappers) |
| **Job Role** | Extracted role/internship title |
| **Job ID** | ATS requisition ID (`N/A` if omitted by sender) |
| **Applied Date** | Date of initial application confirmation (`YYYY-MM-DD`) |
| **Status** | Current lifecycle stage (`Applied`, `Round 2 / Assessment`, `Interview`, `Offer`, `Rejected`) |
| **Notes / Next Action** | Latest dated action summary (e.g., assessment deadlines or rejection stage) |

---

## Setup & Usage

### 1. Prerequisites
- Python 3.10+
- A Google Cloud Project with the **Gmail API** enabled and OAuth 2.0 Desktop credentials downloaded as `credentials.json`
- A **Gemini API Key** from [Google AI Studio](https://aistudio.google.com/) (or a local [Ollama](https://ollama.com/) instance)

### 2. Installation
```bash
git clone [https://github.com/](https://github.com/)<your-username>/inbox-to-offer.git
cd inbox-to-offer

python3 -m venv venv
source venv/bin/activate

pip install google-api-python-client google-auth-httplib2 google-auth-oauthlib \
            google-genai pydantic beautifulsoup4 rapidfuzz openpyxl
```

### 3. Configuration & Run
Place your credentials.json in the project root, set your API key, and run:

```Bash
export GEMINI_API_KEY="your_api_key_here"
python tracker.py
```
- On the first run, a browser window will open to authorize read-only Gmail access and generate token.json.

- Subsequent runs only fetch newly arrived emails and update existing application rows in job_applications.xlsx.

### Tech Stack
- Language: Python 3

- APIs & AI: Gmail REST API (Batch HTTP Requests), Google GenAI SDK (gemini-3.8-flash), Pydantic

- Data & Matching: SQLite3, RapidFuzz, BeautifulSoup4, OpenPyXL