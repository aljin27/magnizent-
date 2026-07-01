# Magnizent v2 — Audit Follow-up Automation Tool

A desktop GUI tool that automates supplier audit follow-up emails and scheduling comments across two SR audit process types: **IAA** (Industry Association Audit) and **AMA** (Amazon Manufacturing Audit).

---

## What It Does

| Tab | Function |
|-----|----------|
| **Tab 1: Pre-Check Generator** | Reads an ETLM input file and generates a pre-populated Excel with subject lines, email bodies, and attachment lists for each supplier row |
| **Tab 2: Paragon Sender** | Uses Selenium to open a Paragon case management UI, creates new cases (R1) or replies to existing ones (R2–R5), fills recipients/subject/body, attaches files, and annotates cases |
| **Tab 3: Rosebread Scheduler** | Connects to an existing Chrome session and automatically fills scheduling comments in the Rosebread audit tool |

---

## Setup

### 1. Configure Internal URLs and Queue Emails

Before running, edit the constants at the top of `src/magnizent.py`:

```python
# Case management base URL
PARAGON_BASE_URL = "https://your-paragon-instance.example.com"

# Scheduling tool URL
ROSEBREAD_BASE_URL = "https://your-rosebread-instance.example.com"

# Queue email defaults (shown in GUI; can also be typed in)
IAA_QUEUE_EMAIL = "your-iaa-queue@example.com"
AMA_QUEUE_EMAIL = "your-ama-queue@example.com"
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. ChromeDriver

Ensure `chromedriver` is installed and matches your Chrome version.
[Download here](https://chromedriver.chromium.org/downloads) or use `webdriver-manager`.

### 4. Run

```bash
python src/magnizent.py
```

---

## Tab 1: Pre-Check File Generator

**Input:** ETLM Excel file with columns:
- `audit_id`, `companyname`, `siteid`, `sitename`, `sitelocation`
- `planned_audit_month`, `auditstatus`, `scheduletype`

**Output:** Pre-check Excel in `output/` with:
- `To`, `CC`, `Subject`, `Body`, `Attachment`, `CaseID`, `Status`, `SentDate`

Supports **Reminder types 1–5** and **process types IAA / AMA**.

Multilingual email bodies are auto-generated based on `sitelocation` (CN → adds Chinese body, VN → Vietnamese, ES/MX/HN → Spanish).

---

## Tab 2: Paragon Email Sender

**Input:** Pre-check Excel from Tab 1 (or any Excel with the required columns).

**Reminder behaviour:**

| Reminder | Action |
|----------|--------|
| R1 | Creates new case, selects queue, fills annotation + To/CC/Subject/Body, attaches files |
| R2 | Replies to existing case (requires `CaseID`), adds annotation |
| R3–R5 | Replies to existing case, clears and replaces To/CC/Subject with new recipients |

Status column is updated to `Sent` / `Failed` after each row. Already-sent rows are skipped.

---

## Tab 3: Rosebread Scheduler

**Input:** Excel with `audit_id`, `siteid`, `sitelocation`, `scheduled_audit_date` columns.

**Flow:**
1. Launch Chrome via the built-in launcher (opens with remote-debugging port 9222)
2. Log in to the scheduling tool in Chrome
3. Click **Test Connection** to verify connectivity
4. Click **START ROSEBREAD** — the tool iterates each row, navigates to the audit page, fills scheduling and audit comments, and saves

---

## Attachment Folder

Place PDF attachments in a folder of your choice and select it in the GUI.
File names must match what's listed in the `Attachment` column of the input Excel (pipe-separated for multiple: `file1.pdf | file2.pdf`).

---

## Project Structure

```
magnizent/
├── README.md
├── LICENSE
├── requirements.txt
├── .gitignore
├── src/
│   └── magnizent.py            # main application
├── sample_input/
│   └── README.md               # ETLM input format description
├── sample_output/
│   └── README.md               # pre-check output format description
└── screenshots/
    └── README.md
```

---

## Notes

- Selenium automation targets specific XPath/CSS selectors for the Paragon UI — these may need updating if the UI version changes.
- The `sr-acc-audit-request` queue identifier in `select_queue_dropdown()` should be updated to match your actual Paragon queue element value.
- The `_launch_rosebread.bat` file is auto-generated at runtime and is excluded from version control.

---

## License

MIT — see [LICENSE](LICENSE).
