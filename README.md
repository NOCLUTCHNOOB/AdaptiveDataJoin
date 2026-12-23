# AdaptiveDataJoin

[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![Testing](https://img.shields.io/badge/tests-pytest-green.svg)](https://docs.pytest.org/)
[![Microsoft Graph](https://img.shields.io/badge/API-Microsoft%20Graph-0078D4.svg)](https://learn.microsoft.com/en-us/graph/)

A modular, memory-efficient Python engine for matching records across Excel workbooks using streaming hash-set joins, generating consolidated multi-sheet reports, and automating report distribution via OneDrive and Microsoft Graph.

---

## Overview

Organizations routinely reconcile records split across separate Excel workbooks—such as customer directories and transaction logs—linked by a shared reference identifier. Conventional scripts either load entire spreadsheets into memory or flatten joins in ways that duplicate rows unnecessarily.

**AdaptiveDataJoin** solves this with a clean, extensible architecture:
- **Streams Excel I/O** using `openpyxl` read-only and write-only modes so full datasets are never loaded into RAM.
- **Preserves original schemas** by outputting a single workbook with two worksheets (`File_A_Matches` and `File_B_Matches`), avoiding many-to-many row explosion.
- **Automates end-to-end delivery** by uploading the report once to OneDrive, generating a view-only sharing link, validating authorized recipient addresses, and emailing the link via Microsoft Graph.
- **Separates orchestration from execution** behind a common `MatchingEngine` interface, allowing alternative engines (e.g., `pandas`, C++, or out-of-core disk joins) to be plugged in and benchmarked without changing application logic.

---

## Key Features

### Phase 1: Streaming Matching Foundation
- **3-Pass Hash-Set Join:** Automatically identifies the smaller workbook to build an in-memory key hash set, then streams both files to extract all matching records (including duplicates).
- **Type-Safe Key Normalization:** Normalizes inconsistent Excel cell types (`351`, `351.0`, `" 351 "`) so formatting discrepancies do not cause missed matches.
- **Pre-Flight Workbook Inspection:** Validates file paths, supported extensions (`.xlsx`, `.xlsm`), worksheet names, and required key columns before processing begins.
- **Strategy Pattern Interface:** All matching implementations inherit from `MatchingEngine` to guarantee drop-in compatibility and consistent output verification.

### Phase 2: End-to-End Cloud Automation
- **Microsoft Graph Authentication:** Uses MSAL Device Code Flow with local token caching (`.msal_token_cache.bin`) for seamless re-runs without repeated logins.
- **Adaptive OneDrive Upload:** Uses single-request uploads for reports under 4 MB and automatically switches to resumable 3.2 MB chunked upload sessions for larger workbooks.
- **Recipient Filtering & Authorization:** Extracts email addresses from matched records, supports comma/semicolon-separated cells, removes duplicates, validates email syntax, and enforces optional domain allowlists (`ALLOWED_EMAIL_DOMAINS`).
- **Execution Logging:** Writes structured run summaries, rejected email warnings, and per-recipient delivery statuses to `logs/execution.log` and stdout.

---

## Algorithm & Complexity

Let $m$ be the row count of the smaller workbook, $n$ be the row count of the larger workbook ($n \ge m$), and $u$ be the number of unique reference keys in the smaller workbook.

1. **Pass 1 — Build Hash Set:** Stream the smaller dataset and store normalized reference keys in a Python `set`.  
   *Time:* $O(m)$ | *Auxiliary Memory:* $O(u)$
2. **Pass 2 — Stream Larger Dataset:** Stream the larger dataset, test membership against the hash set in expected $O(1)$ time, record matched keys, and stream matching rows directly to the output workbook.  
   *Time:* $O(n)$
3. **Pass 3 — Extract Smaller Dataset Matches:** Re-stream the smaller dataset and write all rows whose key exists in the matched-keys set.  
   *Time:* $O(m)$

- **Total Time Complexity:** $O(n + m) = O(n)$ (assuming bounded row widths and expected $O(1)$ hashing, excluding output serialization)
- **Auxiliary Memory Complexity:** $O(u)$ — stores only unique keys rather than full spreadsheet rows.

---

## Project Structure

```text
AdaptiveDataJoin/
├── src/
│   ├── __init__.py
│   ├── inspector.py     # Workbook validation, header resolution, metadata extraction
│   ├── matcher.py       # MatchingEngine ABC, key normalization, StreamingEngine
│   ├── report.py        # Write-only two-sheet Excel report writer
│   ├── cloud.py         # MSAL authentication, OneDrive simple/chunked upload & sharing
│   └── mailer.py        # Email extraction, validation, allowlist checks & Graph delivery
├── tests/
│   ├── test_phase1.py   # Streaming join, normalization, and inspector tests
│   └── test_phase2.py   # Recipient filtering and mocked Microsoft Graph tests
├── main.py              # CLI workflow coordinator & logging setup
├── requirements.txt
└── .env.example
```

---

## Installation

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/](https://github.com/)<your-username>/AdaptiveDataJoin.git
   cd AdaptiveDataJoin
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv .venv
   # Windows
   .venv\Scripts\activate
   # macOS / Linux
   source .venv/bin/activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

---

## Usage

### Phase 1: Local Streaming Match

Run the matching engine locally without triggering cloud upload or emails:

```bash
python main.py \
  --file-a data/customers.xlsx \
  --file-b data/transactions.xlsx \
  --key "Reference Number" \
  --output output/consolidated_report.xlsx
```

#### CLI Arguments

| Flag | Required | Default | Description |
| :--- | :---: | :--- | :--- |
| `--file-a` | Yes | — | Path to the first input Excel file (`.xlsx`, `.xlsm`) |
| `--file-b` | Yes | — | Path to the second input Excel file (`.xlsx`, `.xlsm`) |
| `--key` | Yes | — | Column header name used to match records |
| `--output` | No | `output/consolidated_report.xlsx` | Destination path for the consolidated workbook |
| `--sheet-a` | No | First worksheet | Specific worksheet name to read from File A |
| `--sheet-b` | No | First worksheet | Specific worksheet name to read from File B |
| `--distribute` | No | `False` | Enable Phase 2 OneDrive upload and email distribution |
| `--email-col` | No | `Email` | Column containing recipient email addresses (used with `--distribute`) |

---

### Phase 2: OneDrive Upload & Email Distribution

#### 1. Register a Microsoft Entra App
1. Open the [Microsoft Entra admin center](https://entra.microsoft.com/) and register a new application.
2. Under **Authentication**, enable **Allow public client flows**.
3. Under **API permissions**, add the following **Microsoft Graph (Delegated)** permissions:
   - `Files.ReadWrite`
   - `Mail.Send`

#### 2. Configure Environment Variables
Copy `.env.example` to `.env` and fill in your values:

```env
AZURE_CLIENT_ID=your-azure-app-client-id
AZURE_TENANT_ID=common
ONEDRIVE_FOLDER=AdaptiveDataJoinReports
SHARE_LINK_SCOPE=organization
# Comma-separated list of allowed recipient domains (leave blank to permit all valid emails)
ALLOWED_EMAIL_DOMAINS=company.com
```

> **Personal Microsoft Accounts:** Set `SHARE_LINK_SCOPE=anonymous` if your account is not part of a Microsoft 365 organization tenant.

#### 3. Run End-to-End Automation
```bash
python main.py \
  --file-a data/customers.xlsx \
  --file-b data/transactions.xlsx \
  --key "Reference Number" \
  --email-col "Email" \
  --distribute
```

On the first run, the terminal prints a Microsoft device login URL and code. Once authenticated, the token is cached locally for future executions.

---

## Running Tests

Unit and mocked integration tests cover workbook validation, mixed-type key matching, duplicate preservation, recipient filtering, OneDrive uploads, and email delivery:

```bash
pytest -v
```

---

## Security & Privacy Notes

- **Keep secrets out of Git:** Ensure your `.gitignore` includes `.env`, `.msal_token_cache.bin`, `logs/`, `output/`, and `__pycache__/`.
- **Shared report scope:** Because all recipients receive a link to the same consolidated workbook, configure `ALLOWED_EMAIL_DOMAINS` in `.env` and verify that all matched recipients are authorized to view the full output.

---

## Roadmap

- [x] **Phase 1:** Modular inspection, streaming 3-pass hash-set engine, two-sheet report writer, and unit tests
- [x] **Phase 2:** Microsoft Graph OAuth, chunked OneDrive upload, sharing links, recipient validation, and email automation
- [ ] **Phase 3:** Retry mechanisms, idempotent duplicate-email guards, and structured execution history
- [ ] **Phase 4+:** Alternative engines (`PandasEngine`, C++ integration, disk-partitioned joins), cross-engine benchmarking, and resource-aware strategy selection