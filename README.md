# Payment Records Automation

A standalone local-first application for importing and reviewing Excel payment records. It is intentionally separate from `school-bus/` and `college-erp/`; those project files are not changed.

## Current implementation

- FastAPI backend with a small HTML/CSS/JavaScript interface.
- Uploads `.xlsx` and `.xlsm` files and processes every worksheet whose first row matches the supported payment headers. Other worksheets remain unchanged in the processed export. It checks the required column order. It accepts the supplied workbook layout with a leading `Year` column, maps `DUES` to `DUE AMOUNT` and `SPECIAL REMARKS` to `SPECIAL REMARK`, and ignores a trailing blank header only when its cells are empty. A missing `SPECIAL REMARK` is added blank. The original upload, including `Year`, remains unchanged.
- Copies the original upload to `data/uploads/` unchanged.
- Carries the prior `ReceiptDate` into blank cells only; explicit workbook dates are preserved. Blank `Remarks` cells inherit the preceding nonblank remark only while the receipt date is the same; entered remarks are preserved.
- Provides editable `AdmissionNo`, `ReceiptDate`, and `ModeOfPayment` fields in the review table. Blank AdmissionNo and ModeOfPayment cells inherit the most recent preceding value until a different nonblank value appears; filled rows are marked in the preview and recorded in the audit log so the associations can be reviewed before approval.
- Keeps remaining payment fields read-only and unchanged; `AdmissionNo`, `ModeOfPayment`, and same-date `Remarks` are the explicitly requested fill-down exceptions. The processed download expands merged data cells so each payment occupies its own row.
- Highlights validation problems; cheque number and date are required for Cheque mode.
- Saves batches and change/approval events to local SQLite and exports a separate processed copy of the original workbook, preserving its sheets and cell formatting. `ReceiptDate` is written as an Excel date with `dd mmm yyyy` display format; the original upload remains unchanged.
- Provides current-upload-only summary totals and readable mode/date/AdmissionNo breakdowns; the summaries clear on page refresh.

## Run locally

Requires Python 3.10+.

```sh
cd payment-automation
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
uvicorn app:app --host 127.0.0.1 --port 8000
```

Open <http://edusync.local:8000> after adding `127.0.0.1 edusync.local` to the computer's hosts file. The service stays bound to localhost; `http://127.0.0.1:8000` also remains available. Local files are stored in `data/`; set `PAYMENT_DATA_DIR` to use a different private data directory.

## Important limits

- Admission number format is not guessed. Currently the app flags blank values; configure a format only after the organization supplies its rule.
- Mode options are the initial requested list and are currently code-configured, not an administrator-managed settings screen.
- Company API submission is disabled. No endpoint, credentials, authentication method, payload shape, or idempotency contract was supplied. Obtain the official IT specification before implementing this adapter.
- Approval records the user action locally but does not submit externally.
- SQLite is suitable for a local single-user prototype. Before multi-user or production use, add authenticated access, authorization, CSRF protections, upload limits, retention/backup policy, PostgreSQL, and reviewed audit controls.
- No real payment or student information should be used until those deployment controls are in place.
