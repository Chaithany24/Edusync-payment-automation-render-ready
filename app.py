from __future__ import annotations

import hashlib
import json
from copy import copy
import os
import sqlite3
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from pydantic import BaseModel, Field

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("PAYMENT_DATA_DIR", BASE_DIR / "data")).resolve()
UPLOAD_DIR = DATA_DIR / "uploads"
EXPORT_DIR = DATA_DIR / "exports"
DB_PATH = DATA_DIR / "payments.sqlite3"
for directory in (UPLOAD_DIR, EXPORT_DIR):
    directory.mkdir(parents=True, exist_ok=True)

COLUMNS = [
    "AdmissionNo", "ReceiptDate", "FeeHeadName", "ModeOfPayment", "Amount",
    "Remarks", "AccountNumber", "Bank", "ChequeNumber", "ChequeDate",
    "BankCharges", "DUE AMOUNT", "CONCESSION AMOUNT", "CONCESSION REMARKS",
    "SPECIAL REMARK",
]
MODES = ["Cash", "Online", "Cheque", "NEFT", "RTGS", "UPI", "Other"]
SOURCE_HEADER_ALIASES = {"DUES": "DUE AMOUNT", "SPECIAL REMARKS": "SPECIAL REMARK"}
EDITABLE = {"AdmissionNo", "ReceiptDate", "ModeOfPayment"}

app = FastAPI(title="Payment Records Automation", version="0.1.0")
app.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")


def connect() -> sqlite3.Connection:
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    return db


def initialize_db() -> None:
    with connect() as db:
        db.execute("""CREATE TABLE IF NOT EXISTS batches (
            id TEXT PRIMARY KEY, original_name TEXT NOT NULL, original_path TEXT NOT NULL,
            export_path TEXT, status TEXT NOT NULL, created_at TEXT NOT NULL,
            records_json TEXT NOT NULL, audit_json TEXT NOT NULL DEFAULT '[]'
        )""")


initialize_db()


def json_value(value: Any) -> Any:
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def validate_rows(rows: list[dict[str, Any]], allowed_modes: set[str] | None = None) -> None:
    allowed_modes = allowed_modes or set(MODES)
    for row in rows:
        issues: list[str] = []
        if not str(row.get("AdmissionNo") or "").strip():
            issues.append("AdmissionNo is missing")
        mode = str(row.get("ModeOfPayment") or "").strip()
        if not mode:
            issues.append("ModeOfPayment is missing")
        elif mode not in allowed_modes:
            issues.append("ModeOfPayment is not in the available list")
        if mode == "Cheque":
            if not str(row.get("ChequeNumber") or "").strip():
                issues.append("ChequeNumber is required for Cheque")
            if not row.get("ChequeDate"):
                issues.append("ChequeDate is required for Cheque")
        row["_issues"] = issues


def process_payment_sheet(ws: Any) -> list[dict[str, Any]] | None:
    header = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    raw_header = list(header)
    original_header_count = len(header)
    while header and (header[-1] is None or (isinstance(header[-1], str) and not header[-1].strip())):
        header.pop()
    trailing_blank_columns = original_header_count - len(header)
    normalized_header = [SOURCE_HEADER_ALIASES.get(value.strip(), value.strip()) if isinstance(value, str) else value for value in header]
    has_supported_year_column = bool(normalized_header and normalized_header[0] == "Year")
    mapped_header = normalized_header[1:] if has_supported_year_column else normalized_header
    if header == COLUMNS:
        source_indexes = {name: index for index, name in enumerate(COLUMNS)}
    elif mapped_header == COLUMNS:
        source_indexes = {name: index for index, name in enumerate(normalized_header) if name != "Year"}
    elif has_supported_year_column and mapped_header == COLUMNS[:-1]:
        source_indexes = {name: index for index, name in enumerate(normalized_header) if name != "Year"}
    else:
        return None
    merged_values: dict[tuple[int, int], Any] = {}
    for merged_range in ws.merged_cells.ranges:
        anchor_value = ws.cell(merged_range.min_row, merged_range.min_col).value
        for merged_row in range(merged_range.min_row, merged_range.max_row + 1):
            for merged_column in range(merged_range.min_col, merged_range.max_col + 1):
                if merged_row != merged_range.min_row or merged_column != merged_range.min_col:
                    merged_values[(merged_row, merged_column)] = anchor_value
    rows: list[dict[str, Any]] = []
    carry_date: Any = None
    carry_admission_no: Any = None
    carry_mode: Any = None
    last_remark: Any = None
    last_remark_date: Any = None
    for excel_row, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(value is None for value in values):
            continue
        if trailing_blank_columns and any(value not in (None, "") for value in values[len(header):]):
            raise HTTPException(422, f"Sheet {ws.title}, row {excel_row} has data under a blank extra header")
        record: dict[str, Any] = {}
        for name in COLUMNS:
            source_index = source_indexes.get(name)
            raw_value = values[source_index] if source_index is not None and source_index < len(values) else None
            if raw_value is None and source_index is not None:
                raw_value = merged_values.get((excel_row, source_index + 1))
            if isinstance(raw_value, str) and not raw_value.strip():
                raw_value = None
            record[name] = json_value(raw_value)
        if record["AdmissionNo"] not in (None, ""):
            carry_admission_no = record["AdmissionNo"]
        elif carry_admission_no is not None:
            record["AdmissionNo"] = carry_admission_no
            record["_admission_filled"] = True
        if record["ModeOfPayment"] not in (None, ""):
            carry_mode = record["ModeOfPayment"]
        elif carry_mode is not None:
            record["ModeOfPayment"] = carry_mode
            record["_mode_filled"] = True
        if record["ReceiptDate"] not in (None, ""):
            carry_date = record["ReceiptDate"]
        elif carry_date is not None:
            record["ReceiptDate"] = carry_date
            record["_date_filled"] = True
        if record["ReceiptDate"] != last_remark_date:
            last_remark = None
            last_remark_date = record["ReceiptDate"]
        if record["ReceiptDate"] not in (None, ""):
            if record["Remarks"] in (None, "") and last_remark not in (None, ""):
                record["Remarks"] = last_remark
                record["_remarks_filled"] = True
            elif record["Remarks"] not in (None, ""):
                last_remark = record["Remarks"]
        record["_sheet"] = ws.title
        record["_row"] = excel_row
        record["_id"] = str(uuid.uuid4())
        rows.append(record)
    return rows


def get_batch(batch_id: str) -> dict[str, Any]:
    with connect() as db:
        record = db.execute("SELECT * FROM batches WHERE id = ?", (batch_id,)).fetchone()
    if record is None:
        raise HTTPException(404, "Batch not found")
    return {
        "id": record["id"], "original_name": record["original_name"],
        "status": record["status"], "created_at": record["created_at"],
        "records": json.loads(record["records_json"]), "audit": json.loads(record["audit_json"]),
    }


def store_batch(batch: dict[str, Any], status: str | None = None) -> None:
    with connect() as db:
        db.execute("UPDATE batches SET records_json = ?, audit_json = ?, status = COALESCE(?, status) WHERE id = ?",
                   (json.dumps(batch["records"], ensure_ascii=False), json.dumps(batch["audit"], ensure_ascii=False), status, batch["id"]))


@app.get("/", response_class=HTMLResponse)
def home() -> FileResponse:
    return FileResponse(BASE_DIR / "static" / "index.html")


@app.get("/api/config")
def config() -> dict[str, Any]:
    return {"columns": COLUMNS, "modes": MODES, "api_submission_enabled": False,
            "api_submission_message": "Company API submission is disabled until official IT documentation is configured."}


@app.post("/api/batches/upload")
def upload_workbook(file: UploadFile = File(...)) -> dict[str, Any]:
    if not file.filename or Path(file.filename).suffix.lower() not in {".xlsx", ".xlsm"}:
        raise HTTPException(400, "Upload an .xlsx or .xlsm workbook")
    batch_id = str(uuid.uuid4())
    destination = UPLOAD_DIR / f"{batch_id}{Path(file.filename).suffix.lower()}"
    digest = hashlib.sha256()
    try:
        with destination.open("wb") as out:
            while chunk := file.file.read(1024 * 1024):
                digest.update(chunk)
                out.write(chunk)
        wb = load_workbook(destination, read_only=False, data_only=True)
        if not wb.worksheets:
            wb.close()
            destination.unlink(missing_ok=True)
            raise HTTPException(422, "The workbook has no worksheets")
        rows: list[dict[str, Any]] = []
        processed_sheets: list[str] = []
        for ws in wb.worksheets:
            sheet_rows = process_payment_sheet(ws)
            if sheet_rows is None:
                continue
            processed_sheets.append(ws.title)
            rows.extend(sheet_rows)
        wb.close()
        if not rows:
            destination.unlink(missing_ok=True)
            raise HTTPException(422, "No worksheet with supported payment headers and payment rows was found")
        allowed_modes = set(MODES) | {str(row["ModeOfPayment"]).strip() for row in rows if row.get("ModeOfPayment")}
        validate_rows(rows, allowed_modes)
        now = datetime.now().astimezone().isoformat(timespec="seconds")
        batch = {"id": batch_id, "original_name": Path(file.filename).name, "status": "pending", "created_at": now,
                 "records": rows, "audit": [{"at": now, "action": "uploaded", "sha256": digest.hexdigest(), "rows": len(rows), "worksheets": processed_sheets,
                 "automatic_fill_rows": {"AdmissionNo": [f"{r['_sheet']}!{r['_row']}" for r in rows if r.get("_admission_filled")],
                 "ModeOfPayment": [f"{r['_sheet']}!{r['_row']}" for r in rows if r.get("_mode_filled")],
                 "ReceiptDate": [f"{r['_sheet']}!{r['_row']}" for r in rows if r.get("_date_filled")],
                 "Remarks": [f"{r['_sheet']}!{r['_row']}" for r in rows if r.get("_remarks_filled")]}}]}
        with connect() as db:
            db.execute("INSERT INTO batches (id, original_name, original_path, status, created_at, records_json, audit_json) VALUES (?, ?, ?, ?, ?, ?, ?)",
                       (batch_id, batch["original_name"], str(destination), "pending", now, json.dumps(rows), json.dumps(batch["audit"])))
        return batch
    except HTTPException:
        raise
    except Exception as exc:
        destination.unlink(missing_ok=True)
        raise HTTPException(400, f"Could not read workbook: {exc}") from exc


class EditRequest(BaseModel):
    changes: list[dict[str, Any]] = Field(min_length=1)


@app.patch("/api/batches/{batch_id}/records")
def edit_records(batch_id: str, request: EditRequest) -> dict[str, Any]:
    batch = get_batch(batch_id)
    if batch["status"] != "pending":
        raise HTTPException(409, "Only pending batches can be edited")
    by_id = {row["_id"]: row for row in batch["records"]}
    allowed_modes = set(MODES) | {str(row["ModeOfPayment"]).strip() for row in batch["records"] if row.get("ModeOfPayment")}
    applied: list[dict[str, Any]] = []
    for change in request.changes:
        row = by_id.get(str(change.get("id")))
        field = change.get("field")
        if row is None or field not in EDITABLE:
            raise HTTPException(422, "Only AdmissionNo, ReceiptDate, and ModeOfPayment can be edited")
        old = row.get(field)
        value = change.get("value")
        if field == "ReceiptDate" and value:
            try:
                value = date.fromisoformat(str(value)).isoformat()
            except ValueError as exc:
                raise HTTPException(422, "ReceiptDate must use YYYY-MM-DD") from exc
        elif value is not None:
            value = str(value).strip()
        if field == "ModeOfPayment" and value not in (None, "") and value not in allowed_modes:
            raise HTTPException(422, "ModeOfPayment must be one of the configured or workbook payment modes")
        row[field] = value or None
        row.pop("_date_filled", None) if field == "ReceiptDate" else None
        applied.append({"sheet": row["_sheet"], "row": row["_row"], "field": field, "from": old, "to": row[field]})
    validate_rows(batch["records"], allowed_modes)
    batch["audit"].append({"at": datetime.now().astimezone().isoformat(timespec="seconds"), "action": "edited", "changes": applied})
    store_batch(batch)
    return batch


@app.post("/api/batches/{batch_id}/approve")
def approve_batch(batch_id: str) -> dict[str, Any]:
    batch = get_batch(batch_id)
    if batch["status"] != "pending":
        raise HTTPException(409, "Batch is not pending")
    allowed_modes = set(MODES) | {str(row["ModeOfPayment"]).strip() for row in batch["records"] if row.get("ModeOfPayment")}
    validate_rows(batch["records"], allowed_modes)
    invalid = [f"{row.get('_sheet', 'Sheet1')}!{row['_row']}" for row in batch["records"] if row["_issues"]]
    if invalid:
        raise HTTPException(422, {"message": "Resolve validation errors before approval", "rows": invalid})
    batch["audit"].append({"at": datetime.now().astimezone().isoformat(timespec="seconds"), "action": "approved"})
    store_batch(batch, "approved")
    return {"id": batch_id, "status": "approved", "message": "Approved and ready for API integration. No external submission was made."}


@app.get("/api/batches/{batch_id}/export")
def export_batch(batch_id: str) -> FileResponse:
    batch = get_batch(batch_id)
    with connect() as db:
        saved = db.execute("SELECT original_path FROM batches WHERE id = ?", (batch_id,)).fetchone()
    if saved is None or not Path(saved["original_path"]).is_file():
        raise HTTPException(404, "The original workbook is unavailable for a format-preserving export")
    original_path = Path(saved["original_path"])
    suffix = original_path.suffix.lower()
    keep_vba = suffix == ".xlsm"
    export_path = EXPORT_DIR / f"{batch_id}-processed{suffix}"
    wb = load_workbook(original_path, keep_vba=keep_vba)
    if not wb.worksheets:
        wb.close()
        raise HTTPException(422, "The original workbook has no worksheets")
    default_sheet = wb.worksheets[0].title
    records_by_sheet: dict[str, list[dict[str, Any]]] = {}
    for record in batch["records"]:
        record.setdefault("_sheet", default_sheet)
        records_by_sheet.setdefault(record["_sheet"], []).append(record)
    explicit_edits = {(change.get("sheet", default_sheet), change.get("row"), change.get("field")) for event in batch["audit"] for change in event.get("changes", [])}
    for ws in wb.worksheets:
        sheet_records = records_by_sheet.get(ws.title, [])
        if not sheet_records:
            continue
        raw_header = [ws.cell(row=1, column=column).value for column in range(1, ws.max_column + 1)]
        source_indexes: dict[str, int] = {}
        for column, header_name in enumerate(raw_header, start=1):
            if isinstance(header_name, str):
                canonical_name = SOURCE_HEADER_ALIASES.get(header_name.strip(), header_name.strip())
                if canonical_name in COLUMNS and canonical_name not in source_indexes:
                    source_indexes[canonical_name] = column
        if "SPECIAL REMARK" not in source_indexes:
            new_column = ws.max_column + 1
            ws.cell(row=1, column=new_column, value="SPECIAL REMARK")
            source_indexes["SPECIAL REMARK"] = new_column
        export_dates: dict[int, date | None] = {}
        carried_export_date: date | None = None
        for record in sheet_records:
            excel_row = record["_row"]
            raw_date = record.get("ReceiptDate")
            if isinstance(raw_date, datetime):
                parsed = raw_date.date()
            elif isinstance(raw_date, date):
                parsed = raw_date
            elif str(raw_date or "").strip():
                try:
                    parsed = date.fromisoformat(str(raw_date).strip()[:10])
                except ValueError as exc:
                    wb.close()
                    raise HTTPException(422, f"Invalid ReceiptDate in sheet {ws.title}, row {excel_row}") from exc
            elif (ws.title, excel_row, "ReceiptDate") in explicit_edits:
                parsed = None
            else:
                parsed = carried_export_date
            if parsed is not None:
                carried_export_date = parsed
            export_dates[excel_row] = parsed
        for merged_range in list(ws.merged_cells.ranges):
            if merged_range.min_row <= 1:
                continue
            anchor_cell = ws.cell(merged_range.min_row, merged_range.min_col)
            anchor_value = anchor_cell.value
            style = copy(anchor_cell._style)
            ws.unmerge_cells(str(merged_range))
            for row_index in range(merged_range.min_row, merged_range.max_row + 1):
                for column_index in range(merged_range.min_col, merged_range.max_col + 1):
                    cell = ws.cell(row=row_index, column=column_index)
                    cell._style = copy(style)
                    if row_index != merged_range.min_row or column_index != merged_range.min_col:
                        cell.value = anchor_value
        for row in sheet_records:
            excel_row = row["_row"]
            for field in ("AdmissionNo", "ModeOfPayment", "Remarks"):
                column = source_indexes.get(field)
                if column is not None:
                    cell = ws.cell(row=excel_row, column=column)
                    value = row.get(field)
                    if not isinstance(cell, MergedCell) and not (value in (None, "") and cell.value not in (None, "") and (ws.title, excel_row, field) not in explicit_edits):
                        cell.value = value
            date_column = source_indexes.get("ReceiptDate")
            if date_column is not None:
                cell = ws.cell(row=excel_row, column=date_column)
                if not isinstance(cell, MergedCell):
                    parsed_date = export_dates.get(excel_row)
                    if parsed_date is not None:
                        cell.value = datetime(parsed_date.year, parsed_date.month, parsed_date.day)
                        cell.number_format = "dd mmm yyyy"
                    elif (ws.title, excel_row, "ReceiptDate") in explicit_edits:
                        cell.value = None
    wb.save(export_path)
    wb.close()
    with connect() as db:
        db.execute("UPDATE batches SET export_path = ? WHERE id = ?", (str(export_path), batch_id))
    content_type = "application/vnd.ms-excel.sheet.macroEnabled.12" if suffix == ".xlsm" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return FileResponse(export_path, filename=f"{Path(batch['original_name']).stem}-processed{suffix}", media_type=content_type)


@app.get("/api/dashboard")
def dashboard() -> dict[str, Any]:
    with connect() as db:
        items = db.execute("SELECT status, records_json FROM batches").fetchall()
    rows: list[dict[str, Any]] = []
    counts = {"pending": 0, "approved": 0, "submitted": 0, "failed": 0}
    for item in items:
        counts[item["status"]] = counts.get(item["status"], 0) + 1
        rows.extend(json.loads(item["records_json"]))
    def group(key: str) -> dict[str, float]:
        totals: dict[str, float] = {}
        for row in rows:
            label = str(row.get(key) or "Unspecified")
            try:
                totals[label] = totals.get(label, 0) + float(row.get("Amount") or 0)
            except (TypeError, ValueError):
                totals.setdefault(label, 0)
        return totals
    return {"total_records": len(rows), "total_amount": sum(float(r.get("Amount") or 0) for r in rows if str(r.get("Amount") or "").replace(".", "", 1).isdigit()),
            "batches": counts, "by_receipt_date": group("ReceiptDate"), "by_admission": group("AdmissionNo"), "by_mode": group("ModeOfPayment")}
