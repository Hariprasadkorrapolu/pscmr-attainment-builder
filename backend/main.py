import io
import os
import re
import time
from pathlib import Path
from typing import Optional, Union
import docx
import openpyxl
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from google import genai
from google.genai import types

# Auto-load backend/.env if present
env_path = Path(__file__).parent / ".env"
if env_path.exists():
    for line in env_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))

app = FastAPI(title="PSCMR CO-PO Attainment One-Shot Automation API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/health")
def health():
    return {"status": "ok"}


# -------------------- SCHEMAS --------------------

class StudentMarkRow(BaseModel):
    roll_no: str
    q1_co1: Optional[Union[float, str]] = None
    q2_co2: Optional[Union[float, str]] = None
    q3_co3: Optional[Union[float, str]] = None
    total_15: Optional[Union[float, str]] = None
    quiz_10: Optional[Union[float, str]] = None
    assignment_5: Optional[Union[float, str]] = None
    needs_review: bool = False
    review_reason: str = ""


class SemGradeRow(BaseModel):
    roll_no: str
    grade: str
    needs_review: bool = False
    review_reason: str = ""


class CoPoMatrixRow(BaseModel):
    co: str
    PO1: Optional[int] = None
    PO2: Optional[int] = None
    PO3: Optional[int] = None
    PO4: Optional[int] = None
    PO5: Optional[int] = None
    PO6: Optional[int] = None
    PO7: Optional[int] = None
    PO8: Optional[int] = None
    PO9: Optional[int] = None
    PO10: Optional[int] = None
    PO11: Optional[int] = None
    PO12: Optional[int] = None
    PSO1: Optional[int] = None
    PSO2: Optional[int] = None
    PSO3: Optional[int] = None


class OneShotPreviewResponse(BaseModel):
    subject: str
    mid1_rows: list[StudentMarkRow]
    mid2_rows: list[StudentMarkRow]
    sem_rows: list[SemGradeRow]
    copo_rows: list[CoPoMatrixRow]


class OneShotExportPayload(BaseModel):
    subject: str
    faculty_name: str = ""
    course_code: str = ""
    academic_year: str = ""
    mid1_rows: list[StudentMarkRow] = []
    mid2_rows: list[StudentMarkRow] = []
    sem_rows: list[SemGradeRow] = []
    copo_rows: list[CoPoMatrixRow] = []


# Gemini-safe schemas (strict strings, no Union/anyOf)
class GeminiMidRow(BaseModel):
    roll_no: str
    q1_co1: Optional[str] = None
    q2_co2: Optional[str] = None
    q3_co3: Optional[str] = None
    total_15: Optional[str] = None
    quiz_10: Optional[str] = None
    assignment_5: Optional[str] = None


class GeminiMidSchema(BaseModel):
    subject: str
    rows: list[GeminiMidRow]


class GeminiSemRow(BaseModel):
    roll_no: str
    grade: str


class GeminiSemSchema(BaseModel):
    subject: str
    rows: list[GeminiSemRow]


PO_PSO_KEYS = [
    "PO1", "PO2", "PO3", "PO4", "PO5", "PO6",
    "PO7", "PO8", "PO9", "PO10", "PO11", "PO12",
    "PSO1", "PSO2", "PSO3",
]

FALLBACK_MODELS = (
    "gemini-2.5-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-2.5-flash-lite",
)

VALID_SEE_GRADES = {"A+", "A", "B", "C", "D", "E", "F", "AB", "MP", "WH"}


# -------------------- HELPERS --------------------

def get_gemini_client() -> genai.Client:
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key or api_key == "your_actual_api_key_here":
        raise HTTPException(
            status_code=400,
            detail="GEMINI_API_KEY is missing. Add it to backend/.env or environment variables.",
        )
    return genai.Client(api_key=api_key)


def call_gemini_with_fallback(client: genai.Client, contents: list, schema_cls):
    last_error = None
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=schema_cls,
                        temperature=0.0,
                    ),
                )
                if response and response.text:
                    return schema_cls.model_validate_json(response.text)
            except Exception as exc:
                last_error = exc
                err_str = str(exc).lower()
                if any(code in err_str for code in ("503", "unavailable", "overloaded", "429", "500")):
                    if attempt == 0:
                        time.sleep(1.5)
                        continue
                    break
                if "404" in err_str or "not found" in err_str:
                    break
                raise HTTPException(status_code=502, detail=f"Gemini API error ({model_name}): {exc}")

    raise HTTPException(
        status_code=503,
        detail=f"All Gemini Flash models are temporarily busy. Please try again in 30 seconds. ({last_error})",
    )


def normalize_cell(val: Optional[str]) -> Optional[Union[float, str]]:
    if val is None:
        return None
    cleaned = val.strip().upper()
    if cleaned in ("", "NONE", "NULL", "-"):
        return None
    if cleaned == "AB":
        return "AB"
    try:
        num = float(cleaned)
        return int(num) if num.is_integer() else num
    except ValueError:
        return cleaned


def parse_matrix_value(val) -> Optional[int]:
    if val is None:
        return None
    s = str(val).strip()
    if s in ("", "-", "–", "—", "NONE", "NULL", "NA", "N/A"):
        return None
    try:
        num = int(float(s))
        return num if num in (1, 2, 3) else None
    except ValueError:
        return None


def extract_copo_from_rows(raw_rows: list[list[str]]) -> list[CoPoMatrixRow]:
    extracted: dict[str, CoPoMatrixRow] = {}
    for row in raw_rows:
        if not row:
            continue
        first_cell = str(row[0] or "").strip().upper().replace(" ", "")
        match = re.match(r"^CO([1-6])$", first_cell)
        if not match:
            continue
        co_label = f"CO{match.group(1)}"
        values = [parse_matrix_value(cell) for cell in row[1:16]]
        while len(values) < 15:
            values.append(None)
        data_dict = {"co": co_label}
        for key, v in zip(PO_PSO_KEYS, values):
            data_dict[key] = v
        extracted[co_label] = CoPoMatrixRow(**data_dict)

    return [extracted.get(f"CO{i}", CoPoMatrixRow(co=f"CO{i}")) for i in range(1, 7)]


def parse_mid_bytes(client: genai.Client, pdf_bytes: bytes, mid_number: int) -> tuple[str, list[StudentMarkRow]]:
    prompt = f"""
    Extract all student rows from this PSCMR College Mid-{mid_number} Award List PDF.
    Rules:
    - Normalize roll numbers (e.g., 22KT1A4401, 23KT5A4401).
    - Handwritten 'S' in marks columns is "5". '5P' is "5". '4-5' is "4.5".
    - Use the Total Marks [15 M] column to verify Q1 + Q2 + Q3 (each out of 5).
    - If a student is absent, set values to "AB". If blank/crossed out, set to null.
    """
    parsed = call_gemini_with_fallback(
        client,
        [types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"), prompt],
        GeminiMidSchema,
    )
    validated_rows: list[StudentMarkRow] = []
    for raw in parsed.rows:
        row = StudentMarkRow(
            roll_no=raw.roll_no.strip().upper(),
            q1_co1=normalize_cell(raw.q1_co1),
            q2_co2=normalize_cell(raw.q2_co2),
            q3_co3=normalize_cell(raw.q3_co3),
            total_15=normalize_cell(raw.total_15),
            quiz_10=normalize_cell(raw.quiz_10),
            assignment_5=normalize_cell(raw.assignment_5),
        )
        reasons = []
        if str(row.q1_co1).upper() != "AB":
            vals = [row.q1_co1, row.q2_co2, row.q3_co3]
            if any(v is None for v in vals):
                reasons.append("Missing question mark(s)")
            elif all(isinstance(v, (int, float)) for v in vals) and isinstance(row.total_15, (int, float)):
                # Check against ROUNDUP(SUM, 0) since PSCMR rounds decimals up in 15M total
                import math
                if math.ceil(sum(vals) - 1e-9) != round(row.total_15, 2) and round(sum(vals), 2) != round(row.total_15, 2):
                    reasons.append(f"Sum {sum(vals)} != Total {row.total_15}")
            if row.assignment_5 is None:
                reasons.append("Missing assignment mark")
        if reasons:
            row.needs_review = True
            row.review_reason = "; ".join(reasons)
        validated_rows.append(row)
    return parsed.subject, validated_rows


def parse_sem_bytes(client: genai.Client, pdf_bytes: bytes) -> tuple[str, list[SemGradeRow]]:
    prompt = """
    Extract every student's Hall Ticket / Roll Number and their Subject Grade from this Semester-End Exam (SEE) result PDF.
    Rules:
    - Normalize roll numbers (e.g., 22KT1A4401, 23KT5A4401).
    - Return exact letter grades in uppercase: A+, A, B, C, D, E, F, or AB (Absent).
    - If a student has multiple subjects listed in one row, extract the grade for the target subject table shown.
    """
    parsed = call_gemini_with_fallback(
        client,
        [types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"), prompt],
        GeminiSemSchema,
    )
    rows: list[SemGradeRow] = []
    for raw in parsed.rows:
        roll = raw.roll_no.strip().upper()
        grade = raw.grade.strip().upper()
        needs_review = grade not in VALID_SEE_GRADES
        reason = f"Unrecognized grade '{grade}'" if needs_review else ""
        rows.append(SemGradeRow(roll_no=roll, grade=grade, needs_review=needs_review, review_reason=reason))
    return parsed.subject, rows


def parse_copo_bytes(file_bytes: bytes, filename: str) -> list[CoPoMatrixRow]:
    lower = filename.lower()
    if lower.endswith(".docx"):
        doc = docx.Document(io.BytesIO(file_bytes))
        raw_rows: list[list[str]] = []
        for table in doc.tables:
            for row in table.rows:
                raw_rows.append([cell.text.strip() for cell in row.cells])
        return extract_copo_from_rows(raw_rows)
    elif lower.endswith(".xlsx"):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            raw_rows = []
            for r in range(1, ws.max_row + 1):
                vals = [ws.cell(r, c).value for c in range(1, min(20, ws.max_column + 1))]
                while vals and vals[0] is None:
                    vals.pop(0)
                if vals:
                    raw_rows.append([str(v) if v is not None else "" for v in vals])
            parsed_rows = extract_copo_from_rows(raw_rows)
            if any(any(getattr(r, k) is not None for k in PO_PSO_KEYS) for r in parsed_rows):
                return parsed_rows
        raise HTTPException(status_code=400, detail="Could not find CO1–CO6 table in the uploaded CO-PO Excel file.")
    else:
        raise HTTPException(status_code=400, detail="CO-PO Mapping file must be .docx or .xlsx.")


def write_mid_rows_to_workbook(wb, rows: list[StudentMarkRow], mid_number: int):
    if not rows:
        return
    ws_mid = wb["Mid Attainment"]
    ws_assign = wb["Assignment_Marks"]
    marks_by_roll = {r.roll_no.strip().upper(): r for r in rows}
    start_row, end_row = (5, 68) if mid_number == 1 else (89, 152)

    for r in range(start_row, end_row + 1):
        reg_no = ws_mid.cell(r, 1).value
        if not reg_no:
            continue
        reg_no = str(reg_no).strip().upper()
        if reg_no not in marks_by_roll:
            continue
        item = marks_by_roll[reg_no]

        is_absent = any(
            str(x).strip().upper() == "AB"
            for x in (item.q1_co1, item.q2_co2, item.q3_co3)
            if x is not None
        )

        if is_absent:
            # Keep CO1-CO3 and 15M Total as "AB", while Total (30M) & % Internal convert "AB" to 0
            ws_mid.cell(r, 2, "AB")
            ws_mid.cell(r, 3, "AB")
            ws_mid.cell(r, 4, "AB")
            ws_mid.cell(r, 5, f'=IF(COUNTIF(B{r}:D{r},"AB")=3,"AB",ROUNDUP(SUM(B{r}:D{r}),0))')
            ws_mid.cell(r, 6, item.quiz_10 if item.quiz_10 is not None else "AB")
            ws_mid.cell(r, 7, f'=IF(E{r}="AB",IF(ISNUMBER(F{r}),F{r},0),E{r}+IF(ISNUMBER(F{r}),F{r},0))')
            ws_mid.cell(r, 8, item.assignment_5 if item.assignment_5 is not None else "AB")
            ws_mid.cell(r, 9, f'=IF(E{r}="AB",0,G{r}+IF(ISNUMBER(H{r}),H{r},0))')
            ws_mid.cell(r, 10, f'=IF(E{r}="AB",0,ROUND(I{r}/30*100,2))')
        else:
            ws_mid.cell(r, 2, item.q1_co1)
            ws_mid.cell(r, 3, item.q2_co2)
            ws_mid.cell(r, 4, item.q3_co3)
            # ROUNDUP(SUM(B:D), 0) rounds decimals like 10.5 -> 11 and 14.1 -> 15
            ws_mid.cell(r, 5, f'=IF(COUNTIF(B{r}:D{r},"AB")=3,"AB",ROUNDUP(SUM(B{r}:D{r}),0))')
            ws_mid.cell(r, 6, item.quiz_10)
            ws_mid.cell(r, 7, f'=IF(E{r}="AB",IF(ISNUMBER(F{r}),F{r},0),E{r}+IF(ISNUMBER(F{r}),F{r},0))')
            ws_mid.cell(r, 8, item.assignment_5)
            ws_mid.cell(r, 9, f'=IF(E{r}="AB",0,G{r}+IF(ISNUMBER(H{r}),H{r},0))')
            ws_mid.cell(r, 10, f'=IF(E{r}="AB",0,ROUND(I{r}/30*100,2))')

    assign_cols = (2, 3, 4) if mid_number == 1 else (9, 10, 11)
    for r in range(5, 69):
        reg_no = ws_assign.cell(r, 1).value
        if reg_no and str(reg_no).strip().upper() in marks_by_roll:
            val = marks_by_roll[str(reg_no).strip().upper()].assignment_5
            for c in assign_cols:
                ws_assign.cell(r, c, val)


def build_populated_workbook(template_bytes: bytes, payload: OneShotExportPayload) -> io.BytesIO:
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes), data_only=False)

    # 1. Optional Course Metadata on COURSE ATTAINMENT
    if "COURSE ATTAINMENT" in wb.sheetnames:
        ws_ca = wb["COURSE ATTAINMENT"]
        if payload.faculty_name:
            ws_ca["B5"] = payload.faculty_name
        if payload.academic_year:
            ws_ca["G7"] = payload.academic_year
        if payload.subject:
            ws_ca["B8"] = payload.subject
        if payload.course_code:
            ws_ca["G8"] = payload.course_code

    # 2. Mid-1 AND Mid-2 (with ROUNDUP & Absent -> 0 rules)
    write_mid_rows_to_workbook(wb, payload.mid1_rows, mid_number=1)
    write_mid_rows_to_workbook(wb, payload.mid2_rows, mid_number=2)

    # 3. Sem-End Evaluation (Grades)
    if payload.sem_rows:
        see_sheet_name = next(
            (name for name in wb.sheetnames if name.strip().lower() == "sem-end evaluation"),
            "Sem-End Evaluation ",
        )
        ws_see = wb[see_sheet_name]
        grades_by_roll = {r.roll_no.strip().upper(): r.grade.strip().upper() for r in payload.sem_rows}
        for r in range(4, 68):
            reg_no = ws_see.cell(r, 3).value
            if reg_no and str(reg_no).strip().upper() in grades_by_roll:
                ws_see.cell(r, 4, grades_by_roll[str(reg_no).strip().upper()])

    # 4. PO_Attainment: Populate ALL cells across Table 1, Table 2, and Row 25 Averages
    if payload.copo_rows:
        ws_po = wb["PO_Attainment"]
        co_row_map = {
            "CO1": (6, 19),
            "CO2": (7, 20),
            "CO3": (8, 21),
            "CO4": (9, 22),
            "CO5": (10, 23),
            "CO6": (11, 24),
        }
        for matrix_row in payload.copo_rows:
            co_key = matrix_row.co.strip().upper().replace(" ", "")
            row_pair = co_row_map.get(co_key)
            if not row_pair:
                continue
            r1, r2 = row_pair
            for idx, key in enumerate(PO_PSO_KEYS):
                col_idx = 3 + idx  # Col C (3) = PO1 ... Col Q (17) = PSO3
                col_letter = openpyxl.utils.get_column_letter(col_idx)
                val = getattr(matrix_row, key)
                if val in (1, 2, 3):
                    ws_po.cell(r1, col_idx, val)
                    ws_po.cell(r2, col_idx, f"=ROUND({col_letter}{r1}*$D$14/3,2)")
                else:
                    ws_po.cell(r1, col_idx, None)
                    ws_po.cell(r2, col_idx, None)

        # Ensure Row 12 (Table 1 Avg) and Row 25 (Table 2 Avg) have formulas for ALL 15 columns (including PO7 & PO8!)
        for idx in range(len(PO_PSO_KEYS)):
            col_idx = 3 + idx
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            ws_po.cell(12, col_idx, f"=ROUND(IFERROR(AVERAGE({col_letter}6:{col_letter}11),0),2)")
            ws_po.cell(25, col_idx, f"=ROUND(IFERROR(SUM({col_letter}19:{col_letter}24)/COUNTA({col_letter}19:{col_letter}24),0),2)")

    out_stream = io.BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)
    return out_stream


# -------------------- ONE-SHOT ENDPOINTS --------------------

@app.post("/api/extract-all", response_model=OneShotPreviewResponse)
async def extract_all_files(
    mid1_pdf: Optional[UploadFile] = File(None),
    mid2_pdf: Optional[UploadFile] = File(None),
    sem_pdf: Optional[UploadFile] = File(None),
    copo_file: Optional[UploadFile] = File(None),
):
    if not any([mid1_pdf, mid2_pdf, sem_pdf, copo_file]):
        raise HTTPException(status_code=400, detail="Please upload at least one input file (Mid-1, Mid-2, Sem-End, or CO-PO).")

    needs_gemini = any([mid1_pdf, mid2_pdf, sem_pdf])
    client = get_gemini_client() if needs_gemini else None

    detected_subject = "Course"
    mid1_rows: list[StudentMarkRow] = []
    mid2_rows: list[StudentMarkRow] = []
    sem_rows: list[SemGradeRow] = []
    copo_rows: list[CoPoMatrixRow] = [CoPoMatrixRow(co=f"CO{i}") for i in range(1, 7)]

    if mid1_pdf and mid1_pdf.filename:
        b = await mid1_pdf.read()
        if b:
            subj, mid1_rows = parse_mid_bytes(client, b, mid_number=1)
            if subj:
                detected_subject = subj

    if mid2_pdf and mid2_pdf.filename:
        b = await mid2_pdf.read()
        if b:
            subj, mid2_rows = parse_mid_bytes(client, b, mid_number=2)
            if subj and detected_subject == "Course":
                detected_subject = subj

    if sem_pdf and sem_pdf.filename:
        b = await sem_pdf.read()
        if b:
            subj, sem_rows = parse_sem_bytes(client, b)
            if subj and detected_subject == "Course":
                detected_subject = subj

    if copo_file and copo_file.filename:
        b = await copo_file.read()
        if b:
            copo_rows = parse_copo_bytes(b, copo_file.filename)

    return OneShotPreviewResponse(
        subject=detected_subject,
        mid1_rows=mid1_rows,
        mid2_rows=mid2_rows,
        sem_rows=sem_rows,
        copo_rows=copo_rows,
    )


@app.post("/api/generate-all-excel")
async def generate_all_excel(
    template_file: UploadFile = File(...),
    payload_json: str = Form(...),
):
    template_bytes = await template_file.read()
    if not template_bytes:
        raise HTTPException(status_code=400, detail="Master Excel template is empty.")

    payload = OneShotExportPayload.model_validate_json(payload_json)
    out_stream = build_populated_workbook(template_bytes, payload)

    safe_subj = re.sub(r"[^A-Za-z0-9_-]+", "_", payload.subject or "Course")
    filename = f"PSCMR_{safe_subj}_Complete_Attainment.xlsx"
    return StreamingResponse(
        out_stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )