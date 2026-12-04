import io
import math
import os
import re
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

app = FastAPI(title="PSCMR CO-PO Attainment Automation API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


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


class MidExtractionResponse(BaseModel):
    mid_number: int
    subject: str
    rows: list[StudentMarkRow]


class SemGradeRow(BaseModel):
    roll_no: str
    grade: str
    needs_review: bool = False
    review_reason: str = ""


class SemExtractionResponse(BaseModel):
    subject: str
    rows: list[SemGradeRow]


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


class CoPoMatrixResponse(BaseModel):
    rows: list[CoPoMatrixRow]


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


# -------------------- HELPERS --------------------

def get_gemini_client() -> genai.Client:
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key or api_key == "your_actual_api_key_here":
        raise HTTPException(
            status_code=400,
            detail="GEMINI_API_KEY is missing. Add it to backend/.env or set the environment variable.",
        )
    return genai.Client(api_key=api_key)


def call_gemini_with_fallback(client: genai.Client, contents: list, schema_cls):
    last_error = None
    for model_name in ("gemini-2.5-flash", "gemini-3.8-flash", "gemini-3.5-flash-lite"):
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
            if "404" in str(exc) or "not found" in str(exc).lower():
                continue
            raise HTTPException(status_code=502, detail=f"Gemini API error ({model_name}): {exc}")
    raise HTTPException(status_code=502, detail=f"All Gemini models failed: {last_error}")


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

    result = []
    for i in range(1, 7):
        label = f"CO{i}"
        result.append(extracted.get(label, CoPoMatrixRow(co=label)))
    return result


# -------------------- PART 1: MID 1 / MID 2 --------------------

@app.post("/api/extract-pdf", response_model=MidExtractionResponse)
async def extract_mid_pdf(
    pdf_file: UploadFile = File(...),
    mid_number: int = Form(1),
):
    pdf_bytes = await pdf_file.read()
    if not pdf_bytes:
        raise HTTPException(status_code=400, detail="Uploaded PDF file is empty.")

    client = get_gemini_client()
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
                # Match Excel ROUNDUP(SUM(B:D), 0)
                if math.ceil(round(sum(vals), 4)) != round(row.total_15, 2):
                    reasons.append(f"Roundup Sum {math.ceil(round(sum(vals), 4))} != Total {row.total_15}")
            if row.assignment_5 is None:
                reasons.append("Missing assignment mark")
        if reasons:
            row.needs_review = True
            row.review_reason = "; ".join(reasons)
        validated_rows.append(row)

    return MidExtractionResponse(mid_number=mid_number, subject=parsed.subject, rows=validated_rows)


# -------------------- PART 2: SEM-END EVALUATION (SEE) --------------------

VALID_SEE_GRADES = {"A+", "A", "B", "C", "D", "E", "F", "AB", "MP", "WH"}

@app.post("/api/extract-sem-pdf", response_model=SemExtractionResponse)
async def extract_sem_pdf(pdf_file: UploadFile = File(...)):
    pdf_bytes = await pdf_file.read()
    if not pdf_bytes:
        raise HTTPException(status_code=400, detail="Uploaded Sem-End PDF is empty.")

    client = get_gemini_client()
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

    return SemExtractionResponse(subject=parsed.subject, rows=rows)


# -------------------- PART 3: CO-PO MAPPING (.DOCX OR .XLSX) --------------------

@app.post("/api/extract-copo-matrix", response_model=CoPoMatrixResponse)
async def extract_copo_matrix(matrix_file: UploadFile = File(...)):
    file_bytes = await matrix_file.read()
    filename = (matrix_file.filename or "").lower()

    if filename.endswith(".docx"):
        doc = docx.Document(io.BytesIO(file_bytes))
        raw_rows: list[list[str]] = []
        for table in doc.tables:
            for row in table.rows:
                raw_rows.append([cell.text.strip() for cell in row.cells])
        return CoPoMatrixResponse(rows=extract_copo_from_rows(raw_rows))

    elif filename.endswith(".xlsx"):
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
                return CoPoMatrixResponse(rows=parsed_rows)
        raise HTTPException(status_code=400, detail="Could not find CO1–CO6 mapping table in the uploaded Excel file.")

    else:
        raise HTTPException(status_code=400, detail="Please upload a .docx or .xlsx CO-PO mapping file.")


# -------------------- UNIFIED EXCEL GENERATOR --------------------

@app.post("/api/generate-excel")
async def generate_excel(
    template_file: UploadFile = File(...),
    mid_payload_json: Optional[str] = Form(None),
    sem_payload_json: Optional[str] = Form(None),
    copo_payload_json: Optional[str] = Form(None),
):
    template_bytes = await template_file.read()
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes), data_only=False)

    subject_label = "Course"

    # 1. Populate Mid-1 or Mid-2 if provided
    if mid_payload_json:
        mid_data = MidExtractionResponse.model_validate_json(mid_payload_json)
        if mid_data.rows:
            subject_label = mid_data.subject or subject_label
            ws_mid = wb["Mid Attainment"]
            ws_assign = wb["Assignment_Marks"]
            marks_by_roll = {r.roll_no.strip().upper(): r for r in mid_data.rows}
            # Mid 1 is rows 5..67; Mid 2 is rows 88..150
            start_row, end_row = (5, 67) if mid_data.mid_number == 1 else (88, 150)

            for r in range(start_row, end_row + 1):
                reg_no = ws_mid.cell(r, 1).value
                if not reg_no:
                    continue
                reg_no = str(reg_no).strip().upper()
                if reg_no not in marks_by_roll:
                    continue
                item = marks_by_roll[reg_no]

                # Write ONLY to raw input columns (B=2, C=3, D=4, F=6, H=8)
                # Leave formulas in E (5), G (7), I (9), and J (10) untouched!
                ws_mid.cell(r, 2, item.q1_co1)
                ws_mid.cell(r, 3, item.q2_co2)
                ws_mid.cell(r, 4, item.q3_co3)
                ws_mid.cell(r, 6, item.quiz_10)
                ws_mid.cell(r, 8, item.assignment_5)

                # Ensure formulas are always present even if an older template is uploaded
                ws_mid.cell(r, 5, f'=IF(COUNTA(B{r}:D{r})=0,"",IF(COUNTIF(B{r}:D{r},"AB")>0,"AB",ROUNDUP(SUM(B{r}:D{r}),0)))')
                ws_mid.cell(r, 7, f'=IF(AND(E{r}="",F{r}=""),"",IF(E{r}="AB","AB",SUM(E{r},F{r})))')
                ws_mid.cell(r, 9, f'=IF(AND(E{r}="",F{r}="",H{r}=""),"",IF(E{r}="AB",0,SUM(G{r},H{r})))')
                ws_mid.cell(r, 10, f'=IF(I{r}="","",IF(E{r}="AB",0,ROUND((I{r}/30)*100,2)))')

            assign_cols = (2, 3, 4) if mid_data.mid_number == 1 else (9, 10, 11)
            for r in range(5, 68):
                reg_no = ws_assign.cell(r, 1).value
                if reg_no and str(reg_no).strip().upper() in marks_by_roll:
                    val = marks_by_roll[str(reg_no).strip().upper()].assignment_5
                    for c in assign_cols:
                        ws_assign.cell(r, c, val)

    # 2. Populate Sem-End Evaluation if provided
    if sem_payload_json:
        sem_data = SemExtractionResponse.model_validate_json(sem_payload_json)
        if sem_data.rows:
            subject_label = sem_data.subject or subject_label
            see_sheet_name = next(
                (name for name in wb.sheetnames if name.strip().lower() == "sem-end evaluation"),
                "Sem-End Evaluation ",
            )
            ws_see = wb[see_sheet_name]
            grades_by_roll = {r.roll_no.strip().upper(): r.grade.strip().upper() for r in sem_data.rows}

            for r in range(4, 67):
                reg_no = ws_see.cell(r, 3).value
                if not reg_no:
                    continue
                reg_no = str(reg_no).strip().upper()
                if reg_no in grades_by_roll:
                    ws_see.cell(r, 4, grades_by_roll[reg_no])

    # 3. Populate PO_Attainment CO-PO Mapping Matrix if provided
    if copo_payload_json:
        copo_data = CoPoMatrixResponse.model_validate_json(copo_payload_json)
        if copo_data.rows:
            ws_po = wb["PO_Attainment"]
            co_row_map = {"CO1": 6, "CO2": 7, "CO3": 8, "CO4": 9, "CO5": 10, "CO6": 11}
            for matrix_row in copo_data.rows:
                co_key = matrix_row.co.strip().upper().replace(" ", "")
                target_r = co_row_map.get(co_key)
                if not target_r:
                    continue
                for idx, key in enumerate(PO_PSO_KEYS):
                    val = getattr(matrix_row, key)
                    ws_po.cell(target_r, 3 + idx, val if val in (1, 2, 3) else None)

            # Ensure all 6 CO rows x 15 PO/PSO columns in table 2 have the formula
            for idx_co in range(6):
                r_map = 6 + idx_co
                r_out = 19 + idx_co
                for idx_col in range(15):
                    col_letter = openpyxl.utils.get_column_letter(3 + idx_col)
                    ws_po.cell(r_out, 3 + idx_col, f'=IF({col_letter}{r_map}="","",ROUND({col_letter}{r_map}*$D$14/3,2))')

    out_stream = io.BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)

    filename = f"PSCMR_{subject_label}_Attainment_Populated.xlsx"
    return StreamingResponse(
        out_stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )