import csv
import io
import json
import os
import re
import traceback
from pathlib import Path

from dotenv import load_dotenv
from flask import (
    Flask,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from google import genai
from google.genai import types
from google.genai.errors import ClientError
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env", override=True)
if (BASE_DIR / "backend" / ".env").exists():
    load_dotenv(BASE_DIR / "backend" / ".env", override=True)

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "mark2map-secret-key-2026")

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp"}
PDF_EXTENSIONS = {".pdf"}
SHEET_EXTENSIONS = {".xlsx", ".xlsm", ".csv"}

DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)


def get_gemini_client() -> genai.Client:
    api_key = (os.getenv("GEMINI_API_KEY") or "").strip().strip('"').strip("'")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is missing in .env or environment.")
    return genai.Client(api_key=api_key)


def _user_store_path() -> Path:
    email = (session.get("email") or "default").strip().lower()
    safe_key = re.sub(r"[^a-z0-9._-]", "_", email)
    return DATA_DIR / f"records_{safe_key}.json"


def load_saved_rows() -> list[dict]:
    path = _user_store_path()
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return [clean_row(r) for r in data]
        except Exception:
            traceback.print_exc()
    return [clean_row(r) for r in (session.get("mark_rows") or [])]


def save_saved_rows(rows: list[dict]) -> list[dict]:
    cleaned = [clean_row(r) for r in (rows or [])]
    path = _user_store_path()
    path.write_text(json.dumps(cleaned, ensure_ascii=False, indent=2), encoding="utf-8")
    session["mark_rows"] = cleaned
    session.modified = True
    return cleaned


def to_nullable_int(value):
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value != value:
            return None
        return int(round(value))
    text = str(value).strip()
    if text == "" or text.lower() in {"null", "none", "na", "n/a", "-", "blank", "nan"}:
        return None
    match = re.search(r"-?\d+", text)
    return int(match.group(0)) if match else None


def normalize_q_key(key: str) -> str:
    k = re.sub(r"\s+", "", str(key or "").strip().upper())
    if k.isdigit():
        return f"Q{k}"
    return k


def _q_sort_key(qk: str):
    m = re.match(r"^Q(\d+)$", qk)
    return (0, int(m.group(1)), qk) if m else (1, 0, qk)


def clean_row(raw: dict) -> dict:
    reg_no = str(raw.get("register_number") or "").strip()
    roll_no = str(raw.get("roll_no") or "").strip()

    q_marks = raw.get("question_marks")
    if not isinstance(q_marks, dict):
        q_marks = {}
    cleaned_q = {}
    for k, v in q_marks.items():
        nk = normalize_q_key(k)
        if nk:
            cleaned_q[nk] = to_nullable_int(v)

    present_vals = [v for v in cleaned_q.values() if v is not None]
    computed_total = sum(present_vals) if present_vals else None

    grand = to_nullable_int(raw.get("grand_total"))
    if grand is None:
        grand = to_nullable_int(raw.get("total"))
    if grand is None:
        grand = computed_total

    is_ok = (
        bool(reg_no or roll_no)
        and grand is not None
        and (computed_total is None or computed_total == grand)
    )

    return {
        "file_name": str(raw.get("file_name") or ""),
        "register_number": reg_no,
        "roll_no": roll_no,
        "question_marks": cleaned_q,
        "total": grand,
        "grand_total": grand,
        "status": "OK" if is_ok else "CHECK",
    }


def merge_rows(existing_rows: list[dict], new_rows: list[dict]) -> list[dict]:
    merged = [clean_row(r) for r in (existing_rows or [])]

    def student_key(r: dict) -> str:
        reg = (r.get("register_number") or "").strip().upper()
        if reg:
            return f"REG:{reg}"
        roll = (r.get("roll_no") or "").strip().upper()
        if roll:
            return f"ROLL:{roll}"
        return ""

    index_by_key = {}
    for idx, r in enumerate(merged):
        k = student_key(r)
        if k:
            index_by_key[k] = idx

    for incoming in new_rows:
        row = clean_row(incoming)
        k = student_key(row)
        if k and k in index_by_key:
            pos = index_by_key[k]
            prev = merged[pos]
            combined_q = dict(prev.get("question_marks") or {})
            for qk, qv in (row.get("question_marks") or {}).items():
                if qv is not None:
                    combined_q[qk] = qv
                elif qk not in combined_q:
                    combined_q[qk] = None
            row["question_marks"] = combined_q
            if not row.get("file_name"):
                row["file_name"] = prev.get("file_name") or ""
            merged[pos] = clean_row(row)
        else:
            merged.append(row)
            if k:
                index_by_key[k] = len(merged) - 1

    return merged


def extract_json_payload(text: str):
    cleaned = (text or "").strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"(\{.*\}|\[.*\])", cleaned, flags=re.DOTALL)
        if not match:
            return {}
        return json.loads(match.group(0))


def scan_image_with_gemini(client: genai.Client, file_bytes: bytes, mime_type: str, filename: str) -> dict:
    model_name = (os.getenv("GEMINI_MODEL") or "gemini-3.5-flash-lite").strip()
    prompt = (
        "You are an exam answer booklet OCR extractor for Mark2Map. "
        "Extract strictly from the image and return ONLY valid JSON with keys: "
        '{"register_number": string, "roll_no": string, '
        '"question_marks": {"Q1": number|null, "Q2": number|null, ...}, '
        '"total": number|null}. '
        "Rules: "
        "1) Explicit zero written on the sheet MUST be 0 (never null). "
        "2) Blank/unwritten/dash cells MUST be null (never 0). "
        "3) Do NOT return separate Part A total or Part B total; extract every question mark Q1, Q2, Q3... accurately. "
        "4) total MUST equal the exact sum of non-null question_marks when visible. "
        "5) Do not invent register numbers, marks, or totals."
    )

    response = client.models.generate_content(
        model=model_name,
        contents=[
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type or "image/jpeg"),
            prompt,
        ],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.0,
        ),
    )

    parsed = extract_json_payload(response.text or "")
    if not isinstance(parsed, dict):
        parsed = {}
    parsed["file_name"] = filename
    if "grand_total" not in parsed and "total" in parsed:
        parsed["grand_total"] = parsed["total"]
    return clean_row(parsed)


def scan_pdf_with_gemini(client: genai.Client, file_bytes: bytes, filename: str) -> list[dict]:
    model_name = (os.getenv("GEMINI_MODEL") or "gemini-3.5-flash-lite").strip()
    prompt = (
        "You are an exam answer booklet OCR extractor for Mark2Map. "
        "If multiple students appear in the PDF, extract each student clearly as a separate entry. "
        'Return ONLY valid JSON with key "students": a list of objects, each having: '
        '{"register_number": string, "roll_no": string, '
        '"question_marks": {"Q1": number|null, "Q2": number|null, ...}, '
        '"total": number|null}. '
        "Rules: "
        "1) Explicit zero written on the sheet MUST be 0 (never null). "
        "2) Blank/unwritten/dash cells MUST be null (never 0). "
        "3) Do NOT return separate Part A total or Part B total; extract every question mark Q1, Q2, Q3... accurately. "
        "4) total MUST equal the exact sum of non-null question_marks when visible. "
        "5) Do not merge different students into one row or invent missing details."
    )

    response = client.models.generate_content(
        model=model_name,
        contents=[
            types.Part.from_bytes(data=file_bytes, mime_type="application/pdf"),
            prompt,
        ],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.0,
        ),
    )

    parsed = extract_json_payload(response.text or "")
    if isinstance(parsed, dict):
        students = parsed.get("students")
        if not isinstance(students, list):
            students = [parsed] if parsed else []
    elif isinstance(parsed, list):
        students = parsed
    else:
        students = []

    rows = []
    for idx, item in enumerate(students, start=1):
        if not isinstance(item, dict):
            continue
        item["file_name"] = f"{filename} (p.{idx})" if len(students) > 1 else filename
        if "grand_total" not in item and "total" in item:
            item["grand_total"] = item["total"]
        rows.append(clean_row(item))
    return rows


def _rows_from_matrix(matrix: list[list], filename: str) -> list[dict]:
    if not matrix:
        return []
    header_idx = 0
    headers = [str(h or "").strip() for h in matrix[0]]
    lower_headers = [h.lower() for h in headers]

    if (
        not any(any(k in h for k in ("reg", "roll", "total", "q1", "q2", "q3")) for h in lower_headers)
        and len(matrix) > 1
    ):
        header_idx = 1
        headers = [str(h or "").strip() for h in matrix[1]]
        lower_headers = [h.lower() for h in headers]

    def find_col(predicates):
        for idx, h in enumerate(lower_headers):
            if any(p in h for p in predicates):
                return idx
        return None

    reg_col = find_col(["register", "reg_no", "reg no", "reg"])
    roll_col = find_col(["roll"])
    total_col = find_col(["total", "grand"])

    q_cols = []
    for idx, h in enumerate(headers):
        if idx in {reg_col, roll_col, total_col}:
            continue
        if re.match(r"^(q\s*\d+|\d+)$", h.strip(), flags=re.IGNORECASE):
            q_cols.append((idx, normalize_q_key(h)))

    results = []
    for r in matrix[header_idx + 1:]:
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        q_marks = {
            qk: to_nullable_int(r[idx])
            for idx, qk in q_cols
            if idx < len(r)
        }
        row_dict = {
            "file_name": filename,
            "register_number": str(r[reg_col]).strip() if reg_col is not None and reg_col < len(r) and r[reg_col] is not None else "",
            "roll_no": str(r[roll_col]).strip() if roll_col is not None and roll_col < len(r) and r[roll_col] is not None else "",
            "question_marks": q_marks,
            "grand_total": r[total_col] if total_col is not None and total_col < len(r) else None,
        }
        results.append(clean_row(row_dict))
    return results


def parse_spreadsheet_file(file_bytes: bytes, filename: str) -> list[dict]:
    ext = Path(filename).suffix.lower()
    if ext == ".csv":
        text = file_bytes.decode("utf-8-sig", errors="replace")
        matrix = list(csv.reader(io.StringIO(text)))
        return _rows_from_matrix(matrix, filename)

    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb["CAT_Marks"] if "CAT_Marks" in wb.sheetnames else wb.active
    matrix = [list(row) for row in ws.iter_rows(values_only=True)]
    return _rows_from_matrix(matrix, filename)


def is_logged_in() -> bool:
    return bool(session.get("logged_in"))


@app.get("/")
def index():
    if (BASE_DIR / "templates" / "index.html").exists():
        return render_template("index.html")
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip()
        password = (request.form.get("password") or "").strip()
        if not email or not password:
            return render_template("login.html", message="Please enter both email and password.")
        session["logged_in"] = True
        session["email"] = email
        session["name"] = email.split("@")[0]
        return redirect(url_for("upload_page"))
    return render_template("login.html")


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.get("/dashboard")
def dashboard():
    if not is_logged_in():
        return redirect(url_for("login"))
    if (BASE_DIR / "templates" / "dashboard.html").exists():
        return render_template("dashboard.html")
    return redirect(url_for("upload_page"))


@app.route("/upload", methods=["GET", "POST"])
def upload_page():
    if not is_logged_in():
        return redirect(url_for("login"))
    if request.method == "POST":
        return redirect(url_for("verification"))
    return render_template("upload.html", saved_count=len(load_saved_rows()))


@app.post("/api/clear-session")
def clear_session_rows():
    save_saved_rows([])
    return jsonify({"ok": True, "count": 0})


@app.post("/api/delete-row")
def delete_row():
    if not is_logged_in():
        return jsonify({"error": "Unauthorized"}), 401
    payload = request.get_json(force=True) or {}
    index = payload.get("index")
    rows = load_saved_rows()
    if not isinstance(index, int) or index < 0 or index >= len(rows):
        return jsonify({"error": "Invalid row index"}), 400
    rows.pop(index)
    saved = save_saved_rows(rows)
    return jsonify({"ok": True, "count": len(saved)})


@app.post("/api/scan")
def api_scan():
    try:
        files = (
            request.files.getlist("files")
            or request.files.getlist("answer_sheets")
            or list(request.files.values())
        )
        allowed = IMAGE_EXTENSIONS | PDF_EXTENSIONS | SHEET_EXTENSIONS
        valid_files = [
            f for f in files
            if f and f.filename and (
                Path(f.filename).suffix.lower() in allowed
                or (f.mimetype or "").startswith("image/")
                or (f.mimetype or "") == "application/pdf"
            )
        ]
        if not valid_files:
            return jsonify({"error": "Upload JPG, PNG, WEBP, PDF, XLSX, or CSV files."}), 400

        extracted_rows = []
        client = None
        for f in valid_files:
            data_bytes = f.read()
            if not data_bytes:
                continue
            ext = Path(f.filename).suffix.lower()
            if ext in SHEET_EXTENSIONS:
                extracted_rows.extend(parse_spreadsheet_file(data_bytes, f.filename))
            elif ext in PDF_EXTENSIONS or (f.mimetype or "") == "application/pdf":
                if client is None:
                    client = get_gemini_client()
                extracted_rows.extend(scan_pdf_with_gemini(client, data_bytes, f.filename))
            else:
                if client is None:
                    client = get_gemini_client()
                extracted_rows.append(
                    scan_image_with_gemini(client, data_bytes, f.mimetype or "image/jpeg", f.filename)
                )

        if not extracted_rows:
            return jsonify({"error": "No valid records found in uploaded files."}), 400

        existing_rows = load_saved_rows()
        merged = merge_rows(existing_rows, extracted_rows)
        save_saved_rows(merged)
        return jsonify({
            "ok": True,
            "added": len(extracted_rows),
            "total_records": len(merged),
            "redirect": url_for("verification"),
        })

    except ClientError as e:
        traceback.print_exc()
        return jsonify({"error": f"Gemini API error: {e}"}), 400
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Scan failed: {str(e)}"}), 500


@app.get("/verification")
def verification():
    if not is_logged_in():
        return redirect(url_for("login"))
    rows = load_saved_rows()
    q_keys = sorted(
        {k for r in rows for k in (r.get("question_marks") or {}).keys()},
        key=_q_sort_key,
    )
    return render_template("verification.html", rows=rows, q_keys=q_keys)


@app.post("/api/save-verification")
def save_verification():
    payload = request.get_json(force=True) or {}
    incoming = payload.get("rows")
    if not isinstance(incoming, list):
        return jsonify({"error": "Invalid rows payload"}), 400
    saved = save_saved_rows(incoming)
    return jsonify({"ok": True, "count": len(saved)})


@app.get("/export")
def export_page():
    if not is_logged_in():
        return redirect(url_for("login"))
    return redirect(url_for("export_excel"))


@app.get("/export-excel")
def export_excel():
    if not is_logged_in():
        return redirect(url_for("login"))

    rows = load_saved_rows()
    q_keys = sorted(
        {k for r in rows for k in (r.get("question_marks") or {}).keys()},
        key=_q_sort_key,
    )

    wb = Workbook()
    ws_marks = wb.active
    ws_marks.title = "CAT_Marks"

    headers = ["S.No", "Register No", "Roll No", *q_keys, "Total"]
    ws_marks.append(headers)

    header_fill = PatternFill(start_color="0F294A", end_color="0F294A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws_marks.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for i, r in enumerate(rows, start=1):
        qm = r.get("question_marks") or {}
        q_vals = [qm.get(k) for k in q_keys]
        ws_marks.append([
            i,
            r["register_number"],
            r["roll_no"],
            *q_vals,
            r["total"],
        ])

    ws_co = wb.create_sheet(title="CO_PO_Mapping")
    ws_co.append(["CO", "Mapped POs", "Assessment", "Target Attainment (%)"])
    for item in [
        ("CO1", "PO1, PO2", "CAT", 70),
        ("CO2", "PO1, PO2, PO3", "CAT", 70),
        ("CO3", "PO2, PO4, PO5", "CAT", 65),
        ("CO4", "PO3, PO5, PO12", "CAT", 65),
    ]:
        ws_co.append(list(item))

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="Mark2Map_CAT.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)