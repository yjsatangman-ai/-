import os
import io
import csv
import json
import uuid
import hmac
import hashlib
import sqlite3
from datetime import datetime
from typing import Optional, Dict, Any, List

import httpx
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Header, Query, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

APP_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(APP_DIR)
FRONTEND_DIR = os.path.join(ROOT_DIR, "frontend")
DATA_DIR = os.path.join(ROOT_DIR, "data")
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")
DB_PATH = os.path.join(DATA_DIR, "safety.db")

os.makedirs(UPLOAD_DIR, exist_ok=True)

N8N_WEBHOOK_URL = os.getenv("N8N_WEBHOOK_URL", "").strip()
HQ_ADMIN_PIN = os.getenv("HQ_ADMIN_PIN", "1234").strip()
MAX_SUPERVISORS = int(os.getenv("MAX_SUPERVISORS", "150"))
MAX_SAFETY_ITEMS = int(os.getenv("MAX_SAFETY_ITEMS", "300"))

EXPECTED_TOKEN = hashlib.sha256(f"safety-hq-token::{HQ_ADMIN_PIN}".encode("utf-8")).hexdigest()

app = FastAPI(title="정보통신공사 안전점검 통합관리 시스템 API v3", version="3.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/uploads", StaticFiles(directory=UPLOAD_DIR), name="uploads")


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS inspections (
                id TEXT PRIMARY KEY,
                doc_type TEXT NOT NULL,
                branch TEXT NOT NULL,
                team_name TEXT NOT NULL,
                inspector_name TEXT NOT NULL,
                inspect_date TEXT NOT NULL,
                sign_status TEXT NOT NULL,
                hq_status TEXT DEFAULT 'PENDING',
                hq_comment TEXT DEFAULT '',
                payload_json TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS supervisors (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                branch TEXT NOT NULL,
                team_name TEXT NOT NULL,
                name TEXT NOT NULL,
                phone TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS safety_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_name TEXT NOT NULL,
                model_no TEXT DEFAULT '',
                unit TEXT DEFAULT '개',
                note TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1
            )
            """
        )
        if conn.execute("SELECT COUNT(*) FROM supervisors").fetchone()[0] == 0:
            sample_supervisors = [
                ("송도본사", "송도1팀", "김철수", "010-1111-1001"),
                ("송도본사", "송도2팀", "이영희", "010-1111-1002"),
                ("강동지사", "강동1팀", "박민수", "010-2222-2001"),
                ("강동지사", "강동2팀", "최지훈", "010-2222-2002"),
                ("경인지사", "경인1팀", "정수진", "010-3333-3001"),
                ("경인지사", "경인2팀", "강동원", "010-3333-3002"),
                ("중부지사", "중부1팀", "윤서연", "010-4444-4001"),
                ("영남지사", "영남1팀", "한지민", "010-5555-5001"),
            ]
            conn.executemany(
                "INSERT INTO supervisors (branch, team_name, name, phone) VALUES (?, ?, ?, ?)",
                sample_supervisors,
            )

        if conn.execute("SELECT COUNT(*) FROM safety_items").fetchone()[0] == 0:
            default_items = [
                ("안전화", "SH-2026-01", "켤레", "절연 안전화"),
                ("안전모", "HM-2026-02", "개", "ABE종"),
                ("안전장갑", "GL-2026-03", "켤레", "코팅 장갑"),
                ("분진마스크", "MK-2026-04", "박스", "1급 방진"),
                ("전도방지대", "LD-2026-05", "조", "사다리용"),
                ("미끄럼 방지패드", "PD-2026-06", "세트", "사다리 하단"),
                ("웨빙띠", "WB-2026-07", "개", "고소작업용"),
                ("안전대", "BL-2026-08", "개", "그네식"),
            ]
            conn.executemany(
                "INSERT INTO safety_items (product_name, model_no, unit, note) VALUES (?, ?, ?, ?)",
                default_items,
            )


init_db()


def verify_hq_token(
    x_hq_token: Optional[str] = Header(default=None),
    token: Optional[str] = Query(default=None),
):
    provided = (x_hq_token or token or "").strip()
    if not provided or not hmac.compare_digest(provided, EXPECTED_TOKEN):
        raise HTTPException(status_code=401, detail="본사 관리자 인증이 필요합니다.")
    return True


def build_excel_bytes(title: str, headers: List[str], samples: List[List[str]], col_widths: Dict[str, int]) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="맑은 고딕", size=10)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    ws.row_dimensions[1].height = 26

    for r_idx, row in enumerate(samples, start=2):
        ws.append(row)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=col_idx)
            c.font = cell_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thin_border

    for r_idx in range(len(samples) + 2, 102):
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=col_idx)
            c.font = cell_font
            c.border = thin_border

    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def parse_tabular_upload(filename: str, raw: bytes) -> List[List[str]]:
    ext = os.path.splitext(filename or "")[1].lower()
    rows_out: List[List[str]] = []
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        ws = wb.active
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx == 1:
                continue
            if not row or all(v is None or str(v).strip() == "" for v in row):
                continue
            rows_out.append([str(v or "").strip() for v in row])
    elif ext == ".csv":
        text = None
        for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise HTTPException(status_code=400, detail="CSV 인코딩을 읽을 수 없습니다. UTF-8 또는 엑셀(.xlsx)로 저장해 주세요.")
        reader = csv.reader(io.StringIO(text))
        for idx, row in enumerate(reader, start=1):
            if idx == 1:
                continue
            if not row or all(str(v).strip() == "" for v in row):
                continue
            rows_out.append([str(v or "").strip() for v in row])
    else:
        raise HTTPException(status_code=400, detail=".xlsx 또는 .csv 파일만 업로드할 수 있습니다.")
    return rows_out


class HQLoginRequest(BaseModel):
    pin: str


class InspectionCreate(BaseModel):
    doc_type: str  # QUARTERLY | ADHOC | EQUIPMENT
    branch: str
    team_name: str
    inspector_name: str
    inspect_date: str
    has_all_signatures: bool
    payload: Dict[str, Any]


class HQReview(BaseModel):
    hq_status: str  # APPROVED | REJECTED | PENDING
    hq_comment: Optional[str] = ""


class SupervisorCreate(BaseModel):
    branch: str
    team_name: str
    name: str
    phone: Optional[str] = ""


class SafetyItemCreate(BaseModel):
    product_name: str
    model_no: Optional[str] = ""
    unit: Optional[str] = "개"
    note: Optional[str] = ""


async def notify_n8n(event_type: str, data: Dict[str, Any]):
    if not N8N_WEBHOOK_URL:
        return
    try:
        async with httpx.AsyncClient(timeout=3.0) as client:
            await client.post(N8N_WEBHOOK_URL, json={"event": event_type, "data": data})
    except Exception:
        pass


@app.get("/")
def serve_frontend():
    index_path = os.path.join(FRONTEND_DIR, "index.html")
    if not os.path.exists(index_path):
        raise HTTPException(status_code=404, detail="frontend/index.html 파일을 찾을 수 없습니다.")
    return FileResponse(index_path)


@app.get("/api/v1/health")
def health_check():
    return {"status": "ok", "version": "3.0.0", "timestamp": datetime.now().isoformat()}


# ==================== 본사 인증 ====================
@app.post("/api/v1/auth/hq-login")
def hq_login(req: HQLoginRequest):
    if not hmac.compare_digest(req.pin.strip(), HQ_ADMIN_PIN):
        raise HTTPException(status_code=401, detail="비밀번호가 올바르지 않습니다.")
    return {"token": EXPECTED_TOKEN, "message": "인증 성공"}


# ==================== 현장용 API (인증 불필요) ====================
@app.get("/api/v1/field/supervisors")
def list_field_supervisors():
    with get_db() as conn:
        rows = conn.execute(
            "SELECT branch, team_name, name FROM supervisors WHERE is_active = 1 ORDER BY branch, team_name, name"
        ).fetchall()
    return [dict(r) for r in rows]


@app.get("/api/v1/field/safety-items")
def list_field_safety_items():
    with get_db() as conn:
        rows = conn.execute(
            "SELECT id, product_name, model_no, unit, note FROM safety_items WHERE is_active = 1 ORDER BY product_name, model_no"
        ).fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/media/upload")
async def upload_media(
    branch: str = Form("기타"),
    file_kind: str = Form("PHOTO"),
    file: UploadFile = File(...),
):
    safe_branch = "".join(c for c in branch if c.isalnum() or c in ("_", "-", " ")) or "기타"
    safe_kind = "SIGNATURE" if file_kind.upper() == "SIGNATURE" else "PHOTO"
    ym = datetime.now().strftime("%Y-%m")
    save_dir = os.path.join(UPLOAD_DIR, ym, safe_branch, safe_kind)
    os.makedirs(save_dir, exist_ok=True)

    ext = os.path.splitext(file.filename or "")[1].lower()
    if ext not in (".png", ".jpg", ".jpeg", ".webp"):
        ext = ".png"
    filename = f"{datetime.now().strftime('%d_%H%M%S')}_{uuid.uuid4().hex[:8]}{ext}"
    filepath = os.path.join(save_dir, filename)

    content = await file.read()
    with open(filepath, "wb") as f:
        f.write(content)

    return {"url": f"/uploads/{ym}/{safe_branch}/{safe_kind}/{filename}"}


@app.post("/api/v1/inspections")
async def create_inspection(item: InspectionCreate):
    doc_id = f"DOC-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:6].upper()}"
    sign_status = "SIGNED" if item.has_all_signatures else "UNSIGNED"
    now = datetime.now().isoformat(timespec="seconds")

    with get_db() as conn:
        conn.execute(
            """
            INSERT INTO inspections (
                id, doc_type, branch, team_name, inspector_name,
                inspect_date, sign_status, hq_status, hq_comment,
                payload_json, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                doc_id,
                item.doc_type,
                item.branch,
                item.team_name,
                item.inspector_name,
                item.inspect_date,
                sign_status,
                "PENDING",
                "",
                json.dumps(item.payload, ensure_ascii=False),
                now,
            ),
        )

    await notify_n8n(
        "INSPECTION_CREATED",
        {
            "id": doc_id,
            "doc_type": item.doc_type,
            "branch": item.branch,
            "team_name": item.team_name,
            "inspector_name": item.inspector_name,
            "inspect_date": item.inspect_date,
            "sign_status": sign_status,
        },
    )
    return {"id": doc_id, "sign_status": sign_status, "hq_status": "PENDING"}


# ==================== 본사 전용 API ====================
@app.get("/api/v1/inspections")
def list_inspections(
    branch: Optional[str] = None,
    doc_type: Optional[str] = None,
    sign_status: Optional[str] = None,
    hq_status: Optional[str] = None,
    q: Optional[str] = None,
    _: bool = Depends(verify_hq_token),
):
    query = "SELECT * FROM inspections WHERE 1=1"
    params: List[Any] = []
    if branch and branch != "ALL":
        query += " AND branch = ?"
        params.append(branch)
    if doc_type and doc_type != "ALL":
        query += " AND doc_type = ?"
        params.append(doc_type)
    if sign_status and sign_status != "ALL":
        query += " AND sign_status = ?"
        params.append(sign_status)
    if hq_status and hq_status != "ALL":
        query += " AND hq_status = ?"
        params.append(hq_status)
    if q:
        query += " AND (team_name LIKE ? OR inspector_name LIKE ? OR id LIKE ?)"
        like = f"%{q}%"
        params.extend([like, like, like])

    query += " ORDER BY created_at DESC"

    with get_db() as conn:
        rows = conn.execute(query, params).fetchall()

    results = []
    for r in rows:
        d = dict(r)
        d["payload"] = json.loads(d.pop("payload_json"))
        results.append(d)
    return results


@app.get("/api/v1/inspections/export-csv")
def export_csv(_: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        rows = conn.execute("SELECT * FROM inspections ORDER BY created_at DESC").fetchall()

    output = io.StringIO()
    output.write("\ufeff")
    writer = csv.writer(output)
    writer.writerow(["문서번호", "양식구분", "지사명", "팀명", "작성자/팀장", "점검/수령일", "서명상태", "본사승인", "본사코멘트", "등록일시"])

    doc_label = {
        "QUARTERLY": "분기안전점검일지",
        "ADHOC": "수시안전점검일지",
        "EQUIPMENT": "안전용품 지급내역 확인서",
    }
    sign_label = {"SIGNED": "서명완료", "UNSIGNED": "미서명"}
    hq_label = {"PENDING": "검토대기", "APPROVED": "승인완료", "REJECTED": "보완요청"}

    for r in rows:
        writer.writerow([
            r["id"],
            doc_label.get(r["doc_type"], r["doc_type"]),
            r["branch"],
            r["team_name"],
            r["inspector_name"],
            r["inspect_date"],
            sign_label.get(r["sign_status"], r["sign_status"]),
            hq_label.get(r["hq_status"], r["hq_status"]),
            r["hq_comment"],
            r["created_at"],
        ])

    output.seek(0)
    filename = f"safety_inspections_{datetime.now().strftime('%Y%m%d')}.csv"
    return StreamingResponse(
        iter([output.getvalue()]),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


@app.patch("/api/v1/inspections/{doc_id}/review")
async def review_inspection(doc_id: str, review: HQReview, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cur = conn.execute(
            "UPDATE inspections SET hq_status = ?, hq_comment = ? WHERE id = ?",
            (review.hq_status, review.hq_comment or "", doc_id),
        )
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="문서를 찾을 수 없습니다.")

    if review.hq_status == "REJECTED":
        await notify_n8n("INSPECTION_REJECTED", {"id": doc_id, "comment": review.hq_comment})

    return {"id": doc_id, "hq_status": review.hq_status, "hq_comment": review.hq_comment}


@app.delete("/api/v1/inspections/{doc_id}")
def delete_inspection(doc_id: str, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM inspections WHERE id = ?", (doc_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="문서를 찾을 수 없습니다.")
    return {"deleted": doc_id}


# ==================== 관리감독자 명단 관리 ====================
@app.get("/api/v1/supervisors")
def list_supervisors(_: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        rows = conn.execute("SELECT * FROM supervisors WHERE is_active = 1 ORDER BY branch, team_name, name").fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/supervisors")
def add_supervisor(sup: SupervisorCreate, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cnt = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]
        if cnt >= MAX_SUPERVISORS:
            raise HTTPException(status_code=400, detail=f"최대 {MAX_SUPERVISORS}명까지 등록할 수 있습니다.")
        cur = conn.execute(
            "INSERT INTO supervisors (branch, team_name, name, phone) VALUES (?, ?, ?, ?)",
            (sup.branch.strip(), sup.team_name.strip(), sup.name.strip(), (sup.phone or "").strip()),
        )
        return {"id": cur.lastrowid, **sup.dict()}


@app.delete("/api/v1/supervisors/{sup_id}")
def delete_supervisor(sup_id: int, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM supervisors WHERE id = ?", (sup_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="해당 인원을 찾을 수 없습니다.")
    return {"deleted": sup_id}


@app.get("/api/v1/supervisors/template")
def download_supervisor_template(_: bool = Depends(verify_hq_token)):
    buf = build_excel_bytes(
        "관리감독자명단",
        ["지사명", "팀명", "성명", "연락처"],
        [
            ["송도본사", "송도1팀", "김철수", "010-1111-1001"],
            ["강동지사", "강동1팀", "박민수", "010-2222-2001"],
            ["경인지사", "경인1팀", "정수진", "010-3333-3001"],
        ],
        {"A": 18, "B": 18, "C": 15, "D": 20},
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=supervisor_template_100.xlsx"},
    )


@app.post("/api/v1/supervisors/import")
async def import_supervisors(
    file: UploadFile = File(...),
    replace_existing: bool = Form(True),
    _: bool = Depends(verify_hq_token),
):
    raw = await file.read()
    rows = parse_tabular_upload(file.filename or "", raw)
    parsed = []
    for r in rows:
        branch = r[0] if len(r) > 0 else ""
        team_name = r[1] if len(r) > 1 else ""
        name = r[2] if len(r) > 2 else ""
        phone = r[3] if len(r) > 3 else ""
        if branch and team_name and name:
            parsed.append((branch, team_name, name, phone))

    if not parsed:
        raise HTTPException(status_code=400, detail="등록할 유효한 인원 데이터가 없습니다. (지사명, 팀명, 성명 필수)")

    with get_db() as conn:
        if replace_existing:
            if len(parsed) > MAX_SUPERVISORS:
                raise HTTPException(status_code=400, detail=f"최대 {MAX_SUPERVISORS}명까지 등록 가능합니다.")
            conn.execute("DELETE FROM supervisors")
        else:
            existing_cnt = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]
            if existing_cnt + len(parsed) > MAX_SUPERVISORS:
                raise HTTPException(status_code=400, detail=f"기존 인원({existing_cnt}명) 포함 최대 {MAX_SUPERVISORS}명을 초과할 수 없습니다.")

        conn.executemany(
            "INSERT INTO supervisors (branch, team_name, name, phone) VALUES (?, ?, ?, ?)",
            parsed,
        )
        total_now = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]

    return {"imported": len(parsed), "total": total_now, "replace_existing": replace_existing}


# ==================== 안전용품 품목 관리 (신규) ====================
@app.get("/api/v1/safety-items")
def list_safety_items(_: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        rows = conn.execute("SELECT * FROM safety_items WHERE is_active = 1 ORDER BY product_name, model_no").fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/safety-items")
def add_safety_item(item: SafetyItemCreate, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cnt = conn.execute("SELECT COUNT(*) FROM safety_items WHERE is_active = 1").fetchone()[0]
        if cnt >= MAX_SAFETY_ITEMS:
            raise HTTPException(status_code=400, detail=f"최대 {MAX_SAFETY_ITEMS}개 품목까지 등록할 수 있습니다.")
        cur = conn.execute(
            "INSERT INTO safety_items (product_name, model_no, unit, note) VALUES (?, ?, ?, ?)",
            (item.product_name.strip(), (item.model_no or "").strip(), (item.unit or "개").strip(), (item.note or "").strip()),
        )
        return {"id": cur.lastrowid, **item.dict()}


@app.delete("/api/v1/safety-items/{item_id}")
def delete_safety_item(item_id: int, _: bool = Depends(verify_hq_token)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM safety_items WHERE id = ?", (item_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="해당 품목을 찾을 수 없습니다.")
    return {"deleted": item_id}


@app.get("/api/v1/safety-items/template")
def download_safety_items_template(_: bool = Depends(verify_hq_token)):
    buf = build_excel_bytes(
        "안전용품품목",
        ["제품명", "모델/계산서 번호", "단위", "비고"],
        [
            ["안전화", "SH-2026-01", "켤레", "절연 안전화"],
            ["안전모", "HM-2026-02", "개", "ABE종"],
            ["안전장갑", "GL-2026-03", "켤레", "코팅 장갑"],
            ["전도방지대", "LD-2026-05", "조", "사다리용"],
        ],
        {"A": 22, "B": 22, "C": 12, "D": 26},
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=safety_items_template.xlsx"},
    )


@app.post("/api/v1/safety-items/import")
async def import_safety_items(
    file: UploadFile = File(...),
    replace_existing: bool = Form(True),
    _: bool = Depends(verify_hq_token),
):
    raw = await file.read()
    rows = parse_tabular_upload(file.filename or "", raw)
    parsed = []
    for r in rows:
        product_name = r[0] if len(r) > 0 else ""
        model_no = r[1] if len(r) > 1 else ""
        unit = r[2] if len(r) > 2 and r[2] else "개"
        note = r[3] if len(r) > 3 else ""
        if product_name:
            parsed.append((product_name, model_no, unit, note))

    if not parsed:
        raise HTTPException(status_code=400, detail="등록할 유효한 안전용품 데이터가 없습니다. (제품명 필수)")

    with get_db() as conn:
        if replace_existing:
            if len(parsed) > MAX_SAFETY_ITEMS:
                raise HTTPException(status_code=400, detail=f"최대 {MAX_SAFETY_ITEMS}개까지 등록 가능합니다.")
            conn.execute("DELETE FROM safety_items")
        else:
            existing_cnt = conn.execute("SELECT COUNT(*) FROM safety_items WHERE is_active = 1").fetchone()[0]
            if existing_cnt + len(parsed) > MAX_SAFETY_ITEMS:
                raise HTTPException(status_code=400, detail=f"기존 품목({existing_cnt}개) 포함 최대 {MAX_SAFETY_ITEMS}개를 초과할 수 없습니다.")

        conn.executemany(
            "INSERT INTO safety_items (product_name, model_no, unit, note) VALUES (?, ?, ?, ?)",
            parsed,
        )
        total_now = conn.execute("SELECT COUNT(*) FROM safety_items WHERE is_active = 1").fetchone()[0]

    return {"imported": len(parsed), "total": total_now, "replace_existing": replace_existing}


# ==================== 월간 매트릭스 ====================
@app.get("/api/v1/dashboard/matrix")
def get_monthly_matrix(month: Optional[str] = None, _: bool = Depends(verify_hq_token)):
    target_month = month or datetime.now().strftime("%Y-%m")
    with get_db() as conn:
        supervisors = conn.execute("SELECT * FROM supervisors WHERE is_active = 1 ORDER BY branch, team_name, name").fetchall()
        inspections = conn.execute(
            "SELECT * FROM inspections WHERE inspect_date LIKE ?",
            (f"{target_month}%",),
        ).fetchall()

    result = []
    for s in supervisors:
        matched = [
            i for i in inspections
            if i["branch"] == s["branch"] and (i["team_name"] == s["team_name"] or i["inspector_name"] == s["name"])
        ]
        if not matched:
            status = "X"
        elif any(i["sign_status"] == "SIGNED" for i in matched):
            status = "O"
        else:
            status = "△"
        result.append({
            "id": s["id"],
            "branch": s["branch"],
            "team_name": s["team_name"],
            "name": s["name"],
            "phone": s["phone"],
            "count": len(matched),
            "status": status,
        })
    return {"month": target_month, "items": result}
