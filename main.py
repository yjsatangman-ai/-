import os
import re
import io
import csv
import json
import uuid
import hmac
import hashlib
import base64
import sqlite3
from datetime import datetime
from typing import Optional, Dict, Any, List

import httpx
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Header, Query, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, StreamingResponse, Response, JSONResponse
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
HQ_ADMIN_ID = os.getenv("HQ_ADMIN_ID", "admin").strip()
HQ_ADMIN_PIN = os.getenv("HQ_ADMIN_PIN", "1234").strip()
AUTH_SECRET = os.getenv("AUTH_SECRET", f"safety-v11-secret::{HQ_ADMIN_PIN}").encode("utf-8")
MAX_SUPERVISORS = int(os.getenv("MAX_SUPERVISORS", "300"))
MAX_SAFETY_ITEMS = int(os.getenv("MAX_SAFETY_ITEMS", "300"))

app = FastAPI(title="정보통신공사 안전점검 통합관리 시스템 API v11", version="11.0.0")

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


def digits_only(s: str) -> str:
    return re.sub(r"\D+", "", str(s or ""))


def clean_cell(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    if s in ("`", "'", "None"):
        return ""
    return s


DEFAULT_REQUEST_ITEMS = [
    ("개인보호구", "안전모", "투명창보안경", "EA"),
    ("개인보호구", "안전모", "일반(보안경X)", "EA"),
    ("개인보호구", "안전모", "안전모 내피", "EA"),
    ("개인보호구", "안전모", "턱끈", "EA"),
    ("개인보호구", "보안경", "보안경(고글)", "EA"),
    ("개인보호구", "보안경", "보안경(안경겸착용형)", "EA"),
    ("개인보호구", "보안경", "보안경(무색투명형)", "EA"),
    ("개인보호구", "마스크", "마스크(방진)", "박스"),
    ("개인보호구", "마스크", "마스크(방독)", "EA"),
    ("개인보호구", "안전대", "전체식(M)", "EA"),
    ("개인보호구", "안전대", "전체식(L)", "EA"),
    ("개인보호구", "안전대", "상체식(M)", "EA"),
    ("개인보호구", "안전대", "상체식(L)", "EA"),
    ("개인보호구", "안전장갑", "절단방지장갑", "EA"),
    ("개인보호구", "해충기피제", "110ml", "EA"),
    ("개인보호구", "해충기피제", "200ml", "EA"),
    ("개인보호구", "보안면", "-", "EA"),
    ("안전화", "4인치", "235 ~ 290", "EA"),
    ("안전화", "6인치", "235 ~ 290", "EA"),
    ("사다리용품", "논슬립 안전발판", "주황", "BOX(10입)"),
    ("사다리용품", "미끄럼 매트", "특대", "EA"),
    ("사다리용품", "미끄럼 매트", "대", "EA"),
    ("사다리용품", "미끄럼 테이프", "50mm * 15M", "EA"),
    ("사다리용품", "안전웨빙띠", "벌어짐 방지용 안전웨빙 띠 V2", "EA"),
    ("사다리용품", "전도방지대", "3자형", "세트"),
    ("사다리용품", "전도방지대", "기본형", "세트"),
    ("사다리용품", "전도방지대", "능동형(5단이상)", "세트"),
    ("사다리용품", "전도방지대", "능동형(3~4단)", "세트"),
    ("사다리용품", "안전표지판", "상단 안전 캡", "EA"),
    ("쉴더스인증", "공사안내판", "공사현황판(소형)", "EA"),
    ("쉴더스인증", "공사안내판", "공사현황판(대형)", "EA"),
    ("쉴더스인증", "공사안내판", "공사중", "EA"),
    ("쉴더스인증", "태그아웃", "작동금지", "EA"),
    ("쉴더스인증", "태그아웃", "작업중", "EA"),
]


def init_db():
    with get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS inspections (
                id TEXT PRIMARY KEY,
                doc_type TEXT NOT NULL,
                affiliation TEXT DEFAULT '',
                branch TEXT NOT NULL,
                team_code TEXT DEFAULT '',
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
        insp_cols = [r["name"] for r in conn.execute("PRAGMA table_info(inspections)").fetchall()]
        if "team_code" not in insp_cols:
            conn.execute("ALTER TABLE inspections ADD COLUMN team_code TEXT DEFAULT ''")
        if "affiliation" not in insp_cols:
            conn.execute("ALTER TABLE inspections ADD COLUMN affiliation TEXT DEFAULT ''")

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS supervisors (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                affiliation TEXT DEFAULT '',
                branch TEXT NOT NULL,
                team_code TEXT DEFAULT '',
                team_name TEXT NOT NULL,
                is_leader TEXT DEFAULT 'Y',
                name TEXT NOT NULL,
                phone TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1
            )
            """
        )
        sup_cols = [r["name"] for r in conn.execute("PRAGMA table_info(supervisors)").fetchall()]
        if "team_code" not in sup_cols:
            conn.execute("ALTER TABLE supervisors ADD COLUMN team_code TEXT DEFAULT ''")
        if "affiliation" not in sup_cols:
            conn.execute("ALTER TABLE supervisors ADD COLUMN affiliation TEXT DEFAULT ''")
        if "is_leader" not in sup_cols:
            conn.execute("ALTER TABLE supervisors ADD COLUMN is_leader TEXT DEFAULT 'Y'")

        if conn.execute("SELECT COUNT(*) FROM supervisors").fetchone()[0] == 0:
            sample_supervisors = [
                ("서울지점", "강서지사", "BK002074", "강서_장재현팀", "Y", "장재현", "010-2235-2902"),
                ("서울지점", "구로지사", "BK002166", "구로_김학노팀", "Y", "김학노", "010-3213-5137"),
                ("영남지점", "부산지사", "BK002066", "부산_제영철팀", "Y", "제영철", "010-3831-4955"),
                ("충청지점", "천안지사", "BK002181", "천안_이인구팀", "Y", "이인구", "010-7182-9023"),
                ("호남지점", "전주지사", "BK001941", "전주_김복도팀", "Y", "김복도", "010-3677-0391"),
            ]
            conn.executemany(
                "INSERT INTO supervisors (affiliation, branch, team_code, team_name, is_leader, name, phone) VALUES (?, ?, ?, ?, ?, ?, ?)",
                sample_supervisors,
            )

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS admin_accounts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                role TEXT NOT NULL,
                branch TEXT DEFAULT '',
                name TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        if conn.execute("SELECT COUNT(*) FROM admin_accounts").fetchone()[0] == 0:
            now = datetime.now().isoformat(timespec="seconds")
            conn.executemany(
                "INSERT INTO admin_accounts (username, password, role, branch, name, created_at) VALUES (?, ?, ?, ?, ?, ?)",
                [
                    (HQ_ADMIN_ID, HQ_ADMIN_PIN, "HQ", "", "본사 총괄관리자", now),
                    ("seoul", "1234", "BRANCH", "서울지점", "서울지점 담당자", now),
                    ("yeongnam", "1234", "BRANCH", "영남지점", "영남지점 담당자", now),
                    ("chungcheong", "1234", "BRANCH", "충청지점", "충청지점 담당자", now),
                    ("honam", "1234", "BRANCH", "호남지점", "호남지점 담당자", now),
                ],
            )

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS equipment_distributions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                affiliation TEXT DEFAULT '',
                branch TEXT NOT NULL,
                team_code TEXT NOT NULL,
                team_name TEXT DEFAULT '',
                recipient_name TEXT NOT NULL,
                product_category TEXT DEFAULT '',
                item_type TEXT DEFAULT '',
                product_code TEXT DEFAULT '',
                product_name TEXT NOT NULL,
                model_no TEXT DEFAULT '',
                qty INTEGER DEFAULT 1,
                issue_date TEXT DEFAULT '',
                status TEXT DEFAULT 'PENDING',
                confirmed_at TEXT DEFAULT '',
                inspection_id TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
            """
        )
        dist_cols = [r["name"] for r in conn.execute("PRAGMA table_info(equipment_distributions)").fetchall()]
        if "affiliation" not in dist_cols:
            conn.execute("ALTER TABLE equipment_distributions ADD COLUMN affiliation TEXT DEFAULT ''")
        if "product_category" not in dist_cols:
            conn.execute("ALTER TABLE equipment_distributions ADD COLUMN product_category TEXT DEFAULT ''")
        if "product_code" not in dist_cols:
            conn.execute("ALTER TABLE equipment_distributions ADD COLUMN product_code TEXT DEFAULT ''")
        if "item_type" not in dist_cols:
            conn.execute("ALTER TABLE equipment_distributions ADD COLUMN item_type TEXT DEFAULT ''")

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS request_form_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT DEFAULT '',
                item_name TEXT NOT NULL,
                spec_model TEXT DEFAULT '',
                unit TEXT DEFAULT 'EA',
                note TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1
            )
            """
        )
        req_cols = [r["name"] for r in conn.execute("PRAGMA table_info(request_form_items)").fetchall()]
        if "category" not in req_cols:
            conn.execute("ALTER TABLE request_form_items ADD COLUMN category TEXT DEFAULT ''")

        cnt_req = conn.execute("SELECT COUNT(*) FROM request_form_items").fetchone()[0]
        empty_cat_cnt = conn.execute("SELECT COUNT(*) FROM request_form_items WHERE category IS NULL OR TRIM(category) = ''").fetchone()[0]
        if cnt_req == 0 or (cnt_req <= 10 and empty_cat_cnt == cnt_req):
            conn.execute("DELETE FROM request_form_items")
            conn.executemany(
                "INSERT INTO request_form_items (category, item_name, spec_model, unit, note) VALUES (?, ?, ?, ?, '')",
                DEFAULT_REQUEST_ITEMS,
            )


init_db()


def create_token(user_info: Dict[str, Any]) -> str:
    payload_bytes = json.dumps(user_info, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    b64 = base64.urlsafe_b64encode(payload_bytes).decode("ascii")
    sig = hmac.new(AUTH_SECRET, b64.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{b64}.{sig}"


def decode_token(token_str: str) -> Dict[str, Any]:
    if not token_str or "." not in token_str:
        raise HTTPException(status_code=401, detail="로그인이 필요합니다.")
    b64, sig = token_str.rsplit(".", 1)
    expected = hmac.new(AUTH_SECRET, b64.encode("ascii"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
        raise HTTPException(status_code=401, detail="인증 세션이 유효하지 않습니다. 다시 로그인해 주세요.")
    try:
        raw = base64.urlsafe_b64decode(b64.encode("ascii"))
        return json.loads(raw.decode("utf-8"))
    except Exception:
        raise HTTPException(status_code=401, detail="인증 정보를 해석할 수 없습니다.")


def get_current_user(
    x_auth_token: Optional[str] = Header(default=None),
    token: Optional[str] = Query(default=None),
) -> Dict[str, Any]:
    tok = (x_auth_token or token or "").strip()
    return decode_token(tok)


def require_manager(user: Dict[str, Any] = Depends(get_current_user)) -> Dict[str, Any]:
    if user.get("role") not in ("HQ", "BRANCH"):
        raise HTTPException(status_code=403, detail="지점 또는 본사 관리자 권한이 필요합니다.")
    return user


def require_hq(user: Dict[str, Any] = Depends(get_current_user)) -> Dict[str, Any]:
    if user.get("role") != "HQ":
        raise HTTPException(status_code=403, detail="본사 관리자 전용 기능입니다.")
    return user


def build_excel_bytes(title: str, headers: List[str], samples: List[List[Any]], col_widths: Dict[str, int]) -> io.BytesIO:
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


def read_all_rows(filename: str, raw: bytes) -> List[List[str]]:
    ext = os.path.splitext(filename or "")[1].lower()
    rows_out: List[List[str]] = []
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            cleaned = [clean_cell(v) for v in row]
            if any(cleaned):
                rows_out.append(cleaned)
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
        for row in reader:
            cleaned = [clean_cell(v) for v in row]
            if any(cleaned):
                rows_out.append(cleaned)
    else:
        raise HTTPException(status_code=400, detail=".xlsx 또는 .csv 파일만 업로드할 수 있습니다.")
    return rows_out


class LoginRequest(BaseModel):
    username: str
    password: str


class AdminAccountCreate(BaseModel):
    username: str
    password: str
    role: str  # HQ | BRANCH
    branch: Optional[str] = ""
    name: str


class InspectionCreate(BaseModel):
    doc_type: str  # QUARTERLY | ADHOC | EQUIPMENT | SAFETY_REQUEST
    inspect_date: str
    has_all_signatures: bool
    payload: Dict[str, Any]
    affiliation: Optional[str] = ""
    branch: Optional[str] = ""
    team_code: Optional[str] = ""
    team_name: Optional[str] = ""
    inspector_name: Optional[str] = ""


class HQReview(BaseModel):
    hq_status: str
    hq_comment: Optional[str] = ""


class SupervisorCreate(BaseModel):
    affiliation: str
    branch: str
    team_code: str
    team_name: str
    name: str
    phone: str
    is_leader: Optional[str] = "Y"


class RequestFormItemCreate(BaseModel):
    category: str
    item_name: str
    spec_model: Optional[str] = ""
    unit: Optional[str] = "EA"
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


ICON_192_B64 = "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"
ICON_512_B64 = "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"


@app.get("/manifest.json")
def pwa_manifest():
    return JSONResponse(
        content={
            "name": "현장 안전점검 통합시스템",
            "short_name": "안전점검",
            "description": "정보통신공사 현장 안전점검 및 안전장구 관리 앱",
            "start_url": "/",
            "scope": "/",
            "display": "standalone",
            "orientation": "portrait",
            "background_color": "#f1f5f9",
            "theme_color": "#0f172a",
            "icons": [
                {"src": "/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any maskable"},
                {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any maskable"},
            ],
        },
        media_type="application/manifest+json",
    )


@app.get("/sw.js")
def pwa_service_worker():
    sw_code = """
self.addEventListener('install', (event) => { self.skipWaiting(); });
self.addEventListener('activate', (event) => { event.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', (event) => { event.respondWith(fetch(event.request)); });
""".strip()
    return Response(content=sw_code, media_type="application/javascript")


@app.get("/icon-192.png")
def pwa_icon_192():
    return Response(content=base64.b64decode(ICON_192_B64), media_type="image/png")


@app.get("/icon-512.png")
def pwa_icon_512():
    return Response(content=base64.b64decode(ICON_512_B64), media_type="image/png")


@app.get("/api/v1/health")
def health_check():
    return {"status": "ok", "version": "11.0.0", "timestamp": datetime.now().isoformat()}


@app.post("/api/v1/auth/login")
def unified_login(req: LoginRequest):
    uid = req.username.strip()
    pw = req.password.strip()
    if not uid or not pw:
        raise HTTPException(status_code=400, detail="아이디(블루체크ID)와 비밀번호를 입력해 주세요.")

    with get_db() as conn:
        adm = conn.execute(
            "SELECT * FROM admin_accounts WHERE LOWER(username) = LOWER(?)",
            (uid,),
        ).fetchone()
        if adm and hmac.compare_digest(adm["password"], pw):
            user_info = {
                "role": adm["role"],
                "username": adm["username"],
                "name": adm["name"],
                "affiliation": adm["branch"] or "",
                "branch": adm["branch"] or "",
                "team_code": "",
                "team_name": "",
            }
            return {"token": create_token(user_info), "user": user_info}

        sup = conn.execute(
            "SELECT * FROM supervisors WHERE is_active = 1 AND UPPER(TRIM(team_code)) = UPPER(?)",
            (uid,),
        ).fetchone()
        if sup:
            phone_digits = digits_only(sup["phone"])
            last4 = phone_digits[-4:] if len(phone_digits) >= 4 else ""
            if last4 and hmac.compare_digest(last4, pw):
                user_info = {
                    "role": "FIELD",
                    "username": sup["team_code"],
                    "name": sup["name"],
                    "affiliation": sup["affiliation"] or "",
                    "branch": sup["branch"],
                    "team_code": sup["team_code"],
                    "team_name": sup["team_name"],
                }
                return {"token": create_token(user_info), "user": user_info}

    raise HTTPException(status_code=401, detail="아이디(블루체크ID) 또는 비밀번호가 일치하지 않습니다.")


@app.get("/api/v1/auth/me")
def get_me(user: Dict[str, Any] = Depends(get_current_user)):
    return {"user": user}


@app.get("/api/v1/field/my-distributions")
def get_my_distributions(user: Dict[str, Any] = Depends(get_current_user)):
    with get_db() as conn:
        if user["role"] == "FIELD":
            rows = conn.execute(
                """SELECT * FROM equipment_distributions
                   WHERE UPPER(TRIM(team_code)) = UPPER(?)
                      OR (branch = ? AND recipient_name = ?)
                      OR (team_name = ? AND recipient_name = ?)
                   ORDER BY CASE WHEN status = 'PENDING' THEN 0 ELSE 1 END, id DESC""",
                (user["team_code"], user["branch"], user["name"], user["team_name"], user["name"]),
            ).fetchall()
        elif user["role"] == "BRANCH":
            grp = user["branch"]
            rows = conn.execute(
                "SELECT * FROM equipment_distributions WHERE affiliation = ? OR branch = ? ORDER BY id DESC",
                (grp, grp),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM equipment_distributions ORDER BY id DESC").fetchall()
    return [dict(r) for r in rows]


@app.get("/api/v1/field/request-form-items")
def list_field_request_items(user: Dict[str, Any] = Depends(get_current_user)):
    with get_db() as conn:
        rows = conn.execute(
            "SELECT id, category, item_name, spec_model, unit, note FROM request_form_items WHERE is_active = 1 ORDER BY id ASC"
        ).fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/media/upload")
async def upload_media(
    branch: str = Form("기타"),
    file_kind: str = Form("PHOTO"),
    file: UploadFile = File(...),
    user: Dict[str, Any] = Depends(get_current_user),
):
    use_branch = user["branch"] if user["role"] == "FIELD" and user.get("branch") else branch
    safe_branch = "".join(c for c in use_branch if c.isalnum() or c in ("_", "-", " ")) or "기타"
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
async def create_inspection(item: InspectionCreate, user: Dict[str, Any] = Depends(get_current_user)):
    if user["role"] == "FIELD":
        affiliation = user.get("affiliation") or ""
        branch = user["branch"]
        team_code = user["team_code"]
        team_name = user["team_name"]
        inspector_name = user["name"]
    else:
        affiliation = (item.affiliation or user.get("affiliation") or "").strip()
        branch = (item.branch or user.get("branch") or "").strip()
        team_code = (item.team_code or "").strip()
        team_name = (item.team_name or "").strip()
        inspector_name = (item.inspector_name or user.get("name") or "").strip()

    if not branch or not team_name or not inspector_name or not item.inspect_date:
        raise HTTPException(status_code=400, detail="미완료 항목이 있음 (기본 정보 누락)")
    if not item.has_all_signatures or not item.payload.get("signature_url"):
        raise HTTPException(status_code=400, detail="미완료 항목이 있음 (전자서명 누락)")

    doc_id = f"DOC-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:6].upper()}"
    now = datetime.now().isoformat(timespec="seconds")

    with get_db() as conn:
        conn.execute(
            """
            INSERT INTO inspections (
                id, doc_type, affiliation, branch, team_code, team_name, inspector_name,
                inspect_date, sign_status, hq_status, hq_comment,
                payload_json, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                doc_id,
                item.doc_type,
                affiliation,
                branch,
                team_code,
                team_name,
                inspector_name,
                item.inspect_date,
                "SIGNED",
                "PENDING",
                "",
                json.dumps(item.payload, ensure_ascii=False),
                now,
            ),
        )

        if item.doc_type == "EQUIPMENT":
            dist_ids = item.payload.get("distribution_ids") or []
            for did in dist_ids:
                conn.execute(
                    "UPDATE equipment_distributions SET status = 'CONFIRMED', confirmed_at = ?, inspection_id = ? WHERE id = ?",
                    (now, doc_id, int(did)),
                )

    await notify_n8n(
        "INSPECTION_CREATED",
        {
            "id": doc_id,
            "doc_type": item.doc_type,
            "affiliation": affiliation,
            "branch": branch,
            "team_code": team_code,
            "team_name": team_name,
            "inspector_name": inspector_name,
            "inspect_date": item.inspect_date,
        },
    )
    return {
        "id": doc_id,
        "doc_type": item.doc_type,
        "affiliation": affiliation,
        "branch": branch,
        "team_code": team_code,
        "team_name": team_name,
        "inspector_name": inspector_name,
        "inspect_date": item.inspect_date,
        "sign_status": "SIGNED",
        "hq_status": "PENDING",
        "hq_comment": "",
        "payload": item.payload,
        "created_at": now,
    }


@app.get("/api/v1/inspections")
def list_inspections(
    affiliation: Optional[str] = None,
    branch: Optional[str] = None,
    doc_type: Optional[str] = None,
    q: Optional[str] = None,
    user: Dict[str, Any] = Depends(require_manager),
):
    query = "SELECT * FROM inspections WHERE 1=1"
    params: List[Any] = []

    if user["role"] == "BRANCH":
        grp = user["branch"]
        query += " AND (affiliation = ? OR branch = ?)"
        params.extend([grp, grp])
    else:
        if affiliation and affiliation != "ALL":
            query += " AND affiliation = ?"
            params.append(affiliation)
        if branch and branch != "ALL":
            query += " AND branch = ?"
            params.append(branch)

    if doc_type and doc_type != "ALL":
        query += " AND doc_type = ?"
        params.append(doc_type)
    if q:
        query += " AND (team_name LIKE ? OR inspector_name LIKE ? OR team_code LIKE ? OR branch LIKE ?)"
        like = f"%{q}%"
        params.extend([like, like, like, like])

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
def export_csv(user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        if user["role"] == "BRANCH":
            grp = user["branch"]
            rows = conn.execute(
                "SELECT * FROM inspections WHERE affiliation = ? OR branch = ? ORDER BY created_at DESC",
                (grp, grp),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM inspections ORDER BY created_at DESC").fetchall()

    output = io.StringIO()
    output.write("\ufeff")
    writer = csv.writer(output)
    writer.writerow(["양식구분", "소속(지점)", "지사", "블루체크ID", "공사팀명", "작성자", "작성일", "서명상태", "승인상태", "검토의견", "등록일시"])

    doc_label = {
        "QUARTERLY": "분기안전점검일지",
        "ADHOC": "수시안전점검일지",
        "EQUIPMENT": "안전용품 지급내역 확인서",
        "SAFETY_REQUEST": "안전장구 구매 신청서",
    }
    hq_label = {"PENDING": "검토대기", "APPROVED": "승인완료", "REJECTED": "보완요청"}

    for r in rows:
        writer.writerow([
            doc_label.get(r["doc_type"], r["doc_type"]),
            r["affiliation"],
            r["branch"],
            r["team_code"],
            r["team_name"],
            r["inspector_name"],
            r["inspect_date"],
            "서명완료" if r["sign_status"] == "SIGNED" else "미서명",
            hq_label.get(r["hq_status"], r["hq_status"]),
            r["hq_comment"],
            r["created_at"],
        ])

    output.seek(0)
    filename = f"safety_records_{datetime.now().strftime('%Y%m%d')}.csv"
    return StreamingResponse(
        iter([output.getvalue()]),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


@app.patch("/api/v1/inspections/{doc_id}/review")
async def review_inspection(doc_id: str, review: HQReview, user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        row = conn.execute("SELECT affiliation, branch FROM inspections WHERE id = ?", (doc_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="문서를 찾을 수 없습니다.")
        if user["role"] == "BRANCH" and row["affiliation"] != user["branch"] and row["branch"] != user["branch"]:
            raise HTTPException(status_code=403, detail="타 지점 문서는 처리할 수 없습니다.")
        conn.execute(
            "UPDATE inspections SET hq_status = ?, hq_comment = ? WHERE id = ?",
            (review.hq_status, review.hq_comment or "", doc_id),
        )

    if review.hq_status == "REJECTED":
        await notify_n8n("INSPECTION_REJECTED", {"id": doc_id, "comment": review.hq_comment})

    return {"id": doc_id, "hq_status": review.hq_status, "hq_comment": review.hq_comment}


@app.get("/api/v1/dashboard/matrix")
def get_monthly_matrix(month: Optional[str] = None, user: Dict[str, Any] = Depends(require_manager)):
    target_month = month or datetime.now().strftime("%Y-%m")
    try:
        y_str, m_str = target_month.split("-")
        year = int(y_str)
        mon = int(m_str)
    except Exception:
        now_dt = datetime.now()
        year, mon = now_dt.year, now_dt.month
        target_month = f"{year}-{mon:02d}"

    q_num = (mon - 1) // 3 + 1
    q_start_m = (q_num - 1) * 3 + 1
    quarter_months = [f"{year}-{q_start_m + offset:02d}" for offset in range(3)]
    quarter_label = f"{year}년 {q_num}분기"

    with get_db() as conn:
        if user["role"] == "BRANCH":
            grp = user["branch"]
            supervisors = conn.execute(
                "SELECT * FROM supervisors WHERE is_active = 1 AND (affiliation = ? OR branch = ?) ORDER BY branch, team_name, name",
                (grp, grp),
            ).fetchall()
            adhoc_rows = conn.execute(
                "SELECT * FROM inspections WHERE doc_type = 'ADHOC' AND (affiliation = ? OR branch = ?) AND inspect_date LIKE ?",
                (grp, grp, f"{target_month}%"),
            ).fetchall()
            q_placeholders = " OR ".join(["inspect_date LIKE ?"] * 3)
            quarterly_rows = conn.execute(
                f"SELECT * FROM inspections WHERE doc_type = 'QUARTERLY' AND (affiliation = ? OR branch = ?) AND ({q_placeholders})",
                [grp, grp] + [f"{qm}%" for qm in quarter_months],
            ).fetchall()
            dist_rows = conn.execute(
                "SELECT * FROM equipment_distributions WHERE affiliation = ? OR branch = ?",
                (grp, grp),
            ).fetchall()
        else:
            supervisors = conn.execute(
                "SELECT * FROM supervisors WHERE is_active = 1 ORDER BY affiliation, branch, team_name, name"
            ).fetchall()
            adhoc_rows = conn.execute(
                "SELECT * FROM inspections WHERE doc_type = 'ADHOC' AND inspect_date LIKE ?",
                (f"{target_month}%",),
            ).fetchall()
            q_placeholders = " OR ".join(["inspect_date LIKE ?"] * 3)
            quarterly_rows = conn.execute(
                f"SELECT * FROM inspections WHERE doc_type = 'QUARTERLY' AND ({q_placeholders})",
                [f"{qm}%" for qm in quarter_months],
            ).fetchall()
            dist_rows = conn.execute("SELECT * FROM equipment_distributions").fetchall()

    def is_match_insp(s, i):
        if s["team_code"] and i["team_code"] and i["team_code"].upper() == s["team_code"].upper():
            return True
        if i["branch"] == s["branch"] and (i["team_name"] == s["team_name"] or i["inspector_name"] == s["name"]):
            return True
        return False

    def is_match_dist(s, d):
        if s["team_code"] and d["team_code"] and d["team_code"].upper() == s["team_code"].upper():
            return True
        if d["recipient_name"] == s["name"] and (d["team_name"] == s["team_name"] or d["branch"] == s["branch"] or d["branch"] == s["affiliation"]):
            return True
        return False

    result = []
    for s in supervisors:
        m_adhoc = [i for i in adhoc_rows if is_match_insp(s, i)]
        m_quart = [i for i in quarterly_rows if is_match_insp(s, i)]
        m_dists = [d for d in dist_rows if is_match_dist(s, d)]

        adhoc_status = "O" if any(i["sign_status"] == "SIGNED" for i in m_adhoc) else "X"
        quarterly_status = "O" if any(i["sign_status"] == "SIGNED" for i in m_quart) else "X"

        equip_total = len(m_dists)
        equip_confirmed = sum(1 for d in m_dists if d["status"] == "CONFIRMED")
        equip_pending = equip_total - equip_confirmed
        if equip_total == 0:
            equip_status = "-"
        elif equip_pending == 0:
            equip_status = "O"
        else:
            equip_status = "X"

        overall_status = "O" if (adhoc_status == "O" and quarterly_status == "O" and equip_status != "X") else "X"

        result.append({
            "id": s["id"],
            "affiliation": s["affiliation"],
            "branch": s["branch"],
            "team_code": s["team_code"],
            "team_name": s["team_name"],
            "name": s["name"],
            "phone": s["phone"],
            "adhoc_count": len(m_adhoc),
            "adhoc_status": adhoc_status,
            "quarterly_count": len(m_quart),
            "quarterly_status": quarterly_status,
            "equip_total": equip_total,
            "equip_confirmed": equip_confirmed,
            "equip_pending": equip_pending,
            "equip_status": equip_status,
            "status": overall_status,
        })
    return {"month": target_month, "quarter_label": quarter_label, "items": result}


@app.get("/api/v1/supervisors")
def list_supervisors(user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        if user["role"] == "BRANCH":
            grp = user["branch"]
            rows = conn.execute(
                "SELECT * FROM supervisors WHERE is_active = 1 AND (affiliation = ? OR branch = ?) ORDER BY branch, team_name, name",
                (grp, grp),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM supervisors WHERE is_active = 1 ORDER BY affiliation, branch, team_name, name"
            ).fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/supervisors")
def add_supervisor(sup: SupervisorCreate, user: Dict[str, Any] = Depends(require_hq)):
    if len(digits_only(sup.phone)) < 4:
        raise HTTPException(status_code=400, detail="연락처는 숫자 4자리 이상 입력해야 비밀번호가 생성됩니다.")
    with get_db() as conn:
        cnt = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]
        if cnt >= MAX_SUPERVISORS:
            raise HTTPException(status_code=400, detail=f"최대 {MAX_SUPERVISORS}명까지 등록할 수 있습니다.")
        cur = conn.execute(
            "INSERT INTO supervisors (affiliation, branch, team_code, team_name, is_leader, name, phone) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (sup.affiliation.strip(), sup.branch.strip(), sup.team_code.strip().upper(), sup.team_name.strip(), sup.is_leader or "Y", sup.name.strip(), sup.phone.strip()),
        )
        return {"id": cur.lastrowid, **sup.dict()}


@app.delete("/api/v1/supervisors/{sup_id}")
def delete_supervisor(sup_id: int, user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM supervisors WHERE id = ?", (sup_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="해당 인원을 찾을 수 없습니다.")
    return {"deleted": sup_id}


@app.get("/api/v1/supervisors/template")
def download_supervisor_template(user: Dict[str, Any] = Depends(require_hq)):
    buf = build_excel_bytes(
        "관리감독자현황",
        ["소속", "블루체크ID", "지사", "공사팀명", "팀장여부", "공사팀직원명", "연락처"],
        [
            ["서울지점", "BK002074", "강서지사", "강서_장재현팀", "Y", "장재현", "010-2235-2902"],
            ["영남지점", "BK002066", "부산지사", "부산_제영철팀", "Y", "제영철", "010-3831-4955"],
            ["충청지점", "BK002181", "천안지사", "천안_이인구팀", "Y", "이인구", "010-7182-9023"],
            ["호남지점", "BK001941", "전주지사", "전주_김복도팀", "Y", "김복도", "010-3677-0391"],
        ],
        {"A": 14, "B": 15, "C": 14, "D": 24, "E": 10, "F": 14, "G": 18},
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=supervisor_template_v7.xlsx"},
    )


def parse_supervisors_rows(all_rows: List[List[str]]):
    if len(all_rows) < 2:
        return [], []
    header = all_rows[0]
    data_rows = all_rows[1:]
    parsed_supervisors = []
    skipped_managers = []
    is_7col = len(header) >= 7 or any("블루체크" in h or "직원명" in h for h in header)

    for r in data_rows:
        if is_7col:
            aff = r[0] if len(r) > 0 else ""
            bc_id = r[1] if len(r) > 1 else ""
            br = r[2] if len(r) > 2 else ""
            team_name = r[3] if len(r) > 3 else ""
            is_leader = r[4] if len(r) > 4 else "Y"
            emp_name = r[5] if len(r) > 5 else ""
            phone = r[6] if len(r) > 6 else ""

            if not emp_name and not br:
                if aff and team_name:
                    skipped_managers.append(f"{aff}({team_name})")
                continue

            if not emp_name:
                emp_name = team_name
            if not br:
                br = aff
            code = bc_id.upper() if bc_id else f"TEAM_{emp_name}"
            if aff and team_name and emp_name and len(digits_only(phone)) >= 4:
                parsed_supervisors.append((aff, br, code, team_name, is_leader or "Y", emp_name, phone))
        else:
            if len(r) >= 5:
                br, code, team_name, emp_name, phone = r[0], r[1].upper(), r[2], r[3], r[4]
                if br and code and team_name and emp_name and len(digits_only(phone)) >= 4:
                    parsed_supervisors.append((br, br, code, team_name, "Y", emp_name, phone))
    return parsed_supervisors, skipped_managers


@app.post("/api/v1/supervisors/import")
async def import_supervisors(
    file: UploadFile = File(...),
    replace_existing: bool = Form(True),
    user: Dict[str, Any] = Depends(require_hq),
):
    raw = await file.read()
    all_rows = read_all_rows(file.filename or "", raw)
    parsed_supervisors, skipped_managers = parse_supervisors_rows(all_rows)

    if not parsed_supervisors:
        raise HTTPException(status_code=400, detail="등록할 유효한 공사팀 데이터가 없습니다. (소속, 블루체크ID, 지사, 공사팀명, 공사팀직원명, 연락처 확인)")

    with get_db() as conn:
        if replace_existing:
            if len(parsed_supervisors) > MAX_SUPERVISORS:
                raise HTTPException(status_code=400, detail=f"최대 {MAX_SUPERVISORS}명까지 등록 가능합니다.")
            conn.execute("DELETE FROM supervisors")
        else:
            existing_cnt = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]
            if existing_cnt + len(parsed_supervisors) > MAX_SUPERVISORS:
                raise HTTPException(status_code=400, detail=f"최대 {MAX_SUPERVISORS}명을 초과할 수 없습니다.")

        conn.executemany(
            "INSERT INTO supervisors (affiliation, branch, team_code, team_name, is_leader, name, phone) VALUES (?, ?, ?, ?, ?, ?, ?)",
            parsed_supervisors,
        )
        total_now = conn.execute("SELECT COUNT(*) FROM supervisors WHERE is_active = 1").fetchone()[0]

    return {"imported": len(parsed_supervisors), "total": total_now, "skipped_managers": skipped_managers}


@app.get("/api/v1/admin-accounts")
def list_admin_accounts(user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        rows = conn.execute("SELECT id, username, role, branch, name, created_at FROM admin_accounts ORDER BY role DESC, branch, username").fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/admin-accounts")
def create_admin_account(acc: AdminAccountCreate, user: Dict[str, Any] = Depends(require_hq)):
    role = acc.role.strip().upper()
    if role not in ("HQ", "BRANCH"):
        raise HTTPException(status_code=400, detail="역할은 HQ(본사) 또는 BRANCH(지점)만 가능합니다.")
    if role == "BRANCH" and not (acc.branch or "").strip():
        raise HTTPException(status_code=400, detail="지점 계정은 소속 지점명(예: 서울지점, 영남지점, 충청지점, 호남지점)을 입력해야 합니다.")
    if not acc.username.strip() or not acc.password.strip() or not acc.name.strip():
        raise HTTPException(status_code=400, detail="아이디, 비밀번호, 담당자 성명을 모두 입력해 주세요.")

    now = datetime.now().isoformat(timespec="seconds")
    with get_db() as conn:
        try:
            cur = conn.execute(
                "INSERT INTO admin_accounts (username, password, role, branch, name, created_at) VALUES (?, ?, ?, ?, ?, ?)",
                (acc.username.strip(), acc.password.strip(), role, (acc.branch or "").strip() if role == "BRANCH" else "", acc.name.strip(), now),
            )
        except sqlite3.IntegrityError:
            raise HTTPException(status_code=400, detail="이미 사용 중인 아이디입니다.")
    return {"id": cur.lastrowid, "username": acc.username.strip(), "role": role, "branch": acc.branch, "name": acc.name}


@app.delete("/api/v1/admin-accounts/{acc_id}")
def delete_admin_account(acc_id: int, user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        row = conn.execute("SELECT username FROM admin_accounts WHERE id = ?", (acc_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="계정을 찾을 수 없습니다.")
        if row["username"] == user["username"]:
            raise HTTPException(status_code=400, detail="현재 로그인 중인 본인 계정은 삭제할 수 없습니다.")
        conn.execute("DELETE FROM admin_accounts WHERE id = ?", (acc_id,))
    return {"deleted": acc_id}


@app.get("/api/v1/distributions")
def list_distributions(user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        if user["role"] == "BRANCH":
            grp = user["branch"]
            rows = conn.execute(
                "SELECT * FROM equipment_distributions WHERE affiliation = ? OR branch = ? ORDER BY id DESC",
                (grp, grp),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM equipment_distributions ORDER BY id DESC").fetchall()
    return [dict(r) for r in rows]


def extract_code_only(code_val: str, name_val: str = "") -> str:
    c = (code_val or "").strip()
    if c:
        m = re.match(r"^[가-힣0-9a-zA-Z\s()]+\s*-\s*([A-Za-z0-9][A-Za-z0-9\-_()]*)$", c)
        if m and re.search(r"[가-힣]", c.split("-")[0]):
            return m.group(1).strip()
        return c
    n = (name_val or "").strip()
    if not n:
        return ""
    m = re.match(r"^[가-힣0-9a-zA-Z\s()]+\s*-\s*([A-Za-z0-9][A-Za-z0-9\-_()]*)$", n)
    if m and re.search(r"[가-힣]", n.split("-")[0]):
        return m.group(1).strip()
    return n


@app.get("/api/v1/distributions/template")
def download_distributions_template(user: Dict[str, Any] = Depends(require_hq)):
    buf = build_excel_bytes(
        "안전용품지급내역",
        ["지사명", "공사팀코드", "팀명", "수령자성명", "상품분류", "품명", "제품코드", "제품명", "모델/계산서 번호", "수량", "지급일자"],
        [
            ["영남지점", "W2005381", "김해_김수로팀", "김수로", "안전시설비", "전도방지대", "ABE-HELMET-01", "투명창보안경-안전모-ABE 인증", "20261031-41000016-63966343", 1, "2026-10-21"],
            ["영남지점", "W2005377", "김해_배민구팀", "배민구", "개인보호구", "안전화", "K2-67S-BK", "6인치안전화-K2-67S(BK)", "20261031-41000016-63966343", 1, "2026-10-13"],
            ["영남지점", "W2005383", "김해_김민호팀", "김민호", "개인보호구", "안전장갑(베임방지)", "K2-CUT5", "절단방지장갑 - K2-CUT5", "20261031-41000016-63966343", 1, "2026-10-21"],
        ],
        {"A": 14, "B": 14, "C": 18, "D": 12, "E": 14, "F": 20, "G": 18, "H": 28, "I": 28, "J": 8, "K": 14},
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=equipment_distributions_template_v11.xlsx"},
    )


@app.post("/api/v1/distributions/import")
async def import_distributions(
    file: UploadFile = File(...),
    replace_pending: bool = Form(False),
    user: Dict[str, Any] = Depends(require_hq),
):
    raw = await file.read()
    all_rows = read_all_rows(file.filename or "", raw)
    if len(all_rows) < 2:
        raise HTTPException(status_code=400, detail="업로드 파일에 데이터가 없습니다.")

    header = [h.replace(" ", "") for h in all_rows[0]]
    data_rows = all_rows[1:]
    now = datetime.now().isoformat(timespec="seconds")
    today = datetime.now().strftime("%Y-%m-%d")
    parsed = []

    has_item_type_col = any(h == "품명" for h in header)
    has_code_col = any("제품코드" in h or "품목코드" in h for h in header)
    has_cat_col = any("상품분류" in h or "분류" in h for h in header)

    for r in data_rows:
        if has_item_type_col and has_code_col and len(r) >= 8:
            # v11 11열 양식: 지사명 | 공사팀코드 | 팀명 | 수령자성명 | 상품분류 | 품명 | 제품코드 | 제품명 | 모델/계산서 번호 | 수량 | 지급일자
            branch = r[0].strip()
            aff = branch
            team_code = r[1].strip().upper()
            team_name = r[2].strip()
            recipient_name = r[3].strip()
            product_category = r[4].strip()
            item_type = r[5].strip()
            product_code = extract_code_only(r[6], r[7])
            product_name = r[7].strip()
            model_no = r[8].strip() if len(r) > 8 else ""
            try:
                qty = int(float(r[9])) if len(r) > 9 and r[9] else 1
            except ValueError:
                qty = 1
            issue_date = r[10].strip()[:10] if len(r) > 10 and r[10] else today
        elif has_code_col and len(r) >= 7:
            # v10 10열 양식 호환
            branch = r[0].strip()
            aff = branch
            team_code = r[1].strip().upper()
            team_name = r[2].strip()
            recipient_name = r[3].strip()
            product_category = r[4].strip()
            item_type = ""
            product_code = extract_code_only(r[5], r[6])
            product_name = r[6].strip()
            model_no = r[7].strip() if len(r) > 7 else ""
            try:
                qty = int(float(r[8])) if len(r) > 8 and r[8] else 1
            except ValueError:
                qty = 1
            issue_date = r[9].strip()[:10] if len(r) > 9 and r[9] else today
        elif has_cat_col and len(r) >= 6:
            # 기존 9열 양식 호환
            branch = r[0].strip()
            aff = branch
            team_code = r[1].strip().upper()
            team_name = r[2].strip()
            recipient_name = r[3].strip()
            product_category = r[4].strip()
            item_type = ""
            product_name = r[5].strip()
            product_code = extract_code_only("", product_name)
            model_no = r[6].strip() if len(r) > 6 else ""
            try:
                qty = int(float(r[7])) if len(r) > 7 and r[7] else 1
            except ValueError:
                qty = 1
            issue_date = r[8].strip()[:10] if len(r) > 8 and r[8] else today
        elif len(r) >= 6 and ("소속" in (header[0] if header else "")):
            aff, branch, team_code, team_name, recipient_name, product_name = r[0].strip(), r[1].strip(), r[2].strip().upper(), r[3].strip(), r[4].strip(), r[5].strip()
            product_category = ""
            item_type = ""
            product_code = extract_code_only("", product_name)
            model_no = r[6].strip() if len(r) > 6 else ""
            try:
                qty = int(float(r[7])) if len(r) > 7 and r[7] else 1
            except ValueError:
                qty = 1
            issue_date = r[8].strip()[:10] if len(r) > 8 and r[8] else today
        elif len(r) >= 5:
            branch, team_code, team_name, recipient_name, product_name = r[0].strip(), r[1].strip().upper(), r[2].strip(), r[3].strip(), r[4].strip()
            aff = branch
            product_category = ""
            item_type = ""
            product_code = extract_code_only("", product_name)
            model_no = r[5].strip() if len(r) > 5 else ""
            try:
                qty = int(float(r[6])) if len(r) > 6 and r[6] else 1
            except ValueError:
                qty = 1
            issue_date = r[7].strip()[:10] if len(r) > 7 and r[7] else today
        else:
            continue

        if branch and team_code and recipient_name and (product_code or product_name):
            parsed.append((aff, branch, team_code, team_name, recipient_name, product_category, item_type, product_code or product_name, product_name or product_code, model_no, qty, issue_date, now))

    if not parsed:
        raise HTTPException(status_code=400, detail="유효한 지급내역이 없습니다. (지사명, 공사팀코드, 팀명, 수령자성명, 상품분류, 품명, 제품코드 확인)")

    with get_db() as conn:
        if replace_pending:
            conn.execute("DELETE FROM equipment_distributions WHERE status = 'PENDING'")
        conn.executemany(
            """INSERT INTO equipment_distributions
               (affiliation, branch, team_code, team_name, recipient_name, product_category, item_type, product_code, product_name, model_no, qty, issue_date, status, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING', ?)""",
            parsed,
        )
        total_now = conn.execute("SELECT COUNT(*) FROM equipment_distributions").fetchone()[0]
    return {"imported": len(parsed), "total": total_now}


@app.delete("/api/v1/distributions/{dist_id}")
def delete_distribution(dist_id: int, user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM equipment_distributions WHERE id = ?", (dist_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="내역을 찾을 수 없습니다.")
    return {"deleted": dist_id}


@app.get("/api/v1/request-form-items")
def list_request_form_items(user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        rows = conn.execute("SELECT * FROM request_form_items WHERE is_active = 1 ORDER BY id ASC").fetchall()
    return [dict(r) for r in rows]


@app.post("/api/v1/request-form-items")
def add_request_form_item(item: RequestFormItemCreate, user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        cur = conn.execute(
            "INSERT INTO request_form_items (category, item_name, spec_model, unit, note) VALUES (?, ?, ?, ?, ?)",
            (item.category.strip(), item.item_name.strip(), (item.spec_model or "-").strip(), (item.unit or "EA").strip(), (item.note or "").strip()),
        )
        return {"id": cur.lastrowid, **item.dict()}


@app.delete("/api/v1/request-form-items/{item_id}")
def delete_request_form_item(item_id: int, user: Dict[str, Any] = Depends(require_hq)):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM request_form_items WHERE id = ?", (item_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="품목을 찾을 수 없습니다.")
    return {"deleted": item_id}


@app.get("/api/v1/request-form-items/template")
def download_request_form_template(user: Dict[str, Any] = Depends(require_hq)):
    buf = build_excel_bytes(
        "안전장구구매신청양식",
        ["구분", "제품명", "제품옵션", "단위"],
        [list(row) for row in DEFAULT_REQUEST_ITEMS],
        {"A": 16, "B": 18, "C": 28, "D": 12},
    )
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=safety_purchase_request_template.xlsx"},
    )


def parse_request_items_rows(all_rows: List[List[str]]):
    if not all_rows:
        return []
    header_idx = -1
    cat_col, prod_col, opt_col, unit_col = 0, 1, 2, 3

    for i, r in enumerate(all_rows[:15]):
        if "구분" in r and "제품명" in r:
            header_idx = i
            cat_col = r.index("구분")
            prod_col = r.index("제품명")
            opt_col = r.index("제품옵션") if "제품옵션" in r else (prod_col + 1)
            unit_col = r.index("단위") if "단위" in r else (opt_col + 1)
            break

    data_rows = all_rows[header_idx + 1:] if header_idx >= 0 else all_rows[1:]
    parsed = []
    for r in data_rows:
        cat = r[cat_col] if len(r) > cat_col else ""
        prod = r[prod_col] if len(r) > prod_col else ""
        opt = r[opt_col] if len(r) > opt_col else "-"
        unit = r[unit_col] if len(r) > unit_col else "EA"
        if not cat or "그외" in cat:
            continue
        if prod:
            parsed.append((cat, prod, opt or "-", unit or "EA", ""))
    return parsed


@app.post("/api/v1/request-form-items/import")
async def import_request_form_items(
    file: UploadFile = File(...),
    replace_existing: bool = Form(True),
    user: Dict[str, Any] = Depends(require_hq),
):
    raw = await file.read()
    all_rows = read_all_rows(file.filename or "", raw)
    parsed = parse_request_items_rows(all_rows)

    if not parsed:
        raise HTTPException(status_code=400, detail="유효한 안전장구 품목이 없습니다. (구분, 제품명, 제품옵션, 단위 열 확인)")

    with get_db() as conn:
        if replace_existing:
            conn.execute("DELETE FROM request_form_items")
        conn.executemany(
            "INSERT INTO request_form_items (category, item_name, spec_model, unit, note) VALUES (?, ?, ?, ?, ?)",
            parsed,
        )
        total_now = conn.execute("SELECT COUNT(*) FROM request_form_items WHERE is_active = 1").fetchone()[0]
    return {"imported": len(parsed), "total": total_now}


@app.get("/api/v1/dashboard/request-alerts")
def get_request_alerts(user: Dict[str, Any] = Depends(require_manager)):
    with get_db() as conn:
        if user["role"] == "BRANCH":
            grp = user["branch"]
            rows = conn.execute(
                """SELECT affiliation, branch, COUNT(*) as cnt
                   FROM inspections
                   WHERE doc_type = 'SAFETY_REQUEST' AND hq_status = 'PENDING'
                     AND (affiliation = ? OR branch = ?)
                   GROUP BY COALESCE(NULLIF(affiliation, ''), branch)""",
                (grp, grp),
            ).fetchall()
        else:
            rows = conn.execute(
                """SELECT COALESCE(NULLIF(affiliation, ''), branch) as group_name, COUNT(*) as cnt
                   FROM inspections
                   WHERE doc_type = 'SAFETY_REQUEST' AND hq_status = 'PENDING'
                   GROUP BY COALESCE(NULLIF(affiliation, ''), branch)
                   ORDER BY cnt DESC, group_name ASC"""
            ).fetchall()

    groups = []
    total = 0
    for r in rows:
        d = dict(r)
        gname = d.get("group_name") or d.get("affiliation") or d.get("branch") or "기타"
        cnt = int(d["cnt"])
        groups.append({"group": gname, "count": cnt})
        total += cnt
    return {"total": total, "groups": groups}
