from fastapi import FastAPI, Request, Depends, Header, HTTPException
from fastapi.responses import StreamingResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pathlib import Path
from urllib.parse import quote
import csv
import httpx
import io
import json
import re
import logging
import openpyxl
import hashlib
import secrets
import uuid
from datetime import datetime

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("nursing-chatbot")

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(HTTPException)
async def http_exception_handler(request, exc):
    # 로그인/권한 에러도 다른 에러들과 같은 {"error": ...} 형태로 내려준다.
    return JSONResponse(status_code=exc.status_code, content={"error": exc.detail})


CHAT_MODEL_URL = "http://121.138.151.6:11434/api/chat"
CHAT_MODEL_NAME = "qwen3.6:35b-a3b"

STAFF_ROLES = ["간호본부장", "팀장", "파트장", "일반간호사"]

# 과정 통합 인증 서버 연동 (숙제) — 기존 자체 로그인(require_admin 등)은 그대로 두고,
# 이 서버는 별도 데모용 엔드포인트(/api/central-auth/whoami)에서만 사용한다.
# app_slug가 인증 서버에 아직 등록되지 않았으면 introspect가 실패하는 게 정상이다.
import os as _os
CENTRAL_AUTH_BASE = _os.environ.get("AUTH_BASE", "http://121.138.151.6:8091")
CENTRAL_APP_SLUG = "08_간호지원_챗봇"


def require_central_level(min_level: int = 1):
    async def dep(authorization: str = Header(None)):
        if not authorization or not authorization.startswith("Bearer "):
            raise HTTPException(401, "로그인이 필요합니다.")
        async with httpx.AsyncClient(timeout=10) as c:
            r = await c.post(
                f"{CENTRAL_AUTH_BASE}/api/auth/introspect",
                json={
                    "token": authorization[7:],
                    "app_slug": CENTRAL_APP_SLUG,
                    "required_level": min_level,
                },
            )
        if r.status_code == 401:
            raise HTTPException(401, "토큰이 유효하지 않습니다.")
        if r.status_code == 403:
            raise HTTPException(403, "권한이 부족합니다.")
        return r.json()
    return dep

CONFIG_PATH = Path(__file__).parent / "data_config.json"


def load_data_config() -> dict:
    """data_config.json을 읽는다. 다른 컴퓨터에서 데이터 파일/컬럼명이 바뀌면
    이 json 파일만 고치면 되고, 아래 코드는 그대로 재사용된다."""
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


def resolve_data_path(data_file: str) -> Path:
    p = Path(data_file)
    return p if p.is_absolute() else Path(__file__).parent / p


def read_table_rows(path: Path) -> list:
    """엑셀(.xlsx 등) 또는 CSV 파일을 읽어 행 리스트([헤더행, 데이터행, ...])로 반환한다."""
    if path.suffix.lower() == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            return [row for row in csv.reader(f)]
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def load_full_rows():
    """(헤더, 데이터행 목록, 컬럼위치표, config, 파일경로)를 반환한다.
    관리자 '데이터 관리' 화면의 직접 수정/추가/삭제는 검사명 문자열이 아니라
    번호(항상 고유함)로 행을 찾기 때문에, 이름 표기가 조금 달라도(띄어쓰기 등) 안전하다."""
    config = load_data_config()
    path = resolve_data_path(config["data_file"])
    rows = read_table_rows(path)
    header, data_rows = rows[0], rows[1:]
    col_index = {
        internal_name: header.index(actual_header)
        for internal_name, actual_header in config["columns"].items()
        if actual_header in header
    }
    return header, data_rows, col_index, config, path


def save_full_rows(header: list, data_rows: list, path: Path):
    if path.suffix.lower() == ".csv":
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows([header] + data_rows)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(header)
        for r in data_rows:
            ws.append(r)
        wb.save(path)


def write_row_to_table(action: str, row_data: dict):
    """관리자가 피드백을 '반영 처리'할 때, 데이터 파일(엑셀 또는 CSV)에 실제로
    기존 항목을 수정하거나(action="update") 새 항목을 추가한다(action="add").
    챗봇은 매 요청마다 이 파일을 다시 읽으므로, 여기서 저장하면 바로 챗봇에 반영된다."""
    config = load_data_config()
    path = resolve_data_path(config["data_file"])
    columns = config["columns"]  # 내부이름 -> 실제 헤더명

    if path.suffix.lower() == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [row for row in csv.reader(f)]
        header = rows[0]
        col_index = {internal: header.index(actual) for internal, actual in columns.items() if actual in header}
        name_idx = col_index.get("검사명")

        if action == "update":
            target = row_data.get("검사명")
            found = False
            for i in range(1, len(rows)):
                if name_idx is not None and name_idx < len(rows[i]) and rows[i][name_idx] == target:
                    for key, idx in col_index.items():
                        if key in row_data and idx < len(rows[i]):
                            rows[i][idx] = str(row_data[key])
                    found = True
                    break
            if not found:
                raise ValueError(f"'{target}' 항목을 찾을 수 없습니다.")
        else:
            if not row_data.get("번호"):
                row_data["번호"] = len(rows)
            new_row = [""] * len(header)
            for key, idx in col_index.items():
                if key in row_data:
                    new_row[idx] = str(row_data[key])
            rows.append(new_row)

        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows)
        return

    wb = openpyxl.load_workbook(path)
    ws = wb.active
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    col_index = {internal: header.index(actual) for internal, actual in columns.items() if actual in header}

    if action == "update":
        target = row_data.get("검사명")
        name_idx = col_index.get("검사명")
        found = False
        for row in ws.iter_rows(min_row=2):
            if name_idx is not None and row[name_idx].value == target:
                for key, idx in col_index.items():
                    if key in row_data:
                        row[idx].value = row_data[key]
                found = True
                break
        if not found:
            raise ValueError(f"'{target}' 항목을 찾을 수 없습니다.")
    else:
        if not row_data.get("번호"):
            row_data["번호"] = ws.max_row  # 1행=헤더이므로 max_row가 곧 다음 번호와 같다
        new_row = [None] * len(header)
        for key, idx in col_index.items():
            if key in row_data:
                new_row[idx] = row_data[key]
        ws.append(new_row)

    wb.save(path)


def _load_table():
    """설정된 데이터 파일을 읽어 (데이터 행 목록, 컬럼 위치표)를 반환한다.
    load_context_from_file()과 /api/items, /api/lookup이 이 함수를 공유해서 쓴다."""
    config = load_data_config()
    path = resolve_data_path(config["data_file"])
    rows = read_table_rows(path)
    if not rows:
        return [], {}, config

    header, body = rows[0], rows[1:]
    col_index = {
        internal_name: header.index(actual_header)
        for internal_name, actual_header in config["columns"].items()
        if actual_header in header
    }
    return body, col_index, config


def _get(row, col_index, name):
    idx = col_index.get(name)
    return row[idx] if idx is not None and idx < len(row) else ""


def load_context_from_file() -> str:
    """설정된 데이터 파일(엑셀 또는 CSV)을 읽어 프롬프트에 넣을 참고자료 문자열을 만든다.
    데이터 파일에 행을 추가/수정하면 서버 재시작 없이 다음 질문부터 바로 반영된다."""
    body, col_index, config = _load_table()
    if not body:
        return "[참고 자료 없음]"

    lines = [config.get("context_title", ""), ""]
    for row in body:
        검사명 = _get(row, col_index, "검사명")
        if not 검사명:
            continue
        lines.append(f"{_get(row, col_index, '번호')}) {검사명}")
        lines.append(f"- 목적: {_get(row, col_index, '목적')}")
        lines.append(f"- 검사 전 간호: {_get(row, col_index, '검사전간호')}")
        lines.append(f"- 검사 후 간호: {_get(row, col_index, '검사후간호')}")
        lines.append(f"- 주의사항: {_get(row, col_index, '주의사항')}")
        lines.append("")
    return "\n".join(lines)


# ===================== 로그인 / 계정 / 피드백 =====================
# 이 챗봇은 병원 실제 직원계정(SSO)과는 아직 연결되어 있지 않다.
# 지금은 이 컴퓨터의 users.json / feedback.json 파일에 저장하는 자체 로그인이며,
# 나중에 병원 직원계정 시스템과 연동하게 되면 이 부분만 교체하면 된다.

USERS_PATH = Path(__file__).parent / "users.json"
FEEDBACK_PATH = Path(__file__).parent / "feedback.json"

SESSIONS: dict = {}  # token -> {"user_id": ...}


def hash_password(password: str, salt: str = None) -> str:
    salt = salt or secrets.token_hex(8)
    digest = hashlib.sha256((salt + password).encode("utf-8")).hexdigest()
    return f"{salt}${digest}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        salt, _ = stored_hash.split("$", 1)
    except ValueError:
        return False
    return hash_password(password, salt) == stored_hash


def load_users() -> list:
    if not USERS_PATH.exists():
        return []
    with open(USERS_PATH, encoding="utf-8") as f:
        return json.load(f)


def save_users(users: list):
    with open(USERS_PATH, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)


def find_user(users: list, user_id: str):
    return next((u for u in users if u["id"] == user_id), None)


def ensure_seed_admin():
    """users.json이 아예 없으면(최초 실행) 개발자용 관리자 계정 1개를 만들어둔다."""
    if USERS_PATH.exists():
        return
    save_users([{
        "id": "admin",
        "name": "관리자(개발자)",
        "role": "개발자",
        "department": "간호본부",
        "password_hash": hash_password("admin1234!"),
        "is_admin": True,
        "can_view_logs": True,
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }])
    logger.warning("최초 실행: admin / admin1234! 계정을 만들었습니다. 로그인 후 꼭 비밀번호를 바꾸세요.")


def migrate_users():
    """예전 버전에서 만들어진 users.json에는 department/can_view_logs가 없을 수 있다.
    관리자 계정은 로그 열람 권한을 자동으로 유지시켜(하위호환) 갑자기 못 보게 되는 일이 없도록 한다."""
    users = load_users()
    changed = False
    for u in users:
        if "department" not in u:
            u["department"] = ""
            changed = True
        if "can_view_logs" not in u:
            u["can_view_logs"] = bool(u.get("is_admin"))
            changed = True
    if changed:
        save_users(users)


ensure_seed_admin()
migrate_users()


def load_feedback() -> list:
    if not FEEDBACK_PATH.exists():
        return []
    with open(FEEDBACK_PATH, encoding="utf-8") as f:
        return json.load(f)


def save_feedback(items: list):
    with open(FEEDBACK_PATH, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=2)


ACCESS_LOG_PATH = Path(__file__).parent / "access_log.json"
MAX_LOG_ENTRIES = 1000


def load_access_log() -> list:
    if not ACCESS_LOG_PATH.exists():
        return []
    with open(ACCESS_LOG_PATH, encoding="utf-8") as f:
        return json.load(f)


def log_event(user: dict, event_type: str, detail: str = ""):
    """누가 언제 로그인했는지·무엇을 물었는지 기록한다(관리자 대시보드의 접속·검색 로그용).
    최근 MAX_LOG_ENTRIES건만 남기고 오래된 기록은 자동으로 정리한다."""
    items = load_access_log()
    items.append({
        "at": datetime.now().isoformat(timespec="seconds"),
        "user_id": user["id"],
        "user_name": user["name"],
        "role": user["role"],
        "type": event_type,
        "detail": detail,
    })
    items = items[-MAX_LOG_ENTRIES:]
    with open(ACCESS_LOG_PATH, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=2)


def create_session(user: dict) -> str:
    token = secrets.token_hex(24)
    SESSIONS[token] = {"user_id": user["id"]}
    return token


def get_current_user(authorization: str = Header(None)) -> dict:
    """로그인한 직원(일반 직원 + 관리자 전부 포함)인지 확인한다."""
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="로그인이 필요합니다.")
    token = authorization[len("Bearer "):].strip()
    session = SESSIONS.get(token)
    if not session:
        raise HTTPException(status_code=401, detail="로그인이 만료되었습니다. 다시 로그인해주세요.")
    user = find_user(load_users(), session["user_id"])
    if not user:
        raise HTTPException(status_code=401, detail="계정을 찾을 수 없습니다. 다시 로그인해주세요.")
    return user


def require_admin(user: dict = Depends(get_current_user)) -> dict:
    """관리자 전용 API에서 쓴다. 로그인은 했지만 관리자가 아니면 막는다."""
    if not user.get("is_admin"):
        raise HTTPException(status_code=403, detail="관리자만 접근할 수 있습니다.")
    return user


def require_logs_admin(admin: dict = Depends(require_admin)) -> dict:
    """접속·검색 로그는 관리자 중에서도 can_view_logs 권한이 있는 사람만 볼 수 있다."""
    if not admin.get("can_view_logs"):
        raise HTTPException(status_code=403, detail="로그 열람 권한이 없습니다.")
    return admin


def public_user(user: dict) -> dict:
    return {
        "id": user["id"],
        "name": user["name"],
        "role": user["role"],
        "department": user.get("department", ""),
        "is_admin": bool(user.get("is_admin")),
        "can_view_logs": bool(user.get("can_view_logs")),
    }


# 집계 질문(금식시간 비교)용 표 - 모델이 숫자를 지어내지 않도록 코드에서 직접 계산한다.
# 채혈은 "검사에 따라 다름"이라 최댓값/최솟값 비교에서 제외한다.
FASTING_HOURS = {
    "EGD(위내시경)": 8,
    "대장내시경": 0,
    "수혈": 0,
    "조영CT": 4,
    "MRI": 0,
    "심전도": 0,
    "복부초음파": 7,  # 표시는 6~8시간, 비교용 대표값
}
FASTING_DISPLAY = {
    "EGD(위내시경)": "8시간",
    "대장내시경": "0시간(저잔사식·장정결제로 대체)",
    "수혈": "0시간",
    "조영CT": "4시간",
    "MRI": "0시간",
    "채혈": "검사별 0~8시간(검사에 따라 다름)",
    "심전도": "0시간",
    "복부초음파": "6~8시간",
}

AGG_KEYWORDS = ["가장 길", "가장 짧", "제일 길", "제일 짧", "비교", "몇 시간", "제일"]

PATIENT_INFO_WORDS = ["환자명", "주민번호", "등록번호"]


def contains_patient_info(text: str) -> bool:
    # 전화번호·주민번호처럼 하이픈으로 끊어 쓴 숫자도 잡아내기 위해,
    # 숫자·하이픈이 붙어있는 덩어리를 찾은 뒤 하이픈을 지우고 숫자만 6자리 이상인지 확인한다.
    for run in re.findall(r"[\d\-]+", text):
        if len(run.replace("-", "")) >= 6:
            return True
    return any(w in text for w in PATIENT_INFO_WORDS)


def is_aggregation_question(question: str) -> bool:
    return any(k in question for k in AGG_KEYWORDS)


def build_aggregation_answer() -> str:
    max_name = max(FASTING_HOURS, key=FASTING_HOURS.get)
    max_hours = FASTING_HOURS[max_name]
    min_hours = min(FASTING_HOURS.values())
    min_names = [n for n, h in FASTING_HOURS.items() if h == min_hours]

    answer = (
        f"금식 시간이 가장 긴 검사는 {max_name}로 {max_hours}시간입니다.\n"
        f"금식이 필요 없는(0시간) 검사는 {', '.join(min_names)}입니다.\n\n"
        f"[근거: 집계결과(금식시간 표)]"
    )
    return answer


def build_system_prompt() -> str:
    return f"""당신은 간호 임상지원 챗봇입니다. 아래 [참고 자료]에만 근거해서 한국어로 답하세요.

규칙:
1. 검사·시술명을 물으면 반드시 아래 형식으로 답하세요. 질문에 검사·시술이 여러 개 언급되면
   이 블록을 검사 개수만큼 반복하세요(예: EGD와 대장내시경을 같이 물으면 아래 블록을 2번 반복).
   질문에 검사가 1개면 1번만 출력하세요.
[목적]
(내용)
[검사 전 간호]
(내용)
[검사 후 간호]
(내용)
[주의사항]
(내용)
[근거: N) 검사명]
   * 위에서 "N"은 예시일 뿐입니다. 실제로는 [참고 자료]에 적힌 그 검사의 번호(1, 2, 3...)를
     그대로 숫자로 바꿔서 쓰세요. "N"이라는 글자를 그대로 출력하면 안 됩니다.

2. 질문이 특정 검사명을 콕 집지 않고 여러 자료에 걸친 범주형 질문이면
   (예: "출혈 위험이 있는 검사 뭐 있어?", "금식이 필요한 검사들 알려줘"),
   가장 가까운 자료 1개만 쓰지 말고 [참고 자료] 중 관련된 항목을 최대 3개까지 찾아
   각 항목의 핵심 내용을 짧게 요약해서 하나의 답으로 종합하세요. 마지막에 사용한 항목을
   모두 [근거: 1) 이름, 2) 이름, 3) 이름]처럼 한 줄에 콤마로 같이 표시하세요.
   (진짜 관련 있는 게 1~2개뿐이면 억지로 3개를 채우지 말고 있는 만큼만 쓰세요.)

3. [참고 자료]에 없는 검사·시술을 물으면 다른 설명 없이 "제공된 더미 자료에서 확인되지 않습니다." 라고만 답하세요.
4. 검사명과 관련 없는 일반적인 질문(인사 등)은 위 형식 없이 한 단락으로 짧게 답하세요.
5. 절대 숫자나 사실을 지어내지 말고, [참고 자료]에 있는 내용만 사용하세요.

[참고 자료]
{load_context_from_file()}"""


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/central-auth/whoami")
async def central_auth_whoami(user: dict = Depends(require_central_level(1))):
    """과정 통합 인증 서버 연동 데모용 엔드포인트. 기존 자체 로그인(관리자/직원 계정)과는
    무관하며, 이 앱이 인증 서버에 app_slug로 등록된 뒤에만 정상 동작한다."""
    return user


# ===================== 로그인 =====================

@app.post("/api/auth/login")
async def login(request: Request):
    body = await request.json()
    user_id = (body.get("id") or "").strip()
    password = body.get("password") or ""

    user = find_user(load_users(), user_id)
    if not user or not verify_password(password, user["password_hash"]):
        # 존재하는 아이디인데 비밀번호만 틀렸을 때만 실패 기록을 남긴다(계정 탈취 시도 감지용).
        if user:
            log_event(user, "로그인실패")
        return JSONResponse(status_code=401, content={"error": "아이디 또는 비밀번호가 올바르지 않습니다."})

    token = create_session(user)
    log_event(user, "로그인")
    return {"token": token, "user": public_user(user)}


@app.post("/api/auth/logout")
def logout(authorization: str = Header(None)):
    if authorization and authorization.startswith("Bearer "):
        SESSIONS.pop(authorization[len("Bearer "):].strip(), None)
    return {"ok": True}


@app.get("/api/auth/me")
def me(user: dict = Depends(get_current_user)):
    return public_user(user)


@app.patch("/api/me")
async def update_me(request: Request, user: dict = Depends(get_current_user)):
    """마이페이지 - 본인 표시 이름만 스스로 바꿀 수 있다. 아이디·직책·관리자여부는 관리자만 바꿀 수 있다."""
    body = await request.json()
    name = (body.get("name") or "").strip()
    if not name:
        return JSONResponse(status_code=400, content={"error": "이름을 입력해주세요."})

    users = load_users()
    target = find_user(users, user["id"])
    target["name"] = name
    save_users(users)
    return public_user(target)


@app.post("/api/auth/change-password")
async def change_password(request: Request, user: dict = Depends(get_current_user)):
    """마이페이지 - 본인이 직접 비밀번호를 바꾼다(관리자를 거치지 않음)."""
    body = await request.json()
    current_password = body.get("current_password") or ""
    new_password = body.get("new_password") or ""

    if len(new_password) < 4:
        return JSONResponse(status_code=400, content={"error": "새 비밀번호는 4자 이상이어야 합니다."})

    users = load_users()
    target = find_user(users, user["id"])
    if not verify_password(current_password, target["password_hash"]):
        return JSONResponse(status_code=400, content={"error": "현재 비밀번호가 올바르지 않습니다."})

    target["password_hash"] = hash_password(new_password)
    save_users(users)
    return {"ok": True}


# ===================== 피드백 / 수정·추가 요청 =====================

FEEDBACK_CATEGORIES = ["수정요청", "추가요청", "기타피드백"]
FEEDBACK_STATUSES = ["대기", "확인함", "반영완료", "반려"]


@app.get("/api/feedback/categories")
def feedback_categories(user: dict = Depends(get_current_user)):
    return FEEDBACK_CATEGORIES


@app.post("/api/feedback")
async def submit_feedback(request: Request, user: dict = Depends(get_current_user)):
    body = await request.json()
    category = body.get("category") if body.get("category") in FEEDBACK_CATEGORIES else "기타피드백"
    target = (body.get("target") or "").strip()
    content = (body.get("content") or "").strip()
    if not content:
        return JSONResponse(status_code=400, content={"error": "내용을 입력해주세요."})

    items = load_feedback()
    entry = {
        "id": str(uuid.uuid4())[:8],
        "submitted_by_id": user["id"],
        "submitted_by_name": user["name"],
        "submitted_by_role": user["role"],
        "submitted_at": datetime.now().isoformat(timespec="seconds"),
        "category": category,
        "target": target,
        "content": content,
        "status": "대기",
        "admin_note": "",
        "reviewed_by": "",
        "reviewed_at": "",
        "notified": False,  # 결과(반영완료/반려)를 아직 본인에게 알리지 않았음
    }
    items.append(entry)
    save_feedback(items)
    return {"ok": True, "id": entry["id"]}


@app.get("/api/my/feedback")
def my_feedback(user: dict = Depends(get_current_user)):
    """내가 이전에 제출한 요청·피드백의 처리 상태를 확인한다."""
    items = [f for f in load_feedback() if f["submitted_by_id"] == user["id"]]
    return list(reversed(items))


@app.post("/api/my/feedback/{feedback_id}/ack")
def ack_my_feedback(feedback_id: str, user: dict = Depends(get_current_user)):
    """로그인 시 뜬 결과 팝업을 확인했다는 표시. 다음 로그인부터는 다시 안 뜬다."""
    items = load_feedback()
    entry = next((f for f in items if f["id"] == feedback_id and f["submitted_by_id"] == user["id"]), None)
    if not entry:
        return JSONResponse(status_code=404, content={"error": "해당 피드백을 찾을 수 없습니다."})
    entry["notified"] = True
    save_feedback(items)
    return {"ok": True}


# ===================== 관리자: 피드백 검토 =====================

@app.get("/api/admin/feedback")
def admin_list_feedback(admin: dict = Depends(require_admin)):
    return list(reversed(load_feedback()))


@app.patch("/api/admin/feedback/{feedback_id}")
async def admin_update_feedback(feedback_id: str, request: Request, admin: dict = Depends(require_admin)):
    body = await request.json()
    items = load_feedback()
    entry = next((f for f in items if f["id"] == feedback_id), None)
    if not entry:
        return JSONResponse(status_code=404, content={"error": "해당 피드백을 찾을 수 없습니다."})

    if "status" in body and body["status"] in FEEDBACK_STATUSES:
        if body["status"] != entry["status"]:
            entry["notified"] = False  # 상태가 바뀌면 본인에게 다시 알려야 하니 미확인으로 되돌린다
        entry["status"] = body["status"]
    if "admin_note" in body:
        entry["admin_note"] = body["admin_note"]
    entry["reviewed_by"] = admin["name"]
    entry["reviewed_at"] = datetime.now().isoformat(timespec="seconds")

    save_feedback(items)
    return {"ok": True}


# ===================== 관리자: 데이터 직접 관리 (번호 기준) =====================
# 위 "요청 반영 처리"는 검사명을 문자열로 비교해서 기존/신규를 구분하다 보니
# 띄어쓰기 등이 다르면 실수로 중복이 생길 수 있었다. 여기 4개 API는 항상 "번호"로
# 정확히 하나의 행을 찾기 때문에, 관리자가 목록을 보면서 직접 안전하게 고칠 수 있다.

@app.get("/api/admin/data")
def admin_list_data(admin: dict = Depends(require_admin)):
    _, data_rows, col_index, config, _ = load_full_rows()
    result = []
    for row in data_rows:
        name_idx = col_index.get("검사명")
        if name_idx is not None and name_idx < len(row) and row[name_idx]:
            result.append({key: (row[idx] if idx < len(row) and row[idx] is not None else "") for key, idx in col_index.items()})
    return result


@app.post("/api/admin/data")
async def admin_add_data(request: Request, admin: dict = Depends(require_admin)):
    body = await request.json()
    if not (body.get("검사명") or "").strip():
        return JSONResponse(status_code=400, content={"error": "검사명을 입력해주세요."})

    header, data_rows, col_index, config, path = load_full_rows()
    next_num = body.get("번호") or (len(data_rows) + 1)
    new_row = [""] * len(header)
    for key, idx in col_index.items():
        new_row[idx] = next_num if key == "번호" else body.get(key, "")
    data_rows.append(new_row)
    save_full_rows(header, data_rows, path)
    return {"ok": True}


@app.patch("/api/admin/data/{number}")
async def admin_update_data(number: str, request: Request, admin: dict = Depends(require_admin)):
    body = await request.json()
    header, data_rows, col_index, config, path = load_full_rows()
    num_idx = col_index.get("번호")

    found = False
    for row in data_rows:
        if num_idx is not None and num_idx < len(row) and str(row[num_idx]) == str(number):
            for key, idx in col_index.items():
                if key in body:
                    while len(row) <= idx:
                        row.append("")
                    row[idx] = body[key]
            found = True
            break

    if not found:
        return JSONResponse(status_code=404, content={"error": "해당 번호를 찾을 수 없습니다."})

    save_full_rows(header, data_rows, path)
    return {"ok": True}


@app.delete("/api/admin/data/{number}")
def admin_delete_data(number: str, admin: dict = Depends(require_admin)):
    header, data_rows, col_index, config, path = load_full_rows()
    num_idx = col_index.get("번호")

    new_rows = [
        r for r in data_rows
        if not (num_idx is not None and num_idx < len(r) and str(r[num_idx]) == str(number))
    ]
    if len(new_rows) == len(data_rows):
        return JSONResponse(status_code=404, content={"error": "해당 번호를 찾을 수 없습니다."})

    save_full_rows(header, new_rows, path)
    return {"ok": True}


@app.get("/api/admin/item")
def admin_get_item(name: str, admin: dict = Depends(require_admin)):
    """관리자가 피드백을 처리할 때, 기존 항목이면 현재 값을 미리 채워서 보여주기 위한 조회."""
    body, col_index, config = _load_table()
    for row in body:
        if _get(row, col_index, "검사명") == name:
            return {key: _get(row, col_index, key) for key in config["columns"].keys()}
    return JSONResponse(status_code=404, content={"error": "해당 항목을 찾을 수 없습니다."})


@app.post("/api/admin/feedback/{feedback_id}/apply")
async def admin_apply_feedback(feedback_id: str, request: Request, admin: dict = Depends(require_admin)):
    """피드백 내용을 실제 데이터 파일에 반영(수정 또는 추가)하고, 상태를 반영완료로 바꾼다.
    저장 즉시 챗봇도 다음 질문부터 이 내용으로 답한다(재시작 불필요)."""
    body = await request.json()
    action = body.get("action")
    row_data = dict(body.get("row") or {})

    if action not in ("update", "add"):
        return JSONResponse(status_code=400, content={"error": "action은 update 또는 add 여야 합니다."})
    if not (row_data.get("검사명") or "").strip():
        return JSONResponse(status_code=400, content={"error": "검사명을 입력해주세요."})

    try:
        write_row_to_table(action, row_data)
    except ValueError as e:
        return JSONResponse(status_code=400, content={"error": str(e)})
    except FileNotFoundError:
        return JSONResponse(status_code=500, content={"error": "데이터 파일을 찾을 수 없습니다."})

    items = load_feedback()
    entry = next((f for f in items if f["id"] == feedback_id), None)
    if entry:
        if entry["status"] != "반영완료":
            entry["notified"] = False
        entry["status"] = "반영완료"
        if body.get("admin_note"):
            entry["admin_note"] = body["admin_note"]
        entry["reviewed_by"] = admin["name"]
        entry["reviewed_at"] = datetime.now().isoformat(timespec="seconds")
        save_feedback(items)

    return {"ok": True}


# ===================== 관리자: 계정 관리 =====================

def get_last_login(logs: list, user_id: str) -> str:
    for e in sorted(logs, key=lambda x: x["at"], reverse=True):
        if e.get("user_id") == user_id and e["type"] == "로그인":
            return e["at"]
    return ""


@app.get("/api/admin/users")
def admin_list_users(admin: dict = Depends(require_admin)):
    logs = load_access_log()
    result = []
    for u in load_users():
        info = public_user(u)
        last_login = get_last_login(logs, u["id"])
        info["last_login"] = last_login
        info["inactive"] = bool(last_login) and (
            datetime.now() - datetime.fromisoformat(last_login)
        ).days >= 60
        result.append(info)
    return result


@app.post("/api/admin/users")
async def admin_create_user(request: Request, admin: dict = Depends(require_admin)):
    body = await request.json()
    user_id = (body.get("id") or "").strip()
    name = (body.get("name") or "").strip()
    role = body.get("role") if body.get("role") in STAFF_ROLES else "일반간호사"
    department = (body.get("department") or "").strip()
    password = body.get("password") or ""
    is_admin_flag = bool(body.get("is_admin", False))
    can_view_logs_flag = bool(body.get("can_view_logs", False))

    if not user_id or not name or not password:
        return JSONResponse(status_code=400, content={"error": "아이디·이름·비밀번호를 모두 입력해주세요."})

    users = load_users()
    if find_user(users, user_id):
        return JSONResponse(status_code=400, content={"error": "이미 존재하는 아이디입니다."})

    users.append({
        "id": user_id,
        "name": name,
        "role": role,
        "department": department,
        "password_hash": hash_password(password),
        "is_admin": is_admin_flag,
        "can_view_logs": can_view_logs_flag,
        "created_at": datetime.now().isoformat(timespec="seconds"),
    })
    save_users(users)
    return {"ok": True}


@app.patch("/api/admin/users/{user_id}")
async def admin_update_user(user_id: str, request: Request, admin: dict = Depends(require_admin)):
    body = await request.json()
    users = load_users()
    target = find_user(users, user_id)
    if not target:
        return JSONResponse(status_code=404, content={"error": "해당 계정을 찾을 수 없습니다."})

    if "role" in body and body["role"] in STAFF_ROLES:
        target["role"] = body["role"]
    if "department" in body:
        target["department"] = (body["department"] or "").strip()
    if "is_admin" in body:
        target["is_admin"] = bool(body["is_admin"])
    if "can_view_logs" in body:
        target["can_view_logs"] = bool(body["can_view_logs"])
    if body.get("password"):
        target["password_hash"] = hash_password(body["password"])

    save_users(users)
    return {"ok": True}


@app.delete("/api/admin/users/{user_id}")
def admin_delete_user(user_id: str, admin: dict = Depends(require_admin)):
    if user_id == admin["id"]:
        return JSONResponse(status_code=400, content={"error": "본인 계정은 삭제할 수 없습니다."})

    users = load_users()
    remaining = [u for u in users if u["id"] != user_id]
    if len(remaining) == len(users):
        return JSONResponse(status_code=404, content={"error": "해당 계정을 찾을 수 없습니다."})

    save_users(remaining)
    return {"ok": True}


def get_suspicious_accounts(logs: list, threshold: int = 3) -> list:
    """마지막 로그인 성공 이후 로그인실패가 threshold번 이상 쌓인 계정을 찾는다(계정 탈취 시도 의심)."""
    fails_since_success = {}
    names = {}
    for e in sorted(logs, key=lambda x: x["at"]):
        uid = e.get("user_id")
        names[uid] = e.get("user_name", uid)
        if e["type"] == "로그인":
            fails_since_success[uid] = 0
        elif e["type"] == "로그인실패":
            fails_since_success[uid] = fails_since_success.get(uid, 0) + 1
    return [
        {"user_id": uid, "user_name": names.get(uid, uid), "fail_count": cnt}
        for uid, cnt in fails_since_success.items() if cnt >= threshold
    ]


# ===================== 관리자: 현황판 =====================

@app.get("/api/admin/stats")
def admin_stats(admin: dict = Depends(require_admin)):
    users = load_users()
    feedback = load_feedback()
    logs = load_access_log()
    body, col_index, _ = _load_table()
    return {
        "total_users": len(users),
        "total_admins": sum(1 for u in users if u.get("is_admin")),
        "role_counts": {role: sum(1 for u in users if u["role"] == role) for role in STAFF_ROLES},
        "total_data_items": sum(1 for row in body if _get(row, col_index, "검사명")),
        "feedback_total": len(feedback),
        "feedback_by_status": {s: sum(1 for f in feedback if f["status"] == s) for s in FEEDBACK_STATUSES},
        "logs_today": sum(1 for e in logs if e["at"].startswith(datetime.now().strftime("%Y-%m-%d"))),
        "suspicious_accounts": get_suspicious_accounts(logs) if admin.get("can_view_logs") else [],
    }


# ===================== 관리자: 접속·검색 로그 =====================

LOG_TYPES = ["로그인", "로그인실패", "질문", "즉시조회", "차단"]


@app.get("/api/admin/logs")
def admin_logs(q: str = "", date_from: str = "", date_to: str = "", type: str = "", admin: dict = Depends(require_logs_admin)):
    """누가 언제 로그인했고 무엇을 물어봤는지(즉시조회 포함) 최근 기록순으로 보여준다.
    q: 이름/직책 검색, date_from/date_to: YYYY-MM-DD 형식 날짜 범위, type: 로그 종류."""
    logs = list(reversed(load_access_log()))
    if q:
        logs = [e for e in logs if q in e.get("user_name", "") or q in e.get("role", "")]
    if date_from:
        logs = [e for e in logs if e["at"][:10] >= date_from]
    if date_to:
        logs = [e for e in logs if e["at"][:10] <= date_to]
    if type:
        logs = [e for e in logs if e["type"] == type]
    return logs[:300]


@app.get("/api/admin/logs/export")
def admin_logs_export(admin: dict = Depends(require_logs_admin)):
    """접속·검색 로그 전체를 엑셀 파일로 내려받는다(감사 목적)."""
    logs = list(reversed(load_access_log()))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "접속검색로그"
    ws.append(["시간", "아이디", "이름", "직책", "종류", "내용"])
    for e in logs:
        ws.append([e["at"], e.get("user_id", ""), e.get("user_name", ""), e.get("role", ""), e["type"], e.get("detail", "")])
    for col, width in zip("ABCDEF", [20, 12, 14, 14, 12, 50]):
        ws.column_dimensions[col].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"접속검색로그_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )


@app.get("/api/items")
def list_items(user: dict = Depends(get_current_user)):
    """빠른 조회 버튼을 화면에서 자동으로 만들기 위한 검사명 목록.
    데이터 파일에 행이 추가되면 여기도 재시작 없이 바로 반영된다."""
    body, col_index, _ = _load_table()
    items = []
    for row in body:
        검사명 = _get(row, col_index, "검사명")
        if 검사명:
            items.append({"번호": _get(row, col_index, "번호"), "검사명": 검사명})
    return items


@app.get("/api/lookup")
def lookup_item(item: str, field: str, user: dict = Depends(get_current_user)):
    """AI 호출 없이 데이터 파일에서 특정 검사의 특정 항목을 그대로 찾아 즉시 반환한다."""
    log_event(user, "즉시조회", f"{item} / {field}")
    body, col_index, _ = _load_table()
    for row in body:
        검사명 = _get(row, col_index, "검사명")
        if 검사명 == item:
            value = _get(row, col_index, field)
            번호 = _get(row, col_index, "번호")
            return {"value": str(value) if value else "(자료 없음)", "source": f"{번호}) {검사명}"}
    return JSONResponse(status_code=404, content={"error": "해당 항목을 찾을 수 없습니다."})


@app.post("/api/chat")
async def chat(request: Request, user: dict = Depends(get_current_user)):
    body = await request.json()
    question = (body.get("question") or "").strip()

    if not question:
        return JSONResponse(status_code=400, content={"error": "질문을 입력해주세요."})

    if contains_patient_info(question):
        logger.warning("환자 식별정보 의심 입력 차단: %s", question)
        log_event(user, "차단", "환자 식별정보 의심 입력이라 차단됨 (내용은 기록하지 않음)")
        return JSONResponse(
            status_code=400,
            content={"error": "환자 식별정보는 입력할 수 없습니다 (더미전용)."},
        )

    log_event(user, "질문", question)

    # 집계 질문은 모델에게 묻지 않고 코드가 직접 계산해서 결정론적으로 답한다(환각 방지).
    if is_aggregation_question(question):
        answer = build_aggregation_answer()

        async def generate_agg():
            for ch in answer.replace("\n", "\\n"):
                yield f"data: {ch}\n\n"
            yield "data: [DONE]\n\n"

        return StreamingResponse(generate_agg(), media_type="text/event-stream")

    system_prompt = build_system_prompt()

    async def generate():
        async with httpx.AsyncClient(timeout=180) as client:
            async with client.stream(
                "POST",
                CHAT_MODEL_URL,
                json={
                    "model": CHAT_MODEL_NAME,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": question},
                    ],
                    "stream": True,
                },
            ) as resp:
                async for line in resp.aiter_lines():
                    if line:
                        try:
                            data = json.loads(line)
                            token = data.get("message", {}).get("content", "")
                            if token:
                                # SSE 한 줄(data: ...) 안에 실제 줄바꿈이 들어가면 그 다음 줄이
                                # "data: " 접두사 없이 나가 프론트에서 통째로 버려지므로 이스케이프한다.
                                safe_token = token.replace("\n", "\\n")
                                yield f"data: {safe_token}\n\n"
                        except json.JSONDecodeError:
                            pass
        yield "data: [DONE]\n\n"

    return StreamingResponse(generate(), media_type="text/event-stream")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)
