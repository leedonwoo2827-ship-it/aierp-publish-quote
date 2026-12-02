"""ERP 본체 + 옆 채팅 패널 웹 서버.

기본은 이 PC 전용(127.0.0.1). `--lan` 이면 사내망에 연다:
- 다른 PC는 브라우저로 http://이PC주소:포트 에 접속해 화면을 보고 채팅으로 묻는다.
- 채팅은 이 PC에서, 이 PC에 로그인된 Claude/Codex 계정으로 돈다.
- 원격 접속자는 '묻기'만 된다 (고치기 모드는 이 PC에서만).
- solution.json 의 "lan_password" 가 있으면 원격 접속 때 한 번 묻는다.
- "lan_edit": false 면 원격에서 표 직접 수정·엑셀 올리기를 막는다 (기본 true).
"""
from __future__ import annotations

import datetime as dt
import io
import json
import sys
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from fastapi import FastAPI, File, HTTPException, Request, UploadFile  # noqa: E402
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse, StreamingResponse  # noqa: E402
from fastapi.staticfiles import StaticFiles  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from pydantic import BaseModel  # noqa: E402

from app import chat  # noqa: E402
from core import store  # noqa: E402
from core.config import admin_sheets, admin_tools, load_config, workbook_path  # noqa: E402
from core.tools_common import COMMON_TOOLS  # noqa: E402

STATIC = Path(__file__).parent / "static"
app = FastAPI(title="AI ERP")


def _domain_tools() -> dict:
    """도메인 도구는 요청마다 다시 읽는다 (고치기 모드로 바뀌어도 서버를 다시 켤 필요 없음)."""
    import importlib

    import domain.tools as dt_mod
    importlib.reload(dt_mod)
    return {f.__name__: f for f in dt_mod.TOOLS}


def _err(e: Exception):
    raise HTTPException(status_code=400, detail=str(e))


LOCAL_HOSTS = {"127.0.0.1", "::1", "localhost"}


def is_local(request: Request) -> bool:
    return (request.client.host if request.client else "") in LOCAL_HOSTS


def _need_edit(request: Request):
    if not is_local(request) and not load_config().get("lan_edit", True):
        raise HTTPException(403, "원격 접속에서는 수정할 수 없습니다 (lan_edit=false)")


@app.middleware("http")
async def lan_guard(request: Request, call_next):
    """원격 접속에 비밀번호가 설정돼 있으면 쿠키로 한 번 확인한다."""
    pw = load_config().get("lan_password")
    if pw and not is_local(request) and request.url.path not in ("/login",):
        if request.cookies.get("erp_key") != pw:
            if request.url.path.startswith("/api/"):
                return HTMLResponse("로그인 필요", status_code=401)
            return RedirectResponse("/login")
    return await call_next(request)


@app.get("/login")
def login_page(key: str = ""):
    pw = load_config().get("lan_password")
    if pw and key == pw:
        r = RedirectResponse("/")
        r.set_cookie("erp_key", key, httponly=True, samesite="lax")
        return r
    msg = "<p style='color:#c0392b'>비밀번호가 다릅니다</p>" if key else ""
    return HTMLResponse(f"""<!doctype html><meta charset=utf-8><meta name=viewport content='width=device-width'>
<body style="font-family:Pretendard,'Malgun Gothic',sans-serif;display:grid;place-items:center;height:90vh;background:#f4f5f2">
<form style="background:#fff;padding:28px;border-radius:14px;border:1px solid #e3e6df">
<b>{load_config().get('title','AI ERP')}</b><p>접속 비밀번호</p>{msg}
<input name=key type=password autofocus style="padding:8px 12px;border:1px solid #ccc;border-radius:10px">
<button style="padding:8px 16px;border-radius:999px;border:0;background:#1b1f1a;color:#fff">들어가기</button></form>""")


@app.get("/api/config")
def get_config(request: Request):
    cfg = load_config()
    cfg.pop("lan_password", None)
    cfg["providers"] = chat.providers()
    cfg["session"] = str(uuid.uuid4())
    cfg["is_local"] = is_local(request)
    if not cfg["is_local"]:  # 다른 PC에는 관리 메뉴를 아예 보내지 않는다
        hidden = admin_sheets()
        cfg["sheets"] = [s for s in cfg["sheets"] if not s.get("admin")]
        cfg["forms"] = [f for f in cfg.get("forms", []) if not f.get("admin")]
        cfg["dashboard"] = {k: [c for c in v if c.get("sheet") not in hidden] for k, v in cfg.get("dashboard", {}).items()}
        # 보여 줄 카드가 하나도 없거나 설정이 대시보드를 관리 전용으로 두면 대시보드 메뉴 자체를 숨긴다
        cfg["hide_dashboard"] = cfg.get("dashboard_admin", False) or not any(cfg["dashboard"].values())
    return cfg


def _need_admin_sheet(name: str, request: Request):
    if not is_local(request) and name in admin_sheets():
        raise HTTPException(403, "관리 시트는 서버를 켠 PC에서만 볼 수 있습니다")


@app.get("/api/sheet/{name}")
def get_sheet(name: str, request: Request, q: str = "", where: str = ""):
    _need_admin_sheet(name, request)
    try:
        rows = store.filter_rows(store.read(name), json.loads(where) if where else None, q or None)
    except Exception as e:
        _err(e)
    return {"rows": rows, "total": len(rows)}


class RowChange(BaseModel):
    key: str
    changes: dict


@app.post("/api/sheet/{name}/row")
def post_row(name: str, body: RowChange, request: Request):
    _need_edit(request)
    _need_admin_sheet(name, request)
    try:
        store.backup("edit")
        return store.update_row(name, body.key, body.changes)
    except Exception as e:
        _err(e)


@app.get("/api/dashboard")
def dashboard(request: Request):
    cfg = load_config()
    d = cfg.get("dashboard", {})
    if not is_local(request):  # 다른 PC에는 관리 시트 숫자를 보내지 않는다
        hidden = admin_sheets(cfg)
        d = {k: [c for c in v if c.get("sheet") not in hidden] for k, v in d.items()}
    month = dt.date.today().strftime("%Y-%m")
    cards, breakdowns = [], []
    try:
        for c in d.get("cards", []):
            since = (dt.date.today() - dt.timedelta(days=c["recent_days"])).isoformat() if c.get("recent_days") else None
            v = store.aggregate(c["sheet"], c.get("agg", "count"), c.get("column"), c.get("where"),
                                c.get("month_col"), month if c.get("this_month") else None, since)
            cards.append({**c, "value": v})
        for b in d.get("breakdowns", []):
            breakdowns.append({**b, "items": store.group_count(b["sheet"], b["by"], b.get("value"), b.get("agg", "count"))})
    except Exception as e:
        _err(e)
    return {"cards": cards, "breakdowns": breakdowns, "month": month}


class ToolCall(BaseModel):
    args: dict = {}


@app.post("/api/tool/{name}")
def call_tool(name: str, body: ToolCall, request: Request):
    if not is_local(request) and name in admin_tools():
        raise HTTPException(403, "관리 도구는 서버를 켠 PC에서만 쓸 수 있습니다")
    tools = {**{f.__name__: f for f in COMMON_TOOLS}, **_domain_tools()}
    if name not in tools:
        raise HTTPException(404, f"없는 도구: {name}")
    try:
        return {"result": tools[name](**body.args)}
    except Exception as e:
        _err(e)


@app.post("/api/upload")
async def upload(request: Request, file: UploadFile = File(...)):
    """엑셀을 올리면 헤더가 가장 많이 맞는 시트를 찾아 행을 덧붙인다 (key 중복은 건너뜀)."""
    _need_edit(request)
    data = await file.read()
    try:
        wb = load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        _err(e)
    cfg = load_config()
    report = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        head = [str(h).strip() if h is not None else "" for h in rows[0]]
        best, score = None, 0.0
        for s in cfg["sheets"]:
            cols = [c["name"] for c in s.get("columns", [])]
            if not cols:
                continue
            sc = len(set(cols) & set(head)) / len(cols)
            if sc > score:
                best, score = s, sc
        if not best or score < 0.6:
            report.append(f"'{ws.title}': 맞는 시트 없음 (일치 {score:.0%})")
            continue
        key = best.get("key")
        existing = {str(r.get(key)) for r in store.read(best["name"])} if key else set()
        store.backup("upload")
        added = skipped = 0
        for r in rows[1:]:
            rec = {h: v for h, v in zip(head, r) if h}
            if not any(v not in (None, "") for v in rec.values()):
                continue
            if key and str(rec.get(key)) in existing:
                skipped += 1
                continue
            store.append_row(best["name"], {k: v for k, v in rec.items() if k in store.headers(best["name"])})
            added += 1
        report.append(f"'{ws.title}' → {best['name']}: {added}행 추가, {skipped}행 중복 건너뜀")
    return {"report": report}


@app.get("/api/download")
def download(request: Request):
    if not is_local(request) and admin_sheets():
        raise HTTPException(403, "통합문서 받기는 서버를 켠 PC에서만 됩니다 (관리 시트 포함)")
    p = workbook_path()
    if not p.exists():
        raise HTTPException(404, "데이터 파일이 없습니다")
    return FileResponse(p, filename=p.name)


class ChatBody(BaseModel):
    message: str
    session: str
    provider: str = "claude"
    mode: str = "ask"


@app.post("/api/chat")
def post_chat(body: ChatBody, request: Request):
    local = is_local(request)
    mode = body.mode if local else "ask"  # 고치기는 이 PC에서만
    who = "이 PC" if local else (request.client.host if request.client else "?")
    chat.log_chat(who, body.provider, mode, body.message)

    def gen():
        if body.mode == "fix" and not local:
            note = {"kind": "info", "text": "원격 접속이라 고치기 대신 묻기로 진행합니다"}
            yield f"data: {json.dumps(note, ensure_ascii=False)}\n\n"
        for ev in chat.run_chat(body.message, body.session, body.provider, mode, "local" if local else "remote"):
            yield f"data: {json.dumps(ev, ensure_ascii=False)}\n\n"
    return StreamingResponse(gen(), media_type="text/event-stream")


@app.get("/")
def index():
    return FileResponse(STATIC / "index.html")


app.mount("/static", StaticFiles(directory=STATIC), name="static")


if __name__ == "__main__":
    import uvicorn

    port = load_config().get("port", 8700)
    host = "127.0.0.1"

    # 이미 켜져 있으면(run.bat 을 두 번 누른 경우) 새로 띄우지 않고 브라우저만 연다
    import socket as _socket
    with _socket.socket(_socket.AF_INET, _socket.SOCK_STREAM) as _s:
        _s.settimeout(0.5)
        _running = _s.connect_ex(("127.0.0.1", port)) == 0
    if _running:
        print(f"  이미 켜져 있습니다. 브라우저만 엽니다: http://127.0.0.1:{port}")
        if "--open" in sys.argv:
            import webbrowser
            webbrowser.open(f"http://127.0.0.1:{port}")
        sys.exit(0)

    print()
    print("  창을 닫으면 프로그램이 꺼집니다. 최소화해 두세요.")
    if "--lan" in sys.argv:
        print("  사내망 공유 모드입니다. 방화벽 창이 뜨면 [개인 네트워크] 허용을 누르세요.")
    if "--lan" in sys.argv:
        import socket
        host = "0.0.0.0"
        try:
            s_ = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s_.connect(("10.255.255.255", 1))
            ip = s_.getsockname()[0]
            s_.close()
        except OSError:
            ip = "이PC주소"
        print()
        print(f"  사내망 공유 중: http://{ip}:{port}  (다른 PC는 이 주소로 접속)")
        print("  채팅은 이 PC에 로그인된 계정으로 돕니다. 원격은 묻기만 됩니다.")
        if not load_config().get("lan_password"):
            print("  주의: lan_password 가 없어 사내망 누구나 접속할 수 있습니다 (solution.json 에 설정).")
        print()
    if "--open" in sys.argv:
        import threading
        import webbrowser
        threading.Timer(1.2, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    uvicorn.run(app, host=host, port=port)
