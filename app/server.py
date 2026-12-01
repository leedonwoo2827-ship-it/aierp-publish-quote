"""ERP 본체 + 옆 채팅 패널 웹 서버 (이 PC 전용, 127.0.0.1)."""
from __future__ import annotations

import datetime as dt
import io
import json
import sys
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from fastapi import FastAPI, File, HTTPException, UploadFile  # noqa: E402
from fastapi.responses import FileResponse, StreamingResponse  # noqa: E402
from fastapi.staticfiles import StaticFiles  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from pydantic import BaseModel  # noqa: E402

from app import chat  # noqa: E402
from core import store  # noqa: E402
from core.config import load_config, workbook_path  # noqa: E402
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


@app.get("/api/config")
def get_config():
    cfg = load_config()
    cfg["providers"] = chat.providers()
    cfg["session"] = str(uuid.uuid4())
    return cfg


@app.get("/api/sheet/{name}")
def get_sheet(name: str, q: str = "", where: str = ""):
    try:
        rows = store.filter_rows(store.read(name), json.loads(where) if where else None, q or None)
    except Exception as e:
        _err(e)
    return {"rows": rows, "total": len(rows)}


class RowChange(BaseModel):
    key: str
    changes: dict


@app.post("/api/sheet/{name}/row")
def post_row(name: str, body: RowChange):
    try:
        store.backup("edit")
        return store.update_row(name, body.key, body.changes)
    except Exception as e:
        _err(e)


@app.get("/api/dashboard")
def dashboard():
    cfg = load_config()
    d = cfg.get("dashboard", {})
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
def call_tool(name: str, body: ToolCall):
    tools = {**{f.__name__: f for f in COMMON_TOOLS}, **_domain_tools()}
    if name not in tools:
        raise HTTPException(404, f"없는 도구: {name}")
    try:
        return {"result": tools[name](**body.args)}
    except Exception as e:
        _err(e)


@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    """엑셀을 올리면 헤더가 가장 많이 맞는 시트를 찾아 행을 덧붙인다 (key 중복은 건너뜀)."""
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
def download():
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
def post_chat(body: ChatBody):
    def gen():
        for ev in chat.run_chat(body.message, body.session, body.provider, body.mode):
            yield f"data: {json.dumps(ev, ensure_ascii=False)}\n\n"
    return StreamingResponse(gen(), media_type="text/event-stream")


@app.get("/")
def index():
    return FileResponse(STATIC / "index.html")


app.mount("/static", StaticFiles(directory=STATIC), name="static")


if __name__ == "__main__":
    import uvicorn

    port = load_config().get("port", 8700)
    if "--open" in sys.argv:
        import threading
        import webbrowser
        threading.Timer(1.2, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    uvicorn.run(app, host="127.0.0.1", port=port)
