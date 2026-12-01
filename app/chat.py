"""옆 채팅 패널 — 로컬 Claude Code / Codex CLI를 구독 로그인 그대로 부른다 (API 키 없음).

- 프롬프트는 stdin으로 넘긴다 (한글·특수문자가 명령줄을 거치지 않게).
- npm .cmd 래퍼를 건너뛰고 실제 실행 파일을 직접 부른다 (cmd.exe 해석 회피).
- 모드
  ask : 묻기·시키기. 이 솔루션의 MCP 도구와 스킬만 쓴다. 파일은 못 고친다.
  fix : 고치기. 코드·설정 파일을 고칠 수 있다. 시작 전에 git 스냅샷 + 데이터 백업.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Iterator

from core import store
from core.config import DATA_DIR, ROOT

RUNTIME = DATA_DIR / "_runtime"
_sessions: dict[str, dict] = {}  # 화면 세션키 -> {provider, id, started}


def log_chat(who: str, provider: str, mode: str, message: str) -> None:
    """누가 무엇을 물었는지 남긴다 (data/_runtime/chat_log.tsv)."""
    import datetime as _dt
    RUNTIME.mkdir(parents=True, exist_ok=True)
    clean = " ".join(message.split())[:500]
    line = "\t".join([_dt.datetime.now().isoformat(timespec="seconds"), who, provider, mode, clean])
    with open(RUNTIME / "chat_log.tsv", "a", encoding="utf-8") as f:
        f.write(line + "\n")


# ---------- 실행 파일 찾기 ----------

def _npm_dir() -> Path | None:
    appdata = os.environ.get("APPDATA")
    return Path(appdata) / "npm" if appdata else None


def claude_cmd() -> list[str] | None:
    npm = _npm_dir()
    if npm:
        exe = npm / "node_modules" / "@anthropic-ai" / "claude-code" / "bin" / "claude.exe"
        if exe.exists():
            return [str(exe)]
    w = shutil.which("claude")
    return [w] if w else None


def codex_cmd() -> list[str] | None:
    npm = _npm_dir()
    node = shutil.which("node")
    if npm and node:
        js = npm / "node_modules" / "@openai" / "codex" / "bin" / "codex.js"
        if js.exists():
            return [node, str(js)]
    w = shutil.which("codex")
    return [w] if w else None


def providers() -> dict:
    return {"claude": bool(claude_cmd()), "codex": bool(codex_cmd())}


# ---------- MCP 런타임 설정 ----------

def mcp_config_file(role: str = "local") -> Path:
    """현재 파이썬(venv)으로 이 솔루션의 MCP 서버를 띄우는 설정을 만든다. role=remote 면 관리 도구 없음."""
    RUNTIME.mkdir(parents=True, exist_ok=True)
    cfg = {"mcpServers": {"erp": {"command": sys.executable,
                                   "args": [str(ROOT / "mcp_server" / "server.py")],
                                   "env": {"PYTHONIOENCODING": "utf-8", "ERP_ROLE": role}}}}
    p = RUNTIME / f"mcp_{role}.json"
    p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return p


# ---------- 고치기 모드 안전장치 ----------

def snapshot_before_fix() -> str:
    msgs = []
    try:
        store.backup("before_fix")
        msgs.append("데이터 백업")
    except Exception as e:  # 데이터가 없을 수도 있다
        msgs.append(f"데이터 백업 생략({e})")
    if (ROOT / ".git").exists():
        subprocess.run(["git", "add", "-A"], cwd=ROOT, capture_output=True)
        r = subprocess.run(["git", "commit", "-m", "고치기 전 자동 저장", "--allow-empty"],
                           cwd=ROOT, capture_output=True)
        msgs.append("git 스냅샷" if r.returncode == 0 else "git 스냅샷 실패")
    else:
        msgs.append("git 없음 — 되돌리기 불가")
    return ", ".join(msgs)


# ---------- 실행 ----------

ASK_TOOLS = ["mcp__erp", "Skill"]
FIX_TOOLS = ["mcp__erp", "Skill", "Read", "Glob", "Grep", "Edit", "Write"]

MODE_NOTE = {
    "ask": "[모드: 묻기·시키기] 파일·코드는 고치지 마세요. 데이터는 erp 도구로만 읽고 쓰세요.",
    "fix": "[모드: 고치기] 사용자가 이 ERP 자체(화면·설정·도메인 규칙)를 고쳐 달라고 합니다. CLAUDE.md의 고치기 규칙을 따르세요.",
}


def _claude_args(session: dict, mode: str, role: str = "local") -> list[str]:
    args = ["-p", "--output-format", "stream-json", "--verbose",
            "--mcp-config", str(mcp_config_file(role)), "--strict-mcp-config",
            "--allowedTools", *(FIX_TOOLS if mode == "fix" else ASK_TOOLS)]
    if mode == "fix":
        args += ["--permission-mode", "acceptEdits"]
    if session["started"]:
        args += ["--resume", session["id"]]
    else:
        args += ["--session-id", session["id"]]
    return args


def _codex_args(session: dict, mode: str, role: str = "local") -> list[str]:
    mcp_py = str(ROOT / "mcp_server" / "server.py").replace("\\", "/")
    py = sys.executable.replace("\\", "/")
    conf = ["-c", f'mcp_servers.erp.command="{py}"',
            "-c", f'mcp_servers.erp.args=["{mcp_py}"]',
            "-c", f'mcp_servers.erp.env={{ERP_ROLE="{role}", PYTHONIOENCODING="utf-8"}}']
    sandbox = ["-s", "workspace-write"] if mode == "fix" else ["-s", "read-only"]
    if session["started"] and session.get("id"):
        return ["exec", "resume", session["id"], "--json", "--skip-git-repo-check", *conf, "-"]
    return ["exec", "--json", "--skip-git-repo-check", *sandbox, *conf, "-"]


def run_chat(message: str, session_key: str, provider: str = "claude", mode: str = "ask",
             role: str = "local") -> Iterator[dict]:
    """채팅 한 번. 화면에 보낼 이벤트를 차례로 내보낸다: text / tool / info / error / done."""
    cmd = claude_cmd() if provider == "claude" else codex_cmd()
    if not cmd:
        yield {"kind": "error", "text": f"{provider} CLI를 찾지 못했습니다. 설치·로그인 후 다시 켜 주세요."}
        yield {"kind": "done"}
        return

    sess = _sessions.get(session_key)
    if not sess or sess["provider"] != provider:
        sess = {"provider": provider, "id": str(uuid.uuid4()) if provider == "claude" else None, "started": False}
        _sessions[session_key] = sess

    if mode == "fix":
        yield {"kind": "info", "text": "고치기 전 저장: " + snapshot_before_fix()}

    args = _claude_args(sess, mode, role) if provider == "claude" else _codex_args(sess, mode, role)
    prompt = f"{MODE_NOTE.get(mode, '')}\n\n{message}"
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    try:
        proc = subprocess.Popen(cmd + args, cwd=ROOT, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                stderr=subprocess.PIPE, env=env)
    except OSError as e:
        yield {"kind": "error", "text": f"실행 실패: {e}"}
        yield {"kind": "done"}
        return
    assert proc.stdin and proc.stdout and proc.stderr
    proc.stdin.write(prompt.encode("utf-8"))
    proc.stdin.close()

    got_text = False
    for raw in proc.stdout:
        line = raw.decode("utf-8", errors="replace").strip()
        if not line.startswith("{"):
            continue
        try:
            ev = json.loads(line)
        except json.JSONDecodeError:
            continue
        for out in (_parse_claude(ev, sess) if provider == "claude" else _parse_codex(ev, sess)):
            if out["kind"] == "text":
                got_text = True
            yield out
    proc.wait()
    sess["started"] = sess["started"] or proc.returncode == 0 or got_text
    if proc.returncode != 0 and not got_text:
        err = proc.stderr.read().decode("utf-8", errors="replace").strip()[-800:]
        yield {"kind": "error", "text": err or f"{provider} 종료 코드 {proc.returncode}"}
    yield {"kind": "done"}


HIDDEN_TOOLS = {"ToolSearch"}  # 화면에 보일 필요 없는 내부 도구


def _short_tool(name: str) -> str:
    return name.replace("mcp__erp__", "")


def _parse_claude(ev: dict, sess: dict) -> list[dict]:
    t = ev.get("type")
    if t == "assistant":
        out = []
        for b in ev.get("message", {}).get("content", []):
            if b.get("type") == "text" and b.get("text", "").strip():
                out.append({"kind": "text", "text": b["text"]})
            elif b.get("type") == "tool_use" and b.get("name") not in HIDDEN_TOOLS:
                out.append({"kind": "tool", "name": _short_tool(b.get("name", "")), "input": b.get("input", {})})
        return out
    if t == "result" and ev.get("is_error"):
        return [{"kind": "error", "text": str(ev.get("result") or "오류")}]
    return []


def _parse_codex(ev: dict, sess: dict) -> list[dict]:
    t = ev.get("type")
    if t == "thread.started" and ev.get("thread_id"):
        sess["id"] = ev["thread_id"]
        return []
    if t == "item.completed":
        item = ev.get("item", {})
        it = item.get("type")
        if it == "agent_message" and item.get("text"):
            return [{"kind": "text", "text": item["text"]}]
        if it == "mcp_tool_call":
            return [{"kind": "tool", "name": item.get("tool", ""), "input": item.get("arguments", {})}]
    if t in ("error", "turn.failed"):
        return [{"kind": "error", "text": json.dumps(ev, ensure_ascii=False)[:500]}]
    return []
