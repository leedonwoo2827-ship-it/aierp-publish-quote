"""솔루션 설정(solution.json)과 경로."""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
BACKUP_DIR = DATA_DIR / "_backup"
CONFIG_PATH = ROOT / "solution.json"


def load_config() -> dict:
    """요청마다 다시 읽는다. AI가 설정을 고쳐도 서버를 다시 켤 필요가 없다."""
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


def workbook_path(cfg: dict | None = None) -> Path:
    cfg = cfg or load_config()
    return DATA_DIR / cfg["workbook"]


def admin_tools(cfg: dict | None = None) -> set[str]:
    """관리자(서버를 켠 PC)만 쓰는 도구: solution.json 의 admin_tools + admin 표시된 폼의 도구."""
    cfg = cfg or load_config()
    names = set(cfg.get("admin_tools", [])) | {"add_column"}
    names |= {f["tool"] for f in cfg.get("forms", []) if f.get("admin")}
    return names


def admin_sheets(cfg: dict | None = None) -> set[str]:
    cfg = cfg or load_config()
    return {s["name"] for s in cfg["sheets"] if s.get("admin")}


def sheet_cfg(name: str, cfg: dict | None = None) -> dict:
    cfg = cfg or load_config()
    for s in cfg["sheets"]:
        if s["name"] == name:
            return s
    raise KeyError(f"설정에 없는 시트: {name}")
