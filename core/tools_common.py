"""모든 솔루션이 같이 쓰는 도구. MCP와 화면이 같은 함수를 부른다."""
from __future__ import annotations

from typing import Any

from . import store
from .config import load_config


def list_sheets() -> list[dict]:
    """이 ERP의 시트 목록과 각 시트의 열·key·상태값을 돌려준다. 처음에 한 번 불러 구조를 파악한다."""
    out = []
    for s in load_config()["sheets"]:
        out.append({
            "name": s["name"],
            "desc": s.get("desc", ""),
            "key": s.get("key"),
            "columns": [c["name"] for c in s.get("columns", [])],
            "status_column": s.get("status_column"),
            "statuses": s.get("statuses", []),
            "rows": len(store.read(s["name"])),
        })
    return out


def read_sheet(sheet: str, where: dict[str, Any] | None = None, q: str | None = None,
               limit: int = 50) -> dict:
    """시트의 행을 읽는다. where={"열": 값}은 정확히 같은 값, q는 모든 열에서 부분 검색. 최대 limit행."""
    rows = store.filter_rows(store.read(sheet), where, q)
    return {"sheet": sheet, "total": len(rows), "rows": rows[:limit]}


def summarize(sheet: str, by: str, value: str | None = None, agg: str = "count") -> list[dict]:
    """시트를 한 열(by) 기준으로 묶어 건수(agg=count) 또는 합계(agg=sum, value 열)를 낸다."""
    return store.group_count(sheet, by, value, agg)


def update_row(sheet: str, key_value: str, changes: dict[str, Any]) -> dict:
    """key 열 값으로 한 행을 찾아 일부 열을 고친다. 고치기 전에 자동 백업한다."""
    store.backup("update")
    return store.update_row(sheet, key_value, changes)


def append_row(sheet: str, values: dict[str, Any]) -> dict:
    """시트 맨 아래에 새 행을 넣는다. 고치기 전에 자동 백업한다."""
    store.backup("append")
    return store.append_row(sheet, values)


def add_column(sheet: str, column: str, after: str | None = None) -> list[str]:
    """엑셀 시트에 빈 열을 추가한다 (기존 행 보존). 고치기 모드에서 solution.json에 열을 늘린 뒤에 쓴다."""
    store.backup("add_column")
    return store.add_column(sheet, column, after)


COMMON_TOOLS = [list_sheets, read_sheet, summarize, update_row, append_row, add_column]
