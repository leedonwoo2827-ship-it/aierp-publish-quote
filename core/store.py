"""엑셀 통합문서 하나를 저장소로 쓴다 (앱 하나 = 통합문서 하나).

시트 1행은 헤더. 화면·MCP·도메인 규칙이 모두 이 모듈로만 데이터를 만진다.
"""
from __future__ import annotations

import datetime as dt
import shutil
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

from .config import BACKUP_DIR, load_config, sheet_cfg, workbook_path


class StoreError(Exception):
    pass


def _clean(v: Any) -> Any:
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time(0) else v.isoformat(sep=" ")
    if isinstance(v, dt.date):
        return v.isoformat()
    return v


def _open(path: Path | None = None):
    path = path or workbook_path()
    if not path.exists():
        raise StoreError(f"데이터 파일이 없습니다: {path.name}. sample-data/make_sample.py 를 먼저 실행하세요.")
    return load_workbook(path)


def _save(wb, path: Path | None = None) -> None:
    path = path or workbook_path()
    try:
        wb.save(path)
    except PermissionError as e:
        raise StoreError(f"{path.name} 이(가) 엑셀에서 열려 있습니다. 엑셀을 닫고 다시 하세요.") from e


def sheet_names() -> list[str]:
    return [s["name"] for s in load_config()["sheets"]]


_cache: dict = {"key": None, "sheets": {}}


def _all_sheets() -> dict[str, list[dict]]:
    """통합문서 전체를 한 번 읽어 둔다. 파일이 바뀌면(수정 시각·크기) 다시 읽는다."""
    path = workbook_path()
    if not path.exists():
        raise StoreError(f"데이터 파일이 없습니다: {path.name}. sample-data/make_sample.py 를 먼저 실행하세요.")
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size)
    if _cache["key"] != key:
        wb = load_workbook(path, read_only=True, data_only=True)
        sheets = {}
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                sheets[ws.title] = []
                continue
            header = [str(h) if h is not None else "" for h in rows[0]]
            sheets[ws.title] = [{h: _clean(v) for h, v in zip(header, r) if h}
                                for r in rows[1:] if not all(v is None or v == "" for v in r)]
        wb.close()
        _cache.update(key=key, sheets=sheets)
    return _cache["sheets"]


def read(sheet: str) -> list[dict]:
    sheets = _all_sheets()
    if sheet not in sheets:
        raise StoreError(f"통합문서에 시트가 없습니다: {sheet}")
    return [dict(r) for r in sheets[sheet]]  # 복사본 (호출한 쪽이 고쳐도 캐시는 안전)


def headers(sheet: str) -> list[str]:
    cols = sheet_cfg(sheet).get("columns")
    if cols:
        return [c["name"] for c in cols]
    wb = _open()
    return [c.value for c in wb[sheet][1] if c.value]


def filter_rows(rows: list[dict], where: dict | None = None, q: str | None = None) -> list[dict]:
    if where:
        rows = [r for r in rows if all(str(r.get(k, "")) == str(v) for k, v in where.items() if v not in (None, ""))]
    if q:
        ql = q.lower()
        rows = [r for r in rows if any(ql in str(v).lower() for v in r.values() if v is not None)]
    return rows


def backup(reason: str = "") -> Path:
    src = workbook_path()
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    dst = BACKUP_DIR / f"{src.stem}_{stamp}{('_' + reason) if reason else ''}{src.suffix}"
    shutil.copy2(src, dst)
    keep = sorted(BACKUP_DIR.glob(f"{src.stem}_*{src.suffix}"))
    for old in keep[:-30]:  # 최근 30개만 둔다
        old.unlink(missing_ok=True)
    return dst


def _key_col(sheet: str) -> str:
    key = sheet_cfg(sheet).get("key")
    if not key:
        raise StoreError(f"{sheet} 시트에 key 설정이 없어 행을 찾을 수 없습니다.")
    return key


def update_row(sheet: str, key_value: Any, changes: dict) -> dict:
    """key 열 값으로 행을 찾아 일부 열을 고친다."""
    key = _key_col(sheet)
    wb = _open()
    ws = wb[sheet]
    header = [c.value for c in ws[1]]
    if key not in header:
        raise StoreError(f"{sheet}에 key 열 {key}가 없습니다.")
    unknown = [k for k in changes if k not in header]
    if unknown:
        raise StoreError(f"{sheet}에 없는 열: {', '.join(unknown)}")
    ki = header.index(key)
    for row in ws.iter_rows(min_row=2):
        if str(row[ki].value) == str(key_value):
            for k, v in changes.items():
                row[header.index(k)].value = v
            _save(wb)
            return {header[i]: _clean(c.value) for i, c in enumerate(row) if header[i]}
    raise StoreError(f"{sheet}에서 {key}={key_value} 행을 찾지 못했습니다.")


def append_row(sheet: str, values: dict) -> dict:
    wb = _open()
    ws = wb[sheet]
    header = [c.value for c in ws[1]]
    unknown = [k for k in values if k not in header]
    if unknown:
        raise StoreError(f"{sheet}에 없는 열: {', '.join(unknown)}")
    ws.append([values.get(h) for h in header])
    _save(wb)
    return {h: values.get(h) for h in header if h}


def add_column(sheet: str, column: str, after: str | None = None) -> list[str]:
    """시트 헤더에 빈 열을 추가한다 (기존 행 보존). 이미 있으면 그대로 둔다."""
    wb = _open()
    ws = wb[sheet]
    header = [c.value for c in ws[1]]
    if column in header:
        return header
    if after and after in header:
        idx = header.index(after) + 2  # 1-based, after 다음
        ws.insert_cols(idx)
        ws.cell(1, idx).value = column
    else:
        ws.cell(1, len(header) + 1).value = column
    _save(wb)
    return [c.value for c in ws[1]]


def write_sheet(sheet: str, rows: list[dict], header: list[str] | None = None) -> None:
    """시트를 통째로 다시 쓴다 (가져오기·샘플 생성용)."""
    path = workbook_path()
    wb = load_workbook(path) if path.exists() else Workbook()
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1 and sheet != "Sheet":
        wb["Sheet"].title = sheet
    if sheet in wb.sheetnames:
        idx = wb.sheetnames.index(sheet)
        wb.remove(wb[sheet])
        ws = wb.create_sheet(sheet, idx)
    else:
        ws = wb.create_sheet(sheet)
    header = header or headers(sheet)
    ws.append(header)
    for r in rows:
        ws.append([r.get(h) for h in header])
    for i, h in enumerate(header, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = max(8, min(30, len(str(h)) * 2 + 4))
    ws.freeze_panes = "A2"
    path.parent.mkdir(parents=True, exist_ok=True)
    _save(wb, path)


def next_id(sheet: str, prefix: str) -> str:
    """접두어 + 일련번호 (예: Q-2612-001)."""
    key = _key_col(sheet)
    nums = []
    for r in read(sheet):
        v = str(r.get(key, ""))
        if v.startswith(prefix):
            tail = v[len(prefix):]
            if tail.isdigit():
                nums.append(int(tail))
    return f"{prefix}{(max(nums) + 1) if nums else 1:03d}"


# ---- 집계 (대시보드·MCP 공통) ----

def _num(v: Any) -> float:
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return 0.0


def aggregate(sheet: str, agg: str = "count", column: str | None = None,
              where: dict | None = None, month_col: str | None = None, month: str | None = None,
              since: str | None = None) -> float:
    """month='YYYY-MM' 이면 그 달만, since='YYYY-MM-DD' 이면 그날 이후만 (month_col 기준)."""
    rows = filter_rows(read(sheet), where)
    if month_col and month:
        rows = [r for r in rows if str(r.get(month_col, "")).startswith(month)]
    if month_col and since:
        rows = [r for r in rows if str(r.get(month_col, ""))[:10] >= since]
    if agg == "count":
        return len(rows)
    vals = [_num(r.get(column)) for r in rows]
    if agg == "sum":
        return sum(vals)
    if agg == "avg":
        return sum(vals) / len(vals) if vals else 0.0
    raise StoreError(f"모르는 집계: {agg}")


def group_count(sheet: str, by: str, value: str | None = None, agg: str = "count") -> list[dict]:
    groups: dict[str, list[dict]] = {}
    for r in read(sheet):
        groups.setdefault(str(r.get(by) or "(빈칸)"), []).append(r)
    out = []
    for k, rs in groups.items():
        v = len(rs) if agg == "count" else sum(_num(r.get(value)) for r in rs)
        out.append({"label": k, "value": v})
    return sorted(out, key=lambda x: -x["value"])
