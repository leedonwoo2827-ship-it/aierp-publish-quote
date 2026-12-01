"""견적내역서(인쇄·제작 대행 업체 양식) 엑셀 → 과거견적 + 견적항목.

양식 (실자료에서 확인):
- '견적일' 옆 칸: 엑셀 날짜 숫자
- '견적품명' 줄: 제목 · 'NNNpage' · 판형 · 도수 · 'NNN부'
- '품명' 머리줄에서 수량·단가·공급가액 열 위치를 찾는다
- 구분(표지·면지·본문·편집·랩핑·물류공과…) → 줄마다 품명·세부·수량·단가·공급가액, '소계', '총계'
한 파일에 시트가 여러 개면 시트 하나 = 견적 하나. 빈 시트는 건너뛴다.
수신처·업체 연락처·사업자번호 같은 개인정보는 읽지 않는다.
"""
from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

from openpyxl import load_workbook

SECTION_ALIASES = {"물류공과": "기타", "랩핑": "기타"}


def _s(v) -> str:
    return "" if v is None else str(v).strip()


def _num(v):
    if v is None or _s(v) == "":
        return None
    if isinstance(v, (int, float)):
        return v
    t = _s(v).replace(",", "")
    try:
        return float(t)
    except ValueError:
        return None


def _excel_date(v) -> str | None:
    if isinstance(v, (dt.date, dt.datetime)):
        return (v.date() if isinstance(v, dt.datetime) else v).isoformat()
    n = _num(v)
    if n and 30000 < n < 80000:
        return (dt.date(1899, 12, 30) + dt.timedelta(days=int(n))).isoformat()
    return None


def _find(ws, text: str):
    for row in ws.iter_rows():
        for c in row:
            if _s(c.value).replace(" ", "") == text:
                return c
    return None


def parse_sheet(ws, source: str) -> dict | None:
    head = _find(ws, "견적품명")
    hdr = _find(ws, "품명")
    if not head or not hdr:
        return None
    # 사양 줄: 견적품명 오른쪽 값들
    vals = [c.value for c in ws[head.row] if c.column > head.column and _s(c.value)]
    title = _s(vals[0]) if vals else ""
    spec = {"제목": title, "쪽수": None, "판형": None, "도수": None, "부수": None}
    for v in vals[1:]:
        t = _s(v)
        if m := re.fullmatch(r"(\d+)\s*(page|p|쪽)", t, re.I):
            spec["쪽수"] = int(m.group(1))
        elif m := re.fullmatch(r"([\d,]+)\s*부", t):
            spec["부수"] = int(m.group(1).replace(",", ""))
        elif "도" in t and re.search(r"\d도", t):
            spec["도수"] = t
        elif "판" in t or re.search(r"A\d|B\d", t, re.I):
            spec["판형"] = t
    date_cell = _find(ws, "견적일")
    date = _excel_date(ws.cell(date_cell.row, date_cell.column + 1).value) if date_cell else None

    # 열 위치
    cols = {}
    for c in ws[hdr.row]:
        t = _s(c.value).replace(" ", "")
        if t == "수량":
            cols["qty"] = c.column
        elif t == "단가":
            cols["unit"] = c.column
        elif t.startswith("공급가액"):
            cols["amt"] = c.column
    sec_col, name_col, detail_col = hdr.column, hdr.column + 1, hdr.column + 2

    items, section, total = [], None, None
    for r in range(hdr.row + 1, ws.max_row + 1):
        label = _s(ws.cell(r, sec_col).value)
        if label.startswith("합계금액"):
            break
        if label == "총계":
            total = _num(ws.cell(r, cols["amt"]).value)
            continue
        if label == "소계":
            continue
        if label:
            section = SECTION_ALIASES.get(label, label)
        name = _s(ws.cell(r, name_col).value)
        detail = _s(ws.cell(r, detail_col).value)
        if not name and label in SECTION_ALIASES:  # '물류공과'처럼 구분 칸에 품명이 있는 줄
            name = label
        qty = _num(ws.cell(r, cols["qty"]).value)
        unit = _num(ws.cell(r, cols["unit"]).value)
        amt = _num(ws.cell(r, cols["amt"]).value)
        if not amt:
            continue  # 금액 0·빈 줄은 버린다
        items.append({"구분": section, "품명": name, "세부": detail, "수량": qty, "단가": unit, "금액": amt})
    if not items:
        return None
    return {"출처": source, "시트": ws.title, "견적일": date, **spec, "총계": total or sum(i["금액"] for i in items),
            "항목": items}


def parse_file(path: Path) -> list[dict]:
    wb = load_workbook(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        q = parse_sheet(ws, path.name)
        if q:
            out.append(q)
    return out


def parse_folder(folder: Path) -> tuple[list[dict], list[str]]:
    quotes, skipped = [], []
    for p in sorted(folder.glob("*.xls*")):
        if p.name.startswith("~$"):
            continue
        try:
            got = parse_file(p)
        except Exception as e:  # 깨진 파일
            skipped.append(f"{p.name}: {e}")
            continue
        if not got:
            skipped.append(f"{p.name}: 견적 양식을 찾지 못함")
        quotes.extend(got)
    return quotes, skipped
