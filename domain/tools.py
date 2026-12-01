"""출판 견적 — 업무 도구 (가정서 5절 계산 규칙의 코드).

금액은 전부 여기서 계산한다. AI 담당자는 이 결과를 정리해 견적표로 쓸 뿐이다.
단가는 엑셀 '단가표' 시트에서 읽는다 → 담당자가 엑셀만 고치면 계산이 바뀐다.
"""
from __future__ import annotations

import datetime as dt
import math
from pathlib import Path
from typing import Annotated, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pydantic import Field

from core import store
from core.config import DATA_DIR

# ---- 고정 규칙 (가정) ----
PAGES_PER_SIGNATURE = {"A4": 16, "46배판": 16, "B5": 16, "신국판": 16, "A5": 32}  # 판형별 한 대당 쪽수
REAM = 500          # 1연 = 500매
SPOILAGE = 0.05     # 용지 여분 5%
REQUIRED = {"format": "판형", "pages": "쪽수", "colors": "본문도수", "copies": "부수"}
DEFAULTS = {"paper": "백상 80g", "cover": "스노우 250g", "binding": "무선", "finish": "무광코팅"}
SADDLE_MAX_PAGES = 64     # 중철은 64쪽까지
DIGITAL_HINT_COPIES = 300

Format = Annotated[Optional[str], Field(description="판형: A4 / 46배판 / B5 / 신국판 / A5")]
Pages = Annotated[Optional[int], Field(description="본문 쪽수")]
Colors = Annotated[Optional[int], Field(description="본문 도수: 1, 2, 4")]
Copies = Annotated[Optional[int], Field(description="부수")]
Paper = Annotated[Optional[str], Field(description="본문 용지: 백상 80g / 모조 100g / 아트 120g (없으면 백상 80g)")]
Cover = Annotated[Optional[str], Field(description="표지 용지: 스노우 250g / 아르떼 230g (표지는 4도 기본)")]
Binding = Annotated[Optional[str], Field(description="제본: 무선 / 중철 / 양장 / 스프링 (없으면 무선)")]
Finish = Annotated[Optional[str], Field(description="표지 후가공: 무광코팅 / 유광코팅 / 박 / 없음 (없으면 무광코팅)")]
Printer = Annotated[Optional[str], Field(description="인쇄소 이름. 없으면 단가표의 첫 인쇄소")]


def _prices(printer: str | None) -> tuple[str, dict]:
    rows = store.read("단가표")
    printers = list(dict.fromkeys(r["인쇄소"] for r in rows))
    if not printers:
        raise ValueError("단가표가 비어 있습니다")
    p = printer or printers[0]
    if p not in printers:
        raise ValueError(f"단가표에 없는 인쇄소: {p} (있는 곳: {', '.join(printers)})")
    table = {}
    for r in rows:
        if r["인쇄소"] == p:
            table[(r["구분"], str(r["항목"]))] = r
    return p, table


def _price(table: dict, kind: str, item: str) -> dict:
    row = table.get((kind, item))
    if not row:
        raise LookupError(f"단가표에 없음: {kind} · {item}")
    return row


def _binding_item(binding: str, pages: int) -> str:
    if binding == "무선":
        return "무선 ~200쪽" if pages <= 200 else ("무선 ~400쪽" if pages <= 400 else "무선 401쪽~")
    return binding


def _round100(x: float) -> int:
    return int(round(x / 100.0)) * 100


def calc_quote(format: Format = None, pages: Pages = None, colors: Colors = None, copies: Copies = None,
               paper: Paper = None, cover: Cover = None, binding: Binding = None, finish: Finish = None,
               printer: Printer = None) -> dict:
    """책 한 종의 제작 견적을 단가표로 계산한다. 항목별 금액·합계(공급가)·부당단가·적용한 기본값·주의사항을 돌려준다.
    필수(판형·쪽수·본문도수·부수)가 빠지면 계산하지 않고 missing 목록과 되물을 질문을 돌려준다."""
    given = {"format": format, "pages": pages, "colors": colors, "copies": copies}
    missing = [REQUIRED[k] for k, v in given.items() if v in (None, "", 0)]
    if missing:
        return {"ok": False, "missing": missing,
                "ask": f"{', '.join(missing)}을(를) 알려 주세요. 예: A4 · 200쪽 · 1도 · 500부"}

    applied = []
    if not paper:
        paper = DEFAULTS["paper"]
        applied.append(f"본문용지 {paper}")
    if not cover:
        cover = DEFAULTS["cover"]
        applied.append(f"표지 4도 · {cover}")
    if not binding:
        binding = DEFAULTS["binding"]
        applied.append(f"제본 {binding}")
    if not finish:
        finish = DEFAULTS["finish"]
        applied.append(f"후가공 {finish}")

    notes = []
    if format not in PAGES_PER_SIGNATURE:
        return {"ok": False, "error": f"모르는 판형: {format}", "ask": "판형을 A4 / 46배판 / B5 / 신국판 / A5 중에서 골라 주세요."}
    if colors not in (1, 2, 4):
        return {"ok": False, "error": f"본문도수는 1, 2, 4 중 하나여야 합니다 (받은 값 {colors})"}
    if pages % 4:
        new = math.ceil(pages / 4) * 4
        notes.append(f"쪽수는 4의 배수여야 해서 {pages}쪽 → {new}쪽으로 계산했습니다")
        pages = new
    if binding == "중철" and pages > SADDLE_MAX_PAGES:
        return {"ok": False, "error": f"중철은 {SADDLE_MAX_PAGES}쪽까지만 됩니다 ({pages}쪽). 무선 제본을 권합니다.",
                "ask": "무선 제본으로 계산할까요?"}
    if copies < DIGITAL_HINT_COPIES:
        notes.append(f"{copies}부는 소량이라 디지털 인쇄가 더 쌀 수 있습니다 (인쇄소 확인)")

    try:
        pr, t = _prices(printer)
        sig = math.ceil(pages / PAGES_PER_SIGNATURE[format])
        runs = max(1, math.ceil(copies / 1000))
        reams = sig * copies * (1 + SPOILAGE) / REAM

        plate = _price(t, "판비", "대·도당")["단가"]
        press = _price(t, "본문인쇄", "대·도·천부당")["단가"]
        paper_unit = _price(t, "본문용지", paper)["단가"]
        cover_print = _price(t, "표지인쇄", "4도 1천부까지")["단가"]
        cover_extra = _price(t, "표지인쇄", "1천부 초과 부당")["단가"]
        cover_paper = _price(t, "표지용지", cover)["단가"]
        bind_row = _price(t, "제본", _binding_item(binding, pages))
        base = _price(t, "기본료", "건당")["단가"]

        items = [
            {"항목": "판비", "계산": f"{sig}대 × {colors}도 × {plate:,}", "금액": sig * colors * plate},
            {"항목": "본문인쇄", "계산": f"{sig}대 × {colors}도 × {runs}천 × {press:,}", "금액": sig * colors * runs * press},
            {"항목": f"본문용지({paper})", "계산": f"{reams:.2f}연 × {paper_unit:,}", "금액": round(reams * paper_unit)},
            {"항목": "표지인쇄(4도)", "계산": f"{cover_print:,}" + (f" + {copies - 1000}부 × {cover_extra}" if copies > 1000 else ""),
             "금액": cover_print + max(0, copies - 1000) * cover_extra},
            {"항목": f"표지용지({cover})", "계산": f"{copies}부 × {cover_paper}", "금액": copies * cover_paper},
            {"항목": f"제본({bind_row['항목']})", "계산": f"{copies}부 × {bind_row['단가']:,}", "금액": copies * bind_row["단가"]},
        ]
        if finish != "없음":
            fr = _price(t, "후가공", finish)
            amt = max(fr.get("최소금액") or 0, copies * fr["단가"] + (fr.get("건당") or 0))
            items.append({"항목": f"후가공({finish})", "계산": f"{copies}부 × {fr['단가']}" + (f" + {fr['건당']:,}" if fr.get("건당") else "")
                          + (f" (최소 {fr['최소금액']:,})" if fr.get("최소금액") else ""), "금액": amt})
        items.append({"항목": "기본료", "계산": "건당", "금액": base})
    except (LookupError, ValueError) as e:
        return {"ok": False, "error": str(e), "ask": "단가표에 없는 조합입니다. 인쇄소에 확인이 필요합니다."}

    total = _round100(sum(i["금액"] for i in items))
    return {
        "ok": True,
        "인쇄소": pr,
        "사양": {"판형": format, "쪽수": pages, "본문도수": colors, "부수": copies, "본문용지": paper,
               "표지": f"4도 · {cover}", "제본": binding, "후가공": finish, "대수": sig},
        "항목": items,
        "합계(공급가)": total,
        "부가세": round(total * 0.1),
        "부당단가": round(total / copies),
        "적용한 기본값": applied,
        "주의": notes,
    }


def compare_printers(format: Format = None, pages: Pages = None, colors: Colors = None, copies: Copies = None,
                     paper: Paper = None, cover: Cover = None, binding: Binding = None, finish: Finish = None) -> dict:
    """같은 사양을 단가표의 모든 인쇄소로 계산해 싼 순서로 비교한다."""
    printers = list(dict.fromkeys(r["인쇄소"] for r in store.read("단가표")))
    out = []
    for p in printers:
        q = calc_quote(format, pages, colors, copies, paper, cover, binding, finish, p)
        if not q.get("ok"):
            if "missing" in q:
                return q
            out.append({"인쇄소": p, "합계(공급가)": None, "부당단가": None, "비고": q.get("error")})
        else:
            out.append({"인쇄소": p, "합계(공급가)": q["합계(공급가)"], "부당단가": q["부당단가"], "비고": ""})
    out.sort(key=lambda x: (x["합계(공급가)"] is None, x["합계(공급가)"] or 0))
    if out and out[0]["합계(공급가)"]:
        lo = out[0]["합계(공급가)"]
        for o in out:
            if o["합계(공급가)"]:
                o["최저가 대비"] = f"+{(o['합계(공급가)'] - lo) / lo:.1%}" if o["합계(공급가)"] != lo else "최저"
    return {"비교": out}


def find_cases(format: Format = None, pages: Pages = None, copies: Copies = None,
               binding: Binding = None, n: Annotated[int, Field(description="돌려줄 건수")] = 3) -> list[dict]:
    """과거견적에서 판형·쪽수·부수·제본이 가까운 건을 찾는다 (실제 청구 금액과 비교용)."""
    rows = store.read("과거견적")
    def dist(r):
        d = 0.0
        if format and r.get("판형") != format:
            d += 1.0
        if pages:
            d += abs((r.get("쪽수") or 0) - pages) / max(pages, 1)
        if copies:
            d += abs((r.get("부수") or 0) - copies) / max(copies, 1)
        if binding and r.get("제본") != binding:
            d += 0.5
        return d
    keep = ["견적번호", "접수일", "제목", "판형", "쪽수", "본문도수", "부수", "제본", "인쇄소", "견적금액", "실제금액", "부당단가", "상태"]
    best = sorted(rows, key=dist)[:n]
    return [{k: r.get(k) for k in keep} | {"거리": round(dist(r), 2)} for r in best]


def check_against_cases(total: Annotated[int, Field(description="이번 견적 합계(공급가)")],
                        format: Format = None, pages: Pages = None, copies: Copies = None,
                        binding: Binding = None) -> dict:
    """비슷한 과거 건에서 '실제 청구 ÷ 당시 견적' 비율을 보고, 이번 견적이 실제로는 얼마쯤 청구될지 범위를 낸다.
    비율 평균이 ±10%를 넘으면 단가표가 현실과 어긋난 것이니 갱신을 권한다."""
    cases = [c for c in find_cases(format, pages, copies, binding, n=5) if c.get("실제금액") and c.get("견적금액")]
    if not cases:
        return {"판정": "비교할 과거 견적 없음"}
    ratios = [c["실제금액"] / c["견적금액"] for c in cases]
    avg = sum(ratios) / len(ratios)
    lo, hi = min(ratios), max(ratios)
    return {
        "비교한 건": [f"{c['견적번호']} ({c['판형']}·{c['쪽수']}쪽·{c['부수']}부) 실제/견적 {r:.0%}" for c, r in zip(cases, ratios)],
        "실제/견적 평균": f"{avg:.1%}",
        "예상 실제 청구 범위": f"{_round100(total * lo):,}원 ~ {_round100(total * hi):,}원",
        "판정": "단가표 갱신 권장: 과거 실제 청구가 견적과 10% 넘게 어긋남" if abs(avg - 1) > 0.10 else "정상 범위: 단가표가 실제 청구와 잘 맞음",
    }


def save_quote(customer: Annotated[str, Field(description="고객 이름")],
               title: Annotated[str, Field(description="책 제목")],
               format: Format = None, pages: Pages = None, colors: Colors = None, copies: Copies = None,
               paper: Paper = None, cover: Cover = None, binding: Binding = None, finish: Finish = None,
               printer: Printer = None,
               due: Annotated[Optional[str], Field(description="납기 YYYY-MM-DD")] = None,
               memo: Annotated[str, Field(description="비고")] = "") -> dict:
    """견적을 다시 계산해 견적대장에 새 줄로 넣는다 (상태 '견적발송', 번호 자동 Q-YYMM-001). 금액은 이 도구가 계산한 값만 들어간다."""
    q = calc_quote(format, pages, colors, copies, paper, cover, binding, finish, printer)
    if not q.get("ok"):
        return q
    store.backup("save_quote")
    qid = store.next_id("견적대장", f"Q-{dt.date.today():%y%m}-")
    s = q["사양"]
    row = {"견적번호": qid, "접수일": dt.date.today().isoformat(), "고객": customer, "제목": title,
           "판형": s["판형"], "쪽수": s["쪽수"], "본문도수": s["본문도수"], "본문용지": s["본문용지"],
           "표지": s["표지"], "제본": s["제본"], "후가공": s["후가공"], "부수": s["부수"], "인쇄소": q["인쇄소"],
           "견적금액": q["합계(공급가)"], "부당단가": q["부당단가"], "상태": "견적발송", "납기": due, "비고": memo}
    store.append_row("견적대장", row)
    return {"저장": qid, "견적금액": q["합계(공급가)"], "부당단가": q["부당단가"]}


def export_quote(quote_id: Annotated[str, Field(description="견적번호 (예: Q-2612-001)")]) -> dict:
    """견적대장의 한 건을 견적서 엑셀 파일로 만든다 (data/견적서/). 항목별 금액은 다시 계산한다."""
    rows = [r for r in store.read("견적대장") if r.get("견적번호") == quote_id]
    if not rows:
        return {"ok": False, "error": f"견적대장에 없음: {quote_id}"}
    r = rows[0]
    cover = str(r.get("표지") or "").replace("4도 · ", "") or None
    q = calc_quote(r.get("판형"), r.get("쪽수"), r.get("본문도수"), r.get("부수"), r.get("본문용지"),
                   cover, r.get("제본"), r.get("후가공"), r.get("인쇄소"))
    if not q.get("ok"):
        return q
    out_dir = DATA_DIR / "견적서"
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"견적서_{quote_id}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "견적서"
    bold, thin = Font(bold=True), Side(style="thin", color="999999")
    ws["A1"], ws["A1"].font = "견 적 서", Font(bold=True, size=18)
    ws.merge_cells("A1:D1")
    ws["A1"].alignment = Alignment(horizontal="center")
    meta = [("견적번호", quote_id), ("일자", dt.date.today().isoformat()), ("고객", r.get("고객")),
            ("제목", r.get("제목")), ("인쇄소", q["인쇄소"])]
    for i, (k, v) in enumerate(meta, start=3):
        ws.cell(i, 1, k).font = bold
        ws.cell(i, 2, v)
    s = q["사양"]
    ws.cell(9, 1, "사양").font = bold
    ws.cell(9, 2, f"{s['판형']} · {s['쪽수']}쪽 · 본문 {s['본문도수']}도 {s['본문용지']} · 표지 {s['표지']} · {s['제본']} · {s['후가공']} · {s['부수']:,}부")
    head = ["항목", "계산", "금액"]
    for j, h in enumerate(head, start=1):
        c = ws.cell(11, j, h)
        c.font, c.fill = bold, PatternFill("solid", fgColor="EEF1EA")
    row = 12
    for it in q["항목"]:
        ws.cell(row, 1, it["항목"])
        ws.cell(row, 2, it["계산"])
        ws.cell(row, 3, it["금액"]).number_format = "#,##0"
        row += 1
    for label, val in [("합계(공급가)", q["합계(공급가)"]), ("부가세", q["부가세"]), ("총액", q["합계(공급가)"] + q["부가세"]),
                       ("부당단가", q["부당단가"])]:
        ws.cell(row, 2, label).font = bold
        c = ws.cell(row, 3, val)
        c.number_format, c.font = "#,##0", bold
        row += 1
    ws.cell(row + 1, 1, "※ 참고 금액입니다. 최종 금액은 인쇄소 확인 후 확정됩니다.")
    for rr in ws.iter_rows(min_row=11, max_row=row - 1, max_col=3):
        for c in rr:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 22, 44, 16
    wb.save(path)
    return {"ok": True, "파일": str(Path("data") / "견적서" / path.name), "총액": q["합계(공급가)"] + q["부가세"]}


TOOLS = [calc_quote, compare_printers, find_cases, check_against_cases, save_quote, export_quote]
