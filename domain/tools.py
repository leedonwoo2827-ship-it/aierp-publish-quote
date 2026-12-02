"""출판 제작 견적 — 업무 도구 (MCP 도구 = 화면 폼 = 같은 함수).

금액은 전부 domain/model.py 계산식 + '단가표' 시트로 계산한다. AI는 결과를 정리할 뿐이다.
단가표는 견적서를 가져와 learn_prices 로 학습한다 (실제 단가는 이 PC의 data/ 에만 남는다).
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
from core.config import DATA_DIR, ROOT, load_config

from . import importer, learn
from .model import FORMATS, QuoteError, calc_lines, summarize

# ---------- 인자 설명 ----------
Pages = Annotated[Optional[int], Field(description="본문 쪽수")]
Copies = Annotated[Optional[int], Field(description="부수")]
Fmt = Annotated[Optional[str], Field(description="판형: 46배판 (문제집·교재·수험서) / 단행본. 사용자가 말하지 않았으면 비워 둔다 (도구가 46배판 문제집 기준으로 계산하고 그렇게 밝힌다)")]
Colors = Annotated[Optional[int], Field(description="본문 도수: 1 (1도 양면, 흑백) / 2 (2도 양면 = 견적서의 '내지 4도') / 4 (컬러, 올컬러). 사용자가 말하지 않았으면 비워 둔다 (도구가 1도 기준으로 계산하고 그렇게 밝힌다)")]
Paper = Annotated[Optional[str], Field(description="본문 지류 이름 (단가표의 '본문지류.' 뒤 이름). 없으면 가장 많이 쓴 지류")]
Binding = Annotated[str, Field(description="제본: 무선 / 무선날개")]
CoverSides = Annotated[str, Field(description="표지 인쇄: 단면 (표1·4) / 양면 (표2·3 인쇄 포함)")]
Coating = Annotated[Optional[str], Field(description="표지 코팅 이름 (단가표의 '코팅.' 뒤 이름). 없으면 단가표 첫 코팅")]
Epoxy = Annotated[bool, Field(description="표지 에폭시 후가공 여부")]
Edition = Annotated[Optional[str], Field(description="신간 (편집비 포함) / 재쇄 (편집비 없음). 사용자가 말하지 않았으면 비워 둔다 (도구가 신간 기준으로 계산하고 그렇게 밝힌다)")]
Package = Annotated[str, Field(description="표지 패키지: 전체 (표1~4 + 상세이미지, 45만 원대 — 실제 신간 견적에서 가장 많음) / 기본 (표2·3 없음) / 없음")]

Price = Annotated[Optional[int], Field(description="희망 정가 또는 직전판 정가 (원). 주면 원가율을 계산")]
TargetRate = Annotated[Optional[float], Field(description="목표 원가율 (예: 0.25 = 25%). 주면 권장 정가를 계산")]

DEFAULT_FOLDER = "_context/실자료/견적서"


def _price_info(total_vat: int, copies: int, price: Optional[int], target_rate: Optional[float]) -> dict:
    """원가율표와 같은 기준: 권당 원가 = 부가세 포함 총제작비 ÷ 부수."""
    unit = round(total_vat / copies)
    out = {"권당 원가(VAT 포함)": unit}
    if price:
        out["정가"] = price
        out["원가율"] = f"{unit / price:.1%}"
    if target_rate:
        rate = target_rate / 100 if target_rate > 1 else target_rate
        out[f"권장 정가(원가율 {rate:.0%})"] = int(math.ceil(unit / rate / 1000) * 1000)
    return out


# ---------- 단가표 ----------

def _params() -> dict:
    out = {}
    for r in store.read("단가표"):
        if r.get("코드") and r.get("값") not in (None, ""):
            out[str(r["코드"])] = float(r["값"])
    if not out:
        raise QuoteError("단가표가 비어 있습니다. 견적서를 가져와 learn_prices 를 먼저 하세요.")
    return out


def _names(params: dict, prefix: str) -> list[str]:
    skip = ("천부당연", "대당여분")
    return [k[len(prefix):] for k in params if k.startswith(prefix) and not any(s in k for s in skip)]


def _most_used(col: str, fallback: list[str]) -> Optional[str]:
    counts: dict[str, int] = {}
    for r in store.read("과거견적"):
        if r.get(col):
            counts[r[col]] = counts.get(r[col], 0) + 1
    for name, _ in sorted(counts.items(), key=lambda x: -x[1]):
        if name in fallback:
            return name
    return fallback[0] if fallback else None


MIN_CASES = 5  # 같은 판형 견적이 이보다 적으면 '자료 적음'


def _out_of_range(fmt, pages, colors, copies, paper, binding, cover_sides, coating, epoxy, edition) -> list[str]:
    """요청 사양이 과거견적(학습 데이터) 범위를 벗어나는 점을 모은다. 과거견적이 비어 있으면 검사하지 않는다."""
    rows = store.read("과거견적")
    if not rows:
        return []
    out = []
    same = [r for r in rows if r.get("판형") == fmt]
    if not same:
        out.append(f"{fmt} 견적이 없습니다")
    elif len(same) < MIN_CASES:
        out.append(f"{fmt} 견적이 {len(same)}건뿐입니다")
    base = same or rows

    def rng(col, val, unit):
        vals = [r[col] for r in base if isinstance(r.get(col), (int, float))]
        if vals and not (min(vals) <= val <= max(vals)):
            out.append(f"{col} {val:,}{unit} (학습 범위 {min(vals):,}~{max(vals):,}{unit})")

    dates = sorted(str(r["견적일"])[:10] for r in rows if r.get("견적일"))
    stale = int(load_config().get("stale_days", 180))
    if dates:
        age = (dt.date.today() - dt.date.fromisoformat(dates[-1])).days
        if age > stale:
            out.append(f"학습한 견적이 가장 최근 {dates[-1]}로 {age // 30}개월 전입니다")
    rng("부수", copies, "부")
    rng("쪽수", pages, "쪽")

    def seen(col, val, label=None):
        vals = {str(r.get(col)) for r in rows if r.get(col) not in (None, "")}
        if vals and str(val) not in vals:
            out.append(f"{label or col} '{val}' (학습한 값: {', '.join(sorted(vals))})")

    learned = sorted({int(r["도수"]) for r in rows if isinstance(r.get("도수"), (int, float))})
    if learned and colors not in learned:
        out.append(f"도수 {colors}도 (학습한 값: {', '.join(f'{c}도' for c in learned)})")
    seen("지류", paper)
    seen("제본", binding)
    seen("표지", cover_sides, "표지 인쇄")
    seen("코팅", coating)
    seen("편집", edition, "신간/재쇄")
    if epoxy and not any(r.get("에폭시") == "예" for r in rows):
        out.append("에폭시 (학습 자료에 없음)")
    return out


def _quote(pages, copies, fmt, colors, paper, binding, cover_sides, coating, epoxy, edition, package) -> dict:
    if not pages or not copies:
        missing = [n for n, v in (("쪽수", pages), ("부수", copies)) if not v]
        return {"ok": False, "missing": missing, "ask": f"{', '.join(missing)}을(를) 알려 주세요. 예: 312쪽 · 900부"}
    prm = _params()
    applied, notes = [], []
    papers = _names(prm, "본문지류.")
    if not paper:
        paper = _most_used("지류", papers)
        applied.append(f"본문 지류 {paper} (가장 많이 쓴 지류)")
    elif paper not in papers:
        return {"ok": False, "error": f"단가표에 없는 지류: {paper}", "ask": f"지류를 골라 주세요: {', '.join(papers)}"}
    coatings = _names(prm, "코팅.")
    if not coating:
        coating = _most_used("코팅", coatings)
        applied.append(f"표지 코팅 {coating}")
    elif coating not in coatings:
        return {"ok": False, "error": f"단가표에 없는 코팅: {coating}", "ask": f"코팅을 골라 주세요: {', '.join(coatings)}"}
    if not edition:
        edition = "신간"
        applied.insert(0, "신간/재쇄 표기가 없어 신간(편집비 포함) 기준으로 계산했습니다 (재쇄면 편집비가 빠집니다)")
    if not colors:
        colors = 1
        applied.insert(0, "도수 표기가 없어 1도(흑백) 기준으로 계산했습니다 (2도면 알려 주세요)")
    if not fmt:
        fmt = "46배판"
        applied.insert(0, "판형 표기가 없어 46배판 문제집 기준으로 계산했습니다 (단행본이면 알려 주세요)")
    if fmt not in FORMATS:
        return {"ok": False, "error": f"판형은 {' / '.join(FORMATS)}"}
    if pages % 8:
        notes.append(f"{pages}쪽은 8의 배수가 아니라 마지막 대가 반대로 잡힐 수 있습니다")
    if copies <= prm.get("소량.기준부수", 300):
        notes.append("소량(경인쇄) 방식으로 계산했습니다")
    reasons = _out_of_range(fmt, pages, colors, copies, paper, binding, cover_sides, coating, epoxy, edition)
    if colors == 4 and not any(k.endswith(".4도") and k.startswith("인쇄.") for k in prm):
        reasons.append("컬러 4도 인쇄 단가가 없어 2도 양면 판당 단가를 썼습니다 (판 수는 4도 기준 대당 8장)")
    if reasons:
        notes.append("⚠ **주의: 학습 데이터 밖의 계산입니다** — " + "; ".join(reasons)
                     + ". 추정치이니 업체 견적서를 받아 넣으면 정확해집니다.")
    try:
        lines = calc_lines(prm, fmt=fmt, pages=pages, colors=colors, copies=copies, paper=paper, binding=binding,
                           cover_sides=cover_sides, coating=coating, epoxy=epoxy, edition=edition, package=package)
    except QuoteError as e:
        return {"ok": False, "error": str(e), "ask": "단가표에 없는 조합입니다. 업체 확인이 필요합니다."}
    s = summarize(lines)
    total = s["총계"]
    return {
        "ok": True,
        "사양": {"판형": fmt, "쪽수": pages, "도수": f"{colors}도 양면", "부수": copies, "본문지류": paper,
               "제본": binding, "표지": f"{cover_sides} · {coating}" + (" · 에폭시" if epoxy else ""),
               "편집": edition + (f" · 패키지 {package}" if edition == "신간" else "")},
        "구간별 소계": s["구간별"],
        "총계(공급가)": total, "부가세": round(total * 0.1), "합계": total + round(total * 0.1),
        "부당단가": round(total / copies),
        "항목": lines,
        "적용한 기본값": applied, "주의": notes,
    }


# ---------- 견적 ----------

def calc_quote(pages: Pages = None, copies: Copies = None, fmt: Fmt = None, colors: Colors = None,
               paper: Paper = None, binding: Binding = "무선", cover_sides: CoverSides = "단면",
               coating: Coating = None, epoxy: Epoxy = False, edition: Edition = None,
               package: Package = "전체", price: Price = None, target_rate: TargetRate = None) -> dict:
    """책 한 종의 제작 견적(표지·본문·편집·기타 구간별 줄 단위)을 단가표로 계산한다.
    쪽수·부수가 빠지면 계산하지 않고 되물을 질문(ask)을 돌려준다. 숫자는 이 결과만 쓴다.
    price(희망·직전판 정가)를 주면 원가율, target_rate(목표 원가율)를 주면 권장 정가를 더한다 (부가세 포함 기준)."""
    q = _quote(pages, copies, fmt, colors, paper, binding, cover_sides, coating, epoxy, edition, package)
    if q.get("ok"):
        q["정가·원가율"] = _price_info(q["합계"], copies, price, target_rate)
        if not price and not target_rate:
            q["주의"].append("정가가 없어 원가율은 계산하지 않았습니다 (희망 정가나 목표 원가율을 주면 계산)")
    return q


def compare_copies(pages: Pages = None,
                   copies_list: Annotated[str, Field(description="비교할 부수들, 쉼표로 (예: 400,800,900)")] = "",
                   fmt: Fmt = None, colors: Colors = None, paper: Paper = None, binding: Binding = "무선",
                   cover_sides: CoverSides = "단면", coating: Coating = None, epoxy: Epoxy = False,
                   edition: Edition = None, package: Package = "전체",
                   price: Price = None, target_rate: TargetRate = None) -> dict:
    """같은 책을 부수만 바꿔 여러 견적을 한 표로 비교한다 (업체에 부수 3안을 받는 것과 같은 표).
    price(희망·직전판 정가)를 주면 부수별 원가율, target_rate(목표 원가율)를 주면 부수별 권장 정가를 더한다."""
    nums = [int(x) for x in str(copies_list).replace(" ", "").split(",") if x.isdigit()]
    if not pages or not nums:
        return {"ok": False, "ask": "쪽수와 비교할 부수들을 알려 주세요. 예: 312쪽, 400·800·900부"}
    rows, all_notes = [], []
    for c in nums:
        q = _quote(pages, c, fmt, colors, paper, binding, cover_sides, coating, epoxy, edition, package)
        if not q.get("ok"):
            return q
        all_notes += [n for n in q["주의"] if n not in all_notes]
        rows.append({"부수": c, **{f"{k}": v for k, v in q["구간별 소계"].items()},
                     "총계(공급가)": q["총계(공급가)"], "총제작비(VAT 포함)": q["합계"],
                     **_price_info(q["합계"], c, price, target_rate)})
    spec = {k: v for k, v in q["사양"].items() if k != "부수"}
    out = {"ok": True, "비교": rows, "사양": spec, "적용한 기본값": q["적용한 기본값"],
           "주의": [n for n in all_notes if "원가율" not in n and "소량" not in n]}
    if not price and not target_rate:
        out["주의"].append("정가가 없어 원가율은 계산하지 않았습니다 (희망 정가나 목표 원가율을 주면 계산)")
    return out


def _parse_books(text: str, copies: Optional[int]) -> list[dict]:
    """'경영학:384, 회계학개론:272:900' → [{권, 쪽수, 부수}]. 제목 없이 쪽수만 써도 된다."""
    out = []
    items = [x.strip() for x in str(text).replace("\n", ",").replace(";", ",").split(",") if x.strip()]
    for i, item in enumerate(items, start=1):
        parts = [p.strip() for p in item.split(":")]
        nums = [p.replace("쪽", "").replace("p", "").replace("부", "").replace(" ", "") for p in parts]
        if len(parts) == 1 and nums[0].isdigit():
            title, pages, c = f"{i}권", int(nums[0]), copies
        elif len(parts) >= 2 and nums[1].isdigit():
            title, pages = parts[0] or f"{i}권", int(nums[1])
            c = int(nums[2]) if len(parts) >= 3 and nums[2].isdigit() else copies
        else:
            raise ValueError(item)
        out.append({"권": title, "쪽수": pages, "부수": c})
    return out


def calc_books(books: Annotated[str, Field(description="권 목록, 쉼표로. '제목:쪽수' (예: 중소기업관계법령:576, 경영학:384). 제목 없이 쪽수만 써도 된다 (576,384). 권마다 부수가 다르면 '제목:쪽수:부수'")] = "",
               copies: Annotated[Optional[int], Field(description="부수 (모든 권 공통. 권마다 다르면 books 에 적는다)")] = None,
               fmt: Fmt = None, colors: Colors = None, paper: Paper = None, binding: Binding = "무선",
               cover_sides: CoverSides = "단면", coating: Coating = None, epoxy: Epoxy = False,
               edition: Edition = None, package: Package = "전체") -> dict:
    """여러 권(분권·세트)을 한 번에 견적하고 권별 표와 합계(공급가·VAT 포함)를 낸다.
    분권은 표지·편집 패키지·물류가 권마다 붙으므로, 전체 쪽수를 한 권으로 계산한 값과 다르다. 숫자는 이 결과만 쓴다."""
    try:
        items = _parse_books(books, copies)
    except ValueError as e:
        return {"ok": False, "ask": f"'{e}'를 읽지 못했습니다. 권마다 '제목:쪽수'로 적어 주세요. 예: 경영학:384, 회계학개론:272"}
    if not items:
        return {"ok": False, "ask": "권별 쪽수를 알려 주세요. 예: 경영학 384쪽, 회계학개론 272쪽 · 900부"}
    if any(not b["부수"] for b in items):
        return {"ok": False, "missing": ["부수"], "ask": "부수를 알려 주세요. 예: 권마다 900부"}
    rows, notes, applied, sections = [], [], [], []
    total = {"공급가": 0, "VAT": 0, "합계": 0, "권당": 0}
    sec_sum: dict[str, int] = {}
    for b in items:
        q = _quote(b["쪽수"], b["부수"], fmt, colors, paper, binding, cover_sides, coating, epoxy, edition, package)
        if not q.get("ok"):
            return {"ok": False, "권": b["권"], **q}
        applied = applied or q["적용한 기본값"]
        notes += [n for n in q["주의"] if n not in notes]
        for k, v in q["구간별 소계"].items():
            if k not in sections:
                sections.append(k)
            sec_sum[k] = sec_sum.get(k, 0) + v
        unit = round(q["합계"] / b["부수"])
        rows.append({"권": b["권"], "쪽수": b["쪽수"], "부수": b["부수"], **q["구간별 소계"],
                     "총계(공급가)": q["총계(공급가)"], "VAT 포함": q["합계"], "권당 원가(VAT 포함)": unit})
        total["공급가"] += q["총계(공급가)"]
        total["VAT"] += q["부가세"]
        total["합계"] += q["합계"]
        total["권당"] += unit
    same_copies = len({b["부수"] for b in items}) == 1
    sum_row = {"권": f"{len(items)}권 합계", "쪽수": sum(b["쪽수"] for b in items),
               "부수": items[0]["부수"] if same_copies else "권별 상이",
               **{k: sec_sum[k] for k in sections},
               "총계(공급가)": total["공급가"], "VAT 포함": total["합계"],
               "권당 원가(VAT 포함)": total["권당"] if same_copies else "-"}
    spec = {k: v for k, v in q["사양"].items() if k not in ("쪽수", "부수")}
    out = {"ok": True, "표": rows + [sum_row], "사양": spec,
           "합계": {"총계(공급가)": total["공급가"], "부가세": total["VAT"], "총제작비(VAT 포함)": total["합계"]},
           "적용한 기본값": applied, "주의": [n for n in notes if "원가율" not in n]}
    if same_copies:
        out["합계"]["1세트 원가(VAT 포함, 권당 원가 합)"] = total["권당"]
    return out


def find_cases(pages: Pages = None, copies: Copies = None,
               title: Annotated[Optional[str], Field(description="제목 일부 (같은 책의 지난 견적 찾기)")] = None,
               n: Annotated[int, Field(description="돌려줄 건수")] = 5) -> list[dict]:
    """과거견적에서 쪽수·부수가 가깝거나 제목이 같은 건을 찾는다."""
    rows = store.read("과거견적")
    if title:
        hit = [r for r in rows if title.replace(" ", "") in str(r.get("제목", "")).replace(" ", "")]
        if hit:
            return hit[:n]

    def dist(r):
        d = 0.0
        if pages:
            d += abs((r.get("쪽수") or 0) - pages) / max(pages, 1)
        if copies:
            d += abs((r.get("부수") or 0) - copies) / max(copies, 1)
        return d
    return sorted(rows, key=dist)[:n]


def check_against_cases(pages: Pages = None, copies: Copies = None, fmt: Fmt = None, colors: Colors = None) -> dict:
    """비슷한 과거 견적들을 지금 단가표로 다시 계산해 '실제 ÷ 계산' 비율을 본다.
    비율이 1에 가까우면 단가표가 최근 견적과 잘 맞는 것, 어긋나면 단가가 바뀐 것이다."""
    cases = find_cases(pages, copies, n=5)
    quotes = _quotes_from_sheets({c["견적번호"] for c in cases})
    if not quotes:
        return {"판정": "비교할 과거 견적 없음"}
    bt = learn.backtest(quotes, _params())
    ok = [r for r in bt["전체"] if r["계산"]]
    if not ok:
        return {"판정": "비교 실패", "상세": bt["계산 못 한 건"]}
    ratios = [r["실제"] / r["계산"] for r in ok]
    avg = sum(ratios) / len(ratios)
    return {"비교한 건": [f"{r['견적일']} {r['제목']} {r['부수']}부: 실제 {r['실제']:,} / 계산 {r['계산']:,} ({r['실제'] / r['계산']:.0%})" for r in ok],
            "실제/계산 평균": f"{avg:.1%}",
            "판정": "정상: 단가표가 최근 견적과 잘 맞음" if abs(avg - 1) <= 0.05 else "주의: 5% 넘게 어긋남 — 단가가 바뀌었는지 확인"}


def save_quote(title: Annotated[str, Field(description="책 제목")],
               pages: Pages = None, copies: Copies = None, fmt: Fmt = None, colors: Colors = None,
               paper: Paper = None, binding: Binding = "무선", cover_sides: CoverSides = "단면",
               coating: Coating = None, epoxy: Epoxy = False, edition: Edition = None, package: Package = "전체",
               requester: Annotated[str, Field(description="요청 부서·담당")] = "",
               memo: Annotated[str, Field(description="비고")] = "") -> dict:
    """견적을 다시 계산해 견적대장에 새 줄로 넣는다 (상태 '가견적', 번호 자동 Q-YYMM-001)."""
    q = _quote(pages, copies, fmt, colors, paper, binding, cover_sides, coating, epoxy, edition, package)
    if not q.get("ok"):
        return q
    store.backup("save_quote")
    qid = store.next_id("견적대장", f"Q-{dt.date.today():%y%m}-")
    s = q["사양"]
    store.append_row("견적대장", {
        "견적번호": qid, "접수일": dt.date.today().isoformat(), "요청": requester, "제목": title,
        "판형": fmt, "쪽수": pages, "도수": colors, "부수": copies, "지류": s["본문지류"], "제본": binding,
        "표지": cover_sides, "코팅": s["표지"].split(" · ")[1], "에폭시": "예" if epoxy else "",
        "편집": edition, "표지패키지": package if edition == "신간" else "",
        "총계": q["총계(공급가)"], "부가세": q["부가세"], "부당단가": q["부당단가"], "상태": "가견적", "비고": memo})
    return {"저장": qid, "총계(공급가)": q["총계(공급가)"], "합계": q["합계"], "부당단가": q["부당단가"]}


def _row_quote(r: dict) -> dict:
    return _quote(r.get("쪽수"), r.get("부수"), r.get("판형") or "46배판", int(r.get("도수") or 1), r.get("지류"),
                  r.get("제본") or "무선", r.get("표지") or "단면", r.get("코팅"), r.get("에폭시") == "예",
                  r.get("편집") or "신간", r.get("표지패키지") or "전체")


def export_quote(quote_id: Annotated[str, Field(description="견적번호 (예: Q-2612-001)")]) -> dict:
    """견적대장 한 건을 견적내역서 엑셀(표지·본문·편집·기타 구간, 소계·총계)로 만든다. 기안 첨부용."""
    rows = [r for r in store.read("견적대장") if r.get("견적번호") == quote_id]
    if not rows:
        return {"ok": False, "error": f"견적대장에 없음: {quote_id}"}
    r = rows[0]
    q = _row_quote(r)
    if not q.get("ok"):
        return q
    out = DATA_DIR / "견적서"
    out.mkdir(parents=True, exist_ok=True)
    path = out / f"견적내역서_{quote_id}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "견적내역서"
    bold, thin = Font(bold=True), Side(style="thin", color="999999")
    head_fill = PatternFill("solid", fgColor="EEF1EA")
    ws["A1"] = "견적내역서 (가견적)"
    ws["A1"].font = Font(bold=True, size=16)
    s = q["사양"]
    meta = [("견적번호", quote_id), ("작성일", dt.date.today().isoformat()), ("제목", r.get("제목")),
            ("사양", f"{s['쪽수']}page · {s['판형']} · {s['도수']} · {s['부수']:,}부 · {s['본문지류']} · {s['제본']}"),
            ("표지·편집", f"{s['표지']} · {s['편집']}")]
    for i, (k, v) in enumerate(meta, start=3):
        ws.cell(i, 1, k).font = bold
        ws.cell(i, 2, v)
    row = 9
    for j, h in enumerate(["구분", "품명", "세부", "수량", "단가", "공급가액", "부가세(10%)"], start=1):
        c = ws.cell(row, j, h)
        c.font, c.fill = bold, head_fill
    row += 1
    for sec in ("표지", "본문", "편집", "기타"):
        part = [l for l in q["항목"] if l["구분"] == sec]
        if not part:
            continue
        for l in part:
            vals = [sec, l["품명"], l["세부"], l["수량"], l["단가"], l["금액"], round(l["금액"] * 0.1)]
            for j, v in enumerate(vals, start=1):
                c = ws.cell(row, j, v)
                if j >= 4:
                    c.number_format = "#,##0.#" if j == 4 else "#,##0"
            row += 1
        sub = q["구간별 소계"][sec]
        ws.cell(row, 1, "소계").font = bold
        for j, v in ((6, sub), (7, round(sub * 0.1))):
            c = ws.cell(row, j, v)
            c.number_format, c.font = "#,##0", bold
        row += 1
    for label, v6, v7 in (("총계", q["총계(공급가)"], q["부가세"]), ("합계금액(공급가액 + 부가세)", None, q["합계"])):
        ws.cell(row, 1, label).font = bold
        for j, v in ((6, v6), (7, v7)):
            if v is not None:
                c = ws.cell(row, j, v)
                c.number_format, c.font = "#,##0", bold
        row += 1
    ws.cell(row + 1, 1, "※ 단가표 기준 가견적입니다. 최종 금액은 업체 견적서로 확정합니다.")
    for rr in ws.iter_rows(min_row=9, max_row=row - 1, max_col=7):
        for c in rr:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for col, w in zip("ABCDEFG", (10, 14, 24, 10, 10, 14, 12)):
        ws.column_dimensions[col].width = w
    ws.column_dimensions["B"].width = 14
    ws["A1"].alignment = Alignment(horizontal="left")
    wb.save(path)
    return {"ok": True, "파일": str(Path("data") / "견적서" / path.name), "합계": q["합계"]}


# ---------- 견적서 가져오기 · 학습 · 재현 ----------

def _quotes_from_sheets(only: set | None = None) -> list[dict]:
    items: dict[str, list] = {}
    for i in store.read("견적항목"):
        items.setdefault(i["견적번호"], []).append({k: i.get(k) for k in ("구분", "품명", "세부", "수량", "단가", "금액")})
    out = []
    for r in store.read("과거견적"):
        if only and r["견적번호"] not in only:
            continue
        out.append({"제목": r.get("제목"), "견적일": r.get("견적일"), "쪽수": r.get("쪽수"), "판형": r.get("원판형") or "",
                    "부수": r.get("부수"), "총계": r.get("총계"), "항목": items.get(r["견적번호"], [])})
    return out


def import_quotes(folder: Annotated[str, Field(description="견적서 엑셀 폴더 (이 솔루션 폴더 기준)")] = DEFAULT_FOLDER) -> dict:
    """업체 견적서(견적내역서 양식) 엑셀들을 읽어 과거견적·견적항목 시트를 새로 채운다.
    한 파일에 시트가 여러 개면 시트 하나 = 견적 하나. 업체 연락처·사업자번호는 읽지 않는다."""
    path = (ROOT / folder) if not Path(folder).is_absolute() else Path(folder)
    if not path.exists():
        return {"ok": False, "error": f"폴더가 없습니다: {folder}"}
    quotes, skipped = importer.parse_folder(path)
    if not quotes:
        return {"ok": False, "error": "견적 양식을 찾지 못했습니다", "건너뜀": skipped}
    store.backup("import_quotes")
    past, lines = [], []
    quotes.sort(key=lambda q: (q["견적일"] or "", q["제목"], q["부수"] or 0))
    for n, q in enumerate(quotes, start=1):
        o = learn.options_of(q)
        qid = f"P-{(q['견적일'] or '0000-00')[2:4]}{(q['견적일'] or '0000-00')[5:7]}-{n:03d}"
        past.append({"견적번호": qid, "견적일": q["견적일"], "제목": q["제목"], "판형": o["fmt"], "원판형": q["판형"],
                     "쪽수": o["pages"], "도수": o["colors"], "부수": q["부수"], "지류": o["paper"], "제본": o["binding"],
                     "표지": o["cover_sides"], "코팅": o["coating"], "에폭시": "예" if o["epoxy"] else "",
                     "편집": o["edition"], "표지패키지": o["package"], "총계": q["총계"],
                     "부당단가": round(q["총계"] / q["부수"]) if q["부수"] else None, "출처": q["출처"], "시트": q["시트"]})
        for i in q["항목"]:
            lines.append({"견적번호": qid, **i})
    store.write_sheet("과거견적", past)
    store.write_sheet("견적항목", lines)
    return {"ok": True, "견적": len(past), "줄": len(lines), "기간": f"{past[0]['견적일']} ~ {past[-1]['견적일']}", "건너뜀": skipped,
            "다음": "learn_prices 로 단가표를 학습하세요"}


BASE_PARAMS = [  # 견적서에서 직접 안 나오는 구조 값 (필요하면 단가표에서 고친다)
    ("소량.기준부수", "소량", 300, "이 부수 이하는 소량(경인쇄) 방식"),
    ("표지.판수.단면", "표지", 4, "표1·4만 인쇄"), ("표지.판수.양면", "표지", 8, "표2·3까지 인쇄"),
    ("표지.연당부수", "표지", 1500, "표지 인쇄·코팅 1연이 감당하는 부수"),
    ("연당부수.46배판", "본문", 1000, "본문 인쇄 1연이 감당하는 부수"), ("연당부수.단행본", "본문", 500, "단행본은 700부부터 2연이었음"),
]


def learn_prices() -> dict:
    """견적항목에서 단가(중앙값)와 계수(최소제곱)를 뽑아 단가표 시트를 새로 쓰고, 바로 재현 시험을 돌린다."""
    quotes = _quotes_from_sheets()
    if not quotes:
        return {"ok": False, "error": "과거견적이 비어 있습니다. import_quotes 를 먼저 하세요."}
    old = {str(r["코드"]): r for r in store.read("단가표")}
    base = {c: v for c, _, v, _ in BASE_PARAMS}
    base.update({k: float(r["값"]) for k, r in old.items() if k in base and r.get("값") not in (None, "")})
    prm, why = learn.learn(quotes, base)
    notes = {c: d for c, _, _, d in BASE_PARAMS}
    for w in why:
        code, _, rest = w.partition(" = ")
        notes[code] = rest.split("← ")[-1]
    store.backup("learn_prices")
    rows = [{"코드": k, "구분": k.split(".")[0], "값": v, "설명": notes.get(k, "")} for k, v in sorted(prm.items())]
    store.write_sheet("단가표", rows)
    bt = learn.backtest(quotes, prm)
    return {"ok": True, "단가 항목": len(rows), "근거": why,
            "재현": {k: bt[k] for k in ("건수", "계산된 건", "평균 절대오차", "중앙 절대오차", "5% 안", "10% 안")},
            "오차 큰 순": bt["오차 큰 순"][:5], "계산 못 한 건": bt["계산 못 한 건"]}


def backtest_prices() -> dict:
    """과거견적 전부를 지금 단가표로 다시 계산해 실제 총계와 비교한다 (단가표가 맞는지 확인)."""
    quotes = _quotes_from_sheets()
    bt = learn.backtest(quotes, _params())
    return {k: bt[k] for k in ("건수", "계산된 건", "평균 절대오차", "중앙 절대오차", "5% 안", "10% 안", "오차 큰 순", "계산 못 한 건")}


# ---------- 원가율 ----------

def _book_quote(b: dict, copies: int) -> dict:
    return _quote(b.get("쪽수"), copies, b.get("판형") or "46배판", int(b.get("도수") or 1), b.get("지류"),
                  b.get("제본") or "무선", b.get("표지") or "단면", b.get("코팅"), b.get("에폭시") == "예",
                  b.get("편집") or "신간", b.get("표지패키지") or "전체")


def cost_rate(set_name: Annotated[str, Field(description="원가분석 시트의 세트 이름 (예: 경영지도사 1차)")],
              copies_list: Annotated[str, Field(description="부수안, 쉼표로 (예: 400,800,900)")] = "400,800,900") -> dict:
    """세트의 도서별·부수안별 총제작비(부가세 포함)·권당 원가·정가 원가율과 세트 합계를 계산한다.
    정가·쪽수·사양은 원가분석 시트에서 읽는다 (담당자가 화면에서 입력)."""
    books = [b for b in store.read("원가분석") if str(b.get("세트", "")).strip() == set_name.strip()]
    if not books:
        sets = sorted({str(b.get("세트")) for b in store.read("원가분석") if b.get("세트")})
        return {"ok": False, "error": f"원가분석 시트에 '{set_name}' 세트가 없습니다", "있는 세트": sets}
    nums = [int(x) for x in str(copies_list).replace(" ", "").split(",") if x.isdigit()]
    rows, totals = [], {c: {"총제작비": 0, "권당원가": 0} for c in nums}
    for b in books:
        price = b.get("정가") or 0
        row = {"도서": b.get("도서"), "면수": b.get("쪽수"), "정가": price}
        for c in nums:
            q = _book_quote(b, c)
            if not q.get("ok"):
                return {"ok": False, "도서": b.get("도서"), **q}
            total = q["합계"]  # 부가세 포함 (업체 견적 합계금액과 같은 기준)
            unit = round(total / c)
            row[f"{c}부 총제작비"] = total
            row[f"{c}부 권당원가"] = unit
            row[f"{c}부 원가율"] = f"{unit / price:.1%}" if price else "정가 없음"
            totals[c]["총제작비"] += total
            totals[c]["권당원가"] += unit
        rows.append(row)
    price_sum = sum((b.get("정가") or 0) for b in books)
    total_row = {"도서": f"{len(books)}권 1세트 합계", "면수": sum((b.get("쪽수") or 0) for b in books), "정가": price_sum}
    for c in nums:
        total_row[f"{c}부 총제작비"] = totals[c]["총제작비"]
        total_row[f"{c}부 권당원가"] = totals[c]["권당원가"]
        total_row[f"{c}부 원가율"] = f"{totals[c]['권당원가'] / price_sum:.1%}" if price_sum else "정가 없음"
    return {"ok": True, "세트": set_name, "부수안": nums, "표": rows + [total_row],
            "기준": "총제작비 = 단가표 기준 견적 합계(부가세 포함), 권당원가 = 총제작비 ÷ 부수, 원가율 = 권당원가 ÷ 정가"}


def export_cost_rate(set_name: Annotated[str, Field(description="원가분석 시트의 세트 이름")],
                     copies_list: Annotated[str, Field(description="부수안, 쉼표로")] = "400,800,900") -> dict:
    """cost_rate 결과를 보고용 원가율표 엑셀(도서 정보 | 부수별 총제작비·권당 원가·정가 원가율)로 만든다."""
    res = cost_rate(set_name, copies_list)
    if not res.get("ok"):
        return res
    nums = res["부수안"]
    wb = Workbook()
    ws = wb.active
    ws.title = "원가율"
    navy, teal, sub = PatternFill("solid", fgColor="1F3A5F"), PatternFill("solid", fgColor="17695F"), PatternFill("solid", fgColor="3F5A75")
    white = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BBBBBB")
    ws.cell(1, 1, f"{set_name} 교재별 원가율 (단가표 기준 추정)").font = Font(bold=True, size=13)
    ws.cell(3, 1, "도서 정보").fill = navy
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=3)
    for k, c in enumerate(nums):
        col = 4 + k * 3
        ws.cell(3, col, f"{c:,}부 제작").fill = teal
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 2)
    heads = ["도서", "면수", "단권 정가"] + [h for _ in nums for h in ("총제작비", "권당 원가", "정가 원가율")]
    for j, h in enumerate(heads, start=1):
        ws.cell(4, j, h).fill = sub
    for rr in (3, 4):
        for j in range(1, len(heads) + 1):
            ws.cell(rr, j).font = white
            ws.cell(rr, j).alignment = Alignment(horizontal="center")
    for i, r in enumerate(res["표"], start=5):
        vals = [r["도서"], r["면수"], r["정가"]] + [r[f"{c}부 {k}"] for c in nums for k in ("총제작비", "권당원가", "원가율")]
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(i, j, v)
            cell.border = Border(bottom=thin)
            if isinstance(v, (int, float)):
                cell.number_format = "#,##0"
            if j > 3 and (j - 4) % 3 == 2:
                cell.alignment = Alignment(horizontal="right")
        if i == 4 + len(res["표"]):  # 합계 줄
            for j in range(1, len(heads) + 1):
                ws.cell(i, j).font = white
                ws.cell(i, j).fill = teal
    ws.cell(6 + len(res["표"]), 1, "※ " + res["기준"])
    ws.column_dimensions["A"].width = 22
    for j in range(2, len(heads) + 1):
        ws.column_dimensions[ws.cell(4, j).column_letter].width = 13
    out = DATA_DIR / "견적서"
    out.mkdir(parents=True, exist_ok=True)
    path = out / f"원가율_{set_name.replace(' ', '')}_{dt.date.today():%y%m%d}.xlsx"
    wb.save(path)
    return {"ok": True, "파일": str(Path("data") / "견적서" / path.name), "표": res["표"]}


# cost_rate / export_cost_rate (세트 원가율표)는 원가분석 시트와 함께 화면·도구에서 뺐다 (2026-12-01 요청).
# 원가율은 calc_quote / compare_copies 에 price(희망 정가)를 주면 나온다.
TOOLS = [calc_quote, compare_copies, calc_books, find_cases, check_against_cases, save_quote,
         export_quote, import_quotes, learn_prices, backtest_prices]
