"""출판 제작 견적 계산식 (실제 견적서 46건에서 찾은 구조).

숫자(단가·계수)는 여기 없다. 전부 엑셀 '단가표' 시트(코드 → 값)에서 온다.
- 공개 예시: 가상 단가표
- 실제 업무: learn_prices 가 견적서에서 뽑아 쓴 단가표 (이 PC에만 있음)

구간: 표지 / 본문 / 편집 / 기타 (면지는 실제 견적에서 쓰인 적이 없어 뺐다)
"""
from __future__ import annotations

import math

FORMATS = ("46배판", "단행본")
PAGES_PER_DAE = 16


class QuoteError(ValueError):
    pass


def p(params: dict, code: str) -> float:
    if code not in params:
        raise QuoteError(f"단가표에 '{code}' 가 없습니다")
    return float(params[code])


def first(params: dict, *codes: str) -> float:
    for c in codes:
        if c in params:
            return float(params[c])
    raise QuoteError(f"단가표에 {' / '.join(codes)} 가 없습니다")


def runs(copies: int, per_run: float) -> int:
    return max(1, math.ceil(copies / per_run))


def calc_lines(params: dict, *, fmt: str, pages: int, colors: int, copies: int, paper: str,
               binding: str = "무선", cover_sides: str = "단면", coating: str = "유광",
               epoxy: bool = False, edition: str = "신간", package: str = "전체") -> list[dict]:
    """줄 단위 견적. 줄 = {구분, 품명, 세부, 수량, 단가, 금액}."""
    if fmt not in FORMATS:
        raise QuoteError(f"판형은 {' / '.join(FORMATS)} 중 하나 (받은 값 {fmt})")
    if colors not in (1, 2, 4):
        raise QuoteError("본문 도수는 1, 2, 4 중 하나")
    lines: list[dict] = []

    def add(sec, name, detail, qty, unit):
        lines.append({"구분": sec, "품명": name, "세부": detail, "수량": qty, "단가": unit,
                      "금액": round(qty * unit)})

    dae = pages / PAGES_PER_DAE
    sides = 2 * colors                      # 면도수: 1도 양면=2, 2도 양면(견적서의 '내지 4도')=4, 컬러 4도=8
    small = copies <= p(params, "소량.기준부수")

    # ---- 표지 ----
    cplates = p(params, f"표지.판수.{cover_sides}")
    cruns = runs(copies, p(params, "표지.연당부수"))
    add("표지", "CTP", "판", cplates, p(params, "CTP.판"))
    add("표지", "인쇄", f"{cruns}연*{int(cplates)}도", cplates * cruns, p(params, "인쇄.표지"))
    add("표지", "코팅", coating, cruns, p(params, f"코팅.{coating}"))
    creams = round(p(params, "표지지류.기본연") + p(params, "표지지류.천부당연") * copies / 1000, 1)
    add("표지", "지류", "250 A/T", creams, p(params, "표지지류.250 A/T"))
    if epoxy:
        add("표지", "후가공", "에폭시", copies, p(params, "후가공.에폭시"))

    # ---- 본문 ----
    if small:
        # 소량(경인쇄): CTP 없이 판 인쇄
        unit = p(params, "소량.인쇄.기본") + p(params, "소량.인쇄.백부당") * max(0, copies - 100) / 100
        add("본문", "인쇄", "판(소량)", round(dae * sides * 4), unit)
    else:
        r = runs(copies, p(params, f"연당부수.{fmt}"))
        add("본문", "CTP", "판", math.ceil(dae) * sides, p(params, "CTP.판"))
        qty = math.ceil(dae) * sides if r == 1 else r * sides * dae
        if colors == 4:  # 컬러 4도 단가가 없으면 2도 양면 판당 단가로 추정 (판 수는 대당 8장)
            unit = first(params, f"인쇄.{fmt}.4도", "인쇄.46배판.4도", f"인쇄.{fmt}.2도", "인쇄.46배판.2도")
        else:
            unit = first(params, f"인쇄.{fmt}.{colors}도", f"인쇄.46배판.{colors}도")
        add("본문", "인쇄", f"{r}연*{sides}도*{dae:g}대", qty, unit)
    if small:  # 소량은 여분 방식이 달라 계수를 따로 쓴다
        reams = round(dae * copies / 1000 * p(params, "소량.지류.천부당연") + dae * p(params, "소량.지류.대당여분"), 1)
    else:
        reams = round(dae * copies / 1000 * p(params, f"본문지류.천부당연.{fmt}") + dae * p(params, f"본문지류.대당여분.{fmt}"))
    add("본문", "지류", paper, reams, p(params, f"본문지류.{paper}"))
    if small:  # 소량 제본은 종이 연수 기준
        add("본문", "제본", binding, max(1, round(reams)), p(params, "소량.제본.연당"))
    else:
        per_copy = round(p(params, f"제본.{binding}.쪽당") * pages + p(params, f"제본.{binding}.기본"), -1)
        if per_copy * copies < p(params, "제본.최소"):
            add("본문", "제본", binding, 1, p(params, "제본.최소"))
        else:
            add("본문", "제본", binding, copies, per_copy)

    # ---- 편집 (재쇄는 없음) ----
    if edition == "신간":
        add("편집", "본문디자인", "페이지", pages, first(params, f"편집.본문디자인.{fmt}", "편집.본문디자인.46배판"))
        if package != "없음":
            add("편집", "표지패키지", package, 1, p(params, f"편집.표지패키지.{package}"))

    # ---- 기타 ----
    add("기타", "물류공과", "", 1, p(params, "물류.소량" if small else "물류.기본"))
    return lines


def summarize(lines: list[dict]) -> dict:
    total = sum(l["금액"] for l in lines)
    by = {}
    for l in lines:
        by[l["구분"]] = by.get(l["구분"], 0) + l["금액"]
    return {"구간별": by, "총계": total}
