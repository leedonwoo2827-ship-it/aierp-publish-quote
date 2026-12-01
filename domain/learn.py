"""견적서(가져온 견적) → 사양 옵션 추출 · 단가표 학습 · 재현 시험.

"AI 학습" = 모델 재훈련이 아니라, 견적서 더미에서 단가와 계수를 뽑아 단가표로 정리하는 일.
- 단가: 같은 품명·세부 줄의 단가 중앙값
- 계수: 본문 지류 연수, 표지 지류 연수, 제본 부당 단가를 최소제곱으로 맞춘다
"""
from __future__ import annotations

import math
import re
import statistics as st

from .model import PAGES_PER_DAE, calc_lines, summarize

# 지류 세부: 평량(두세 자리) + 이름. 예: "70 new classic", "80모조백색", "70 미색모조", "250 A/T"
# ("1연*2도*19.5대" 같은 인쇄 세부는 한 자리 + '연' 이라 걸리지 않는다)
PAPER_PAT = re.compile(r"^\s*\d{2,3}\s*[^\d*\s.]")


def norm_paper(s: str) -> str:
    s = re.sub(r"\s+", " ", (s or "").strip())
    return s


def _items(q, sec=None, name=None):
    return [i for i in q["항목"] if (sec is None or i["구분"] == sec) and (name is None or i["품명"] == name)]


def options_of(q: dict) -> dict:
    """가져온 견적 한 건에서 계산식 입력값(사양 옵션)을 읽어 낸다."""
    body_print = _items(q, "본문", "인쇄") + _items(q, "본문", "내지인쇄") + _items(q, "본문", "인쇄1")
    pages = q.get("쪽수")
    if not pages:
        daes = [float(m.group(1)) for i in body_print if (m := re.search(r"([\d.]+)\s*대", i["세부"] or ""))]
        pages = int(round(sum(daes) * PAGES_PER_DAE)) if daes else None
    unit = body_print[0]["단가"] if body_print else None
    fmt_raw = q.get("판형") or ""
    fmt = "46배판" if "4*6" in fmt_raw or "46" in fmt_raw else ("단행본" if unit == 5000 else "46배판")
    ctp = _items(q, "본문", "CTP")
    sides = None
    if ctp and pages:
        sides = round(ctp[0]["수량"] / math.ceil(pages / PAGES_PER_DAE))
    elif body_print:
        m = re.search(r"(\d)도", body_print[0]["세부"] or "")
        sides = int(m.group(1)) if m else 2
    colors = 4 if (sides or 2) >= 8 else (2 if (sides or 2) >= 4 else 1)  # 대당 판: 2=1도, 4=2도(내지 4도), 8=컬러 4도
    # 지류: 품명이 잘못 들어간 경우(제본 줄에 지종)도 세부로 찾는다
    paper = None
    for i in _items(q, "본문"):
        if PAPER_PAT.search(i["세부"] or "") and (i["품명"] == "지류" or (i["단가"] or 0) > 20000):
            paper = norm_paper(i["세부"])
            break
    binding = next((norm_paper(i["세부"]) for i in _items(q, "본문", "제본") if not PAPER_PAT.search(i["세부"] or "")), "무선")
    cctp = _items(q, "표지", "CTP")
    cover_sides = "양면" if cctp and cctp[0]["수량"] >= 8 else "단면"
    coat = _items(q, "표지", "코팅")
    coating = norm_paper(coat[0]["세부"]) if coat else "유광"
    epoxy = any("에폭시" in (i["세부"] or "") for i in _items(q, "표지", "후가공"))
    design = _items(q, "편집", "본문디자인")
    pkg_amt = sum(i["금액"] for i in _items(q, "편집") if i["품명"] in ("표지패키지", "표지디자인"))
    return {"fmt": fmt, "pages": pages, "colors": colors, "copies": q.get("부수"), "paper": paper,
            "binding": binding, "cover_sides": cover_sides, "coating": coating, "epoxy": epoxy,
            "edition": "신간" if design else "재쇄",
            "package": "전체" if pkg_amt >= 400000 else ("기본" if pkg_amt > 0 else "없음"),
            "_design_rate": design[0]["단가"] if design else None}


def _median(vals):
    vals = [v for v in vals if v]
    return st.median(vals) if vals else None


def _fit_through_origin(xs, ys):
    """y = a*x1 + b*x2 (절편 없음) 최소제곱."""
    s11 = sum(x[0] * x[0] for x in xs)
    s12 = sum(x[0] * x[1] for x in xs)
    s22 = sum(x[1] * x[1] for x in xs)
    t1 = sum(x[0] * y for x, y in zip(xs, ys))
    t2 = sum(x[1] * y for x, y in zip(xs, ys))
    det = s11 * s22 - s12 * s12
    if abs(det) < 1e-9 * max(s11 * s22, 1e-12):
        # 점들이 한 비율로만 있으면(예: 부수가 다 같음) 두 계수를 가를 수 없다 → 첫 계수만 맞춘다
        return (t1 / s11, 0.0) if s11 else None
    return ((t1 * s22 - t2 * s12) / det, (s11 * t2 - s12 * t1) / det)


def _fit_line(xs, ys):
    n = len(xs)
    mx, my = sum(xs) / n, sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    if sxx == 0:
        return 0.0, my
    a = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / sxx
    return a, my - a * mx


def learn(quotes: list[dict], base: dict | None = None) -> tuple[dict, list[str]]:
    """견적 목록 → 단가표(코드→값)와 근거 설명. base 의 값은 데이터가 없을 때 그대로 둔다."""
    prm = dict(base or {})
    why: list[str] = []
    opts = [(q, options_of(q)) for q in quotes]

    def setv(code, val, note):
        if val is None:
            return
        prm[code] = round(val, 4) if isinstance(val, float) and val < 10 else round(val)
        why.append(f"{code} = {prm[code]:,}  ← {note}")

    allit = [(q, o, i) for q, o in opts for i in q["항목"]]
    setv("CTP.판", _median([i["단가"] for _, _, i in allit if i["품명"] == "CTP"]), "CTP 줄 단가 중앙값")
    setv("인쇄.표지", _median([i["단가"] for _, _, i in allit if i["구분"] == "표지" and i["품명"] == "인쇄"]), "표지 인쇄 단가 중앙값")
    for fmt in ("46배판", "단행본"):
        for c in (1, 2, 4):
            v = _median([i["단가"] for q, o, i in allit if i["구분"] == "본문" and i["품명"] in ("인쇄", "내지인쇄")
                         and o["fmt"] == fmt and o["colors"] == c and o["copies"] and o["copies"] > 300])
            setv(f"인쇄.{fmt}.{c}도", v, f"{fmt} {c}도 본문 인쇄 단가 중앙값")
    for name in {norm_paper(i["세부"]) for _, _, i in allit if i["구분"] == "본문" and PAPER_PAT.search(i["세부"] or "") and (i["단가"] or 0) > 20000}:
        setv(f"본문지류.{name}", _median([i["단가"] for _, _, i in allit if norm_paper(i["세부"]) == name and (i["단가"] or 0) > 20000]), "같은 지종 연 단가 중앙값")
    setv("표지지류.250 A/T", _median([i["단가"] for _, _, i in allit if i["구분"] == "표지" and i["품명"] == "지류"]), "표지 지류 연 단가 중앙값")
    for coat in {o["coating"] for _, o in opts}:
        v = _median([i["단가"] for q, o, i in allit if i["구분"] == "표지" and i["품명"] == "코팅" and o["coating"] == coat])
        setv(f"코팅.{coat}", v, f"코팅 '{coat}' 단가 중앙값")
    setv("후가공.에폭시", _median([i["단가"] for _, _, i in allit if "에폭시" in (i["세부"] or "")]), "에폭시 부당 단가 중앙값")
    for fmt in ("46배판", "단행본"):
        setv(f"편집.본문디자인.{fmt}", _median([o["_design_rate"] for _, o in opts if o["fmt"] == fmt]), f"{fmt} 쪽당 디자인비 중앙값")
    setv("편집.표지패키지.전체", _median([i["금액"] for _, o, i in allit if o["package"] == "전체" and i["품명"] in ("표지패키지", "표지디자인")]), "표1~4·상세이미지 패키지")
    setv("편집.표지패키지.기본", _median([i["금액"] for _, o, i in allit if o["package"] == "기본" and i["품명"] in ("표지패키지", "표지디자인")]), "표2·3 없는 패키지")
    small = p_small = prm.get("소량.기준부수", 300)
    setv("물류.기본", _median([i["금액"] for q, o, i in allit if i["품명"] == "물류공과" and (o["copies"] or 0) > small]), "물류공과 중앙값")
    setv("물류.소량", _median([i["금액"] for q, o, i in allit if i["품명"] == "물류공과" and (o["copies"] or 0) <= small]), "소량 물류공과")

    # 본문 지류 연 = 천부당연 × 대 × 부수/1000 + 대당여분 × 대
    for fmt in ("46배판", "단행본"):
        xs, ys = [], []
        for q, o in opts:
            if o["fmt"] != fmt or not o["pages"] or not o["copies"] or o["copies"] <= p_small:
                continue
            reams = [i["수량"] for i in _items(q, "본문") if PAPER_PAT.search(i["세부"] or "") and (i["단가"] or 0) > 20000]
            if reams:
                dae = o["pages"] / PAGES_PER_DAE
                xs.append((dae * o["copies"] / 1000, dae))
                ys.append(reams[0])
        if len(xs) >= 2 and (fit := _fit_through_origin(xs, ys)):
            setv(f"본문지류.천부당연.{fmt}", fit[0], f"{fmt} 본문 지류 {len(xs)}건 최소제곱")
            setv(f"본문지류.대당여분.{fmt}", fit[1], f"{fmt} 본문 지류 {len(xs)}건 최소제곱")
    # 표지 지류 연 = 기본연 + 천부당연 × 부수/1000
    pts = [(o["copies"] / 1000, i["수량"]) for q, o in opts for i in _items(q, "표지", "지류") if o["copies"] and o["copies"] > p_small]
    if len(pts) >= 2:
        a, b = _fit_line([x for x, _ in pts], [y for _, y in pts])
        setv("표지지류.천부당연", a, f"표지 지류 {len(pts)}건 직선 맞춤")
        setv("표지지류.기본연", b, f"표지 지류 {len(pts)}건 직선 맞춤")
    # 제본 부당 단가 = 쪽당 × 쪽수 + 기본 (부수만큼 매긴 줄만), 최소 금액 = 1식 줄의 최솟값
    for bind in {o["binding"] for _, o in opts}:
        pts = [(o["pages"], i["단가"]) for q, o in opts for i in _items(q, "본문", "제본")
               if o["binding"] == bind and o["pages"] and i["수량"] and o["copies"] and i["수량"] == o["copies"] and o["copies"] > p_small]
        if len(pts) >= 2:
            a, b = _fit_line([x for x, _ in pts], [y for _, y in pts])
            setv(f"제본.{bind}.쪽당", a, f"{bind} 부당 단가 {len(pts)}건 직선 맞춤")
            setv(f"제본.{bind}.기본", b, f"{bind} 부당 단가 {len(pts)}건 직선 맞춤")
    # 소량(경인쇄): 인쇄 판당 단가 = 기본 + 백부당 × (부수-100)/100, 지류는 따로 맞춤, 제본은 연당
    smalls = [(q, o) for q, o in opts if o["copies"] and o["copies"] <= p_small and o["pages"]]
    sp = [(o["copies"], i["단가"]) for q, o in smalls for i in _items(q, "본문", "인쇄")]
    if len(sp) >= 2:
        a, b = _fit_line([(c - 100) / 100 for c, _ in sp], [u for _, u in sp])
        setv("소량.인쇄.백부당", a, f"소량 인쇄 단가 {len(sp)}건 직선 맞춤")
        setv("소량.인쇄.기본", b, f"소량 인쇄 단가 {len(sp)}건 직선 맞춤")
    xs, ys = [], []
    for q, o in smalls:
        for i in _items(q, "본문", "지류"):
            dae = o["pages"] / PAGES_PER_DAE
            xs.append((dae * o["copies"] / 1000, dae))
            ys.append(i["수량"])
    if len(xs) >= 2 and (fit := _fit_through_origin(xs, ys)):
        setv("소량.지류.천부당연", fit[0], f"소량 본문 지류 {len(xs)}건 최소제곱")
        setv("소량.지류.대당여분", fit[1], f"소량 본문 지류 {len(xs)}건 최소제곱")
    setv("소량.제본.연당", _median([i["단가"] for q, o in smalls for i in _items(q, "본문", "제본")]), "소량 제본 단가(연당) 중앙값")
    setv("제본.최소", min([i["금액"] for q, o, i in allit if i["품명"] == "제본" and i["수량"] == 1 and not PAPER_PAT.search(i["세부"] or "")] or [0]) or None, "1식 제본 최솟값")
    return prm, why


def backtest(quotes: list[dict], params: dict) -> dict:
    """가져온 견적을 그 사양 그대로 다시 계산해 실제 총계와 비교한다."""
    rows = []
    for q in quotes:
        o = options_of(q)
        try:
            lines = calc_lines(params, **{k: v for k, v in o.items() if not k.startswith("_")})
            est = summarize(lines)["총계"]
            err = (est - q["총계"]) / q["총계"]
            rows.append({"제목": q["제목"], "견적일": q["견적일"], "부수": q["부수"], "실제": q["총계"], "계산": est,
                         "오차": round(err, 4), "판형": o["fmt"], "편집": o["edition"]})
        except Exception as e:  # 단가표에 없는 조합 등
            rows.append({"제목": q["제목"], "견적일": q["견적일"], "부수": q["부수"], "실제": q["총계"], "계산": None,
                         "오차": None, "메모": str(e)})
    ok = [r for r in rows if r["오차"] is not None]
    abs_err = sorted(abs(r["오차"]) for r in ok)
    return {
        "건수": len(rows), "계산된 건": len(ok),
        "평균 절대오차": f"{st.mean(abs_err):.1%}" if ok else None,
        "중앙 절대오차": f"{st.median(abs_err):.1%}" if ok else None,
        "5% 안": sum(1 for e in abs_err if e <= 0.05), "10% 안": sum(1 for e in abs_err if e <= 0.10),
        "오차 큰 순": sorted(ok, key=lambda r: -abs(r["오차"]))[:8],
        "계산 못 한 건": [r for r in rows if r["오차"] is None],
        "전체": rows,
    }
