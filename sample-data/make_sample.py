"""출판 견적 — 가정 데이터 (가정서 10절). 이름은 모두 가상이다.

python sample-data/make_sample.py          # 없을 때만 만든다
python sample-data/make_sample.py --force  # 덮어쓴다 (기존 파일은 백업)

- 단가표: 인쇄소 3곳. 기준 단가에 인쇄소별 성향(인쇄는 싸고 용지는 비싼 곳 등)을 곱한다.
- 과거견적: 30건. 견적금액은 계산 엔진으로 내고, '실제금액'은 ±8% 흔들어 실제 청구처럼 만든다.
- 견적대장: 이번 달·지난달 20건.
"""
from __future__ import annotations

import datetime as dt
import random
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import store  # noqa: E402
from core.config import workbook_path  # noqa: E402

random.seed(42)

BASE = [  # 구분, 항목, 단가, 단위, 최소금액, 건당
    ("판비", "대·도당", 32000, "대·도", None, None),
    ("본문인쇄", "대·도·천부당", 25000, "대·도·1천부", None, None),
    ("본문용지", "백상 80g", 85000, "연", None, None),
    ("본문용지", "모조 100g", 105000, "연", None, None),
    ("본문용지", "아트 120g", 125000, "연", None, None),
    ("표지인쇄", "4도 1천부까지", 150000, "건", None, None),
    ("표지인쇄", "1천부 초과 부당", 60, "부", None, None),
    ("표지용지", "스노우 250g", 180, "부", None, None),
    ("표지용지", "아르떼 230g", 260, "부", None, None),
    ("제본", "무선 ~200쪽", 450, "부", None, None),
    ("제본", "무선 ~400쪽", 650, "부", None, None),
    ("제본", "무선 401쪽~", 900, "부", None, None),
    ("제본", "중철", 250, "부", None, None),
    ("제본", "양장", 3500, "부", None, None),
    ("제본", "스프링", 1200, "부", None, None),
    ("후가공", "무광코팅", 120, "부", 60000, None),
    ("후가공", "유광코팅", 100, "부", 50000, None),
    ("후가공", "박", 80, "부", None, 150000),
    ("기본료", "건당", 50000, "건", None, None),
]
PRINTERS = {  # 구분별 배율 (가정: 인쇄소마다 강한 곳이 다르다)
    "가람인쇄": {},
    "누리프린팅": {"판비": 0.92, "본문인쇄": 0.9, "본문용지": 1.06, "제본": 1.05},
    "다온피앤피": {"판비": 1.05, "본문인쇄": 1.08, "본문용지": 0.97, "제본": 0.85, "후가공": 0.9},
}
CUSTOMERS = ["한빛교육", "푸른숲에듀", "새봄출판", "가온아카데미", "누리평생교육원", "단비북스",
             "온새미로학원", "미르교육연구소", "다올출판", "라온직업훈련원", "해오름북스", "바름교육"]
TITLES = ["전산회계 1급", "컴퓨터활용능력 2급", "SQLD 핵심요약", "사회조사분석사", "ITQ 한글", "워드프로세서",
          "전기기능사 필기", "한국사능력검정", "TOEIC 기본서", "직업상담사 2급", "정보처리기사 실기", "GTQ 포토샵",
          "세무회계 3급", "엑셀 실무", "파이썬 첫걸음", "사무자동화 문제집"]
FORMATS = ["A4", "46배판", "B5", "신국판", "A5"]


def price_rows() -> list[dict]:
    rows = []
    for p, mult in PRINTERS.items():
        for kind, item, unit_price, unit, minimum, per_job in BASE:
            m = mult.get(kind, 1.0)
            v = unit_price * m
            v = round(v, -1) if v >= 1000 else round(v)
            rows.append({"코드": f"{p[:2]}-{len(rows) % len(BASE) + 1:02d}", "인쇄소": p, "구분": kind, "항목": item, "단가": int(v), "단위": unit,
                         "최소금액": minimum, "건당": per_job, "조건": ""})
    return rows


def rand_spec():
    fmt = random.choice(FORMATS)
    binding = random.choices(["무선", "중철", "양장", "스프링"], [14, 2, 1, 2])[0]
    pages = random.choice([48, 64]) if binding == "중철" else random.choice([160, 192, 224, 256, 288, 320, 352, 400, 448])
    return {"format": fmt, "pages": pages, "colors": random.choices([1, 2, 4], [6, 3, 1])[0],
            "copies": random.choice([300, 500, 500, 800, 1000, 1000, 1500, 2000, 3000]),
            "paper": random.choices(["백상 80g", "모조 100g", "아트 120g"], [6, 3, 1])[0],
            "cover": random.choices(["스노우 250g", "아르떼 230g"], [4, 1])[0],
            "binding": binding, "finish": random.choices(["무광코팅", "유광코팅", "박", "없음"], [6, 2, 1, 1])[0],
            "printer": random.choice(list(PRINTERS))}


def quote_row(qid, date, spec, status, calc):
    q = calc(**spec)
    s = q["사양"]
    return {"견적번호": qid, "접수일": date.isoformat(), "고객": random.choice(CUSTOMERS), "제목": random.choice(TITLES),
            "판형": s["판형"], "쪽수": s["쪽수"], "본문도수": s["본문도수"], "본문용지": s["본문용지"], "표지": s["표지"],
            "제본": s["제본"], "후가공": s["후가공"], "부수": s["부수"], "인쇄소": q["인쇄소"],
            "견적금액": q["합계(공급가)"], "부당단가": q["부당단가"], "상태": status,
            "납기": (date + dt.timedelta(days=random.randint(14, 30))).isoformat(), "비고": ""}


def build() -> None:
    from domain.tools import calc_quote

    store.write_sheet("단가표", price_rows())
    store.write_sheet("거래처", [{"구분": "고객", "이름": c, "담당자": "", "연락처": "", "메모": "(가상)"} for c in CUSTOMERS]
                      + [{"구분": "인쇄소", "이름": p, "담당자": "", "연락처": "", "메모": "(가상)"} for p in PRINTERS])

    today = dt.date.today()
    past = []
    for i in range(1, 31):
        d = today - dt.timedelta(days=random.randint(60, 400))
        r = quote_row(f"P-{d:%y%m}-{i:03d}", d, rand_spec(), random.choice(["수주", "수주", "실주"]), calc_quote)
        r["실제금액"] = int(round(r["견적금액"] * random.uniform(0.93, 1.08), -2))
        past.append(r)
    store.write_sheet("과거견적", sorted(past, key=lambda r: r["접수일"]))

    ledger = []
    for i in range(1, 21):
        d = today - dt.timedelta(days=random.randint(0, 45))
        st = random.choices(["문의", "견적발송", "수주", "실주", "보류"], [3, 6, 5, 2, 1])[0]
        ledger.append(quote_row(f"Q-{d:%y%m}-{i:03d}", d, rand_spec(), st, calc_quote))
    seq: dict[str, int] = {}
    for r in sorted(ledger, key=lambda r: r["접수일"]):  # 월별 일련번호 다시 매김
        ym = r["접수일"][2:4] + r["접수일"][5:7]
        seq[ym] = seq.get(ym, 0) + 1
        r["견적번호"] = f"Q-{ym}-{seq[ym]:03d}"
    store.write_sheet("견적대장", sorted(ledger, key=lambda r: r["접수일"]))


if __name__ == "__main__":
    p = workbook_path()
    if p.exists():
        if "--force" not in sys.argv:
            print(f"이미 있음: {p.name} (덮어쓰려면 --force)")
            sys.exit(0)
        store.backup("before_sample")
        p.unlink()
    build()
    print(f"만듦: {p}")
