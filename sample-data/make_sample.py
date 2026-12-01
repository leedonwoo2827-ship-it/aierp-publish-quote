"""가상 샘플 데이터 (공개용). 실제 업체 단가·견적은 들어 있지 않다.

python sample-data/make_sample.py          # 없을 때만 만든다
python sample-data/make_sample.py --force  # 덮어쓴다 (기존 파일은 백업)

만드는 것
- 단가표: 가상 단가 (실제 견적 구조와 같은 코드, 숫자는 지어냄)
- 과거견적·견적항목: 가상 단가표로 계산한 견적에 ±4% 흔들림을 준 '업체 견적' 36건
  → 화면에서 '② 단가 학습'을 누르면 이 데이터로 단가표를 다시 뽑아 보는 연습을 할 수 있다
- 원가분석: 가상 5권 세트 (정가 입력 예시)
- 견적대장: 가견적 몇 건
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

random.seed(11)

PARAMS = {  # 가상 값
    "CTP.판": 9000, "인쇄.표지": 6500,
    "인쇄.46배판.1도": 6500, "인쇄.46배판.2도": 4500, "인쇄.단행본.1도": 5500, "인쇄.단행본.2도": 5000,
    "본문지류.70 미색모조": 55000, "본문지류.80 백색모조": 60000, "본문지류.80 미색모조": 66000,
    "본문지류.천부당연.46배판": 1.03, "본문지류.대당여분.46배판": 0.26,
    "본문지류.천부당연.단행본": 1.05, "본문지류.대당여분.단행본": 0.24,
    "표지지류.250 A/T": 135000, "표지지류.천부당연": 0.86, "표지지류.기본연": 0.09,
    "코팅.유광": 75000, "코팅.무광": 80000, "코팅.엠보": 130000, "후가공.에폭시": 130,
    "제본.무선.쪽당": 0.72, "제본.무선.기본": 60, "제본.무선날개.쪽당": 0.62, "제본.무선날개.기본": 150, "제본.최소": 260000,
    "편집.본문디자인.46배판": 3200, "편집.본문디자인.단행본": 3600,
    "편집.표지패키지.전체": 480000, "편집.표지패키지.기본": 270000,
    "물류.기본": 110000, "물류.소량": 65000,
    "소량.기준부수": 300, "소량.인쇄.기본": 1900, "소량.인쇄.백부당": 200,
    "소량.지류.천부당연": 1.1, "소량.지류.대당여분": 0.06, "소량.제본.연당": 21000,
    "표지.판수.단면": 4, "표지.판수.양면": 8, "표지.연당부수": 1500, "연당부수.46배판": 1000, "연당부수.단행본": 500,
}
TITLES = [("전산회계 1급", 416), ("세무회계 2급", 368), ("컴퓨터활용능력 1급 필기", 512), ("사회조사분석사 2급", 448),
          ("직업상담사 2급", 592), ("정보처리기사 필기", 640), ("물류관리사", 560), ("한국사능력검정 심화", 384),
          ("공인중개사 1차", 704), ("ITQ 엑셀", 256), ("경영 기초 이론", 304), ("교육학 개론", 288)]
PAPERS = ["70 미색모조", "80 백색모조", "80 미색모조"]


def build() -> None:
    from domain.model import calc_lines, summarize

    store.write_sheet("단가표", [{"코드": k, "구분": k.split(".")[0], "값": v, "설명": "(가상 샘플 값)"} for k, v in sorted(PARAMS.items())])

    today = dt.date.today()
    past, items, n = [], [], 0
    for title, pages in TITLES:
        d = today - dt.timedelta(days=random.randint(20, 260))
        edition = random.choice(["신간", "신간", "재쇄"])
        spec = dict(fmt="46배판", colors=random.choice([1, 1, 2]), paper=random.choice(PAPERS),
                    binding=random.choice(["무선", "무선날개"]), cover_sides=random.choice(["단면", "양면"]),
                    coating=random.choice(["유광", "무광", "엠보"]), epoxy=random.random() < 0.2,
                    edition=edition, package=random.choice(["전체", "기본"]) if edition == "신간" else "없음")
        for copies in sorted(random.sample([200, 400, 500, 800, 900, 1000, 1200, 1500, 2000, 3000], 3)):
            n += 1
            qid = f"P-{d:%y%m}-{n:03d}"
            rows = []
            for l in calc_lines(PARAMS, pages=pages, copies=copies, **spec):
                amt = round(l["금액"] * random.uniform(0.96, 1.04), -2)  # 업체 견적의 들쭉날쭉
                rows.append({"견적번호": qid, **l, "금액": amt})
            items += rows
            total = sum(r["금액"] for r in rows)
            past.append({"견적번호": qid, "견적일": d.isoformat(), "제목": title, "판형": "46배판", "원판형": "4*6배판",
                         "쪽수": pages, "도수": spec["colors"], "부수": copies, "지류": spec["paper"], "제본": spec["binding"],
                         "표지": spec["cover_sides"], "코팅": spec["coating"], "에폭시": "예" if spec["epoxy"] else "",
                         "편집": spec["edition"], "표지패키지": spec["package"], "총계": total,
                         "부당단가": round(total / copies), "출처": "(가상 샘플)", "시트": ""})
    store.write_sheet("과거견적", past)
    store.write_sheet("견적항목", items)

    books = [("경영학", 384, 24000), ("회계학개론", 272, 20000), ("기업진단론", 192, 17000),
             ("조사방법론", 312, 22000), ("관계법령", 576, 28000)]
    store.write_sheet("원가분석", [{"번호": i, "세트": "자격시험 1차 세트", "도서": t, "쪽수": p, "정가": price,
                                   "판형": "46배판", "도수": 1, "제본": "무선", "표지": "단면", "편집": "신간",
                                   "표지패키지": "기본", "비고": "(가상)"} for i, (t, p, price) in enumerate(books, start=1)])

    ledger = []
    for i, (title, pages) in enumerate(random.sample(TITLES, 6), start=1):
        d = today - dt.timedelta(days=random.randint(0, 25))
        copies = random.choice([400, 800, 900, 1000, 1500])
        lines = calc_lines(PARAMS, fmt="46배판", pages=pages, colors=1, copies=copies, paper=PAPERS[0], binding="무선",
                           cover_sides="단면", coating="유광", epoxy=False, edition="신간", package="기본")
        t = summarize(lines)["총계"]
        ledger.append({"견적번호": "", "접수일": d.isoformat(), "요청": "(가상) 수험서팀", "제목": title,
                       "판형": "46배판", "쪽수": pages, "도수": 1, "부수": copies, "지류": PAPERS[0], "제본": "무선",
                       "표지": "단면", "코팅": "유광", "편집": "신간", "표지패키지": "기본", "총계": t,
                       "부가세": round(t * 0.1), "부당단가": round(t / copies),
                       "상태": random.choice(["가견적", "가견적", "최종견적", "기안완료"]), "비고": ""})
    seq: dict[str, int] = {}
    for r in sorted(ledger, key=lambda r: r["접수일"]):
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
