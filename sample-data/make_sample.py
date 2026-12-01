"""가정 데이터로 data/<workbook> 를 만든다. 솔루션마다 이 파일을 바꾼다.

python sample-data/make_sample.py          # 없을 때만 만든다
python sample-data/make_sample.py --force  # 덮어쓴다 (기존 파일은 백업)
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

random.seed(7)


def build() -> None:
    today = dt.date.today()
    people = ["김가온", "이나래", "박다솜", "최라온", "정마루"]
    owners = ["한별", "서윤"]
    items = ["모니터 교체", "프린터 토너", "공용폴더 권한", "회의실 예약 오류", "노트북 지급", "VPN 접속 안 됨"]
    rows = []
    for i in range(1, 19):
        d = today - dt.timedelta(days=random.randint(0, 40))
        st = random.choices(["접수", "처리중", "완료", "보류"], [3, 3, 6, 1])[0]
        rows.append({"번호": f"R-{d:%y%m}-{i:03d}", "접수일": d.isoformat(), "요청자": random.choice(people),
                     "내용": random.choice(items), "담당자": random.choice(owners), "상태": st})
    store.write_sheet("요청대장", sorted(rows, key=lambda r: r["접수일"]))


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
