# 과목 수준(100 공통, 200 선택, 300 전문I, 400 전문II) 표 만들기 → levels.json
# 사용: python -I make_levels.py raw/plan_2026_2.xls raw/catalog_courses.js
#   1순위: 학교 강의계획서(.xls, 사실 HTML 표)의 '수준' 칸
#   2순위: 2022 개정 교과목 리스트의 구분(공통/선택/전문Ⅰ/전문Ⅱ). 둘 다 있는 과목 90개 중 87개가 같았다.
# 이름은 공백을 뺀 글자로 맞추고, (2015)/(2022) 표시는 뗀다. 2015판과 2022판이 다르면 2022판을 쓴다.
import json, re, sys
from html.parser import HTMLParser
from pathlib import Path

HERE = Path(__file__).resolve().parent
plan_path, cat_path = Path(sys.argv[1]), Path(sys.argv[2])

NUM = {'100공통': 100, '200선택': 200, '300전문I': 300, '400전문II': 400}
CNUM = {'공통': 100, '선택': 200, '전문Ⅰ': 300, '전문Ⅱ': 400}
# 목록과 교과목 리스트의 이름이 조금 다른 같은 과목
ALIAS = {'중급미시경제': '중급미시경제학'}

norm = lambda s: re.sub(r'\s+', '', s)
strip = lambda s: re.sub(r'\s*\((?:2015|2022)\)\s*', '', s).strip()


class Table(HTMLParser):
    def __init__(self):
        super().__init__(); self.rows = []; self.row = None; self.cell = None
    def handle_starttag(self, t, a):
        if t == 'tr': self.row = []
        elif t in ('td', 'th'): self.cell = ''
    def handle_endtag(self, t):
        if t in ('td', 'th') and self.cell is not None and self.row is not None:
            self.row.append(re.sub(r'\s+', ' ', self.cell).strip()); self.cell = None
        elif t == 'tr' and self.row is not None:
            self.rows.append(self.row); self.row = None
    def handle_data(self, d):
        if self.cell is not None: self.cell += d


t = Table(); t.feed(plan_path.read_text(encoding='utf-8', errors='replace'))
head = next(r for r in t.rows if '강좌명' in r and '수준' in r)
# 머리가 여러 줄이라 데이터 줄의 칸 순서: 순번, 년/학기, 학년, 계열, 강좌명, 영문, 강좌번호, 영역, 수준, …
plan = [r for r in t.rows if len(r) > 16 and r[0].isdigit() and '/' in r[1]]

levels = {}
for r in plan:
    name, lv = r[4], r[8]
    if lv not in NUM:
        continue
    k = norm(strip(name)); old = '(2015)' in name
    if k in levels and levels[k][1] == 'plan' and old and not levels[k][2]:
        continue
    levels[k] = (NUM[lv], 'plan', old)

src = cat_path.read_text(encoding='utf-8')
for c in json.loads(src[src.index('['):src.rindex(']') + 1]):
    k = norm(strip(c['name']))
    if c['level'] in CNUM and k not in levels:
        levels[k] = (CNUM[c['level']], 'catalog', False)

for a, b in ALIAS.items():
    if a not in levels and b in levels:
        levels[a] = (levels[b][0], levels[b][1] + '-alias', False)

out = {k: v[0] for k, v in sorted(levels.items())}
(HERE / 'levels.json').write_text(json.dumps(out, ensure_ascii=False, indent=0), encoding='utf-8')
print(len(out), 'courses', sum(1 for v in levels.values() if v[1] == 'plan'), 'from plan')
