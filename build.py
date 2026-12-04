# 사용: python -I build.py raw/2027-1_1차_수정.xlsx "1차 수정"
#   두 번째 인자는 제목 옆에 붙는 목록 이름(없으면 "1차 목록").
# 엑셀(년도/학기/학년/블록/학점/과목명/대표교사명/공동교사명)을 읽어
# 수정본처럼 머리 위에 '변경 있음'/'신규 추가' 색 범례가 있고 칸에 "D1 → D2"처럼 적혀 있으면
# 바뀐 뒤 값으로 넣고, 타일에 "D1에서 옮김", "3→4학점", "새 과목" 태그를 단다.
# template.html 의 /*DATA*/…/*END*/ 자리에 넣고
#   artifact.html (아티팩트용 조각)  /  index.html (그냥 열어보는 완전한 문서) 를 만든다.
import json, re, sys
from pathlib import Path
import openpyxl

HERE = Path(__file__).resolve().parent
# 과목 수준(100/200/300/400). make_levels.py가 강의계획서와 교과목 리스트로 만든다.
LEVELS = json.loads((HERE / 'levels.json').read_text(encoding='utf-8')) if (HERE / 'levels.json').exists() else {}
src = Path(sys.argv[1])
args = [a for a in sys.argv[2:] if not a.startswith('--')]
label = args[0] if args else '1차 목록'
DUMP = next((a.split('=', 1)[1] for a in sys.argv if a.startswith('--dump=')), None)   # 시험용: 결과 JSON만 쓰고 끝

EXPECT = ('년도', '학기', '학년', '블록', '학점', '과목명', '대표교사명', '공동교사명')

# 괄호 속 메모 → 짧은 태그
NOTE_RULES = [
    (r'([\d,]+)/([A-Z]\d?)\S* 비교하여 수요 많은 (\d)개 블록 개설',
     lambda m: f'{m.group(1)}학년 {m.group(2)} 블록과 ' + ('둘 중 하나만 개설' if m.group(3) == '1' else f'비교해 {m.group(3)}개만 개설')),
    (r'수요 많은 (\d)개 블록 개설', lambda m: f'{m.group(1)}개 블록만 개설'),
    (r'수요조사 후 ([\d,]+)/([A-Z]\d?)\S* 변경될 수 있음', lambda m: f'{m.group(1)}학년 {m.group(2)} 블록으로 바뀔 수 있음'),
    (r'([A-Z]\d?), ([A-Z]\d?), ([A-Z]\d?) 블록 중 수강자 수', lambda m: f'{m.group(1)}, {m.group(2)}, {m.group(3)} 중 1개 블록만 개설'),
    (r'^2022$', lambda m: '2022 교육과정'),
    (r'^가칭$', lambda m: '가칭'),
    (r'기초 수강생만', lambda m: 'R&E 기초 수강생만'),
    (r'추후 (.+?) 수요조사 탈락한 블록에 개설', lambda m: f'{m.group(1)} 안 열리는 블록에 개설'),
]

# 과목 분야 (위에서부터 먼저 맞는 것)
OVERRIDE = {'사회과학 방법론': 'social'}
AREA_RULES = [
    ('foreign',  ['한문', '스페인어', '중국어', '프랑스어']),
    ('info',     ['컴퓨터', '프로그래밍', '인공지능']),
    ('art',      ['체육', '미술', '음악', '스포츠']),
    ('research', ['R&E', '과제연구']),
    ('english',  ['영어', '영문학', '영미', '영국 문학', '미국 문학']),
    ('math',     ['수학', '미적분', '대수', '통계', '기하', '방정식']),
    ('science',  ['과학', '생물', 'Biology', 'Chemistry', 'Physics', '물리', '생명', '화학', '세포',
                  '천문', '전자기', '양자', '분자', '탄소', '은하', '역학']),
    ('social',   ['사회', '한국사', '경제', '역사', '윤리', 'History', '세계사', '미국사', '심리',
                  '철학', '지리', '정치', '유럽사', '동아시아']),
    ('korean',   ['국어', '문학', '희곡', '독서', '언어', '시 이해', '소설', '매체']),
]
DEPTS = {'과학과', '사회과', '수학과', '예술체육과', '국어과', '외국어과', '지도교사'}


def clean(s):
    return re.sub(r'\s+', ' ', str(s or '')).strip()


def split_name(raw):
    name, notes = clean(raw), []
    while True:
        m = re.search(r'\s*\(([^()]*)\)\s*$', name)
        if not m:
            break
        notes.insert(0, m.group(1).strip())
        name = name[:m.start()].strip()
    name = re.sub(r'([가-힣])(I{1,3})$', r'\1 \2', name)  # 미적분I → 미적분 I
    tags = []
    for note in notes:
        for pat, fn in NOTE_RULES:
            m = re.search(pat, note)
            if m:
                tags.append([fn(m), note])
                break
        else:
            print('  ! 모르는 메모, 원문 그대로 둠:', note)
            tags.append([note, note])
    return name, tags


def area_of(name):
    if name in OVERRIDE:
        return OVERRIDE[name]
    for key, words in AREA_RULES:
        if any(w in name for w in words):
            return key
    return None


def people(main, co):
    out = []
    for part in [clean(main)] + [clean(x) for x in clean(co).split(',')]:
        if part:
            out.append(part)
    return out


wb = openpyxl.load_workbook(src, data_only=True)


def fill_key(c):
    f = c.fill
    if f is None or f.fill_type is None:
        return None
    col = f.fgColor
    return (col.type, col.rgb if col.type == 'rgb' else (col.theme if col.type == 'theme' else col.indexed), round(col.tint or 0, 2))


# 시트 고르기: 목록 머리가 있는 시트 중 색 범례(변경 있음/신규 추가/블록 삭제)가 있는 첫 시트,
# 없으면 목록 머리가 있는 첫 시트. 최종 목록 파일은 '최종 목록'(깨끗한 표)과 '1차 목록 (수정됨)'(색 표시) 두 시트라
# 바뀐 곳 태그를 살리려고 뒤쪽을 고른다. 두 시트의 남는 과목은 같다(12/3 확인).
cells = hi = None
for ws in wb.worksheets:
    cs = [row[:8] for row in ws.iter_rows()]
    h = next((i for i, row in enumerate(cs[:10]) if tuple(clean(c.value) for c in row) == EXPECT), None)
    if h is None:
        continue
    marked = any(fill_key(c) and clean(c.value) for row in cs[:h] for c in row)
    if cells is None:
        cells, hi = cs, h
    if marked:
        cells, hi = cs, h
        break
assert cells is not None, '목록 머리(년도, 학기, 학년, 블록…)가 있는 시트가 없음'
legend = {}
for row in cells[:hi]:
    for c in row:
        k, v = fill_key(c), clean(c.value)
        if k and v:
            legend[k] = ('del' if '삭제' in v else 'new' if '신규' in v
                         else 'chg' if ('변경' in v or '수정' in v) else None)

# 처음 받은 1차 목록(기준). 색만 칠해지고 화살표가 없는 '변경 있음' 행이 무엇이 바뀌었는지 알아내는 데 쓴다.
BASE = HERE / 'raw' / '2027-1_1차.xlsx'
base = {}
if BASE.exists():
    for r in list(openpyxl.load_workbook(BASE, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))[1:]:
        if not r or r[5] is None:
            continue
        bn, bt = split_name(r[5])
        base[(tuple(int(x) for x in re.findall(r'\d', str(r[2]))), clean(r[3]), bn)] = (int(r[4]), [x[0] for x in bt], people(r[6], r[7]))


def split_arrow(v):
    v = clean(v)
    if '→' in v:
        a, b = [x.strip() for x in v.split('→', 1)]
        return b, a
    return v, None


data, missing, changes = [], [], []
year = term = None
for row in cells[hi + 1:]:
    if not any(c.value is not None for c in row):
        continue
    vals, olds = [], []
    for c in row:
        v, o = split_arrow(c.value) if isinstance(c.value, str) else (c.value, None)
        vals.append(v); olds.append(o)
    y, t, g, b, c, n, t1, t2 = vals
    year, term = year or y, term or t
    name, tags = split_name(n)
    area = area_of(name)
    if not area:
        missing.append(name)
    status = next((legend.get(fill_key(x)) for x in row if legend.get(fill_key(x))), None)
    chg = []
    if olds[3]:
        chg.append(f'{olds[3]}에서 옮김')
    if olds[4]:
        chg.append(f'{olds[4]}→{c}학점')
    if olds[5]:
        chg.append(f'{split_name(olds[5])[0]}에서 바뀜')
    for i, nm in ((0, '년도'), (1, '학기'), (2, '학년'), (6, '선생님'), (7, '선생님')):
        if olds[i]:
            chg.append(f'{nm} 바뀜')
    grades = [int(x) for x in re.findall(r'\d', str(g))]
    on_name = split_name(olds[5])[0] if olds[5] else None
    if status == 'del':
        chg = ['블록 삭제']
    elif status == 'new':
        chg = ['새 과목']
    elif status == 'chg':
        # 처음 목록에서 이 줄의 옛 모습 찾기
        #  ① 학년 + 블록(지금 또는 옮기기 전) + 과목명이 같은 줄
        #  ② 과목명 화살표가 없으면: 같은 블록, 같은 선생님 → 이름이 같으면 학년만, 다르면 이름이 바뀐 것
        #     (학교 파일은 이름을 화살표 없이 바꾸기도 함: 문학과 해석 → 문학과 문화비평)
        #  ③ 같은 블록, 같은 과목명(선생님이 달라도) → 학년만 바뀐 것
        blocks = [clean(b)] + ([olds[3]] if olds[3] else [])
        ppl, nt, gt = people(t1, t2), [x[0] for x in tags], tuple(grades)
        front, back, key = [], [], None
        for bb in blocks:
            if (gt, bb, name) in base:
                key = (gt, bb, name)
                break
        if key is None and not olds[5]:
            cands = [k for k, v in base.items() if k[1] in blocks and v[2] == ppl]
            key = (next((k for k in cands if k[2] == name), None)
                   or next((k for k in cands if k[0] == gt), None)
                   or (cands[0] if cands else None))
        if key is None and not olds[5]:
            key = next((k for k in base if k[1] in blocks and k[2] == name), None)
        if key is not None:
            if key[2] != name:
                front.append(f'{key[2]}에서 바뀜')
                on_name = key[2]
            if key[0] != gt:
                front.append(f"{','.join(map(str, key[0]))}학년 → {','.join(map(str, grades))}학년")
            oc, ot, op = base[key]
            if oc != int(c) and not olds[4]:
                back.append(f'{oc}→{c}학점')
            if ot != nt:
                back.append('개설 조건 없어짐' if not nt else '개설 조건 추가' if set(ot) < set(nt) else '개설 조건 바뀜')
            if op != ppl and not (olds[6] or olds[7]):
                back.append('선생님 바뀜')
        chg = front + chg + back or ['바뀜']
    if chg:
        changes.append(f'{g}/{clean(b)} {name}: {", ".join(chg)}')
    data.append({
        'g': grades,
        'b': clean(b),
        'c': int(c),
        'n': name,
        't': people(t1, t2),
        'x': tags,
        'a': area or 'research',
        **({'lv': LEVELS[re.sub(r'\s+', '', name)]} if re.sub(r'\s+', '', name) in LEVELS else {}),
        **({'d': chg} if chg else {}),
        **({'del': 1} if status == 'del' else {}),
        **({'on': on_name} if on_name else {}),   # 바뀌기 전 이름 (저장된 선택 다시 잡기용)
        '_st': status,
    })

# 새로 추가된 행인데 같은 과목이 다른 블록에 이미 있으면 '새 과목' 대신 '○○에 추가'
for d in data:
    if d.get('d') == ['새 과목'] and any(o is not d and o['_st'] not in ('new', 'del') and o['n'] == d['n'] and set(o['g']) & set(d['g']) for o in data):
        d['d'] = [f"{d['b']}에 추가"]
        changes.append(f"{d['g']}/{d['b']} {d['n']}: 같은 과목이 다른 블록에 있어 '{d['b']}에 추가'로 표시")

for d in data:
    d.pop('_st', None)

for line in changes:
    print('  바뀐 과목:', line)

if missing:
    print('  ! 분야를 못 정한 과목:', sorted(set(missing)))

import datetime
payload = {'year': year, 'term': term, 'label': label,
           'built': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds'),
           'rows': data,
           'levels': LEVELS,
           # 브라우저에서 새 파일을 올릴 때 같은 비교를 하도록 처음 목록을 함께 싣는다
           'base': [[list(k[0]), k[1], k[2], v[0], v[1], v[2]] for k, v in base.items()]}
if DUMP:
    Path(DUMP).write_text(json.dumps(payload, ensure_ascii=False), encoding='utf-8')
    sys.exit(0)
js = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))

tpl = (HERE / 'template.html').read_text(encoding='utf-8')
page, n = re.subn(r'/\*DATA\*/.*?/\*END\*/', lambda m: '/*DATA*/' + js + '/*END*/', tpl, flags=re.S)
assert n == 1, 'template.html 에 /*DATA*/…/*END*/ 자리가 없음'

(HERE / 'artifact.html').write_text(page, encoding='utf-8')
head = ('<!doctype html>\n<html lang="ko">\n<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">\n')
(HERE / 'index.html').write_text(head + page + '\n</html>\n', encoding='utf-8')

by_grade = {g: sum(1 for d in data if g in d['g']) for g in (1, 2, 3)}
print(f'{len(data)}행  학년별 {by_grade}  분야 {sorted(set(d["a"] for d in data))}')
