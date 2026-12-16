"""기말고사 시간표 엑셀 → data.js

    python -I build.py raw/schedule_1117.xlsx "초안 11/17"

'1학년 시간표', '2학년 시간표'(있으면 '3학년 시간표') 시트만 읽는다. 행정반 명렬표(학생 이름) 시트는 읽지도 싣지도 않는다.
병합된 칸은 왼쪽 위 값으로 채우고, 응시인원/고사장소 칸(J)의 "• 과목-인원 (장소)" 줄에서
과목별 장소와 메모(교무계산기, 연습지 1장)를 뽑는다. 장소를 못 찾은 과목은 경고로 찍는다.
"""
import datetime
import json
import pathlib
import re
import sys
import unicodedata

import openpyxl

ROOT = pathlib.Path(__file__).resolve().parent
YEAR, MONTH = 2026, 12
PERIOD_TIME = {1: '09:00-09:50', 2: '10:10-11:00', 3: '11:20-12:10', 4: '13:40-14:30'}
WD = '월화수목금토일'
ROOM_RE = re.compile(r'회의실|^[A-Z]-?\d{2,3}$|덕고관|혼정실|강당|실$')
CLASS_RE = re.compile(r'행정반\s*\((\d+)\s*반?\s*-\s*(\d+)\s*반\)\s*-\s*\d+')


def nkey(s):
    s = unicodedata.normalize('NFKC', str(s or '')).lower()  # Ⅰ → i, 전각 문자 → 반각
    return re.sub(r'[^0-9a-z가-힣]', '', s)


def clean(v):
    return re.sub(r'[ \t]+', ' ', str(v or '').replace('\r', '')).strip()


def grid_of(ws):
    """병합 칸을 왼쪽 위 값으로 채운 2차원 값 표."""
    g = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value not in (None, ''):
                g[(c.row, c.column)] = c.value
    for rng in ws.merged_cells.ranges:
        v = g.get((rng.min_row, rng.min_col))
        for r in range(rng.min_row, rng.max_row + 1):
            for col in range(rng.min_col, rng.max_col + 1):
                if v is not None:
                    g[(r, col)] = v
    return g


def split_top(s):
    """괄호 밖 쉼표로 나눈다."""
    out, depth, cur = [], 0, ''
    for ch in s:
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        if ch == ',' and depth == 0:
            out.append(cur)
            cur = ''
        else:
            cur += ch
    out.append(cur)
    return [x.strip() for x in out if x.strip()]


def parse_places(text):
    """J칸 → {nkey: {room, notes}}, 행정반별 장소 [(from, to, room, note)]"""
    subj, classes = {}, []
    for line in str(text or '').split('\n'):
        line = line.strip()
        if not line.startswith('•'):
            continue
        line = line.lstrip('•').strip()
        parens = re.findall(r'\(([^()]*)\)', CLASS_RE.sub('', line))
        rooms = [p.strip() for p in parens if ROOM_RE.search(p.strip())]
        room = rooms[-1] if rooms else ''
        m = CLASS_RE.search(line)
        if m:
            notes = [p.strip() for p in parens if p.strip() and p.strip() != room]
            classes.append({'from': int(m.group(1)), 'to': int(m.group(2)), 'room': room, 'notes': notes})
            continue
        chunks = split_top(line)
        last = None
        for i, ch in enumerate(chunks):
            ch = re.sub(r'\((\d{4})\)', r'<\1>', ch)  # 과목명의 (2022) 같은 교육과정 표시는 이름에 둠
            ps = [p.strip() for p in re.findall(r'\(([^()]*)\)', ch)]
            notes = [re.sub(r'교무\s*계산기', '교무계산기', p) for p in ps if p and not ROOM_RE.search(p)]
            name = re.sub(r'\([^()]*\)', '', ch).strip().replace('<', '(').replace('>', ')')
            mm = re.match(r'^(.*?)\s*-\s*(\d+)\s*$', name)
            if not mm:
                # "AP 화학 I-33 (교무계산기), (연습지 1장)"처럼 쉼표 뒤에 메모만 남은 조각은 앞 과목 것
                if not name and last is not None:
                    last['notes'] += [x for x in notes if x not in last['notes']]
                continue
            last = subj[nkey(mm.group(1))] = {'room': room, 'notes': notes, 'n': int(mm.group(2))}
    return subj, classes


def rooms_from_i(text):
    return [r.strip() for r in re.findall(r'([^\s:]+(?:회의실)?)\s*:', str(text or ''))]


def read_sheet(ws, grade, warn):
    g = grid_of(ws)
    head = None
    for r in range(1, 15):
        if '교시' in str(g.get((r, 2), '')):
            head = r
            break
    if not head:
        sys.exit(ws.title + ': 머리줄을 못 찾음')
    exams = []
    for r in range(head + 1, ws.max_row + 1):
        name = clean(g.get((r, 3)))
        if not name:
            continue
        dtxt = clean(g.get((r, 1)))
        m = re.match(r'(\d+)\s*일\s*\(?\s*([월화수목금토일])', dtxt.replace('\n', ''))
        if not m:
            warn.append(f'{grade}학년 {r}행 날짜 못 읽음: {dtxt!r}')
            continue
        day, wd = int(m.group(1)), m.group(2)
        date = datetime.date(YEAR, MONTH, day)
        if WD[date.weekday()] != wd:
            warn.append(f'{grade}학년 {name}: {date} 요일이 {wd}이 아님')
        period = int(str(g.get((r, 2))).strip())
        time = clean(g.get((r, 8))) or PERIOD_TIME[period]
        if time != PERIOD_TIME[period]:
            warn.append(f'{grade}학년 {name}: {period}교시 시간이 {time}')
        subj, classes = parse_places(g.get((r, 10)))
        info = subj.get(nkey(name))
        e = {
            'g': grade, 'd': date.isoformat(), 'p': period, 't': time,
            'n': name, 'k': nkey(name),
            'tc': ', '.join(x.strip() for x in str(g.get((r, 4)) or '').split('\n') if x.strip()),
            'm': clean(g.get((r, 5))).replace(' ', ''),
            'u': clean(g.get((r, 6))),
            'min': clean(g.get((r, 7))),
        }
        if info:
            e['room'] = info['room']
            if info['notes']:
                e['notes'] = info['notes']
        elif classes:
            e['classes'] = classes
        else:
            ir = rooms_from_i(g.get((r, 9)))
            if len(ir) == 1:
                e['room'] = ir[0]
                warn.append(f'{grade}학년 {name}: 고사장소 칸에 이름이 없어 진행교사 칸의 {ir[0]}로 둠')
            else:
                warn.append(f'{grade}학년 {name}: 장소 못 찾음 (진행교사 칸 {ir})')
        if info:
            ir = rooms_from_i(g.get((r, 9)))
            if ir and info['room'] and info['room'] not in ir:
                e['alt'] = ir
                warn.append(f'{grade}학년 {name}: 장소가 고사장소 칸은 {info["room"]}, 진행교사 칸은 {ir}')
        exams.append(e)
    return exams


def main(src, label):
    wb = openpyxl.load_workbook(src, data_only=True)
    warn, exams = [], []
    # 2학기 기말처럼 3학년이 따로 보는 시험은 3학년 시트가 없다. 있는 학년만 싣는다.
    grades = []
    for grade in (1, 2, 3):
        ws = next((w for w in wb.worksheets if f'{grade}학년' in w.title and '시간표' in w.title), None)
        if ws is None:
            continue
        grades.append(grade)
        exams += read_sheet(ws, grade, warn)
    if not grades:
        sys.exit('N학년 시간표 시트가 없음')
    days = sorted({e['d'] for e in exams})
    data = {
        'label': label, 'built': datetime.datetime.now().isoformat(timespec='minutes'),
        'periods': PERIOD_TIME, 'days': days, 'exams': exams,
    }
    js = '// build.py로 만든 파일 (원본: ' + pathlib.Path(src).name + ')\nwindow.EXAM_DATA = ' + \
         json.dumps(data, ensure_ascii=False, separators=(',', ':')) + ';\n'
    (ROOT / 'data.js').write_text(js, encoding='utf-8')
    for g in grades:
        print(f'{g}학년 시험 {sum(e["g"] == g for e in exams)}과목')
    print('날짜', ', '.join(days))
    for w in warn:
        print('경고:', w)


if __name__ == '__main__':
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else '')
