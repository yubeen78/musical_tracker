"""
관극일지 — Streamlit 버전

웹 버전: index.html 이 stlite(브라우저 안의 파이썬, Pyodide)로 이 파일을 실행.
         엑셀과 설정은 브라우저의 IndexedDB 에 붙은 /data 폴더에 저장 (설치 없음, 서버로 안 올라감)
로컬 실행: streamlit run app.py  (같은 폴더의 My_Musicals.xlsx 를 읽고 씀)
"""
import io
import os
import sys
import re
import html
import glob
import shutil
import calendar
import datetime
import threading
import itertools
from collections import Counter, defaultdict
from copy import copy
from types import SimpleNamespace
from contextlib import contextmanager

import pandas as pd
import altair as alt
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook

# ──────────────────────────────────────────────
# 설정
# ──────────────────────────────────────────────
IN_BROWSER = sys.platform == "emscripten"          # stlite 로 브라우저에서 돌 때
APP_DIR = os.path.dirname(os.path.abspath(__file__))
# test.html 은 data_dir.txt 로 다른 저장 폴더(/data_test)를 알려 줌 → 진짜 기록과 섞이지 않음
_DATA_DIR_FILE = os.path.join(APP_DIR, "data_dir.txt")
TEST_MODE = IN_BROWSER and os.path.exists(_DATA_DIR_FILE)
if IN_BROWSER:
    BASE_DIR = open(_DATA_DIR_FILE, encoding="utf-8").read().strip() if TEST_MODE else "/data"
else:
    BASE_DIR = APP_DIR
APP_NAME = "관극일지 테스트" if TEST_MODE else "관극일지"
ACCENT_KEY = "kg_accent_test" if TEST_MODE else "kg_accent"   # 포인트 색도 따로
BACKUP_PATH = os.path.join(BASE_DIR, "My_Musicals_backup.xlsx")   # 앱을 켤 때의 상태 (하나만 유지)
COLUMNS = ['뮤지컬 제목', '출연 배우', '관람 날짜', '관람 자리', '극장', '할인', '가격', '이벤트', '메모', '관람', '입금 마감',
           '공연 시간', '양도 금액', '별점', '감상']
MISSED = '미관람'   # '관람' 칸에 이 값이 있으면 통계에서 빼고 금액에만 포함
UNDECIDED = '미정'  # 아직 표를 안 잡은 공연 → 통계·지출 모두 빼고 따로 보여 줌 (날짜를 비워도 됨)
DATE_COL, PRICE_COL, STATUS_COL, DUE_COL, TIME_COL, RESALE_COL, RATING_COL, REVIEW_COL = 3, 7, 10, 11, 12, 13, 14, 15
PLANS = {'dated': None, 'wish': None, 'seen': None}   # 미정 기록 (main 에서 채움): 날짜 있는 것 / 날짜도 미정인 것

# 띄어쓰기가 들어 있지만 '극장 이름' 하나로 읽어야 하는 곳 (관 이름과 나누지 않음)
MULTI_WORD_THEATERS = ['SA HALL', '소극장 산울림', 'et theatre']

ACCENT = "#B5485D"          # 설정의 '포인트 색'으로 바뀜 (main 에서 다시 정함)
WEEKDAYS = ['월', '화', '수', '목', '금', '토', '일']

# ── 설정 (폴더의 settings.json 에 저장 → 앱을 껐다 켜도 유지)
SETTINGS_PATH = os.path.join(BASE_DIR, "settings.json")
ACCENTS = {'로즈': '#B5485D', '라벤더': '#7A5BB5', '네이비': '#2F5D8A', '그린': '#2E7D5B', '코랄': '#D9654B', '차콜': '#4A4A4A'}
FONTS = {'작게': '14px', '보통': '16px', '크게': '18px', '아주 크게': '20px'}
# 서체 조합: (제목 서체, 본문 서체, 구글 폰트 주소). 인터넷이 안 되면 자동으로 시스템 글꼴로 보임
TYPEFACES = {
    '프로그램북': ('Hahmlet', 'IBM Plex Sans KR',
              'https://fonts.googleapis.com/css2?family=Hahmlet:wght@400;600;700;800'
              '&family=IBM+Plex+Sans+KR:wght@400;500;600;700&display=swap'),
    '고운': ('Gowun Batang', 'Gowun Dodum',
           'https://fonts.googleapis.com/css2?family=Gowun+Batang:wght@400;700&family=Gowun+Dodum&display=swap'),
    '기본': ('', '', ''),
}
HOME_SECTIONS = {'rate': '별점을 기다리는 공연', 'undecided': '미정 공연', 'years': '연도별과 최근 관람',
                 'top': '많이 본 작품과 배우, 극장'}
DEFAULTS = {'hide_money': False, 'start_page': "홈", 'font': '보통', 'typeface': '프로그램북', 'home_layout': '타임라인', 'accent': '로즈', 'due_days': 14,
            'week_start': '월', 'top_n': 10, 'last_export': '', 'recap_hide': '', 'excel_name': '', 'excel_since': '',

            'open': {'due': True, 'upcoming': False, 'onthisday': True, 'years': False, 'top': True,
                     'rate': True, 'undecided': True},
            'cols': {}}                                  # 표마다 열 순서·숨긴 열 {'rec_all': {'order': [...], 'hide': [...]}}
CFG = {}


def load_settings():
    import json
    cfg = {k: (dict(v) if isinstance(v, dict) else v) for k, v in DEFAULTS.items()}
    try:
        with open(SETTINGS_PATH, encoding='utf-8') as f:
            saved = json.load(f)
        for k, v in saved.items():
            if k == 'open' and isinstance(v, dict):
                cfg['open'].update(v)
            elif k in cfg:
                cfg[k] = v
    except (OSError, ValueError):
        pass
    return cfg


def save_settings(cfg):
    import json
    try:
        with open(SETTINGS_PATH, 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def hide_money():
    """지출 가리기 — 단, 기록 탭에서는 가격을 보고 고쳐야 하니 항상 보여 줌"""
    if st.session_state.get('page') == "기록":
        return False
    return bool(CFG.get('hide_money'))


CHART_FONT = {'작게': 11, '보통': 12, '크게': 14, '아주 크게': 16}


def typeface():
    head, body, url = TYPEFACES.get(CFG.get('typeface'), TYPEFACES['프로그램북'])
    return head, body, url


def chart_font():
    return typeface()[1] or 'sans-serif'


def chart_fs():
    return CHART_FONT.get(CFG.get('font'), 12)


def tint(hex_color, amount):
    """포인트 색을 흰색과 섞은 연한 색 (amount 0 = 그대로, 1 = 흰색)"""
    h = hex_color.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return '#%02x%02x%02x' % tuple(int(c + (255 - c) * amount) for c in (r, g, b))
PAGES = ["홈", "달력", "통계", "탐색", "기록"]
EXPLORE = ["작품", "배우", "극장"]


def find_excel():
    exact = os.path.join(BASE_DIR, "My_Musicals.xlsx")
    if IN_BROWSER or os.path.exists(exact):
        return exact
    candidates = [f for f in glob.glob(os.path.join(BASE_DIR, "*.xlsx"))
                  if "musical" in os.path.basename(f).lower()
                  and "backup" not in os.path.basename(f).lower()
                  and not os.path.basename(f).startswith("~$")]
    return max(candidates, key=os.path.getmtime) if candidates else exact


EXCEL_PATH = find_excel()


# ──────────────────────────────────────────────
# 데이터 읽기
# ──────────────────────────────────────────────
def parse_date(value):
    if value is None or value == '':
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    text = str(value).strip().replace('.', '-').replace('/', '-')
    try:
        return datetime.datetime.strptime(text[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


TIME_RE = re.compile(r'(오전|오후|낮|밤|저녁)?\s*(\d{1,2})\s*(?:[:시]\s*(\d{1,2}|반)?\s*분?)?')


def parse_time(v):
    """공연 시간 → 'HH:MM'. 엑셀 시간 칸, '19:30', '7시 반', '오후 2시' 모두 읽음. 못 읽으면 적힌 글자 그대로"""
    if v is None or v == '' or (isinstance(v, float) and pd.isna(v)):
        return ''
    if isinstance(v, datetime.datetime):
        v = v.time()
    if isinstance(v, datetime.time):
        return f"{v.hour:02d}:{v.minute:02d}"
    if isinstance(v, (int, float)) and 0 <= v < 1:        # 엑셀이 시간을 하루의 비율로 준 경우
        m = round(v * 24 * 60)
        return f"{m // 60:02d}:{m % 60:02d}"
    text = str(v).strip()
    m = TIME_RE.fullmatch(text)
    if not m:
        return text
    ampm, h, mm = m.group(1), int(m.group(2)), m.group(3)
    mm = 30 if mm == '반' else int(mm or 0)
    if ampm in ('오후', '밤', '저녁') and h < 12:
        h += 12
    elif ampm in (None, '낮') and 1 <= h <= 9 and ('시' in text or ampm):   # '7시', '낮 2시' → 오후 (공연은 10시 전엔 없음)
        h += 12
    return f"{h:02d}:{mm:02d}" if h < 24 and mm < 60 else text


def parse_rating(v):
    """별점 0.5~5 (소수 한 자리까지, 4.7 도 됨). 엑셀에 '★★★★' 처럼 적어도 읽음. 없거나 범위 밖이면 None"""
    if v is None or v == '' or (isinstance(v, float) and pd.isna(v)):
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    text = str(v).strip()
    if '★' in text:
        n = text.count('★') + (0.5 if '½' in text else 0)
    else:
        try:
            n = float(text.replace('점', ''))
        except ValueError:
            return None
    return round(n, 1) if 0.5 <= n <= 5 else None


def stars(n):
    """표·글 안의 별점: '★ 4.5'"""
    return '' if n is None or pd.isna(n) else f"★ {float(n):g}"


def parse_price(v):
    """48200 / '₩48,200' / '48,200원' → 48200, 비었거나 숫자가 없으면 None"""
    if v is None or v == '' or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    digits = ''.join(ch for ch in str(v) if ch.isdigit())
    return int(digits) if digits else None


def man_won(v):
    """좁은 숫자 칸용: 1,715,200 → 171.5만원"""
    v = int(v or 0)
    return f"{v / 10000:,.1f}만원".replace(".0만", "만") if v >= 10000 else won(v)


def won(v):
    return '' if v is None or pd.isna(v) else f"₩{int(v):,}"


CAST_TAG_RE = re.compile(r'^(.*?)\s*[(（]\s*([^()（）]+?)\s*[)）]\s*$')


def cast_tokens(cast_str):
    """출연 배우 칸을 쉼표로 나눈 그대로 (괄호 배역 표시 포함). 엑셀에 다시 쓸 때 씀"""
    return [a.strip() for a in str(cast_str or '').split(',') if a.strip()]


def _untag(tok):
    m = CAST_TAG_RE.match(tok)
    return (m.group(1).strip(), m.group(2).strip()) if m and m.group(1).strip() else (tok, None)


def split_cast(cast_str):
    """배우 이름만. '김이후(싱클레어)' 처럼 괄호로 적은 배역은 떼어 냄"""
    return list(dict.fromkeys(_untag(t)[0] for t in cast_tokens(cast_str)))


def cast_tags(cast_str):
    """괄호로 적은 이 회차 배역 {배우: 배역} — 캐릭터 프리 작품에서 순서로 헷갈릴 때만 적으면 됨"""
    return {n: r for n, r in map(_untag, cast_tokens(cast_str)) if r}


def assign_roles(cast, tags, casting):
    """한 회차의 {배역: 배우}. casting = [(배역, [그 배역을 하는 배우…])], 한 배우가 여러 배역에 있어도 됨(캐릭터 프리)
    ① 괄호로 적은 배역 → ② 남은 배역 중 한 곳에만 들어갈 수 있는 배우 → ③ 그래도 남으면 출연 배우 칸에 적은 순서대로"""
    roles = [r for r, _ in casting]
    pool = {r: set(a) for r, a in casting}
    out = dict.fromkeys(roles)
    left = list(cast)
    for a, r in (tags or {}).items():
        if r in out and out[r] is None and a in left:
            out[r] = a
            left.remove(a)
    changed = True
    while changed:
        changed = False
        for a in list(left):
            cand = [r for r in roles if out[r] is None and a in pool[r]]
            if len(cand) == 1:
                out[cand[0]] = a
                left.remove(a)
                changed = True
    for r in roles:
        if out[r] is None:
            a = next((x for x in left if x in pool[r]), None)
            if a:
                out[r] = a
                left.remove(a)
    return out


def split_theater(theater_str):
    """'드림아트센터 3관' → ('드림아트센터', '3관')"""
    theater_str = (theater_str or '').strip()
    for name in MULTI_WORD_THEATERS:
        if theater_str == name or theater_str.startswith(name + ' '):
            return name, theater_str[len(name):].strip() or "전체"
    tokens = theater_str.split()
    if not tokens:
        return "", ""
    if len(tokens) == 1:
        return tokens[0], "전체"
    return tokens[0], " ".join(tokens[1:])


DUE_RE = re.compile(r'(\d{4}-\d{2}-\d{2})(?:\s+(\d{1,2}:\d{2}))?')


def parse_due(text):
    """'2026-12-02 23:59' (예전 형식 '입금 2026-12-02 23:59, 취소 …' 도 읽음) → 입금 마감 datetime"""
    text = str(text or '')
    if '입금' in text:
        text = text[text.index('입금'):]
    m = DUE_RE.search(text)
    if not m:
        return None
    try:
        return datetime.datetime.strptime(f"{m.group(1)} {m.group(2) or '23:59'}", "%Y-%m-%d %H:%M")
    except ValueError:
        return None


def format_due(pay=None):
    return f"{pay:%Y-%m-%d %H:%M}" if pay else ''


def original_price(memo):
    """메모의 '원가 25,000원' → 25000 (나눔·초대 관람의 아낀 금액)"""
    m = re.search(r'원가\s*([\d,]+)', str(memo or ''))
    return parse_price(m.group(1)) if m else None


@st.cache_data(show_spinner=False)
def load_data(path, mtime):
    """mtime 이 바뀌면(엑셀이 수정되면) 다시 읽음"""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else '' for h in next(rows)]
    records, wish, skipped = [], [], 0
    for excel_row, row in enumerate(rows, start=2):
        if row is None or all(v in (None, '') for v in row):
            continue
        raw = dict(zip(header, row))
        get = lambda c: '' if raw.get(c) is None else str(raw.get(c)).strip()
        date = parse_date(raw.get('관람 날짜'))
        undecided = get('관람') == UNDECIDED
        if date is None and not undecided:
            skipped += 1
            continue
        theater = get('극장')
        t_name, hall = split_theater(theater)
        (records if date else wish).append({
            '날짜': date, '제목': get('뮤지컬 제목'), '배우': ", ".join(cast_tokens(get('출연 배우'))),
            '자리': get('관람 자리'), '극장': theater, '극장명': t_name, '관': hall,
            '할인': get('할인'), '가격': parse_price(raw.get('가격')), '이벤트': get('이벤트'),
            '메모': get('메모'), '미관람': get('관람') == MISSED, '마감': format_due(parse_due(get('입금 마감') or get('마감'))), '행': excel_row,
            '시간': parse_time(raw.get('공연 시간')), '양도': parse_price(raw.get('양도 금액')), '미정': undecided,
            '별점': parse_rating(raw.get('별점')), '감상': get('감상'),
        })
    wb.close()
    cols = ['날짜', '제목', '배우', '자리', '극장', '극장명', '관', '할인', '가격', '이벤트', '메모', '미관람', '마감', '행',
            '시간', '양도', '미정', '별점', '감상']
    wish = pd.DataFrame(wish, columns=cols)
    wish['배우목록'] = wish['배우'].map(split_cast)
    wish['배역지정'] = wish['배우'].map(cast_tags)
    wish['가격'] = wish['가격'].astype('Int64')
    df = pd.DataFrame(records, columns=cols)
    if df.empty:
        return df.assign(연도=[], 월=[], 배우목록=[], 배역지정=[]), skipped, wish
    df = df.sort_values('날짜', kind='stable').reset_index(drop=True)
    df['가격'] = df['가격'].astype('Int64')
    df['연도'] = df['날짜'].map(lambda d: d.year)
    df['월'] = df['날짜'].map(lambda d: d.month)
    df['배우목록'] = df['배우'].map(split_cast)
    df['배역지정'] = df['배우'].map(cast_tags)
    df['양도'] = df['양도'].astype('Int64')
    df['별점'] = pd.to_numeric(df['별점'], errors='coerce')
    return df, skipped, wish


# ──────────────────────────────────────────────
# 엑셀 쓰기 (저장할 때마다 backups 폴더에 백업)
# ──────────────────────────────────────────────
@st.cache_resource(show_spinner=False)
def startup_backup(path):
    """앱을 켤 때 딱 한 번, 그때의 엑셀을 백업 파일 하나에 덮어씀 (수정은 원본에 바로 저장)"""
    try:
        shutil.copyfile(path, BACKUP_PATH)
        return datetime.datetime.now()
    except OSError:
        return None


# ──────────────────────────────────────────────
# 시즌 · 배역 (엑셀 '시즌' 시트에 저장, 앱의 작품 화면에서 편집)
#   한 줄 = 작품 + 시즌 시작일 + (배역 / 캐스팅) 또는 (처리: 나누기 / 합치기)
#   시즌은 자동 규칙(극장이 바뀌거나 SEASON_GAP 일 넘게 비면 새 시즌)에 '나누기'를 더하고 '합치기'를 뺀 것
# ──────────────────────────────────────────────
SEASON_SHEET = "시즌"
SEASON_GAP = 120
SEASON_COLS = ['작품', '시즌 시작일', '배역 (출연 배우 칸에 적는 순서대로)', '메모', '처리', '캐스팅']
SEASON_ROWS = []          # 시즌 시트 내용 (main 에서 채움)


def _season_ws(wb):
    """시즌 시트를 가져오거나 만들고, 빠진 머리글을 채움 → (ws, {머리글: 열 번호})"""
    if SEASON_SHEET in wb.sheetnames:
        ws = wb[SEASON_SHEET]
    else:
        ws = wb.create_sheet(SEASON_SHEET)
        ws.freeze_panes = "A2"
        for col, w in zip("ABCDEF", (22, 14, 34, 24, 10, 60)):
            ws.column_dimensions[col].width = w
    main = wb.worksheets[0]
    have = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    for name in SEASON_COLS:
        if name not in have:
            c = max(have.values(), default=0) + 1
            ws.cell(1, c, name)._style = copy(main.cell(1, 1)._style)
            have[name] = c
    return ws, have


@st.cache_resource(show_spinner=False)
def ensure_season_sheet(path):
    """엑셀에 '시즌' 시트가 없으면 머리글만 있는 빈 시트를 한 번 만들어 둠"""
    try:
        wb = load_workbook(path)
        if SEASON_SHEET in wb.sheetnames:
            return True
        _season_ws(wb)
        wb.save(path)
        return True
    except (OSError, PermissionError, ValueError):
        return False


def parse_casting(text):
    """'제영: 이한별, 김이후' 같은 줄들 → [(배역, [배우…])]. 줄마다 첫 단어가 배역"""
    out = []
    for line in str(text or '').splitlines():
        if re.match(r"\s*[\[【<《]", line) or re.search(r"캐스팅|공지|안내|스케줄|일정|회차|공연명", line):
            continue                                      # 제목·안내 줄은 건너뜀
        line = re.sub(r"[\[\]【】()（）<>《》'\"]", " ", line)
        line = re.sub(r"[:：\-–—|/,·ㆍ・=]", " ", line)
        toks = [t for t in line.split() if t not in ('역', '役')]
        if len(toks) >= 2:
            role = re.sub(r"역$", "", toks[0]) or toks[0]
            out.append((role, list(dict.fromkeys(toks[1:]))))
    return out


def format_casting(casting):
    return "\n".join(f"{role}: {', '.join(actors)}" for role, actors in casting)


@st.cache_data(show_spinner=False)
def load_season_sheet(path, mtime):
    """[{title, start, roles, op, casting}]"""
    out = []
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
        if SEASON_SHEET in wb.sheetnames:
            rows = wb[SEASON_SHEET].iter_rows(values_only=True)
            header = [str(h).strip() if h else '' for h in next(rows, [])]
            idx = {name: header.index(name) for name in SEASON_COLS if name in header}
            for row in rows:
                get = lambda name: row[idx[name]] if name in idx and idx[name] < len(row) else None
                if not row or not get('작품'):
                    continue
                start = parse_date(get('시즌 시작일')) if get('시즌 시작일') not in (None, '') else None
                casting = parse_casting(get('캐스팅'))
                roles = cast_tokens(str(get(SEASON_COLS[2]))) if get(SEASON_COLS[2]) else [r for r, _ in casting]
                out.append(dict(title=str(get('작품')).strip(), start=start, roles=roles,
                                op=str(get('처리') or '').strip(), casting=casting))
        wb.close()
    except (OSError, ValueError, StopIteration):
        pass
    return out


def assign_seasons(df, sheet):
    """'시즌시작'(그 시즌 첫 기록 날짜)·'시즌'(이름) 열을 붙임"""
    if df.empty:
        return df.assign(시즌시작=[], 시즌=[])
    splits = {(x['title'], x['start']) for x in sheet if x['op'] == '나누기' and x['start']}
    merges = {(x['title'], x['start']) for x in sheet if x['op'] == '합치기' and x['start']}
    starts, state, first_theater = {}, {}, {}      # state[작품] = (직전 날짜, 직전 극장, 지금 시즌 시작일)
    d = df.sort_values(['날짜', '행'], kind='stable')
    for title, day, th, row in zip(d['제목'].tolist(), d['날짜'].tolist(), d['극장'].tolist(), d['행'].tolist()):
        prev_d, prev_t, cur = state.get(title, (None, None, None))
        theater = th or prev_t
        auto = cur is not None and ((theater and prev_t and theater != prev_t) or (day - prev_d).days > SEASON_GAP)
        if cur is None or (title, day) in splits or (auto and (title, day) not in merges):
            if cur is None or day != cur:
                cur = day
        state[title] = (day, theater, cur)
        starts[row] = cur
        if th and (title, cur) not in first_theater:
            first_theater[(title, cur)] = th
    df = df.copy()
    df['시즌시작'] = df['행'].map(starts)
    df['시즌'] = [f"{s:%Y.%m}" + (f" {first_theater[(t, s)]}" if (t, s) in first_theater else "")
                 for t, s in zip(df['제목'], df['시즌시작'])]
    return df


def season_info(title, start):
    """그 시즌의 (배역 이름들, 캐스팅[(배역, [배우])]) — 시즌 날짜가 맞는 줄 → 날짜 없는 줄 순"""
    rows = [x for x in SEASON_ROWS if x['title'] == title and not x['op'] and (x['roles'] or x['casting'])]
    hit = next((x for x in rows if x['start'] == start), None) or next((x for x in rows if x['start'] is None), None)
    return (hit['roles'], hit['casting']) if hit else ([], [])


def season_roles(_sheet, title, start):
    return season_info(title, start)[0]


def derived_casting(g, roles):
    """기록에서 자리(적은 순서)별 배우를 모아 [(배역 또는 'N번째', [배우…])]"""
    casts = [list(c) for c in g['배우목록'] if c]
    if not casts:
        return []
    width = Counter(len(c) for c in casts).most_common(1)[0][0]
    pos = defaultdict(Counter)
    for c in casts:
        if len(c) == width:
            for i, a in enumerate(c):
                pos[a][i] += 1
    home = {a: cnt.most_common(1)[0][0] for a, cnt in pos.items()}      # 배우마다 가장 많이 적힌 자리
    out = []
    for i in range(width):        # 가장 많이 적힌 자리 + 두 번 이상 적힌 다른 자리(캐릭터 프리). 한 번뿐이면 잘못 적은 걸로 봄
        actors = sorted((a for a in home if home[a] == i or pos[a][i] >= 2), key=lambda a: -pos[a][i])
        name = roles[i] if i < len(roles) else f"{i + 1}번째"
        out.append((name, actors))
    return out


def order_issues(df):
    """같은 시즌 안에서 배우가 다른 자리(순서)에 적힌 기록 → [(행, 날짜, 제목, 배우, 이 기록의 자리, 보통 자리)]
    캐스팅을 등록한 시즌은 순서가 상관없으니 건너뜀"""
    out = []
    for (title, start), g in df.groupby(['제목', '시즌시작']):
        if season_info(title, start)[1]:
            continue
        casts = [(r.행, r.날짜, list(r.배우목록)) for r in g.itertuples() if r.배우목록 and not r.배역지정]
        if len(casts) < 2:
            continue
        width = Counter(len(c) for _, _, c in casts).most_common(1)[0][0]
        pos = defaultdict(Counter)
        for _, _, c in casts:
            if len(c) == width:
                for i, a in enumerate(c):
                    pos[a][i] += 1
        for row, d, c in casts:
            if len(c) != width:
                continue
            for i, a in enumerate(c):
                usual, n = pos[a].most_common(1)[0]
                if usual != i and n > pos[a][i] and pos[a][i] < 2:
                    out.append((row, d, title, a, i + 1, usual + 1))
    return sorted(out, key=lambda x: x[1], reverse=True)


def edit_season_sheet(fn):
    """시즌 시트를 열어 fn(ws, cols) 로 고치고 저장"""
    wb = load_workbook(EXCEL_PATH)
    ws, cols = _season_ws(wb)
    fn(ws, cols)
    wb.save(EXCEL_PATH)


def _season_rows(ws, cols, title, start=None, op=None):
    """조건에 맞는 행 번호들"""
    out = []
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, cols['작품']).value or '').strip() != title:
            continue
        d = parse_date(ws.cell(r, cols['시즌 시작일']).value) if ws.cell(r, cols['시즌 시작일']).value else None
        o = str(ws.cell(r, cols['처리']).value or '').strip()
        if (start is None or d == start) and (op is None or o == op):
            out.append(r)
    return out


def _put_date(cell, d):
    cell.value = d
    cell.number_format = 'yyyy-mm-dd'


def sheet_save_casting(title, start, casting):
    def fn(ws, cols):
        rows = _season_rows(ws, cols, title, start, '')
        r = rows[0] if rows else ws.max_row + 1
        ws.cell(r, cols['작품'], title)
        _put_date(ws.cell(r, cols['시즌 시작일']), start)
        ws.cell(r, cols[SEASON_COLS[2]], ", ".join(role for role, _ in casting))
        ws.cell(r, cols['캐스팅'], format_casting(casting))
    edit_season_sheet(fn)


def sheet_split(title, date):
    def fn(ws, cols):
        undo = _season_rows(ws, cols, title, date, '합치기')
        for r in reversed(undo):
            ws.delete_rows(r)
        if not undo:
            r = ws.max_row + 1
            ws.cell(r, cols['작품'], title)
            _put_date(ws.cell(r, cols['시즌 시작일']), date)
            ws.cell(r, cols['처리'], '나누기')
    edit_season_sheet(fn)


def sheet_merge(title, start):
    def fn(ws, cols):
        undo = _season_rows(ws, cols, title, start, '나누기')
        for r in reversed(undo):
            ws.delete_rows(r)
        if not undo:
            r = ws.max_row + 1
            ws.cell(r, cols['작품'], title)
            _put_date(ws.cell(r, cols['시즌 시작일']), start)
            ws.cell(r, cols['처리'], '합치기')
    edit_season_sheet(fn)


def sheet_reset_split(title):
    def fn(ws, cols):
        rows = _season_rows(ws, cols, title, None, '나누기') + _season_rows(ws, cols, title, None, '합치기')
        for r in sorted(rows, reverse=True):
            ws.delete_rows(r)
    edit_season_sheet(fn)


def casting_for_new(df, title, date, theater, exclude_row=None):
    """기록 입력 화면용: 이 날짜·극장의 기록이 들어갈 시즌의 [(배역, [배우])] (배역 이름이 없으면 [])"""
    g = df[(df['제목'] == title)]
    if exclude_row is not None:
        g = g[g['행'] != exclude_row]
    if g.empty:
        return []
    before = g[g['날짜'] <= date]
    near = before.iloc[-1] if len(before) else g.iloc[0]
    gap = abs((date - near['날짜']).days)
    if (theater and near['극장'] and theater != near['극장']) or gap > SEASON_GAP:
        return []                                         # 새 시즌으로 보임
    roles, casting = season_info(title, near['시즌시작'])
    if casting:
        return casting
    if roles:
        return derived_casting(g[g['시즌시작'] == near['시즌시작']], roles)
    return []


def open_sheet(path=EXCEL_PATH):
    wb = load_workbook(path)
    ws = wb.worksheets[0]
    for c, name in enumerate(COLUMNS, start=1):      # 새 열(입금 마감 등)이 없으면 머리글 추가
        if ws.cell(1, c).value in (None, '', '마감'):
            ws.cell(1, c).value = name
            ws.cell(1, c)._style = copy(ws.cell(1, 1)._style)
    return wb, ws


def last_data_row(ws):
    for r in range(ws.max_row, 1, -1):
        if any(ws.cell(r, c).value not in (None, '') for c in range(1, len(COLUMNS) + 1)):
            return r
    return 1


def style_like(cell, src, col):
    if src.has_style:
        cell._style = copy(src._style)
    cell.number_format = ('yyyy-mm-dd' if col == DATE_COL else '₩#,##0' if col in (PRICE_COL, RESALE_COL)
                          else 'General' if col > 5 else cell.number_format)


def row_values(title, cast, date, seat, theater, discount='', price=None, event='', memo='', status='', due='',
               time='', resale=None, rating=None, review=''):
    """엑셀 한 줄 (COLUMNS 순서). status: '' / '미관람' / '미정', date 는 미정일 때만 None 가능"""
    return [title, ", ".join(cast) if isinstance(cast, (list, tuple)) else cast,
            datetime.datetime.combine(date, datetime.time()) if date else None, seat or None, theater or None,
            discount or None, price, event or None, memo or None, status or None, due or None,
            time or None, resale, rating, review or None]


def check_row(ws, row, title, date):
    if ws.cell(row, 1).value != title or parse_date(ws.cell(row, DATE_COL).value) != date:
        raise ValueError("엑셀 내용이 바뀌었어요. 사이드바의 '엑셀 다시 읽기'를 누른 뒤 다시 시도해 주세요.")


def resort_sheet(ws):
    """날짜 순으로 다시 정렬 (서식 유지, 같은 날짜는 원래 순서)"""
    last = last_data_row(ws)
    ncol = len(COLUMNS)
    data = [[(ws.cell(r, c).value, copy(ws.cell(r, c)._style)) for c in range(1, ncol + 1)] for r in range(2, last + 1)]
    key = lambda row: parse_date(row[DATE_COL - 1][0]) or datetime.date.max
    data.sort(key=key)
    for r, row in enumerate(data, start=2):
        for c, (v, s) in enumerate(row, start=1):
            cell = ws.cell(r, c)
            cell.value, cell._style = v, s


def save_record(title, cast, date, seat, theater, path=EXCEL_PATH, **extra):
    """새 기록을 날짜 순서에 맞는 자리에 끼워 넣고 저장"""
    wb, ws = open_sheet(path)
    last = last_data_row(ws)
    insert_at = last + 1
    for r in range(2, last + 1):
        d = parse_date(ws.cell(r, DATE_COL).value)
        if date is not None and (d is None or d > date):    # 날짜 미정 줄은 맨 아래에 모아 둠
            insert_at = r
            break
    style_row = insert_at - 1 if insert_at > 2 else 3
    if insert_at <= last:
        ws.insert_rows(insert_at)
        if style_row >= insert_at:
            style_row += 1
    for c, v in enumerate(row_values(title, cast, date, seat, theater, **extra), start=1):
        cell = ws.cell(insert_at, c)
        src = ws.cell(style_row, c) if ws.cell(style_row, c).has_style else ws.cell(style_row, 5)
        style_like(cell, src, c)
        cell.value = v
    wb.save(path)
    return insert_at


def delete_record(row, title, date, path=EXCEL_PATH):
    wb, ws = open_sheet(path)
    check_row(ws, row, title, date)
    ws.delete_rows(row)
    wb.save(path)


def update_record(row, old_title, old_date, title, cast, date, seat, theater, path=EXCEL_PATH, **extra):
    """기존 행을 그 자리에서 고치고, 날짜가 바뀌었으면 다시 정렬"""
    wb, ws = open_sheet(path)
    check_row(ws, row, old_title, old_date)
    for c, v in enumerate(row_values(title, cast, date, seat, theater, **extra), start=1):
        cell = ws.cell(row, c)
        if not cell.has_style:
            style_like(cell, ws.cell(row, 5), c)
        cell.value = v
        if c in (PRICE_COL, RESALE_COL):
            cell.number_format = '₩#,##0'
    if date != old_date:
        resort_sheet(ws)
    wb.save(path)


EDIT_FIELDS = {'제목': 1, '배우': 2, '날짜': 3, '자리': 4, '극장': 5, '할인': 6, '가격': 7, '이벤트': 8, '메모': 9,
               '관람': 10, '입금 마감': 11, '시간': 12, '양도 금액': 13, '별점': 14, '감상': 15}


def apply_table_edits(changes, path=EXCEL_PATH):
    """changes: [(행, 원래제목, 원래날짜, {열이름: 새값})]"""
    wb, ws = open_sheet(path)
    for row, title, date, _ in changes:
        check_row(ws, row, title, date)
    date_changed = False
    for row, _, old_date, fields in changes:
        for name, v in fields.items():
            c = EDIT_FIELDS[name]
            cell = ws.cell(row, c)
            if not cell.has_style:
                style_like(cell, ws.cell(row, 5), c)
            if name == '날짜':
                v = pd.Timestamp(v).date()
                date_changed |= v != old_date
                v = datetime.datetime.combine(v, datetime.time())
                cell.number_format = 'yyyy-mm-dd'
            elif name in ('가격', '양도 금액'):
                v = None if v is None or pd.isna(v) else int(v)
                cell.number_format = '₩#,##0'
            elif name == '관람':
                v = v if v in (MISSED, UNDECIDED) else None
            elif name == '별점':
                v = parse_rating(None if v is None or (isinstance(v, float) and pd.isna(v)) else v)
            elif name == '시간':
                v = parse_time(v) or None
            elif name == '배우':
                v = ", ".join(cast_tokens(v)) or None
            elif name == '입금 마감':
                v = format_due(parse_due(v)) or None
            else:
                v = (str(v).strip() or None) if v is not None and not (isinstance(v, float) and pd.isna(v)) else None
            cell.value = v
    if date_changed:
        resort_sheet(ws)
    wb.save(path)


# ──────────────────────────────────────────────
# 이동(하이퍼링크) — 그래프·표·이름을 누르면 해당 화면으로
# ──────────────────────────────────────────────
def go(kind, value):
    s = st.session_state
    if kind == 'title':
        s.page, s.explore, s.pick_title = "탐색", "작품", value
    elif kind == 'actor':
        s.page, s.explore, s.pick_actor = "탐색", "배우", value
    elif kind == 'theater':
        s.page, s.explore, s.pick_theater = "탐색", "극장", split_theater(value)[0] or value
    elif kind == 'month':
        s.page, s.cal_y, s.cal_m = "달력", value[0], value[1]
    elif kind == 'month_of_year':          # '3월' 막대 → 달력의 연도는 그대로, 그 달로
        s.page, s.cal_m = "달력", int(str(value).replace('월', ''))
    elif kind == 'year':
        s.page, s.stat_year = "통계", int(value)
    elif kind == 'record':
        if s.get('page') != "기록":            # 고치고 나면 원래 보던 화면(같은 작품·달 등)으로 돌아가게 기억
            s['return_to'] = {'page': s.get('page'), 'row': value, **{k: s[k] for k in RETURN_KEYS if k in s}}
        s.page, s.edit_row = "기록", value
        s.pop('rec_table', None)


RETURN_KEYS = ('explore', 'pick_title', 'pick_actor', 'pick_theater', 'cal_y', 'cal_m', 'stat_year', 'stat_scope',
               'ex_scope', 'recap_once', 'recap_y', 'grass_y')


def back_from_edit(row, msg=None):
    """이 기록을 다른 화면에서 고치러 왔으면 그 화면으로 돌아감 (메뉴는 다음 실행 맨 앞에서 바꿈). 돌아가면 True"""
    s = st.session_state
    rt = s.get('return_to')
    if not rt or rt.get('row') != row:
        return False
    s.pop('return_to', None)
    s['_goto'] = rt
    if msg:
        s['toast'] = msg
    return True


def _chart_cb(key, label, kind):
    sel = st.session_state.get(key, {}).get('selection', {}).get('pick') or []
    if sel and label in sel[0]:
        go(kind, sel[0][label])


def _chip_cb(key, kind):
    v = st.session_state.get(key)
    if v:
        st.session_state[key] = None
        go(kind, v)


def chips(names, kind, key, label="이동"):
    """이름 칩 — 누르면 해당 작품/배우/극장 화면으로"""
    names = [n for n in dict.fromkeys(names) if n]
    if names:
        st.pills(label, names, key=key, on_change=_chip_cb, args=(key, kind), label_visibility="collapsed")


def short_cast(names, n=3):
    """배우가 많으면 앞의 n명만: '김OO, 이OO, 박OO 외 10명'"""
    names = list(names)
    return ", ".join(names[:n]) + (f" 외 {len(names) - n}명" if len(names) > n else "")


def link(label, kind, value, key, help_text=None):
    st.button(label, key=key, type="tertiary", on_click=go, args=(kind, value), help=help_text)


TK_NAV_KEYS = ('page', 'explore', 'pick_title', 'pick_actor', 'pick_theater', 'cal_y', 'cal_m', 'stat_year', 'edit_row')


def open_ticket(row):
    """공연을 티켓 창으로 띄우기 (다음 실행에서 main 이 창을 그림). row 가 여러 개면(같은 날 두 편 등) 창 안에서 ‹ › 로 넘김.
    지금 보던 화면을 기억해 두고, 창 안에서 제목·배우·고치기를 눌러 화면이 바뀌면 창을 닫고 앱 전체를 다시 그림"""
    s = st.session_state
    group = [int(x) for x in row] if isinstance(row, (list, tuple)) else [int(row)]
    s['tk_group'], s['tk_idx'] = group, 0
    s['tk_open'], s['tk_open_n'] = group[0], s.get('tk_open_n', 0) + 1
    s['tk_nav'] = tuple(s.get(k) for k in TK_NAV_KEYS)


def tk_link(label, row, key, help_text=None):
    """누르면 그 공연의 티켓 창이 뜨는 글자 버튼"""
    st.button(label, key=key, type="tertiary", on_click=open_ticket, args=(int(row),), help=help_text)


def tk_attr(row):
    """HTML 덩어리에 붙이면 누를 때 티켓 창이 뜸 (nav_bridge 가 받음). 여러 공연이면 '451,452'"""
    rows = ",".join(str(int(x)) for x in (row if isinstance(row, (list, tuple)) else [row]))
    return f" data-nav-k='ticket' data-nav-v='{rows}' style='cursor:pointer'"


def _tk_step(d):
    s = st.session_state
    s['tk_idx'] = (s.get('tk_idx', 0) + d) % max(1, len(s.get('tk_group') or [1]))


# ──────────────────────────────────────────────
# 화면 공통 도구
# ──────────────────────────────────────────────
def container(**kw):
    """st.container — 설치된 Streamlit 버전이 모르는 옵션(wrap, gap, width, horizontal)은 빼고 다시 시도"""
    for drop in ((), ('wrap',), ('wrap', 'gap'), ('wrap', 'gap', 'width'), ('wrap', 'gap', 'width', 'horizontal')):
        try:
            return st.container(**{k: v for k, v in kw.items() if k not in drop})
        except TypeError:
            continue
    return st.container()


def stretch(fn, *args, **kwargs):
    """Streamlit 버전에 따라 width='stretch' / use_container_width 자동 선택"""
    try:
        return fn(*args, width="stretch", **kwargs)
    except TypeError:
        return fn(*args, use_container_width=True, **kwargs)


def int_axis(max_value, fmt):
    """횟수 축 눈금을 정수로만 (2, 2, 1, 1, 0 처럼 같은 숫자가 반복되지 않게)"""
    if fmt != 'd':
        return alt.Axis(format=fmt)
    mx = max(1, int(max_value))
    step = max(1, -(-mx // 5))            # 눈금 5개 안팎
    return alt.Axis(format='d', values=list(range(0, mx + step, step)))


def axis_top(series, pad):
    """막대 축의 끝값. 빈 표나 NaN 이면 1 (NaN 이 차트 JSON 에 들어가면 브라우저 버전에서 차트가 깨짐)"""
    m = pd.to_numeric(series, errors='coerce').max()
    return float(m) * pad if pd.notna(m) and m > 0 else 1.0


def hbar(counter, label, top=15, kind=None, key=None, height_per=26, value_title='횟수', fmt=None, domain_max=None):
    """가로 막대그래프 (많은 순). kind 를 주면 막대를 눌러 이동. fmt·domain_max: 별점처럼 소수·만점이 있는 값"""
    items = counter.most_common(top) if isinstance(counter, Counter) else list(counter)[:top]
    if not items:
        st.caption("기록이 없어요.")
        return
    data = pd.DataFrame(items, columns=[label, value_title])
    fmt = fmt or (',.0f' if value_title != '횟수' else 'd')
    base = alt.Chart(data).encode(
        y=alt.Y(f'{label}:N', sort='-x', title=None,
                axis=alt.Axis(labelLimit=0, labelOverlap=False, labelColor=INK, labelFontSize=chart_fs() + 1,
                              labelPadding=8, domain=False, ticks=False)),
        x=alt.X(f'{value_title}:Q', title=None, axis=None,      # 막대 끝에 숫자가 있으니 아래 눈금·격자는 뺌
                scale=alt.Scale(domain=[0, domain_max or axis_top(data[value_title], 1.18)])))   # 오른쪽 숫자가 잘리지 않게 여유
    bar = base.mark_bar(color=ACCENT, cornerRadiusEnd=4, cursor='pointer' if kind else 'default').encode(
        tooltip=[label, alt.Tooltip(f'{value_title}:Q', format=fmt)])
    if kind:
        bar = bar.add_params(alt.selection_point(name='pick', fields=[label], on='click'))
    text = base.mark_text(align='left', dx=5, color=INK, fontSize=chart_fs(), fontWeight=600).encode(
        text=alt.Text(f'{value_title}:Q', format=fmt))
    # 막대 한 줄의 높이를 고정 (Step) → 막대가 몇 개든 찌그러지지 않음. 개수가 적으면 조금 더 두껍게
    step = int((height_per + 3 + (10 if len(data) <= 5 else 0)) * chart_fs() / 12)
    chart = (bar + text).properties(height=alt.Step(step)).configure(font=chart_font()).configure_view(stroke=None)
    if kind:
        key = key or f"hb_{label}_{kind}_{len(data)}_{abs(hash(tuple(data[label])))}"
        stretch(st.altair_chart, chart, key=key, on_select=lambda: _chart_cb(key, label, kind))
    else:
        stretch(st.altair_chart, chart)


def vbar(data, x, y='횟수', x_title=None, height=260, order=None, kind=None, key=None, fmt='d', color=None):
    """세로 막대그래프. order 로 x 순서 고정 (예: 1월~12월). kind 를 주면 눌러서 이동"""
    xenc = alt.X(f'{x}:O', title=x_title, sort=order,
                 axis=alt.Axis(labelAngle=0, labelOverlap=False, labelLimit=0, labelColor=INK, labelFontSize=chart_fs(),
                               domainColor=PERF, ticks=False, labelPadding=6, titleColor=SUB))
    if data.empty:
        st.caption("기록이 없어요.")
        return
    data = data.copy()
    # 막대 위 숫자: 금액은 '41만'처럼 줄여서 옆 막대 숫자와 겹치지 않게 (정확한 값은 마우스를 올리면)
    data['_lab'] = data[y].map(lambda v: (f"{v / 10000:.1f}만".replace(".0만", "만") if v >= 10000 else f"{v:,.0f}")
                               if fmt != 'd' else f"{int(v)}")
    base = alt.Chart(data).encode(x=xenc, y=alt.Y(f'{y}:Q', title=None, axis=None,
                                                  scale=alt.Scale(domain=[0, axis_top(data[y], 1.15)])))
    bar = base.mark_bar(color=color or ACCENT, cornerRadiusTopLeft=4, cornerRadiusTopRight=4,
                        cursor='pointer' if kind else 'default').encode(tooltip=[x, alt.Tooltip(f'{y}:Q', format=fmt)])
    if kind:
        bar = bar.add_params(alt.selection_point(name='pick', fields=[x], on='click'))
    text = base.mark_text(dy=-8, color=INK, fontSize=chart_fs(), fontWeight=600).encode(text='_lab:N')
    chart = (bar + text).properties(height=height).configure(font=chart_font()).configure_view(stroke=None)
    if kind:
        stretch(st.altair_chart, chart, key=key, on_select=lambda: _chart_cb(key, x, kind))
    else:
        stretch(st.altair_chart, chart)


TABLE_NAV = {'제목': 'title', '극장': 'theater'}


def _table_cb(key, view):
    sel = st.session_state.get(key, {}).get('selection', {})
    cells = sel.get('cells') or []
    if not cells:
        return
    i, col = cells[0]
    r = view.iloc[i]
    if col in TABLE_NAV and r[col]:
        go(TABLE_NAV[col], r[col])
    elif col == '배우' and r['배우']:
        names = split_cast(r['배우'])
        if len(names) == 1:
            go('actor', names[0])
        else:
            st.session_state[key + '_cast'] = names
    elif col == '날짜':
        go('month', (r['날짜'].year, r['날짜'].month))
    elif '행' in view.columns:
        go('record', int(r['행']))


# ──────────────────────────────────────────────
# 표 열 순서·숨기기 — 표마다 설정 파일에 저장 (엑셀 열 순서는 그대로)
# ──────────────────────────────────────────────
def _col_state(name, cols):
    """(보일 순서 전체, 숨긴 열). 저장할 때 없던 열은 맨 뒤에 보이게 붙임"""
    saved = CFG.get('cols', {}).get(name, {})
    order = [c for c in saved.get('order', []) if c in cols]
    order += [c for c in cols if c not in order]
    return order, {c for c in saved.get('hide', []) if c in cols}


def _col_save(name, order, hidden):
    CFG.setdefault('cols', {})[name] = {'order': list(order), 'hide': sorted(hidden)}
    save_settings(CFG)


def _col_move(name, cols, c, step):
    order, hidden = _col_state(name, cols)
    i = order.index(c)
    j = i + step
    if 0 <= j < len(order):
        order[i], order[j] = order[j], order[i]
        _col_save(name, order, hidden)


def _col_toggle(name, cols, c):
    order, hidden = _col_state(name, cols)
    hidden ^= {c}
    if len(hidden) < len(order):                     # 다 숨기지는 못하게
        _col_save(name, order, hidden)


def _col_reset(name):
    CFG.get('cols', {}).pop(name, None)
    save_settings(CFG)


def col_order(name, cols, keep=(), uid=None, extra=None):
    """표 오른쪽 위 '열' 버튼: 위아래 화살표로 순서, 눈 모양으로 숨기기. 보일 열 목록(순서대로)을 돌려줌.
    keep 에 든 열은 숨기지 못함 (예: 수정 표의 날짜·제목).
    uid: 같은 설정(name)을 쓰는 표가 한 화면에 여러 개일 때(극장의 관별 표) 버튼 이름을 나누는 값"""
    w = re.sub(r'\W', '_', str(uid)) if uid else name          # 위젯 이름용 (설정은 name 으로 저장)
    cols = list(cols)
    order, hidden = _col_state(name, cols)
    st.markdown("""<style>
    [class*="st-key-colbar_"] { margin-bottom:-6px; gap:14px !important; }
    [class*="st-key-colbar_"] [data-testid="stCheckbox"] p { font-size:0.82rem; color:#8A7F83; }
    [class*="st-key-colbar_"] [data-testid="stPopoverButton"] { min-height:0; padding:2px 10px; border-color:#E6E0E2; }
    [class*="st-key-colbar_"] [data-testid="stPopoverButton"] p { font-size:0.8rem; color:#8A7F83; }
    [class*="st-key-colrow_"] { gap:2px !important; align-items:center; }
    [class*="st-key-colrow_"] [data-testid="stMarkdownContainer"], [class*="st-key-colrow_"] [data-testid="stMarkdown"] { margin:0 !important; }
    [class*="st-key-colrow_"] [data-testid="stElementContainer"] { height:26px; display:flex; align-items:center; }
    [class*="st-key-colrow_"] [data-testid="stMarkdownContainer"] span { font-size:0.9rem; display:inline-block; min-width:5.5em;
        transform:translateY(3px); }
    [data-testid="stPopoverBody"]:has([class*="st-key-colrow_"]) { width:300px !important; min-width:0 !important; }
    [data-testid="stPopoverBody"]:has([class*="st-key-colrow_"]) [data-testid="stVerticalBlock"] { gap:4px; }
    [class*="st-key-colrow_"] button { min-height:0 !important; padding:1px 3px !important; }
    [class*="st-key-colrow_"] button span { color:#8A7F83; }
    [class*="st-key-colrow_"] button:hover:not(:disabled) span { color:#2A2830; }
    [class*="st-key-colrow_"] button:disabled span { color:#E3DDDF; }
    </style>""", unsafe_allow_html=True)
    changed = bool(CFG.get('cols', {}).get(name))
    # 왼쪽에 둠: 표에 마우스를 올리면 오른쪽 위에 Streamlit 도구 막대(돋보기·내려받기)가 떠서 버튼을 가림
    with container(key=f"colbar_{w}", horizontal=True, horizontal_alignment="left", vertical_alignment="center"):
        if extra:
            extra()
        with st.popover("열 순서" + (" ·" if changed else ""), icon=":material/view_column:"):
            st.caption("화살표로 순서, 눈으로 숨기기. 엑셀은 그대로예요.")
            for i, c in enumerate(order):
                off = c in hidden
                with container(key=f"colrow_{w}_{i}", horizontal=True, vertical_alignment="center"):
                    st.button("", icon=":material/visibility_off:" if off else ":material/visibility:",
                              key=f"colv_{w}_{i}", type="tertiary", disabled=c in keep,
                              on_click=_col_toggle, args=(name, cols, c))
                    st.markdown(f"<span style='color:{'#B8AEB2' if off else INK}'>{html.escape(c)}</span>",
                                unsafe_allow_html=True)
                    st.button("", icon=":material/arrow_upward:", key=f"colu_{w}_{i}", type="tertiary",
                              disabled=i == 0, on_click=_col_move, args=(name, cols, c, -1))
                    st.button("", icon=":material/arrow_downward:", key=f"cold_{w}_{i}", type="tertiary",
                              disabled=i == len(order) - 1, on_click=_col_move, args=(name, cols, c, 1))
            if changed:
                st.button("처음 순서로", key=f"colr_{w}", type="tertiary", on_click=_col_reset, args=(name,))
    return [c for c in order if c not in hidden]


def records_table(df, cols=('날짜', '제목', '배우', '극장', '자리'), newest_first=True, height=None, key=None, name=None,
                  extra=None):
    """표. key 를 주면 칸을 눌러 이동 (제목·배우·극장·날짜, 그 밖의 칸은 기록 수정). name 을 주면 열 순서 버튼"""
    view = df.sort_values('날짜', ascending=not newest_first).reset_index(drop=True)
    if hide_money():
        cols = [c for c in cols if c != '가격']
    show = view[list(cols)].copy()
    if '가격' in show.columns:
        show['가격'] = show['가격'].map(won)
    if '별점' in show.columns:
        show['별점'] = show['별점'].map(stars)
    if '배우' in show.columns:   # 대극장처럼 배우가 많으면 칸에는 4명만 — 칸을 누르면 전원이 칩으로 나옴
        show['배우'] = view['배우목록'].map(lambda l: short_cast(l, 4))
    kwargs =dict(hide_index=True, column_config={'날짜': st.column_config.DateColumn('날짜', format='YYYY-MM-DD')})
    if height:
        kwargs['height'] = height
    if key:
        kwargs.update(key=key, on_select=lambda: _table_cb(key, view), selection_mode='single-cell')
    if name:
        kwargs['column_order'] = col_order(name, show.columns, uid=key, extra=extra)
    stretch(st.dataframe, show, **kwargs)
    if key:
        cast = st.session_state.pop(key + '_cast', None)
        if cast:
            st.caption("어느 배우로 갈까요?")
            chips(cast, 'actor', key + '_castpick')


def dday(d):
    n = (d - datetime.date.today()).days
    return "D-DAY" if n == 0 else f"D-{n}" if n > 0 else f"D+{-n}"


def fmt_date(d):
    return f"{d:%Y.%m.%d} ({WEEKDAYS[d.weekday()]})"


def with_status(df):
    today = datetime.date.today()
    und = df['미정'] if '미정' in df else [False] * len(df)
    return df.assign(상태=["미정" if u else f"예정 {dday(d)}" if d > today else ("못 봄" if m else "관람")
                          for d, m, u in zip(df['날짜'], df['미관람'], und)])


def refunded(sub):
    """양도로 돌려받은 금액 합계 (미정 제외)"""
    if '양도' not in sub or sub.empty:
        return 0
    if '미정' in sub:
        sub = sub[~sub['미정'].astype(bool)]
    return int(sub['양도'].dropna().sum())


def money(sub):
    """지출 요약: (합계, 가격 기록 수, 유료 회당 평균, 나눔·초대 수, 아낀 금액)
    합계 = 낸 돈 − 양도로 돌려받은 돈. 미정(아직 표 없음)은 넣지 않음"""
    if '미정' in sub:
        sub = sub[~sub['미정'].astype(bool)]
    priced = sub[sub['가격'].notna()]
    paid = priced[priced['가격'] > 0]
    free = priced[priced['가격'] == 0]
    saved = sum(original_price(m) or 0 for m in free['메모'])
    total = (int(priced['가격'].sum()) if len(priced) else 0) - refunded(sub)
    avg = int(paid['가격'].mean()) if len(paid) else None
    return total, len(priced), avg, len(free), saved


def spend_metrics(sub, label="쓴 금액", cols=None):
    total, n, avg, n_free, saved = money(sub)
    if not n:
        return
    cols = cols or st.columns(3)
    if hide_money():                         # 지출 가리기: 금액은 빼고 나눔·초대 횟수만
        if n_free:
            cols[0].metric("나눔·초대", f"{n_free}회")
        return
    n_plan = int((sub.loc[sub['가격'].notna(), '날짜'] > datetime.date.today()).sum())
    back = refunded(sub)
    cols[0].metric(label, won(total), f"가격 기록 {n}회" + (f" (예정 {n_plan}회 포함)" if n_plan else "")
                   + (f", 양도로 {won(back)} 돌려받음" if back else ""), delta_color="off")
    if len(cols) > 1 and avg:
        cols[1].metric("회당 평균", won(avg), "나눔·초대 제외", delta_color="off")
    if len(cols) > 2 and n_free:
        cols[2].metric("나눔·초대", f"{n_free}회", f"아낀 금액 {won(saved)}" if saved else None, delta_color="off")


def actor_counter(df):
    return Counter(a for lst in df['배우목록'] for a in lst)


def pick(label, options, key):
    """검색 가능한 선택 상자 (많이 본 순)"""
    if st.session_state.get(key) not in options + [None]:
        st.session_state[key] = None
    return st.selectbox(label, options, index=None, placeholder="이름 일부를 입력해서 검색하세요", key=key)


def deadlines(df, days=None):
    """다가오는 입금 마감 [(마감시각, 행 정보)] — 지난 지 이틀까지는 계속 보여 줌"""
    days = days or int(CFG.get('due_days', 14))
    now = datetime.datetime.now()
    out = []
    for r in df[df['마감'] != ''].itertuples():
        when = parse_due(r.마감)
        if when and now - datetime.timedelta(days=2) <= when <= now + datetime.timedelta(days=days):
            out.append((when, r))
    return sorted(out, key=lambda x: x[0])


def clear_due(row, title, date):
    wb, ws = open_sheet()
    check_row(ws, row, title, date)
    ws.cell(row, DUE_COL).value = None
    wb.save(EXCEL_PATH)


# ──────────────────────────────────────────────
# 페이지: 홈 (+ 볼 예정)
# ──────────────────────────────────────────────
def _sec_cb(name):
    """칸을 접거나 펴면 기억해 둠 → 새로고침하거나 다음에 열어도 그대로 (설정 파일에 저장)"""
    v = st.session_state.get(f"sec_{name}")
    if isinstance(v, bool):
        st.session_state[f"open_{name}"] = v
        CFG.setdefault('open', {})[name] = v
        save_settings(CFG)
        if name in HOME_SECTIONS:                       # 설정 창의 '펼쳐 둘 칸' 체크도 같이
            st.session_state[f"set_open_{name}"] = v


@contextmanager
def section(label, name, default=True):
    """접었다 펼 수 있는 칸 — 다른 화면에 다녀와도 접은 상태를 기억.
    `with section(...) as opened:` 로 쓰고, 접혀 있으면(opened=False) 안의 그래프를 아예 그리지 않아 빨라짐"""
    default = CFG.get('open', {}).get(name, default)
    opened = st.session_state.get(f"open_{name}", default)
    with st.expander(label, expanded=opened, key=f"sec_{name}", on_change=_sec_cb, args=(name,)):
        yield opened


def heading_section_css():
    """section() 을 제목처럼 보이게 (커서를 올리면 접기 화살표가 나타남)"""
    st.markdown(f"""<style>
    [class*="st-key-secwrap"] [data-testid="stExpander"] details {{ border:none; background:transparent; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary {{ padding:0.2rem 0; background:transparent; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary > span {{ display:flex; justify-content:flex-start;
        align-items:center; gap:0.35rem; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary > span > span:first-child {{ order:2; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary > span > div {{ order:1; flex:0 0 auto; width:auto; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary p {{ font-size:1.35rem; font-weight:700; color:{INK}; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] details:not([open]) > summary p {{ color:{SUB}; font-weight:600; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary [data-testid="stIconMaterial"] {{
        opacity:0; transition:opacity .15s; color:#999; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary:hover [data-testid="stIconMaterial"] {{ opacity:1; }}
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary:hover p {{ color:{ACCENT}; }}
    [class*="st-key-secwrap"] [data-testid="stExpanderDetails"] {{ padding-left:0; padding-right:0; }}
    </style>""", unsafe_allow_html=True)


def alert_box(df):
    items = deadlines(df)
    if not items:
        return
    now = datetime.datetime.now()
    with section(f"입금 마감 {len(items)}건", "due") as opened:
        if opened:
            for i, (when, r) in enumerate(items):
                left = when - now
                hours = left.total_seconds() / 3600
                urgent = hours <= 24
                when_txt = "마감 지남" if hours < 0 else (f"{int(hours)}시간 남음" if hours < 48 else f"{left.days}일 남음")
                color = WARN if urgent else "#A86A00"
                a, b = st.columns([5, 1.3])
                a.markdown(f"<span style='color:{color};font-weight:700'><span style='display:inline-block;width:8px;height:8px;border-radius:50%;"
                           f"background:{color};margin:0 6px 2px 0'></span>입금 마감 "
                           f"{when.month}월 {when.day}일 {when:%H:%M}, {when_txt}</span> &nbsp; {r.제목}, {fmt_date(r.날짜)}"
                           + (f" {r.자리}" if r.자리 else ""), unsafe_allow_html=True)
                if b.button("입금 완료", key=f"due_{r.행}_{i}"):
                    try:
                        clear_due(r.행, r.제목, r.날짜)
                        st.cache_data.clear()
                        st.rerun()
                    except (PermissionError, ValueError) as e:
                        st.error("엑셀이 열려 있으면 닫고 다시 눌러 주세요." if isinstance(e, PermissionError) else str(e))


INK, SUB, PERF, WARN = "#2A2830", "#8A7F83", "#DDD7D9", "#C8402F"   # 잉크 · 보조 글씨 · 절취선 · 마감 경고
HERO_STUB, HERO_PAD, MINI_STUB, MINI_PAD = 118, 18, 58, 12          # 티켓 치수 (px)
TL_W = 236                                                            # 타임라인 티켓 너비
HOME_LAYOUTS = ['타임라인', '회전문', '잔디', '결산']   # '결산' 은 화면에 '2026 결산'처럼 연도를 붙여 보임


# ──────────────────────────────────────────────
# 티켓
# ──────────────────────────────────────────────
def ticket_css():
    """티켓 모양: 왼쪽 날짜 절취부 + 점선 절취선 + 위아래 반원 홈. 큰 티켓(tkhero)과 작은 티켓(tkmini_*)"""
    def shape(sel, pad, stub, radius, notch, gap):
        x = pad + stub - notch // 2
        return f"""
    {sel} {{ position:relative; padding:{pad}px !important; border-radius:{radius}px !important;
             border:1px solid {PERF} !important; background:#fff; }}
    {sel}::before, {sel}::after {{ content:""; position:absolute; left:{x}px; width:{notch}px; height:{notch}px;
        border-radius:50%; background:var(--tk-bg, #fff); border:1px solid {PERF}; z-index:2; }}
    {sel}::before {{ top:-{notch // 2 + 1}px; clip-path:inset(50% 0 0 0); }}
    {sel}::after {{ bottom:-{notch // 2 + 1}px; clip-path:inset(0 0 50% 0); }}
    {sel} [data-testid="stHorizontalBlock"] {{ flex-wrap:nowrap !important; align-items:stretch; gap:0; }}
    {sel} [data-testid="stColumn"]:first-child {{ flex:0 0 {stub}px !important; width:{stub}px !important;
        min-width:{stub}px !important; border-right:1.5px dashed {PERF}; justify-content:center; }}
    {sel} [data-testid="stVerticalBlock"] {{ gap:{gap}; }}
    {sel} [data-testid="stMarkdownContainer"] {{ margin-bottom:0 !important; }}
    {sel} [data-testid="stColumn"]:first-child > div {{ width:100%; }}
    {sel} [data-testid="stColumn"]:last-child {{ flex:1 1 auto !important; min-width:0 !important;
        width:auto !important; padding-left:{pad + 4}px; }}"""
    st.markdown(f"""<style>{shape('[class*="st-key-tkhero"]', HERO_PAD, HERO_STUB, 14, 20, '0.55rem')}
    {shape('[class*="st-key-tkmini_"]', MINI_PAD, MINI_STUB, 10, 14, '0.2rem')}
    .tk-stub {{ display:flex; flex-direction:column; align-items:center; text-align:center; line-height:1.15; }}
    .tk-mon, .tk-wd, .tk-dd {{ font-size:0.75rem; color:{SUB}; }}
    .tk-day {{ font-family:var(--head-font) !important; font-weight:600; color:{INK}; font-variant-numeric:tabular-nums;
               letter-spacing:-0.02em; line-height:1; margin:5px 0 4px; }}
    [class*="st-key-tkhero"] .tk-day {{ font-size:3.3rem; }}
    [class*="st-key-tkmini_"] .tk-day {{ font-size:1.6rem; margin:3px 0 2px; }}
    .tk-today {{ margin-top:10px; font-size:0.78rem; font-weight:600; color:{ACCENT}; display:flex; align-items:center; gap:5px; }}
    .tk-today::before {{ content:""; width:6px; height:6px; border-radius:50%; background:{ACCENT}; }}
    [class*="st-key-tkmini_"] .tk-today {{ margin-top:4px; }}
    [class*="st-key-tkhero"] .tk-dd {{ margin-top:12px; }}
    .tk-fields {{ display:flex; flex-wrap:wrap; column-gap:34px; row-gap:8px; margin:4px 0 14px; }}
    .tk-fields span {{ display:block; font-size:0.75rem; color:{SUB}; margin-bottom:1px; }}
    .tk-fields b {{ font-weight:500; color:{INK}; }}
    .tk-fields b.seat {{ font-family:var(--head-font) !important; font-weight:600; font-size:1.2rem; line-height:1.15; }}
    .tk-note {{ font-size:0.8rem; color:{SUB}; line-height:1.5; }}
    .tk-place {{ font-size:0.8rem; color:{SUB}; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
    .tk-place b {{ font-family:var(--head-font) !important; font-weight:600; color:{INK}; margin-left:4px; }}
    .tk-place b.tm {{ margin:0 6px 0 0; }}
    /* 미정(아직 표 없음): 점선 테두리 + 흐린 바탕 */
    .tk-und {{ margin-top:5px; font-size:0.7rem; font-weight:600; color:{SUB}; border:1px dashed {SUB};
               border-radius:4px; padding:0 5px; }}
    [class*="st-key-tkmini_u"] {{ border-style:dashed !important; background:#FCFBFB !important; }}
    [class*="st-key-tkmini_u"] .tk-day, [class*="st-key-tkmini_u"] [class*="st-key-tktitle"] button p {{ color:{SUB} !important; }}
    .tk-cast {{ font-size:0.83rem; color:{INK}; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
    .tk-due {{ font-size:0.76rem; color:{WARN}; font-weight:600; }}
    /* 티켓 아래 작은 인쇄 글씨: 몇 번째 관극인지, 이 작품 몇 회째인지 */
    .tk-star {{ color:#E0A100; font-weight:600; }}
    .tk-fine {{ display:flex; justify-content:space-between; font-size:0.7rem; color:#A79DA1; letter-spacing:0.03em;
                margin-top:6px; padding-top:5px; border-top:1px dotted {PERF}; font-variant-numeric:tabular-nums; }}
    .tk-stamp {{ margin-top:5px; font-size:0.66rem; font-weight:700; color:{ACCENT}; letter-spacing:0.05em;
                 border:1.5px solid {ACCENT}; border-radius:4px; padding:0 4px; transform:rotate(-10deg); }}
    [class*="st-key-tkmini_p"] {{ opacity:0.62; }}
    [class*="st-key-tkmini_p"]:hover {{ opacity:1; }}
    [class*="st-key-tkmini_t"] {{ border-color:{ACCENT} !important; box-shadow:0 0 0 1px {ACCENT}; }}
    [class*="st-key-tkmini_t"]::before, [class*="st-key-tkmini_t"]::after {{ border-color:{ACCENT}; }}
    [class*="st-key-tkmini_t"] [data-testid="stColumn"]:first-child {{ border-right-color:{ACCENT}; }}
    /* 제목 (누르면 작품 화면) */
    [class*="st-key-tktitle"] button p {{ font-family:var(--head-font) !important; font-weight:700; color:{INK} !important;
        text-align:left; letter-spacing:-0.01em; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
    [class*="st-key-tktitle"] button {{ max-width:100%; }}
    [class*="st-key-tktitle_hero"] button p {{ font-size:1.75rem; }}
    [class*="st-key-tktitle_m"] button p {{ font-size:1.02rem; }}
    [class*="st-key-tktitle"] button:hover p {{ color:{ACCENT} !important; }}
    [class*="st-key-tkedit"] button p {{ font-size:0.78rem; color:{SUB} !important; }}
    [class*="st-key-tkedit"] button:hover p {{ color:{ACCENT} !important; }}
    /* 캐스팅보드: 연한 판 위의 흰 아크릴 명패 (누르면 배우 화면) */
    [class*="st-key-tkboard"] {{ background:#F5F2F3; border-radius:8px; padding:10px; }}
    [class*="st-key-tkboard"] [role="radiogroup"] {{ flex-wrap:nowrap !important; overflow-x:auto; overflow-y:hidden; gap:8px;
        scrollbar-width:thin; scrollbar-color:transparent transparent; }}
    /* 스크롤 막대는 명패 판에 마우스를 올렸을 때만 (자리는 늘 비워 둬서 올려도 판이 출렁이지 않음) */
    [class*="st-key-tkboard"]:hover [role="radiogroup"] {{ scrollbar-color:#D9D3D5 transparent; }}
    [class*="st-key-tkboard"] [role="radiogroup"] > button {{ flex-shrink:0; background:#fff; border:1px solid #E6E0E2;
        border-radius:4px; padding:7px 16px; min-height:0; box-shadow:none; }}
    [class*="st-key-tkboard"] [role="radiogroup"] > button p {{ font-family:var(--head-font) !important; font-weight:600;
        font-size:1rem; color:{INK}; white-space:nowrap; }}
    [class*="st-key-tkboard"] [role="radiogroup"] > button:hover {{ border-color:{ACCENT}; }}
    [class*="st-key-tkboard"] [role="radiogroup"] > button:hover p {{ color:{ACCENT}; }}
    /* 폰처럼 좁은 화면: 큰 티켓의 절취부를 줄임 */
    @media (max-width:640px) {{
        [class*="st-key-tkhero"] [data-testid="stColumn"]:first-child {{ flex-basis:72px !important; width:72px !important;
            min-width:72px !important; }}
        [class*="st-key-tkhero"]::before, [class*="st-key-tkhero"]::after {{ left:{HERO_PAD + 72 - 10}px; }}
        [class*="st-key-tkhero"] .tk-day {{ font-size:2.3rem; }}
        [class*="st-key-tkhero"] [data-testid="stColumn"]:last-child {{ padding-left:14px; }}
    }}
    .home-h {{ font-family:var(--head-font) !important; font-size:1.2rem; font-weight:700; color:{INK}; margin:0 0 10px; }}
    </style>""", unsafe_allow_html=True)


def ticket_numbers(df):
    """행 → (몇 번째 관극인지, 이 작품 몇 회째인지). 미관람은 빼고 날짜순"""
    seq = df[~df['미관람'].astype(bool)].sort_values(['날짜', '행'])
    per = Counter()
    out = {}
    for i, r in enumerate(seq.itertuples(), start=1):
        per[r.제목] += 1
        out[r.행] = (i, per[r.제목])
    return out


def _stub_html(r, n, big):
    if getattr(r, '미정', False):
        status = "<span class='tk-und'>미정</span>"
    elif getattr(r, '미관람', False) and n <= 0:
        status = "<span class='tk-und'>못 봄</span>"
    elif n < 0:
        status = "<span class='tk-stamp'>관람</span>"
    elif n == 0:
        status = "<span class='tk-today'>오늘</span>"
    else:
        soon = f" style='color:{ACCENT};font-weight:600'" if n <= 7 else ""   # 일주일 안이면 포인트 색
        status = f"<span class='tk-dd'{soon}>{dday(r.날짜)}</span>"
    wd = f"<span class='tk-wd'>{WEEKDAYS[r.날짜.weekday()]}요일</span>" if big else ""
    return (f"<div class='tk-stub'><span class='tk-mon'>{r.날짜.month}월</span>"
            f"<span class='tk-day'>{r.날짜.day:02d}</span>{wd}{status}</div>")


def _fine_html(r, nums):
    total, nth = nums.get(r.행, (None, None))
    if not total:
        return ""
    rate = getattr(r, '별점', None)
    star = f"<span class='tk-star'>★ {float(rate):g}</span>" if rate is not None and not pd.isna(rate) else ""
    return (f"<div class='tk-fine'><span>No.{total}</span>{star}"
            f"<span>{'첫 관람' if nth == 1 else f'{nth}회째'}</span></div>")


RATE_GOLD, RATE_EMPTY = "#F2B01E", "#DDD7D9"


def star_svg(color):
    """곧은 별 (글꼴의 ★ 는 서체마다 기울거나 휘어 보여서 직접 그림)"""
    pts = "12,1.8 14.9,8.6 22.2,9.2 16.6,14 18.3,21.2 12,17.4 5.7,21.2 7.4,14 1.8,9.2 9.1,8.6"
    return ("data:image/svg+xml," + f"<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24'>"
            f"<polygon points='{pts}' fill='{color}' stroke='{color}' stroke-width='1.2' stroke-linejoin='round'/></svg>"
            ).replace('#', '%23').replace('<', '%3C').replace('>', '%3E')


def _save_review(row, title, date, field, key):
    """감상을 그 자리에서 저장 (티켓 창)"""
    v = st.session_state.get(key)
    try:
        apply_table_edits([(row, title, date, {field: v})])
    except PermissionError:
        st.session_state['review_err'] = "저장하지 못했어요. 엑셀을 닫고 다시 눌러 주세요."
    except ValueError as e:
        st.session_state['review_err'] = str(e)


def _rate_bridge(bridge):
    """별을 누르면 JS 가 숨긴 칸에 '위젯키|점수|시각' 을 넣음 → 여기서 값 반영 (자동 저장이면 엑셀까지)"""
    s = st.session_state
    raw = str(s.get(bridge) or '')
    parts = raw.split('|')
    if len(parts) != 3:
        return
    wkey, val = parts[0], parts[1]
    v = None if val in ('', '0') else parse_rating(val)
    if s.get(wkey) == v:                          # 같은 점수를 다시 누르면 지움
        v = None
    s[wkey] = v
    if wkey + '_txt' in s:                          # 기록 입력 화면: 옆의 숫자 칸도 같이
        s[wkey + '_txt'] = '' if v is None else f"{v:g}"
    target = s.get('_rate_targets', {}).get(wkey)
    if target:
        row, title, date = target
        try:
            apply_table_edits([(row, title, date, {'별점': v})])
            if wkey.startswith('home_star'):              # 홈 목록에서는 줄이 바로 사라지니 무엇을 저장했는지 알려 줌
                s['toast'] = f"'{title}' {date:%m.%d} " + (f"★ {v:g} 저장했어요" if v else "별점을 지웠어요")
        except PermissionError:
            s['review_err'] = "저장하지 못했어요. 엑셀을 닫고 다시 눌러 주세요."
        except ValueError as e:
            s['review_err'] = str(e)


def rate_bridge(bridge):
    """그 화면(또는 창)에 하나: 별 위젯이 값을 넘기는 숨긴 칸 + 클릭을 듣는 스크립트(부모 문서에 한 번)"""
    kit = st.container(key=f"rbw_{bridge}")     # 숨긴 칸·스타일·스크립트를 한데 모아 화면 흐름에서 뺌 (빈 틈이 안 생기게)
    kit.text_input("rate", key=bridge, on_change=_rate_bridge, args=(bridge,), label_visibility="collapsed")
    kit.markdown(f"""<style>
    .st-key-rbw_{bridge} {{ position:fixed !important; top:0; left:0; width:1px !important; height:1px; overflow:hidden;
        opacity:0; pointer-events:none; }}
    .rate-w {{ display:inline-flex; gap:2px; cursor:pointer; user-select:none; vertical-align:middle; }}
    .rate-w .rs {{ position:relative; width:1.35em; height:1.35em; font-size:1.25rem; line-height:1.35em; }}
    .rate-w .rs::before {{ content:""; position:absolute; inset:0; background:url("{star_svg(RATE_EMPTY)}") center/86% no-repeat; }}
    .rate-w .rs i {{ position:absolute; top:0; left:0; bottom:0; overflow:hidden; width:0; }}
    .rate-w .rs i::before {{ content:""; position:absolute; left:0; top:0; width:1.35em; height:1.35em;
        background:url("{star_svg(RATE_GOLD)}") center/86% no-repeat; }}
    .rate-w .rs b {{ position:absolute; top:0; bottom:0; width:50%; z-index:2; }}
    .rate-w .rs b.l {{ left:0; }} .rate-w .rs b.r {{ right:0; }}
    .rate-w .rv {{ font-size:0.82rem; color:#8A7F83; margin-left:6px; align-self:center; min-width:2em; }}
    </style>""", unsafe_allow_html=True)
    with kit:
        _rate_js(bridge)


def _rate_js(bridge):
    run_js('''<script>
    const D = window.parent.document;
    if (!D.getElementById('rate-js')) {
      const sc = D.createElement('script');
      sc.id = 'rate-js';
      sc.textContent = `
      const paint = (w, v) => {
        w.querySelectorAll('.rs').forEach((s, i) => {
          const f = Math.max(0, Math.min(1, v - i));
          s.querySelector('i').style.width = (f * 100) + '%';
        });
        const lab = w.querySelector('.rv');
        if (lab) lab.textContent = v ? (+v).toString() : '';
      };
      document.addEventListener('mouseover', e => {
        const b = e.target.closest('.rate-w .rs b'); if (!b) return;
        paint(b.closest('.rate-w'), +b.dataset.v);
      });
      document.addEventListener('mouseout', e => {
        const w = e.target.closest('.rate-w');
        if (w && !w.contains(e.relatedTarget)) paint(w, +w.dataset.v || 0);
      });
      document.addEventListener('click', e => {
        const b = e.target.closest('.rate-w .rs b'); if (!b) return;
        const w = b.closest('.rate-w');
        const root = w.closest('[role="dialog"]') || document;
        const inp = root.querySelector('.st-key-' + w.dataset.bridge + ' input');
        if (!inp) return;
        const se = document.scrollingElement, keep = se.scrollTop;
        const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
        inp.focus({ preventScroll: true });
        set.call(inp, w.dataset.key + '|' + b.dataset.v + '|' + Date.now());
        inp.dispatchEvent(new Event('input', { bubbles: true }));
        inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
        inp.blur();
        se.scrollTop = keep;
        w.dataset.v = b.dataset.v; paint(w, +b.dataset.v);
      });`;
      D.head.appendChild(sc);
    }
    </script>''', f"rate_js_{bridge}")


def star_input(r, key, autosave=True, bridge="rate_bridge"):
    """반 개 단위 노란 별 다섯 개 (왼쪽 절반 = .5). autosave 면 누르는 즉시 엑셀에 저장. 값은 session_state[위젯키]"""
    s = st.session_state
    k = f"{key}_{r.행}"
    rate = getattr(r, '별점', None)
    if k not in s:
        s[k] = None if rate is None or pd.isna(rate) else float(rate)
    if autosave:
        s.setdefault('_rate_targets', {})[k] = (int(r.행), r.제목, r.날짜)
    v = s.get(k) or 0
    cells = "".join(f"<span class='rs'><i style='width:{max(0, min(1, v - i)) * 100:.0f}%'></i>"
                    f"<b class='l' data-v='{i + 0.5:g}'></b><b class='r' data-v='{i + 1}'></b></span>" for i in range(5))
    st.markdown(f"<span class='rate-w' data-key='{k}' data-bridge='{bridge}' data-v='{v:g}'>"
                f"{cells}<span class='rv'>{f'{v:g}' if v else ''}</span></span>", unsafe_allow_html=True)
    return k


def can_review(r):
    """별점을 남길 수 있는 공연: 이미 봤고(오늘 포함), 못 봄·미정이 아님"""
    return (r.날짜 is not None and r.날짜 <= datetime.date.today() and not bool(r.미관람)
            and not bool(getattr(r, '미정', False)))


def _due_html(r):
    when = parse_due(r.마감) if r.마감 else None
    return f"<div class='tk-due'>입금 {when.month}/{when.day} {when:%H:%M}까지</div>" if when else ""


def hero_ticket(r, nums, popup=False, pager=None):
    """가장 가까운 공연 — 큰 티켓 + 캐스팅보드. popup 이면 달력 창용: 닫기(×)는 오른쪽 위, 고치기는 절취부 아래"""
    n = (r.날짜 - datetime.date.today()).days
    sfx = "_d" if popup else ""            # 홈의 큰 티켓과 창 속 티켓이 한 화면에 같이 있을 수 있어서 이름을 나눔
    with st.container(key="tkhero" + sfx):
        if popup:
            with st.container(key="tkd_x"):
                if st.button("", icon=":material/close:", type="tertiary", key="tkd_close"):
                    st.rerun()          # 창은 조각(fragment)이라 앱 전체를 다시 그려야 닫힘
        stub, body = st.columns([1, 4])
        stub.markdown(_stub_html(r, n, True), unsafe_allow_html=True)
        if popup:
            with stub, st.container(key="tkd_edit"):
                st.button("고치기", icon=":material/edit:", type="tertiary", key="tkd_edit_btn",
                          on_click=go, args=('record', int(r.행)))
            if pager and pager[1] > 1:                       # 같은 날 여러 편: ‹ 1/2 ›
                with stub, container(key="tkd_pg", horizontal=True, gap="small", vertical_alignment="center",
                                     horizontal_alignment="center"):
                    st.button("", icon=":material/chevron_left:", type="tertiary", key="tkd_prev", on_click=_tk_step, args=(-1,))
                    st.markdown(f"<span class='tkd-pg'>{pager[0] + 1} / {pager[1]}</span>", unsafe_allow_html=True)
                    st.button("", icon=":material/chevron_right:", type="tertiary", key="tkd_next", on_click=_tk_step, args=(1,))
        with body:
            with st.container(key="tktitle_hero" + sfx):
                link(r.제목, 'title', r.제목, "hero_t" + sfx)
            fields = []
            if r.시간:
                fields.append(f"<div><span>시간</span><b class='seat'>{html.escape(r.시간)}</b></div>")
            if r.극장:
                fields.append(f"<div><span>극장</span><b>{html.escape(r.극장)}</b></div>")
            if r.자리:
                fields.append(f"<div><span>좌석</span><b class='seat'>{html.escape(r.자리)}</b></div>")
            price = ", ".join(x for x in (r.할인, '' if hide_money() or pd.isna(r.가격) or not r.가격 else won(r.가격)) if x)
            if price:
                fields.append(f"<div><span>{'할인' if r.할인 else '가격'}</span><b>{html.escape(price)}</b></div>")
            if fields:
                st.markdown(f"<div class='tk-fields'>{''.join(fields)}</div>", unsafe_allow_html=True)
            if r.배우목록:
                with st.container(key="tkboard" + sfx):
                    chips(r.배우목록, 'actor', "hero_c" + sfx)
            if popup and can_review(r):                  # 본 공연: 티켓 안에서 바로 별점과 한 줄 감상
                with st.container(key="tkd_review"):
                    s1, s2 = st.columns([1.35, 2], vertical_alignment="center")
                    with s1:
                        rate_bridge("rate_bridge_dlg")
                        star_input(r, "tkd_star", bridge="rate_bridge_dlg")
                    rk = f"tkd_rev_{r.행}"
                    st.session_state.setdefault(rk, r.감상 or '')
                    s2.text_input("한 줄 감상", key=rk, placeholder="한 줄 감상 (엔터로 저장)", label_visibility="collapsed",
                                  max_chars=120, on_change=_save_review, args=(int(r.행), r.제목, r.날짜, '감상', rk))
            elif getattr(r, '감상', ''):
                st.markdown(f"<div class='tk-note'>“{html.escape(r.감상)}”</div>", unsafe_allow_html=True)
            notes = [html.escape(x) for x in (f"이벤트 {r.이벤트}" if r.이벤트 else '', r.메모) if x]
            st.markdown(_due_html(r) + "".join(f"<div class='tk-note'>{x}</div>" for x in notes)
                        + _fine_html(r, nums), unsafe_allow_html=True)
            if not popup:
                with st.container(key="tkedit_hero"):
                    link(":material/edit: 수정", 'record', int(r.행), "hero_e")


def mini_ticket(r, key, nums, width=None):
    """작은 티켓: 제목 / 극장·좌석 / 캐스팅 / 인쇄 글씨. 지난 공연은 흐리게 + '관람' 도장, 오늘은 포인트 색 테두리"""
    n = (r.날짜 - datetime.date.today()).days
    kind = 'u' if getattr(r, '미정', False) else 'p' if n < 0 else 't' if n == 0 else 'f'
    kw = dict(width=width) if width else {}
    nav_bridge()
    with container(key=f"tkmini_{kind}{key}", **kw):
        stub, body = st.columns([1, 3])
        stub.markdown(f"<div{tk_attr(r.행)}>{_stub_html(r, n, False)}</div>", unsafe_allow_html=True)
        with body:
            with st.container(key=f"tktitle_m{key}"):
                link(r.제목, 'title', r.제목, key + "_t")
            place = ((f"<b class='tm'>{html.escape(r.시간)}</b>" if r.시간 else "") + html.escape(r.극장 or '')
                     + (f"<b>{html.escape(r.자리)}</b>" if r.자리 else ""))
            st.markdown(f"<div{tk_attr(r.행)}>" + (f"<div class='tk-place'>{place}</div>" if place else "")
                        + (f"<div class='tk-cast'>{html.escape(short_cast(r.배우목록))}</div>" if r.배우목록 else "")
                        + (_due_html(r) if n >= 0 else "") + _fine_html(r, nums) + "</div>", unsafe_allow_html=True)


def stat_row(items):
    """숫자 줄: 상자 없이 가는 세로선으로 나눔. items = [(라벨, 숫자, 단위, 툴팁)]"""
    cells = "".join(
        f"<div class='st-cell' title='{html.escape(tip or '')}'><div class='st-l'>{html.escape(label)}</div>"
        f"<div class='st-v'>{value}<small>{unit}</small></div></div>" for label, value, unit, tip in items)
    st.markdown(f"""<style>
    .st-row {{ display:flex; border-top:1px solid {PERF}; border-bottom:1px solid {PERF}; margin:0 0 30px; }}
    .st-cell {{ flex:1; padding:12px 18px 14px; min-width:0; }}
    .st-cell + .st-cell {{ border-left:1px solid {PERF}; }}
    .st-l {{ font-size:0.8rem; color:{SUB}; margin-bottom:6px; white-space:nowrap; }}
    .st-v {{ font-family:var(--head-font) !important; font-weight:600; font-size:clamp(1.5rem, 2.6vw, 2.15rem); line-height:1;
             color:{INK}; font-variant-numeric:tabular-nums; letter-spacing:-0.01em; white-space:nowrap; }}
    .st-v small {{ font-size:0.85rem; font-weight:500; color:{SUB}; margin-left:3px; }}
    .st-v small, .st-l {{ font-family:var(--body-font) !important; }}
    @media (max-width:640px) {{ .st-row {{ flex-wrap:wrap; }} .st-cell {{ flex:1 1 45%; }}
        .st-cell:nth-child(odd) {{ border-left:none !important; }} .st-cell {{ padding:10px 12px 12px; }} }}
    </style><div class='st-row'>{cells}</div>""", unsafe_allow_html=True)


def home_stats(past, df):
    today = datetime.date.today()
    this_year = past[past['연도'] == today.year]
    items = [("총 관람", f"{len(past):,}", "회", None), (f"{today.year}년 관람", f"{len(this_year)}", "회", None),
             ("본 작품", f"{past['제목'].nunique()}", "편", None), ("만난 배우", f"{len(actor_counter(past))}", "명", None)]
    if not hide_money():
        total, *_ = money(df[df['연도'] == today.year])
        m = man_won(total)
        num, unit = (m[:-2], "만원") if m.endswith("만원") else (m, "")
        items.append((f"{today.year}년 지출", num, unit, won(total)))
    stat_row(items)


# ──────────────────────────────────────────────
# 홈 구성 1: 타임라인 (기본)
# ──────────────────────────────────────────────
def run_js(code, key):
    """화면에 안 보이는 iframe 으로 스크립트 실행 (새 버전은 st.iframe, 예전 버전은 components.html)"""
    st.markdown(f"<style>.st-key-{key} {{ position:absolute; height:0; overflow:hidden; }}</style>", unsafe_allow_html=True)
    with st.container(key=key):
        if hasattr(st, "iframe"):
            st.iframe(code, height=1)
        else:
            components.html(code, height=0)


def timeline(df, nums):
    """지난 관극 → 오늘 → 예매해 둔 공연을 한 줄로. 처음 열면 '오늘' 표시가 보이게 스크롤해 두고, 왼쪽으로 밀면 과거"""
    today = datetime.date.today()
    seen = df[(df['날짜'] < today) & ~df['미관람'].astype(bool)].tail(12)
    ahead = df[(df['날짜'] > today) | ((df['날짜'] == today) & ~df['미관람'].astype(bool))]
    plans = PLANS['dated']
    if plans is not None and len(plans):                # 미정도 점선 티켓으로 같은 줄에
        ahead = pd.concat([ahead, plans[plans['날짜'] >= today]]).sort_values(['날짜', '행'], kind='stable')
    ahead = ahead.head(12)
    st.markdown(f"""<style>
    .st-key-tl_band {{ background:#FAF7F8; border-radius:16px; padding:20px 20px 10px; --tk-bg:#FAF7F8; margin-bottom:8px; }}
    .st-key-tl_row {{ flex-wrap:nowrap !important; overflow-x:auto; align-items:flex-start;
        padding:10px 4px 12px; gap:12px; scrollbar-width:thin; scrollbar-color:transparent transparent; }}
    .st-key-tl_band:hover .st-key-tl_row {{ scrollbar-color:#D9D3D5 transparent; }}   /* 스크롤 막대는 올렸을 때만 */
    .st-key-tl_row > div {{ flex:0 0 auto !important; }}
    .tl-now {{ width:2px; align-self:stretch; background:{ACCENT}; position:relative; margin:0 2px; min-height:110px; }}
    .tl-now span {{ position:absolute; top:-12px; left:50%; transform:translateX(-50%); font-size:0.7rem; font-weight:600;
                    color:{ACCENT}; background:#FAF7F8; padding:0 4px; white-space:nowrap; }}
    .tl-hint {{ font-size:0.75rem; color:#A79DA1; text-align:right; }}
    </style>""", unsafe_allow_html=True)
    with st.container(key="tl_band"):
        with container(horizontal=True, wrap=False, key="tl_row"):
            for r in seen.itertuples():
                mini_ticket(r, f"tl{r.행}", nums, width=TL_W)
            st.markdown("<div class='tl-now'><span>오늘</span></div>", unsafe_allow_html=True)
            for r in ahead.itertuples():
                mini_ticket(r, f"tl{r.행}", nums, width=TL_W)
    # 처음 보이는 위치: '오늘' 선이 왼쪽에서 1/3 쯤 오게 (같은 출처 iframe 이라 부모 문서를 만질 수 있음)
    run_js('''<script>
    function go(n) {
      const d = window.parent.document, row = d.querySelector('.st-key-tl_row'), now = d.querySelector('.tl-now');
      if (!row || !now) { if (n < 20) setTimeout(() => go(n + 1), 150); return; }
      const x = now.getBoundingClientRect().left - row.getBoundingClientRect().left + row.scrollLeft;
      row.scrollLeft = Math.max(0, x - row.clientWidth * 0.36);
    }
    go(0);
    </script>''', "tl_js")


def around_this_time(past):
    """이맘때의 관극 — 지난 해들의 오늘 앞뒤 3일. 없으면 이번 달 관극"""
    today = datetime.date.today()
    def near(d):
        try:
            same = d.replace(year=today.year)
        except ValueError:                                 # 2월 29일
            same = d.replace(year=today.year, day=28)
        return d.year < today.year and abs((same - today).days) <= 3
    hits = past[past['날짜'].map(near)].sort_values('날짜', ascending=False)
    st.markdown(f"""<style>
    .atl {{ display:flex; gap:14px; align-items:baseline; padding:8px 0; border-bottom:1px solid #EFEAEC; }}
    .atl .y {{ font-family:var(--head-font) !important; font-weight:600; font-size:1.05rem; color:{INK}; min-width:58px; }}
    .atl .d {{ font-size:0.78rem; color:{SUB}; min-width:44px; }}
    [class*="st-key-atl_"] {{ border-bottom:1px solid #EFEAEC; padding:6px 0 7px; }}
    [class*="st-key-atl_"] button p {{ color:{INK} !important; font-weight:400; font-size:0.92rem; }}
    [class*="st-key-atl_"] button p strong {{ font-family:var(--head-font) !important; font-weight:600; font-size:1rem;
        display:inline-block; min-width:3.6em; }}
    [class*="st-key-atl_"] button:hover p {{ color:{ACCENT} !important; }}
    </style>""", unsafe_allow_html=True)
    if len(hits):
        st.markdown("<div class='home-h'>이맘때의 관극</div>", unsafe_allow_html=True)
        for r in hits.head(6).itertuples():
            with st.container(key=f"atl_{r.행}"):
                tk_link(f"**{today.year - r.연도}년 전**\u2002{r.날짜.month}/{r.날짜.day}\u2002{r.제목}"
                        + (f" ({short_cast(r.배우목록, 2)})" if r.배우목록 else ""), r.행, f"atlgo_{r.행}")
    else:
        month = past[(past['연도'] == today.year) & (past['날짜'].map(lambda d: d.month) == today.month)]
        st.markdown(f"<div class='home-h'>{today.month}월의 관극 {len(month)}회</div>", unsafe_allow_html=True)
        for r in month.iloc[::-1].head(6).itertuples():
            with st.container(key=f"atl_{r.행}"):
                tk_link(f"{r.날짜.month}/{r.날짜.day}\u2002{r.제목}", r.행, f"atlgo_{r.행}")


def home_timeline(past, df, up, nums):
    timeline(df, nums)
    st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)
    left, right = st.columns([3, 2], gap="large")
    with left:
        if len(up):
            r = next(up.itertuples())
            n = (r.날짜 - datetime.date.today()).days
            st.markdown(f"<div class='home-h'>{'오늘의 관극' if n == 0 else '다음 관극'}</div>", unsafe_allow_html=True)
            hero_ticket(r, nums)
        else:
            st.markdown("<div class='home-h'>다음 관극</div><div class='tk-note'>예매해 둔 공연이 없어요. "
                        "기록 탭에서 예정 공연을 추가하면 티켓으로 나와요.</div>", unsafe_allow_html=True)
    with right:
        around_this_time(past)


# ──────────────────────────────────────────────
# 홈 구성 2: 회전문
# ──────────────────────────────────────────────
def current_season(df, title, days=60):
    """그 작품의 '지금 시즌' 기록
    - 최근 days 일 안에 본 기록이 있으면 그 시즌
    - 마지막으로 본 지 오래됐고 예매해 둔 공연이 있으면 그 예매의 시즌 (새 시즌이 곧 시작하는 경우)
    - 둘 다 아니면 마지막으로 본 시즌"""
    today = datetime.date.today()
    g = df[(df['제목'] == title) & ~df['미관람'].astype(bool)].sort_values('날짜')
    seen, ahead = g[g['날짜'] <= today], g[g['날짜'] > today]
    if len(seen) and (seen.iloc[-1]['날짜'] >= today - datetime.timedelta(days=days) or not len(ahead)):
        anchor = seen.iloc[-1]
    else:
        anchor = ahead.iloc[0] if len(ahead) else None
    return g[g['시즌시작'] == anchor['시즌시작']] if anchor is not None else g


def revolving_shows(df, days=60):
    """지금 도는 회전문: 최근 days 일 안에 봤거나 예매해 둔 작품 중, 지금 시즌에 2회 이상(예정 포함) 본 것. 최근 순"""
    today = datetime.date.today()
    live = df[~df['미관람'].astype(bool)]
    recent = live[live['날짜'] >= today - datetime.timedelta(days=days)]
    out = []
    for title, g in recent.groupby('제목'):
        season = current_season(df, title)
        if len(season) >= 2 and (season['날짜'] <= today).any():
            out.append((g['날짜'].max(), title))
    return [t for _, t in sorted(out, reverse=True)]


def revolving_board(df, title, nums, key):
    today = datetime.date.today()
    g = current_season(df, title).sort_values('날짜')          # 지난 시즌 배우는 섞지 않음
    seen, ahead = g[g['날짜'] <= today], g[g['날짜'] > today]
    nxt = next(ahead.itertuples(), None)
    casts = [list(c) for c in g['배우목록'] if c]
    width = Counter(len(c) for c in casts).most_common(1)[0][0] if casts else 0
    st.markdown(f"""<style>
    [class*="st-key-rv_"] {{ border:1px solid {PERF}; border-radius:14px; padding:20px 22px !important; position:relative; }}
    .rv-top {{ display:flex; align-items:flex-end; gap:12px; }}
    .rv-cnt {{ margin-left:auto; font-family:var(--head-font) !important; font-weight:600; font-size:2.8rem; line-height:0.9; color:{INK}; }}
    .rv-cnt small {{ font-family:var(--body-font) !important; font-size:0.85rem; color:{SUB}; font-weight:500; margin-left:3px; }}
    .rv-meta {{ font-size:0.82rem; color:{SUB}; margin:2px 0 14px; }}
    .rv-board {{ background:#F5F2F3; border-radius:8px; padding:10px; display:flex; flex-direction:column; gap:7px; }}
    .rv-row {{ display:flex; gap:6px; flex-wrap:wrap; align-items:center; }}
    .rv-role {{ font-size:0.75rem; color:{SUB}; min-width:3.2em; margin-right:2px; }}
    .rv-pl {{ background:#fff; border:1px solid #E6E0E2; border-radius:4px; padding:6px 10px 6px 13px; display:flex; gap:8px;
              align-items:center; font-family:var(--head-font) !important; font-weight:600; font-size:0.98rem; color:{INK}; }}
    .rv-pl i {{ font-style:normal; font-family:var(--body-font) !important; font-size:0.72rem; color:{SUB}; font-weight:500; }}
    .rv-pl.zero {{ color:#B3AAAE; }}
    .rv-pl.nx {{ border-color:{ACCENT}; box-shadow:inset 0 0 0 1px {ACCENT}; }}
    .rv-legend {{ font-size:0.75rem; color:{SUB}; margin-top:9px; display:flex; gap:16px; }}
    .rv-legend b {{ color:{ACCENT}; font-weight:600; }}
    .rv-bar {{ height:5px; background:#EEE9EB; border-radius:3px; margin:14px 0 5px; }}
    .rv-bar div {{ height:100%; background:{ACCENT}; border-radius:3px; }}
    [class*="st-key-rvt_"] button p {{ font-family:var(--head-font) !important; font-size:1.8rem; font-weight:700;
        color:{INK} !important; }}
    [class*="st-key-rvt_"] button:hover p {{ color:{ACCENT} !important; }}
    </style>""", unsafe_allow_html=True)
    with st.container(key=f"rv_{key}"):
        top_l, top_r = st.columns([3, 1], vertical_alignment="bottom")
        with top_l.container(key=f"rvt_{key}"):
            link(title, 'title', title, f"rvgo_{key}")
        top_r.markdown(f"<div class='rv-top'><span class='rv-cnt'>{len(seen)}<small>회째</small></span></div>",
                       unsafe_allow_html=True)
        first = seen['날짜'].min()
        meta = [g['극장'].iloc[-1], f"{first.year}년 {first.month}월 {first.day}일부터"]
        if nxt:
            meta.append(f"다음은 {nxt.날짜.month}월 {nxt.날짜.day}일 ({dday(nxt.날짜)})")
        st.markdown(f"<div class='rv-meta'>{html.escape(', '.join(x for x in meta if x))}</div>", unsafe_allow_html=True)
        start = g['시즌시작'].iloc[0] if len(g) else None
        roles, casting = season_info(title, start) if start else ([], [])
        named = bool(casting or roles)
        if not casting and width and width <= 6:
            casting = derived_casting(g, roles)              # 등록한 캐스팅이 없으면 적은 순서로
        if casting:
            seen_as = [assign_roles(r.배우목록, r.배역지정, casting) for r in seen.itertuples() if r.배우목록]
            nx_as = assign_roles(nxt.배우목록, nxt.배역지정, casting) if nxt else {}
            rows = []
            for role, actors in casting:
                cnt = {a: sum(x.get(role) == a for x in seen_as) for a in actors}
                names = sorted(actors, key=lambda a: -cnt[a])
                label = f"<span class='rv-role'>{html.escape(role)}</span>" if named else ""
                rows.append(f"<div class='rv-row'>{label}" + "".join(
                    f"<span class='rv-pl{' nx' if nx_as.get(role) == a else ''}{' zero' if not cnt[a] else ''}'>"
                    f"{html.escape(a)}<i>{cnt[a]}</i></span>" for a in names) + "</div>")
            total = 1
            for _, actors in casting:
                total *= max(1, len(actors))
            combos = set()
            for x in seen_as:
                combo = tuple(x.get(role) for role, _ in casting)
                if all(combo):
                    combos.add(combo)
            legend = "<span><b>테두리</b>는 다음 공연 캐스팅</span>" if nxt else ""
            combo_text = f"가능한 조합 {total}개 중 {len(combos)}개를 봤어요" if total > 1 else ""
            st.markdown(f"<div class='rv-board'>{''.join(rows)}</div><div class='rv-legend'>{legend}</div>"
                        f"<div class='rv-bar'><div style='width:{len(combos) / total * 100 if total else 0:.0f}%'></div></div>"
                        f"<div class='tk-note'>{combo_text}</div>", unsafe_allow_html=True)
        else:                                                # 배우가 많은 대극장: 자리별 대신 많이 본 배우 순
            cnt = Counter(a for c in seen['배우목록'] for a in c)
            st.markdown("<div class='rv-board'><div class='rv-row'>" + "".join(
                f"<span class='rv-pl'>{html.escape(a)}<i>{n}</i></span>" for a, n in cnt.most_common(12))
                + "</div></div>", unsafe_allow_html=True)


def home_revolving(past, df, up, nums):
    left, right = st.columns([3, 2], gap="large")
    with left:
        st.markdown("<div class='home-h'>지금 도는 회전문</div>", unsafe_allow_html=True)
        shows = revolving_shows(df)
        if not shows:
            st.markdown("<div class='tk-note'>최근 두 달 동안 두 번 이상 본 작품이 없어요.</div>", unsafe_allow_html=True)
        for i, t in enumerate(shows[:2]):
            revolving_board(df, t, nums, f"{i}")
    with right:
        st.markdown("<div class='home-h'>다가오는 공연</div>", unsafe_allow_html=True)
        if not len(up):
            st.markdown("<div class='tk-note'>예매해 둔 공연이 없어요.</div>", unsafe_allow_html=True)
        for r in up.head(6).itertuples():
            mini_ticket(r, f"rvu{r.행}", nums)


# ──────────────────────────────────────────────
# 홈 구성 3: 관극 잔디
# ──────────────────────────────────────────────
def grass(df, year):
    today = datetime.date.today()
    nav_bridge()
    live = df[~df['미관람'].astype(bool)]
    by_day = defaultdict(list)
    for r in live.itertuples():
        if r.날짜.year == year:
            by_day[r.날짜].append((r.제목, int(r.행)))
    start = datetime.date(year, 1, 1)
    start -= datetime.timedelta(days=start.weekday())
    cols, months, d, w, last_m = [], [], start, 0, 0
    while d <= datetime.date(year, 12, 31):
        cells = []
        for i in range(7):
            day = d + datetime.timedelta(days=i)
            hits = by_day.get(day, [])
            titles = [t for t, _ in hits]
            if day.year != year:
                cls = 'o'
            elif day > today and titles:
                cls = 'f'
            elif titles:
                cls = 'l2' if len(titles) >= 2 else 'l1'
            else:
                cls = ''
            if day == today:
                cls += ' t'
            tip = f"{day.month}/{day.day} " + ", ".join(titles) if titles else f"{day.month}/{day.day}"
            click = tk_attr([rw for _, rw in hits]) if hits and day.year == year else ""   # 하루 두 편이면 창에서 ‹ › 로
            cells.append(f"<i class='{cls}' title='{html.escape(tip)}'{click}></i>")
        m = (d + datetime.timedelta(days=6)).month if (d + datetime.timedelta(days=6)).year == year else 12
        if m != last_m:
            months.append(f"<span style='left:{w * 16}px'>{m}월</span>")
            last_m = m
        cols.append(f"<div class='gc'>{''.join(cells)}</div>")
        d += datetime.timedelta(days=7)
        w += 1
    seen = sum(len(v) for k, v in by_day.items() if k <= today)
    st.markdown(f"""<style>
    .gr-head {{ display:flex; align-items:baseline; gap:14px; margin-bottom:8px; }}
    .gr-n {{ font-family:var(--head-font) !important; font-weight:600; font-size:3rem; line-height:1; color:{INK}; }}
    .gr-n small {{ font-family:var(--body-font) !important; font-size:0.95rem; color:{SUB}; font-weight:500; margin-left:4px; }}
    .gr-wrap {{ overflow-x:auto; padding-bottom:6px; }}
    .gr {{ position:relative; padding-top:18px; width:max-content; }}
    .gr-ms {{ position:absolute; top:0; left:0; right:0; height:14px; }}
    .gr-ms span {{ position:absolute; font-size:0.7rem; color:{SUB}; }}
    .gr-g {{ display:flex; gap:3px; }}
    .gc {{ display:flex; flex-direction:column; gap:3px; }}
    .gc i {{ width:13px; height:13px; border-radius:3px; background:#F1EDEE; display:block; }}
    .gc i.l1 {{ background:{tint(ACCENT, 0.45)}; }} .gc i.l2 {{ background:{ACCENT}; }} .gc i.o {{ background:transparent; }}
    .gc i.f {{ background:#fff; box-shadow:inset 0 0 0 1.5px {ACCENT}; }}
    .gc i.t {{ outline:2px solid {INK}; outline-offset:1px; }}
    .gr-lg {{ display:flex; gap:14px; font-size:0.75rem; color:{SUB}; margin:8px 0 28px; flex-wrap:wrap; }}
    .gr-lg i {{ display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:5px; vertical-align:-1px; }}
    </style>""", unsafe_allow_html=True)
    # HTML 은 들여쓰기 없이 한 줄로 (마크다운이 들여쓴 줄을 코드 블록으로 보지 않게)
    legend = (f"<span><i style='background:{tint(ACCENT, 0.45)}'></i>1회</span><span><i style='background:{ACCENT}'></i>2회 이상</span>"
              f"<span><i style='box-shadow:inset 0 0 0 1.5px {ACCENT}'></i>예매해 둔 날</span>"
              f"<span><i style='outline:2px solid {INK};outline-offset:1px'></i>오늘</span>")
    years = sorted({d.year for d in live['날짜']} | {today.year})
    i = years.index(year) if year in years else len(years) - 1
    st.markdown("""<style>.st-key-gr_nav { gap:2px !important; align-items:center; }
    .st-key-gr_nav [data-testid="stMarkdownContainer"], .st-key-gr_nav [data-testid="stMarkdown"] { margin:0 !important; }
    .st-key-gr_nav .home-h { margin:0 8px 0 0 !important; line-height:30px; }
    .st-key-gr_nav [data-testid="stElementContainer"] { height:30px; display:flex; align-items:center; }
    .st-key-gr_nav button { min-height:0 !important; padding:2px 4px !important; }
    .st-key-gr_nav button span { color:#8A7F83; } .st-key-gr_nav button:hover:not(:disabled) span { color:#2A2830; }
    .st-key-gr_nav button:disabled span { color:#DDD7D9; }</style>""", unsafe_allow_html=True)
    with container(key="gr_nav", horizontal=True, gap="small", vertical_alignment="center", width="content"):
        st.markdown(f"<div class='home-h'>{year}년의 관극 날</div>", unsafe_allow_html=True)
        st.button("", icon=":material/chevron_left:", key="gr_prev", type="tertiary", disabled=i == 0,
                  on_click=lambda: st.session_state.update(grass_y=years[i - 1]), help=f"{years[i - 1]}년" if i else None)
        st.button("", icon=":material/chevron_right:", key="gr_next", type="tertiary", disabled=i == len(years) - 1,
                  on_click=lambda: st.session_state.update(grass_y=years[i + 1]),
                  help=f"{years[i + 1]}년" if i < len(years) - 1 else None)
    st.markdown(f"<div class='gr-wrap'><div class='gr'><div class='gr-ms'>{''.join(months)}</div>"
                f"<div class='gr-g'>{''.join(cols)}</div></div></div><div class='gr-lg'>{legend}</div>", unsafe_allow_html=True)


def home_grass(past, df, up, nums):
    grass(df, st.session_state.get('grass_y') or datetime.date.today().year)
    left, right = st.columns([3, 2], gap="large")
    with left:
        if len(up):
            r = next(up.itertuples())
            n = (r.날짜 - datetime.date.today()).days
            st.markdown(f"<div class='home-h'>{'오늘의 관극' if n == 0 else '다음 관극'}</div>", unsafe_allow_html=True)
            hero_ticket(r, nums)
    with right:
        today = datetime.date.today()
        rest = up.iloc[1:]
        month = rest[rest['날짜'].map(lambda d: (d.year, d.month)) == (today.year, today.month)]
        show = month if len(month) else rest.head(4)
        st.markdown(f"<div class='home-h'>{'이번 달 남은 공연' if len(month) else '그다음 예정'}</div>", unsafe_allow_html=True)
        if not len(show):
            st.markdown("<div class='tk-note'>예매해 둔 공연이 없어요.</div>", unsafe_allow_html=True)
        for r in show.head(6).itertuples():
            mini_ticket(r, f"gru{r.행}", nums)


# ──────────────────────────────────────────────
# 홈
# ──────────────────────────────────────────────
# ──────────────────────────────────────────────
# 홈 구성 4: 연말 결산 (12월에는 올해, 1~11월에는 지난해)
# ──────────────────────────────────────────────
RECAP = '결산'                                    # home_layout 에 저장되는 값 (화면에는 '2026 결산')
PLUM, PLUM2, GOLD, BLUSH, MIST = "#2B1620", "#4A2F3A", "#D9B36A", "#E79AAB", "#C9B5BB"
SEAT_ROW_RE = re.compile(r'(\d+)\s*열|^\s*([A-Za-z])\s*-?\s*\d')
HTML2CANVAS = "https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"
TYPE_TEXT = {
    '회전문 탐험가': "새 작품을 {titles}편이나 찾아다니면서도, 한번 꽂힌 작품은 끝까지 돌아요. 탐험과 회전문을 동시에 하는 드문 유형이에요.",
    '회전문형': "마음에 든 작품은 끝까지 돌아요. 캐스팅 조합을 다 보기 전에는 멈추지 못해요.",
    '탐험가형': "새 작품이 올라오면 일단 가 봐요. 올해 본 작품 수가 그 증거예요.",
    '배우 덕후형': "작품보다 배우를 따라가요. 캐스팅표부터 확인하는 타입이에요.",
    '단골형': "극장 한 곳에 뿌리를 내렸어요. 로비 동선은 눈 감고도 알아요.",
    '나눔 요정형': "나눔과 초대가 유난히 자주 찾아와요. 좋은 자리는 좋은 인연이 데려다줘요.",
}


def recap_year():
    t = datetime.date.today()
    return t.year if t.month == 12 else t.year - 1


def layout_label(v):
    return f"{recap_year()} 결산" if v == RECAP else v


def seat_row(seat):
    """'C05' → 'C열', 'B구역 3열 10' → '3열'. 못 읽으면 None"""
    m = SEAT_ROW_RE.search(str(seat or ''))
    if not m:
        return None
    return f"{m.group(1)}열" if m.group(1) else f"{m.group(2).upper()}열"


def recap_data(past, df, year):
    """결산에 쓸 숫자들. 그해 본 공연이 없으면 None"""
    today = datetime.date.today()
    seen = past[past['연도'] == year]
    if seen.empty:
        return None
    before = past[past['연도'] < year]
    n = len(seen)
    d = {'year': year, 'n': n, 'seen': seen, 'titles': seen['제목'].nunique(), 'first': seen.iloc[0], 'last': seen.iloc[-1],
         'theaters': seen.loc[seen['극장명'] != '', '극장명'].nunique(),
         'spend': money(df[df['연도'] == year])[0],
         'ahead': int(((df['연도'] == year) & (df['날짜'] > today)).sum()) if len(df) else 0}
    actors = actor_counter(seen)
    d['actors'] = len(actors)
    new = Counter({a: c for a, c in actors.items() if a not in set(actor_counter(before))})
    d['new_actors'] = len(new)
    d['new_titles'] = len(set(seen['제목']) - set(before['제목']))

    # 어워즈
    awards = []
    top = actors.most_common(2)
    if top:
        awards.append(('올해의 배우상', top[0][0], f"{top[0][1]}번 만난 배우",
                       f"2위 {top[1][0]} {top[1][1]}번" if len(top) > 1 else ''))
    rated = seen[seen['별점'].notna()]                    # 별점을 남겼으면 '별점상'
    if len(rated):
        by_t = rated.groupby('제목')['별점'].agg(['mean', 'count'])
        by_t = by_t[by_t['count'] >= 2].sort_values(['mean', 'count'], ascending=False)
        if len(by_t):
            t = by_t.index[0]
            best = rated[rated['제목'] == t].sort_values(['별점', '날짜'], ascending=False).iloc[0]
            awards.append(('별점상', t, f"평균 ★{by_t.iloc[0]['mean']:.1f}, {int(by_t.iloc[0]['count'])}회",
                           f"“{best['감상'][:28]}”" if best['감상'] else f"최고의 회차 {best['날짜'].month}월 {best['날짜'].day}일"))
        else:
            best = rated.sort_values(['별점', '날짜'], ascending=False).iloc[0]
            awards.append(('최고의 하루', best['제목'], f"{best['날짜'].month}월 {best['날짜'].day}일 {stars(best['별점'])}",
                           f"“{best['감상'][:28]}”" if best['감상'] else ''))
    nt = new.most_common(1)
    if nt and nt[0][1] >= 2:
        awards.append(('신인상', nt[0][0], f"올해 처음 만나 벌써 {nt[0][1]}번", f"올해 처음 본 배우는 {len(new)}명"))
    pairs = Counter()
    for lst in seen['배우목록']:
        for a, b in itertools.combinations(sorted(set(lst)), 2):
            pairs[(a, b)] += 1
    pt = pairs.most_common(2)
    if pt and pt[0][1] >= 2:
        note = ''
        if len(pt) > 1:
            note = (f"공동 수상: {pt[1][0][0]} & {pt[1][0][1]}" if pt[1][1] == pt[0][1]
                    else f"2위 {pt[1][0][0]} & {pt[1][0][1]} {pt[1][1]}번")
        awards.append(('베스트 페어상', f"{pt[0][0][0]} & {pt[0][0][1]}", f"같은 무대에서 {pt[0][1]}번", note))
    th = Counter(seen.loc[seen['극장명'] != '', '극장명'])
    th_top = th.most_common(1)[0] if th else None
    if th_top:
        awards.append(('개근상', th_top[0], f"{th_top[1]}번 출석, 제2의 집", f"극장을 적은 {sum(th.values())}회 중 {th_top[1]}회"))
    (rev_title, rev_season), rev_n = Counter(zip(seen['제목'], seen['시즌'])).most_common(1)[0]
    if rev_n >= 2:
        awards.append(('회전문상', rev_title, f"한 시즌에 {rev_n}번", f"{rev_season} 시즌"))
    if not hide_money():
        paid = seen[seen['가격'].notna() & (seen['가격'].fillna(0) > 0)]
        g = paid.groupby('제목')['가격'].agg(['mean', 'count'])
        g = g[g['count'] >= 2].sort_values('mean')
        if len(g):
            awards.append(('가성비상', g.index[0], f"회당 {won(int(g.iloc[0]['mean']))}", f"유료 관람 {int(g.iloc[0]['count'])}회 평균"))
    f = d['first']
    if len(awards) < 6:
        awards.append(('개막상', f['제목'], f"{year}년 첫 관극", f"{f['날짜'].month}월 {f['날짜'].day}일"))
    d['awards'] = awards[:6]

    # 취향
    wd = Counter(x.weekday() for x in seen['날짜'])
    d['weekdays'] = [(WEEKDAYS[i], wd.get(i, 0)) for i in range(7)]
    d['top_wd'] = WEEKDAYS[max(range(7), key=lambda i: wd.get(i, 0))]
    times = [t for t in seen['시간'] if re.fullmatch(r'\d{2}:\d{2}', t or '')]
    d['timed'], d['night'] = len(times), sum(t >= '17:00' for t in times)
    d['day'] = d['timed'] - d['night']
    d['double'] = sum(1 for v in Counter(seen['날짜']).values() if v >= 2)
    rows = Counter(r for r in map(seat_row, seen['자리']) if r)
    d['row'] = rows.most_common(1)[0] if rows else None
    weeks = Counter(x - datetime.timedelta(days=x.weekday()) for x in seen['날짜'])
    d['week'] = weeks.most_common(1)[0]
    d['month'] = Counter(x.month for x in seen['날짜']).most_common(1)[0]
    days = sorted(set(seen['날짜']))
    d['gap'] = max(((b - a).days, a, b) for a, b in zip(days, days[1:])) if len(days) > 1 else None

    # 넘은 숫자: 그해에 찍은 100번째·50번째… (모자라면 10단위)
    seq = past.sort_values(['날짜', '행']).reset_index(drop=True)
    idx = [i + 1 for i, y in enumerate(seq['연도']) if y == year]
    lo, hi = idx[0], idx[-1]
    marks = []
    for step in (100, 50, 10):
        marks = [k for k in range(step, hi, step) if k >= lo]
        if len(marks) >= 2:
            break
    if lo == 1:
        marks = [1] + marks
    d['miles'] = [(k, seq.iloc[k - 1], False) for k in marks[-3:]] + [(hi, seq.iloc[hi - 1], True)]

    # 유형 (재미용): 기준값 대비 얼마나 두드러지는지
    free = int((seen['가격'].fillna(-1) == 0).sum())      # 나눔·초대 (할인은 대부분 받으니 기준에서 뺌)
    scores = {'회전문형': rev_n / n / 0.10, '탐험가형': d['titles'] / n / 0.35,
              '배우 덕후형': (top[0][1] / n / 0.12) if top else 0,
              '단골형': (th_top[1] / max(sum(th.values()), 1) / 0.25) if th_top else 0,
              '나눔 요정형': free / n / 0.15}
    kind = max(scores, key=scores.get)
    if kind in ('회전문형', '탐험가형') and min(scores['회전문형'], scores['탐험가형']) >= 0.8 and rev_n >= 5:
        kind = '회전문 탐험가'
    proof = {'회전문 탐험가': [('탐험', f"{d['titles']}편, 처음 본 배우 {len(new)}명"), ('회전문', f"〈{rev_title}〉 한 시즌 {rev_n}회")],
             '회전문형': [('회전문', f"〈{rev_title}〉 한 시즌 {rev_n}회"), ('비중', f"올해 관극의 {round(rev_n / n * 100)}%")],
             '탐험가형': [('작품', f"{d['titles']}편 관람"), ('처음 본 작품', f"{d['new_titles']}편")],
             '배우 덕후형': [('배우', f"{top[0][0]} {top[0][1]}번" if top else ''), ('만난 배우', f"{len(actors)}명")],
             '단골형': [('극장', f"{th_top[0]} {th_top[1]}번" if th_top else ''),
                      ('비중', f"극장을 적은 관극의 {round(th_top[1] / max(sum(th.values()), 1) * 100)}%" if th_top else '')],
             '나눔 요정형': [('나눔·초대', f"{free}회"), ('비중', f"올해 관극의 {round(free / n * 100)}%")]}[kind]
    extra = []
    if d['timed'] >= n * 0.3:
        extra.append(f"밤공 {round(d['night'] / d['timed'] * 100)}%")
    if d['row']:
        extra.append(f"{d['row'][0]} {d['row'][1]}번")
    if extra:
        proof = proof + [('덤', ", ".join(extra))]
    d['type'] = (kind, TYPE_TEXT[kind].format(titles=d['titles']), proof)
    return d


def recap_css():
    st.markdown(f"""<style>
    .rc-wrap {{ display:flex; flex-direction:column; gap:56px; padding:4px 0 8px; background:#fff; }}
    .rc-wrap .hd {{ font-family:var(--head-font) !important; }}
    .rc-hero, .rc-type {{ position:relative; overflow:hidden; border-radius:22px; background:{PLUM}; color:#F7EDEF; }}
    .rc-hero {{ padding:60px clamp(22px, 4vw, 54px) 0; }}
    .rc-hero::before {{ content:""; position:absolute; left:0; right:0; top:0; height:26px;
        background:radial-gradient(circle at 50% 0, #4A2232 19px, transparent 20px) repeat-x; background-size:44px 26px; }}
    .rc-top {{ display:flex; justify-content:space-between; flex-wrap:wrap; gap:10px; align-items:center; }}
    .rc-pill {{ border:1px solid {GOLD}; color:{GOLD}; border-radius:999px; padding:4px 14px; font-size:0.8rem; font-weight:600; }}
    .rc-span {{ font-size:0.8rem; color:{MIST}; }}
    .rc-head {{ display:flex; flex-wrap:wrap; align-items:flex-end; gap:10px 38px; margin-top:26px; }}
    .rc-year {{ font-size:clamp(5.5rem, 14vw, 12rem); font-weight:800; line-height:0.95; margin-top:8px; letter-spacing:-0.04em; color:{BLUSH}; }}
    .rc-h1 {{ margin:0 !important; padding:0 !important; font-size:clamp(1.8rem, 3.2vw, 2.7rem) !important; font-weight:700 !important; line-height:1.25 !important; color:#fff; }}
    .rc-sub {{ margin:12px 0 0; font-size:1rem; line-height:1.6; color:{MIST}; }}
    .rc-stats {{ display:grid; grid-template-columns:repeat(auto-fit, minmax(110px, 1fr)); margin-top:44px; border-top:1px solid {PLUM2}; }}
    .rc-stats > div {{ padding:20px 16px 24px; border-left:1px solid {PLUM2}; }}
    .rc-stats > div:first-child {{ border-left:0; padding-left:0; }}
    .rc-l {{ font-size:0.8rem; color:{MIST}; }}
    .rc-v {{ font-size:2rem; font-weight:700; color:#fff; font-variant-numeric:tabular-nums; }}
    .rc-v, .rc-n {{ display:flex; align-items:baseline; gap:3px; line-height:1.15 !important; }}
    .rc-v small, .rc-n small {{ font-family:var(--body-font) !important; font-size:0.85rem; font-weight:500; line-height:1.15; }}
    .rc-v small {{ color:{MIST}; }}
    .rc-sec {{ display:flex; flex-direction:column; gap:20px; }}
    .rc-sh {{ display:flex; align-items:baseline; justify-content:space-between; flex-wrap:wrap; gap:6px; }}
    .rc-sh h2 {{ margin:0 !important; padding:0 !important; font-size:1.85rem !important; font-weight:800 !important; color:{INK}; line-height:1.3 !important; }}
    .rc-sh > span {{ font-size:0.88rem; color:#6F6569; }}
    .rc-wrap h1 span, .rc-wrap h2 span {{ font-size:inherit !important; font-weight:inherit !important; line-height:inherit !important; }}
    .rc-wrap [data-testid="stHeaderActionElements"] {{ display:none !important; }}
    .rc-grid3 {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(260px, 1fr)); gap:16px; }}
    .rc-aw {{ background:#fff; border:1px solid #EADFE2; border-radius:16px; padding:24px; }}
    .rc-aw.first {{ background:#FBF0F2; border-color:#EBC7CF; }}
    .rc-prize {{ display:flex; align-items:center; gap:10px; font-size:0.88rem; font-weight:700; color:#8E3346; }}
    .rc-seal {{ display:inline-flex; align-items:center; justify-content:center; width:28px; height:28px; border-radius:50%;
        background:#F3E6C8; color:#6B4E14; font-weight:700; font-size:0.85rem; }}
    .rc-aw.first .rc-seal {{ background:{ACCENT}; color:#fff; }}
    .rc-who {{ font-size:1.9rem; font-weight:700; line-height:1.2; margin-top:18px; color:{INK}; word-break:keep-all; }}
    .rc-why {{ font-size:1rem; margin-top:4px; color:{INK}; }}
    .rc-note {{ font-size:0.8rem; color:#6F6569; margin-top:16px; padding-top:10px; border-top:1px dashed #E6DFE2; min-height:1em; }}
    .rc-grid4 {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(220px, 1fr)); gap:16px; }}
    .rc-big {{ grid-column:span 2; background:#FAF7F8; border-radius:16px; padding:26px; display:flex; flex-direction:column; }}
    .rc-sm {{ border:1px solid #EADFE2; border-radius:16px; padding:22px; }}
    .rc-k {{ font-size:0.88rem; color:#6F6569; }}
    .rc-t {{ font-size:2.1rem; font-weight:800; margin-top:4px; color:{INK}; line-height:1.2; }}
    .rc-n {{ font-size:2.4rem; font-weight:800; margin-top:4px; color:{INK}; }}
    .rc-d {{ font-size:0.9rem; margin-top:6px; line-height:1.5; color:{INK}; }}
    .rc-bars {{ display:flex; align-items:flex-end; gap:10px; height:120px; margin-top:22px; }}
    .rc-bars > div {{ flex:1; display:flex; flex-direction:column; align-items:center; justify-content:flex-end; gap:5px; height:100%; }}
    .rc-bars i {{ display:block; width:100%; max-width:44px; border-radius:6px 6px 2px 2px; background:#E8C9D0; }}
    .rc-bars i.on {{ background:{ACCENT}; }}
    .rc-bars span {{ font-size:0.75rem; color:#6F6569; }} .rc-bars b {{ font-size:0.82rem; color:{INK}; }}
    .rc-split {{ display:flex; height:44px; border-radius:10px; overflow:hidden; margin-top:auto; font-size:0.88rem; font-weight:600; }}
    .rc-split div {{ display:flex; align-items:center; padding:0 14px; white-space:nowrap; }}
    .rc-miles {{ list-style:none; margin:0; padding:0; display:grid; grid-template-columns:repeat(auto-fit, minmax(170px, 1fr)); }}
    .rc-miles li {{ position:relative; padding:32px 12px 0 0; border-top:2px solid #E6DFE2; margin:0; }}
    .rc-miles li::before {{ content:""; position:absolute; top:-8px; left:0; width:14px; height:14px; border-radius:50%; background:{PLUM}; }}
    .rc-miles li.now::before {{ background:{ACCENT}; box-shadow:0 0 0 4px #F3D6DD; }}
    .rc-type {{ padding:46px clamp(22px, 4vw, 54px); display:flex; flex-wrap:wrap; gap:28px 52px; align-items:center; }}
    .rc-type .rc-k {{ color:{GOLD}; font-weight:600; }}
    .rc-type h2 {{ margin:8px 0 0 !important; padding:0 !important; font-size:clamp(2.4rem, 5vw, 3.6rem) !important; font-weight:800 !important; color:#fff; line-height:1.2 !important; }}
    .rc-type p {{ margin:14px 0 0; font-size:1.05rem; line-height:1.7; color:#E2D3D7; }}
    .rc-type ul {{ flex:1 1 280px; list-style:none; margin:0; padding:0; display:flex; flex-direction:column; gap:10px; }}
    .rc-type li {{ border:1px solid {PLUM2}; border-radius:12px; padding:13px 18px; display:flex; justify-content:space-between; gap:12px; margin:0; }}
    .rc-type li span:first-child {{ color:{MIST}; }}
    .rc-foot {{ flex-basis:100%; font-size:0.8rem; color:#A8949A; }}
    @media (max-width:640px) {{ .rc-big {{ grid-column:auto; }} .rc-stats > div {{ border-left:0; padding-left:0; }} }}
    </style>""", unsafe_allow_html=True)


def recap_html(d):
    e = html.escape
    year, n = d['year'], d['n']
    f, last = d['first'], d['last']
    now = datetime.date.today()
    span_end = f"{last['날짜']:%m.%d}"
    stats = [("관람", f"{n}", "회", ""), ("본 작품", f"{d['titles']}", "편", ""), ("만난 배우", f"{d['actors']}", "명", ""),
             ("간 극장", f"{d['theaters']}", "곳", "")]
    if not hide_money():
        m = man_won(d['spend'])
        num, unit = (m[:-2], "만원") if m.endswith("만원") else (m, "")
        stats.append(("지출", num, unit, " rc-money"))
    out = ["<div class='rc-wrap'>",
           "<section class='rc-hero'><div class='rc-top'><span class='rc-pill'>연말 결산</span>"
           f"<span class='rc-span'>{year}.01.01 – {span_end} 관람 기준</span></div>"
           f"<div class='rc-head'><div class='rc-year hd'>{year}</div><div>"
           f"<h1 class='rc-h1 hd'>{'올해' if year == now.year else f'{year}년에'} {n}번,<br>막이 올랐어요</h1>"
           f"<p class='rc-sub'>{f['날짜'].month}월 {f['날짜'].day}일 〈{e(f['제목'])}〉으로 열고, "
           f"{last['날짜'].month}월 {last['날짜'].day}일 〈{e(last['제목'])}〉까지 {'왔어요' if year == now.year else '봤어요'}.</p>"
           "</div></div><div class='rc-stats'>"]
    out += [f"<div class='{cls.strip()}'><div class='rc-l'>{l}</div><div class='rc-v hd'>{v}<small>{u}</small></div></div>"
            for l, v, u, cls in stats]
    out.append("</div></section>")

    out.append(f"<section class='rc-sec'><div class='rc-sh'><h2 class='hd'>{year} 관극 어워즈</h2>"
               f"<span>{year}년 기록에서 고른 {len(d['awards'])}개의 상</span></div><div class='rc-grid3'>")
    for i, (prize, who, why, note) in enumerate(d['awards']):
        out.append(f"<div class='rc-aw{' first' if i == 0 else ''}{' rc-money' if prize == '가성비상' else ''}'>"
                   f"<div class='rc-prize'><span class='rc-seal hd'>{i + 1}</span>{e(prize)}</div>"
                   f"<div class='rc-who hd'>{e(who)}</div><div class='rc-why'>{e(why)}</div>"
                   f"<div class='rc-note'>{e(note)}</div></div>")
    out.append("</div></section>")

    peak = max(c for _, c in d['weekdays']) or 1
    bars = "".join(f"<div><span>{c}</span><i class='{'on' if c == peak else ''}' style='height:{max(round(c / peak * 76), 3)}px'></i>"
                   f"<b>{w}</b></div>" for w, c in d['weekdays'])
    tiles = [f"<div class='rc-big'><div class='rc-k'>가장 많이 간 요일</div><div class='rc-t hd'>{d['top_wd']}요일의 관객</div>"
             f"<div class='rc-bars'>{bars}</div></div>"]
    if d['timed'] >= n * 0.3:
        day, night = d['day'], d['night']
        title = "확실한 밤공파" if night >= day * 2 else "낮공 마니아" if day >= night * 2 else "낮밤 가리지 않는 관객"
        tiles.append(f"<div class='rc-big'><div class='rc-k'>낮공 vs 밤공</div><div class='rc-t hd'>{title}</div>"
                     f"<div class='rc-d'>시간을 적은 {d['timed']}회 중 밤공 {night}회, 낮공 {day}회</div>"
                     f"<div class='rc-split' style='margin-top:22px'><div style='flex:{max(day, 1)};background:#F3D6DD;color:#8E3346'>낮 {day}</div>"
                     f"<div style='flex:{max(night, 1)};background:{PLUM};color:#fff;justify-content:flex-end'>밤 {night}</div></div></div>")
    else:
        mo, mc = d['month']
        tiles.append(f"<div class='rc-big'><div class='rc-k'>가장 많이 본 달</div><div class='rc-t hd'>{mo}월, {mc}편</div>"
                     "<div class='rc-d'>기록에 공연 시간을 적으면 낮공과 밤공도 나눠 볼 수 있어요.</div></div>")
    small = []
    if d['double']:
        small.append(("하루 두 편 본 날", f"{d['double']}<small>일</small>", "낮공 보고 밤공까지, 연강 체력 인정"))
    if d['row']:
        small.append(("가장 많이 앉은 자리", f"{d['row'][0]} 사람", f"{d['row'][0]}에서 {d['row'][1]}번"))
    wk, wn = d['week']
    small.append(("가장 바빴던 주", f"{wn}<small>편</small>", f"{wk.month}월 {wk.day}일부터 일주일. {d['month'][0]}월은 한 달에 {d['month'][1]}편"))
    if d['gap']:
        g, a, b = d['gap']
        small.append(("가장 길게 쉰 날", f"{g}<small>일</small>", f"{a.month}월 {a.day}일부터 {b.month}월 {b.day}일까지"))
    rr = rated_rows(d['seen'])
    if len(rr) >= 3:
        small.insert(0, ("평균 별점", f"{rr['별점'].mean():.1f}<small>점</small>",
                         f"별점 남긴 {len(rr)}회 중 5점이 {int((rr['별점'] >= 5).sum())}번"))
    tiles += [f"<div class='rc-sm'><div class='rc-k'>{k}</div><div class='{'rc-n' if '<small>' in v else 'rc-t'} hd'>{v}</div>"
              f"<div class='rc-d'>{e(t)}</div></div>" for k, v, t in small[:5]]
    out.append("<section class='rc-sec'><div class='rc-sh'><h2 class='hd'>몰랐던 내 취향</h2>"
               f"<span>날짜, 공연 시간, 자리로 본 {year}년</span></div><div class='rc-grid4'>" + "".join(tiles) + "</div></section>")

    out.append(f"<section class='rc-sec'><div class='rc-sh'><h2 class='hd'>{year}년에 넘은 숫자</h2>"
               "<span>처음 관극부터 센 번호</span></div><ol class='rc-miles'>")
    for k, r, is_last in d['miles']:
        when = f"{r['날짜'].month}월 {r['날짜'].day}일" + ((", 지금까지" if year == now.year else f", {year}년 마지막") if is_last else "")
        out.append(f"<li class='{'now' if is_last else ''}'><div class='rc-n hd'>{k}<small>번째</small></div>"
                   f"<div class='rc-k' style='margin-top:4px'>{when}</div><div class='rc-d' style='font-weight:600'>{e(r['제목'])}</div></li>")
    out.append("</ol></section>")

    kind, text, proof = d['type']
    out.append(f"<section class='rc-type'><div style='flex:1 1 320px'><div class='rc-k'>{year}년 나의 관극 유형</div>"
               f"<h2 class='hd'>{kind}</h2><p>{e(text)}</p></div><ul>"
               + "".join(f"<li><span>{e(k)}</span><span>{e(v)}</span></li>" for k, v in proof if v)
               + "</ul><div class='rc-foot'>유형은 기록으로 정한 재미용이에요. 다른 유형: "
               + ", ".join(x for x in TYPE_TEXT if x != kind) + "</div></section>")
    out.append("</div>")
    return "".join(out)


def _recap_shot():
    st.session_state['recap_shot'] = True


def home_recap(past, df):
    s = st.session_state
    years = sorted(set(past['연도']), reverse=True)
    default = recap_year() if recap_year() in years else (years[0] if years else recap_year())
    if s.get('recap_y') not in years:
        s['recap_y'] = default
    a, b = st.columns([4, 1], vertical_alignment="bottom")
    with a:
        if s.get('recap_once'):
            if st.button("평소 홈으로", icon=":material/arrow_back:", type="tertiary", key="recap_back"):
                s['recap_once'] = False
                st.rerun()
    if len(years) > 1:
        b.selectbox("결산 연도", years, key="recap_y", format_func=lambda y: f"{y}년")
    d = recap_data(past, df, s['recap_y'])
    if d is None:
        st.info(f"{s['recap_y']}년에 본 공연이 아직 없어요.")
        return
    recap_css()
    st.markdown(recap_html(d), unsafe_allow_html=True)
    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
    with st.container(border=False, key="recap_save"):
        l, r = st.columns([3, 2], vertical_alignment="center")
        if d['year'] == datetime.date.today().year and d['ahead']:
            l.markdown(f"<div class='home-h' style='margin:0'>올해는 아직 끝나지 않았어요</div><div class='tk-note'>"
                       f"예매해 둔 공연 {d['ahead']}편이 끝나면 숫자가 바뀌어요.</div>", unsafe_allow_html=True)
        else:
            l.markdown("<div class='tk-note'>결산 화면을 그대로 이미지(PNG)로 저장해요.</div>", unsafe_allow_html=True)
        with r:
            c1, c2 = st.columns([1, 1.4], vertical_alignment="center")
            no_money = c1.checkbox("지출 빼고", True, key="recap_nomoney", disabled=hide_money())
            c2.button("이미지로 저장", icon=":material/download:", type="primary", key="recap_save_btn", on_click=_recap_shot)
    if s.pop('recap_shot', False):
        hide = 'true' if (no_money or hide_money()) else 'false'
        run_js(f"""<script>
        (async function () {{
          const P = window.parent, D = P.document, el = D.querySelector('.rc-wrap');
          if (!el) return;
          if (!P.html2canvas) await new Promise((ok, no) => {{
            const sc = D.createElement('script'); sc.src = '{HTML2CANVAS}'; sc.onload = ok; sc.onerror = no; D.head.appendChild(sc); }});
          const money = {hide} ? [...el.querySelectorAll('.rc-money')] : [];
          money.forEach(m => m.style.display = 'none');
          try {{
            await D.fonts.ready;
            // html2canvas 는 크기가 다른 글자의 기준선을 어긋나게 그려서, 복사본에서만 단위를 아래 맞춤
            const fix = doc => doc.querySelectorAll('.rc-v, .rc-n').forEach(x => {{
              x.style.alignItems = 'flex-end'; const u = x.querySelector('small'); if (u) u.style.marginBottom = '1em'; }});
            const c = await P.html2canvas(el, {{ scale: 2, backgroundColor: '#ffffff', useCORS: true, onclone: fix }});
            const a = D.createElement('a');
            a.download = '관극결산_{d['year']}.png'; a.href = c.toDataURL('image/png');
            D.body.appendChild(a); a.click(); a.remove();
          }} finally {{ money.forEach(m => m.style.display = ''); }}
        }})();
        </script>""", f"recap_js_{datetime.datetime.now():%H%M%S%f}")


def _recap_cb(action):
    today = datetime.date.today()
    if action == 'open':
        st.session_state['recap_once'] = True
    elif action == 'set':
        CFG['home_layout'] = RECAP
        st.session_state['set_home_layout'] = RECAP
        save_settings(CFG)
    elif action == 'hide':
        CFG['recap_hide'] = f"{today:%Y-%m}"
        save_settings(CFG)


def recap_banner(past):
    """12월 홈 위 띠: 결산 보기 / 홈을 결산으로 바꾸기 / 이번 달에는 그만 보기"""
    today = datetime.date.today()
    year = recap_year()
    if today.month != 12 or CFG.get('recap_hide') == f"{today:%Y-%m}" or not (past['연도'] == year).any():
        return
    n = int((past['연도'] == year).sum())
    top = actor_counter(past[past['연도'] == year]).most_common(1)
    st.markdown(f"""<style>
    .st-key-recapbar {{ position:relative; overflow:hidden; background:{PLUM}; border-radius:16px; padding:26px 26px 20px; margin-bottom:22px; }}
    .st-key-recapbar::before {{ content:""; position:absolute; left:0; right:0; top:0; height:14px;
        background:radial-gradient(circle at 50% 0, #4A2232 10px, transparent 11px) repeat-x; background-size:26px 14px; }}
    .rb {{ display:flex; align-items:center; gap:22px; }}
    .rb-y {{ font-family:var(--head-font) !important; font-size:3.2rem; font-weight:800; line-height:1; color:{BLUSH}; letter-spacing:-0.03em; }}
    .rb-t {{ font-family:var(--head-font) !important; font-size:1.35rem; font-weight:700; color:#fff; }}
    .rb-s {{ font-size:0.88rem; color:{MIST}; margin-top:3px; }}
    .st-key-recap_open button {{ background:{GOLD} !important; border:0 !important; }}
    .st-key-recap_open button p {{ color:{PLUM} !important; font-weight:700; }}
    .st-key-recapbar button[kind="tertiary"] p {{ color:#E2D3D7 !important; }}
    .st-key-recap_set button p {{ text-decoration:underline; font-size:0.85rem; }}
    @media (max-width:640px) {{ .rb-y {{ font-size:2.4rem; }} }}
    </style>""", unsafe_allow_html=True)
    with st.container(key="recapbar"):
        a, b = st.columns([3, 2], vertical_alignment="center")
        tease = f"올해의 배우상은 누구일까요?" if top else "올해의 숫자를 모았어요."
        a.markdown(f"<div class='rb'><div class='rb-y'>{year}</div><div><div class='rb-t'>{year} 결산이 나왔어요</div>"
                   f"<div class='rb-s'>{n}번 막이 올랐어요. {tease}</div></div></div>", unsafe_allow_html=True)
        with b:
            c1, c2, c3 = st.columns([1.1, 1.6, 0.4], vertical_alignment="center")
            c1.button("결산 보기", key="recap_open", on_click=_recap_cb, args=('open',))
            c2.button("홈을 결산으로 바꾸기", key="recap_set", type="tertiary", on_click=_recap_cb, args=('set',))
            c3.button("×", key="recap_x", type="tertiary", help="이번 달에는 그만 보기", on_click=_recap_cb, args=('hide',))


RATE_SHOW = 8         # 홈에 한 번에 보여 줄 개수


def home_rate():
    """본 공연 중 별점이 없는 것, 최근 것부터 8개. 별을 누르면 바로 저장되고 빈자리는 다음(더 예전) 공연이 채움"""
    df = PLANS.get('seen')
    if df is None or df.empty:
        return
    today = datetime.date.today()
    todo = df[(df['날짜'] <= today) & ~df['미관람'].astype(bool) & df['별점'].isna()].sort_values('날짜', ascending=False)
    if todo.empty:
        return
    if err := st.session_state.pop('review_err', None):
        st.error(err)
    with section(f"별점을 기다리는 공연 {len(todo)}", "rate") as opened:
        if not opened:
            return
        rate_bridge("rate_bridge")
        nav_bridge()
        st.markdown(f"<style>.rt-line {{ cursor:pointer; }} .rt-line:hover {{ color:{ACCENT}; }}</style>",
                    unsafe_allow_html=True)
        n_show = RATE_SHOW
        cols = st.columns(2)
        for i, r in enumerate(todo.head(n_show).itertuples()):
            with cols[i % 2]:
                a, b = st.columns([3, 2], vertical_alignment="center")
                a.markdown(f"<div class='rt-line'{tk_attr(r.행)[:-len(" style='cursor:pointer'")]}>"
                           f"<b>{r.날짜:%m.%d}</b> ({WEEKDAYS[r.날짜.weekday()]}) {html.escape(r.제목)}"
                           + (f" <span style='color:{SUB}'>{html.escape(short_cast(r.배우목록, 2))}</span>" if r.배우목록 else "")
                           + "</div>", unsafe_allow_html=True)
                with b:
                    star_input(r, "home_star")


def home_undecided():
    """아직 표를 안 잡은 공연: 날짜 있는 것(지난 날짜 빼고)은 날짜순, 날짜도 미정인 것은 아래에"""
    today = datetime.date.today()
    dated, wish = PLANS['dated'], PLANS['wish']
    dated = dated[dated['날짜'] >= today] if dated is not None and len(dated) else None
    n = (len(dated) if dated is not None else 0) + (len(wish) if wish is not None else 0)
    if not n:
        return
    with section(f"미정 공연 {n}", "undecided") as opened:
        if not opened:
            return
        rows = ([(f"{r.날짜:%m.%d} ({WEEKDAYS[r.날짜.weekday()]})" + (f" {r.시간}" if r.시간 else ""), r)
                 for r in dated.itertuples()] if dated is not None else [])
        rows += [("날짜 미정", r) for r in wish.itertuples()] if wish is not None else []
        cols = st.columns(2)
        for i, (when, r) in enumerate(rows):
            with cols[i % 2]:
                label = f"**{when}**  {r.제목}" + (f", {r.극장}" if r.극장 else "")
                if when == "날짜 미정":                  # 날짜가 없으면 티켓을 그릴 수 없어서 바로 고치기로
                    link(label, 'record', int(r.행), f"und_{r.행}",
                         help_text="누르면 기록 탭에서 고쳐요. 표를 잡으면 상태를 '예매·관람'으로 바꿔 주세요.")
                else:
                    tk_link(label, r.행, f"und_{r.행}")


def page_home(past, df):
    today = datetime.date.today()
    heading_section_css()
    ticket_css()
    nums = ticket_numbers(df)
    up = df[(df['날짜'] > today) | ((df['날짜'] == today) & ~df['미관람'].astype(bool))]   # 오늘 공연부터
    with st.container(key="secwrap_home"):
        layout = CFG.get('home_layout', '타임라인')
        if layout == RECAP or st.session_state.get('recap_once'):
            home_recap(past, df)
            return
        recap_banner(past)
        home_stats(past, df)
        {'회전문': home_revolving, '잔디': home_grass}.get(layout, home_timeline)(past, df, up, nums)
        st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
        home_rate()
        home_undecided()

        with section("연도별 관람과 최근 관람", "years", default=False) as opened:
            if opened:
                left, right = st.columns([3, 2])
                with left:
                    vbar(pd.DataFrame(sorted(Counter(past['연도']).items()), columns=['연도', '횟수']), '연도',
                         kind='year', key='home_years')
                with right:
                    st.markdown("**최근 관람**")
                    for r in past.tail(6).iloc[::-1].itertuples():
                        tk_link(f"**{r.날짜:%m.%d}** {r.제목}", r.행, f"recent_{r.행}", help_text=r.극장 or None)

        with section("많이 본 작품과 배우, 극장", "top") as opened:
            if opened:
                a, b, c = st.columns(3)
                with a:
                    st.markdown("**많이 본 작품**")
                    hbar(Counter(past['제목']), '작품', top=CFG.get('top_n', 10), kind='title', key='home_titles')
                with b:
                    st.markdown("**많이 본 배우**")
                    hbar(actor_counter(past), '배우', top=CFG.get('top_n', 10), kind='actor', key='home_actors')
                with c:
                    st.markdown("**많이 간 극장**")
                    hbar(Counter(past.loc[past['극장명'] != '', '극장명']), '극장', top=CFG.get('top_n', 10), kind='theater', key='home_theaters')



# ──────────────────────────────────────────────
# 페이지: 달력 (+ 월별 정산)
# ──────────────────────────────────────────────
def _cal_pick():
    v = str(st.session_state.get('cal_pick_in') or '')
    if ':' in v and v.split(':')[0].isdigit():
        open_ticket(int(v.split(':')[0]))


def _ticket_deco():
    """창은 조각(fragment)이라 창 안에서 별점·감상을 저장해도 뒤의 달력·홈은 그대로임.
    × 는 st.rerun() 으로 닫지만, Esc 나 바깥을 눌러 닫을 땐 아무 일도 안 일어나서 옛 화면이 남았음 →
    닫힐 때 앱 전체를 다시 그리게 (on_dismiss 가 없는 예전 Streamlit 이면 그냥 둠)"""
    try:
        return st.dialog(" ", width="medium", on_dismiss="rerun")
    except TypeError:
        return st.dialog(" ", width="medium")


@_ticket_deco()
def ticket_dialog(row, df, nonce=0):
    """누른 공연 하나를 티켓 모양으로만 띄움 (창 테두리·제목·버튼은 숨김). 달력·홈·통계 어디서든 open_ticket 으로"""
    s = st.session_state
    if tuple(s.get(k) for k in TK_NAV_KEYS) != s.get('tk_nav'):   # 제목·배우·고치기를 눌러 화면이 바뀜 → 창은 조각이라 앱 전체를 다시 그림
        st.rerun()
    group = s.get('tk_group') or [row]
    if row not in group:
        group = [row]
    idx = s.get('tk_idx', 0) % len(group)
    row = group[idx]
    plans = PLANS['dated']
    hit = df[df['행'] == row]
    if hit.empty and plans is not None and len(plans):
        hit = plans[plans['행'] == row]
    if hit.empty:
        st.caption("기록을 찾지 못했어요. 엑셀이 바뀌었으면 새로고침해 주세요.")
        return
    r = next(hit.itertuples())
    try:                                              # 창 안에서 별점·감상을 바꾸면 바로 보이게 (엑셀에서 다시 읽음)
        fresh, _, _ = load_data(EXCEL_PATH, os.path.getmtime(EXCEL_PATH))
        f = fresh[fresh['행'] == row]
        if len(f):
            r = r._replace(별점=f['별점'].iloc[0], 감상=f['감상'].iloc[0])
    except (OSError, AttributeError, ValueError):
        pass
    ticket_css()
    st.markdown("""<style>
    /* Streamlit 창은 긴 내용을 위해 위쪽에 붙어 뜸 → 티켓 창만 화면 가운데로 */
    [data-testid="stDialog"]:has(.st-key-tkdlg) { display:flex !important; align-items:center !important;
        justify-content:center !important; }
    [data-testid="stDialog"]:has(.st-key-tkdlg) > div { margin:auto !important; }
    [data-testid="stDialog"] div:has(> section[role="dialog"] .st-key-tkdlg) { width:min(620px, 94vw) !important;
        max-width:none !important; background:transparent !important; box-shadow:none !important; border:0 !important; }
    section[role="dialog"]:has(.st-key-tkdlg) { width:min(620px, 94vw) !important; max-width:none !important;
        background:transparent !important; box-shadow:none !important; border:0 !important; padding:0 !important; }
    section[role="dialog"]:has(.st-key-tkdlg) > button[aria-label="Close"],
    section[role="dialog"]:has(.st-key-tkdlg) > h2 { display:none !important; }
    section[role="dialog"]:has(.st-key-tkdlg) > div { padding:0 !important; margin:0 !important; }
    .st-key-tkdlg [data-testid="stElementContainer"]:has(span[data-open]),
    section[role="dialog"]:has(.st-key-tkdlg) [data-testid="stElementContainer"]:has(> div > [data-testid="stMarkdown"] style) {
        display:none !important; }   /* <style> 만 든 칸이 차지하던 틈 (숨겨도 스타일은 그대로 적용됨) */
    [data-testid="stDialog"] div:has(> section[role="dialog"] .st-key-tkdlg)::before,
    [data-testid="stDialog"] div:has(> section[role="dialog"] .st-key-tkdlg)::after { display:none !important; }
    .st-key-tkdlg [class*="st-key-tkhero"] { box-sizing:border-box !important; width:100% !important; max-width:100% !important;
        box-shadow:0 10px 36px rgba(30, 10, 20, 0.22); }
    .st-key-tkdlg [class*="st-key-tkboard"] { box-sizing:border-box !important; max-width:100% !important; }
    .st-key-tkdlg [class*="st-key-tktitle_hero"] { padding-right:40px; }
    .st-key-tkd_x { position:absolute !important; top:12px; right:12px; width:auto !important; z-index:3; }
    /* 별점 줄은 티켓 절취부 규칙(첫 칸 고정 폭, 점선)을 받지 않게 */
    .st-key-tkd_review [data-testid="stColumn"]:first-child { flex:0 0 auto !important; width:auto !important;
        min-width:0 !important; border-right:0 !important; }
    .st-key-tkd_review [data-testid="stColumn"]:last-child { padding-left:12px !important; }
    .st-key-tkd_x button { min-height:0; padding:4px; }
    .st-key-tkd_x button svg, .st-key-tkd_x button span { color:#A79DA1 !important; }
    .st-key-tkd_x button:hover span { color:#2A2830 !important; }
    .st-key-tkd_edit { margin-top:14px; align-items:center; }
    .st-key-tkd_pg { margin-top:6px; }
    .st-key-tkd_pg [data-testid="stElementContainer"] { width:auto !important; height:24px; display:flex; align-items:center; }
    .st-key-tkd_pg [data-testid="stMarkdownContainer"], .st-key-tkd_pg [data-testid="stMarkdown"] { margin:0 !important; }
    .st-key-tkd_pg button { min-height:0; padding:2px; }
    .st-key-tkd_pg button span { color:#8A7F83 !important; }
    .st-key-tkd_pg button:hover span { color:#2A2830 !important; }
    .tkd-pg { font-size:0.75rem; color:#8A7F83; font-variant-numeric:tabular-nums; white-space:nowrap; display:inline-block; transform:translateY(2px); }
    .st-key-tkd_edit button { min-height:0; padding:2px 6px; }
    .st-key-tkd_edit button p, .st-key-tkd_edit button span { font-size:0.75rem !important; color:#8A7F83 !important; }
    .st-key-tkd_edit button:hover p, .st-key-tkd_edit button:hover span { color:#2A2830 !important; }
    </style>""", unsafe_allow_html=True)
    with st.container(key="tkdlg"):
        # 같은 공연을 다시 열 때도 새 창으로 뜨게 (내용이 똑같으면 Streamlit 이 예전 창으로 여김)
        st.markdown(f"<span data-open='{nonce}' style='display:none'></span>", unsafe_allow_html=True)
        hero_ticket(r, ticket_numbers(df), popup=True, pager=(idx, len(group)))


def _as_int(v, default):
    """고르기 칸의 값을 숫자로. 월 칸은 '12월 (3편)'처럼 편수를 붙여 보여 주는데, 연도를 바꾸거나 기록이 늘어
    글자가 달라지면 Streamlit 이 옛 글자 그대로('12월 (3편)')를 값으로 돌려줌 → 앞의 숫자만 읽음"""
    if isinstance(v, int):
        return v
    m = re.match(r'\s*(\d+)', str(v or ''))
    return int(m.group(1)) if m else default


def page_calendar(past, df):
    st.title("관극 달력")
    today = datetime.date.today()
    s = st.session_state
    s['cal_y'] = _as_int(s.get('cal_y'), today.year)
    s['cal_m'] = min(12, max(1, _as_int(s.get('cal_m'), today.month)))

    plans = PLANS['dated']
    plan_years = set(plans['연도']) if plans is not None and len(plans) else set()
    # 내년은 늘 넣어 둠: 12월에 '다음 달'을 누르면 예매가 없어도 1월로 갈 수 있게
    years = sorted(set(df['연도']) | plan_years | {today.year, today.year + 1}, reverse=True)
    if s.cal_y not in years:
        s.cal_y = today.year
    month_counts = Counter((r.연도, r.월) for r in df.itertuples())

    def move(delta):
        y, m = _as_int(s.cal_y, today.year), _as_int(s.cal_m, today.month) + delta
        y, m = (y - 1, 12) if m < 1 else (y + 1, 1) if m > 12 else (y, m)
        if y in years:
            s.cal_y, s.cal_m = y, m

    def this_month():
        s.cal_y, s.cal_m = today.year, today.month

    c1, c2, c3, c4, c5 = st.columns([1, 1.2, 1.4, 1, 1])
    c1.button("◀ 이전 달", on_click=move, args=(-1,), key="cal_prev")
    c2.selectbox("연도", years, key="cal_y", format_func=lambda y: f"{y}년", label_visibility="collapsed")
    c3.selectbox("월", list(range(1, 13)), key="cal_m", label_visibility="collapsed",
                 format_func=lambda m: f"{m}월" + (f" ({month_counts[(s.cal_y, m)]}편)" if month_counts[(s.cal_y, m)] else ""))
    c4.button("다음 달 ▶", on_click=move, args=(1,), key="cal_next")
    c5.button("이번 달", on_click=this_month, key="cal_today")
    y, m = s.cal_y, s.cal_m

    month_df = df[(df['연도'] == y) & (df['월'] == m)]
    n_seen = int(((month_df['날짜'] <= today) & ~month_df['미관람'].astype(bool)).sum())
    n_plan = int((month_df['날짜'] > today).sum())
    total, n_priced, avg, n_free, saved = money(month_df)
    hide = hide_money()
    rr = rated_rows(month_df[(month_df['날짜'] <= today) & ~month_df['미관람'].astype(bool)])
    mc = st.columns(4 if hide else 6)
    mc[0].metric(f"{m}월 관람", f"{n_seen}회", f"예정 {n_plan}회" if n_plan else None, delta_color="off")
    if not hide:
        mc[1].metric(f"{m}월 지출", won(total) if n_priced else "-",
                     f"가격 기록 {n_priced}회" if n_priced else None, delta_color="off")
        mc[2].metric("회당 평균", won(avg) if avg else "-")
    mc[-3].metric("나눔·초대", f"{n_free}회" if n_free else "-",
                  f"아낀 금액 {won(saved)}" if saved and not hide else None, delta_color="off")
    mc[-2].metric(f"{m}월 평균 별점", f"★ {rr['별점'].mean():.1f}" if len(rr) else "-",
                  f"{len(rr)}회 남김" if len(rr) else None, delta_color="off")
    mc[-1].metric(f"{y}년 누적 관람", f"{int((past['연도'] == y).sum())}회")

    by_day = defaultdict(list)
    plans = PLANS['dated']
    if plans is not None and len(plans):
        plans = plans[(plans['연도'] == y) & (plans['월'] == m)]
        month_all = pd.concat([month_df, plans]).sort_values(['날짜', '시간', '행']) if len(plans) else month_df
    else:
        month_all = month_df
    # N회차: 같은 작품·같은 시즌에서 몇 번째 관람인지 (못 본 회차는 빼고, 예정은 넣어서 셈)
    nth = {}
    live = df[~df['미관람'].astype(bool)].sort_values(['날짜', '행'])
    for _, g in live.groupby(['제목', '시즌시작'], sort=False):
        if len(g) > 1:
            nth.update({int(rw): i for i, rw in enumerate(g['행'], 1)})
    for r in month_all.itertuples():
        kind = 'und' if r.미정 else 'plan' if r.날짜 > today else 'miss' if r.미관람 else ''
        head = (f"{r.시간} " if r.시간 else "") + r.제목
        rate = stars(r.별점).replace(" ", "") if kind == '' and pd.notna(r.별점) else ""
        n = nth.get(int(r.행)) if not r.미정 else None
        sub = " · ".join(x for x in (f"{n}회차" if n else "", ", ".join(r.배우목록)) if x)
        by_day[r.날짜.day].append((head, rate, sub, kind, int(r.행)))
    cells = []
    first = 6 if CFG.get('week_start') == '일' else 0       # 0 = 월요일 시작, 6 = 일요일 시작
    for week in calendar.Calendar(firstweekday=first).monthdayscalendar(y, m):
        tds = []
        for i, d in enumerate(week):
            wd = (first + i) % 7                               # 실제 요일 (월=0 … 일=6)
            if d == 0:
                tds.append("<td class='empty'></td>")
                continue
            color = '#d04848' if wd == 6 else '#3b6fb6' if wd == 5 else '#333'
            is_today = (y, m, d) == (today.year, today.month, today.day)
            pills = "".join(
                f"<div class='pill {kind}' data-row='{row}' title='{html.escape(' / '.join(x for x in (t, sub) if x))}'>"
                f"<div class='pt'><span class='tt'>{html.escape(t)}</span>"
                + (f"<span class='rs'>{rate}</span>" if rate else "") + "</div>"
                + (f"<div class='pa'>{html.escape(sub)}</div>" if sub else "") + "</div>"
                for t, rate, sub, kind, row in by_day.get(d, []))
            cls = "today" if is_today else ("has" if d in by_day else "")
            tds.append(f"<td class='{cls}'><div class='day' style='color:{color}'>{d}</div>{pills}</td>")
        cells.append("<tr>" + "".join(tds) + "</tr>")
    head = "".join(f"<th>{WEEKDAYS[(first + i) % 7]}</th>" for i in range(7))
    st.markdown(f"""
<style>
.mcal {{ width:100%; border-collapse:collapse; table-layout:fixed; }}
.mcal th {{ padding:6px; color:#777; font-weight:600; border-bottom:2px solid #eee; }}
.mcal td {{ height:96px; vertical-align:top; padding:4px; border:1px solid #f0f0f0; }}
.mcal td.has {{ background:{tint(ACCENT, 0.93)}; }}
.mcal td.today {{ outline:2px solid {ACCENT}; outline-offset:-2px; }}
.mcal td.empty {{ background:#fafafa; }}
.mcal .day {{ font-size:0.85em; font-weight:700; margin-bottom:2px; }}
.mcal .pill {{ cursor:pointer; transition:transform .12s; }}
.mcal .pill:hover {{ transform:translateY(-1px); box-shadow:0 2px 6px rgba(43,22,32,.18); }}
.mcal .pill {{ background:{ACCENT}; color:white; border-radius:6px; padding:1px 6px; margin-top:2px;
              font-size:0.75em; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
.mcal .pill.plan {{ background:white; color:{ACCENT}; border:1.5px dashed {ACCENT}; }}
.mcal .pill.miss {{ background:#ddd; color:#888; text-decoration:line-through; }}
.mcal .pill.und {{ background:white; color:#8A7F83; border:1.5px dotted #B8AEB2; }}
.mcal .pill .pt {{ display:flex; gap:4px; align-items:baseline; }}
.mcal .pill .tt {{ flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; }}
.mcal .pill .rs {{ flex-shrink:0; color:{RATE_GOLD}; font-weight:700; font-size:0.92em; }}
.mcal .pill .pa {{ font-size:0.86em; opacity:.82; overflow:hidden; text-overflow:ellipsis; }}
</style>
<div style='text-align:right;font-size:0.8em;color:#888;margin-bottom:4px'>
  <span style='background:{ACCENT};color:white;border-radius:4px;padding:0 6px'>관람</span> &nbsp;
  <span style='border:1.5px dashed {ACCENT};color:{ACCENT};border-radius:4px;padding:0 6px'>예정</span> &nbsp;
  <span style='background:#ddd;color:#888;border-radius:4px;padding:0 6px;text-decoration:line-through'>못 봄</span> &nbsp;
  <span style='border:1.5px dotted #B8AEB2;color:#8A7F83;border-radius:4px;padding:0 6px'>미정</span>
</div>
<table class='mcal'><tr>{head}</tr>{''.join(cells)}</table>
""", unsafe_allow_html=True)
    # 칸 안의 공연을 누르면 티켓 창: HTML 달력이라, 숨긴 입력칸에 '행:시각'을 넣어 앱에 알려 줌
    # (시각을 붙여서 같은 공연을 다시 눌러도 값이 바뀜)
    with st.container(key="calpicks"):
        st.text_input("cal", key="cal_pick_in", on_change=_cal_pick, label_visibility="collapsed")
    st.markdown("<style>.st-key-calpicks { position:fixed !important; top:0; left:0; width:1px !important; height:1px;"
                " overflow:hidden; opacity:0; pointer-events:none; }</style>", unsafe_allow_html=True)
    # 리스너는 부모 문서 쪽에 심음: iframe 안에서 단 리스너는 다른 화면에 갔다 오면 iframe 과 함께 죽어 버림
    run_js('''<script>
    const D = window.parent.document;
    if (!D.getElementById('cal-pick-js')) {
      const sc = D.createElement('script');
      sc.id = 'cal-pick-js';
      sc.textContent = `document.addEventListener('click', e => {
        const p = e.target.closest('.mcal .pill[data-row]');
        const inp = document.querySelector('.st-key-cal_pick_in input');
        if (!p || !inp) return;
        const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
        const se = document.scrollingElement, keep = se.scrollTop;
        inp.focus({ preventScroll: true });     // 숨긴 칸으로 화면이 끌려가지 않게
        set.call(inp, p.dataset.row + ':' + Date.now());
        inp.dispatchEvent(new Event('input', { bubbles: true }));
        inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
        inp.blur();
        se.scrollTop = keep;
      });`;
      D.head.appendChild(sc);
    }
    </script>''', "cal_js")

    with section(f"{m}월의 기록", "cal_list") as opened:
        if opened:
            if month_df.empty:
                st.caption("이 달에는 기록이 없어요.")
            else:
                records_table(with_status(month_df), name='cal', cols=('상태', '날짜', '제목', '배우', '극장', '자리', '별점', '할인', '가격'),
                              newest_first=False, key=f"cal_tbl_{y}_{m}")

    hide = hide_money()
    with section(f"{y}년 월별 정리" if hide else f"{y}년 월별 정산", "cal_settle") as opened:
        if opened:
            year_df = df[df['연도'] == y]
            rows = []
            for mm in range(1, 13):
                sub = year_df[year_df['월'] == mm]
                t, n, a, f, _ = money(sub)
                seen = int(((sub['날짜'] <= today) & ~sub['미관람'].astype(bool)).sum())
                rr = rated_rows(sub)
                rows.append({'월': f"{mm}월", '관람': seen, '예정': int((sub['날짜'] > today).sum()),
                             '지출': t, '회당 평균': a or 0, '나눔·초대': f,
                             '평균 별점': f"{rr['별점'].mean():.1f}" if len(rr) else ''})
            settle = pd.DataFrame(rows)
            order = [f"{i}월" for i in range(1, 13)]
            chart_data = settle.assign(연월=[(y, i) for i in range(1, 13)])
            a, b = st.columns([1, 1])
            with a:
                if hide:
                    vbar(chart_data[['월', '관람']].rename(columns={'관람': '횟수'}), '월', order=order, height=240,
                         kind='month_of_year', key=f"settle_n_{y}")
                else:
                    vbar(chart_data[['월', '지출']], '월', y='지출', order=order, fmt=',.0f', height=240,
                         kind='month_of_year', key=f"settle_{y}")
            with b:
                show = settle.copy()
                for col in ('지출', '회당 평균'):
                    show[col] = show[col].map(lambda v: won(v) if v else '')
                total_row = pd.DataFrame([{'월': '합계', '관람': settle['관람'].sum(), '예정': settle['예정'].sum(),
                                           '지출': won(settle['지출'].sum()), '회당 평균': '',
                                           '나눔·초대': settle['나눔·초대'].sum(),
                                           '평균 별점': (f"{rated_rows(year_df)['별점'].mean():.1f}"
                                                     if len(rated_rows(year_df)) else '')}])
                table = pd.concat([show, total_row])
                if hide:
                    table = table.drop(columns=['지출', '회당 평균'])
                stretch(st.dataframe, table, hide_index=True, height=490)


# ──────────────────────────────────────────────
# 페이지: 통계 (연도 + 지출)
# ──────────────────────────────────────────────
def revisit_table(sub_all, past_scope, key):
    today = datetime.date.today()
    rows = []
    for (title, start), cnt in Counter(zip(past_scope['제목'], past_scope['시즌시작'])).most_common():
        if cnt < 2:
            continue
        t_all = sub_all[(sub_all['제목'] == title) & (sub_all['시즌시작'] == start)]
        mine = past_scope[(past_scope['제목'] == title) & (past_scope['시즌시작'] == start)]
        total, n, avg, n_free, _ = money(t_all)
        nxt = t_all[t_all['날짜'] > today]
        rows.append({'제목': title, '시즌': mine['시즌'].iloc[0], '관람': cnt, **({} if hide_money() else
                     {'총액': won(total) if n else '', '회당 평균': won(avg) if avg else ''}),
                     '첫 관람': mine['날짜'].min(),
                     '최근 관람': mine['날짜'].max(),
                     '다음 관람': f"{dday(nxt['날짜'].iloc[0])} ({nxt['날짜'].iloc[0]:%m/%d})" if len(nxt) else ''})
    if not rows:
        st.caption("한 시즌에 두 번 이상 본 작품이 없어요.")
        return
    view = pd.DataFrame(rows)
    cfg = {c: st.column_config.DateColumn(c, format='YYYY-MM-DD') for c in ('첫 관람', '최근 관람')}

    def cb():
        cells = st.session_state.get(key, {}).get('selection', {}).get('cells') or []
        if cells:
            go('title', view.iloc[cells[0][0]]['제목'])
    stretch(st.dataframe, view, hide_index=True, column_config=cfg, key=key, on_select=cb, selection_mode='single-cell')


STAT_SCOPES = ["본 공연", "+ 예매한 공연", "+ 미정까지"]
SCOPE = {'i': 0}                    # 지금 화면(통계·탐색)이 어디까지 세는지
SCOPE_HELP = ("예매한 공연: 앞으로 볼 공연까지 다 봤다고 치고 세요. "
              "미정까지: 아직 표 없는 공연까지 다 본다면의 숫자예요. 통계와 탐색이 같은 설정을 써요.")


def scope_now(key):
    """화면을 그리기 전에 범위 읽기 (통계와 탐색이 같은 값을 이어 씀)"""
    s = st.session_state
    if s.get(key) not in STAT_SCOPES:
        s[key] = s.get('scope_keep', STAT_SCOPES[0])
    SCOPE['i'] = STAT_SCOPES.index(s[key])
    return SCOPE['i']


def _scope_keep(key):
    st.session_state['scope_keep'] = st.session_state.get(key) or STAT_SCOPES[0]


def scope_control(key):
    st.segmented_control("어디까지 셀까요", STAT_SCOPES, key=key, on_change=_scope_keep, args=(key,), help=SCOPE_HELP)


def scoped(past, df, scope, keep_und):
    """범위만큼 '본 공연'에 더함. _kind: seen / ahead(예매) / und(미정).
    keep_und: 미정 표시를 남김(탐색: 표에 '미정'으로, 지출에는 안 넣음) / 지움(통계: 예상 가격도 지출에)"""
    today = datetime.date.today()
    past = past.assign(_kind='seen')
    if scope >= 1:
        ahead = df[(df['날짜'] > today) & ~df['미관람'].astype(bool)].assign(_kind='ahead')
        past = pd.concat([past, ahead])
    plans = PLANS['dated']
    if scope == 2 and plans is not None and len(plans):
        pc = plans.assign(_kind='und') if keep_und else plans.assign(미정=False, _kind='und')
        past, df = pd.concat([past, pc]), pd.concat([df, pc])
    if scope:
        past = past.sort_values(['날짜', '행'], kind='stable')
        df = df.sort_values(['날짜', '행'], kind='stable')
    return past, df


def scope_info(n_ahead, n_und, n_wish):
    st.info(f"앞으로 볼 공연 {n_ahead}회" + (f", 미정 {n_und}회" if SCOPE['i'] == 2 else "")
            + "를 다 봤다고 치고 센 숫자예요." + (f" 날짜 미정 {n_wish}건은 날짜를 몰라서 뺐어요."
                                                if SCOPE['i'] == 2 and n_wish else ""), icon=":material/visibility:")


def visits_metric(col, sub, note=None):
    if SCOPE['i']:
        k = int((sub['_kind'] == 'seen').sum()) if '_kind' in sub else len(sub)
        col.metric("관람 횟수 (다 본다면)", f"{len(sub)}회", f"실제로 본 공연 {k}회" + (f", {note}" if note else ""),
                   delta_color="off")
    else:
        col.metric("관람 횟수", f"{len(sub)}회", note or None, delta_color="off")


def page_stats(past, df):
    st.title("통계")
    today = datetime.date.today()
    s = st.session_state
    # 범위: 본 공연만 / 앞으로 볼 예매분까지 / 아직 표 없는 미정까지 '다 본다면'
    scope = scope_now('stat_scope')
    wish = PLANS['wish']
    past, df = scoped(past, df, scope, keep_und=False)    # 통계는 미정의 예상 가격도 지출에
    years = sorted(set(past['연도']) | set(df['연도']), reverse=True)
    options = ["전체"] + years
    if s.get('stat_year') not in options:
        s.stat_year = years[0] if today.year not in years else today.year
    yc_, sc_ = st.columns([3, 2], vertical_alignment="bottom")
    with yc_:
        year = st.segmented_control("연도", options, key="stat_year", format_func=lambda v: v if v == "전체" else f"{v}년")
    with sc_:
        scope_control('stat_scope')
    if year is None:          # 선택된 버튼을 다시 눌러 해제한 경우
        year = "전체"
    if year == "전체":
        sub, sub_all, prev_actors = past, df, set()
    else:
        sub, sub_all = past[past['연도'] == year], df[df['연도'] == year]
        prev_actors = {a for lst in past.loc[past['연도'] < year, '배우목록'] for a in lst}
    actors = actor_counter(sub)
    new_actors = [a for a in actors if a not in prev_actors] if year != "전체" else []

    hide = hide_money()
    n_free = money(sub_all)[3]
    kinds = Counter(sub['_kind'])
    if scope:
        scope_info(kinds['ahead'], kinds['und'], len(wish) if wish is not None else 0)
    c = st.columns(5 if hide and n_free else 4)     # 지출을 가리면 나눔·초대를 같은 줄 끝에
    if scope:
        c[0].metric("관람 (다 본다면)", f"{len(sub)}회", f"실제로 본 공연 {kinds['seen']}회", delta_color="off")
    else:
        c[0].metric("관람", f"{len(sub)}회", f"예정 {int((sub_all['날짜'] > today).sum())}회"
                    if (sub_all['날짜'] > today).any() else None, delta_color="off")
    c[1].metric("작품", f"{sub['제목'].nunique()}편")
    c[2].metric("극장", f"{sub.loc[sub['극장명'] != '', '극장명'].nunique()}곳")
    c[3].metric("처음 본 배우" if year != "전체" else "만난 배우", f"{len(new_actors) if year != '전체' else len(actors)}명")
    if hide:
        if n_free:
            c[4].metric("나눔·초대", f"{n_free}회")
    else:
        spend_metrics(sub_all, f"{year}년 지출" if year != "전체" else "총 지출")
    if year != "전체" and year != s.get('cal_y'):
        s['cal_y'] = year          # 월 막대를 누르면 이 연도의 달력으로

    if year == "전체":
        with section("연도별 관람" if hide_money() else "연도별 관람과 지출", "st_trend") as opened:
            if opened:
                yc = Counter(sub['연도'])
                a, b = st.columns(2) if not hide_money() else (st.container(), None)
                with a:
                    vbar(pd.DataFrame(sorted(yc.items()), columns=['연도', '횟수']), '연도', kind='year', key='stat_years')
                if not hide_money():
                    with b:
                        ys = [(y, money(df[df['연도'] == y])[0]) for y in sorted(set(df['연도']))]
                        vbar(pd.DataFrame(ys, columns=['연도', '지출']), '연도', y='지출', fmt=',.0f', kind='year',
                             key='stat_years_won', color=tint(ACCENT, 0.4))
    else:
        with section("월별 관람" if hide_money() else "월별 관람과 지출", "st_trend") as opened:
            if opened:
                order = [f"{i}월" for i in range(1, 13)]
                mc = Counter(sub['월'])
                a, b = st.columns(2) if not hide_money() else (st.container(), None)
                with a:
                    vbar(pd.DataFrame([(f"{m}월", mc.get(m, 0)) for m in range(1, 13)], columns=['월', '횟수']), '월',
                         order=order, kind='month_of_year', key=f"stat_m_{year}")
                if not hide_money():
                    with b:
                        ms = [(f"{m}월", money(sub_all[sub_all['월'] == m])[0]) for m in range(1, 13)]
                        vbar(pd.DataFrame(ms, columns=['월', '지출']), '월', y='지출', order=order, fmt=',.0f',
                             kind='month_of_year', key=f"stat_mw_{year}", color=tint(ACCENT, 0.4))

    rating_section(sub, year, f"st_rate_{year}")

    with section("회전문 랭킹", "st_revisit") as opened:
        if opened:
            revisit_table(sub_all, sub, key=f"revisit_{year}")

    a, b = st.columns(2)
    with a:
        with section("작품", "st_titles") as opened:
            if opened:
                hbar(Counter(sub['제목']), '작품', top=CFG.get('top_n', 10), kind='title', key=f"st_t_{year}")
    with b:
        with section("배우", "st_actors") as opened:
            if opened:
                hbar(actors, '배우', top=CFG.get('top_n', 10), kind='actor', key=f"st_a_{year}")
    a, b = st.columns(2)
    with a:
        with section("극장", "st_theaters") as opened:
            if opened:
                hbar(Counter(sub.loc[sub['극장명'] != '', '극장명']), '극장', top=CFG.get('top_n', 10), kind='theater', key=f"st_th_{year}")
    if not hide_money():
        with b:
            with section("작품별 지출", "st_spend") as opened:
                if opened:
                    spend = Counter()
                    for r in sub_all[sub_all['가격'].notna()].itertuples():
                        spend[r.제목] += int(r.가격) - (0 if pd.isna(r.양도) else int(r.양도))
                    hbar(spend, '작품', top=CFG.get('top_n', 10), kind='title', key=f"st_sp_{year}", value_title='지출')
    if new_actors:
        with section(f"{year}년에 처음 본 배우 {len(new_actors)}명", "st_new", default=False) as opened:
            if opened:
                chips(new_actors, 'actor', f"new_actors_{year}")


# ──────────────────────────────────────────────
# 페이지: 탐색 (작품 | 배우 | 극장)
# ──────────────────────────────────────────────
def season_casting(df, title, start):
    """배역이 등록된 시즌의 [(배역, [배우])] — 등록 안 된 시즌은 [] (배역 통계는 등록된 시즌만)"""
    roles, casting = season_info(title, start)
    if casting:
        return casting
    if roles:
        return derived_casting(df[(df['제목'] == title) & (df['시즌시작'] == start)], roles)
    return []


def altair_fixed(chart, key=None):
    """폭을 칸 수에 맞춘 그래프 (컨테이너 너비로 늘리지 않음)"""
    try:
        st.altair_chart(chart, width="content", key=key)
    except TypeError:
        st.altair_chart(chart, use_container_width=False, key=key)


def role_assignments(df, seen, starts):
    """배역이 등록된 시즌(starts)의 기록마다 {배역: 배우} 와, 배역 순서대로 [(배역, [배우])] (여러 시즌이면 배역 이름으로 합침)"""
    castings = {st_: season_casting(df, seen['제목'].iloc[0], st_) for st_ in starts} if len(seen) else {}
    order = []
    for st_ in sorted(starts, reverse=True):                 # 최근 시즌의 배역 순서를 먼저
        for role, actors in castings.get(st_, []):
            if role not in [r for r, _ in order]:
                order.append((role, []))
            pool = dict(order)[role]
            pool.extend(a for a in actors if a not in pool)
    assigns = []
    for r in seen.itertuples():
        if r.시즌시작 not in castings or not r.배우목록:
            continue
        assigns.append(assign_roles(r.배우목록, r.배역지정, castings[r.시즌시작]))
    return assigns, order


ROLE_CARD_W = 300        # 배역 그래프 한 칸 너비 (px). 화면이 넓으면 한 줄에 여러 칸, 좁으면 아래로 내려감


def role_bars(assigns, order, key):
    """배역별 캐스트: 배역마다 누구를 몇 번 봤는지. 칸 너비를 고정하고 줄바꿈 → 화면 크기에 따라 한 줄에 2~4칸"""
    st.markdown(f"""<style>
    .st-key-rolegrid_{key} {{ flex-wrap:wrap !important; gap:18px 36px !important; align-items:flex-start; }}
    .st-key-rolegrid_{key} > div {{ flex:0 0 {ROLE_CARD_W}px !important; width:{ROLE_CARD_W}px !important; }}
    </style>""", unsafe_allow_html=True)
    with container(horizontal=True, key=f"rolegrid_{key}"):
        for i, (role, actors) in enumerate(order):
            with container(width=ROLE_CARD_W, key=f"rolecard_{key}_{i}"):
                st.markdown(f"**{role}**")
                cnt = Counter({a: sum(x.get(role) == a for x in assigns) for a in actors})
                hbar(cnt, '배우', top=len(actors), kind='actor', key=f"{key}_{i}_{role}")


def pair_table(assigns, order, key):
    """페어 표: 두 배역을 골라 같이 나온 회차를 본 횟수"""
    roles = [r for r, _ in order]
    a, b = st.columns(2)
    ra = a.selectbox("세로", roles, index=0, key=f"{key}_ra")
    rb = b.selectbox("가로", roles, index=1 if len(roles) > 1 else 0, key=f"{key}_rb")
    if ra == rb:
        return
    A, B = dict(order)[ra], dict(order)[rb]
    data = pd.DataFrame([(x, y, sum(s_.get(ra) == x and s_.get(rb) == y for s_ in assigns)) for x in A for y in B],
                        columns=[ra, rb, 'n'])
    top = max(1, int(data['n'].max()))
    data['lab'] = data['n'].map(lambda v: str(v) if v else '')
    base = alt.Chart(data).encode(
        x=alt.X(f'{rb}:N', sort=B, title=rb, axis=alt.Axis(orient='top', labelAngle=0, labelColor=INK, ticks=False,
                                                         domain=False, labelFontSize=chart_fs() + 1, titleColor=SUB)),
        y=alt.Y(f'{ra}:N', sort=A, title=ra, axis=alt.Axis(labelColor=INK, ticks=False, domain=False, titleAngle=0,
                                                         titleAlign='right', titleY=-8,
                                                         labelFontSize=chart_fs() + 1, titleColor=SUB)))
    rect = base.mark_rect(cornerRadius=5, stroke='#fff', strokeWidth=4).encode(   # 0 은 회색, 나머지는 같은 색의 농담
        color=alt.condition("datum.n == 0", alt.value('#F3EFF0'),
                            alt.Color('n:Q', scale=alt.Scale(domain=[1, max(2, top)], range=[tint(ACCENT, 0.72), ACCENT]),
                                      legend=None)),
        tooltip=[ra, rb, alt.Tooltip('n:Q', title='본 횟수')])
    text = base.mark_text(fontSize=chart_fs() + 2, fontWeight=600).encode(
        text='lab:N', color=alt.condition(f"datum.n > {top / 2}", alt.value('#fff'), alt.value(INK)))
    chart = (rect + text).properties(width=alt.Step(84), height=alt.Step(44)).configure(
        font=chart_font()).configure_view(stroke=None)
    altair_fixed(chart, key=f"{key}_hm")


def role_history(df, actor):
    """배우 화면: 배역이 등록된 시즌에서 이 배우를 어떤 배역으로 몇 번 봤는지"""
    today = datetime.date.today()
    seen = df[(df['날짜'] <= today) & ~df['미관람'].astype(bool) & df['배우목록'].map(lambda l: actor in l)]
    rows = Counter()
    memo = {}
    for r in seen.itertuples():
        k = (r.제목, r.시즌시작)
        if k not in memo:
            memo[k] = season_casting(df, *k)
        role = next((ro for ro, a in assign_roles(r.배우목록, r.배역지정, memo[k]).items() if a == actor), None)
        if role:
            rows[(r.제목, r.시즌, role)] += 1
    return [dict(작품=t, 시즌=s, 배역=role, 횟수=n) for (t, s, role), n in rows.most_common()]


def _season_write(fn, *args):
    try:
        fn(*args)
        st.rerun()
    except PermissionError:
        st.error("저장하지 못했어요. 엑셀에서 My_Musicals.xlsx 를 닫고 다시 눌러 주세요.")


def season_panel(df, title):
    """작품 화면의 '시즌과 배역': 시즌마다 배역·캐스팅 정하기, 앞 시즌과 합치기, 여기서 나누기"""
    g_all = df[df['제목'] == title].sort_values(['날짜', '행'])
    if g_all.empty:
        return
    seasons = list(dict.fromkeys(g_all['시즌시작']))
    st.markdown(f"""<style>
    [class*="st-key-spbox_"] {{ border:1px solid {PERF}; border-radius:12px; padding:14px 16px !important; }}
    .sp-h {{ font-family:var(--head-font) !important; font-weight:700; font-size:1.05rem; color:{INK}; }}
    .sp-h small {{ font-family:var(--body-font) !important; font-weight:400; font-size:0.8rem; color:{SUB}; margin-left:8px; }}
    .sp-cast {{ font-size:0.86rem; color:{INK}; line-height:1.7; margin-top:4px; }}
    .sp-cast b {{ display:inline-block; min-width:4.5em; color:{SUB}; font-weight:500; }}
    </style>""", unsafe_allow_html=True)
    st.caption("시즌은 '극장이 바뀌거나 120일 넘게 비면 새 시즌'으로 자동으로 나눠요. 틀렸으면 여기서 합치거나 나누면 돼요. "
               "저장은 엑셀의 '시즌' 시트에 들어가요.")
    for idx in range(len(seasons) - 1, -1, -1):              # 최근 시즌부터
        start = seasons[idx]
        g = g_all[g_all['시즌시작'] == start]
        roles, casting = season_info(title, start)
        key = f"sp{abs(hash((title, start))) % 10 ** 9}"
        with st.container(key=f"spbox_{key}"):
            last = g['날짜'].iloc[-1]
            st.markdown(f"<div class='sp-h'>{html.escape(g['시즌'].iloc[0])}<small>{len(g)}회, "
                        f"{start:%Y.%m.%d} ~ {last:%Y.%m.%d}</small></div>", unsafe_allow_html=True)
            if casting:
                st.markdown("<div class='sp-cast'>" + "<br>".join(
                    f"<b>{html.escape(r)}</b>{html.escape(', '.join(a))}" for r, a in casting) + "</div>", unsafe_allow_html=True)
            elif roles:
                st.markdown(f"<div class='sp-cast'><b>배역</b>{html.escape(', '.join(roles))}</div>", unsafe_allow_html=True)
            else:
                st.markdown("<div class='sp-cast' style='color:#A79DA1'>배역 정보 없음</div>", unsafe_allow_html=True)

            b1, b2, b3 = st.columns([1.3, 1.2, 2.2], vertical_alignment="bottom")
            editing = b1.toggle("배역·캐스팅 정하기", key=f"{key}_open")
            if idx > 0 and b2.button("앞 시즌과 합치기", key=f"{key}_merge", icon=":material/merge:"):
                _season_write(sheet_merge, title, start)
            dates = list(dict.fromkeys(d for d in g['날짜'] if d != start))
            if dates:
                with b3:
                    s1, s2 = st.columns([1.4, 1], vertical_alignment="bottom")
                    cut = s1.selectbox("여기서부터 새 시즌", dates, index=None, key=f"{key}_cutdate",
                                       format_func=lambda d: f"{d:%Y.%m.%d}", placeholder="나눌 날짜")
                    if s2.button("나누기", key=f"{key}_split", disabled=cut is None, icon=":material/call_split:"):
                        _season_write(sheet_split, title, cut)

            if editing:
                paste = st.text_area("캐스팅 공지 붙여넣기 (선택)", key=f"{key}_paste", height=110,
                                     placeholder="공지 글을 그대로 붙여 넣어도 돼요. 줄마다 첫 단어를 배역으로 읽어요.\n"
                                                 "제영: 이한별, 김이후, 정우연\n성시내: 최수진, 한재아, 효은")
                base = parse_casting(paste) if paste.strip() else (casting or derived_casting(g, roles))
                table = pd.DataFrame({'배역': [r for r, _ in base], '배우 (쉼표로)': [", ".join(a) for _, a in base]})
                if not paste.strip() and not casting:
                    st.caption("기록에 적은 순서로 미리 채웠어요. '1번째' 같은 칸을 실제 배역 이름으로 바꿔 주세요.")
                edited = stretch(st.data_editor, table, num_rows="dynamic", hide_index=True,
                                 key=f"{key}_tbl_{abs(hash(paste)) % 10 ** 6}")
                if st.button("이 시즌 캐스팅 저장", type="primary", key=f"{key}_save"):
                    new = [(str(r['배역']).strip(), split_cast(str(r['배우 (쉼표로)'] or '')))
                           for _, r in edited.iterrows() if str(r['배역'] or '').strip() not in ('', 'None', 'nan')]
                    if new:
                        _season_write(sheet_save_casting, title, start, new)
    if any(x['title'] == title and x['op'] for x in SEASON_ROWS):
        if st.button("나누기·합치기 모두 되돌리기 (자동으로 나눈 대로)", key=f"sp_reset_{abs(hash(title)) % 10 ** 9}",
                     icon=":material/undo:"):
            _season_write(sheet_reset_split, title)


def rated_rows(sub):
    return sub[sub['별점'].notna()] if '별점' in sub and len(sub) else sub.iloc[0:0]


def rating_line(sub):
    """'평균 별점 4.3 (8회), 최고의 회차 …' 한 줄 (작품·배우·극장 화면)"""
    rated = rated_rows(sub[sub['_kind'] == 'seen'] if '_kind' in sub else sub)
    if rated.empty:
        return
    best = rated.sort_values(['별점', '날짜'], ascending=[False, False]).iloc[0]
    st.markdown(f"<div style='margin:-6px 0 14px;color:{SUB};font-size:0.9rem'>평균 별점 "
                f"<b style='color:#C98A00'>{rated['별점'].mean():.1f}</b> ({len(rated)}회), 최고의 회차 "
                f"{best['날짜']:%Y.%m.%d} {html.escape(best['제목'])} {stars(best['별점'])}"
                + (f" “{html.escape(best['감상'])}”" if best['감상'] else "") + "</div>", unsafe_allow_html=True)


def avg_rating_by(rated, key_fn, min_n):
    """[(이름, 평균)] 평균 높은 순 (min_n 번 이상 별점을 준 것만)"""
    acc = defaultdict(list)
    for r in rated.itertuples():
        for k in key_fn(r):
            acc[k].append(float(r.별점))
    out = [(k, round(sum(v) / len(v), 2)) for k, v in acc.items() if len(v) >= min_n]
    return sorted(out, key=lambda x: (-x[1], x[0]))


def rating_rank(rated, key_fn, min_n):
    """[(이름, 평균, 별점 준 횟수)] 평균 높은 순 → 같으면 많이 본 순"""
    acc = defaultdict(list)
    for r in rated.itertuples():
        for k in key_fn(r):
            acc[k].append(float(r.별점))
    out = [(k, sum(v) / len(v), len(v)) for k, v in acc.items() if len(v) >= min_n]
    return sorted(out, key=lambda x: (-round(x[1], 2), -x[2], x[0]))


def star_meter(v, size=14):
    """다섯 개 별 위에 금색을 점수만큼만 덮음 (4.7 → 94%). 별 그림은 RATING_CSS 의 .smeter 에 있음"""
    bs = f"background-size:{size + 2}px {size}px"
    return (f"<span class='smeter' style='width:{(size + 2) * 5}px;height:{size}px;{bs}'>"
            f"<span style='width:{max(0, min(5, v)) / 5 * 100:.1f}%;{bs}'></span></span>")


RATING_CSS = """<style>
.smeter { position:relative; display:inline-block; background-repeat:repeat-x; vertical-align:-2px;
          background-image:url("%(star_e)s"); }
.smeter > span { position:absolute; left:0; top:0; height:100%%; background-repeat:repeat-x;
                 background-image:url("%(star_g)s"); }
.rsum { display:flex; gap:28px; align-items:center; padding:18px 22px; border-radius:14px; background:%(bg)s; }
.rsum .big { font-family:var(--head-font); font-size:3.4em; font-weight:700; line-height:1; color:%(ink)s; }
.rsum .sub { color:%(sub)s; font-size:0.85em; margin-top:6px; }
.rsum .facts { display:flex; gap:22px; margin-top:12px; font-size:0.85em; color:%(sub)s; }
.rsum .facts b { display:block; color:%(ink)s; font-size:1.25em; }
.rdist { flex:1; display:flex; flex-direction:column; gap:3px; min-width:0; }
.rdist .r { display:grid; grid-template-columns:2.2em 1fr 2.2em; gap:8px; align-items:center; font-size:0.8em; color:%(sub)s; }
.rdist .r .bar { height:9px; border-radius:5px; background:%(track)s; overflow:hidden; }
.rdist .r .bar > i { display:block; height:100%%; border-radius:5px; background:%(gold)s; }
.rdist .r .n { text-align:right; color:%(ink)s; font-weight:600; }
.rdist .r.zero .n { color:%(perf)s; font-weight:400; }
.rk { display:flex; flex-direction:column; }
.rk .row { display:grid; grid-template-columns:1.8em minmax(0,1fr) auto 2.4em 3em; gap:10px; align-items:center;
           padding:7px 10px; border-radius:9px; cursor:pointer; transition:background .12s; }
.rk .row:hover { background:%(hover)s; }
.rk .row + .row { border-top:1px solid #F2EEEF; }
.rk .row:hover, .rk .row:hover + .row { border-top-color:transparent; }
.rk .no { color:%(sub)s; font-size:0.85em; text-align:right; font-variant-numeric:tabular-nums; }
.rk .row.m1 .no, .rk .row.m2 .no, .rk .row.m3 .no { color:%(gold_d)s; font-weight:700; }
.rk .nm { color:%(ink)s; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.rk .v { font-weight:700; color:%(ink)s; text-align:right; font-variant-numeric:tabular-nums; }
.rk .c { color:%(sub)s; font-size:0.8em; text-align:right; }
.ryears { display:flex; gap:10px; flex-wrap:wrap; }
.ryears .y { padding:10px 14px; border-radius:10px; border:1px solid #EFEAEC; cursor:pointer; min-width:96px; }
.ryears .y:hover { background:%(hover)s; }
.ryears .y .yy { color:%(sub)s; font-size:0.8em; }
.ryears .y .vv { font-weight:700; font-size:1.25em; color:%(ink)s; margin:2px 0 3px; }
</style>"""


def rating_css():
    return RATING_CSS % dict(bg='#FAF7F8', ink=INK, sub=SUB, perf=PERF, track='#EDE8EA',
                             gold=ACCENT, gold_d=ACCENT, hover=tint(ACCENT, 0.93),
                             star_e=star_svg(RATE_EMPTY), star_g=star_svg(RATE_GOLD))


def rank_html(items, kind, unit="회"):
    """별점 순위 목록. 줄을 누르면 그 작품·배우 화면으로 (nav_bridge 가 받음). 같은 점수는 같은 등수"""
    rows, rank, prev = [], 0, None
    for i, (name, v, n) in enumerate(items, 1):
        if round(v, 2) != prev:
            rank, prev = i, round(v, 2)
        nm = html.escape(str(name))
        rows.append(f"<div class='row m{rank}' data-nav-k='{kind}' data-nav-v='{nm}' title='{nm}'>"
                    f"<span class='no'>{rank}</span><span class='nm'>{nm}</span>{star_meter(v)}"
                    f"<span class='v'>{v:.1f}</span><span class='c'>{n}{unit}</span></div>")
    return "<div class='rk'>" + "".join(rows) + "</div>"


_NAV = {'done': False}


def _nav_pick():
    v = str(st.session_state.get('nav_pick_in') or '')
    parts = v.split('|')
    if len(parts) >= 3 and parts[0] == 'ticket' and parts[1].replace(',', '').isdigit():
        open_ticket([int(x) for x in parts[1].split(',')])
    elif len(parts) >= 3 and parts[0] in ('title', 'actor', 'theater', 'year'):
        go(parts[0], '|'.join(parts[1:-1]))


def nav_bridge():
    """HTML 로 그린 목록의 줄을 누르면 화면 이동: 숨긴 입력칸에 '종류|이름|시각'을 넣어 앱에 알려 줌 (한 화면에 한 번만)"""
    if _NAV['done']:
        return
    _NAV['done'] = True
    box = st.container(key="navpicks")          # 입력칸·스타일·스크립트를 화면 밖 한 칸에 몰아서, 목록 위에 빈 줄이 안 생기게
    box.text_input("nav", key="nav_pick_in", on_change=_nav_pick, label_visibility="collapsed")
    box.markdown("<style>.st-key-navpicks { position:fixed !important; top:0; left:0; width:1px !important; height:1px;"
                 " overflow:hidden; opacity:0; pointer-events:none; }</style>", unsafe_allow_html=True)
    with box:
        _nav_js()


def _nav_js():
    run_js('''<script>
    const D = window.parent.document;
    if (!D.getElementById('nav-pick-js')) {
      const sc = D.createElement('script');
      sc.id = 'nav-pick-js';
      sc.textContent = `document.addEventListener('click', e => {
        const p = e.target.closest('[data-nav-k]');
        const inp = document.querySelector('.st-key-nav_pick_in input');
        if (!p || !inp) return;
        const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
        const se = document.scrollingElement, keep = se.scrollTop;
        inp.focus({ preventScroll: true });
        set.call(inp, p.dataset.navK + '|' + p.dataset.navV + '|' + Date.now());
        inp.dispatchEvent(new Event('input', { bubbles: true }));
        inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
        inp.blur();
        se.scrollTop = keep;
      });`;
      D.head.appendChild(sc);
    }
    </script>''', "nav_js")


def rating_section(sub, year, key):
    """통계의 '별점' 칸: 요약 카드(평균·별·분포) → 별점 높은 작품/배우 순위 → (전체일 때) 연도별 평균"""
    rated = rated_rows(sub)
    with section("별점", "st_rating", default=False) as opened:
        if not opened:
            return
        if rated.empty:
            st.caption("아직 별점을 남긴 공연이 없어요. 홈의 '별점을 기다리는 공연'이나 달력의 티켓에서 별을 눌러 보세요.")
            return
        nav_bridge()
        avg = rated['별점'].mean()
        vals = [round(float(v) * 2) / 2 for v in rated['별점']]
        cnt = Counter(vals)
        mode = max(cnt.items(), key=lambda kv: (kv[1], kv[0]))[0]
        steps = [x / 2 for x in range(10, 0, -1) if x / 2 >= min(vals)]      # 5 → 가장 낮게 준 점수까지만
        top = max(cnt.values())
        dist = "".join(f"<div class='r{' zero' if not cnt.get(x) else ''}'><span>{x:g}</span>"
                       f"<span class='bar'><i style='width:{cnt.get(x, 0) / top * 100:.0f}%'></i></span>"
                       f"<span class='n'>{cnt.get(x, 0)}</span></div>" for x in steps)
        st.markdown(rating_css() + f"""<div class='rsum'>
  <div>
    <div class='big'>{avg:.1f}</div>
    <div style='margin-top:8px'>{star_meter(avg, 20)}</div>
    <div class='sub'>{len(sub)}회 중 {len(rated)}회 남김</div>
    <div class='facts'><span>5점<b>{int((rated['별점'] >= 5).sum())}회</b></span>
      <span>가장 많이 준 점수<b>{mode:g}점</b></span>
      <span>가장 낮게<b>{rated['별점'].min():g}점</b></span></div>
  </div>
  <div class='rdist'>{dist}</div>
</div>""", unsafe_allow_html=True)
        best = rated.sort_values(['별점', '날짜'], ascending=[False, False]).iloc[0]
        b1, b2 = st.columns([0.16, 0.84], vertical_alignment="center")
        b1.caption("최고의 회차")
        with b2:
            tk_link(f"**{best['제목']}** {best['날짜']:%Y.%m.%d} {stars(best['별점'])}"
                    + (f" · “{best['감상']}”" if best['감상'] else ""), best['행'], f"{key}_best")

        top_n = CFG.get('top_n', 10)
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("**별점 높은 작품** <span style='color:#8A7F83;font-size:0.85em'>2회 이상 본 작품</span>",
                        unsafe_allow_html=True)
            items = rating_rank(rated, lambda r: [r.제목], 2)
            if items:
                st.markdown(rank_html(items[:top_n], 'title'), unsafe_allow_html=True)
            else:
                st.caption("아직 없어요.")
        with b:
            st.markdown("**별점 높은 배우** <span style='color:#8A7F83;font-size:0.85em'>3회 이상 본 배우</span>",
                        unsafe_allow_html=True)
            items = rating_rank(rated, lambda r: r.배우목록, 3)
            if items:
                st.markdown(rank_html(items[:top_n], 'actor'), unsafe_allow_html=True)
            else:
                st.caption("아직 없어요.")

        if year == "전체" and rated['연도'].nunique() > 1:
            st.markdown("**연도별 평균 별점**")
            g = rated.groupby('연도')['별점'].agg(['mean', 'size'])
            st.markdown("<div class='ryears'>" + "".join(
                f"<div class='y' data-nav-k='year' data-nav-v='{y}'><div class='yy'>{y}년 · {int(r['size'])}회</div>"
                f"<div class='vv'>{r['mean']:.1f}</div>{star_meter(r['mean'], 12)}</div>"
                for y, r in g.iterrows()) + "</div>", unsafe_allow_html=True)


def plans_where(fn):
    """미정 기록 중 조건에 맞는 것: (날짜 있는 것, 날짜도 미정인 것)"""
    out = []
    for key in ('dated', 'wish'):
        p = PLANS[key]
        if key == 'dated' and SCOPE['i'] == 2:            # '+ 미정까지'면 이미 기록에 섞여 있음
            out.append(None)
            continue
        out.append(p[p.apply(fn, axis=1)] if p is not None and len(p) else None)
    return out


def explore_table(rows, name, cols, key):
    """탐색의 기록 표. 오른쪽 위 '고치기'를 켜면 같은 줄들을 바로 고치는 표로 바뀜 (저장하면 다시 보기로)"""
    s = st.session_state
    mk = f"{key}_edit"
    if s.pop(f"{key}_edit_off", False):
        s[mk] = False
    switch = lambda: st.toggle("고치기", key=mk, help="이 표의 기록을 바로 고쳐요. 바뀐 칸을 확인한 뒤 저장해요.")
    if s.get(mk):
        table_editor(rows, ns=key, extra=switch, newest_first=False)
    else:
        records_table(rows, name=name, cols=cols, newest_first=False, key=key, extra=switch)


def with_plans(table_df, plans):
    """기록 표에 미정(날짜 있는 것)을 같이: 상태 칸에 '미정'"""
    if plans is None or plans.empty:
        return with_status(table_df)
    return with_status(pd.concat([table_df, plans]).sort_values(['날짜', '행'], kind='stable'))


def wish_links(wish, key):
    """날짜도 미정인 기록: 한 줄 안내 + 누르면 고치기"""
    if wish is None or wish.empty:
        return
    st.caption(f"날짜 미정 {len(wish)}건")
    for r in wish.itertuples():
        link(f"**{r.제목}**" + (f"  {r.극장}" if r.극장 else "") + (f"  {r.메모}" if r.메모 else ""), 'record', int(r.행),
             f"{key}_{r.행}")


EX_SORTS = ["많이 본 순", "별점 순"]


def landing_list(past, kind, counter, key):
    """탐색 첫 화면(작품·배우를 고르기 전)의 전체 목록. 별점 순이면 별점을 남긴 것만, 한 번 본 것까지 전부"""
    s = st.session_state
    s.setdefault('ex_sort', EX_SORTS[0])
    st.segmented_control("정렬", EX_SORTS, key="ex_sort", label_visibility="collapsed",
                         on_change=lambda: s.update(ex_sort=s.ex_sort or EX_SORTS[0]))
    if s.get('ex_sort') != "별점 순":
        hbar(counter, '작품' if kind == 'title' else '배우', top=None, kind=kind, key=key)
        return
    rated = rated_rows(past)
    items = rating_rank(rated, (lambda r: [r.제목]) if kind == 'title' else (lambda r: r.배우목록), 1)
    if not items:
        st.caption("아직 별점을 남긴 공연이 없어요. 홈의 '별점을 기다리는 공연'이나 달력의 티켓에서 별을 눌러 보세요.")
        return
    total = len(counter)
    st.caption(f"별점을 남긴 {len(items)}{'작품' if kind == 'title' else '명'}"
               + (f" (전체 {total}{'작품' if kind == 'title' else '명'} 중)" if total > len(items) else "")
               + " · 오른쪽 숫자는 별점을 준 횟수")
    nav_bridge()
    st.markdown(rating_css() + "<div style='max-width:760px'>" + rank_html(items, kind) + "</div>",
                unsafe_allow_html=True)


def view_musical(past, df):
    plan_titles = [t for k in ('dated', 'wish') if PLANS[k] is not None for t in PLANS[k]['제목']]
    titles = list(dict.fromkeys([t for t, _ in Counter(past['제목']).most_common()] + list(df['제목']) + plan_titles))
    title = pick("작품", titles, key="pick_title")
    if not title:
        landing_list(past, 'title', Counter(past['제목']), 'ex_titles')
        return
    sub, sub_all = past[past['제목'] == title], df[df['제목'] == title]
    pick_s = "전체"
    if sub_all.empty:                                      # 미정으로만 적어 둔 작품
        und, und_wish = plans_where(lambda r: r['제목'] == title)
        st.info("아직 보거나 예매한 기록이 없는 작품이에요. 미정으로 적어 둔 기록만 있어요.")
        if und is not None and len(und):
            records_table(with_status(und), cols=('상태', '날짜', '극장', '배우', '메모'), newest_first=False,
                          key=f"m_tbl_und_{abs(hash(title)) % 10 ** 8}")
        wish_links(und_wish, f"m_wish_{abs(hash(title)) % 10 ** 8}")
        return
    seasons = list(dict.fromkeys(sub_all.sort_values('날짜')['시즌']))
    if len(seasons) > 1:                                   # 시즌이 여럿이면 골라 보기 (기본: 전체)
        counts = Counter(sub['시즌'])
        pick_s = st.segmented_control("시즌", ["전체"] + seasons, key=f"m_season_{title}", default="전체",
                                      format_func=lambda v: v if v == "전체" else f"{v} ({counts.get(v, 0)}회)")
        if pick_s and pick_s not in seasons:          # 편수가 바뀌어 옛 글자 '2025.03 극장 (5회)'가 값으로 온 경우
            pick_s = next((x for x in seasons if str(pick_s).startswith(x + " (")), "전체")
        if pick_s and pick_s != "전체":
            sub, sub_all = sub[sub['시즌'] == pick_s], sub_all[sub_all['시즌'] == pick_s]
    c = st.columns(4)
    n_free = int((sub['가격'] == 0).sum())                          # 본 공연 중 가격 0원 = 나눔·초대
    is_und = sub_all['미정'].astype(bool)
    n_plan = int(((sub_all['날짜'] > datetime.date.today()) & ~is_und).sum())
    und, und_wish = plans_where(lambda r: r['제목'] == title)
    if pick_s != "전체" and und is not None:
        und = und[und['시즌'] == pick_s]
    n_und = int(is_und.sum()) + (0 if und is None else len(und)) + (0 if und_wish is None else len(und_wish))
    note = ", ".join(x for x in (f"나눔·초대 {n_free}회" if n_free else "", f"예정 {n_plan}회" if n_plan else "",
                                 f"미정 {n_und}회" if n_und else "") if x)
    visits_metric(c[0], sub, note)
    real = sub[sub['_kind'] == 'seen'] if '_kind' in sub else sub      # 첫·마지막은 실제로 본 공연으로
    if len(real):
        c[1].metric("첫 관람", f"{real['날짜'].iloc[0]:%Y.%m.%d}")
        c[2].metric("마지막 관람", f"{real['날짜'].iloc[-1]:%Y.%m.%d}")
    total, n, avg, n_free, _ = money(sub_all)
    if n and not hide_money():
        c[3].metric("쓴 금액", won(total), f"회당 {won(avg)}" if avg else None, delta_color="off")
    rating_line(real)

    with section("시즌과 배역", "m_season", default=False) as opened:
        if opened:
            season_panel(df, title)

    # 배역 통계: 배역이 등록된 시즌만. 위에서 시즌을 골랐으면 그 시즌, '전체'면 등록된 시즌 전부를 합쳐서
    starts = list(dict.fromkeys(sub_all.sort_values('날짜')['시즌시작']))
    registered = [st_ for st_ in starts if season_casting(df, title, st_)]
    if registered:
        assigns, order = role_assignments(df, sub, registered)
        skey = f"rs{abs(hash((title, tuple(registered)))) % 10 ** 8}"
        with section("배역별 캐스트", "m_roles") as opened:
            if opened:
                role_bars(assigns, order, skey)
        if len(order) > 1:
            with section("페어 표", "m_pairs") as opened:
                if opened:
                    pair_table(assigns, order, skey)

    a, b = st.columns(2)
    with a:
        with section("배우별", "m_actors") as opened:
            if opened:
                hbar(actor_counter(sub), '배우', top=None, kind='actor', key=f"m_act_{title}")
                by_actor = avg_rating_by(rated_rows(sub), lambda r: r.배우목록, 2)
                if by_actor:
                    st.markdown("**이 작품에서 별점이 높았던 배우** (2회 이상)")
                    hbar(by_actor, '배우', top=None, kind='actor', key=f"m_act_r_{title}", value_title='평균', fmt='.1f',
                         domain_max=5.6)
    with b:
        with section("연도별", "m_years") as opened:
            if opened:
                vbar(pd.DataFrame(sorted(Counter(sub['연도']).items()), columns=['연도', '횟수']), '연도', height=200,
                     kind='year', key=f"m_year_{title}")
        with section("극장", "m_theaters") as opened:
            if opened:
                chips([t for t, _ in Counter(sub.loc[sub['극장'] != '', '극장']).most_common()], 'theater', f"m_th_{title}")
    with section("전체 기록", "m_records") as opened:
        if opened:
            explore_table(with_plans(sub_all, und), 'ex_title', ('상태', '날짜', '배우', '자리', '별점', '감상', '할인', '가격', '이벤트', '메모', '극장'),
                          f"m_tbl_{title}")
            wish_links(und_wish, f"m_wish_{abs(hash(title)) % 10 ** 8}")


def actor_rating_section(past, df, actor):
    """배우 화면의 '별점' 칸: 이 배우가 나온 날 vs 다른 날, 작품별, 궁합 좋은 상대, 배역별"""
    seen_all = past[past['_kind'] == 'seen'] if '_kind' in past else past
    rated_all = rated_rows(seen_all)
    on = lambda l: actor in l
    mine = rated_all[rated_all['배우목록'].map(on)] if len(rated_all) else rated_all
    if mine.empty:
        return
    akey = abs(hash(actor)) % 10 ** 8
    with section("별점", "a_rating", default=False) as opened:
        if not opened:
            return
        # 1. 같은 작품 안에서 이 배우가 나온 날과 안 나온 날
        rows, diffs = [], []
        for t, g in rated_all[rated_all['제목'].isin(set(mine['제목']))].groupby('제목'):
            has = g['배우목록'].map(on)
            yes, no = g.loc[has, '별점'], g.loc[~has, '별점']
            if len(yes) >= 2 and len(no) >= 2:
                d = yes.mean() - no.mean()
                rows.append({'작품': t, '이 배우 회차': f"{yes.mean():.1f} ({len(yes)}회)",
                             '다른 회차': f"{no.mean():.1f} ({len(no)}회)", '차이': round(d, 1)})
                diffs.append((d, len(yes) + len(no)))
        st.markdown("**이 배우가 나온 날 vs 다른 날** (같은 작품에서, 양쪽 다 2회 이상 별점을 남긴 작품만)")
        if rows:
            avg_d = sum(d * n for d, n in diffs) / sum(n for _, n in diffs)
            color = "#2E7D5B" if avg_d > 0.05 else "#B5485D" if avg_d < -0.05 else SUB
            st.markdown(f"<div style='font-size:1.05rem;margin:2px 0 8px'>이 배우가 나오면 평균 "
                        f"<b style='color:{color};font-size:1.35rem'>{avg_d:+.1f}점</b></div>", unsafe_allow_html=True)
            tv = pd.DataFrame(rows).sort_values('차이', ascending=False)
            tk = f"a_vs_{akey}"

            def _vcb():
                cells = st.session_state.get(tk, {}).get('selection', {}).get('cells') or []
                if cells:
                    go('title', tv.iloc[cells[0][0]]['작품'])
            stretch(st.dataframe, tv, hide_index=True, key=tk, on_select=_vcb, selection_mode='single-cell',
                    column_config={'차이': st.column_config.NumberColumn('차이', format='%+.1f')})
        else:
            st.caption("같은 작품에서 이 배우가 안 나온 회차와 비교할 만큼 별점이 쌓이지 않았어요.")
        a, b = st.columns(2)
        with a:
            st.markdown("**작품별 평균 별점**")
            hbar(avg_rating_by(mine, lambda r: [r.제목], 1), '작품', top=None, kind='title', key=f"a_rt_{akey}",
                 value_title='평균', fmt='.1f', domain_max=5.6)
        with b:
            st.markdown("**궁합 좋은 상대 배우** (같은 무대 2회 이상, 별점 순)")
            hbar(avg_rating_by(mine, lambda r: [x for x in r.배우목록 if x != actor], 2), '배우', top=None, kind='actor',
                 key=f"a_ra_{akey}", value_title='평균', fmt='.1f', domain_max=5.6)
        # 4. 배역별 (캐스팅을 등록한 시즌만)
        acc, memo = defaultdict(list), {}
        for r in mine.itertuples():
            k = (r.제목, r.시즌시작)
            if k not in memo:
                memo[k] = season_casting(df, *k)
            role = next((ro for ro, a in assign_roles(r.배우목록, r.배역지정, memo[k]).items() if a == actor), None)
            if role:
                acc[(r.제목, role)].append(float(r.별점))
        if acc:
            st.markdown("**배역별 평균 별점** (캐스팅을 등록한 시즌만)")
            rv = pd.DataFrame([{'작품': t, '배역': role, '평균 별점': round(sum(v) / len(v), 1), '회차': len(v)}
                               for (t, role), v in acc.items()]).sort_values('평균 별점', ascending=False)
            stretch(st.dataframe, rv, hide_index=True,
                    column_config={'평균 별점': st.column_config.NumberColumn('평균 별점', format='%.1f'),
                                   '회차': st.column_config.NumberColumn('회차', format='%d회')})


def view_actor(past, df):
    counts = actor_counter(past)
    names = list(dict.fromkeys([a for a, _ in counts.most_common()] + [a for l in df['배우목록'] for a in l]))
    actor = pick("배우", names, key="pick_actor")
    if not actor:
        landing_list(past, 'actor', counts, 'ex_actors')
        return
    has = lambda lst: actor in lst
    sub, sub_all = past[past['배우목록'].map(has)], df[df['배우목록'].map(has)]
    today = datetime.date.today()
    c = st.columns(4)
    visits_metric(c[0], sub)
    c[1].metric("본 작품", f"{sub['제목'].nunique()}편")
    rating_line(sub)
    total, n, avg, n_free, _ = money(sub_all)
    if n and not hide_money():
        c[2].metric("이 배우 공연에 쓴 돈", won(total), f"가격 기록 {n}회", delta_color="off")
        c[3].metric("회당 평균", won(avg) if avg else "-")
    real = sub[sub['_kind'] == 'seen'] if '_kind' in sub else sub
    if len(real):
        first, last = real.iloc[0], real.iloc[-1]
        d = st.columns(4)
        d[0].metric("첫 관람", f"{first['날짜']:%Y.%m.%d}", f"{(today - first['날짜']).days}일 전", delta_color="off")
        with d[1]:
            st.caption("첫 작품")
            link(f"**{first['제목']}**", 'title', first['제목'], "act_first")
        d[2].metric("최근 관람", f"{last['날짜']:%Y.%m.%d}", f"{(today - last['날짜']).days}일 전", delta_color="off")
        with d[3]:
            st.caption("최근 작품")
            link(f"**{last['제목']}**", 'title', last['제목'], "act_last")
    up = sub_all[(sub_all['날짜'] > today) & ~sub_all['미정'].astype(bool)]
    und, und_wish = plans_where(lambda r: actor in r['배우목록'])
    und_info = sub_all[sub_all['미정'].astype(bool)] if SCOPE['i'] == 2 else und    # 범위에 섞였으면 거기서
    und_up = und_info[und_info['날짜'] >= today] if und_info is not None else None
    parts = [f"**{r.제목}** {r.날짜:%m/%d} ({dday(r.날짜)})" for r in up.itertuples()]
    parts += [f"**{r.제목}** {r.날짜:%m/%d} (미정)" for r in und_up.itertuples()] if und_up is not None else []
    parts += [f"**{r.제목}** (날짜 미정)" for r in und_wish.itertuples()] if und_wish is not None else []
    if parts:
        st.info("이 배우가 나오는 볼 예정 공연: " + ", ".join(parts))

    history = role_history(df, actor)
    if history:
        with section("배역 이력", "a_roles") as opened:
            if opened:
                hv = pd.DataFrame(history)
                hkey = f"a_roles_{abs(hash(actor)) % 10 ** 8}"

                def _hcb():
                    cells = st.session_state.get(hkey, {}).get('selection', {}).get('cells') or []
                    if cells:
                        go('title', hv.iloc[cells[0][0]]['작품'])
                stretch(st.dataframe, hv, hide_index=True, key=hkey, on_select=_hcb, selection_mode='single-cell',
                        column_config={'횟수': st.column_config.NumberColumn('횟수', format='%d회')})

    actor_rating_section(past, df, actor)

    a, b = st.columns(2)
    with a:
        with section("작품별", "a_titles") as opened:
            if opened:
                hbar(Counter(sub['제목']), '작품', top=None, kind='title', key=f"a_t_{actor}")
        with section("극장별", "a_theaters") as opened:
            if opened:
                hbar(Counter(sub.loc[sub['극장명'] != '', '극장명']), '극장', top=None, kind='theater', key=f"a_th_{actor}")
    with b:
        with section("연도별", "a_years") as opened:
            if opened:
                vbar(pd.DataFrame(sorted(Counter(sub['연도']).items()), columns=['연도', '횟수']), '연도', height=200,
                     kind='year', key=f"a_y_{actor}")
        with section("함께 자주 본 배우", "a_partners") as opened:
            if opened:
                partners = Counter(x for lst in sub['배우목록'] for x in lst if x != actor)
                hbar(partners, '배우', top=None, kind='actor', key=f"a_p_{actor}")
    with section("전체 기록", "a_records") as opened:
        if opened:
            explore_table(with_plans(sub_all, und), 'ex_actor', ('상태', '날짜', '제목', '배우', '극장', '자리', '별점', '가격', '이벤트'),
                          f"a_tbl_{actor}")
            wish_links(und_wish, f"a_wish_{abs(hash(actor)) % 10 ** 8}")


def top_with_ties(counter, n=3):
    result, rank, last = [], 0, None
    for name, count in counter.most_common():
        if count != last:
            rank, last = rank + 1, count
        if rank > n:
            break
        result.append((name, count))
    return result


SEAT_PATTERNS = [
    (re.compile(r'^([A-Z]{1,2})\s*열?\s*0*(\d{1,3})(?:번)?$'), lambda m: ('', m.group(1), int(m.group(2)))),
    (re.compile(r'^([A-Z가-힣]{1,3})구역\s*(\d+)열\s*(\d+)'), lambda m: (m.group(1) + '구역', f"{int(m.group(2))}열", int(m.group(3)))),
    (re.compile(r'^(\d+)열\s*(\d+)'), lambda m: ('', f"{int(m.group(1))}열", int(m.group(2)))),
]


def parse_seat(seat):
    """'C13' / '2층 O06' / 'B구역 2열 3' → (구역, 열, 번호)"""
    s = str(seat or '').strip()
    floor = ''
    m = re.match(r'^(\d)층\s*', s)
    if m:
        floor, s = m.group(1) + '층 ', s[m.end():]
    s = re.sub(r'\s*\(.*\)$', '', s)
    for pat, fn in SEAT_PATTERNS:
        m = pat.match(s)
        if m:
            zone, row, num = fn(m)
            return (floor + zone).strip(), row, num
    return None


def seat_heatmap(hsub, key):
    parsed = [(p, r.제목) for r in hsub.itertuples() if (p := parse_seat(r.자리))]
    if len(parsed) < 3:
        return False
    cnt = Counter(f"{z} {row}".strip() + "|" + str(n) for (z, row, n), _ in parsed)
    data = pd.DataFrame([(k.split('|')[0], int(k.split('|')[1]), v) for k, v in cnt.items()], columns=['열', '번호', '횟수'])
    row_order = sorted(data['열'].unique(), key=lambda x: (x.split()[0] if ' ' in x else '', len(x.split()[-1]), x))
    chart = (alt.Chart(data).mark_rect(cornerRadius=3)
             .encode(x=alt.X('번호:O', title='좌석 번호', axis=alt.Axis(labelAngle=0, labelOverlap=False)),
                     y=alt.Y('열:N', sort=row_order, title=None, axis=alt.Axis(labelLimit=0, labelOverlap=False)),
                     color=alt.Color('횟수:Q', scale=alt.Scale(range=[tint(ACCENT, 0.8), ACCENT]), legend=None),
                     tooltip=['열', '번호', '횟수'])
             .properties(height=max(120, 24 * len(row_order))))
    text = alt.Chart(data).mark_text(color='white', fontSize=10).encode(
        x=alt.X('번호:O'), y=alt.Y('열:N', sort=row_order), text='횟수:Q')
    stretch(st.altair_chart, (chart + text).configure(font=chart_font()))
    return True




def medal_cards(top, total, place, key):
    """TOP 3 (동률 포함) 메달 카드. 이름을 누르면 배우 화면으로"""
    if not top:
        st.caption("배우 기록이 없어요.")
        return
    st.markdown(f"""<style>
    [class*="st-key-{key}_card"] {{ background:{tint(ACCENT, 0.95)}; border-color:{tint(ACCENT, 0.82)} !important; }}
    [class*="st-key-{key}_card"] button[kind="tertiary"] p {{ font-size:1.35rem; font-weight:800; color:#31333F; }}
    [class*="st-key-{key}_card"] button[kind="tertiary"]:hover p {{ color:{ACCENT}; }}
    .medal-n {{ font-size:1.05rem; font-weight:700; color:{ACCENT}; }}
    .medal-bar {{ height:8px; border-radius:4px; background:{tint(ACCENT, 0.84)}; margin:6px 0 4px; }}
    .medal-bar > div {{ height:100%; border-radius:4px; background:{ACCENT}; }}
    .medal-sub {{ font-size:0.8rem; color:#888; }}
    .medal-rank {{ font-family:var(--head-font) !important; font-size:1.9rem; font-weight:700; line-height:1; color:#9a8c90;
                   margin-right:3px; }}
    .medal-rank.first {{ color:{ACCENT}; }}
    </style>""", unsafe_allow_html=True)
    best = top[0][1]
    rank, last, ranked = 0, None, []
    for name, cnt in top:
        if cnt != last:
            rank, last = rank + 1, cnt
        ranked.append((rank, name, cnt))
    per_row = max(3, min(len(ranked), 4))
    for start in range(0, len(ranked), per_row):
        cols = st.columns(per_row)
        for i, (col, (rank, name, cnt)) in enumerate(zip(cols, ranked[start:start + per_row]), start=start):
            with col.container(border=True, key=f"{key}_card_{i}"):
                st.markdown(f"<span class='medal-rank{' first' if rank == 1 else ''}'>{rank}</span>"
                            f"<span class='medal-sub'>위</span>", unsafe_allow_html=True)
                link(name, 'actor', name, f"{key}_go_{i}", help_text="배우 화면으로")
                st.markdown(f"<div class='medal-n'>{cnt}회</div>"
                            f"<div class='medal-bar'><div style='width:{cnt / best * 100:.0f}%'></div></div>"
                            f"<div class='medal-sub'>{place} 관람의 {cnt / total * 100:.0f}%</div>",
                            unsafe_allow_html=True)


def view_theater(past, df):
    has = past[past['극장명'] != '']
    counts = Counter(has['극장명'])
    names = list(dict.fromkeys([t for t, _ in counts.most_common()] + [t for t in df['극장명'] if t]))
    theater = pick("극장", names, key="pick_theater")
    if not theater:
        hbar(counts, '극장', top=None, kind='theater', key='ex_theaters')
        return
    sub = has[has['극장명'] == theater]
    sub_all = df[df['극장명'] == theater]
    und, und_wish = plans_where(lambda r: r['극장명'] == theater)
    n_und = (int(sub_all['미정'].astype(bool).sum()) + (0 if und is None else len(und))
             + (0 if und_wish is None else len(und_wish)))
    c = st.columns(4)
    visits_metric(c[0], sub, f"미정 {n_und}회" if n_und else None)
    c[1].metric("관", f"{sub['관'].nunique()}개")
    rating_line(sub)
    c[2].metric("본 작품", f"{sub['제목'].nunique()}편")
    total, n, avg, *_ = money(sub_all)
    if n and not hide_money():
        c[3].metric("쓴 금액", won(total), f"회당 {won(avg)}" if avg else None, delta_color="off")


    for hall, hsub in sorted(sub.groupby('관'), key=lambda x: -len(x[1])):
        with st.expander(f"{hall} ({len(hsub)}회)", expanded=len(sub['관'].unique()) == 1):
            a, b = st.columns(2)
            with a:
                st.markdown("**작품별**")
                hbar(Counter(hsub['제목']), '작품', top=None, kind='title', key=f"th_t_{theater}_{hall}")
            with b:
                st.markdown("**좌석 히트맵** (자주 앉은 자리일수록 진하게)")
                if not seat_heatmap(hsub, f"heat_{theater}_{hall}"):
                    seats = Counter(s for s in hsub['자리'] if s)
                    st.caption("히트맵을 그릴 만큼 자리 기록이 없어요." + (
                        " 앉아 본 자리: " + ", ".join(f"{s}({c})" if c > 1 else s for s, c in seats.most_common())
                        if seats else ""))
            st.markdown("**기록**")
            h_und = und[und['관'] == hall] if und is not None else None
            explore_table(with_plans(hsub, h_und), 'ex_theater', ('상태', '날짜', '제목', '배우', '자리', '가격'),
                          f"th_tbl_{theater}_{hall}")

    heading_section_css()
    with st.container(key="secwrap_theater"):
        with section("자주 본 배우", "th_actors") as opened:
            if opened:
                medal_cards(top_with_ties(actor_counter(sub)), len(sub), theater, f"medal{abs(hash(theater)) % 10**8}")


EXPLORE_PICK = {"작품": "pick_title", "배우": "pick_actor", "극장": "pick_theater"}


def _explore_cb():
    """작품·배우·극장 버튼: 누르면 그 탭의 첫 화면(목록)으로. 이미 고른 버튼을 다시 눌러도 첫 화면으로"""
    s = st.session_state
    v = s.get('explore')
    if v is None:                                     # 고른 버튼을 다시 누르면 선택이 풀림 → 원래 탭으로 되돌림
        v = s.get('_explore_last', EXPLORE[0])
        s['explore'] = v
    s[EXPLORE_PICK[v]] = None


def page_explore(past, df):
    st.title("탐색")
    st.session_state.setdefault('explore', EXPLORE[0])
    scope = scope_now('ex_scope')
    a, b = st.columns([3, 2], vertical_alignment="bottom")
    with a:
        view = st.segmented_control("보기", EXPLORE, key="explore", on_change=_explore_cb, label_visibility="collapsed")
    with b:
        scope_control('ex_scope')
    if view is None:
        view = EXPLORE[0]
    st.session_state['_explore_last'] = view
    # 탐색은 미정을 표에 '미정'으로 남기고(지출에는 안 넣음), 배역·페어·히트맵·순위에는 범위만큼 같이 셈
    past, df = scoped(past, df, scope, keep_und=True)
    if scope:
        k = Counter(past['_kind'])
        scope_info(k['ahead'], k['und'], len(PLANS['wish']) if PLANS['wish'] is not None else 0)
    {"작품": view_musical, "배우": view_actor, "극장": view_theater}[view](past, df)


# ──────────────────────────────────────────────
# 페이지: 기록 (전체 표 + 추가·수정)
# ──────────────────────────────────────────────
NEW_TITLE = "＋ 새 작품 직접 입력"


def due_inputs(key, due_text=''):
    due = parse_due(due_text)
    a1, a2, a3 = st.columns([1, 1, 1])
    pay_on = a1.checkbox("입금 대기 (홈에 마감 알림)", due is not None, key=key + "_payon")
    pay_d = a2.date_input("입금 마감일", (due or datetime.datetime.now()).date(), key=key + "_payd",
                          disabled=not pay_on, format="YYYY-MM-DD")
    pay_t = a3.text_input("입금 마감 시각", due.strftime('%H:%M') if due else '23:59', key=key + "_payt",
                          disabled=not pay_on)
    if not pay_on:
        return ''
    try:
        t = datetime.datetime.strptime(pay_t.strip(), "%H:%M").time()
    except ValueError:
        t = datetime.time(23, 59)
    return format_due(datetime.datetime.combine(pay_d, t))


STATUS_NORMAL, STATUS_UNDECIDED, STATUS_MISSED = "예매·관람", "미정", "못 봄"
STATUS_OPTIONS = [STATUS_NORMAL, STATUS_UNDECIDED, STATUS_MISSED]
COMMON_TIMES = ['14:00', '15:00', '16:00', '18:00', '19:00', '19:30', '20:00']


def record_form(df, rec=None):
    """rec 가 있으면 수정, 없으면 새 기록"""
    editing = rec is not None
    k = f"f{int(rec['행'])}" if editing else "fnew"
    if editing:
        title = st.text_input("작품", rec['제목'], key=k + "_title")
    else:
        recent_titles = list(dict.fromkeys(df['제목'].iloc[::-1]))
        choice = st.selectbox("작품", [NEW_TITLE] + recent_titles, index=None, key=k + "_choice",
                              placeholder="작품을 고르거나 검색하세요 (최근 본 순)")
        if choice is None:
            st.caption("예전에 본 작품을 고르면 극장과 배우 목록을 자동으로 채워 드려요.")
            return
        title = st.text_input("새 작품 제목", key=k + "_newtitle").strip() if choice == NEW_TITLE else choice
    hist = df[df['제목'] == title] if title else df.iloc[0:0]

    # 상태: 예매했거나 본 공연 / 아직 표 없음(미정) / 못 봄(미관람)
    now_status = (STATUS_UNDECIDED if editing and bool(rec.get('미정', False))
                  else STATUS_MISSED if editing and bool(rec['미관람']) else STATUS_NORMAL)
    status = st.segmented_control("상태", STATUS_OPTIONS, default=now_status, key=k + "_status",
                                  help="미정은 아직 표를 잡지 않은 공연이에요. 통계와 지출에는 넣지 않고 홈과 달력에 따로 보여 줘요. "
                                       "못 봄은 표는 샀지만 보지 못한 공연(취소·양도)이에요.") or now_status
    undecided, missed = status == STATUS_UNDECIDED, status == STATUS_MISSED
    no_date = False
    if undecided:
        no_date = st.checkbox("날짜도 아직 몰라요", editing and rec['날짜'] is None, key=k + "_nodate",
                              help="날짜 없이 '보고 싶은 공연'으로만 적어 둬요. 날짜가 정해지면 체크를 풀고 고르면 돼요.")

    c1, c2, c3, c4 = st.columns([1.1, 0.8, 1, 1.3])
    old_date = rec['날짜'] if editing and rec['날짜'] is not None else datetime.date.today()
    if no_date:
        c1.text_input("관람 날짜", "날짜 미정", disabled=True, key=k + "_date_none")
        date = None
    else:
        date = c1.date_input("관람 날짜", old_date, format="YYYY-MM-DD", key=k + "_date")
    seen_times = [t for t, _ in Counter(x for x in hist['시간'] if x).most_common()] if '시간' in hist else []
    times = list(dict.fromkeys(([rec['시간']] if editing and rec['시간'] else []) + seen_times + COMMON_TIMES))
    t_kw = dict(index=times.index(rec['시간']) if editing and rec['시간'] in times else None, key=k + "_time",
                placeholder="고르기", help="목록에 없으면 직접 적어요. 예: 19:30, 7시 반")
    try:
        time_pick = c2.selectbox("공연 시간", times, accept_new_options=True, **t_kw)
    except TypeError:
        time_pick = c2.selectbox("공연 시간", times, **t_kw)
    show_time = parse_time(time_pick)
    seat = c3.text_input("관람 자리", rec['자리'] if editing else '', placeholder="모르면 비워 두세요", key=k + "_seat")
    theater = c4.text_input("극장", rec['극장'] if editing else (hist['극장'].iloc[-1] if len(hist) else ''),
                            key=f"{k}_theater_{title}")

    hist_actors = [a for a, _ in actor_counter(hist).most_common()]
    current = list(rec['배우목록']) if editing else []
    casting = (casting_for_new(df, title, date or datetime.date.today(), theater.strip(), int(rec['행']) if editing else None)
               if title else [])
    by_role = bool(casting) and st.toggle("배역별로 고르기", True, key=f"{k}_byrole_{title}",
                                          help="이 시즌의 캐스팅(작품 화면의 '시즌과 배역')을 써서 배역마다 배우를 골라요.")
    if by_role:
        picked, used = [], set()
        cols = st.columns(min(len(casting), 4))
        now_as = assign_roles(current, dict(rec['배역지정']) if editing else {}, casting)
        for i, (role, actors) in enumerate(casting):
            now = now_as.get(role)
            opts = list(dict.fromkeys(([now] if now else []) + actors))
            kw = dict(index=opts.index(now) if now else None, key=f"{k}_role{i}_{title}", placeholder="고르기")
            box = cols[i % len(cols)]
            try:
                choice = box.selectbox(role, opts, accept_new_options=True, **kw)   # 명단에 없는 배우는 직접 입력
            except TypeError:
                choice = box.selectbox(role, opts, **kw)
            if choice:
                picked.append(choice)
                used.add(choice)
        leftover = [a for a in current if a not in used]
        extra = st.text_input("다른 배우 추가 (쉼표로 구분)", ", ".join(leftover), key=f"{k}_extra_r_{title}")
    else:
        options = list(dict.fromkeys(current + hist_actors))
        picked = st.multiselect("출연 배우 (이 작품에서 본 적 있는 배우)", options, default=current,
                                key=f"{k}_cast_{title}", placeholder="고른 순서대로 저장돼요")
        extra = st.text_input("다른 배우 추가 (쉼표로 구분)", key=f"{k}_extra_{title}")
    cast, _names = [], set()                    # 같은 배우는 앞의 것만. '이름(배역)'처럼 적은 표시는 살림
    for t in picked + cast_tokens(extra):
        if _untag(t)[0] not in _names:
            _names.add(_untag(t)[0])
            cast.append(t)
    if editing and [_untag(t)[0] for t in cast] == list(rec['배우목록']) and rec['배역지정'] and not cast_tags(', '.join(cast)):
        cast = rec['배우']                     # 이름도 순서도 그대로면 '김이후(싱클레어)' 같은 표시를 살려 둠

    d1, d2, d3 = st.columns(3) if missed else (*st.columns(2), None)
    discount = d1.text_input("할인 / 권종", rec['할인'] if editing else '', key=k + "_disc",
                             placeholder="예: 재관할 30%, 50% 할인권")
    p0 = rec['가격'] if editing else None
    price_txt = d2.text_input("예상 가격 (원)" if undecided else "가격 (원, 수수료 포함)",
                              "" if p0 is None or pd.isna(p0) else f"{int(p0):,}",
                              key=k + "_price", placeholder="예: 48,200 (나눔·초대는 0)")
    resale = None
    if missed:
        r0 = rec.get('양도') if editing else None
        resale = parse_price(d3.text_input("양도로 받은 금액 (원)", "" if r0 is None or pd.isna(r0) else f"{int(r0):,}",
                                           key=k + "_resale", placeholder="양도했으면 받은 돈. 지출에서 빼요",
                                           help="지출 = 가격 − 양도로 받은 금액. 양도하지 않았으면 비워 두세요."))
    e1, e2 = st.columns(2)
    event = e1.text_input("이벤트", rec['이벤트'] if editing else '', key=k + "_event", placeholder="예: 스페셜 커튼콜")
    memo = e2.text_input("메모", rec['메모'] if editing else '', key=k + "_memo",
                         placeholder="나눔이면 '나눔 (원가 25,000원)'처럼 쓰면 아낀 금액도 계산돼요")
    due = due_inputs(k, rec['마감'] if editing else '')
    rating = rec.get('별점') if editing else None
    rating = None if rating is None or pd.isna(rating) else float(rating)
    review = rec.get('감상', '') if editing else ''
    if not undecided and not missed and date is not None and date <= datetime.date.today():
        r1, r2, r3 = st.columns([1.3, 0.6, 3], vertical_alignment="bottom")
        holder = SimpleNamespace(행=int(rec['행']) if editing else 0, 별점=rating, 제목=title, 날짜=date)
        with r1:
            st.caption("별점")
            rate_bridge("rate_bridge")
            wk = star_input(holder, k + "_stars", autosave=False)
        tk = wk + '_txt'
        st.session_state.setdefault(tk, '' if st.session_state.get(wk) is None else f"{st.session_state[wk]:g}")
        r2.text_input("점수", key=tk, placeholder="4.7", help="별 대신 숫자로 적어도 돼요. 0.5~5, 소수 한 자리까지",
                      on_change=lambda: st.session_state.__setitem__(wk, parse_rating(st.session_state.get(tk))))
        rating = parse_rating(st.session_state.get(tk))
        review = r3.text_input("한 줄 감상", review or '', key=k + "_review", max_chars=120,
                               placeholder="예: 2막 넘버에서 울었다").strip()

    if undecided:
        st.info("**미정**으로 적어 둬요. 관람 횟수와 지출에는 넣지 않아요. 표를 잡으면 상태를 '예매·관람'으로 바꿔 주세요.")
    elif date > datetime.date.today():
        st.info(f"미래 날짜라 **예정**으로 보여요 ({dday(date)}). 날짜가 지나면 자동으로 관람 기록이 돼요.")
    extra_fields = dict(discount=discount.strip(), price=parse_price(price_txt), event=event.strip(),
                        memo=memo.strip(), due=due, time=show_time, resale=resale, rating=rating, review=review,
                        status=UNDECIDED if undecided else MISSED if missed else '')
    when = f"{date:%Y-%m-%d}" if date else "날짜 미정"

    b1, b2, b3 = st.columns([1, 1, 3])
    if b1.button("수정 저장" if editing else "저장하기", type="primary", disabled=not title, key=k + "_save"):
        try:
            if editing:
                update_record(int(rec['행']), rec['제목'], rec['날짜'], title.strip(), cast, date, seat.strip(),
                              theater.strip(), **extra_fields)
                msg = f"'{title}' {when} 기록을 수정했어요."
                if not back_from_edit(int(rec['행']), msg):
                    st.session_state['rec_msg'] = msg
            else:
                row = save_record(title.strip(), cast, date, seat.strip(), theater.strip(), **extra_fields)
                st.session_state['rec_msg'] = f"'{title}' {when} 기록을 저장했어요! (엑셀 {row}행)"
            for key in [x for x in st.session_state if str(x).startswith(k)]:
                del st.session_state[key]
            st.session_state.pop('edit_row', None)
            st.session_state.pop('rec_table', None)
            st.rerun()
        except PermissionError:
            st.error("저장하지 못했어요. 엑셀에서 My_Musicals.xlsx 를 닫고 다시 눌러 주세요.")
        except ValueError as e:
            st.error(str(e))
    if editing:
        if b2.button("삭제", icon=":material/delete:", key=k + "_del"):
            st.session_state['confirm_del'] = k
        if st.session_state.get('confirm_del') == k:
            st.warning(f"'{rec['제목']}' {rec['날짜'] or '날짜 미정'} 기록을 엑셀에서 지울까요? (백업은 남아요)")
            y1, y2, _ = st.columns([1, 1, 3])
            if y1.button("네, 삭제", key=k + "_yes"):
                try:
                    delete_record(int(rec['행']), rec['제목'], rec['날짜'])
                    st.session_state.pop('confirm_del', None)
                    st.session_state.pop('edit_row', None)
                    st.session_state.pop('rec_table', None)
                    msg = f"'{rec['제목']}' 기록을 삭제했어요."
                    if not back_from_edit(int(rec['행']), msg):
                        st.session_state['rec_msg'] = msg
                    st.rerun()
                except PermissionError:
                    st.error("엑셀이 열려 있어서 삭제하지 못했어요. 엑셀을 닫고 다시 눌러 주세요.")
                except ValueError as e:
                    st.error(str(e))
            if y2.button("아니요", key=k + "_no"):
                st.session_state.pop('confirm_del', None)
                st.rerun()


def filtered(df):
    c1, c2 = st.columns([3, 1])
    q = c1.text_input("검색", placeholder="제목, 배우, 극장, 자리, 할인, 이벤트, 메모, 날짜(예: 2025-11) 아무거나",
                      key="rec_q")
    years = sorted(df['연도'].unique(), reverse=True)
    sel_years = c2.multiselect("연도", years, placeholder="전체 연도", key="rec_years")
    view = df
    if sel_years:
        view = view[view['연도'].isin(sel_years)]
    if q:
        mask = view['날짜'].map(lambda d: q in d.isoformat())
        for col in ('제목', '배우', '극장', '자리', '할인', '이벤트', '메모'):
            mask = mask | view[col].str.contains(q, regex=False, na=False)
        view = view[mask]
    return view


def _blank(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return True
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def same_value(a, b):
    if _blank(a) or _blank(b):
        return _blank(a) and _blank(b)
    if isinstance(a, (datetime.date, pd.Timestamp)) or isinstance(b, (datetime.date, pd.Timestamp)):
        return pd.Timestamp(a).date() == pd.Timestamp(b).date()
    try:
        return float(a) == float(b)
    except (TypeError, ValueError):
        return str(a).strip() == str(b).strip()


def table_editor(view, ns="rec", extra=None, newest_first=True):
    """수정 모드: 표에서 바로 고치고, 바뀐 칸을 확인한 뒤 저장.
    ns: 위젯 이름 앞머리. 기록 탭은 'rec', 탐색의 표는 그 표의 key (저장하면 그 표의 고치기 스위치를 끔)"""
    view = view[view['날짜'].notna()]                    # 날짜도 미정인 줄은 표에서 못 다룸 (그 아래 링크로 고치기)
    base = view.sort_values(['날짜', '행'], ascending=not newest_first).reset_index(drop=True)
    status = [UNDECIDED if u else MISSED if m else None for u, m in zip(base['미정'].astype(bool), base['미관람'].astype(bool))]
    edit = pd.DataFrame({'날짜': base['날짜'], '시간': base['시간'], '제목': base['제목'], '배우': base['배우'],
                         '자리': base['자리'], '극장': base['극장'], '할인': base['할인'], '가격': base['가격'],
                         '양도 금액': base['양도'], '이벤트': base['이벤트'], '메모': base['메모'],
                         '관람': pd.Series(status, dtype=object), '입금 마감': base['마감'],
                         '별점': base['별점'], '감상': base['감상']})
    if hide_money():
        edit = edit.drop(columns=['가격', '양도 금액'])
    cfg = {'날짜': st.column_config.DateColumn('날짜', format='YYYY-MM-DD', required=True),
           '시간': st.column_config.TextColumn('시간', help="예: 19:30"),
           '제목': st.column_config.TextColumn('제목', required=True),
           '가격': st.column_config.NumberColumn('가격 (원)', format='localized', min_value=0, step=100),
           '양도 금액': st.column_config.NumberColumn('양도 금액', format='localized', min_value=0, step=100,
                                                   help="못 본 표를 양도하고 받은 돈. 지출에서 빼요."),
           '관람': st.column_config.SelectboxColumn('관람', options=[MISSED, UNDECIDED],
                                                  help="비우면 예매·관람. 미관람 = 못 봄, 미정 = 아직 표 없음"),
           '입금 마감': st.column_config.TextColumn('입금 마감', help="예: 2026-12-02 23:59. 입금했으면 지우세요."),
           '별점': st.column_config.NumberColumn('별점', min_value=0.5, max_value=5.0, step=0.1, format="%.1f",
                                                help="0.5~5, 소수 한 자리까지 (예: 4.7)"),
           '감상': st.column_config.TextColumn('감상', max_chars=120)}
    edited = stretch(st.data_editor, edit, hide_index=True, column_config=cfg, num_rows="fixed",
                     height=560 if ns == "rec" else min(560, 38 + 35 * max(1, len(edit))),
                     column_order=col_order('rec_edit', edit.columns, keep=('날짜', '제목'),
                                            uid=None if ns == "rec" else f"{ns}_ed", extra=extra),
                     key=f"{ns}_editor_{len(edit)}_{int(base['행'].sum()) if len(base) else 0}")
    changes, lines = [], []
    for i in range(len(edit)):
        diff = {}
        for col in edit.columns:
            old, new = edit.at[i, col], edited.at[i, col]
            if not same_value(old, new):
                diff[col] = new
                lines.append(f"- {base.at[i, '날짜']:%Y-%m-%d} **{base.at[i, '제목']}**, {col}: "
                             f"`{'' if pd.isna(old) else old}` → `{'' if pd.isna(new) else new}`")
        if diff:
            changes.append((int(base.at[i, '행']), base.at[i, '제목'], base.at[i, '날짜'], diff))
    if not changes:
        st.caption("칸을 **두 번 눌러** 입력창을 연 다음 고쳐 주세요 (한글은 바로 타이핑하면 첫 글자가 빠질 수 있어요). "
                   "바뀐 내용이 여기에 보이고 저장할 수 있어요.")
        return
    with st.container(border=True):
        st.markdown(f"**바뀐 칸 {len(lines)}개** — 확인하고 저장하세요")
        st.markdown("\n".join(lines))
        a, b, _ = st.columns([1.2, 1, 3])
        if a.button("변경사항 저장", icon=":material/save:", type="primary", key=f"{ns}_editor_save"):
            try:
                apply_table_edits(changes)
                msg = f"{len(changes)}개 기록을 수정했어요."
                if ns == "rec":
                    st.session_state['rec_msg'] = msg
                    st.session_state['rec_editmode_off'] = True   # 토글은 다음 실행에서, 만들어지기 전에 끔
                else:
                    st.session_state['toast'] = msg
                    st.session_state[f"{ns}_edit_off"] = True
                st.rerun()
            except PermissionError:
                st.error("저장하지 못했어요. 엑셀을 닫고 다시 눌러 주세요.")
            except ValueError as e:
                st.error(str(e))
        if b.button("되돌리기", key=f"{ns}_editor_reset"):
            for key in [x for x in st.session_state if str(x).startswith(f'{ns}_editor_')]:
                del st.session_state[key]
            st.rerun()


MEMO_TIME_RE = re.compile(r'(?<![\d:])(?:(?:오전|오후|낮|밤|저녁)\s*)?\d{1,2}\s*(?::\s*\d{2}|시(?!간)(?:\s*(?:\d{1,2}\s*분|반))?)(?![\d:])')
MEMO_SEPS = ' ·,/|-'


def memo_time(memo):
    """메모에 적힌 공연 시간 하나 → ('19:30', 시간을 뺀 메모). 시간이 없거나 둘 이상이면 None"""
    found = [m for m in MEMO_TIME_RE.finditer(memo or '') if re.fullmatch(r'\d{2}:\d{2}', parse_time(m.group()))]
    found = [m for m in found if 10 <= int(parse_time(m.group())[:2]) <= 23]    # 공연 시간처럼 보이는 것만
    if len({parse_time(m.group()) for m in found}) != 1:
        return None
    m = found[0]
    left, right = memo[:m.start()], memo[m.end():]
    cut = left[len(left.rstrip(MEMO_SEPS)):] + right[:len(right) - len(right.lstrip(MEMO_SEPS))]
    left, right = left.rstrip(MEMO_SEPS), right.lstrip(MEMO_SEPS)
    sep = ' · ' if '·' in cut else ', ' if ',' in cut else ' / ' if '/' in cut else ' '
    return parse_time(m.group()), sep.join(x for x in (left, right) if x)


def memo_time_panel(df):
    """기록 탭: 메모에 적어 둔 공연 시간을 '공연 시간' 칸으로 옮기기"""
    rows = []
    for r in df[(df['시간'] == '') & (df['메모'] != '')].itertuples():
        hit = memo_time(r.메모)
        if hit:
            rows.append((r, *hit))
    if not rows:
        return
    with section(f"메모에 공연 시간이 적힌 기록 {len(rows)}건", "rec_memotime", default=False) as opened:
        if not opened:
            return
        st.caption("메모에서 시간을 읽어 공연 시간 칸으로 옮겨요. 시간이 두 개 이상 적힌 메모는 건드리지 않아요.")
        strip = st.checkbox("옮긴 시간은 메모에서 지우기", True, key="memotime_strip")
        preview = pd.DataFrame([{'날짜': r.날짜, '제목': r.제목, '메모': r.메모, '공연 시간': t,
                                 '남는 메모': rest if strip else r.메모} for r, t, rest in rows])
        stretch(st.dataframe, preview, hide_index=True, height=min(38 + 35 * len(rows), 420),
                column_config={'날짜': st.column_config.DateColumn('날짜', format='YYYY-MM-DD')})
        if st.button(f"{len(rows)}건 옮기기", type="primary", icon=":material/schedule:", key="memotime_go"):
            changes = [(int(r.행), r.제목, r.날짜, {'시간': t, **({'메모': rest} if strip else {})}) for r, t, rest in rows]
            try:
                apply_table_edits(changes)
                st.session_state['rec_msg'] = f"{len(rows)}건의 공연 시간을 메모에서 옮겼어요."
                st.rerun()
            except PermissionError:
                st.error("저장하지 못했어요. 엑셀을 닫고 다시 눌러 주세요.")
            except ValueError as e:
                st.error(str(e))


def page_records(past, df):
    st.title("기록")
    alert_box(df)                                   # 입금 마감 (홈 대신 여기서)
    if msg := st.session_state.pop('rec_msg', None):
        st.success(msg)
    s = st.session_state

    # ── 추가 · 수정
    rec = None
    wish = PLANS['wish'] if PLANS['wish'] is not None else df.iloc[0:0]
    if s.get('edit_row') is not None:
        hit = df[df['행'] == s.edit_row]
        if hit.empty and len(wish):
            hit = wish[wish['행'] == s.edit_row]
        rec = hit.iloc[0] if len(hit) else None
        if rec is None:
            s.pop('edit_row', None)
    with st.container(border=True):
        if rec is not None:
            h1, h2 = st.columns([4, 1])
            h1.subheader(f"기록 수정: {rec['날짜'] or '날짜 미정'} {rec['제목']}")
            rt = s.get('return_to')
            if rt and rt.get('row') == int(rec['행']):
                if h2.button(f"{rt['page']}(으)로 돌아가기", icon=":material/arrow_back:", type="tertiary", key="to_back"):
                    s.pop('edit_row', None)
                    back_from_edit(int(rec['행']))
                    st.rerun()
            if h2.button("＋ 새 기록 쓰기", key="to_new"):
                s.pop('edit_row', None)
                s.pop('rec_table', None)
                s.pop('return_to', None)
                st.rerun()
            record_form(df, rec)
        else:
            with section("＋ 기록 추가", "rec_add") as opened:
                if opened:
                    record_form(df)

    # ── 날짜도 미정인 공연 (표에는 날짜가 있는 기록만 나옴)
    if len(wish):
        with section(f"날짜 미정 {len(wish)}건", "rec_wish") as opened:
            if opened:
                for r in wish.itertuples():
                    info = ", ".join(x for x in (r.극장, short_cast(r.배우목록) if r.배우목록 else '', r.메모) if x)
                    link(f"**{r.제목}**" + (f"  {info}" if info else ""), 'record', int(r.행), f"wish_{r.행}")

    # ── 전체 표
    with section("전체 기록", "rec_all") as opened:
        if opened:
            view = filtered(df)
            total, n, avg, n_free, saved = money(view)
            st.caption(f"{len(view)}건" + (f", 가격 기록 {n}건 합계 {won(total)}" if n and not hide_money() else "")
                       + (f", 나눔·초대 {n_free}회" if n_free else ""))
            if st.session_state.pop('rec_editmode_off', False):
                st.session_state['rec_editmode'] = False
            edit_mode = st.toggle("수정 모드 (표에서 바로 고치기)", key="rec_editmode",
                                  help="켜면 칸을 두 번 눌러 고칠 수 있어요. 저장 전에 바뀐 칸을 보여 드리고, 저장할 때마다 백업을 남겨요.")
            if edit_mode:
                table_editor(view)
                return
            show = with_status(view).sort_values('날짜', ascending=False).reset_index(drop=True)
            show['양도 금액'] = show['양도'].map(lambda v: '' if pd.isna(v) else won(v))
            show['별점'] = show['별점'].map(stars)
            cols = ['상태', '날짜', '시간', '제목', '배우', '극장', '자리', '할인', '가격', '양도 금액', '별점', '감상', '이벤트', '메모', '마감']
            for c_ in ('별점', '감상'):
                if not (show[c_] != '').any():
                    cols.remove(c_)
            if not show['양도'].notna().any():
                cols.remove('양도 금액')
            if not (show['시간'] != '').any():
                cols.remove('시간')
            if hide_money():
                cols = [c for c in cols if c not in ('가격', '양도 금액')]
            table = show[cols].rename(columns={'마감': '입금 마감'})
            if '가격' in table.columns:
                table['가격'] = table['가격'].map(won)

            def pick_row():
                rows = st.session_state.get('rec_table', {}).get('selection', {}).get('rows') or []
                if rows:
                    st.session_state.edit_row = int(show.iloc[rows[0]]['행'])
            stretch(st.dataframe, table, hide_index=True, height=560, key="rec_table", on_select=pick_row,
                    column_order=col_order('rec_all', table.columns),
                    selection_mode='single-row', column_config={'날짜': st.column_config.DateColumn('날짜', format='YYYY-MM-DD')})
            st.caption("줄 왼쪽을 눌러 고르면 위에서 그 기록을 수정할 수 있어요. 표 머리글을 누르면 정렬돼요.")

    issues = order_issues(df)
    if issues:
        with section(f"배우 순서가 다른 기록 {len({x[0] for x in issues})}건", "rec_order", default=False) as opened:
            if opened:
                st.caption("같은 시즌에서 배우를 보통과 다른 자리에 적은 기록이에요. 회전문 보드는 적은 순서를 배역으로 쓰거든요. "
                           "한 배우가 실제로 다른 배역을 맡은 거라면 그대로 두면 돼요.")
                for row, d, title, actor, here, usual in issues:
                    link(f"**{d:%Y-%m-%d} {title}** {actor}: 여기선 {here}번째, 보통 {usual}번째", 'record', int(row),
                         f"ord_{row}_{actor}")
    blanks = past[(past['배우'] == '') | (past['극장'] == '')]
    if len(blanks):
        with section(f"빈칸이 있는 기록 {len(blanks)}건", "rec_blank", default=False) as opened:
            if opened:
                records_table(blanks.assign(), cols=('날짜', '제목', '배우', '극장'), newest_first=False, key="blank_tbl")
    memo_time_panel(df)

    with section("백업", "rec_backup", default=False) as opened:
        if opened:
            when = st.session_state.get('backup_time')
            st.caption(f"앱을 켤 때마다 그 순간의 엑셀이 **{os.path.basename(BACKUP_PATH)}** 하나에 덮어써져요"
                       + (f" (이번 백업: {when:%m/%d %H:%M})" if when else "") + ". 수정한 내용은 원본에 바로 저장돼요.")
            if os.path.exists(BACKUP_PATH):
                if st.button("앱을 켰을 때 상태로 되돌리기", icon=":material/undo:", key="restore"):
                    st.session_state['confirm_restore'] = True
                if st.session_state.get('confirm_restore'):
                    st.warning("이번에 앱을 켠 뒤 저장한 수정·추가·삭제가 모두 사라져요. 되돌릴까요?")
                    y1, y2, _ = st.columns([1, 1, 3])
                    if y1.button("네, 되돌리기", key="restore_yes"):
                        try:
                            shutil.copyfile(BACKUP_PATH, EXCEL_PATH)
                            if st.session_state.get('backup_name'):          # 다른 엑셀로 바꿨던 거면 이름도 되돌림
                                CFG['excel_name'], CFG['excel_since'] = st.session_state.pop('backup_name')
                                save_settings(CFG)
                            st.session_state.pop('confirm_restore', None)
                            st.session_state.pop('edit_row', None)
                            st.cache_data.clear()
                            st.session_state['rec_msg'] = "앱을 켰을 때 상태로 되돌렸어요."
                            st.rerun()
                        except PermissionError:
                            st.error("엑셀이 열려 있어서 되돌리지 못했어요. 엑셀을 닫고 다시 눌러 주세요.")
                    if y2.button("아니요", key="restore_no"):
                        st.session_state.pop('confirm_restore', None)
                        st.rerun()


# ──────────────────────────────────────────────
# 설정 (사이드바 아래 )
# ──────────────────────────────────────────────
def write_theme_config(color):
    """버튼·메뉴 같은 Streamlit 기본 부품 색 (.streamlit/config.toml, 앱을 다시 켜면 적용)
    웹 버전은 브라우저 localStorage 에 적어 두고 index.html 이 다음에 열 때 읽음"""
    if IN_BROWSER:
        st.session_state['_theme_js'] = color
        return
    try:
        os.makedirs(os.path.join(BASE_DIR, ".streamlit"), exist_ok=True)
        with open(os.path.join(BASE_DIR, ".streamlit", "config.toml"), "w", encoding="utf-8") as f:
            f.write(f'[theme]\nbase = "light"\nprimaryColor = "{color}"\n\n[client]\ntoolbarMode = "minimal"\n\n'
                    '[browser]\ngatherUsageStats = false\n\n[server]\nfileWatcherType = "none"\n')
    except OSError:
        pass


def _set_cb(name):
    key = f"set_{name}"
    v = st.session_state.get(key)
    if v is None:                       # 고른 버튼을 다시 눌러 해제한 경우 → 원래 값 유지
        st.session_state[key] = CFG[name]
        return
    CFG[name] = v
    save_settings(CFG)
    if name == 'accent':
        write_theme_config(ACCENTS[v])


def _set_open_cb(sec):
    v = bool(st.session_state.get(f"set_open_{sec}"))
    CFG['open'][sec] = v
    save_settings(CFG)
    st.session_state[f"open_{sec}"] = v          # 지금 홈 화면에도 바로 반영
    st.session_state.pop(f"sec_{sec}", None)


def _init_setting_keys():
    s = st.session_state
    for name in ('hide_money', 'start_page', 'home_layout', 'font', 'typeface', 'accent', 'due_days', 'week_start', 'top_n'):
        s.setdefault(f"set_{name}", CFG[name])
    for sec in HOME_SECTIONS:
        s.setdefault(f"set_open_{sec}", CFG['open'].get(sec, True))


@st.dialog("설정", width="large")
def settings_dialog():
    """화면 가운데 큰 창 — 잘리지 않고, 바꾸는 즉시 settings.json 에 저장"""
    _init_setting_keys()
    left, right = st.columns(2, gap="large")
    with left:
        st.markdown("##### 보기")
        st.toggle("지출 가리기", key="set_hide_money", on_change=_set_cb, args=("hide_money",),
                  help="금액이 들어간 칸·표의 열·그래프를 모두 숨겨요. 기록 탭에서는 가격을 그대로 보여 줘요.")
        st.selectbox("시작할 때 열 화면", PAGES, key="set_start_page", on_change=_set_cb, args=("start_page",))
        st.markdown(f"""<style>
        .st-key-set_home_layout div > button:last-child:not(:first-child) {{ background:{PLUM} !important; border-color:{PLUM} !important; }}
        .st-key-set_home_layout div > button:last-child:not(:first-child) p {{ color:#F3D9A0 !important; font-weight:700; }}
        .st-key-set_home_layout div > button:last-child:not(:first-child) p::before {{ content:""; display:inline-block; width:7px; height:7px;
            border-radius:50%; background:{GOLD}; margin-right:7px; vertical-align:middle; }}
        </style>""", unsafe_allow_html=True)
        st.segmented_control("홈 구성", HOME_LAYOUTS, key="set_home_layout", on_change=_set_cb, args=("home_layout",),
                             format_func=layout_label,
                             help="타임라인은 지난 관극과 예매한 공연을 한 줄로, 회전문은 요즘 반복해서 보는 작품의 캐스팅 조합을, 잔디는 올해 관극한 날을 칸으로 보여 줘요. "
                                  "결산은 12월에는 올해, 1월부터 11월까지는 지난해를 돌아봐요.")
        st.segmented_control("글자 크기", list(FONTS), key="set_font", on_change=_set_cb, args=("font",))
        st.segmented_control("서체", list(TYPEFACES), key="set_typeface", on_change=_set_cb, args=("typeface",),
                             help="프로그램북은 함렛(제목)과 IBM Plex Sans KR(본문), 고운은 고운바탕과 고운돋움, 기본은 시스템 글꼴이에요.")
        st.selectbox("포인트 색", list(ACCENTS), key="set_accent", on_change=_set_cb, args=("accent",))
        st.markdown(" ".join(f"<span title='{n}' style='display:inline-block;width:20px;height:20px;border-radius:50%;"
                             f"margin-right:4px;background:{c};"
                             f"{'outline:2px solid #333;outline-offset:2px;' if n == CFG['accent'] else ''}'></span>"
                             for n, c in ACCENTS.items()), unsafe_allow_html=True)
        st.caption("그래프·숫자 색은 바로, 메뉴·버튼 색은 " + ("새로고침하면" if IN_BROWSER else "앱을 다시 켜면") + " 바뀌어요.")
    with right:
        st.markdown("##### 그래프, 달력, 알림")
        st.segmented_control("그래프 순위 개수", [10, 20, 30], key="set_top_n", on_change=_set_cb,
                             args=("top_n",), format_func=lambda v: f"TOP {v}")
        st.segmented_control("달력 첫 요일", ['월', '일'], key="set_week_start", on_change=_set_cb,
                             args=("week_start",), format_func=lambda v: f"{v}요일")
        st.select_slider("입금 마감 알림", options=[1, 3, 7, 14, 30], key="set_due_days", on_change=_set_cb,
                         args=("due_days",), format_func=lambda d: f"{d}일 전부터")
    st.divider()
    st.markdown("##### 홈에서 처음부터 펼쳐 둘 칸")
    cols = st.columns(4)
    for i, (sec, label) in enumerate(HOME_SECTIONS.items()):
        cols[i % 4].checkbox(label, key=f"set_open_{sec}", on_change=_set_open_cb, args=(sec,))
    if IN_BROWSER:
        st.divider()
        data_settings()
    st.divider()
    a, b = st.columns([3, 1])
    a.caption("바꾸는 즉시 이 브라우저에 저장돼요." if IN_BROWSER
              else f"바꾸는 즉시 {os.path.basename(SETTINGS_PATH)} 에 저장돼서 앱을 껐다 켜도 그대로예요.")
    if stretch(b.button, "적용하고 닫기", type="primary", key="settings_close"):
        st.rerun()                      # 창을 닫고 화면 전체를 새 설정으로 다시 그림


def settings_panel():
    if stretch(st.button, "설정", icon=":material/settings:", key="open_settings"):
        settings_dialog()


# ──────────────────────────────────────────────
# 웹 버전: 엑셀 올리기 · 내려받기 (브라우저 안 /data 폴더 ↔ 내 컴퓨터)
# ──────────────────────────────────────────────
def blank_workbook(path):
    """머리글만 있는 새 관극 기록 엑셀 (시트1 + 시즌)"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "시트1"
    for c, name in enumerate(COLUMNS, start=1):
        cell = ws.cell(1, c, name)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="EFE9EB")
        cell.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDEFGHIJKLMNO", (24, 30, 12, 16, 20, 12, 10, 16, 30, 8, 18, 10, 12, 8, 34)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    _season_ws(wb)
    wb.properties.creator = ""
    wb.save(path)


def check_excel(data):
    """올린 파일이 관극 기록 엑셀인지 확인 → 문제가 있으면 이유, 괜찮으면 None"""
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True)
        head = [str(v).strip() for v in next(wb.worksheets[0].iter_rows(max_row=1, values_only=True), ()) if v]
        wb.close()
    except Exception:
        return "엑셀(.xlsx) 파일로 읽지 못했어요."
    missing = [c for c in ('뮤지컬 제목', '관람 날짜') if c not in head]
    if missing:
        return f"첫 번째 시트 맨 윗줄에 {', '.join(missing)} 칸이 없어요."
    return None


def excel_name():
    """지금 쓰는 엑셀의 이름: 웹은 올린 파일 이름을 설정에 기억, 컴퓨터는 실제 파일 이름"""
    return CFG.get('excel_name') or os.path.basename(EXCEL_PATH) if IN_BROWSER else os.path.basename(EXCEL_PATH)


def put_excel(data, name=None):
    """올린 엑셀로 바꿈. 지금 있던 기록은 백업 파일로 옮겨 둠 (이름도 기억해 두고 되돌리면 같이 돌아감)"""
    if os.path.exists(EXCEL_PATH):
        shutil.copyfile(EXCEL_PATH, BACKUP_PATH)
        st.session_state['backup_time'] = datetime.datetime.now()
        st.session_state['backup_name'] = (CFG.get('excel_name', ''), CFG.get('excel_since', ''))
    with open(EXCEL_PATH, 'wb') as f:
        f.write(data)
    CFG['excel_name'] = name or ''
    CFG['excel_since'] = datetime.date.today().isoformat()
    save_settings(CFG)
    st.cache_data.clear()
    st.cache_resource.clear()


# 내려받는 엑셀 꾸미기: 머리글·열 너비·날짜 형식 + 직접 쓸 때 도와주는 목록·안내
XL_WIDTH = {'뮤지컬 제목': 24, '출연 배우': 34, '관람 날짜': 17, '관람 자리': 14, '극장': 22, '할인': 18, '가격': 11,
            '이벤트': 16, '메모': 28, '관람': 8, '입금 마감': 17, '공연 시간': 10, '양도 금액': 11, '별점': 8, '감상': 34}
XL_HELP = {
    '뮤지컬 제목': ('작품', '목록에서 고르거나 새 제목을 그냥 적어요.'),
    '출연 배우': ('출연 배우', '쉼표로 나눠 적어요. 같은 작품은 배역 순서를 맞추면 배역별 통계가 정확해져요.\n예: 이한별, 최수진, 이채원'),
    '관람 날짜': ('관람 날짜', '날짜로 적어요. 예: 2026-12-24\n미정이면 비워도 돼요.'),
    '관람 자리': ('관람 자리', '예: C열 13, 2층 B 4'),
    '극장': ('극장', '목록에서 고르거나 새로 적어요. 관까지 적으면 시즌이 더 정확히 나뉘어요.'),
    '할인': ('할인', '예: 재관할(30%), 조예할, 나눔, 초대권'),
    '가격': ('가격', '숫자만 적어요. 예: 55000\n나눔·초대는 0, 모르면 비워 둬요.'),
    '이벤트': ('이벤트', '예: 스페셜 커튼콜, 폴라데이, 사인회'),
    '메모': ('메모', '자유롭게. 예매처 등'),
    '관람': ('관람', '본 공연, 예매한 공연은 비워 둬요.\n미관람: 표는 샀지만 못 봄\n미정: 아직 표 없음'),
    '입금 마감': ('입금 마감', '무통장 입금 마감일. 없으면 비워 둬요.'),
    '공연 시간': ('공연 시간', '예: 19:30, 14:00'),
    '양도 금액': ('양도 금액', '못 본 표를 양도하고 받은 돈. 지출에서 빼요.\n숫자만. 예: 40000'),
    '별점': ('별점', '0.5~5. 소수 한 자리까지 (예: 4.5, 4.7). 본 공연만.'),
    '감상': ('감상', '한 줄 감상. 예: 2막 넘버에서 울었다'),
}


def reset_view(ws, freeze):
    """엑셀에서 스크롤해 둔 위치(topLeftCell)가 남아 있으면 틀 고정이 그 줄에 걸려 위로 못 올라감 → 맨 위로 초기화"""
    from openpyxl.worksheet.views import Selection
    ws.sheet_view.topLeftCell = None
    ws.sheet_view.pane = None
    ws.sheet_view.selection = [Selection(activeCell='A1', sqref='A1')]
    ws.freeze_panes = None
    ws.freeze_panes = freeze
    ws.sheet_view.selection[-1].activeCell = ws.sheet_view.selection[-1].sqref = freeze


def group_by_year(ws, head, last, line_color):
    """연도마다 접기(+/−) + 열면 최근 기록이 보이게.
    각 연도의 첫 줄은 늘 보이고 나머지 줄을 묶음 → 지난 연도는 접힌 채로 열림"""
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.properties import Outline
    for dim in ws.row_dimensions.values():      # 예전에 내려받은 파일을 다시 올렸을 때 묶음 초기화
        dim.outlineLevel = 0
        dim.hidden = False
    if '관람 날짜' not in head:
        return
    col = head['관람 날짜']

    def day(v):
        if isinstance(v, datetime.datetime):
            return v.date()
        if isinstance(v, datetime.date):
            return v
        try:
            return datetime.date.fromisoformat(str(v).strip()[:10])
        except ValueError:
            return None
    days = {r: day(ws.cell(r, col).value) for r in range(2, last + 1)}
    today = datetime.date.today()
    # 같은 해가 이어지는 구간 찾기 (날짜 없는 줄은 앞 구간에 붙임)
    runs, cur = [], None
    for r in range(2, last + 1):
        y = days[r].year if days[r] else (cur[0] if cur else None)
        if cur and y == cur[0]:
            cur[2] = r
        else:
            cur = [y, r, r]
            runs.append(cur)
    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=True)
    past = [d for d in days.values() if d and d <= today]
    open_from = max(past).year if past else today.year     # 마지막으로 본 공연의 해부터는 펼쳐 둠
    for y, a, b in runs:
        if y is None:
            continue
        if a > 2:                                  # 해가 바뀌는 줄에 구분선
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(a, c)
                cell.border = Border(top=Side(style='medium', color=line_color), bottom=cell.border.bottom)
        if b > a:
            ws.row_dimensions.group(a + 1, b, outline_level=1, hidden=y < open_from)
    ws.sheet_format.outlineLevelRow = 1
    # 처음 보이는 위치: 앞으로 볼 첫 공연(없으면 마지막 줄) 조금 위부터
    upcoming = [r for r, d in days.items() if d and d > today]
    focus = upcoming[0] if upcoming else last
    first_open = next((a for y, a, b in runs if y is not None and y >= open_from), 2)
    top = max(first_open, focus - 12, 2)
    ws.sheet_view.pane.topLeftCell = f"B{top}"
    sel = ws.sheet_view.selection[-1]
    sel.activeCell = sel.sqref = f"B{focus}"


def pretty_excel(data):
    """엑셀 바이트 → 꾸민 엑셀 바이트 (값은 건드리지 않음)"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.utils import get_column_letter
    wb = load_workbook(io.BytesIO(data))
    ws = wb.worksheets[0]
    head = {str(c.value).strip(): c.column for c in ws[1] if c.value}
    last = max((r for r in range(2, ws.max_row + 1)        # 빈 줄(서식만 남은 줄)은 빼고 실제 기록의 끝
                if any(c.value not in (None, '') for c in ws[r])), default=2)
    span = last + 1000                                     # 아래로 새로 적을 줄까지
    hx = lambda c: c.lstrip('#').upper()
    thin = Side(style='thin', color='DDD7D9')
    head_fill = PatternFill('solid', fgColor=hx(tint(ACCENT, 0.85)))
    for c in ws[1]:
        if not c.value:
            continue
        c.font = Font(bold=True, color='2A2830')
        c.fill = head_fill
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = Border(bottom=Side(style='medium', color=hx(ACCENT)))
    ws.row_dimensions[1].height = 24
    reset_view(ws, 'B2')
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{last}"
    for name, col in head.items():
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = XL_WIDTH.get(name, 14)
        fmt = {'관람 날짜': '[$-412]yyyy-mm-dd (aaa)', '입금 마감': '[$-412]yyyy-mm-dd (aaa)', '가격': '#,##0',
               '양도 금액': '#,##0', '공연 시간': 'hh:mm', '별점': '0.0'}.get(name)
        for r in range(2, last + 1):
            cell = ws.cell(r, col)
            if fmt:
                cell.number_format = fmt
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical='center', horizontal='center' if name in ('관람', '가격', '공연 시간') else None)
    group_by_year(ws, head, last, hx(tint(ACCENT, 0.55)))
    # 고르기 목록 (숨긴 시트)
    if '목록' in wb.sheetnames:
        del wb['목록']
    ls = wb.create_sheet('목록')
    ls.sheet_state = 'hidden'
    def col_values(name):
        if name not in head:
            return []
        vals = [ws.cell(r, head[name]).value for r in range(2, last + 1)]
        cnt = Counter(str(v).strip() for v in vals if v not in (None, ''))
        return [v for v, _ in cnt.most_common(300)]
    lists = {'A': col_values('뮤지컬 제목'), 'B': col_values('극장'), 'C': col_values('할인'), 'D': col_values('이벤트')}
    for letter, vals in lists.items():
        ls[f'{letter}1'] = {'A': '작품', 'B': '극장', 'C': '할인', 'D': '이벤트'}[letter]
        for i, v in enumerate(vals, start=2):
            ls[f'{letter}{i}'] = v
    # 입력 도우미: 칸을 누르면 안내, 목록 칸은 고르기 (목록에 없는 값도 적을 수 있음)
    ws.data_validations = DataValidationList()
    def add_dv(name, **kw):
        if name not in head:
            return
        title, msg = XL_HELP[name]
        dv = DataValidation(showInputMessage=True, promptTitle=title, prompt=msg, allow_blank=True, **kw)
        letter = get_column_letter(head[name])
        dv.add(f"{letter}2:{letter}{span}")
        ws.add_data_validation(dv)
    for name, letter in (('뮤지컬 제목', 'A'), ('극장', 'B'), ('할인', 'C'), ('이벤트', 'D')):
        if lists[letter]:
            add_dv(name, type='list', formula1=f"='목록'!${letter}$2:${letter}${len(lists[letter]) + 1}",
                   showErrorMessage=False)
        else:
            add_dv(name)
    add_dv('관람', type='list', formula1=f'"{MISSED},{UNDECIDED}"', showErrorMessage=True, errorTitle='관람',
           error='미관람이나 미정만 적을 수 있어요. 본 공연, 예매한 공연은 비워 두세요.')
    for name in ('가격', '양도 금액'):
        add_dv(name, type='whole', operator='greaterThanOrEqual', formula1='0', showErrorMessage=True,
               errorTitle=name, error='숫자만 적어요. 예: 55000')
    add_dv('별점', type='decimal', operator='between', formula1='0.5', formula2='5', showErrorMessage=True,
           errorTitle='별점', error='0.5부터 5까지 숫자만 적어요. 예: 4.5, 4.7')
    for name in ('출연 배우', '관람 날짜', '관람 자리', '메모', '입금 마감', '공연 시간', '감상'):
        add_dv(name)
    # 색: 앞으로 볼 공연은 연한 포인트 색, 미관람은 회색 글씨
    ws.conditional_formatting = ConditionalFormattingList()
    full = f"A2:{get_column_letter(ws.max_column)}{span}"
    if '관람 날짜' in head:
        d = get_column_letter(head['관람 날짜'])
        ws.conditional_formatting.add(full, FormulaRule(formula=[f"AND(${d}2<>\"\",${d}2>TODAY())"],
                                                        fill=PatternFill('solid', fgColor=hx(tint(ACCENT, 0.92)))))
    if '관람' in head:
        k = get_column_letter(head['관람'])
        ws.conditional_formatting.add(full, FormulaRule(formula=[f'${k}2="{MISSED}"'],
                                                        font=Font(color='A39A9E', strike=True)))
        ws.conditional_formatting.add(full, FormulaRule(formula=[f'${k}2="{UNDECIDED}"'], stopIfTrue=True,
                                                        font=Font(color='8A7F83', italic=True),
                                                        fill=PatternFill('solid', fgColor='F4F1F2')))
    # 시즌 시트도 머리글만 정리
    if SEASON_SHEET in wb.sheetnames:
        ss = wb[SEASON_SHEET]
        for c in ss[1]:
            if c.value:
                c.font = Font(bold=True, color='2A2830')
                c.fill = head_fill
                c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        reset_view(ss, 'A2')
        for letter, w in zip('ABCDEF', (22, 14, 34, 24, 10, 60)):
            ss.column_dimensions[letter].width = w
    # 안내 시트
    if '안내' in wb.sheetnames:
        del wb['안내']
    gs = wb.create_sheet('안내')
    gs.column_dimensions['A'].width = 14
    gs.column_dimensions['B'].width = 80
    gs['A1'] = '관극일지 엑셀 쓰는 법'
    gs['A1'].font = Font(bold=True, size=14)
    tips = [('기본', '한 줄에 공연 하나. 첫 번째 시트의 맨 윗줄(칸 이름)은 바꾸지 마세요.'),
            ('고르기', '작품·극장·할인·이벤트 칸은 오른쪽 화살표로 지금까지 적은 값에서 고를 수 있어요. 새 값은 그냥 적으면 돼요.'),
            ('색', '앞으로 볼 공연은 연한 색, 미관람은 회색 줄긋기, 미정은 회색 기울임으로 보여요.'),
            ('미정', '아직 표를 안 잡은 공연은 관람 칸에 미정. 날짜를 몰라도 적어 둘 수 있어요(맨 아래에 모아 둬요). 통계와 지출에는 들어가지 않아요.'),
            ('양도', '못 본 표를 양도했으면 관람 칸은 미관람, 양도 금액 칸에 받은 돈. 지출 = 가격 − 양도 금액.'),
            ('별점', '본 공연에 0.5~5점(소수 한 자리)과 한 줄 감상을 남길 수 있어요. 앱에서는 달력의 티켓 창이나 홈에서 별을 누르면 돼요.'),
            ('연도별 접기', '왼쪽의 +/− 단추로 연도마다 접고 펼 수 있어요. 지난 연도는 접힌 채로 열려요. 왼쪽 위 1은 모두 접기, 2는 모두 펼치기예요.'),
            ('앱에 반영', '엑셀에서 고친 뒤 앱의 설정 → 기록 파일 → 다른 엑셀로 바꾸기로 올리면 반영돼요.')]
    for i, (k, v) in enumerate(tips, start=3):
        gs.cell(i, 1, k).font = Font(bold=True)
        gs.cell(i, 2, v).alignment = Alignment(wrap_text=True, vertical='top')
    gs.cell(len(tips) + 4, 1, '칸 설명').font = Font(bold=True, size=12)
    for i, (name, (_, msg)) in enumerate(XL_HELP.items(), start=len(tips) + 5):
        gs.cell(i, 1, name).font = Font(bold=True)
        gs.cell(i, 2, msg.replace('\n', ' ')).alignment = Alignment(wrap_text=True, vertical='top')
    wb.active = 0
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


@st.cache_data(max_entries=1, show_spinner=False)
def _pretty_cached(path, mtime, size, accent):
    """기록 파일이나 포인트 색이 바뀔 때만 다시 꾸밈 (매 화면마다 꾸미면 웹 버전이 느려짐)"""
    with open(path, 'rb') as f:
        data = f.read()
    try:
        return pretty_excel(data)
    except Exception:          # 꾸미다 실패해도 원본은 받을 수 있게
        return data


def excel_bytes():
    s = os.stat(EXCEL_PATH)
    return _pretty_cached(EXCEL_PATH, s.st_mtime, s.st_size, ACCENT)


def _exported():
    CFG['last_export'] = datetime.datetime.now().isoformat(timespec='minutes')
    save_settings(CFG)


def _dl_prepare(key):
    st.session_state['dl_ready'] = (key, os.path.getmtime(EXCEL_PATH), ACCENT)
    st.session_state['dl_auto'] = key


def download_excel(key, primary=False):
    """엑셀 내려받기. 꾸민 엑셀을 만드는 데 시간이 걸려서, 기록이 바뀔 때마다 미리 만들지 않고
    버튼을 누른 그때 만든 다음 진짜 내려받기 버튼을 스크립트로 대신 눌러 줌 (사용자에겐 한 번 누르기)"""
    s = st.session_state
    stem = re.sub(r'(_\d{8})+$', '', os.path.splitext(excel_name())[0]) or "My_Musicals"   # 날짜가 쌓이지 않게
    name = f"{stem}_{datetime.date.today():%Y%m%d}.xlsx"
    kind = "primary" if primary else "secondary"
    if s.get('dl_ready') != (key, os.path.getmtime(EXCEL_PATH), ACCENT):
        stretch(st.button, "엑셀 내려받기", icon=":material/download:", type=kind, key=f"{key}_prep",
                on_click=_dl_prepare, args=(key,))
        return
    stretch(st.download_button, "엑셀 내려받기", data=excel_bytes(), file_name=name, icon=":material/download:",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type=kind, on_click=_exported, key=key)
    if s.pop('dl_auto', None) == key:
        run_js(f"""<script>/* {datetime.datetime.now().timestamp()} */
        setTimeout(() => {{ const b = window.parent.document.querySelector('.st-key-{key} button');
                            if (b) b.click(); }}, 150);</script>""", f"{key}_auto")


def export_status():
    """(마지막으로 내려받은 때, 그 뒤로 기록이 바뀌었는지)"""
    last = CFG.get('last_export')
    try:
        last = datetime.datetime.fromisoformat(last) if last else None
    except ValueError:
        last = None
    changed = os.path.getmtime(EXCEL_PATH) > (last.timestamp() if last else 0)
    return last, changed


def sidebar_export():
    last, changed = export_status()
    stale = changed and (last is None or (datetime.datetime.now() - last).days >= 14)
    download_excel("dl_side", primary=stale)
    st.caption(f"마지막으로 내려받은 날 {last:%Y.%m.%d}" if last else "아직 내려받은 적 없어요")


def welcome():
    """웹 버전을 처음 열었을 때: 엑셀 올리기 또는 빈 기록으로 시작"""
    st.markdown(f"<div class='side-title' style='font-size:2.2rem'>{APP_NAME}</div>", unsafe_allow_html=True)
    st.write("본 공연을 적어 두면 달력, 통계, 배우와 극장별 기록으로 모아 보여 줘요. "
             "기록은 이 브라우저 안에만 저장되고 어디에도 올라가지 않아요.")
    a, b = st.columns(2, gap="large")
    with a:
        st.markdown("##### 쓰던 엑셀로 시작")
        up = st.file_uploader("관극 기록 엑셀", type=["xlsx"], key="first_upload", label_visibility="collapsed")
        if up is not None:
            data = up.getvalue()
            problem = check_excel(data)
            if problem:
                st.error(problem)
            else:
                put_excel(data, up.name)
                st.rerun()
    with b:
        st.markdown("##### 처음부터 시작")
        st.caption("머리글만 있는 빈 엑셀을 만들어요. 기록 탭에서 하나씩 추가하면 돼요.")
        if st.button("빈 기록으로 시작하기", type="primary", key="start_blank"):
            blank_workbook(EXCEL_PATH)
            CFG['excel_name'], CFG['excel_since'] = '새 관극일지.xlsx', datetime.date.today().isoformat()
            save_settings(CFG)
            st.cache_data.clear()
            st.cache_resource.clear()
            st.session_state['page'] = "기록"
            st.rerun()


def data_settings():
    """설정 창의 '기록 파일' 칸 (웹 버전)"""
    st.markdown("##### 기록 파일")
    last, _ = export_status()
    try:
        mt = datetime.datetime.fromtimestamp(os.path.getmtime(EXCEL_PATH))
        d_, _, w_ = load_data(EXCEL_PATH, os.path.getmtime(EXCEL_PATH))
        n_rec = len(d_) + len(w_)
    except OSError:
        mt, n_rec = None, 0
    since = CFG.get('excel_since', '')
    since = datetime.date.fromisoformat(since) if since else None
    facts = [f"기록 {n_rec}개"] + ([f"{since.month}월 {since.day}일에 올림"] if since else []) + (
        [f"마지막 수정 {'오늘' if mt.date() == datetime.date.today() else f'{mt.month}월 {mt.day}일'} {mt:%H:%M}"] if mt else [])
    st.markdown(f"<div style='border:1px solid #EADFE2;border-radius:12px;padding:14px 18px;margin-bottom:12px'>"
                f"<div style='font-size:0.78rem;color:{SUB}'>지금 쓰는 엑셀</div>"
                f"<div style='font-weight:700;font-size:1.05rem;margin:2px 0'>{html.escape(excel_name())}</div>"
                f"<div style='font-size:0.85rem;color:{SUB}'>{', '.join(facts)}</div></div>", unsafe_allow_html=True)
    a, b = st.columns(2, gap="large")
    with a:
        st.caption("기록은 이 브라우저에만 있어요. 브라우저의 사이트 데이터를 지우면 함께 지워지니, 가끔 내려받아 두세요."
                   + (f" 마지막으로 내려받은 날은 {last:%Y.%m.%d}이에요." if last else ""))
        download_excel("dl_settings")
    with b:
        up = st.file_uploader("다른 엑셀로 바꾸기", type=["xlsx"], key="replace_upload",
                              help="지금 기록은 백업으로 옮겨 둬요. 기록 탭의 백업에서 되돌릴 수 있어요.")
        if up is not None:
            problem = check_excel(up.getvalue())
            if problem:
                st.error(problem)
            elif st.button("이 엑셀로 바꾸기", type="primary", key="replace_yes"):
                put_excel(up.getvalue(), up.name)
                st.session_state.pop('replace_upload', None)
                st.rerun()


# ──────────────────────────────────────────────
# 메인
# ──────────────────────────────────────────────
@st.cache_data(show_spinner=False, max_entries=3)
def prepare(path, mtime, size):
    """엑셀 읽기 + 미정 나누기 + 시즌 붙이기. 엑셀이 바뀔 때만 다시 계산 (웹 버전에선 이게 클릭마다 1초 넘게 걸렸음)
    미정(아직 표 없음)은 다른 화면의 계산에 섞지 않고 따로 둠. 기록 탭만 전부 다룸.
    시즌도 실제 기록만으로 나눔 (미정 날짜가 시즌 시작이 되지 않게). 미정 줄의 시즌은 기록 입력 칸 채우기용"""
    df_all, skipped, wish = load_data(path, mtime)
    seasons = load_season_sheet(path, mtime)
    und = df_all['미정'].astype(bool) if len(df_all) else pd.Series(dtype=bool)
    df = assign_seasons(df_all[~und] if len(df_all) else df_all, seasons)
    plans = assign_seasons(df_all, seasons)[und] if und.any() else df.iloc[0:0]
    df_all = pd.concat([df, plans]).sort_values(['날짜', '행'], kind='stable') if len(plans) else df
    return df, plans, df_all, wish, skipped, seasons, int(und.sum()) + len(wish)


def main():
    global ACCENT
    st.set_page_config(page_title=APP_NAME, page_icon=":material/theater_comedy:", layout="wide")
    CFG.clear()
    CFG.update(load_settings())
    _NAV['done'] = False
    ACCENT = ACCENTS.get(CFG['accent'], ACCENTS['로즈'])
    head, body, font_url = typeface()
    head_css = f"'{head}', serif" if head else "inherit"
    body_css = f"'{body}', 'Malgun Gothic', sans-serif" if body else "inherit"
    st.markdown((f"<style>@import url('{font_url}');</style>" if font_url else "") + f"""<style>
    :root {{ --head-font:{head_css}; --body-font:{body_css}; }}
    /* 본문 서체 — 아이콘 글꼴(Material)과 코드 글꼴은 건드리지 않음 */
    :where(.stApp *:not([data-testid="stIconMaterial"]):not([translate="no"]):not(code):not(pre):not(pre *)) {{
        font-family:var(--body-font) !important; }}   /* :where → 우선순위 0, 아래 제목 규칙이 이김 */
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h1 *, .stApp h2 *, .stApp h3 *, .stApp h4 *, .stApp h5 *,
    [data-testid="stMetricValue"], [data-testid="stMetricValue"] *, .side-title,
    [class*="st-key-secwrap"] [data-testid="stExpander"] summary p {{ font-family:var(--head-font) !important; }}
    .stApp h1 {{ font-weight:800; letter-spacing:-0.01em; }}
    [data-testid="stMetricValue"] {{ font-variant-numeric:tabular-nums; font-weight:600; letter-spacing:-0.01em; }}
    .side-title {{ font-size:1.6rem; font-weight:800; color:{ACCENT}; margin:0.2rem 0 0.6rem; }}
    [data-testid="stMetricValue"] {{ color:#2A2830; font-size:clamp(1.25rem, 2.1vw, 2.1rem); }}
    [data-testid="stSidebar"] {{ background:{tint(ACCENT, 0.96)}; }}
    html {{ font-size:{FONTS.get(CFG.get("font"), "16px")}; }}
    button[kind="tertiary"] {{ padding:0; min-height:0; text-align:left; }}
    /* 사이드바 메뉴: 동그라미는 숨기고 고른 것만 진하게.
       Streamlit 버전마다 radio 구조가 달라서, '글자(stMarkdownContainer)를 품지 않은 div' = 동그라미만 숨김 */
    [data-testid="stSidebar"] [role="radiogroup"] label div:not(:has([data-testid="stMarkdownContainer"])):not([data-testid="stMarkdownContainer"]):not([data-testid="stMarkdownContainer"] *) {{ display:none !important; }}
    [data-testid="stSidebar"] [role="radiogroup"] label {{ padding:3px 0; margin:0; cursor:pointer; }}
    [data-testid="stSidebar"] [role="radiogroup"] label p {{ color:#8A7F83; font-size:1.02rem; }}
    [data-testid="stSidebar"] [role="radiogroup"] label:hover p {{ color:#2A2830; }}
    [data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p {{ color:#2A2830; font-weight:700; }}
    .block-container, [data-testid="stMainBlockContainer"] {{ padding-top:3.2rem; max-width:1480px; margin:0 auto; }}
    button[kind="tertiary"] p {{ color:{ACCENT}; }}
    </style>""", unsafe_allow_html=True)

    if IN_BROWSER and st.session_state.get('_theme_js'):      # 포인트 색 → 다음에 열 때 index.html 이 읽음
        color = st.session_state.pop('_theme_js')
        run_js(f"<script>try{{window.parent.localStorage.setItem('{ACCENT_KEY}','{color}')}}catch(e){{}}</script>", "theme_js")
    if not os.path.exists(EXCEL_PATH):
        if IN_BROWSER:
            welcome()
            st.stop()
        st.error(f"엑셀 파일을 찾을 수 없어요. 이 폴더에 My_Musicals.xlsx 를 넣어 주세요.\n\n{BASE_DIR}")
        st.stop()

    st.session_state.setdefault('backup_time', startup_backup(EXCEL_PATH))
    ensure_season_sheet(EXCEL_PATH)                 # '시즌' 시트가 없으면 빈 시트 하나 (백업 뒤에)
    st_ = os.stat(EXCEL_PATH)
    df, plans, df_all, wish, skipped, seasons, n_undecided = prepare(EXCEL_PATH, st_.st_mtime, st_.st_size)
    SEASON_ROWS[:] = seasons
    PLANS['dated'], PLANS['wish'], PLANS['seen'] = plans, wish, df
    today = datetime.date.today()
    past = df[(df['날짜'] <= today) & ~df['미관람'].astype(bool)] if len(df) else df   # 통계는 실제로 본 공연만
    n_plan = int((df['날짜'] > today).sum()) if len(df) else 0

    if goto := st.session_state.pop('_goto', None):        # 고치기 끝 → 원래 보던 화면으로 (메뉴가 그려지기 전에)
        for k_, v_ in goto.items():
            if k_ not in ('page', 'row'):
                st.session_state[k_] = v_
        st.session_state['page'] = goto['page']
    if toast := st.session_state.pop('toast', None):
        st.toast(toast, icon=":material/check_circle:")
    start = str(CFG['start_page']).split()[-1] if str(CFG['start_page']).strip() else ''   # 예전 '🏠 홈' 형식도 읽음
    st.session_state.setdefault('page', start if start in PAGES else PAGES[0])
    with st.sidebar:
        st.markdown(f"<div class='side-title'>{APP_NAME}</div>", unsafe_allow_html=True)
        if TEST_MODE:
            st.warning("테스트 페이지예요. 여기 기록은 진짜 사이트와 따로 저장돼요.", icon=":material/science:")
        page = st.radio("메뉴", PAGES, label_visibility="collapsed", key="page")
        n_due = len(deadlines(df)) if len(df) else 0
        if n_due:
            st.warning(f"입금 마감 {n_due}건 (기록 탭 맨 위)")
        st.divider()
        if IN_BROWSER:
            st.caption(f"{excel_name()}\n\n관람 {len(past)}개" + (f", 예정 {n_plan}개" if n_plan else "")
                       + (f", 미정 {n_undecided}개" if n_undecided else ""))
            if skipped:
                st.caption(f"날짜를 읽지 못한 행 {skipped}개는 제외했어요.")
            sidebar_export()
        else:
            st.caption(f"{os.path.basename(EXCEL_PATH)}\n\n관람 {len(past)}개" + (f", 예정 {n_plan}개" if n_plan else "")
                       + (f", 미정 {n_undecided}개" if n_undecided else ""))
            if skipped:
                st.caption(f"날짜를 읽지 못한 행 {skipped}개는 제외했어요.")
            if st.button("엑셀 다시 읽기"):
                st.cache_data.clear()
                st.rerun()
            if st.button("앱 종료", icon=":material/power_settings_new:", key="quit_app"):
                st.success("앱을 종료했어요. 이 브라우저 탭은 닫아도 돼요.")
                # 화면에 메시지가 뜰 시간을 잠깐 준 뒤 서버(뒤에서 돌던 python)까지 종료
                threading.Timer(1.0, lambda: os._exit(0)).start()
                st.stop()
        st.divider()
        settings_panel()

    heading_section_css()                       # 모든 화면의 접기 칸을 '제목처럼' 보이게
    if (tk := st.session_state.pop('tk_open', None)) is not None and page != "기록" and not df.empty:
        ticket_dialog(tk, df, st.session_state.get('tk_open_n', 0))
    with st.container(key="secwrap_main"):
        if page == "기록" or df.empty:
            return page_records(past, df_all)
        if past.empty:
            st.info("아직 관람 기록이 없어요.")
            return
        {"홈": page_home, "달력": page_calendar, "통계": page_stats,
         "탐색": page_explore}[page](past, df)


main()
