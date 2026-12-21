"""쪽지 본문에서 날짜/마감을 찾아 '일정(캘린더)'인지 '할 일(Tasks)'인지 판단합니다.

규칙 기반이라 완벽하지 않으므로, 결과는 항상 확인 창에서 사용자가 고칠 수 있게 합니다.
"""

import datetime
import re

# 마감(할 일) 신호 / 행사(일정) 신호
DEADLINE_WORDS = ["까지", "마감", "제출", "제출해", "신청", "접수", "회신", "보고", "기한",
                  "등록해", "작성해", "입력해", "올려", "내주", "제출바랍", "송부"]
EVENT_WORDS = ["행사", "대회", "연수", "회의", "협의회", "간담회", "공개수업", "발표회", "운동회",
               "축제", "캠프", "실시", "개최", "진행", "예정", "참석", "출장", "면담", "상담",
               "공연", "체험", "견학", "시상", "졸업", "입학", "설명회", "워크숍", "워크샵"]

WEEKDAYS = {"월": 0, "화": 1, "수": 2, "목": 3, "금": 4, "토": 5, "일": 6}

# 날짜 표현 (우선순위 순)
DATE_PATTERNS = [
    (re.compile(r"(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*일?"), "ymd"),
    (re.compile(r"(\d{1,2})\s*월\s*(\d{1,2})\s*일"), "md"),
    (re.compile(r"(?<!\d)(\d{1,2})\s*/\s*(\d{1,2})(?!\d)"), "md"),
    (re.compile(r"(오늘|금일)"), "today"),
    (re.compile(r"(내일|익일)"), "tomorrow"),
    (re.compile(r"(모레)"), "day2"),
    (re.compile(r"(이번\s*주|금주|다음\s*주|차주|내주)?\s*([월화수목금토일])요일"), "weekday"),
]

TIME_PATTERNS = [
    re.compile(r"(오전|오후)?\s*(\d{1,2})\s*시\s*(\d{1,2})?\s*분?"),
    re.compile(r"(?<!\d)(\d{1,2}):(\d{2})(?!\d)"),
]


def _mk_date(year, month, day, today):
    try:
        d = datetime.date(year, month, day)
    except ValueError:
        return None
    return d


def find_dates(text, today=None):
    """본문에서 날짜 후보를 (위치, 날짜, 표현) 목록으로 돌려줍니다."""
    today = today or datetime.date.today()
    found = []
    for pattern, kind in DATE_PATTERNS:
        for m in pattern.finditer(text):
            d = None
            if kind == "ymd":
                d = _mk_date(int(m.group(1)), int(m.group(2)), int(m.group(3)), today)
            elif kind == "md":
                month, day = int(m.group(1)), int(m.group(2))
                if not (1 <= month <= 12 and 1 <= day <= 31):
                    continue
                d = _mk_date(today.year, month, day, today)
                # 이미 두 달 넘게 지난 날짜면 내년으로 봅니다 (12월에 받은 "1월 5일")
                if d and (today - d).days > 60:
                    d = _mk_date(today.year + 1, month, day, today)
            elif kind == "today":
                d = today
            elif kind == "tomorrow":
                d = today + datetime.timedelta(days=1)
            elif kind == "day2":
                d = today + datetime.timedelta(days=2)
            elif kind == "weekday":
                prefix, wd = (m.group(1) or ""), WEEKDAYS[m.group(2)]
                monday = today - datetime.timedelta(days=today.weekday())
                if re.search(r"다음|차주|내주", prefix):
                    d = monday + datetime.timedelta(days=7 + wd)   # 다음 주 그 요일
                elif re.search(r"이번|금주", prefix):
                    d = monday + datetime.timedelta(days=wd)       # 이번 주 그 요일
                else:
                    ahead = (wd - today.weekday()) % 7 or 7        # 그냥 "금요일" = 다가오는 금요일
                    d = today + datetime.timedelta(days=ahead)
            if d:
                found.append({"pos": m.start(), "date": d, "text": m.group(0).strip()})
    # 같은 날짜가 여러 번 잡히면 가장 앞의 것만
    seen, uniq = set(), []
    for f in sorted(found, key=lambda f: f["pos"]):
        if f["date"] in seen:
            continue
        seen.add(f["date"])
        uniq.append(f)
    return uniq


def find_time(text, around=None, window=60):
    """날짜 근처(기본 60자)의 시각을 (시, 분)으로 돌려줍니다."""
    segment = text
    offset = 0
    if around is not None:
        start = max(0, around - window)
        segment = text[start:around + window]
        offset = start
    best = None
    for pattern in TIME_PATTERNS:
        for m in pattern.finditer(segment):
            if m.re is TIME_PATTERNS[0]:
                ampm, hour, minute = m.group(1), int(m.group(2)), int(m.group(3) or 0)
                if hour > 24:
                    continue
                if ampm == "오후" and hour < 12:
                    hour += 12
                elif ampm == "오전" and hour == 12:
                    hour = 0
            else:
                hour, minute = int(m.group(1)), int(m.group(2))
                if hour > 23 or minute > 59:
                    continue
            cand = (offset + m.start(), hour % 24, minute)
            if best is None or cand[0] < best[0]:
                best = cand
    return (best[1], best[2]) if best else None


def _nearest_keyword(text, pos, words):
    """pos 에서 가장 가까운 키워드까지의 거리 (없으면 None)."""
    best = None
    for w in words:
        for m in re.finditer(re.escape(w), text):
            dist = abs(m.start() - pos)
            if best is None or dist < best:
                best = dist
    return best


def analyze(text, subject=None, today=None):
    """쪽지 본문을 보고 제안을 만듭니다. 날짜가 없으면 None."""
    today = today or datetime.date.today()
    text = (text or "").replace("\r", "")
    dates = find_dates(text, today)
    if not dates:
        return None

    # 지난 날짜는 후보에서 빼되, 모두 지났으면 첫 후보를 그대로 씁니다
    future = [d for d in dates if d["date"] >= today]
    picked = (future or dates)[0]

    time_hm = find_time(text, picked["pos"])
    deadline_dist = _nearest_keyword(text, picked["pos"], DEADLINE_WORDS)
    event_dist = _nearest_keyword(text, picked["pos"], EVENT_WORDS)

    if deadline_dist is not None and (event_dist is None or deadline_dist <= event_dist):
        kind = "task"
    elif event_dist is not None:
        kind = "event"
    else:
        kind = "event" if time_hm else "task"

    # 마감이라도 시각이 또렷하면(예: "18일 15시까지 회의") 일정으로 보지 않습니다
    title = (subject or "").strip() or next(
        (ln.strip() for ln in text.splitlines() if ln.strip()), "쪽지")

    return {
        "kind": kind,
        "title": title[:80],
        "date": picked["date"].isoformat(),
        "time": f"{time_hm[0]:02d}:{time_hm[1]:02d}" if time_hm else "",
        "matched": picked["text"],
        "candidates": [{"date": d["date"].isoformat(), "text": d["text"]} for d in dates[:5]],
    }
