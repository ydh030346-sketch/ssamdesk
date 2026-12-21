# -*- coding: utf-8 -*-
"""
디지털 교무 수첩 스마트 분류 & 생기부 문체 자동 정리 엔진
- 1순위: Gemini / OpenAI API 연동 구조화 JSON 분석 및 생기부 개조식 문장 생성
- 2순위: API 크레딧 소진(402/429)·오프라인 시 무중단 즉시 작동하는 한국어 교무수첩 내장 스마트 엔진
- 기능:
  * 아동명부(24명) 풀네임·이름(성 제외)·출석번호('5번') 자동 매칭 (동음이의/시간어 '새벽에' 오인식 방지 포함)
  * 상대 날짜('오늘', '어제', '내일', '모레', '12/3~12/5' 등) 및 기간 자동 계산
  * 2026 4-1 시간표 기반 교시별 과목 자동 추론
  * 6대 영역(관찰일지 / 출결사항 / 교과누가 / 창체누가 / 상담일지 / 수업일지) 자동 라우팅
  * 나이스(NEIS) 학교생활기록부 기재요령 준수 개조식 문체 변환(학생 주어 자동 생략, 긍정·성장형 순화)
"""

import datetime
import json
import re
import ssl
import urllib.error
import urllib.parse
import urllib.request

# 디지털 교무 수첩에 등록된 2026 4-1 실제 시간표 (요일 index: 월=0 ~ 금=4)
TIMETABLE_4_1 = {
    0: {"1교시": "창체", "2교시": "창체", "3교시": "체육", "4교시": "영어", "5교시": "수학", "6교시": "도덕"},
    1: {"1교시": "국어", "2교시": "과학", "3교시": "사회", "4교시": "수학", "5교시": "국어", "6교시": "음악"},
    2: {"1교시": "사회", "2교시": "국어", "3교시": "수학", "4교시": "체육", "5교시": "미술", "6교시": "미술"},
    3: {"1교시": "수학", "2교시": "음악", "3교시": "체육", "4교시": "사회"},
    4: {"1교시": "국어", "2교시": "과학", "3교시": "과학", "4교시": "영어"},
}

SUBJECT_KEYWORDS = [
    ("국어", ["국어", "받아쓰기", "독후감", "낭독", "글쓰기", "읽기", "말하기", "듣기", "시 쓰기", "독서록"]),
    ("수학", ["수학", "덧셈", "뺄셈", "곱셈", "나눗셈", "분수", "소수", "도형", "각도", "막대그래프", "꺾은선그래프", "연산", "익힘책"]),
    ("사회", ["사회", "지도", "촌락", "도시", "문화유산", "우리 지역", "충청북도", "경제", "민주주의", "역사"]),
    ("과학", ["과학", "실험", "탐구", "화산", "지진", "지층", "화석", "혼합물", "무게", "용수철", "식물의 한살이", "생태계", "관찰 기록장"]),
    ("영어", ["영어", "알파벳", "파닉스", "단어 시험", "영어 회화", "원어민", "찬트", "롤플레이"]),
    ("체육", ["체육", "피구", "달리기", "줄넘기", "체조", "축구", "피구", "이어달리기", "매트", "강당", "운동장 체육"]),
    ("음악", ["음악", "리코더", "칼림바", "가창", "노래 부르기", "장단", "계이름", "합주", "감상문"]),
    ("미술", ["미술", "그리기", "만들기", "수채화", "꾸미기", "찰흙", "클레이", "판화", "디자인", "작품 활동", "색칠"]),
    ("도덕", ["도덕", "예절", "정직", "효도", "공정", "평화", "생명 존중"]),
    ("교과통합", ["교과통합", "프로젝트 수업", "융합 수업", "질문 수준", "주제 통합"]),
]

CREATIVE_KEYWORDS = [
    ("창체(자율)", ["자율활동", "자율", "학급회의", "학급 회의", "다모임", "1인1역", "1인 1역", "안전교육", "계기교육", "학급 임원", "반장", "부반장", "학급 규칙"]),
    ("창체(동아리)", ["동아리활동", "동아리", "독서토론", "부서 활동", "스포츠클럽"]),
    ("창체(봉사)", ["봉사활동", "봉사", "환경정화", "분리수거", "청소 당번", "급식 도우미", "우유 당번", "교실 정리 봉사", "캠페인"]),
    ("창체(진로)", ["진로활동", "진로", "직업 탐색", "장래희망", "나의 꿈", "적성 검사", "진로 체험", "직업인"]),
]

ATTENDANCE_TRIGGERS = [
    "결석", "조퇴", "지각", "결과", "교외체험학습", "체험학습", "현장체험학습",
    "결석계", "법정전염병", "독감", "인플루엔자", "수두", "코로나", "수족구", "백일해",
    "출석인정", "미인정결석", "질병결석", "질병조퇴", "질병지각", "경조사",
]

COUNSELING_TRIGGERS = [
    "상담", "전화상담", "전화 통화", "학부모 통화", "어머니 통화", "아버지 통화",
    "학부모님", "어머님과", "면담", "개별 면담", "갈등 중재",
]

# 일반 시간/명사와 겹칠 수 있는 이름 예외 방어 ('새벽에 열이 남' 등)
AMBIGUOUS_GIVEN_NAMES = {"새벽", "하루", "여름", "가을", "겨울", "봄", "바다", "하늘", "사랑", "마음"}
PERSON_PARTICLES = (
    "이가", "이는", "이도", "이와", "이랑", "이의", "이를", "이에게", "이한테", "이만",
    "가", "은", "는", "도", "와", "과", "랑", "이랑", "하고", "의", "을", "를", "에게", "한테", "께", "만",
)


def match_students_in_text(text, roster):
    """
    입력 메모에서 아동명부 학생들을 정확히 찾아 리스트로 반환합니다.
    1) 풀네임 ('김태리') 매칭
    2) 출석번호 ('5번') 매칭 ('1번 문제', '2번 모둠' 제외)
    3) 성을 뺀 이름 ('태리', '아윤') 경계/조사 기반 안전 매칭
    """
    s = (text or "").strip()
    if not s or not roster:
        return []

    matched = []
    matched_ids = set()

    def _add(st, pos):
        if st["id"] not in matched_ids:
            matched_ids.add(st["id"])
            matched.append((pos, st))

    # 1. 풀네임 우선 매칭
    for st in roster:
        full_name = st.get("name", "")
        if len(full_name) >= 2:
            idx = s.find(full_name)
            if idx != -1:
                _add(st, idx)

    # 2. 번호 매칭 (예: '5번', '12번' — 단 '1번 문제/문항/모둠/활동/칸' 제외)
    num_map = {int(st["num"]): st for st in roster if isinstance(st.get("num"), int)}
    for m in re.finditer(r"(?<![0-9])(\d{1,2})\s*번(?!\s*(?:문제|문항|모둠|활동|차시|쪽|칸|줄|째))", s):
        n = int(m.group(1))
        if n in num_map:
            _add(num_map[n], m.start())

    # 3. 성 제외한 이름(Given Name) 매칭
    given_counts = {}
    for st in roster:
        gn = st.get("givenName", "")
        if gn:
            given_counts[gn] = given_counts.get(gn, 0) + 1

    for st in roster:
        if st["id"] in matched_ids:
            continue
        gn = st.get("givenName", "")
        if len(gn) < 2 or given_counts.get(gn, 0) > 1:
            continue

        pattern = rf"(?<![가-힣]){re.escape(gn)}(?=$|[\s,./·ㆍ!?:;()\[\]\-]|(?:{'|'.join(PERSON_PARTICLES)})(?=$|[\s,./·ㆍ!?:;()\[\]\-]))"
        for m in re.finditer(pattern, s):
            # '새벽에', '새벽부터' 등 시간 부사어 오인식 차단
            after = s[m.end() : m.end() + 3]
            if gn in AMBIGUOUS_GIVEN_NAMES:
                if after.startswith(("에", "부터", "까지", "녘", "잠", "공기", "시간")):
                    continue
                # 문장 맨 앞이거나 인칭 조사('이가', '이는', '이도', '이랑')가 붙은 경우만 허용
                if m.start() > 0 and not after.startswith(("이가", "이는", "이도", "이랑", "이 ", ",")):
                    continue
            _add(st, m.start())
            break

    matched.sort(key=lambda x: x[0])
    return [st for _, st in matched]


def parse_dates_from_text(text, base_date=None):
    """오늘/어제/그제/내일/모레 및 '12/3~12/5', '12월 3일부터 5일까지' 날짜·기간 파싱."""
    if base_date is None:
        base_date = datetime.date.today()
    s = (text or "").strip()
    year = base_date.year

    # 1. 명시적 기간: 12월 3일 ~ 12월 5일 / 12/3~12/5 / 12.3~5
    m_range = re.search(
        r"(\d{1,2})\s*(?:월|/|\.)\s*(\d{1,2})\s*일?\s*(?:~|-|부터)\s*(?:(\d{1,2})\s*(?:월|/|\.)\s*)?(\d{1,2})\s*일?(?:까지)?",
        s,
    )
    if m_range:
        m1, d1 = int(m_range.group(1)), int(m_range.group(2))
        m2 = int(m_range.group(3)) if m_range.group(3) else m1
        d2 = int(m_range.group(4))
        try:
            dt1 = datetime.date(year, m1, d1)
            dt2 = datetime.date(year, m2, d2)
            return dt1.isoformat(), dt2.isoformat()
        except ValueError:
            pass

    # 2. 상대 기간: 오늘부터 내일까지 / 내일부터 모레까지
    rel_map = {
        "그제": -2, "그저께": -2,
        "어제": -1,
        "오늘": 0, "금일": 0,
        "내일": 1, "명일": 1,
        "모레": 2,
    }
    m_rel_range = re.search(r"(그제|그저께|어제|오늘|내일|모레)부터\s*(어제|오늘|내일|모레)까지", s)
    if m_rel_range:
        d1 = base_date + datetime.timedelta(days=rel_map[m_rel_range.group(1)])
        d2 = base_date + datetime.timedelta(days=rel_map[m_rel_range.group(2)])
        return d1.isoformat(), d2.isoformat()

    # 3. 단일 명시 날짜: 12월 3일 / 12/3
    m_single = re.search(r"(?<![0-9])(\d{1,2})\s*(?:월|/)\s*(\d{1,2})\s*일?(?![0-9])", s)
    if m_single:
        m1, d1 = int(m_single.group(1)), int(m_single.group(2))
        if 1 <= m1 <= 12 and 1 <= d1 <= 31:
            try:
                return datetime.date(year, m1, d1).isoformat(), None
            except ValueError:
                pass

    # 4. 단일 상대 날짜 ('내일 면담하기로' 등 추후 계획 문맥은 오늘 기록으로 유지)
    for word, offset in [("그저께", -2), ("그제", -2), ("어제", -1), ("모레", 2), ("내일", 1), ("오늘", 0)]:
        m_rel = re.search(rf"(?<![가-힣]){word}(?=[가-힣\s,./]|$)", s)
        if m_rel:
            after_ctx = s[m_rel.end() : m_rel.end() + 12]
            if word in ("내일", "모레") and re.search(r"(?:하기로|예정|약속|안내|지도할)", after_ctx):
                continue
            dt = base_date + datetime.timedelta(days=offset)
            return dt.isoformat(), None

    return base_date.isoformat(), None


def _detect_period_and_timetable_subject(text, iso_date):
    m = re.search(r"([1-6])\s*교시", text or "")
    period = f"{m.group(1)}교시" if m else ""
    inferred_subj = ""
    if period:
        try:
            wd = datetime.date.fromisoformat(iso_date).weekday()
            inferred_subj = TIMETABLE_4_1.get(wd, {}).get(period, "")
        except Exception:
            pass
    return period, inferred_subj


def detect_category_and_details(text, students, forced_category="auto", iso_date=None):
    """입력 텍스트로부터 대상 데이터베이스 분류 및 세부 속성(과목/창체영역/출결사유/상담유형)을 추론합니다."""
    s = (text or "").strip()
    if not iso_date:
        iso_date = datetime.date.today().isoformat()

    period, tt_subj = _detect_period_and_timetable_subject(s, iso_date)

    # 과목 탐지
    detected_subject = ""
    for subj, kws in SUBJECT_KEYWORDS:
        if any(kw in s for kw in kws):
            detected_subject = subj
            break

    # 창체 영역 탐지
    detected_creative = ""
    for area, kws in CREATIVE_KEYWORDS:
        if any(kw in s for kw in kws):
            detected_creative = area
            break
    if not detected_creative and "창체" in s:
        detected_creative = "창체(자율)"

    # 시간표 기반 보조 추론 ('2교시에 실험 도구 잘 챙김' 등)
    if not detected_subject and not detected_creative and tt_subj:
        if tt_subj == "창체":
            detected_creative = "창체(자율)"
        else:
            detected_subject = tt_subj

    # 점수 / 등급 탐지
    score = None
    m_score = re.search(r"(\d{1,3}(?:\.\d+)?)\s*점", s)
    if m_score:
        score = float(m_score.group(1))
        if score.is_integer():
            score = int(score)

    grade = None
    m_grade = re.search(r"(?<![A-Za-z])(A\+|A|B\+|B|C\+|C|D\+|D|F)(?=\s*등급|[\s,./)]|$)", s)
    if m_grade:
        grade = m_grade.group(1)

    # 평가유형 탐지
    eval_type = ""
    for et in ("수행평가", "형성평가", "다채움 진단평가", "맞자평", "질문 수준 분석", "퀴즈"):
        if et in s:
            eval_type = et
            break
    if not eval_type and ("단원평가" in s or "평가지" in s):
        eval_type = "형성평가"

    # 출결 사유 탐지
    att_reason = "질병"
    if any(k in s for k in ("독감", "인플루엔자", "코로나", "수두", "백일해", "수족구", "유행성이하선염", "법정전염병")):
        att_reason = "법정전염병"
    elif any(k in s for k in ("교외체험학습", "체험학습", "현장체험", "가족여행", "가족 여행")):
        att_reason = "교외체험학습"
    elif any(k in s for k in ("경조사", "장례", "조사", "할머니상", "할아버지상", "외할머니", "외할아버지")):
        att_reason = "경조사"
    elif any(k in s for k in ("미인정", "무단결석", "무단조퇴", "무단")):
        att_reason = "미인정"
    elif any(k in s for k in ("출석인정", "대회 출전", "대표 출전")):
        att_reason = "출석인정"

    doc_submitted = any(
        k in s for k in ("결석계 냄", "결석계 제출", "결석계 완료", "서류 냄", "서류 제출", "서류 완료", "증빙 제출", "결석계 냈")
    ) and not any(k in s for k in ("안 냄", "미제출", "미수합", "안 냈"))
    neis_entered = any(k in s for k in ("나이스 입력 완료", "나이스 완료", "나이스 반영함", "나이스 입력함"))

    # 상담 유형/방법 탐지
    c_method = "전화" if any(k in s for k in ("전화", "통화", "콜")) else "면담"
    c_type = "기타"
    for ct, kws in [
        ("학교폭력", ["학폭", "학교폭력", "사안"]),
        ("대인관계", ["교우", "친구", "갈등", "다툼", "싸움", "소외", "따돌림", "무리", "관계"]),
        ("가정", ["가정", "부모님", "양육", "돌봄", "이혼", "가정환경"]),
        ("진로", ["진로", "적성", "장래"]),
        ("성", ["성교육", "성 관련", "이성"]),
        ("문제행동", ["문제행동", "수업 방해", "이탈", "거친 말", "욕설", "규칙 위반", "공격"]),
        ("성격", ["성격", "소극적", "불안", "긴장", "위축", "자존감", "감정", "울음"]),
    ]:
        if any(k in s for k in kws):
            c_type = ct
            break

    # 최종 카테고리 결정
    if forced_category and forced_category != "auto":
        cat = forced_category
    else:
        if any(t in s for t in ATTENDANCE_TRIGGERS):
            cat = "attendance"
        elif any(t in s for t in COUNSELING_TRIGGERS):
            cat = "counseling"
        elif not students and (period or any(k in s for k in ("진도", "수업일지", "차시", "단원 도입", "다음 시간", "다음시간"))):
            cat = "class_log"
        elif detected_creative:
            cat = "creative"
        elif detected_subject or eval_type or score is not None or grade is not None:
            cat = "subject"
        else:
            cat = "observation"

    return {
        "category": cat,
        "subject": detected_subject,
        "creativeArea": detected_creative or "창체(자율)",
        "evalType": eval_type or ("창체누가기록" if cat == "creative" else "수업관찰"),
        "score": score,
        "grade": grade,
        "period": period,
        "attendanceReason": att_reason,
        "docSubmitted": doc_submitted,
        "neisEntered": neis_entered,
        "counselingType": c_type,
        "counselingMethod": c_method,
    }


def _strip_student_names_and_dates(text, students):
    """생기부 문장 앞부분의 학생 이름·번호·상대날짜 부사를 자연스럽게 제거합니다 (생기부 기재요령: 주어 성명 생략)."""
    s = (text or "").strip()
    if not s:
        return ""

    # 맨 앞 번호 표현 제거 ('5번 김태리', '5번 ')
    s = re.sub(r"^\s*\d{1,2}\s*번\s*", "", s)

    # 학생 이름(풀네임 및 성 뺀 이름) + 조사 제거 (문두에 올 때 우선 제거)
    names_to_strip = []
    for st in students or []:
        if st.get("name"):
            names_to_strip.append(st["name"])
        if st.get("givenName") and len(st["givenName"]) >= 2:
            names_to_strip.append(st["givenName"])
    names_to_strip.sort(key=len, reverse=True)

    if names_to_strip:
        joined = "|".join(re.escape(n) for n in names_to_strip)
        # 문두에서 '아윤이랑 서윤이가 ', '김태리는 ', '태리 ' 등 반복 제거 (조사는 이름 직후에만 매칭)
        for _ in range(5):
            new_s = re.sub(
                rf"^\s*(?:{joined})(?:이가|이는|이도|이와|이랑|이의|가|은|는|도|와|과|랑|이랑|하고)?(?:\s*[,·/]\s*|\s+)",
                "",
                s,
            )
            if new_s == s:
                break
            s = new_s

    # 문두의 '오늘 ', '어제 ' 등 불필요한 시점 부사 정리
    s = re.sub(r"^\s*(?:오늘|어제|그제|금일)\s+", "", s)
    return s.strip()


def polish_to_neis_style(raw_text, students, category="observation", details=None):
    """
    교사용 빠른 메모를 나이스(NEIS) 학교생활기록부 개조식 문체('~함.', '~보임.', '~돋보임.')로 자연스럽게 다듬습니다.
    부정·날것의 표현이 섞여 있으면 교육적·성장지향적 표현으로 순화합니다.
    """
    details = details or {}
    cleaned = _strip_student_names_and_dates(raw_text, students)
    if not cleaned:
        cleaned = (raw_text or "").strip()

    # 출결은 간결한 사유 요약이 핵심
    if category == "attendance":
        att_s = cleaned
        for w in ("결석계 냈음", "결석계 냄", "결석계 제출함", "결석계 제출", "서류 냄", "나이스 입력함"):
            att_s = att_s.replace(w, "").strip(" ,./")
        return att_s or f"{details.get('attendanceReason', '질병')} 사유 출결 기록"

    # 수업일지는 진도 요약형 유지
    if category == "class_log":
        s = re.sub(r"^\s*[1-6]\s*교시\s*", "", cleaned).strip()
        if details.get("subject"):
            s = re.sub(rf"^\s*{re.escape(details['subject'])}\s*(?:시간에|시간)?\s*", "", s).strip()
        return s or cleaned

    # 민감/부정 행동 키워드가 포함된 경우 성장형 문장으로 교육적 순화 보조
    sensitive_map = [
        (("싸움", "다툼", "갈등", "다퉜", "싸웠"), "교우 관계에서 의견 차이가 있을 때 교사의 조언을 바탕으로 친구의 입장을 이해하고 대화로 원만하게 해결하는 방법을 익혀 나가고 있음."),
        (("울면서", "울음", "흥분", "화내", "짜증", "소리 지", "소리지"), "감정이 고조되는 상황에서 교사와의 대화와 격려를 통해 자신의 마음을 차분한 말로 표현하고 스스로 감정을 조절하는 힘을 길러 나가고 있음."),
        (("소극적", "발표를 부끄", "목소리가 작", "참여에 어려움"), "차분하게 수업을 경청하며 교사와 친구들의 격려 속에서 모둠 및 발표 활동에 점차 자신감을 가지고 참여하려는 모습을 보임."),
        (("잃어버", "분실", "안 챙", "정리가 안"), "자신의 학습 준비물과 주변 자리를 스스로 점검하고 정돈하는 기본 생활 습관을 꾸준히 다져 나가고 있음."),
        (("미이행", "숙제 안", "과제 안"), "자신에게 주어진 학습 과제와 역할을 끝까지 완수하기 위해 계획을 세워 실천하려는 태도를 키워 나가고 있음."),
    ]
    for triggers, reframed in sensitive_map:
        if any(t in cleaned for t in triggers) and category != "counseling":
            return reframed

    # 구어체 종결어미를 깔끔한 생기부 개조식 종결어미로 변환
    s = cleaned.rstrip(".!~ ")

    replacements = [
        (r"도와줬어(?:요)?$", "도와주며 친구를 배려하는 모습을 보임"),
        (r"도와주었어(?:요)?$", "도와주며 친구를 배려하는 모습을 보임"),
        (r"도와줌$", "도와주며 교우들과 따뜻하게 협력함"),
        (r"(?:같이\s*|함께\s*)?가줌$", "함께 동행하여 도와주는 등 친구를 배려하는 마음이 돋보임"),
        (r"(?:같이\s*|함께\s*)?가줬어(?:요)?$", "함께 동행하여 도와주는 등 친구를 배려하는 마음이 돋보임"),
        (r"챙겨줌$", "세심하게 챙겨 주는 등 타인을 배려하는 태도가 돋보임"),
        (r"챙겨줬어(?:요)?$", "세심하게 챙겨 주는 등 타인을 배려하는 태도가 돋보임"),
        (r"발표 잘했어(?:요)?$", "자신의 생각을 또렷하고 자신감 있게 발표함"),
        (r"발표 잘함$", "자신의 생각을 조리 있고 자신감 있게 발표함"),
        (r"열심히 했어(?:요)?$", "적극적이고 성실한 태도로 활동에 참여함"),
        (r"열심히 함$", "적극적이고 성실한 태도로 활동에 참여함"),
        (r"열심히 참여했어(?:요)?$", "높은 흥미를 보이고 적극적으로 참여함"),
        (r"잘했어(?:요)?$", "성실하고 주도적으로 수행함"),
        (r"잘함$", "우수한 태도로 성실하게 수행함"),
        (r"했어(?:요)?$", "함"),
        (r"였어(?:요)?$", "임"),
        (r"갔어(?:요)?$", "감"),
        (r"왔어(?:요)?$", "옴"),
        (r"봤어(?:요)?$", "봄"),
        (r"줬어(?:요)?$", "줌"),
        (r"냈어(?:요)?$", "냄"),
        (r"보였어(?:요)?$", "보임"),
        (r"좋았어(?:요)?$", "우수함"),
        (r"좋음$", "우수한 모습을 보임"),
        (r"최고$", "매우 모범적인 모습을 보임"),
        (r"합니다$", "함"),
        (r"했습니다$", "함"),
        (r"보입니다$", "보임"),
        (r"있습니다$", "있음"),
        (r"입니다$", "임"),
        (r"어요$", "음"),
        (r"아요$", "음"),
        (r"했음$", "함"),
    ]
    for pat, rep in replacements:
        new_s = re.sub(pat, rep, s)
        if new_s != s:
            s = new_s
            break

    # 이미 개조식 어미('함', '임', '보임', '돋보임', '있음', '줌', '냄', '감')로 끝나지 않으면 자연스럽게 마무리
    if not re.search(r"(?:함|임|음|보임|돋보임|있음|없음|우수함|원만함|성실함|줌|냄|됨|감|옴|봄)$", s):
        s = s + " 모습을 보임" if s.endswith(("하는", "려는", " 돕는", " 챙기는")) else s + "함" if s.endswith(("참여", "발표", "정리", "완성", "주도", "조율", "집중", "실천", "노력", "수행", "해결", "작성", "관찰", "탐구", "협력", "배려", "양보")) else s

    if not s.endswith("."):
        s += "."
    return s


def extract_keywords(text, details):
    kws = []
    if details.get("subject"):
        kws.append(details["subject"])
    if details.get("category") == "creative" and details.get("creativeArea"):
        kws.append(details["creativeArea"])
    for tag, triggers in [
        ("발표·표현", ["발표", "의견", "말하기", "질문"]),
        ("배려·나눔", ["배려", "도와", "양보", "챙겨", "보건실", "위로"]),
        ("협력·리더십", ["모둠", "조율", "이끌", "역할 분담", "협동", "학급회의"]),
        ("자기주도·탐구", ["스스로", "탐구", "실험", "집중", "독서", "글쓰기"]),
        ("책임·성실", ["정리", "청소", "끝까지", "1인1역", "봉사", "분리수거", "준비물"]),
    ]:
        if any(t in text for t in triggers) and tag not in kws:
            kws.append(tag)
    return kws[:5]


def quick_analyze(raw_text, roster, forced_category="auto"):
    """입력창 타이핑 중 0ms 지연으로 실시간 미리보기 배지 정보를 반환합니다."""
    s = (raw_text or "").strip()
    if not s:
        return None
    students = match_students_in_text(s, roster)
    start_date, end_date = parse_dates_from_text(s)
    details = detect_category_and_details(s, students, forced_category=forced_category, iso_date=start_date)
    return {
        "students": students,
        "date": start_date,
        "endDate": end_date,
        **details,
    }


def organize_with_builtin_engine(raw_text, roster, forced_category="auto"):
    """오프라인/폴백 상황에서도 즉시 완벽한 레코드 객체를 생성하는 내장 스마트 엔진."""
    s = (raw_text or "").strip()
    students = match_students_in_text(s, roster)
    start_date, end_date = parse_dates_from_text(s)
    details = detect_category_and_details(s, students, forced_category=forced_category, iso_date=start_date)
    cat = details["category"]

    polished = polish_to_neis_style(s, students, category=cat, details=details)
    keywords = extract_keywords(s, details)

    cleaned_short = _strip_student_names_and_dates(s, students).rstrip(".! ")
    if cat == "subject":
        subj = details.get("subject") or "교과통합"
        et = details.get("evalType") or "수업관찰"
        summary = f"{subj} {et}" if et != "수업관찰" else f"{subj} 수업 활동"
    elif cat == "creative":
        area = details.get("creativeArea") or "창체(자율)"
        summary = f"{area} 활동 기록"
    elif cat == "attendance":
        summary = polished[:35]
    elif cat == "counseling":
        summary = cleaned_short[:35] or f"{details['counselingType']} {details['counselingMethod']} 상담"
    else:
        summary = cleaned_short[:30] or "관찰 기록"

    return {
        "category": cat,
        "date": start_date,
        "endDate": end_date,
        "students": students,
        "rawText": s,
        "polishedText": polished,
        "summary": summary,
        "keywords": keywords,
        "subject": details.get("subject") or "",
        "creativeArea": details.get("creativeArea") or "창체(자율)",
        "evalType": details.get("evalType") or ("창체누가기록" if cat == "creative" else "수업관찰"),
        "score": details.get("score"),
        "grade": details.get("grade"),
        "period": details.get("period") or "",
        "attendanceReason": details.get("attendanceReason") or "질병",
        "attendanceDetail": polished if cat == "attendance" else "",
        "docSubmitted": details.get("docSubmitted", False),
        "neisEntered": details.get("neisEntered", False),
        "counselingType": details.get("counselingType") or "기타",
        "counselingMethod": details.get("counselingMethod") or "면담",
        "engine": "내장 스마트 엔진",
    }


def _call_ai_json(prompt, cfg):
    provider = (cfg.get("aiProvider") or "gemini").lower()
    api_key = (cfg.get("aiApiKey") or "").strip()
    model = (cfg.get("aiModel") or "gemini-2.5-flash").strip()
    if not api_key:
        raise ValueError("AI API 키 없음")

    ctx = ssl.create_default_context()

    if provider == "openai":
        use_model = model if model.startswith(("gpt", "o")) else "gpt-4o-mini"
        req = urllib.request.Request(
            "https://api.openai.com/v1/chat/completions",
            data=json.dumps({
                "model": use_model,
                "response_format": {"type": "json_object"},
                "temperature": 0.2,
                "messages": [
                    {"role": "system", "content": "초등학교 교무수첩 및 학교생활기록부 전문 AI 비서입니다. 반드시 유효한 JSON만 출력하세요."},
                    {"role": "user", "content": prompt},
                ],
            }).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {api_key}",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=12, context=ctx) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return json.loads(data["choices"][0]["message"]["content"])

    # Gemini API
    candidates = []
    for m in [model, "gemini-2.5-flash", "gemini-flash-latest"]:
        clean_m = m.replace("models/", "").strip()
        if clean_m and clean_m not in candidates and "3.8" not in clean_m:
            candidates.append(clean_m)

    last_err = None
    for cand in candidates:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{urllib.parse.quote(cand)}:generateContent?key={urllib.parse.quote(api_key)}"
        body = {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.2,
                "responseMimeType": "application/json",
            },
        }
        req = urllib.request.Request(
            url,
            data=json.dumps(body).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=12, context=ctx) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                txt = data["candidates"][0]["content"]["parts"][0]["text"].strip()
                txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt, flags=re.DOTALL).strip()
                return json.loads(txt)
        except urllib.error.HTTPError as e:
            last_err = e
            if e.code in (401, 402, 403, 429):
                raise
            continue
    if last_err:
        raise last_err
    raise RuntimeError("AI 응답 실패")


def organize_note(raw_text, roster, cfg, forced_category="auto"):
    """
    메모를 분석·정리하여 노션 입력용 표준 레코드 딕셔너리를 반환합니다.
    AI API가 설정되어 있고 정상 응답하면 AI 정리를 사용하고,
    크레딧 소진(402)·오프라인 등 어떤 오류가 발생해도 내장 스마트 엔진으로 무중단 정리합니다.
    """
    base = organize_with_builtin_engine(raw_text, roster, forced_category=forced_category)

    if not cfg.get("useAiWhenAvailable", True) or not (cfg.get("aiApiKey") or "").strip():
        return base

    today_str = datetime.date.today().isoformat()
    weekday_kr = ["월", "화", "수", "목", "금", "토", "일"][datetime.date.today().weekday()]
    roster_str = ", ".join(f"{st['num']}번 {st['name']}" for st in roster)

    prompt = f"""오늘 날짜는 {today_str} ({weekday_kr}요일)입니다.
초등학교 4학년 1반 담임교사가 바탕화면 빠른입력창에 아래 메모를 적었습니다.
학급 아동명부: [{roster_str}]
강제 지정 카테고리: {forced_category} ('auto'이면 문맥으로 아래 6개 중 최적 선택)

[카테고리 선택지]
- "observation": 일상 행동·생활·교우관계·인성 관찰기록 (행발 기초자료)
- "attendance": 결석·조퇴·지각·체험학습·질병·법정전염병 등 출결사항
- "subject": 국어/수학/사회/과학/영어/체육/음악/미술/도덕/교과통합 수업 관찰 및 평가 누가기록
- "creative": 창의적 체험활동 — 창체(자율)/창체(동아리)/창체(봉사)/창체(진로) 누가기록
- "counseling": 학생 면담 또는 학부모 전화/방문 상담일지
- "class_log": 특정 학생이 아닌 학급 전체 수업 진도·일지

[생기부 문체 다듬기 규칙 (polishedText)]
1. 관찰/교과/창체 기록은 학교생활기록부 기재요령에 맞게 학생 본인의 이름은 주어에서 생략하고, 구체적 사실이 드러나는 개조식 문장('~함.', '~보임.', '~돋보임.', '~참여함.')으로 자연스럽게 다듬으세요.
2. 원문에 없는 허위 사실을 과장해서 지어내지 말고, 메모의 핵심 사실을 보존하되 거친 표현은 교육적·성장지향적 표현으로 순화하세요.
3. 출결(attendance)인 경우 polishedText와 attendanceDetail에는 '감기 몸살 결석', '독감(인플루엔자) 결석', '가족여행 교외체험학습'처럼 간결한 사유를 적으세요.

[입력 원문]
{raw_text}

아래 JSON 형식으로만 응답하세요:
{{
  "category": "observation | attendance | subject | creative | counseling | class_log",
  "studentNames": ["아동명부에서 일치하는 정확한 풀네임 배열"],
  "date": "YYYY-MM-DD",
  "endDate": "기간인 경우 YYYY-MM-DD 또는 null",
  "summary": "20자 이내 핵심 요약 제목",
  "polishedText": "다듬어진 생기부용 문장 또는 정리 내용",
  "keywords": ["핵심키워드1", "핵심키워드2"],
  "subject": "국어|수학|사회|과학|영어|체육|음악|미술|도덕|교과통합 중 하나 또는 빈 문자열",
  "creativeArea": "창체(자율)|창체(동아리)|창체(봉사)|창체(진로)",
  "evalType": "수업관찰|창체누가기록|수행평가|형성평가|퀴즈|맞자평|다채움 진단평가|질문 수준 분석",
  "attendanceReason": "질병|미인정|교외체험학습|법정전염병|경조사|출석인정",
  "attendanceDetail": "출결 상세 사유",
  "docSubmitted": false,
  "neisEntered": false,
  "counselingType": "문제행동|학교폭력|성|대인관계|성격|진로|가정|기타",
  "counselingMethod": "전화|면담|기타",
  "period": "1교시~6교시 또는 빈 문자열"
}}"""

    try:
        ai_res = _call_ai_json(prompt, cfg)
        if forced_category and forced_category != "auto":
            ai_cat = forced_category
        else:
            ai_cat = ai_res.get("category") or base["category"]
            if ai_cat not in ("observation", "attendance", "subject", "creative", "counseling", "class_log"):
                ai_cat = base["category"]

        # 학생 매칭: AI 결과 + 내장 매칭 합집합(순서 유지, 아동명부 검증)
        by_name = {st["name"]: st for st in roster}
        ai_students = []
        seen_ids = set()
        for nm in ai_res.get("studentNames") or []:
            if nm in by_name and by_name[nm]["id"] not in seen_ids:
                seen_ids.add(by_name[nm]["id"])
                ai_students.append(by_name[nm])
        for st in base["students"]:
            if st["id"] not in seen_ids:
                seen_ids.add(st["id"])
                ai_students.append(st)

        base.update({
            "category": ai_cat,
            "students": ai_students,
            "date": ai_res.get("date") or base["date"],
            "endDate": ai_res.get("endDate") or base["endDate"],
            "summary": (ai_res.get("summary") or base["summary"]).strip(),
            "polishedText": (ai_res.get("polishedText") or base["polishedText"]).strip(),
            "keywords": ai_res.get("keywords") or base["keywords"],
            "subject": ai_res.get("subject") or base["subject"],
            "creativeArea": ai_res.get("creativeArea") or base["creativeArea"],
            "evalType": ai_res.get("evalType") or base["evalType"],
            "attendanceReason": ai_res.get("attendanceReason") or base["attendanceReason"],
            "attendanceDetail": ai_res.get("attendanceDetail") or base["attendanceDetail"],
            "docSubmitted": bool(ai_res.get("docSubmitted", base["docSubmitted"])),
            "neisEntered": bool(ai_res.get("neisEntered", base["neisEntered"])),
            "counselingType": ai_res.get("counselingType") or base["counselingType"],
            "counselingMethod": ai_res.get("counselingMethod") or base["counselingMethod"],
            "period": ai_res.get("period") or base["period"],
            "engine": f"AI ({cfg.get('aiProvider', 'gemini').upper()})",
        })
        return base
    except Exception:
        # AI 크레딧 소진(402) 등 오류 시에도 흐름이 절대 끊기지 않도록 내장 스마트 엔진 결과 반환
        return base
