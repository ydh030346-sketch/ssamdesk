# -*- coding: utf-8 -*-
"""
쌤 데스크 — 교실 도구 3종 (Pure WinForms, 0.01s 실행)
  1. VisualTimerForm    : 수업 비주얼 타이머 & 스톱워치 (원형 파이, TV 큰 화면, 종료 차임)
  2. TimetableDdayForm  : 우리 반 시간표 (NEIS 연동 + 클릭 편집 + 현재/다음 교시 + 3분 전 알림)
                          & 학사일정 D-Day (NEIS 연동 + 직접 추가)
  3. SnippetsForm       : 상용구 클립보드 (카테고리/검색 + 원클릭 복사)
"""

import ctypes
import datetime
import json
import math
import os
import random
import re
import threading
import time
import urllib.parse
import urllib.request
import uuid
import winsound

import clr
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Drawing as SD
import System.Drawing.Drawing2D as SD2D
import System.Windows.Forms as WF

try:
    import ezedu_sync
except Exception:
    ezedu_sync = None

# ── Win32 / DWM 둥근 모서리 & 드래그 ─────────────────────────────────────────
user32 = ctypes.windll.user32
dwmapi = ctypes.windll.dwmapi
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2
WM_NCLBUTTONDOWN = 0x00A1
HTCAPTION = 2


def apply_rounded_corners(hwnd):
    try:
        pref = ctypes.c_int(DWMWCP_ROUND)
        dwmapi.DwmSetWindowAttribute(
            ctypes.c_void_p(int(hwnd)),
            DWMWA_WINDOW_CORNER_PREFERENCE,
            ctypes.byref(pref),
            ctypes.sizeof(pref),
        )
    except Exception:
        pass


def snap_to_screen_edges(nx, ny, w, h, snap_px=20):
    """모니터 작업 영역(WorkingArea)의 4변 및 4모서리에 자석처럼 흡착합니다 (Alt 키로 일시 해제)."""
    try:
        if (WF.Control.ModifierKeys & WF.Keys.Alt) == WF.Keys.Alt:
            return int(nx), int(ny)
        wa = WF.Screen.FromPoint(SD.Point(int(nx + w // 2), int(ny + h // 2))).WorkingArea
        if abs(nx - wa.Left) <= snap_px:
            nx = wa.Left
        elif abs((nx + w) - wa.Right) <= snap_px:
            nx = wa.Right - w
        if abs(ny - wa.Top) <= snap_px:
            ny = wa.Top
        elif abs((ny + h) - wa.Bottom) <= snap_px:
            ny = wa.Bottom - h
    except Exception:
        pass
    return int(nx), int(ny)


def attach_magnetic_drag(form, controls, snap_px=20):
    """컨트롤 드래그 시 화면 가장자리/모서리에 자석처럼 딱 붙는 이동 핸들러를 부착합니다."""
    state = {"active": False, "mx": 0, "my": 0, "wx": 0, "wy": 0}

    def on_down(s, e):
        if e.Button == WF.MouseButtons.Left:
            pt = WF.Control.MousePosition
            state["active"] = True
            state["mx"], state["my"] = pt.X, pt.Y
            state["wx"], state["wy"] = form.Location.X, form.Location.Y

    def on_move(s, e):
        if state["active"]:
            pt = WF.Control.MousePosition
            nx = state["wx"] + (pt.X - state["mx"])
            ny = state["wy"] + (pt.Y - state["my"])
            nx, ny = snap_to_screen_edges(nx, ny, form.Width, form.Height, snap_px=snap_px)
            form.Location = SD.Point(nx, ny)

    def on_up(s, e):
        if e.Button == WF.MouseButtons.Left:
            state["active"] = False

    refs = getattr(form, "_drag_refs", None)
    if refs is None:
        refs = []
        form._drag_refs = refs
    refs.extend([on_down, on_move, on_up])

    for ctrl in controls:
        ctrl.Cursor = WF.Cursors.SizeAll
        ctrl.MouseDown += on_down
        ctrl.MouseMove += on_move
        ctrl.MouseUp += on_up


def start_drag(hwnd):
    try:
        user32.ReleaseCapture()
        user32.SendMessageW(ctypes.c_void_p(int(hwnd)), WM_NCLBUTTONDOWN, HTCAPTION, 0)
    except Exception:
        pass


def c_hex(hex_str, alpha=255):
    h = hex_str.lstrip("#")
    return SD.Color.FromArgb(alpha, int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def draw_pushpin(g, cx, cy, pinned=True, color=None):
    """선명한 벡터 압정 아이콘 (Malgun Gothic 이모지 두부 현상 방지)."""
    g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
    col = color or (c_hex("#2563EB") if pinned else c_hex("#9CA3AF"))
    pen = SD.Pen(col, 1.8)
    brush = SD.SolidBrush(col)
    if pinned:
        # 세워진 압정
        g.FillEllipse(brush, float(cx - 4.2), float(cy - 6.8), 8.4, 4.2)
        g.FillRectangle(brush, float(cx - 2.3), float(cy - 3.6), 4.6, 4.6)
        g.FillEllipse(brush, float(cx - 5.2), float(cy + 0.3), 10.4, 3.2)
        g.DrawLine(pen, float(cx), float(cy + 3.0), float(cx), float(cy + 7.4))
    else:
        # 45도 기울어진 해제 압정
        state = g.Save()
        g.TranslateTransform(float(cx), float(cy))
        g.RotateTransform(38.0)
        g.DrawEllipse(pen, -3.8, -6.2, 7.6, 3.8)
        g.DrawLine(pen, -2.0, -2.4, -2.0, 1.5)
        g.DrawLine(pen, 2.0, -2.4, 2.0, 1.5)
        g.DrawLine(pen, -4.8, 1.5, 4.8, 1.5)
        g.DrawLine(pen, 0.0, 1.5, 0.0, 6.8)
        g.Restore(state)
    pen.Dispose()
    brush.Dispose()


BELL_SOUND_OPTIONS = [
    ("orgel", "은은한 오르골 아르페지오", "따뜻한 일렉트릭 피아노·오르골 화음 (기본, 4.2초)"),
    ("westminster", "학교 종소리 (웨스트민스터)", "익숙한 딩-동-댕-동 학교 종소리 (부드러운 벨, 4.4초)"),
    ("marimba", "경쾌한 마림바 멜로디", "밝고 산뜻한 초등 교실용 마림바 5음계 (3.0초)"),
    ("kalimba", "포근한 칼림바 (아침 햇살)", "영롱하고 차분한 칼림바 멜로디 (3.6초)"),
    ("chime4", "맑은 4음 실로폰 차임", "짧고 깔끔한 도-미-솔-도 실로폰 종소리 (2.2초)"),
    ("harp", "잔잔한 하프 글리산도", "부드럽게 올라가는 우아한 하프 아르페지오 (3.2초)"),
    ("dingdong", "심플 딩동 안내음", "방송실 스타일의 깔끔한 2음 딩-동 (1.9초)"),
    ("custom", "내 음악 파일 (.wav)", "직접 가지고 있는 WAV 효과음·노래 파일 사용"),
    ("mute", "무음 (화면 알림만)", "소리 없이 알림 카드만 조용히 표시"),
]


def _synth_bell_wav(sound_id):
    """선택된 sound_id에 맞는 고음질 교실용 알림음 WAV를 합성·캐시합니다."""
    import struct, tempfile, wave
    sid = sound_id if sound_id in {k for k, _, _ in BELL_SOUND_OPTIONS} else "orgel"
    wav_path = os.path.join(tempfile.gettempdir(), f"ssaemdesk_bell_{sid}_v1.wav")
    if os.path.exists(wav_path) and os.path.getsize(wav_path) > 12000:
        return wav_path

    sr = 22050
    two_pi = 2.0 * math.pi

    if sid == "westminster":
        # 클래식 학교 종소리 (E4-C4-D4-G3 / G3-D4-E4-C4, 부드러운 튜블러 벨)
        dur = 4.6
        notes = [
            (0.00, 329.63, 1.3, 0.24),  # E4
            (0.55, 261.63, 1.3, 0.24),  # C4
            (1.10, 293.66, 1.3, 0.24),  # D4
            (1.65, 196.00, 1.6, 0.26),  # G3
            (2.40, 196.00, 1.3, 0.23),  # G3
            (2.95, 293.66, 1.3, 0.24),  # D4
            (3.50, 329.63, 1.3, 0.24),  # E4
            (4.05, 261.63, 1.4, 0.26),  # C4
        ]
        harmonics = [(1.0, 1.0, 1.6), (2.0, 0.38, 2.8), (3.0, 0.16, 4.5), (4.2, 0.06, 7.0)]
        att_s = 0.014
    elif sid == "marimba":
        # 밝고 경쾌한 마림바 펜타토닉 멜로디 (C5-D5-E5-G5-A5-G5-E5-C6)
        dur = 3.1
        notes = [
            (0.00, 523.25, 0.55, 0.26),  # C5
            (0.20, 587.33, 0.55, 0.24),  # D5
            (0.40, 659.25, 0.60, 0.26),  # E5
            (0.62, 783.99, 0.65, 0.27),  # G5
            (0.92, 880.00, 0.65, 0.25),  # A5
            (1.18, 783.99, 0.60, 0.24),  # G5
            (1.44, 659.25, 0.65, 0.24),  # E5
            (1.75, 1046.50, 1.25, 0.28), # C6
            (1.75, 523.25, 1.25, 0.16),  # C5 화음
        ]
        harmonics = [(1.0, 1.0, 4.2), (3.98, 0.22, 11.0)]
        att_s = 0.006
    elif sid == "kalimba":
        # 포근한 칼림바 멜로디 (G4-B4-D5-G5-F#5-D5-B4-G5)
        dur = 3.6
        notes = [
            (0.00, 392.00, 1.3, 0.22),   # G4
            (0.32, 493.88, 1.3, 0.20),   # B4
            (0.64, 587.33, 1.4, 0.21),   # D5
            (0.96, 783.99, 1.5, 0.20),   # G5
            (1.42, 739.99, 1.3, 0.18),   # F#5
            (1.74, 587.33, 1.3, 0.19),   # D5
            (2.06, 493.88, 1.4, 0.19),   # B4
            (2.42, 783.99, 1.5, 0.21),   # G5
            (2.42, 392.00, 1.5, 0.15),   # G4
        ]
        harmonics = [(1.0, 1.0, 2.3), (2.0, 0.15, 5.0), (2.9, 0.12, 8.5)]
        att_s = 0.008
    elif sid == "chime4":
        # 맑은 4음 실로폰 차임 (C5-E5-G5-C6)
        dur = 2.3
        notes = [
            (0.00, 523.25, 1.0, 0.24),
            (0.28, 659.25, 1.0, 0.24),
            (0.56, 783.99, 1.1, 0.25),
            (0.86, 1046.50, 1.4, 0.28),
        ]
        harmonics = [(1.0, 1.0, 2.4), (2.0, 0.28, 4.5), (3.0, 0.12, 7.5)]
        att_s = 0.007
    elif sid == "harp":
        # 잔잔한 하프 글리산도 (C4-D4-E4-G4-A4-C5-D5-E5-G5-C6)
        dur = 3.4
        harp_freqs = [261.63, 293.66, 329.63, 392.00, 440.00, 523.25, 587.33, 659.25, 783.99, 1046.50]
        notes = [(i * 0.16, f, 1.9, 0.16) for i, f in enumerate(harp_freqs)]
        harmonics = [(1.0, 1.0, 1.7), (2.0, 0.30, 3.4), (3.0, 0.10, 5.5)]
        att_s = 0.012
    elif sid == "dingdong":
        # 방송실 심플 2음 딩-동 (G5 -> E5)
        dur = 2.0
        notes = [
            (0.00, 783.99, 1.1, 0.28),  # G5
            (0.48, 659.25, 1.5, 0.28),  # E5
        ]
        harmonics = [(1.0, 1.0, 2.2), (2.0, 0.32, 4.0), (3.0, 0.10, 6.5)]
        att_s = 0.010
    else:
        # orgel (기본): 부드러운 Cmaj9 -> Fmaj7 -> C5 오르골/일렉트릭 피아노
        dur = 4.2
        notes = [
            (0.00, 261.63, 2.2, 0.16),
            (0.28, 329.63, 2.0, 0.14),
            (0.56, 392.00, 1.9, 0.13),
            (0.84, 493.88, 1.8, 0.11),
            (1.12, 587.33, 1.9, 0.10),
            (1.65, 349.23, 2.1, 0.14),
            (1.93, 440.00, 2.0, 0.13),
            (2.21, 523.25, 1.9, 0.12),
            (2.52, 659.25, 1.6, 0.10),
            (2.90, 523.25, 1.3, 0.09),
        ]
        harmonics = [(1.0, 1.0, 1.9), (2.0, 0.24, 3.5), (3.0, 0.08, 5.0)]
        att_s = 0.025

    n = int(sr * dur)
    buf = [0.0] * n
    for t0, freq, ndur, amp in notes:
        i0 = int(t0 * sr)
        i1 = min(n, int((t0 + ndur) * sr))
        for i in range(i0, i1):
            t = (i - i0) / float(sr)
            att = min(1.0, t / att_s)
            sig = 0.0
            for mult, h_amp, h_dec in harmonics:
                sig += h_amp * math.sin(two_pi * freq * mult * t) * math.exp(-t * h_dec)
            buf[i] += sig * att * amp

    fade_n = int(sr * 0.35)
    for k in range(fade_n):
        idx = n - fade_n + k
        if idx >= 0:
            buf[idx] *= (1.0 - k / float(fade_n))
    peak = max([abs(x) for x in buf] + [1e-6])
    scale = min(1.0, 0.82 / peak)
    with wave.open(wav_path, "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        frames = bytearray()
        for x in buf:
            v = int(max(-32767, min(32767, x * scale * 32767)))
            frames += struct.pack("<h", v)
        wf.writeframes(bytes(frames))
    return wav_path


def play_chime_async(sound_id="orgel", custom_path=""):
    """선택한 수업 시작 알림음(또는 사용자 WAV 파일)을 비동기로 재생합니다."""
    if sound_id == "mute":
        return

    def _run():
        try:
            if sound_id == "custom" and custom_path and os.path.isfile(custom_path):
                wp = custom_path
            else:
                wp = _synth_bell_wav(sound_id or "orgel")
            winsound.PlaySound(wp, winsound.SND_FILENAME | winsound.SND_ASYNC)
        except Exception:
            try:
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
            except Exception:
                pass
    threading.Thread(target=_run, daemon=True).start()


# ── 기본 데이터 ───────────────────────────────────────────────────────────────
DEFAULT_PERIOD_TIMES = [
    {"period": 1, "start": "09:00", "end": "09:40"},
    {"period": 2, "start": "09:50", "end": "10:30"},
    {"period": 3, "start": "10:40", "end": "11:20"},
    {"period": 4, "start": "11:30", "end": "12:10"},
    {"period": 5, "start": "13:00", "end": "13:40"},
    {"period": 6, "start": "13:50", "end": "14:30"},
]

WEEKDAY_NAMES = ["월", "화", "수", "목", "금"]

def build_official_doc_text(ref_no="", subject="", when="", where="", target="", details="", attachments=""):
    """대한민국 공문서(K-에듀파인) 표준 기안 서식을 정확한 항목 기호와 띄어쓰기로 생성합니다."""
    today = datetime.date.today()
    wd_kr = ["월", "화", "수", "목", "금", "토", "일"][today.weekday()]
    today_dot = f"{today.year}. {today.month}. {today.day}."

    lines = []
    ref = (ref_no or "").strip()
    subj = (subject or "").strip() or "OO 업무 추진 사항"

    if ref:
        lines.append(f"1. 관련: {ref}")
        lines.append(f"2. 위 호와 관련하여 {subj}을(를) 아래와 같이 제출(안내)합니다.")
    else:
        lines.append(f"1. {subj}을(를) 아래와 같이 안내(실시)하고자 합니다.")

    sub_items = []
    if (when or "").strip():
        sub_items.append(("일시", when.strip()))
    if (where or "").strip():
        sub_items.append(("장소", where.strip()))
    if (target or "").strip():
        sub_items.append(("대상", target.strip()))

    detail_lines = [ln.strip() for ln in (details or "").splitlines() if ln.strip()]
    if detail_lines:
        sub_items.append(("내용", detail_lines))

    if not sub_items:
        sub_items = [
            ("일시", f"{today_dot}({wd_kr}) 00:00~00:00"),
            ("장소", "본교 OO실"),
            ("대상", "O학년 O반"),
            ("내용", ["세부 내용 1", "세부 내용 2"]),
        ]

    hangul_idx = ["가", "나", "다", "라", "마", "바", "사", "아"]
    for idx, (label, val) in enumerate(sub_items):
        mk = hangul_idx[idx] if idx < len(hangul_idx) else str(idx + 1)
        if isinstance(val, list):
            if len(val) == 1:
                lines.append(f"  {mk}. {label}: {val[0]}")
            else:
                lines.append(f"  {mk}. {label}")
                for j, dl in enumerate(val, 1):
                    lines.append(f"    {j}) {dl}")
        else:
            lines.append(f"  {mk}. {label}: {val}")

    att_lines = [ln.strip() for ln in (attachments or "").splitlines() if ln.strip()]
    if att_lines:
        lines.append("")
        if len(att_lines) == 1:
            a0 = att_lines[0]
            if not a0.endswith("."):
                a0 += "."
            lines.append(f"붙임  {a0}  끝.")
        else:
            for i, al in enumerate(att_lines, 1):
                if not al.endswith("."):
                    al += "."
                prefix = "붙임  " if i == 1 else "      "
                suffix = "  끝." if i == len(att_lines) else ""
                lines.append(f"{prefix}{i}. {al}{suffix}")
    else:
        lines[-1] = lines[-1] + "  끝."

    return "\r\n".join(lines)


OFFICIAL_DOC_SNIPPETS = [
    {
        "id": "s_doc_basic",
        "category": "공문·생기부",
        "title": "[공문] 기본 기안 서식 (관련호 + 가/나/다 + 붙임 끝.)",
        "content": (
            "1. 관련: OO교육지원청 OO과-0000(2026. 00. 00.)\n"
            "2. 위 호와 관련하여 OO을(를) 아래와 같이 제출합니다.\n"
            "  가. 일시: 2026. 00. 00.(요일) 00:00~00:00\n"
            "  나. 장소: 본교 OO실\n"
            "  다. 대상: O학년 O반\n"
            "  라. 내용\n"
            "    1) 세부 내용 1\n"
            "    2) 세부 내용 2\n\n"
            "붙임  OO 제출 서식 1부.  끝."
        ),
    },
    {
        "id": "s_doc_plan",
        "category": "공문·생기부",
        "title": "[공문] 자체 계획·안내 기안 (관련호 없음)",
        "content": (
            "1. 본교 O학년 O반 OO 운영 계획을 아래와 같이 안내(실시)하고자 합니다.\n"
            "  가. 목적: \n"
            "  나. 기간: 2026. 00. 00.(요일) ~ 00. 00.(요일)\n"
            "  다. 대상: O학년 O반 학생\n"
            "  라. 주요 내용\n"
            "    1) 세부 내용 1\n"
            "    2) 세부 내용 2\n\n"
            "붙임  세부 운영 계획 1부.  끝."
        ),
    },
    {
        "id": "s_doc_none",
        "category": "공문·생기부",
        "title": "[공문] 해당 사항 없음 보고",
        "content": (
            "1. 관련: OO교육지원청 OO과-0000(2026. 00. 00.)\n"
            "2. 위 호와 관련하여 본교는 해당 사항이 없음을 보고합니다.  끝."
        ),
    },
    {
        "id": "s_doc_trip",
        "category": "공문·생기부",
        "title": "[공문] 체험학습·행사 결과 보고",
        "content": (
            "1. 관련: 본교-0000(2026. 00. 00.)\n"
            "2. 위 호와 관련하여 O학년 O반 현장체험학습 실시 결과를 아래와 같이 보고합니다.\n"
            "  가. 일시: 2026. 00. 00.(요일) 09:00~15:00\n"
            "  나. 장소: \n"
            "  다. 참여 인원: 학생 O명, 인솔 교사 O명\n"
            "  라. 특이 사항: 안전사고 없이 정상 실시함.\n\n"
            "붙임  활동 사진 대지 1부.  끝."
        ),
    },
    {
        "id": "s_doc_hierarchy",
        "category": "공문·생기부",
        "title": "[공문] 표준 항목 기호·들여쓰기 틀 (1.→가.→1)→가))",
        "content": (
            "1. 첫째 항목\n"
            "  가. 둘째 항목\n"
            "    1) 셋째 항목\n"
            "      가) 넷째 항목\n"
            "        (1) 다섯째 항목\n"
            "          (가) 여섯째 항목\n\n"
            "붙임  1. 관련 서류 1부.\n"
            "      2. 세부 계획서 1부.  끝."
        ),
    },
]

DEFAULT_SNIPPETS = list(OFFICIAL_DOC_SNIPPETS) + [
    {
        "id": "s_greeting",
        "category": "학부모안내",
        "title": "가정통신문 기본 인사말",
        "content": "안녕하십니까? 학부모님 가정에 건강과 평안이 가득하시길 기원합니다.\n다름이 아니라 아래와 같이 안내드리오니 확인 부탁드립니다.",
    },
    {
        "id": "s_closing",
        "category": "학부모안내",
        "title": "안내 문자 마무리 인사",
        "content": "궁금하신 사항이 있으시면 언제든 편하게 연락 주시기 바랍니다. 감사합니다. :)",
    },
    {
        "id": "s_absent",
        "category": "학부모안내",
        "title": "교외체험학습/출결 서류 안내",
        "content": "교외체험학습 신청서는 실시 3일 전까지 제출해 주시고, 다녀온 후 7일 이내에 보고서를 제출해 주시면 출석으로 인정됩니다.",
    },
    {
        "id": "s_record1",
        "category": "공문·생기부",
        "title": "행동특성 - 배려와 협동",
        "content": "평소 온화하고 배려심이 깊어 친구들의 의견을 경청하며, 모둠 활동 시 맡은 역할을 성실히 수행하여 학급의 화목한 분위기 조성에 기여함.",
    },
    {
        "id": "s_record2",
        "category": "공문·생기부",
        "title": "공문 결재 마무리 문구",
        "content": "붙임과 같이 제출하오니 검토 후 결재하여 주시기 바랍니다.  끝.",
    },
    {
        "id": "s_school",
        "category": "학교정보",
        "title": "학교 기본 정보 (수정해서 사용)",
        "content": "학교명: OO초등학교\n교무실: 043-000-0000\n행정실: 043-000-0001\n주소: 충북 증평군 ...",
    },
]

SNIPPET_CATEGORIES = ["전체", "학교정보", "학부모안내", "공문·생기부", "기타"]


# ── NEIS Open API 헬퍼 ────────────────────────────────────────────────────────
def _neis_get(endpoint, params, timeout=8):
    qs = urllib.parse.urlencode({k: v for k, v in params.items() if v is not None and v != ""})
    url = f"https://open.neis.go.kr/hub/{endpoint}?{qs}"
    req = urllib.request.Request(url, headers={"User-Agent": "SsaemDesk/5.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    return json.loads(raw)


def fetch_neis_timetable(atpt_code, schul_code, grade, class_nm, school_name="", api_key=""):
    """
    이번 주(월~금) 시간표를 NEIS에서 조회합니다.
    - API 키가 없을 때 NEIS가 1회 응답을 5건으로 제한(sample 모드)하는 문제를 해결하기 위해
      월~금 요일별 조회 + 6교시 보완 조회를 병렬로 수행합니다.
    반환: ({"0": {"1": "국어", ...}, ...}, "12/21~12/25")
    """
    if not atpt_code or not schul_code:
        raise ValueError("학교 정보가 설정되지 않았습니다. 설정에서 학교를 먼저 선택해 주세요.")

    today = datetime.date.today()
    wd = today.weekday()
    if wd >= 5:
        monday = today + datetime.timedelta(days=(7 - wd))
    else:
        monday = today - datetime.timedelta(days=wd)
    friday = monday + datetime.timedelta(days=4)

    if "고등학교" in school_name or school_name.endswith("고"):
        endpoints = ["hisTimetable", "misTimetable", "elsTimetable"]
    elif "중학교" in school_name or school_name.endswith("중"):
        endpoints = ["misTimetable", "elsTimetable", "hisTimetable"]
    else:
        endpoints = ["elsTimetable", "misTimetable", "hisTimetable"]

    common = {
        "Type": "json",
        "ATPT_OFCDC_SC_CODE": atpt_code,
        "SD_SCHUL_CODE": schul_code,
        "GRADE": str(grade),
        "CLASS_NM": str(class_nm),
    }
    if api_key:
        common["KEY"] = api_key

    def _collect_rows(rows, grid):
        for r in rows:
            raw_subj = r.get("ITRT_CNTNT")
            if raw_subj is None:
                continue
            subj = str(raw_subj).strip().lstrip("-").strip()
            if not subj or subj.lower() == "none":
                continue
            ymd = str(r.get("ALL_TI_YMD") or "").strip()
            perio = str(r.get("PERIO") or "").strip()
            if len(ymd) == 8 and perio.isdigit():
                dt = datetime.date(int(ymd[:4]), int(ymd[4:6]), int(ymd[6:8]))
                d_idx = dt.weekday()
                if 0 <= d_idx <= 4:
                    grid[str(d_idx)][perio] = subj

    last_err = None
    for ep in endpoints:
        try:
            # 1) 먼저 주간 1회 조회 시도 (API 키가 있으면 한 번에 끝남)
            p_week = dict(common, pIndex=1, pSize=100, TI_FROM_YMD=monday.strftime("%Y%m%d"), TI_TO_YMD=friday.strftime("%Y%m%d"))
            data = _neis_get(ep, p_week)
            if ep not in data or len(data[ep]) < 2 or "row" not in data[ep][1]:
                continue

            grid = {str(d): {} for d in range(5)}
            head_list = data[ep][0].get("head", [])
            total_cnt = int(head_list[0].get("list_total_count", 0)) if head_list else 0
            week_rows = data[ep][1]["row"]
            _collect_rows(week_rows, grid)

            # 2) NEIS 키 미사용(5건 제한)으로 일부만 내려왔다면 월~금 요일별 + 6교시 병렬 조회!
            if len(week_rows) < total_cnt:
                day_results = []
                lock = threading.Lock()

                def _fetch_day(d_offset):
                    ymd = (monday + datetime.timedelta(days=d_offset)).strftime("%Y%m%d")
                    local_rows = []
                    try:
                        d_data = _neis_get(ep, dict(common, pIndex=1, pSize=10, ALL_TI_YMD=ymd))
                        if ep in d_data and len(d_data[ep]) >= 2 and "row" in d_data[ep][1]:
                            d_rows = d_data[ep][1]["row"]
                            local_rows.extend(d_rows)
                            dh = d_data[ep][0].get("head", [])
                            d_tot = int(dh[0].get("list_total_count", 0)) if dh else len(d_rows)
                            # 6교시(또는 7교시)가 5건 제한에 잘렸으면 추가 조회
                            if d_tot > len(d_rows):
                                for extra_p in ("6", "7"):
                                    if any(str(x.get("PERIO")) == extra_p for x in local_rows):
                                        continue
                                    ep_data = _neis_get(ep, dict(common, pIndex=1, pSize=5, ALL_TI_YMD=ymd, PERIO=extra_p))
                                    if ep in ep_data and len(ep_data[ep]) >= 2 and "row" in ep_data[ep][1]:
                                        local_rows.extend(ep_data[ep][1]["row"])
                    except Exception:
                        pass
                    if local_rows:
                        with lock:
                            day_results.extend(local_rows)

                threads = [threading.Thread(target=_fetch_day, args=(d,), daemon=True) for d in range(5)]
                for t in threads:
                    t.start()
                for t in threads:
                    t.join(timeout=10)
                _collect_rows(day_results, grid)

            if any(grid[str(d)] for d in range(5)):
                return grid, f"{monday.strftime('%m/%d')}~{friday.strftime('%m/%d')}"
        except Exception as e:
            last_err = e

    if last_err:
        raise RuntimeError(f"NEIS 시간표 조회 실패: {last_err}")
    raise RuntimeError("이번 주 NEIS 시간표 데이터가 없습니다. (방학이거나 학교에서 미등록 상태일 수 있습니다)")


def fetch_neis_schedule(atpt_code, schul_code, api_key="", days_ahead=120):
    """오늘부터 향후 days_ahead일간의 NEIS 학사일정을 조회합니다 (무키 5건 제한 자동 분할 조회)."""
    if not atpt_code or not schul_code:
        raise ValueError("학교 정보가 설정되지 않았습니다. 설정에서 학교를 먼저 선택해 주세요.")

    today = datetime.date.today()
    end_dt = today + datetime.timedelta(days=days_ahead)
    base = {
        "Type": "json",
        "pIndex": 1,
        "pSize": 100,
        "ATPT_OFCDC_SC_CODE": atpt_code,
        "SD_SCHUL_CODE": schul_code,
    }
    if api_key:
        base["KEY"] = api_key

    all_rows = []
    data = _neis_get("SchoolSchedule", dict(base, AA_FROM_YMD=today.strftime("%Y%m%d"), AA_TO_YMD=end_dt.strftime("%Y%m%d")))
    if "SchoolSchedule" in data and len(data["SchoolSchedule"]) >= 2 and "row" in data["SchoolSchedule"][1]:
        head = data["SchoolSchedule"][0].get("head", [])
        tot = int(head[0].get("list_total_count", 0)) if head else 0
        rows0 = data["SchoolSchedule"][1]["row"]
        all_rows.extend(rows0)

        # 무키 5건 제한에 걸렸다면 20일 단위로 분할 병렬 조회
        if len(rows0) < tot:
            lock = threading.Lock()
            step = 20
            ranges = []
            cur = today
            while cur <= end_dt:
                nxt = min(end_dt, cur + datetime.timedelta(days=step - 1))
                ranges.append((cur.strftime("%Y%m%d"), nxt.strftime("%Y%m%d")))
                cur = nxt + datetime.timedelta(days=1)

            def _fetch_chunk(f_ymd, t_ymd):
                try:
                    cd = _neis_get("SchoolSchedule", dict(base, AA_FROM_YMD=f_ymd, AA_TO_YMD=t_ymd))
                    if "SchoolSchedule" in cd and len(cd["SchoolSchedule"]) >= 2 and "row" in cd["SchoolSchedule"][1]:
                        with lock:
                            all_rows.extend(cd["SchoolSchedule"][1]["row"])
                except Exception:
                    pass

            threads = [threading.Thread(target=_fetch_chunk, args=rng, daemon=True) for rng in ranges]
            for t in threads:
                t.start()
            for t in threads:
                t.join(timeout=10)

    seen = set()
    items = []
    for r in all_rows:
        ymd = str(r.get("AA_YMD") or "").strip()
        title = str(r.get("EVENT_NM") or "").strip()
        if not ymd or len(ymd) != 8 or not title or title == "토요휴업일":
            continue
        date_str = f"{ymd[:4]}-{ymd[4:6]}-{ymd[6:8]}"
        key = (date_str, title)
        if key in seen:
            continue
        seen.add(key)
        items.append({
            "id": f"neis_{ymd}_{abs(hash(title)) % 100000}",
            "date": date_str,
            "title": title,
            "source": "NEIS",
        })
    items.sort(key=lambda x: x["date"])
    return items


# ── 공통 둥근 버튼/패널 헬퍼 ──────────────────────────────────────────────────
class DoubleBufferedPanel(WF.Panel):
    def __init__(self):
        super().__init__()
        self.DoubleBuffered = True


class PinButton(WF.Panel):
    """상단 우측 벡터 압정 버튼 (깜빡임 없음)."""
    def __init__(self, pinned=True, on_toggle=None, bg_color=None):
        super().__init__()
        self.DoubleBuffered = True
        self.Size = SD.Size(28, 28)
        self.BackColor = bg_color or SD.Color.Transparent
        self.Cursor = WF.Cursors.Hand
        self._pinned = pinned
        self._hover = False
        self._on_toggle = on_toggle
        self.Paint += self._on_paint
        self.MouseEnter += self._on_enter
        self.MouseLeave += self._on_leave
        self.Click += self._on_click

    def set_pinned(self, val):
        self._pinned = bool(val)
        self.Invalidate()

    def _on_enter(self, s, e):
        self._hover = True
        self.Invalidate()

    def _on_leave(self, s, e):
        self._hover = False
        self.Invalidate()

    def _on_click(self, s, e):
        self._pinned = not self._pinned
        self.Invalidate()
        if self._on_toggle:
            self._on_toggle(self._pinned)

    def _on_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        if self._hover:
            br = SD.SolidBrush(SD.Color.FromArgb(24, 0, 0, 0))
            g.FillEllipse(br, 2, 2, self.Width - 4, self.Height - 4)
            br.Dispose()
        draw_pushpin(g, self.Width / 2.0, self.Height / 2.0, pinned=self._pinned)


def make_flat_button(text, bg_hex, fg_hex="#FFFFFF", size=(70, 30), font_size=9.5, bold=False, border_hex=None):
    btn = WF.Button()
    btn.Text = text
    btn.FlatStyle = WF.FlatStyle.Flat
    btn.BackColor = c_hex(bg_hex)
    btn.ForeColor = c_hex(fg_hex)
    btn.FlatAppearance.BorderSize = 1 if border_hex else 0
    if border_hex:
        btn.FlatAppearance.BorderColor = c_hex(border_hex)
    btn.Size = SD.Size(size[0], size[1])
    style = SD.FontStyle.Bold if bold else SD.FontStyle.Regular
    btn.Font = SD.Font("Malgun Gothic", float(font_size), style)
    btn.Cursor = WF.Cursors.Hand
    btn.TabStop = False
    return btn


# ═══════════════════════════════════════════════════════════════════════════════
# 1번: 수업 비주얼 타이머 & 스톱워치 (VisualTimerForm)
# ═══════════════════════════════════════════════════════════════════════════════
class VisualTimerForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True

        self._large_mode = False
        self._mode = "timer"          # "timer" or "stopwatch"
        self._total_sec = 300         # 5분 기본
        self._remain_sec = 300.0
        self._elapsed_sec = 0.0
        self._running = False
        self._last_tick = time.monotonic()
        self._flash_until = 0.0

        self._normal_size = (340, 445)
        self._large_size = (520, 610)
        self.Size = SD.Size(*self._normal_size)

        # 초기 위치 (화면 우측 중앙)
        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 110)

        self._build_ui()

        self._timer = WF.Timer()
        self._timer.Interval = 50
        self._timer.Tick += self._on_tick
        self._timer.Start()

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _build_ui(self):
        # ── 상단 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 42)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#F8FAFC")
        self.hdr.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "수업 타이머"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#0F172A")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 11)
        self.hdr.Controls.Add(self.lbl_title)

        # TV 큰 화면 버튼
        self.btn_large = make_flat_button("TV 크게", "#EFF6FF", "#2563EB", (62, 24), 8.2, True, "#BFDBFE")
        self.btn_large.Location = SD.Point(self.hdr.Width - 128, 9)
        self.btn_large.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.btn_large.Click += self._toggle_large_mode
        self.hdr.Controls.Add(self.btn_large)

        # 압정 버튼
        self.btn_pin = PinButton(pinned=True, on_toggle=self._on_pin_toggle, bg_color=c_hex("#F8FAFC"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 7)
        self.btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.hdr.Controls.Add(self.btn_pin)

        # 닫기 버튼
        self.btn_close = make_flat_button("×", "#F8FAFC", "#64748B", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 7)
        self.btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))

        self.Controls.Add(self.hdr)

        # ── 모드 전환 탭 (타이머 / 스톱워치) ──
        self.mode_bar = WF.Panel()
        self.mode_bar.Size = SD.Size(self.Width - 28, 32)
        self.mode_bar.Location = SD.Point(14, 50)
        self.mode_bar.BackColor = c_hex("#F1F5F9")
        self.mode_bar.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.btn_mode_timer = make_flat_button("카운트다운 타이머", "#10B981", "#FFFFFF", (150, 26), 9.0, True)
        self.btn_mode_timer.Location = SD.Point(3, 3)
        self.btn_mode_timer.Click += lambda s, e: self._set_mode("timer")

        self.btn_mode_sw = make_flat_button("스톱워치", "#F1F5F9", "#475569", (150, 26), 9.0, False)
        self.btn_mode_sw.Location = SD.Point(157, 3)
        self.btn_mode_sw.Click += lambda s, e: self._set_mode("stopwatch")

        self.mode_bar.Controls.Add(self.btn_mode_timer)
        self.mode_bar.Controls.Add(self.btn_mode_sw)
        self.Controls.Add(self.mode_bar)

        # ── 원형 파이 캔버스 ──
        self.canvas = DoubleBufferedPanel()
        self.canvas.Location = SD.Point(14, 90)
        self.canvas.Size = SD.Size(self.Width - 28, 210)
        self.canvas.BackColor = c_hex("#FFFFFF")
        self.canvas.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right | WF.AnchorStyles.Bottom
        self.canvas.Paint += self._on_canvas_paint
        attach_magnetic_drag(self, (self.canvas,))
        self.Controls.Add(self.canvas)

        # ── 하단 컨트롤 영역 ──
        self.ctrl_box = WF.Panel()
        self.ctrl_box.Size = SD.Size(self.Width - 28, 130)
        self.ctrl_box.Location = SD.Point(14, self.Height - 138)
        self.ctrl_box.BackColor = c_hex("#FFFFFF")
        self.ctrl_box.Anchor = WF.AnchorStyles.Bottom | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.Controls.Add(self.ctrl_box)

        # 프리셋 행 (1/3/5/10/15분)
        self.preset_flow = WF.FlowLayoutPanel()
        self.preset_flow.Location = SD.Point(0, 0)
        self.preset_flow.Size = SD.Size(self.ctrl_box.Width, 34)
        self.preset_flow.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.preset_flow.WrapContents = False
        self.preset_btns = []
        for mins in (1, 3, 5, 10, 15):
            b = make_flat_button(f"{mins}분", "#F1F5F9", "#334155", (56, 28), 8.8, True, "#E2E8F0")
            b.Margin = WF.Padding(0, 0, 6, 0)
            b.Click += (lambda m: (lambda s, e: self._set_preset(m * 60)))(mins)
            self.preset_flow.Controls.Add(b)
            self.preset_btns.append(b)
        self.ctrl_box.Controls.Add(self.preset_flow)

        # 미세 조정 행 (-1분, +1분, +10초)
        self.adj_flow = WF.FlowLayoutPanel()
        self.adj_flow.Location = SD.Point(0, 38)
        self.adj_flow.Size = SD.Size(self.ctrl_box.Width, 32)
        self.adj_flow.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.adj_flow.WrapContents = False
        for lbl, delta in [("-1분", -60), ("-10초", -10), ("+10초", 10), ("+1분", 60)]:
            b = make_flat_button(lbl, "#FFFFFF", "#475569", (72, 26), 8.5, False, "#CBD5E1")
            b.Margin = WF.Padding(0, 0, 6, 0)
            b.Click += (lambda d: (lambda s, e: self._adjust_time(d)))(delta)
            self.adj_flow.Controls.Add(b)
        self.ctrl_box.Controls.Add(self.adj_flow)

        # 시작 / 초기화 버튼 행
        self.btn_start = make_flat_button("▶  시작", "#10B981", "#FFFFFF", (196, 42), 11.0, True)
        self.btn_start.Location = SD.Point(0, 78)
        self.btn_start.Click += self._toggle_start

        self.btn_reset = make_flat_button("초기화", "#F1F5F9", "#334155", (104, 42), 10.0, True, "#CBD5E1")
        self.btn_reset.Location = SD.Point(206, 78)
        self.btn_reset.Click += self._reset_timer

        self.ctrl_box.Controls.Add(self.btn_start)
        self.ctrl_box.Controls.Add(self.btn_reset)
        self._relayout_controls()

    def _relayout_controls(self):
        w = self.Width - 28
        half = max(100, (w - 10) // 2)
        self.btn_mode_timer.Size = SD.Size(half, 26)
        self.btn_mode_timer.Location = SD.Point(3, 3)
        self.btn_mode_sw.Size = SD.Size(w - half - 9, 26)
        self.btn_mode_sw.Location = SD.Point(half + 6, 3)

        btn_w = max(50, (w - 24) // 5)
        for b in self.preset_btns:
            b.Size = SD.Size(btn_w, 28)

        adj_w = max(56, (w - 18) // 4)
        for b in self.adj_flow.Controls:
            b.Size = SD.Size(adj_w, 26)

        start_w = int(w * 0.64)
        self.btn_start.Size = SD.Size(start_w, 42)
        self.btn_start.Location = SD.Point(0, 78)
        self.btn_reset.Size = SD.Size(w - start_w - 10, 42)
        self.btn_reset.Location = SD.Point(start_w + 10, 78)

        self.preset_flow.Visible = (self._mode == "timer")
        self.adj_flow.Visible = (self._mode == "timer")

    def _on_hdr_mousedown(self, s, e):
        if e.Button == WF.MouseButtons.Left:
            start_drag(self.Handle)

    def _on_pin_toggle(self, pinned):
        self.TopMost = pinned

    def _toggle_large_mode(self, s, e):
        self._large_mode = not self._large_mode
        if self._large_mode:
            self.Size = SD.Size(*self._large_size)
            self.btn_large.Text = "기본 크기"
            wa = WF.Screen.PrimaryScreen.WorkingArea
            self.Location = SD.Point(
                wa.Left + (wa.Width - self.Width) // 2,
                wa.Top + (wa.Height - self.Height) // 2,
            )
        else:
            self.Size = SD.Size(*self._normal_size)
            self.btn_large.Text = "TV 크게"
        self._relayout_controls()
        self.canvas.Invalidate()
        self.Invalidate()

    def _set_mode(self, mode):
        self._mode = mode
        self._running = False
        self._update_start_btn()
        if mode == "timer":
            self.btn_mode_timer.BackColor = c_hex("#10B981")
            self.btn_mode_timer.ForeColor = c_hex("#FFFFFF")
            self.btn_mode_timer.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            self.btn_mode_sw.BackColor = c_hex("#F1F5F9")
            self.btn_mode_sw.ForeColor = c_hex("#475569")
            self.btn_mode_sw.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Regular)
        else:
            self.btn_mode_sw.BackColor = c_hex("#2563EB")
            self.btn_mode_sw.ForeColor = c_hex("#FFFFFF")
            self.btn_mode_sw.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            self.btn_mode_timer.BackColor = c_hex("#F1F5F9")
            self.btn_mode_timer.ForeColor = c_hex("#475569")
            self.btn_mode_timer.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Regular)
        self._relayout_controls()
        self.canvas.Invalidate()

    def _set_preset(self, sec):
        self._running = False
        self._total_sec = max(10, int(sec))
        self._remain_sec = float(self._total_sec)
        self._flash_until = 0.0
        self._update_start_btn()
        self.canvas.Invalidate()

    def _adjust_time(self, delta):
        if self._mode != "timer":
            return
        new_rem = max(0.0, self._remain_sec + delta)
        self._remain_sec = new_rem
        if new_rem > self._total_sec:
            self._total_sec = int(math.ceil(new_rem))
        elif not self._running and new_rem >= 10:
            self._total_sec = int(math.ceil(new_rem))
        self.canvas.Invalidate()

    def _toggle_start(self, s, e):
        if self._mode == "timer" and self._remain_sec <= 0:
            self._remain_sec = float(self._total_sec)
        self._running = not self._running
        self._last_tick = time.monotonic()
        self._update_start_btn()
        self.canvas.Invalidate()

    def _reset_timer(self, s, e):
        self._running = False
        self._flash_until = 0.0
        if self._mode == "timer":
            self._remain_sec = float(self._total_sec)
        else:
            self._elapsed_sec = 0.0
        self._update_start_btn()
        self.canvas.Invalidate()

    def _update_start_btn(self):
        if self._running:
            self.btn_start.Text = "⏸  일시정지"
            self.btn_start.BackColor = c_hex("#F59E0B")
        else:
            self.btn_start.Text = "▶  시작"
            self.btn_start.BackColor = c_hex("#10B981" if self._mode == "timer" else "#2563EB")

    def _on_tick(self, s, e):
        now = time.monotonic()
        dt = now - self._last_tick
        self._last_tick = now
        dirty = False
        if self._running:
            if self._mode == "timer":
                self._remain_sec = max(0.0, self._remain_sec - dt)
                dirty = True
                if self._remain_sec <= 0.0:
                    self._running = False
                    self._flash_until = now + 4.0
                    self._update_start_btn()
                    play_chime_async()
            else:
                self._elapsed_sec += dt
                dirty = True
        elif self._flash_until > now:
            dirty = True

        if dirty and self.Visible:
            self.canvas.Invalidate()

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#CBD5E1"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _on_canvas_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit

        cw, ch = self.canvas.Width, self.canvas.Height
        dia = min(cw, ch) - 20
        if dia < 80:
            return
        cx = cw / 2.0
        cy = ch / 2.0
        rx = cx - dia / 2.0
        ry = cy - dia / 2.0

        now = time.monotonic()
        flashing = (self._flash_until > now) and (int(now * 4) % 2 == 0)

        # 트랙 배경 원
        track_br = SD.SolidBrush(c_hex("#FEE2E2" if flashing else "#F1F5F9"))
        g.FillEllipse(track_br, float(rx), float(ry), float(dia), float(dia))
        track_br.Dispose()

        if self._mode == "timer":
            ratio = (self._remain_sec / self._total_sec) if self._total_sec > 0 else 0.0
            ratio = max(0.0, min(1.0, ratio))
            if self._remain_sec <= 10.0:
                accent = c_hex("#EF4444")
                pie_soft = c_hex("#EF4444", 55)
            elif self._remain_sec <= 60.0:
                accent = c_hex("#F59E0B")
                pie_soft = c_hex("#F59E0B", 55)
            else:
                accent = c_hex("#10B981")
                pie_soft = c_hex("#10B981", 48)

            sweep = 360.0 * ratio
            if sweep > 0.2:
                pie_br = SD.SolidBrush(pie_soft)
                g.FillPie(pie_br, float(rx + 8), float(ry + 8), float(dia - 16), float(dia - 16), -90.0, float(sweep))
                pie_br.Dispose()

                ring_pen = SD.Pen(accent, 11.0 if not self._large_mode else 16.0)
                ring_pen.StartCap = SD2D.LineCap.Round
                ring_pen.EndCap = SD2D.LineCap.Round
                g.DrawArc(ring_pen, float(rx + 7), float(ry + 7), float(dia - 14), float(dia - 14), -90.0, float(sweep))
                ring_pen.Dispose()

            disp_sec = int(math.ceil(self._remain_sec))
            mm, ss = divmod(disp_sec, 60)
            time_str = f"{mm:02d}:{ss:02d}"
            sub_str = "시간 종료!" if self._remain_sec <= 0 else ("진행 중" if self._running else "대기 중")
        else:
            accent = c_hex("#2563EB")
            sweep = (self._elapsed_sec % 60.0) / 60.0 * 360.0
            ring_pen = SD.Pen(accent, 11.0 if not self._large_mode else 16.0)
            ring_pen.StartCap = SD2D.LineCap.Round
            ring_pen.EndCap = SD2D.LineCap.Round
            g.DrawArc(ring_pen, float(rx + 7), float(ry + 7), float(dia - 14), float(dia - 14), -90.0, float(max(2.0, sweep)))
            ring_pen.Dispose()

            total_i = int(self._elapsed_sec)
            mm, ss = divmod(total_i, 60)
            cs = int((self._elapsed_sec - total_i) * 10)
            time_str = f"{mm:02d}:{ss:02d}.{cs}"
            sub_str = "측정 중" if self._running else "스톱워치"

        # 중앙 흰 원 (가독성 확보)
        inner_d = dia * 0.68
        in_br = SD.SolidBrush(c_hex("#FFFFFF"))
        g.FillEllipse(in_br, float(cx - inner_d / 2), float(cy - inner_d / 2), float(inner_d), float(inner_d))
        in_br.Dispose()

        # 시간 텍스트
        f_sz = (28.0 if len(time_str) <= 5 else 23.0) if not self._large_mode else (50.0 if len(time_str) <= 5 else 40.0)
        font_main = SD.Font("Segoe UI", float(f_sz), SD.FontStyle.Bold)
        font_sub = SD.Font("Malgun Gothic", 9.5 if not self._large_mode else 13.0, SD.FontStyle.Bold)
        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center

        txt_br = SD.SolidBrush(c_hex("#0F172A"))
        sub_br = SD.SolidBrush(accent)
        g.DrawString(time_str, font_main, txt_br, SD.RectangleF(float(rx), float(cy - f_sz * 0.85), float(dia), float(f_sz * 1.5)), sf)
        g.DrawString(sub_str, font_sub, sub_br, SD.RectangleF(float(rx), float(cy + f_sz * 0.58), float(dia), 26.0), sf)

        font_main.Dispose()
        font_sub.Dispose()
        txt_br.Dispose()
        sub_br.Dispose()
        sf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 4번 + 6번: 우리 반 시간표 & 학사일정 D-Day (TimetableDdayForm)
# ═══════════════════════════════════════════════════════════════════════════════
class TimetableDdayForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.Size = SD.Size(630, 760)

        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 80)

        self._active_tab = "timetable"
        self._cell_buttons = {}
        self._build_ui()
        self.refresh_all()

        self._status_timer = WF.Timer()
        self._status_timer.Interval = 15000
        self._status_timer.Tick += lambda s, e: self.refresh_banner_and_highlights()
        self._status_timer.Start()

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)
        self._bind_timetable_drag_drop()

    def _build_ui(self):
        # ── 상단 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 42)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#F8FAFC")

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "우리 반 시간표 · 학사일정 D-Day"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#0F172A")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 11)
        self.hdr.Controls.Add(self.lbl_title)

        self.btn_tv = make_flat_button("교실 TV 띄우기", "#10B981", "#FFFFFF", (106, 26), 8.6, True)
        self.btn_tv.Location = SD.Point(self.hdr.Width - 176, 8)
        self.btn_tv.Click += lambda s, e: self.manager.toggle_tv_timetable()
        self.hdr.Controls.Add(self.btn_tv)

        self.btn_pin = PinButton(pinned=True, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#F8FAFC"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 7)
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#F8FAFC", "#64748B", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 7)
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))
        self.Controls.Add(self.hdr)

        # ── 실시간 현재/다음 교시 + 다가오는 D-Day 배너 ──
        self.banner = WF.Panel()
        self.banner.Size = SD.Size(self.Width - 28, 56)
        self.banner.Location = SD.Point(14, 50)
        self.banner.BackColor = c_hex("#EEF2FF")

        self.lbl_live_period = WF.Label()
        self.lbl_live_period.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        self.lbl_live_period.ForeColor = c_hex("#1E3A8A")
        self.lbl_live_period.Location = SD.Point(14, 8)
        self.lbl_live_period.Size = SD.Size(375, 22)
        self.banner.Controls.Add(self.lbl_live_period)

        self.lbl_live_sub = WF.Label()
        self.lbl_live_sub.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Regular)
        self.lbl_live_sub.ForeColor = c_hex("#475569")
        self.lbl_live_sub.Location = SD.Point(14, 31)
        self.lbl_live_sub.Size = SD.Size(375, 18)
        self.banner.Controls.Add(self.lbl_live_sub)

        self.lbl_next_dday = WF.Label()
        self.lbl_next_dday.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
        self.lbl_next_dday.ForeColor = c_hex("#FFFFFF")
        self.lbl_next_dday.BackColor = c_hex("#4F46E5")
        self.lbl_next_dday.TextAlign = SD.ContentAlignment.MiddleCenter
        self.lbl_next_dday.Location = SD.Point(398, 12)
        self.lbl_next_dday.Size = SD.Size(192, 32)
        self.lbl_next_dday.Cursor = WF.Cursors.Hand
        self.lbl_next_dday.Click += lambda s, e: self._switch_tab("dday")
        self.banner.Controls.Add(self.lbl_next_dday)
        self.Controls.Add(self.banner)

        # ── 3-탭 버튼 바 (시간표 · 학사일정 D-Day · 이지에듀 진도/시수) ──
        self.tab_bar = WF.Panel()
        self.tab_bar.Size = SD.Size(self.Width - 28, 34)
        self.tab_bar.Location = SD.Point(14, 114)
        self.tab_bar.BackColor = c_hex("#F1F5F9")

        self.btn_tab_tt = make_flat_button("우리 반 시간표", "#4F46E5", "#FFFFFF", (196, 28), 9.2, True)
        self.btn_tab_tt.Location = SD.Point(3, 3)
        self.btn_tab_tt.Click += lambda s, e: self._switch_tab("timetable")

        self.btn_tab_dd = make_flat_button("학사일정 D-Day", "#F1F5F9", "#475569", (196, 28), 9.2, False)
        self.btn_tab_dd.Location = SD.Point(203, 3)
        self.btn_tab_dd.Click += lambda s, e: self._switch_tab("dday")

        self.btn_tab_ez = make_flat_button("이지에듀 진도·시수", "#F1F5F9", "#475569", (196, 28), 9.2, False)
        self.btn_tab_ez.Location = SD.Point(403, 3)
        self.btn_tab_ez.Click += lambda s, e: self._switch_tab("ezedu")

        self.tab_bar.Controls.Add(self.btn_tab_tt)
        self.tab_bar.Controls.Add(self.btn_tab_dd)
        self.tab_bar.Controls.Add(self.btn_tab_ez)
        self.Controls.Add(self.tab_bar)

        # ── Tab 1: 시간표 패널 ──
        self.pnl_tt = WF.Panel()
        self.pnl_tt.Location = SD.Point(14, 156)
        self.pnl_tt.Size = SD.Size(self.Width - 28, self.Height - 170)
        self.pnl_tt.BackColor = c_hex("#FFFFFF")
        self._build_timetable_tab()
        self.Controls.Add(self.pnl_tt)

        # ── Tab 2: 학사일정 D-Day 패널 ──
        self.pnl_dd = WF.Panel()
        self.pnl_dd.Location = SD.Point(14, 156)
        self.pnl_dd.Size = SD.Size(self.Width - 28, self.Height - 170)
        self.pnl_dd.BackColor = c_hex("#FFFFFF")
        self.pnl_dd.Visible = False
        self._build_dday_tab()
        self.Controls.Add(self.pnl_dd)

        # ── Tab 3: 이지에듀 진도표 · 시수표 패널 ──
        self.pnl_ez = WF.Panel()
        self.pnl_ez.Location = SD.Point(14, 156)
        self.pnl_ez.Size = SD.Size(self.Width - 28, self.Height - 170)
        self.pnl_ez.BackColor = c_hex("#FFFFFF")
        self.pnl_ez.Visible = False
        self._ez_view = "progress"
        self._build_ezedu_tab()
        self.Controls.Add(self.pnl_ez)

    def _build_timetable_tab(self):
        # 상단 컨트롤 바
        bar = WF.Panel()
        bar.Location = SD.Point(0, 0)
        bar.Size = SD.Size(602, 36)

        tt_data = self.manager.data["timetable"]

        self.cmb_grade = WF.ComboBox()
        self.cmb_grade.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_grade.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_grade.Location = SD.Point(0, 5)
        self.cmb_grade.Size = SD.Size(62, 26)
        for g in range(1, 7):
            self.cmb_grade.Items.Add(f"{g}학년")
        self.cmb_grade.SelectedIndex = max(0, min(5, int(tt_data.get("grade", 3)) - 1))
        self.cmb_grade.SelectedIndexChanged += self._on_grade_class_change
        bar.Controls.Add(self.cmb_grade)

        self.cmb_class = WF.ComboBox()
        self.cmb_class.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_class.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_class.Location = SD.Point(65, 5)
        self.cmb_class.Size = SD.Size(56, 26)
        for c in range(1, 16):
            self.cmb_class.Items.Add(f"{c}반")
        self.cmb_class.SelectedIndex = max(0, min(14, int(tt_data.get("class_nm", 1)) - 1))
        self.cmb_class.SelectedIndexChanged += self._on_grade_class_change
        bar.Controls.Add(self.cmb_class)

        self.btn_fetch_tt = make_flat_button("NEIS 불러오기", "#10B981", "#FFFFFF", (86, 28), 8.2, True)
        self.btn_fetch_tt.Location = SD.Point(124, 4)
        self.btn_fetch_tt.Click += self._on_fetch_timetable
        bar.Controls.Add(self.btn_fetch_tt)

        self.btn_ez_tt = make_flat_button("한글·엑셀", "#0EA5E9", "#FFFFFF", (68, 28), 8.2, True)
        self.btn_ez_tt.Location = SD.Point(213, 4)
        self.btn_ez_tt.Click += self._on_import_ezedu_timetable
        bar.Controls.Add(self.btn_ez_tt)

        self.btn_edit_times = make_flat_button("교시시간", "#F1F5F9", "#334155", (58, 28), 8.1, False, "#CBD5E1")
        self.btn_edit_times.Location = SD.Point(284, 4)
        self.btn_edit_times.Click += self._on_edit_period_times
        bar.Controls.Add(self.btn_edit_times)

        self.btn_bell_sound = make_flat_button("알림음", "#FEF3C7", "#B45309", (56, 28), 8.1, True, "#FCD34D")
        self.btn_bell_sound.Location = SD.Point(345, 4)
        self.btn_bell_sound.Click += self._on_pick_bell_sound
        bar.Controls.Add(self.btn_bell_sound)

        self.chk_alert = WF.CheckBox()
        self.chk_alert.Text = "알림"
        self.chk_alert.Font = SD.Font("Malgun Gothic", 8.3)
        self.chk_alert.ForeColor = c_hex("#334155")
        self.chk_alert.AutoSize = True
        self.chk_alert.Location = SD.Point(406, 8)
        self.chk_alert.Checked = bool(tt_data.get("alert_3min", True))
        self.chk_alert.CheckedChanged += self._on_alert_toggle
        bar.Controls.Add(self.chk_alert)

        self.chk_tv_alert = WF.CheckBox()
        self.chk_tv_alert.Text = "TV함께"
        self.chk_tv_alert.Font = SD.Font("Malgun Gothic", 8.3)
        self.chk_tv_alert.ForeColor = c_hex("#047857")
        self.chk_tv_alert.AutoSize = True
        self.chk_tv_alert.Location = SD.Point(456, 8)
        self.chk_tv_alert.Checked = bool(tt_data.get("toast_on_tv", True))
        self.chk_tv_alert.CheckedChanged += self._on_tv_alert_toggle
        bar.Controls.Add(self.chk_tv_alert)

        self.btn_preview_toast = make_flat_button("미리보기", "#ECFDF5", "#047857", (62, 26), 8.0, True, "#A7F3D0")
        self.btn_preview_toast.Location = SD.Point(536, 5)
        self.btn_preview_toast.Click += lambda s, e: self.manager._show_bell_toast(
            "3분 후 3교시 시작 (10:40)", "다음 수업: [수학]  (미리보기)", accent="#10B981", chime=True
        )
        bar.Controls.Add(self.btn_preview_toast)

        self.lbl_tt_status = WF.Label()
        self.lbl_tt_status.Visible = False
        bar.Controls.Add(self.lbl_tt_status)

        self.pnl_tt.Controls.Add(bar)

        # 연간시간표 주차 전환 & 드래그앤드롭 안내 바
        self.annual_bar = WF.Panel()
        self.annual_bar.Location = SD.Point(0, 40)
        self.annual_bar.Size = SD.Size(602, 30)
        self.annual_bar.BackColor = c_hex("#F0F9FF")

        self.btn_wk_prev = make_flat_button("◀", "#E0F2FE", "#0369A1", (28, 24), 8.2, True)
        self.btn_wk_prev.Location = SD.Point(4, 3)
        self.btn_wk_prev.Click += lambda s, e: self._step_annual_week(-1)
        self.annual_bar.Controls.Add(self.btn_wk_prev)

        self.lbl_wk_info = WF.Label()
        self.lbl_wk_info.Text = "💡 이지에듀 연간시간표(.hwp/.xlsx)를 이 창에 끌어다 놓으면 자동 입력됩니다!"
        self.lbl_wk_info.Font = SD.Font("Malgun Gothic", 8.3, SD.FontStyle.Bold)
        self.lbl_wk_info.ForeColor = c_hex("#0369A1")
        self.lbl_wk_info.TextAlign = SD.ContentAlignment.MiddleCenter
        self.lbl_wk_info.Location = SD.Point(34, 3)
        self.lbl_wk_info.Size = SD.Size(478, 24)
        self.annual_bar.Controls.Add(self.lbl_wk_info)

        self.btn_wk_today = make_flat_button("이번 주", "#0EA5E9", "#FFFFFF", (54, 24), 7.8, True)
        self.btn_wk_today.Location = SD.Point(514, 3)
        self.btn_wk_today.Click += lambda s, e: self._goto_today_annual_week()
        self.annual_bar.Controls.Add(self.btn_wk_today)

        self.btn_wk_next = make_flat_button("▶", "#E0F2FE", "#0369A1", (28, 24), 8.2, True)
        self.btn_wk_next.Location = SD.Point(570, 3)
        self.btn_wk_next.Click += lambda s, e: self._step_annual_week(1)
        self.annual_bar.Controls.Add(self.btn_wk_next)

        self.pnl_tt.Controls.Add(self.annual_bar)

        # 시간표 6열(교시 + 월~금) x 7행(헤더 + 1~6교시) 그리드
        self.grid_panel = WF.Panel()
        self.grid_panel.Location = SD.Point(0, 74)
        self.grid_panel.Size = SD.Size(602, 368)
        self.pnl_tt.Controls.Add(self.grid_panel)

        col_w_time = 82
        col_w_day = 102
        row_h_hdr = 30
        row_h_cell = 54
        gap = 2

        # 헤더 행
        h0 = WF.Label()
        h0.Text = "교시"
        h0.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
        h0.ForeColor = c_hex("#475569")
        h0.BackColor = c_hex("#F1F5F9")
        h0.TextAlign = SD.ContentAlignment.MiddleCenter
        h0.Location = SD.Point(0, 0)
        h0.Size = SD.Size(col_w_time, row_h_hdr)
        self.grid_panel.Controls.Add(h0)

        self._day_headers = []
        for d in range(5):
            hl = WF.Label()
            hl.Text = f"{WEEKDAY_NAMES[d]}요일"
            hl.Font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Bold)
            hl.ForeColor = c_hex("#334155")
            hl.BackColor = c_hex("#F1F5F9")
            hl.TextAlign = SD.ContentAlignment.MiddleCenter
            hl.Location = SD.Point(col_w_time + gap + d * (col_w_day + gap), 0)
            hl.Size = SD.Size(col_w_day, row_h_hdr)
            hl.Cursor = WF.Cursors.Hand
            hl.Click += (lambda dd: (lambda s, e: self._select_prog_day(dd)))(d)
            self.grid_panel.Controls.Add(hl)
            self._day_headers.append(hl)

        self._period_labels = []
        self._cell_buttons = {}
        for p in range(1, 7):
            y = row_h_hdr + gap + (p - 1) * (row_h_cell + gap)
            pl = WF.Label()
            pl.Font = SD.Font("Malgun Gothic", 8.0, SD.FontStyle.Bold)
            pl.ForeColor = c_hex("#475569")
            pl.BackColor = c_hex("#F8FAFC")
            pl.TextAlign = SD.ContentAlignment.MiddleCenter
            pl.Location = SD.Point(0, y)
            pl.Size = SD.Size(col_w_time, row_h_cell)
            self.grid_panel.Controls.Add(pl)
            self._period_labels.append(pl)

            for d in range(5):
                x = col_w_time + gap + d * (col_w_day + gap)
                btn = WF.Button()
                btn.FlatStyle = WF.FlatStyle.Flat
                btn.FlatAppearance.BorderSize = 1
                btn.FlatAppearance.BorderColor = c_hex("#E2E8F0")
                btn.BackColor = c_hex("#FFFFFF")
                btn.ForeColor = c_hex("#1E293B")
                btn.Font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Bold)
                btn.Location = SD.Point(x, y)
                btn.Size = SD.Size(col_w_day, row_h_cell)
                btn.Cursor = WF.Cursors.Hand
                btn.TabStop = False
                btn.Click += (lambda dd, pp: (lambda s, e: self._edit_cell(dd, pp)))(d, p)
                self.grid_panel.Controls.Add(btn)
                self._cell_buttons[(d, p)] = btn

        # ── 오늘의 진도 카드 패널 (이지에듀 진도표 자동 연동) ──
        self.today_prog_box = WF.Panel()
        self.today_prog_box.Location = SD.Point(0, 446)
        self.today_prog_box.Size = SD.Size(602, 138)
        self.today_prog_box.BackColor = c_hex("#F8FAFC")
        self.pnl_tt.Controls.Add(self.today_prog_box)

        tp_hdr = WF.Panel()
        tp_hdr.Location = SD.Point(0, 0)
        tp_hdr.Size = SD.Size(602, 28)
        tp_hdr.BackColor = c_hex("#EEF2FF")
        self.today_prog_box.Controls.Add(tp_hdr)

        self._selected_prog_day = None  # None이면 오늘 요일(주말엔 월요일)

        self.lbl_tp_title = WF.Label()
        self.lbl_tp_title.Text = "📘 진도"
        self.lbl_tp_title.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
        self.lbl_tp_title.ForeColor = c_hex("#3730A3")
        self.lbl_tp_title.AutoSize = True
        self.lbl_tp_title.Location = SD.Point(8, 6)
        tp_hdr.Controls.Add(self.lbl_tp_title)

        # 월~금 요일 바로 선택 칩 버튼
        self._tp_day_btns = []
        for d_i, w_ch in enumerate(["월", "화", "수", "목", "금"]):
            db = make_flat_button(w_ch, "#E0E7FF", "#3730A3", (26, 22), 8.0, True)
            db.Location = SD.Point(322 + d_i * 28, 3)
            db.Click += (lambda dd: (lambda s, e: self._select_prog_day(dd)))(d_i)
            tp_hdr.Controls.Add(db)
            self._tp_day_btns.append(db)

        self.btn_tp_imp = make_flat_button("📥 진도표(.hwpx)", "#4F46E5", "#FFFFFF", (128, 22), 7.8, True)
        self.btn_tp_imp.Location = SD.Point(470, 3)
        self.btn_tp_imp.Click += self._on_import_ezedu_progress
        tp_hdr.Controls.Add(self.btn_tp_imp)

        self.tp_scroll = WF.FlowLayoutPanel()
        self.tp_scroll.Location = SD.Point(0, 28)
        self.tp_scroll.Size = SD.Size(602, 110)
        self.tp_scroll.AutoScroll = True
        self.tp_scroll.FlowDirection = WF.FlowDirection.TopDown
        self.tp_scroll.WrapContents = False
        self.tp_scroll.BackColor = c_hex("#F8FAFC")
        self.today_prog_box.Controls.Add(self.tp_scroll)

    def _build_dday_tab(self):
        bar = WF.Panel()
        bar.Location = SD.Point(0, 0)
        bar.Size = SD.Size(602, 36)

        self.btn_fetch_dd = make_flat_button("NEIS 학사일정", "#10B981", "#FFFFFF", (106, 28), 8.5, True)
        self.btn_fetch_dd.Location = SD.Point(0, 4)
        self.btn_fetch_dd.Click += self._on_fetch_dday
        bar.Controls.Add(self.btn_fetch_dd)

        self.btn_ics_dd = make_flat_button("투게더·구글(.ics)", "#0EA5E9", "#FFFFFF", (126, 28), 8.5, True)
        self.btn_ics_dd.Location = SD.Point(112, 4)
        self.btn_ics_dd.Click += self._on_sync_ics_dday
        bar.Controls.Add(self.btn_ics_dd)

        self.btn_add_dd = make_flat_button("+ 직접 추가", "#4F46E5", "#FFFFFF", (92, 28), 8.5, True)
        self.btn_add_dd.Location = SD.Point(244, 4)
        self.btn_add_dd.Click += self._on_add_dday
        bar.Controls.Add(self.btn_add_dd)

        self.lbl_dd_status = WF.Label()
        self.lbl_dd_status.Text = "다가오는 일정 순 정렬"
        self.lbl_dd_status.Font = SD.Font("Malgun Gothic", 8.0)
        self.lbl_dd_status.ForeColor = c_hex("#64748B")
        self.lbl_dd_status.TextAlign = SD.ContentAlignment.MiddleRight
        self.lbl_dd_status.Location = SD.Point(344, 8)
        self.lbl_dd_status.Size = SD.Size(256, 20)
        bar.Controls.Add(self.lbl_dd_status)

        self.pnl_dd.Controls.Add(bar)

        self.dd_scroll = WF.FlowLayoutPanel()
        self.dd_scroll.Location = SD.Point(0, 44)
        self.dd_scroll.Size = SD.Size(602, 366)
        self.dd_scroll.AutoScroll = True
        self.dd_scroll.FlowDirection = WF.FlowDirection.TopDown
        self.dd_scroll.WrapContents = False
        self.dd_scroll.BackColor = c_hex("#F8FAFC")
        self.pnl_dd.Controls.Add(self.dd_scroll)

    def _build_ezedu_tab(self):
        bar = WF.Panel()
        bar.Location = SD.Point(0, 0)
        bar.Size = SD.Size(602, 36)

        self.btn_ez_sub_prog = make_flat_button("진도표", "#4F46E5", "#FFFFFF", (64, 28), 8.6, True)
        self.btn_ez_sub_prog.Location = SD.Point(0, 4)
        self.btn_ez_sub_prog.Click += lambda s, e: self._set_ez_view("progress")
        bar.Controls.Add(self.btn_ez_sub_prog)

        self.btn_ez_sub_hrs = make_flat_button("시수표", "#F1F5F9", "#475569", (64, 28), 8.6, False)
        self.btn_ez_sub_hrs.Location = SD.Point(68, 4)
        self.btn_ez_sub_hrs.Click += lambda s, e: self._set_ez_view("hours")
        bar.Controls.Add(self.btn_ez_sub_hrs)

        self.btn_imp_prog = make_flat_button("진도표 불러오기", "#10B981", "#FFFFFF", (102, 28), 8.2, True)
        self.btn_imp_prog.Location = SD.Point(138, 4)
        self.btn_imp_prog.Click += self._on_import_ezedu_progress
        bar.Controls.Add(self.btn_imp_prog)

        self.btn_imp_hrs = make_flat_button("시수표 불러오기", "#0EA5E9", "#FFFFFF", (102, 28), 8.2, True)
        self.btn_imp_hrs.Location = SD.Point(244, 4)
        self.btn_imp_hrs.Click += self._on_import_ezedu_hours
        bar.Controls.Add(self.btn_imp_hrs)

        self.btn_add_prog = make_flat_button("+ 추가", "#F1F5F9", "#334155", (62, 28), 8.2, True, "#CBD5E1")
        self.btn_add_prog.Location = SD.Point(350, 4)
        self.btn_add_prog.Click += self._on_add_progress_manual
        bar.Controls.Add(self.btn_add_prog)

        self.cmb_ez_subj = WF.ComboBox()
        self.cmb_ez_subj.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_ez_subj.Font = SD.Font("Malgun Gothic", 8.6)
        self.cmb_ez_subj.Location = SD.Point(418, 5)
        self.cmb_ez_subj.Size = SD.Size(182, 26)
        self.cmb_ez_subj.SelectedIndexChanged += lambda s, e: self._refresh_ezedu_list()
        bar.Controls.Add(self.cmb_ez_subj)

        self.pnl_ez.Controls.Add(bar)

        self.ez_scroll = WF.FlowLayoutPanel()
        self.ez_scroll.Location = SD.Point(0, 44)
        self.ez_scroll.Size = SD.Size(602, 366)
        self.ez_scroll.AutoScroll = True
        self.ez_scroll.FlowDirection = WF.FlowDirection.TopDown
        self.ez_scroll.WrapContents = False
        self.ez_scroll.BackColor = c_hex("#F8FAFC")
        self.pnl_ez.Controls.Add(self.ez_scroll)

    def _on_hdr_mousedown(self, s, e):
        if e.Button == WF.MouseButtons.Left:
            start_drag(self.Handle)

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#CBD5E1"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _switch_tab(self, tab_name):
        self._active_tab = tab_name
        is_tt = (tab_name == "timetable")
        is_dd = (tab_name == "dday")
        is_ez = (tab_name == "ezedu")
        self.pnl_tt.Visible = is_tt
        self.pnl_dd.Visible = is_dd
        self.pnl_ez.Visible = is_ez
        for btn, active in ((self.btn_tab_tt, is_tt), (self.btn_tab_dd, is_dd), (self.btn_tab_ez, is_ez)):
            btn.BackColor = c_hex("#4F46E5" if active else "#F1F5F9")
            btn.ForeColor = c_hex("#FFFFFF" if active else "#475569")

    def _set_ez_view(self, mode):
        self._ez_view = mode
        is_p = (mode == "progress")
        self.btn_ez_sub_prog.BackColor = c_hex("#4F46E5" if is_p else "#F1F5F9")
        self.btn_ez_sub_prog.ForeColor = c_hex("#FFFFFF" if is_p else "#475569")
        self.btn_ez_sub_hrs.BackColor = c_hex("#4F46E5" if not is_p else "#F1F5F9")
        self.btn_ez_sub_hrs.ForeColor = c_hex("#FFFFFF" if not is_p else "#475569")
        self.cmb_ez_subj.Visible = is_p
        self._refresh_ezedu_list()

    def _bind_timetable_drag_drop(self):
        """시간표 창 어디에나 이지에듀 연간시간표(.hwp/.hwpx/.xlsx/.csv)를 끌어다 놓으면 자동 입력."""
        valid_exts = {".hwp", ".hwpx", ".xlsx", ".csv"}

        def _pick_valid(data_obj):
            if not data_obj or not data_obj.GetDataPresent(WF.DataFormats.FileDrop):
                return None
            for fp in list(data_obj.GetData(WF.DataFormats.FileDrop)):
                if os.path.isfile(fp) and os.path.splitext(fp)[1].lower() in valid_exts:
                    return fp
            return None

        def on_enter(s, e):
            if _pick_valid(e.Data):
                e.Effect = WF.DragDropEffects.Copy
            else:
                e.Effect = getattr(WF.DragDropEffects, "None")

        def on_drop(s, e):
            fp = _pick_valid(e.Data)
            if fp:
                self._switch_tab("timetable")
                self._import_ezedu_auto_file(fp)

        for ctrl in (self, self.pnl_tt, self.grid_panel, self.annual_bar, self.lbl_wk_info, self.today_prog_box, self.tp_scroll):
            try:
                ctrl.AllowDrop = True
                ctrl.DragEnter += on_enter
                ctrl.DragDrop += on_drop
            except Exception:
                pass

    def _import_ezedu_auto_file(self, path):
        """드래그앤드롭된 파일이 연간시간표인지 진도표인지 자동 판별하여 알맞게 불러옵니다."""
        if not ezedu_sync:
            return
        # 1) 연간시간표 우선 검사
        try:
            annual = ezedu_sync.parse_ezedu_annual_timetable(path)
            if annual and annual.get("weeks"):
                self._import_ezedu_timetable_file(path)
                return
        except Exception:
            pass
        # 2) 진도표 자동 감지
        try:
            items = ezedu_sync.parse_ezedu_progress(path)
            if items:
                ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
                ez["progress"] = items
                ez["progress_source_path"] = os.path.abspath(path)
                self.manager.save()
                self.refresh_all()
                subjs = sorted({x.get("subject", "") for x in items if x.get("subject")})
                hwpx_hint = "\n· 진도 항목을 [수정]하면 원본 .hwpx 파일에도 바로 반영할 수 있습니다!" if path.lower().endswith(".hwpx") else ""
                WF.MessageBox.Show(
                    f"이지에듀 진도표 불러오기 완료!\n\n"
                    f"· 총 {len(items)}차시 ({len(subjs)}개 교과: {', '.join(subjs[:8])})\n"
                    f"· 시간표 하단에서 월·화·수·목·금 요일을 눌러 진도를 바로 확인하세요!{hwpx_hint}",
                    "이지에듀 진도표 자동 연동",
                    WF.MessageBoxButtons.OK,
                    WF.MessageBoxIcon.Information,
                )
                return
        except Exception:
            pass
        # 3) 일반 주간 시간표 폴백
        self._import_ezedu_timetable_file(path)

    def _apply_annual_week(self, idx, auto_flag=None, save=True):
        tt = self.manager.data["timetable"]
        weeks = tt.get("annual_weeks") or []
        if not weeks:
            return
        idx = max(0, min(len(weeks) - 1, int(idx)))
        wk = weeks[idx]
        tt["annual_week_idx"] = idx
        if auto_flag is not None:
            tt["annual_auto_week"] = bool(auto_flag)
        tt["grid"] = {str(d): dict(wk.get("grid", {}).get(str(d), {})) for d in range(5)}
        if save:
            self.manager.save()
        self.refresh_all()

    def _step_annual_week(self, delta):
        tt = self.manager.data["timetable"]
        weeks = tt.get("annual_weeks") or []
        if not weeks:
            return
        cur = int(tt.get("annual_week_idx", 0))
        nxt = max(0, min(len(weeks) - 1, cur + delta))
        today_idx = ezedu_sync.pick_annual_week_index(weeks) if ezedu_sync else nxt
        self._apply_annual_week(nxt, auto_flag=(nxt == today_idx), save=True)

    def _goto_today_annual_week(self):
        tt = self.manager.data["timetable"]
        weeks = tt.get("annual_weeks") or []
        if not weeks or not ezedu_sync:
            return
        today_idx = ezedu_sync.pick_annual_week_index(weeks)
        self._apply_annual_week(today_idx, auto_flag=True, save=True)

    def _import_ezedu_timetable_file(self, path):
        if not ezedu_sync:
            return
        try:
            annual = ezedu_sync.parse_ezedu_annual_timetable(path)
            if annual and annual.get("weeks"):
                tt = self.manager.data["timetable"]
                weeks = annual["weeks"]
                idx = ezedu_sync.pick_annual_week_index(weeks)
                wk = weeks[idx]
                tt["annual_weeks"] = weeks
                tt["annual_week_idx"] = idx
                tt["annual_auto_week"] = True
                tt["annual_meta"] = {
                    "school_year": annual.get("school_year"),
                    "school_name": annual.get("school_name", ""),
                    "grade": annual.get("grade"),
                    "class_nm": annual.get("class_nm"),
                    "source_name": os.path.basename(path),
                }
                if annual.get("grade"):
                    g = max(1, min(6, int(annual["grade"])))
                    tt["grade"] = g
                    self.cmb_grade.SelectedIndex = g - 1
                if annual.get("class_nm"):
                    c = max(1, min(15, int(annual["class_nm"])))
                    tt["class_nm"] = c
                    self.cmb_class.SelectedIndex = c - 1
                tt["grid"] = {str(d): dict(wk.get("grid", {}).get(str(d), {})) for d in range(5)}
                self.manager.save()
                self.lbl_tt_status.Text = "이지에듀 연간시간표 불러옴"
                self.refresh_all()

                school_txt = f"{annual.get('school_name', '')} ".strip()
                cls_txt = f"{annual.get('grade', '')}학년 {annual.get('class_nm', '')}반" if annual.get("grade") else ""
                hdr_line = f"{school_txt} {cls_txt}".strip()
                WF.MessageBox.Show(
                    f"이지에듀 연간시간표 불러오기 완료!\n\n"
                    f"· 대상: {hdr_line or os.path.basename(path)} ({annual.get('school_year', '')}학년도)\n"
                    f"· 총 {len(weeks)}주 전체 시간표 자동 저장\n"
                    f"· 현재 반영: {wk['semester']}학기 {wk['week_no']}주 ({wk['period_label']})\n\n"
                    f"앞으로 매주 월요일마다 해당 주차 시간표로 자동 전환되며,\n"
                    f"상단 ◀ / ▶ 버튼으로 다른 주차도 바로 볼 수 있습니다!",
                    "이지에듀 연간시간표 자동 입력",
                    WF.MessageBoxButtons.OK,
                    WF.MessageBoxIcon.Information,
                )
                return

            grid = ezedu_sync.parse_ezedu_timetable(path)
            self.manager.data["timetable"]["grid"] = grid
            self.manager.save()
            self.lbl_tt_status.Text = "이지에듀 불러옴"
            self.refresh_all()
        except Exception as ex:
            WF.MessageBox.Show(str(ex), "이지에듀 시간표 불러오기", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)

    def _on_import_ezedu_timetable(self, s, e):
        if not ezedu_sync:
            return
        ofd = WF.OpenFileDialog()
        ofd.Title = "이지에듀 연간/주간 시간표 (한글 .hwp/.hwpx · 엑셀 .xlsx · CSV) 선택"
        ofd.Filter = "한글·엑셀·CSV|*.hwp;*.hwpx;*.xlsx;*.csv|한글 파일|*.hwp;*.hwpx|엑셀·CSV|*.xlsx;*.csv|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            self._import_ezedu_timetable_file(ofd.FileName)
        ofd.Dispose()

    def _on_sync_ics_dday(self, s, e):
        if not ezedu_sync:
            return
        ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
        dlg = WF.Form()
        dlg.Text = "이지에듀투게더 · 구글 캘린더(.ics) 일정 연동"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(480, 220)

        lbl = WF.Label()
        lbl.Text = (
            "이지에듀투게더에서 구글 캘린더 연동을 켜신 뒤,\n"
            "구글 캘린더 설정 → [iCal 형식의 비공개 주소(.ics)]를 붙여넣으면\n"
            "학교·학년 행사일정이 D-Day에 자동으로 들어옵니다!"
        )
        lbl.Font = SD.Font("Malgun Gothic", 8.6)
        lbl.ForeColor = c_hex("#334155")
        lbl.Location = SD.Point(16, 12)
        lbl.Size = SD.Size(440, 52)
        dlg.Controls.Add(lbl)

        tb = WF.TextBox()
        tb.Text = ez.get("ics_url", "")
        tb.Font = SD.Font("Segoe UI", 9.0)
        tb.Location = SD.Point(16, 72)
        tb.Size = SD.Size(356, 26)
        dlg.Controls.Add(tb)

        btn_file = make_flat_button("파일선택", "#F1F5F9", "#334155", (74, 26), 8.2, False, "#CBD5E1")
        btn_file.Location = SD.Point(378, 72)

        def pick_ics(snd, ev):
            ofd = WF.OpenFileDialog()
            ofd.Filter = "캘린더 파일 (*.ics)|*.ics|모든 파일|*.*"
            if ofd.ShowDialog(dlg) == WF.DialogResult.OK:
                tb.Text = ofd.FileName
            ofd.Dispose()

        btn_file.Click += pick_ics
        dlg.Controls.Add(btn_file)

        btn_ok = make_flat_button("동기화 실행", "#0EA5E9", "#FFFFFF", (104, 30), 9.0, True)
        btn_ok.Location = SD.Point(254, 134)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (84, 30), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(366, 134)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)

        if dlg.ShowDialog(self) == WF.DialogResult.OK and tb.Text.strip():
            url_val = tb.Text.strip()
            ez["ics_url"] = url_val
            self.manager.save()
            self.btn_ics_dd.Enabled = False
            self.lbl_dd_status.Text = "투게더/구글 일정 동기화 중..."

            def _worker():
                try:
                    ics_items = ezedu_sync.fetch_ics_schedule(url_val)
                    def _ok():
                        keep = [x for x in self.manager.data["ddays"] if x.get("source") != "투게더/구글"]
                        self.manager.data["ddays"] = keep + ics_items
                        self.manager.save()
                        self.lbl_dd_status.Text = f"투게더/구글 {len(ics_items)}건 동기화 완료"
                        self.btn_ics_dd.Enabled = True
                        self.refresh_all()
                    self.manager.app.dock.ui(_ok)
                except Exception as ex:
                    msg = str(ex)
                    def _err():
                        self.lbl_dd_status.Text = "동기화 실패"
                        self.btn_ics_dd.Enabled = True
                        WF.MessageBox.Show(msg, "투게더·구글 캘린더 연동", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
                    self.manager.app.dock.ui(_err)

            threading.Thread(target=_worker, daemon=True).start()
        dlg.Dispose()

    def _on_import_ezedu_progress(self, s, e):
        if not ezedu_sync:
            return
        ofd = WF.OpenFileDialog()
        ofd.Title = "이지에듀 진도표 (한글 .hwp/.hwpx · 엑셀 .xlsx · CSV) 선택"
        ofd.Filter = "한글·엑셀·CSV|*.hwp;*.hwpx;*.xlsx;*.csv|한글 파일|*.hwp;*.hwpx|엑셀·CSV|*.xlsx;*.csv|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            try:
                items = ezedu_sync.parse_ezedu_progress(ofd.FileName)
                ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
                ez["progress"] = items
                ez["progress_source_path"] = os.path.abspath(ofd.FileName)
                self.manager.save()
                self._set_ez_view("progress")
                self.refresh_all()
                WF.MessageBox.Show(f"진도표 {len(items)}건을 불러왔습니다!", "이지에듀 진도표", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
            except Exception as ex:
                WF.MessageBox.Show(str(ex), "이지에듀 진도표", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
        ofd.Dispose()

    def _on_import_ezedu_hours(self, s, e):
        if not ezedu_sync:
            return
        ofd = WF.OpenFileDialog()
        ofd.Title = "이지에듀 시수표 (한글 .hwp/.hwpx · 엑셀 .xlsx · CSV) 선택"
        ofd.Filter = "한글·엑셀·CSV|*.hwp;*.hwpx;*.xlsx;*.csv|한글 파일|*.hwp;*.hwpx|엑셀·CSV|*.xlsx;*.csv|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            try:
                items = ezedu_sync.parse_ezedu_hours(ofd.FileName)
                ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
                ez["hours"] = items
                self.manager.save()
                self._set_ez_view("hours")
                self.refresh_all()
                WF.MessageBox.Show(f"시수표 {len(items)}개 교과를 불러왔습니다!", "이지에듀 시수표", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
            except Exception as ex:
                WF.MessageBox.Show(str(ex), "이지에듀 시수표", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
        ofd.Dispose()

    def _on_add_progress_manual(self, s, e):
        dlg = WF.Form()
        dlg.Text = "진도표 항목 직접 추가"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(360, 230)

        def row(lbl_t, y, default=""):
            lb = WF.Label()
            lb.Text = lbl_t
            lb.Font = SD.Font("Malgun Gothic", 8.8)
            lb.Location = SD.Point(16, y + 3)
            lb.Size = SD.Size(70, 20)
            dlg.Controls.Add(lb)
            tb = WF.TextBox()
            tb.Text = default
            tb.Font = SD.Font("Malgun Gothic", 9.2)
            tb.Location = SD.Point(90, y)
            tb.Size = SD.Size(240, 24)
            dlg.Controls.Add(tb)
            return tb

        t_subj = row("교과명:", 16, "국어")
        t_unit = row("단원명:", 50, "4단원")
        t_chasi = row("차시:", 84, "3/8차시")
        t_topic = row("학습주제:", 118, "")

        btn_ok = make_flat_button("추가", "#4F46E5", "#FFFFFF", (80, 28), 9.0, True)
        btn_ok.Location = SD.Point(164, 154)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (80, 28), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(250, 154)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)

        if dlg.ShowDialog(self) == WF.DialogResult.OK and t_subj.Text.strip() and t_topic.Text.strip():
            ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
            ez.setdefault("progress", []).append({
                "id": f"pr_{uuid.uuid4().hex[:8]}",
                "subject": t_subj.Text.strip(),
                "unit": t_unit.Text.strip(),
                "chasi": t_chasi.Text.strip(),
                "topic": t_topic.Text.strip(),
                "date": "",
                "done": False,
            })
            self.manager.save()
            self._set_ez_view("progress")
            self.refresh_all()
        dlg.Dispose()

    def _refresh_ezedu_list(self):
        ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
        self.ez_scroll.SuspendLayout()
        self.ez_scroll.Controls.Clear()

        if self._ez_view == "progress":
            prog = ez.get("progress") or []
            # 과목 필터 콤보박스 동기화
            subjs = ["전체 교과"] + sorted({x.get("subject", "기타") for x in prog if x.get("subject")})
            cur_sel = str(self.cmb_ez_subj.SelectedItem) if self.cmb_ez_subj.SelectedIndex >= 0 else "전체 교과"
            if list(self.cmb_ez_subj.Items) != subjs:
                self.cmb_ez_subj.Items.Clear()
                for sn in subjs:
                    self.cmb_ez_subj.Items.Add(sn)
                self.cmb_ez_subj.SelectedIndex = subjs.index(cur_sel) if cur_sel in subjs else 0
            filt = str(self.cmb_ez_subj.SelectedItem) if self.cmb_ez_subj.SelectedIndex >= 0 else "전체 교과"

            shown = [x for x in prog if filt == "전체 교과" or x.get("subject") == filt]
            if not shown:
                empty = WF.Label()
                empty.Text = "이지에듀 [진도표 불러오기]로 한글(.hwp/.hwpx)이나 엑셀(.xlsx)을 불러오면\n교실 TV 시간표에도 오늘 진도가 함께 표시됩니다!"
                empty.Font = SD.Font("Malgun Gothic", 9.0)
                empty.ForeColor = c_hex("#64748B")
                empty.TextAlign = SD.ContentAlignment.MiddleCenter
                empty.Size = SD.Size(580, 120)
                self.ez_scroll.Controls.Add(empty)
            else:
                for it in shown[:120]:
                    card = WF.Panel()
                    card.Size = SD.Size(578, 46)
                    card.BackColor = c_hex("#F8FAFC" if it.get("done") else "#FFFFFF")
                    card.Margin = WF.Padding(4, 3, 4, 2)

                    chk = WF.CheckBox()
                    chk.Checked = bool(it.get("done"))
                    chk.Location = SD.Point(10, 12)
                    chk.Size = SD.Size(20, 22)

                    def _mk_toggle(item):
                        def _fn(snd, ev):
                            item["done"] = bool(snd.Checked)
                            self.manager.save()
                            self.manager.refresh_tv_if_open()
                            self._refresh_ezedu_list()
                        return _fn

                    chk.CheckedChanged += _mk_toggle(it)
                    card.Controls.Add(chk)

                    badge = WF.Label()
                    badge.Text = it.get("subject", "")
                    badge.Font = SD.Font("Malgun Gothic", 8.2, SD.FontStyle.Bold)
                    badge.ForeColor = c_hex("#4F46E5" if not it.get("done") else "#94A3B8")
                    badge.BackColor = c_hex("#EEF2FF" if not it.get("done") else "#F1F5F9")
                    badge.TextAlign = SD.ContentAlignment.MiddleCenter
                    badge.Location = SD.Point(34, 12)
                    badge.Size = SD.Size(58, 22)
                    card.Controls.Add(badge)

                    meta = " ".join(p for p in (it.get("unit", ""), it.get("chasi", "")) if p)
                    main_txt = f"[{meta}] {it.get('topic', '')}" if meta else it.get("topic", "")
                    lbl = WF.Label()
                    lbl.Text = main_txt
                    lbl.Font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Strikeout if it.get("done") else SD.FontStyle.Bold)
                    lbl.ForeColor = c_hex("#94A3B8" if it.get("done") else "#0F172A")
                    lbl.Location = SD.Point(100, 12)
                    lbl.Size = SD.Size(468, 22)
                    card.Controls.Add(lbl)

                    self.ez_scroll.Controls.Add(card)
        else:
            hrs = ez.get("hours") or []
            if not hrs:
                empty = WF.Label()
                empty.Text = "이지에듀 [시수표 불러오기]로 한글(.hwp/.hwpx)이나 엑셀(.xlsx)을 불러오면\n교과별 기준 시수 · 누적 시수 · 편차를 한눈에 확인할 수 있습니다!"
                empty.Font = SD.Font("Malgun Gothic", 9.0)
                empty.ForeColor = c_hex("#64748B")
                empty.TextAlign = SD.ContentAlignment.MiddleCenter
                empty.Size = SD.Size(580, 120)
                self.ez_scroll.Controls.Add(empty)
            else:
                for it in hrs:
                    card = WF.Panel()
                    card.Size = SD.Size(578, 50)
                    card.BackColor = c_hex("#FFFFFF")
                    card.Margin = WF.Padding(4, 3, 4, 2)

                    sl = WF.Label()
                    sl.Text = it.get("subject", "")
                    sl.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
                    sl.ForeColor = c_hex("#0F172A")
                    sl.Location = SD.Point(12, 14)
                    sl.Size = SD.Size(110, 22)
                    card.Controls.Add(sl)

                    plan, done, diff = it.get("plan", 0), it.get("done", 0), it.get("diff", 0)
                    pct = int(min(100, (done * 100 / plan))) if plan > 0 else 0
                    pb = WF.ProgressBar()
                    pb.Location = SD.Point(130, 16)
                    pb.Size = SD.Size(210, 16)
                    pb.Minimum = 0
                    pb.Maximum = 100
                    pb.Value = max(0, min(100, pct))
                    card.Controls.Add(pb)

                    stat = WF.Label()
                    stat.Text = f"누적 {done} / 기준 {plan} ({pct}%)"
                    stat.Font = SD.Font("Malgun Gothic", 8.8)
                    stat.ForeColor = c_hex("#475569")
                    stat.Location = SD.Point(350, 15)
                    stat.Size = SD.Size(148, 20)
                    card.Controls.Add(stat)

                    d_col = "#10B981" if diff >= 0 else "#EF4444"
                    d_txt = f"+{diff}" if diff > 0 else str(diff)
                    dl = WF.Label()
                    dl.Text = f"편차 {d_txt}"
                    dl.Font = SD.Font("Malgun Gothic", 8.6, SD.FontStyle.Bold)
                    dl.ForeColor = c_hex("#FFFFFF")
                    dl.BackColor = c_hex(d_col)
                    dl.TextAlign = SD.ContentAlignment.MiddleCenter
                    dl.Location = SD.Point(504, 13)
                    dl.Size = SD.Size(64, 24)
                    card.Controls.Add(dl)

                    self.ez_scroll.Controls.Add(card)

        self.ez_scroll.ResumeLayout()

    def _on_grade_class_change(self, s, e):
        self.manager.data["timetable"]["grade"] = self.cmb_grade.SelectedIndex + 1
        self.manager.data["timetable"]["class_nm"] = self.cmb_class.SelectedIndex + 1
        self.manager.save()

    def _on_alert_toggle(self, s, e):
        self.manager.data["timetable"]["alert_3min"] = bool(self.chk_alert.Checked)
        self.manager.save()

    def _on_tv_alert_toggle(self, s, e):
        self.manager.data["timetable"]["toast_on_tv"] = bool(self.chk_tv_alert.Checked)
        self.manager.save()

    def _on_pick_bell_sound(self, s, e):
        tt = self.manager.data["timetable"]
        cur_id = tt.get("bell_sound", "orgel")
        cur_custom = tt.get("bell_custom_path", "")

        dlg = WF.Form()
        dlg.Text = "수업 시작 알림음 선택"
        dlg.Size = SD.Size(440, 420)
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.BackColor = c_hex("#FFFFFF")

        lbl = WF.Label()
        lbl.Text = "원하는 알림음을 클릭하면 바로 미리듣기됩니다."
        lbl.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
        lbl.ForeColor = c_hex("#0F172A")
        lbl.Location = SD.Point(16, 14)
        lbl.Size = SD.Size(400, 22)
        dlg.Controls.Add(lbl)

        state = {"id": cur_id, "custom": cur_custom}
        radios = []
        y = 44
        for sid, name, desc in BELL_SOUND_OPTIONS:
            rb = WF.RadioButton()
            rb.Text = f"{name}  —  {desc}"
            rb.Font = SD.Font("Malgun Gothic", 8.6)
            rb.ForeColor = c_hex("#1E293B")
            rb.Location = SD.Point(18, y)
            rb.Size = SD.Size(396, 26)
            rb.Checked = (sid == cur_id)

            def _make_handler(sound_key, btn):
                def _on_chk(sender, ev):
                    if not btn.Checked:
                        return
                    state["id"] = sound_key
                    if sound_key != "mute":
                        play_chime_async(sound_key, state["custom"])
                return _on_chk

            rb.CheckedChanged += _make_handler(sid, rb)
            dlg.Controls.Add(rb)
            radios.append((sid, rb))
            y += 28

        lbl_path = WF.Label()
        lbl_path.Text = f"선택된 WAV: {os.path.basename(cur_custom)}" if cur_custom else "내 음악 파일(.wav) 미선택"
        lbl_path.Font = SD.Font("Malgun Gothic", 8.0)
        lbl_path.ForeColor = c_hex("#64748B")
        lbl_path.Location = SD.Point(18, y + 6)
        lbl_path.Size = SD.Size(276, 20)
        dlg.Controls.Add(lbl_path)

        btn_pick = make_flat_button("WAV 파일 찾기", "#F1F5F9", "#334155", (108, 26), 8.2, True, "#CBD5E1")
        btn_pick.Location = SD.Point(304, y + 2)

        def _pick_wav(sender, ev):
            ofd = WF.OpenFileDialog()
            ofd.Title = "알림음으로 쓸 WAV 파일 선택"
            ofd.Filter = "WAV 오디오 파일|*.wav|모든 파일|*.*"
            if ofd.ShowDialog(dlg) == WF.DialogResult.OK:
                state["custom"] = ofd.FileName
                state["id"] = "custom"
                lbl_path.Text = f"선택된 WAV: {os.path.basename(ofd.FileName)}"
                for k, r in radios:
                    if k == "custom":
                        r.Checked = True
                play_chime_async("custom", state["custom"])
            ofd.Dispose()

        btn_pick.Click += _pick_wav
        dlg.Controls.Add(btn_pick)

        btn_test = make_flat_button("다시 듣기", "#ECFDF5", "#047857", (92, 32), 8.8, True, "#A7F3D0")
        btn_test.Location = SD.Point(18, y + 38)
        btn_test.Click += lambda ss, ee: play_chime_async(state["id"], state["custom"])
        dlg.Controls.Add(btn_test)

        btn_ok = make_flat_button("저장하기", "#10B981", "#FFFFFF", (106, 32), 9.0, True)
        btn_ok.Location = SD.Point(306, y + 38)

        def _save_and_close(sender, ev):
            tt["bell_sound"] = state["id"]
            tt["bell_custom_path"] = state["custom"]
            self.manager.save()
            dlg.DialogResult = WF.DialogResult.OK
            dlg.Close()

        btn_ok.Click += _save_and_close
        dlg.Controls.Add(btn_ok)

        dlg.ShowDialog(self)
        dlg.Dispose()

    def _on_fetch_timetable(self, s, e):
        grade = self.cmb_grade.SelectedIndex + 1
        class_nm = self.cmb_class.SelectedIndex + 1
        meal_cfg = self.manager.app.cfg.get("widgets", {}).get("meal", {})
        atpt = meal_cfg.get("atpt_code", "")
        schul = meal_cfg.get("schul_code", "")
        sname = meal_cfg.get("school_name", "")
        api_key = meal_cfg.get("api_key", "")

        self.btn_fetch_tt.Enabled = False
        self.lbl_tt_status.Text = "NEIS 조회 중..."

        def _worker():
            try:
                grid, rng = fetch_neis_timetable(atpt, schul, grade, class_nm, sname, api_key)
                def _ok():
                    self.manager.data["timetable"]["grid"] = grid
                    self.manager.data["timetable"]["grade"] = grade
                    self.manager.data["timetable"]["class_nm"] = class_nm
                    self.manager.save()
                    self.lbl_tt_status.Text = f"불러옴 ({rng})"
                    self.btn_fetch_tt.Enabled = True
                    self.refresh_all()
                self.manager.app.dock.ui(_ok)
            except Exception as ex:
                msg = str(ex)
                def _err():
                    self.lbl_tt_status.Text = "조회 실패"
                    self.btn_fetch_tt.Enabled = True
                    WF.MessageBox.Show(msg, "NEIS 시간표", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
                self.manager.app.dock.ui(_err)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_fetch_dday(self, s, e):
        meal_cfg = self.manager.app.cfg.get("widgets", {}).get("meal", {})
        atpt = meal_cfg.get("atpt_code", "")
        schul = meal_cfg.get("schul_code", "")
        api_key = meal_cfg.get("api_key", "")

        self.btn_fetch_dd.Enabled = False
        self.lbl_dd_status.Text = "NEIS 학사일정 조회 중..."

        def _worker():
            try:
                neis_items = fetch_neis_schedule(atpt, schul, api_key)
                def _ok():
                    # 기존 직접 추가 항목 유지 + NEIS 항목 갱신
                    custom = [x for x in self.manager.data["ddays"] if x.get("source") != "NEIS"]
                    self.manager.data["ddays"] = custom + neis_items
                    self.manager.save()
                    self.lbl_dd_status.Text = f"NEIS {len(neis_items)}건 불러옴"
                    self.btn_fetch_dd.Enabled = True
                    self.refresh_all()
                self.manager.app.dock.ui(_ok)
            except Exception as ex:
                msg = str(ex)
                def _err():
                    self.lbl_dd_status.Text = "조회 실패"
                    self.btn_fetch_dd.Enabled = True
                    WF.MessageBox.Show(msg, "NEIS 학사일정", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
                self.manager.app.dock.ui(_err)

        threading.Thread(target=_worker, daemon=True).start()

    def _edit_cell(self, day_idx, period):
        grid = self.manager.data["timetable"]["grid"]
        cur_val = grid.get(str(day_idx), {}).get(str(period), "")

        dlg = WF.Form()
        dlg.Text = f"{WEEKDAY_NAMES[day_idx]}요일 {period}교시 수정"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(310, 150)

        lbl = WF.Label()
        lbl.Text = "과목명 (예: 국어, 수학, 전담-영어):"
        lbl.Font = SD.Font("Malgun Gothic", 9.0)
        lbl.Location = SD.Point(16, 14)
        lbl.AutoSize = True
        dlg.Controls.Add(lbl)

        tb = WF.TextBox()
        tb.Text = cur_val
        tb.Font = SD.Font("Malgun Gothic", 10.0)
        tb.Location = SD.Point(16, 38)
        tb.Size = SD.Size(262, 26)
        dlg.Controls.Add(tb)

        btn_ok = make_flat_button("저장", "#4F46E5", "#FFFFFF", (80, 28), 9.0, True)
        btn_ok.Location = SD.Point(112, 76)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (80, 28), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(198, 76)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)
        dlg.AcceptButton = btn_ok
        dlg.CancelButton = btn_cancel

        if dlg.ShowDialog(self) == WF.DialogResult.OK:
            val = tb.Text.strip()
            grid.setdefault(str(day_idx), {})[str(period)] = val
            self.manager.save()
            self.refresh_all()
        dlg.Dispose()

    def _on_edit_period_times(self, s, e):
        times = self.manager.data["timetable"]["period_times"]
        dlg = WF.Form()
        dlg.Text = "교시별 수업 시간 설정"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(320, 290)

        inputs = []
        for idx, pt in enumerate(times):
            y = 14 + idx * 34
            lb = WF.Label()
            lb.Text = f"{pt['period']}교시"
            lb.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            lb.Location = SD.Point(18, y + 4)
            lb.Size = SD.Size(50, 20)
            dlg.Controls.Add(lb)

            t1 = WF.TextBox()
            t1.Text = pt["start"]
            t1.Font = SD.Font("Segoe UI", 9.5)
            t1.Location = SD.Point(76, y)
            t1.Size = SD.Size(86, 24)
            dlg.Controls.Add(t1)

            dash = WF.Label()
            dash.Text = "~"
            dash.Location = SD.Point(170, y + 4)
            dash.Size = SD.Size(18, 20)
            dlg.Controls.Add(dash)

            t2 = WF.TextBox()
            t2.Text = pt["end"]
            t2.Font = SD.Font("Segoe UI", 9.5)
            t2.Location = SD.Point(192, y)
            t2.Size = SD.Size(86, 24)
            dlg.Controls.Add(t2)
            inputs.append((pt["period"], t1, t2))

        btn_ok = make_flat_button("저장", "#4F46E5", "#FFFFFF", (84, 28), 9.0, True)
        btn_ok.Location = SD.Point(108, 218)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (84, 28), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(198, 218)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)
        dlg.AcceptButton = btn_ok

        if dlg.ShowDialog(self) == WF.DialogResult.OK:
            new_times = []
            for p_num, t1, t2 in inputs:
                new_times.append({"period": p_num, "start": t1.Text.strip(), "end": t2.Text.strip()})
            self.manager.data["timetable"]["period_times"] = new_times
            self.manager.save()
            self.refresh_all()
        dlg.Dispose()

    def _on_add_dday(self, s, e):
        dlg = WF.Form()
        dlg.Text = "나만의 학사일정 D-Day 추가"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(340, 200)

        l1 = WF.Label()
        l1.Text = "일정 이름 (예: 생기부 마감, 공개수업):"
        l1.Font = SD.Font("Malgun Gothic", 9.0)
        l1.Location = SD.Point(16, 14)
        l1.AutoSize = True
        dlg.Controls.Add(l1)

        tb = WF.TextBox()
        tb.Font = SD.Font("Malgun Gothic", 10.0)
        tb.Location = SD.Point(16, 36)
        tb.Size = SD.Size(290, 26)
        dlg.Controls.Add(tb)

        l2 = WF.Label()
        l2.Text = "날짜:"
        l2.Font = SD.Font("Malgun Gothic", 9.0)
        l2.Location = SD.Point(16, 74)
        l2.AutoSize = True
        dlg.Controls.Add(l2)

        dtp = WF.DateTimePicker()
        dtp.Format = WF.DateTimePickerFormat.Short
        dtp.Font = SD.Font("Malgun Gothic", 9.5)
        dtp.Location = SD.Point(16, 96)
        dtp.Size = SD.Size(160, 26)
        dlg.Controls.Add(dtp)

        btn_ok = make_flat_button("추가", "#4F46E5", "#FFFFFF", (80, 28), 9.0, True)
        btn_ok.Location = SD.Point(140, 126)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (80, 28), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(226, 126)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)
        dlg.AcceptButton = btn_ok

        if dlg.ShowDialog(self) == WF.DialogResult.OK and tb.Text.strip():
            v = dtp.Value
            date_str = f"{v.Year:04d}-{v.Month:02d}-{v.Day:02d}"
            self.manager.data["ddays"].append({
                "id": f"custom_{uuid.uuid4().hex[:8]}",
                "date": date_str,
                "title": tb.Text.strip(),
                "source": "직접추가",
            })
            self.manager.save()
            self.refresh_all()
        dlg.Dispose()

    def _delete_dday(self, item_id):
        self.manager.data["ddays"] = [x for x in self.manager.data["ddays"] if x.get("id") != item_id]
        self.manager.save()
        self.refresh_all()

    def update_tv_button_state(self):
        try:
            on = self.manager.is_tv_open()
            self.btn_tv.Text = "TV 끄기" if on else "교실 TV 띄우기"
            self.btn_tv.BackColor = c_hex("#EF4444" if on else "#10B981")
        except Exception:
            pass

    def refresh_all(self):
        self._refresh_grid()
        self._refresh_today_progress()
        self._refresh_dday_list()
        self._refresh_ezedu_list()
        self.refresh_banner_and_highlights()
        self.update_tv_button_state()
        self.manager.refresh_tv_if_open()

    def _select_prog_day(self, day_idx):
        self._selected_prog_day = max(0, min(4, int(day_idx)))
        self._refresh_today_progress()

    def _compute_selected_prog_date(self, day_idx):
        """현재 보고 있는 연간시간표 주차(또는 이번 주)에서 선택한 요일(0=월..4=금)의 정확한 날짜를 구합니다."""
        tt = self.manager.data.get("timetable") or {}
        weeks = tt.get("annual_weeks") or []
        if weeks:
            idx = max(0, min(len(weeks) - 1, int(tt.get("annual_week_idx", 0))))
            wk = weeks[idx]
            try:
                sd = datetime.date.fromisoformat(wk["start_date"])
                mon = sd - datetime.timedelta(days=sd.weekday())
                return mon + datetime.timedelta(days=day_idx)
            except Exception:
                pass
        today = datetime.date.today()
        wd = today.weekday()
        mon = (today - datetime.timedelta(days=wd)) if wd <= 4 else (today + datetime.timedelta(days=(7 - wd)))
        return mon + datetime.timedelta(days=day_idx)

    def _edit_progress_item_dialog(self, item):
        """진도 항목(단원·차시·학습주제·쪽수)을 수정하고, 원본 HWPX 파일에도 직접 반영합니다."""
        ez = self.manager.data.setdefault("ezedu", {"ics_url": "", "progress": [], "hours": []})
        src_path = (ez.get("progress_source_path") or "").strip()
        hwpx_loc = item.get("hwpx_loc")
        can_write_hwpx = bool(ezedu_sync and hwpx_loc and src_path and src_path.lower().endswith(".hwpx") and os.path.exists(src_path))

        dlg = WF.Form()
        dlg.Text = f"진도 수정 — {item.get('subject', '')} ({item.get('date', '')})"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(470, 290)

        def add_row(lbl_t, y, val):
            lb = WF.Label()
            lb.Text = lbl_t
            lb.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
            lb.Location = SD.Point(16, y + 3)
            lb.Size = SD.Size(68, 20)
            dlg.Controls.Add(lb)
            tb = WF.TextBox()
            tb.Text = str(val or "")
            tb.Font = SD.Font("Malgun Gothic", 9.0)
            tb.Location = SD.Point(88, y)
            tb.Size = SD.Size(350, 24)
            dlg.Controls.Add(tb)
            return tb

        tb_unit = add_row("단원명:", 16, item.get("unit", ""))
        tb_chasi = add_row("차시:", 50, item.get("chasi", ""))
        tb_topic = add_row("학습주제:", 84, item.get("topic", ""))
        tb_pages = add_row("쪽수:", 118, item.get("pages", ""))

        chk_hwpx = WF.CheckBox()
        if can_write_hwpx:
            chk_hwpx.Text = f"원본 HWPX 파일에도 바로 수정 반영 ({os.path.basename(src_path)})"
            chk_hwpx.Checked = True
            chk_hwpx.Enabled = True
            chk_hwpx.ForeColor = c_hex("#047857")
        else:
            chk_hwpx.Text = "원본 .hwpx 파일 경로 없음 (진도표 .hwpx를 다시 불러오면 직접 수정 가능)"
            chk_hwpx.Checked = False
            chk_hwpx.Enabled = False
            chk_hwpx.ForeColor = c_hex("#94A3B8")
        chk_hwpx.Font = SD.Font("Malgun Gothic", 8.3, SD.FontStyle.Bold if can_write_hwpx else SD.FontStyle.Regular)
        chk_hwpx.Location = SD.Point(16, 158)
        chk_hwpx.Size = SD.Size(426, 24)
        dlg.Controls.Add(chk_hwpx)

        lbl_note = WF.Label()
        lbl_note.Text = "※ 최초 수정 시 같은 폴더에 '_원본백업.hwpx' 안전 복사본이 자동 생성됩니다."
        lbl_note.Font = SD.Font("Malgun Gothic", 7.9)
        lbl_note.ForeColor = c_hex("#64748B")
        lbl_note.Location = SD.Point(16, 184)
        lbl_note.Size = SD.Size(426, 20)
        dlg.Controls.Add(lbl_note)

        b_ok = make_flat_button("저장", "#4F46E5", "#FFFFFF", (84, 30), 9.0, True)
        b_ok.Location = SD.Point(264, 212)
        b_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(b_ok)

        b_no = make_flat_button("취소", "#F1F5F9", "#334155", (84, 30), 9.0, False, "#CBD5E1")
        b_no.Location = SD.Point(354, 212)
        b_no.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(b_no)

        if dlg.ShowDialog(self) == WF.DialogResult.OK:
            new_unit = tb_unit.Text.strip()
            new_chasi = tb_chasi.Text.strip()
            new_topic = tb_topic.Text.strip()
            new_pages = tb_pages.Text.strip()

            item["unit"] = new_unit
            item["chasi"] = new_chasi
            item["topic"] = new_topic
            item["pages"] = new_pages
            self.manager.save()

            if chk_hwpx.Checked and can_write_hwpx:
                edits = []
                if hwpx_loc.get("unit_addr"):
                    edits.append((hwpx_loc["unit_addr"][0], hwpx_loc["unit_addr"][1], new_unit))
                if hwpx_loc.get("chasi_addr"):
                    edits.append((hwpx_loc["chasi_addr"][0], hwpx_loc["chasi_addr"][1], new_chasi))
                if hwpx_loc.get("topic_addr"):
                    edits.append((hwpx_loc["topic_addr"][0], hwpx_loc["topic_addr"][1], new_topic))
                if hwpx_loc.get("pages_addr"):
                    edits.append((hwpx_loc["pages_addr"][0], hwpx_loc["pages_addr"][1], new_pages or "-"))
                try:
                    ezedu_sync.update_hwpx_cells(
                        src_path,
                        hwpx_loc["section"],
                        int(hwpx_loc["table_idx"]),
                        edits,
                        make_backup=True,
                    )
                except Exception as ex:
                    WF.MessageBox.Show(
                        f"쌤 데스크에는 저장되었으나 원본 HWPX 반영 중 오류가 발생했습니다.\n(한글에서 파일이 열려 있다면 닫고 다시 시도해 주세요)\n\n{ex}",
                        "원본 HWPX 수정 알림",
                        WF.MessageBoxButtons.OK,
                        WF.MessageBoxIcon.Warning,
                    )

            self._refresh_today_progress()
            self._refresh_ezedu_list()
            self.manager.refresh_tv_if_open()
        dlg.Dispose()

    def _refresh_today_progress(self):
        """선택한 요일(월~금)의 교시별 시간표에 이지에듀 진도표의 정확한 단원·차시·학습주제·쪽수를 매칭해 표시합니다."""
        if not hasattr(self, "tp_scroll") or self.tp_scroll is None or self.tp_scroll.IsDisposed:
            return
        today = datetime.date.today()
        today_wd = today.weekday()
        if self._selected_prog_day is None:
            sel_day = today_wd if today_wd <= 4 else 0
        else:
            sel_day = self._selected_prog_day

        day_key = str(sel_day)
        wd_kr = WEEKDAY_NAMES[sel_day]
        t_date = self._compute_selected_prog_date(sel_day)
        is_today = (t_date == today)
        tag_s = "오늘" if is_today else f"{wd_kr}요일"
        self.lbl_tp_title.Text = f"📘 {tag_s} 진도 ({t_date.month}월 {t_date.day}일 {wd_kr})"

        # 월~금 요일 칩 강조 갱신
        for d_i, btn in enumerate(getattr(self, "_tp_day_btns", [])):
            active = (d_i == sel_day)
            btn.BackColor = c_hex("#4F46E5" if active else "#E0E7FF")
            btn.ForeColor = c_hex("#FFFFFF" if active else "#3730A3")

        tt = self.manager.data.get("timetable") or {}
        day_map = (tt.get("grid") or {}).get(day_key, {})
        prog = (self.manager.data.get("ezedu") or {}).get("progress") or []

        self.tp_scroll.SuspendLayout()
        self.tp_scroll.Controls.Clear()

        if not prog:
            lb = WF.Label()
            lb.Text = "💡 이지에듀 진도표(.hwpx/.hwp/.xlsx)를 이 창에 끌어다 놓거나 우측 [📥 진도표] 버튼을 누르면\n월~금 요일별 1~6교시 단원 · 차시 · 학습주제 · 쪽수가 표시되고 원본 HWPX 수정도 가능합니다!"
            lb.Font = SD.Font("Malgun Gothic", 8.4)
            lb.ForeColor = c_hex("#64748B")
            lb.TextAlign = SD.ContentAlignment.MiddleCenter
            lb.Size = SD.Size(584, 92)
            self.tp_scroll.Controls.Add(lb)
            self.tp_scroll.ResumeLayout()
            return

        matched = ezedu_sync.match_day_progress_to_periods(prog, day_map, target_date=t_date) if ezedu_sync else {}
        shown_any = False
        for p in range(1, 7):
            p_key = str(p)
            subj = (day_map.get(p_key) or "").strip()
            if not subj:
                continue
            shown_any = True
            it = matched.get(p_key)

            row_p = WF.Panel()
            row_p.Size = SD.Size(580, 26)
            row_p.BackColor = c_hex("#F0FDF4" if (it and it.get("done")) else "#FFFFFF")
            row_p.Margin = WF.Padding(3, 2, 3, 1)

            chk = WF.CheckBox()
            chk.Checked = bool(it and it.get("done"))
            chk.Enabled = bool(it)
            chk.Location = SD.Point(6, 3)
            chk.Size = SD.Size(18, 20)
            if it:
                def _mk_tog(item):
                    def _fn(snd, ev):
                        item["done"] = bool(snd.Checked)
                        self.manager.save()
                        self._refresh_today_progress()
                        self._refresh_ezedu_list()
                        self.manager.refresh_tv_if_open()
                    return _fn
                chk.CheckedChanged += _mk_tog(it)
            row_p.Controls.Add(chk)

            b_p = WF.Label()
            b_p.Text = f"{p}교시 {subj}"
            b_p.Font = SD.Font("Malgun Gothic", 8.0, SD.FontStyle.Bold)
            b_p.ForeColor = c_hex("#FFFFFF")
            b_p.BackColor = c_hex("#10B981" if (it and it.get("done")) else "#4F46E5")
            b_p.TextAlign = SD.ContentAlignment.MiddleCenter
            b_p.Location = SD.Point(26, 3)
            b_p.Size = SD.Size(76, 20)
            row_p.Controls.Add(b_p)

            lbl_d = WF.Label()
            if it:
                ch_s = f"({it['chasi']}) " if it.get("chasi") else ""
                pg_s = f"  [{it['pages']}쪽]" if it.get("pages") else ""
                un_s = f"{it['unit']} · " if (it.get("unit") and it["unit"] not in (it.get("topic") or "")) else ""
                lbl_d.Text = f"{ch_s}{un_s}{it.get('topic', '')}{pg_s}"
                lbl_d.ForeColor = c_hex("#94A3B8" if it.get("done") else "#1E293B")
                lbl_d.Cursor = WF.Cursors.Hand
                lbl_d.Click += (lambda item: (lambda s, e: self._edit_progress_item_dialog(item)))(it)
            else:
                lbl_d.Text = "진도표에 해당 날짜/교과 항목 없음"
                lbl_d.ForeColor = c_hex("#94A3B8")
            lbl_d.Font = SD.Font("Malgun Gothic", 8.3)
            lbl_d.AutoEllipsis = True
            lbl_d.Location = SD.Point(108, 4)
            lbl_d.Size = SD.Size(422, 19)
            row_p.Controls.Add(lbl_d)

            if it:
                b_ed = make_flat_button("수정", "#EEF2FF", "#4F46E5", (42, 20), 7.6, True)
                b_ed.Location = SD.Point(534, 3)
                b_ed.Click += (lambda item: (lambda s, e: self._edit_progress_item_dialog(item)))(it)
                row_p.Controls.Add(b_ed)

            self.tp_scroll.Controls.Add(row_p)

        if not shown_any:
            lb = WF.Label()
            lb.Text = f"{wd_kr}요일에 등록된 수업 시간표가 없습니다."
            lb.Font = SD.Font("Malgun Gothic", 8.5)
            lb.ForeColor = c_hex("#64748B")
            lb.TextAlign = SD.ContentAlignment.MiddleCenter
            lb.Size = SD.Size(584, 80)
            self.tp_scroll.Controls.Add(lb)

        self.tp_scroll.ResumeLayout()

    def _refresh_grid(self):
        tt = self.manager.data["timetable"]
        times = tt.get("period_times", DEFAULT_PERIOD_TIMES)
        grid = tt.get("grid", {})
        weeks = tt.get("annual_weeks") or []
        cur_wk = None
        if weeks:
            idx = max(0, min(len(weeks) - 1, int(tt.get("annual_week_idx", 0))))
            cur_wk = weeks[idx]
            today_idx = ezedu_sync.pick_annual_week_index(weeks) if ezedu_sync else idx
            tag = "이번 주" if idx == today_idx else "미리보기"
            note_one = " · ".join(ln.strip() for ln in (cur_wk.get("note") or "").splitlines() if ln.strip())
            if len(note_one) > 28:
                note_one = note_one[:27] + "…"
            info_txt = f"📅 {cur_wk['semester']}학기 {cur_wk['week_no']}주 ({cur_wk['period_label']}) [{tag}]"
            if note_one:
                info_txt += f"  |  📌 {note_one}"
            self.lbl_wk_info.Text = info_txt
            self.btn_wk_prev.Visible = True
            self.btn_wk_next.Visible = True
            self.btn_wk_today.Visible = (idx != today_idx)
        else:
            self.lbl_wk_info.Text = "💡 이지에듀 연간시간표(.hwp/.xlsx)를 이 창에 끌어다 놓으면 자동 입력됩니다!"
            self.btn_wk_prev.Visible = False
            self.btn_wk_next.Visible = False
            self.btn_wk_today.Visible = False

        holidays = (cur_wk.get("holidays") or {}) if cur_wk else {}
        for idx, pt in enumerate(times[:6]):
            self._period_labels[idx].Text = f"{pt['period']}교시\n{pt['start']}~{pt['end']}"
        for d in range(5):
            hol = holidays.get(str(d), "")
            if hol:
                self._day_headers[d].Text = f"{WEEKDAY_NAMES[d]}({hol})"
                self._day_headers[d].ForeColor = c_hex("#DC2626")
            else:
                self._day_headers[d].Text = f"{WEEKDAY_NAMES[d]}요일"
                self._day_headers[d].ForeColor = c_hex("#334155")
            day_map = grid.get(str(d), {})
            for p in range(1, 7):
                subj = day_map.get(str(p), "")
                self._cell_buttons[(d, p)].Text = subj if subj else ("휴일" if (hol and p == 1) else "·")

    def _refresh_dday_list(self):
        self.dd_scroll.SuspendLayout()
        self.dd_scroll.Controls.Clear()
        today = datetime.date.today()
        items = []
        for it in self.manager.data.get("ddays", []):
            try:
                y, m, d = map(int, it["date"].split("-"))
                dt = datetime.date(y, m, d)
                diff = (dt - today).days
                if diff >= -1:  # 어제 이후만 표시
                    items.append((diff, dt, it))
            except Exception:
                continue
        items.sort(key=lambda x: (x[0], x[2].get("title", "")))

        if not items:
            empty = WF.Label()
            empty.Text = "등록된 다가오는 학사일정이 없습니다.\n[NEIS 학사일정 불러오기] 또는 [+ 나만의 D-Day 추가]를 눌러보세요!"
            empty.Font = SD.Font("Malgun Gothic", 9.2)
            empty.ForeColor = c_hex("#64748B")
            empty.TextAlign = SD.ContentAlignment.MiddleCenter
            empty.Size = SD.Size(580, 120)
            self.dd_scroll.Controls.Add(empty)
        else:
            wd_kr = ["월", "화", "수", "목", "금", "토", "일"]
            for diff, dt, it in items:
                card = WF.Panel()
                card.Size = SD.Size(578, 52)
                card.BackColor = c_hex("#FFFFFF")
                card.Margin = WF.Padding(4, 4, 4, 2)

                if diff == 0:
                    badge_txt, badge_bg = "D-Day", "#EF4444"
                elif diff > 0:
                    badge_txt = f"D-{diff}"
                    badge_bg = "#F59E0B" if diff <= 3 else ("#4F46E5" if diff <= 14 else "#64748B")
                else:
                    badge_txt, badge_bg = f"D+{-diff}", "#94A3B8"

                b_lbl = WF.Label()
                b_lbl.Text = badge_txt
                b_lbl.Font = SD.Font("Segoe UI", 9.5, SD.FontStyle.Bold)
                b_lbl.ForeColor = c_hex("#FFFFFF")
                b_lbl.BackColor = c_hex(badge_bg)
                b_lbl.TextAlign = SD.ContentAlignment.MiddleCenter
                b_lbl.Location = SD.Point(10, 11)
                b_lbl.Size = SD.Size(64, 30)
                card.Controls.Add(b_lbl)

                t_lbl = WF.Label()
                t_lbl.Text = it["title"]
                t_lbl.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
                t_lbl.ForeColor = c_hex("#0F172A")
                t_lbl.Location = SD.Point(86, 8)
                t_lbl.Size = SD.Size(370, 20)
                card.Controls.Add(t_lbl)

                d_lbl = WF.Label()
                src = it.get("source", "직접추가")
                d_lbl.Text = f"{dt.strftime('%Y.%m.%d')} ({wd_kr[dt.weekday()]})  ·  {src}"
                d_lbl.Font = SD.Font("Malgun Gothic", 8.2)
                d_lbl.ForeColor = c_hex("#64748B")
                d_lbl.Location = SD.Point(86, 29)
                d_lbl.Size = SD.Size(370, 16)
                card.Controls.Add(d_lbl)

                btn_del = make_flat_button("삭제", "#FEF2F2", "#DC2626", (46, 24), 8.2, False, "#FECACA")
                btn_del.Location = SD.Point(520, 14)
                btn_del.Click += (lambda iid: (lambda s, e: self._delete_dday(iid)))(it["id"])
                card.Controls.Add(btn_del)

                self.dd_scroll.Controls.Add(card)

        self.dd_scroll.ResumeLayout()

    def refresh_banner_and_highlights(self):
        status_title, status_sub, today_wd, cur_period = self.manager.get_current_period_status()
        self.lbl_live_period.Text = status_title
        self.lbl_live_sub.Text = status_sub

        # 가장 가까운 D-Day 배지
        next_dd = self.manager.get_next_dday_text()
        self.lbl_next_dday.Text = next_dd

        # 오늘 요일 & 현재 교시 하이라이트
        for d in range(5):
            is_today = (d == today_wd)
            self._day_headers[d].BackColor = c_hex("#4F46E5" if is_today else "#F1F5F9")
            self._day_headers[d].ForeColor = c_hex("#FFFFFF" if is_today else "#334155")
            for p in range(1, 7):
                btn = self._cell_buttons[(d, p)]
                is_now = is_today and (p == cur_period)
                if is_now:
                    btn.BackColor = c_hex("#10B981")
                    btn.ForeColor = c_hex("#FFFFFF")
                    btn.FlatAppearance.BorderColor = c_hex("#059669")
                elif is_today:
                    btn.BackColor = c_hex("#EEF2FF")
                    btn.ForeColor = c_hex("#1E3A8A")
                    btn.FlatAppearance.BorderColor = c_hex("#C7D2FE")
                else:
                    btn.BackColor = c_hex("#FFFFFF")
                    btn.ForeColor = c_hex("#1E293B" if btn.Text != "·" else "#CBD5E1")
                    btn.FlatAppearance.BorderColor = c_hex("#E2E8F0")


# ═══════════════════════════════════════════════════════════════════════════════
# 교실 TV 바탕화면 시간표 위젯 (TvTimetableForm — 듀얼모니터 보조/TV 화면 자동 배치)
# ═══════════════════════════════════════════════════════════════════════════════
def pick_tv_screen(saved_index=None):
    """듀얼모니터 환경에서 교실 TV(보조 모니터)를 자동 선택합니다."""
    screens = list(WF.Screen.AllScreens)
    if not screens:
        return WF.Screen.PrimaryScreen, 0, 1
    if saved_index is not None:
        try:
            idx = int(saved_index)
            if 0 <= idx < len(screens):
                return screens[idx], idx, len(screens)
        except Exception:
            pass
    # 기본값: 주 모니터가 아닌 보조(교실 TV) 모니터 우선 선택
    for idx, scr in enumerate(screens):
        if not scr.Primary:
            return scr, idx, len(screens)
    return screens[0], 0, len(screens)


class TvTimetableForm(WF.Form):
    """교실 TV 바탕화면에 크게 띄워두는 실시간 시간표 위젯 (오늘/주간 전환 · 모니터 전환)."""

    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        # 기본값은 바탕화면 위젯처럼 수업 자료(PPT/영상) 뒤에 조용히 머무르도록 TopMost=False
        self.TopMost = False
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True

        self._weekly_mode = False
        self._screen_idx = None
        self._build_ui()
        self.place_on_tv_monitor()
        self.refresh_content()

        self._tick_timer = WF.Timer()
        self._tick_timer.Interval = 15000
        self._tick_timer.Tick += lambda s, e: self.refresh_content()
        self._tick_timer.Start()

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _build_ui(self):
        self.Size = SD.Size(370, 560)

        # ── 상단 네이비 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 54)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#1E293B")
        self.hdr.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "오늘 시간표"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 12.0, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#FFFFFF")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 15)
        self.hdr.Controls.Add(self.lbl_title)

        self.lbl_clock = WF.Label()
        self.lbl_clock.Text = ""
        self.lbl_clock.Font = SD.Font("Segoe UI", 11.5, SD.FontStyle.Bold)
        self.lbl_clock.ForeColor = c_hex("#93C5FD")
        self.lbl_clock.AutoSize = True
        self.lbl_clock.Location = SD.Point(188, 16)
        self.hdr.Controls.Add(self.lbl_clock)

        self.btn_pin = PinButton(pinned=False, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#1E293B"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 13)
        self.btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#1E293B", "#CBD5E1", (28, 28), 14.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 13)
        self.btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title, self.lbl_clock))
        self.Controls.Add(self.hdr)

        # ── 상단 컨트롤 스트립 (주간 전환 · 모니터 전환) ──
        self.ctrl_bar = WF.Panel()
        self.ctrl_bar.Size = SD.Size(self.Width - 2, 36)
        self.ctrl_bar.Location = SD.Point(1, 55)
        self.ctrl_bar.BackColor = c_hex("#F1F5F9")
        self.ctrl_bar.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.btn_view_mode = make_flat_button("주간 전체 보기", "#4F46E5", "#FFFFFF", (108, 24), 8.5, True)
        self.btn_view_mode.Location = SD.Point(12, 6)
        self.btn_view_mode.Click += self._toggle_view_mode
        self.ctrl_bar.Controls.Add(self.btn_view_mode)

        self.btn_switch_mon = make_flat_button("모니터 전환", "#FFFFFF", "#334155", (118, 24), 8.3, True, "#CBD5E1")
        self.btn_switch_mon.Location = SD.Point(126, 6)
        self.btn_switch_mon.Click += self._cycle_monitor
        self.ctrl_bar.Controls.Add(self.btn_switch_mon)

        self.lbl_dday = WF.Label()
        self.lbl_dday.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
        self.lbl_dday.ForeColor = c_hex("#4F46E5")
        self.lbl_dday.TextAlign = SD.ContentAlignment.MiddleRight
        self.lbl_dday.Location = SD.Point(self.ctrl_bar.Width - 122, 6)
        self.lbl_dday.Size = SD.Size(112, 24)
        self.lbl_dday.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.ctrl_bar.Controls.Add(self.lbl_dday)
        self.Controls.Add(self.ctrl_bar)

        # ── 현재/다음 교시 강조 배너 ──
        self.live_bar = WF.Panel()
        self.live_bar.Location = SD.Point(12, 98)
        self.live_bar.Size = SD.Size(self.Width - 24, 52)
        self.live_bar.BackColor = c_hex("#ECFDF5")
        self.live_bar.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.lbl_live_main = WF.Label()
        self.lbl_live_main.Font = SD.Font("Malgun Gothic", 11.5, SD.FontStyle.Bold)
        self.lbl_live_main.ForeColor = c_hex("#065F46")
        self.lbl_live_main.Location = SD.Point(12, 6)
        self.lbl_live_main.Size = SD.Size(self.live_bar.Width - 24, 23)
        self.lbl_live_main.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.live_bar.Controls.Add(self.lbl_live_main)

        self.lbl_live_sub = WF.Label()
        self.lbl_live_sub.Font = SD.Font("Malgun Gothic", 8.8)
        self.lbl_live_sub.ForeColor = c_hex("#047857")
        self.lbl_live_sub.Location = SD.Point(12, 29)
        self.lbl_live_sub.Size = SD.Size(self.live_bar.Width - 24, 18)
        self.lbl_live_sub.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.live_bar.Controls.Add(self.lbl_live_sub)
        self.Controls.Add(self.live_bar)

        # ── 본문 영역 (오늘 세로 카드 또는 주간 5x6 그리드) ──
        self.body_panel = WF.Panel()
        self.body_panel.Location = SD.Point(12, 158)
        self.body_panel.Size = SD.Size(self.Width - 24, self.Height - 170)
        self.body_panel.BackColor = c_hex("#FFFFFF")
        self.body_panel.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Bottom | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.Controls.Add(self.body_panel)

    def place_on_tv_monitor(self, force_idx=None):
        saved = force_idx if force_idx is not None else self.manager.data.get("timetable", {}).get("tv_monitor_index")
        scr, idx, total = pick_tv_screen(saved)
        self._screen_idx = idx
        wa = scr.WorkingArea
        # TV 모니터 우측 상단에 깔끔하게 배치 (여백 24px)
        nx = max(wa.Left + 12, wa.Right - self.Width - 24)
        ny = wa.Top + 24
        self.Location = SD.Point(nx, ny)
        mon_tag = "TV" if not scr.Primary else "주"
        self.btn_switch_mon.Text = f"모니터 {idx + 1}/{total} ({mon_tag})"
        self.btn_switch_mon.Enabled = (total > 1)

    def _cycle_monitor(self, s, e):
        screens = list(WF.Screen.AllScreens)
        if len(screens) <= 1:
            return
        nxt = ((self._screen_idx or 0) + 1) % len(screens)
        self.manager.data["timetable"]["tv_monitor_index"] = nxt
        self.manager.save()
        self.place_on_tv_monitor(force_idx=nxt)

    def _toggle_view_mode(self, s, e):
        self._weekly_mode = not self._weekly_mode
        if self._weekly_mode:
            self.Size = SD.Size(760, 560)
            self.btn_view_mode.Text = "오늘만 보기"
        else:
            self.Size = SD.Size(370, 560)
            self.btn_view_mode.Text = "주간 전체 보기"
        self.place_on_tv_monitor(force_idx=self._screen_idx)
        self.refresh_content()

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#94A3B8"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def refresh_content(self):
        now = datetime.datetime.now()
        tt = self.manager.data["timetable"]
        grade = tt.get("grade", 3)
        cls = tt.get("class_nm", 1)
        wd = now.weekday()
        wd_name = WEEKDAY_NAMES[wd] if wd <= 4 else ("토" if wd == 5 else "일")

        self.lbl_title.Text = f"{grade}학년 {cls}반 {'주간' if self._weekly_mode else '오늘'} 시간표 ({wd_name})"
        self.lbl_clock.Text = now.strftime("%H:%M")
        self.lbl_clock.Location = SD.Point(min(self.hdr.Width - 130, self.lbl_title.Right + 10), 16)

        status_title, status_sub, today_wd, cur_period = self.manager.get_current_period_status()
        self.lbl_live_main.Text = status_title
        self.lbl_live_sub.Text = status_sub
        self.lbl_dday.Text = self.manager.get_next_dday_text()

        self.body_panel.SuspendLayout()
        self.body_panel.Controls.Clear()

        times = tt.get("period_times", DEFAULT_PERIOD_TIMES)
        grid = tt.get("grid", {})

        if not self._weekly_mode:
            # ── 오늘 1~6교시 큰 카드 리스트 (날짜·교시별 정확한 이지에듀 진도 연동!) ──
            day_key = str(wd) if wd <= 4 else "0"
            day_map = grid.get(day_key, {})
            t_date = now.date() if wd <= 4 else (now.date() + datetime.timedelta(days=(7 - wd)))
            prog_all = (self.manager.data.get("ezedu") or {}).get("progress") or []
            matched_day = ezedu_sync.match_day_progress_to_periods(prog_all, day_map, target_date=t_date) if (ezedu_sync and prog_all) else {}

            row_h = 60
            gap = 6
            for idx, pt in enumerate(times[:6]):
                p = pt["period"]
                subj = day_map.get(str(p), "")
                is_now = (wd <= 4 and p == cur_period)

                card = WF.Panel()
                card.Location = SD.Point(0, idx * (row_h + gap))
                card.Size = SD.Size(self.body_panel.Width, row_h)
                card.BackColor = c_hex("#10B981" if is_now else ("#F8FAFC" if subj else "#FAFAFA"))

                p_lbl = WF.Label()
                p_lbl.Text = f"{p}교시\n{pt['start']}~{pt['end']}"
                p_lbl.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
                p_lbl.ForeColor = c_hex("#ECFDF5" if is_now else "#64748B")
                p_lbl.TextAlign = SD.ContentAlignment.MiddleCenter
                p_lbl.Location = SD.Point(6, 4)
                p_lbl.Size = SD.Size(96, row_h - 8)
                card.Controls.Add(p_lbl)

                m_it = matched_day.get(str(p))
                if m_it:
                    ch_s = f"[{m_it['chasi']}] " if m_it.get("chasi") else ""
                    pg_s = f" ({m_it['pages']}쪽)" if m_it.get("pages") else ""
                    prog_hint = f"{ch_s}{m_it.get('topic', '')}{pg_s}"
                else:
                    prog_hint = self.manager.get_next_progress_for_subject(subj) if subj else ""
                s_lbl = WF.Label()
                s_lbl.Text = subj if subj else "—"
                s_lbl.Font = SD.Font("Malgun Gothic", 14.0 if prog_hint else 15.0, SD.FontStyle.Bold)
                s_lbl.ForeColor = c_hex("#FFFFFF" if is_now else ("#0F172A" if subj else "#CBD5E1"))
                s_lbl.TextAlign = SD.ContentAlignment.MiddleLeft
                s_lbl.Location = SD.Point(112, 4 if prog_hint else 4)
                s_lbl.Size = SD.Size(card.Width - 122, 28 if prog_hint else row_h - 8)
                card.Controls.Add(s_lbl)

                if prog_hint:
                    h_lbl = WF.Label()
                    h_lbl.Text = prog_hint
                    h_lbl.Font = SD.Font("Malgun Gothic", 8.5)
                    h_lbl.ForeColor = c_hex("#ECFDF5" if is_now else "#64748B")
                    h_lbl.Location = SD.Point(112, 34)
                    h_lbl.Size = SD.Size(card.Width - 122, 20)
                    card.Controls.Add(h_lbl)

                self.body_panel.Controls.Add(card)
        else:
            # ── 주간 5x6 교실 TV 대형 그리드 ──
            bw = self.body_panel.Width
            col_t = 90
            gap = 3
            col_d = max(100, (bw - col_t - gap * 5) // 5)
            hdr_h = 34
            row_h = 56

            h0 = WF.Label()
            h0.Text = "교시"
            h0.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
            h0.ForeColor = c_hex("#475569")
            h0.BackColor = c_hex("#F1F5F9")
            h0.TextAlign = SD.ContentAlignment.MiddleCenter
            h0.Location = SD.Point(0, 0)
            h0.Size = SD.Size(col_t, hdr_h)
            self.body_panel.Controls.Add(h0)

            for d in range(5):
                is_t = (d == today_wd)
                hl = WF.Label()
                hl.Text = f"{WEEKDAY_NAMES[d]}요일"
                hl.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
                hl.ForeColor = c_hex("#FFFFFF" if is_t else "#334155")
                hl.BackColor = c_hex("#4F46E5" if is_t else "#F1F5F9")
                hl.TextAlign = SD.ContentAlignment.MiddleCenter
                hl.Location = SD.Point(col_t + gap + d * (col_d + gap), 0)
                hl.Size = SD.Size(col_d, hdr_h)
                self.body_panel.Controls.Add(hl)

            for idx, pt in enumerate(times[:6]):
                p = pt["period"]
                y = hdr_h + gap + idx * (row_h + gap)
                pl = WF.Label()
                pl.Text = f"{p}교시\n{pt['start']}"
                pl.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
                pl.ForeColor = c_hex("#475569")
                pl.BackColor = c_hex("#F8FAFC")
                pl.TextAlign = SD.ContentAlignment.MiddleCenter
                pl.Location = SD.Point(0, y)
                pl.Size = SD.Size(col_t, row_h)
                self.body_panel.Controls.Add(pl)

                for d in range(5):
                    subj = grid.get(str(d), {}).get(str(p), "")
                    is_t = (d == today_wd)
                    is_now = is_t and (p == cur_period)
                    cl = WF.Label()
                    cl.Text = subj if subj else "·"
                    cl.Font = SD.Font("Malgun Gothic", 11.5, SD.FontStyle.Bold)
                    if is_now:
                        cl.BackColor = c_hex("#10B981")
                        cl.ForeColor = c_hex("#FFFFFF")
                    elif is_t:
                        cl.BackColor = c_hex("#EEF2FF")
                        cl.ForeColor = c_hex("#1E3A8A" if subj else "#94A3B8")
                    else:
                        cl.BackColor = c_hex("#F8FAFC")
                        cl.ForeColor = c_hex("#0F172A" if subj else "#CBD5E1")
                    cl.TextAlign = SD.ContentAlignment.MiddleCenter
                    cl.Location = SD.Point(col_t + gap + d * (col_d + gap), y)
                    cl.Size = SD.Size(col_d, row_h)
                    self.body_panel.Controls.Add(cl)

        self.body_panel.ResumeLayout()


# ═══════════════════════════════════════════════════════════════════════════════
# 5번: 상용구 클립보드 (SnippetsForm)
# ═══════════════════════════════════════════════════════════════════════════════
class SnippetsForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.Size = SD.Size(450, 560)

        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 95)

        self._selected_cat = "전체"
        self._cat_btns = {}
        self._build_ui()
        self.refresh_list()

        self._toast_timer = WF.Timer()
        self._toast_timer.Interval = 1600
        self._toast_timer.Tick += self._hide_toast

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _build_ui(self):
        # ── 상단 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 42)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#F8FAFC")

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "상용구 클립보드 (클릭 즉시 복사)"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 10.2, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#0F172A")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 11)
        self.hdr.Controls.Add(self.lbl_title)

        self.btn_tv = make_flat_button("교실 TV 띄우기", "#10B981", "#FFFFFF", (106, 26), 8.6, True)
        self.btn_tv.Location = SD.Point(self.hdr.Width - 176, 8)
        self.btn_tv.Click += lambda s, e: self.manager.toggle_tv_timetable()
        self.hdr.Controls.Add(self.btn_tv)

        self.btn_pin = PinButton(pinned=True, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#F8FAFC"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 7)
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#F8FAFC", "#64748B", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 7)
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))
        self.Controls.Add(self.hdr)

        # ── 검색창 + 공문 생성 + 상용구 추가 버튼 ──
        self.tb_search = WF.TextBox()
        self.tb_search.Font = SD.Font("Malgun Gothic", 9.8)
        self.tb_search.Location = SD.Point(14, 52)
        self.tb_search.Size = SD.Size(232, 26)
        self.tb_search.TextChanged += lambda s, e: self.refresh_list()
        self.Controls.Add(self.tb_search)

        self.btn_doc = make_flat_button("공문서 생성", "#059669", "#FFFFFF", (88, 26), 8.6, True)
        self.btn_doc.Location = SD.Point(252, 52)
        self.btn_doc.Click += lambda s, e: self._open_official_doc_builder()
        self.Controls.Add(self.btn_doc)

        self.btn_add = make_flat_button("+ 상용구 추가", "#2563EB", "#FFFFFF", (90, 26), 8.6, True)
        self.btn_add.Location = SD.Point(346, 52)
        self.btn_add.Click += lambda s, e: self._open_editor(None)
        self.Controls.Add(self.btn_add)

        # ── 카테고리 필터 ──
        self.cat_flow = WF.FlowLayoutPanel()
        self.cat_flow.Location = SD.Point(14, 86)
        self.cat_flow.Size = SD.Size(422, 32)
        self.cat_flow.WrapContents = False
        for cat in SNIPPET_CATEGORIES:
            b = make_flat_button(cat, "#2563EB" if cat == "전체" else "#F1F5F9",
                                 "#FFFFFF" if cat == "전체" else "#475569",
                                 (78 if len(cat) >= 4 else 62, 26), 8.5, cat == "전체")
            b.Margin = WF.Padding(0, 0, 5, 0)
            b.Click += (lambda c: (lambda s, e: self._select_cat(c)))(cat)
            self.cat_flow.Controls.Add(b)
            self._cat_btns[cat] = b
        self.Controls.Add(self.cat_flow)

        # ── 상용구 카드 리스트 ──
        self.list_panel = WF.FlowLayoutPanel()
        self.list_panel.Location = SD.Point(14, 124)
        self.list_panel.Size = SD.Size(422, 420)
        self.list_panel.AutoScroll = True
        self.list_panel.FlowDirection = WF.FlowDirection.TopDown
        self.list_panel.WrapContents = False
        self.list_panel.BackColor = c_hex("#F8FAFC")
        self.Controls.Add(self.list_panel)

        # ── 하단 복사 완료 토스트 ──
        self.lbl_toast = WF.Label()
        self.lbl_toast.Text = "✓ 클립보드에 복사되었습니다!"
        self.lbl_toast.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
        self.lbl_toast.ForeColor = c_hex("#FFFFFF")
        self.lbl_toast.BackColor = c_hex("#10B981")
        self.lbl_toast.TextAlign = SD.ContentAlignment.MiddleCenter
        self.lbl_toast.Size = SD.Size(300, 34)
        self.lbl_toast.Location = SD.Point((self.Width - 300) // 2, self.Height - 52)
        self.lbl_toast.Visible = False
        self.Controls.Add(self.lbl_toast)
        self.lbl_toast.BringToFront()

    def _on_hdr_mousedown(self, s, e):
        if e.Button == WF.MouseButtons.Left:
            start_drag(self.Handle)

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#CBD5E1"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _select_cat(self, cat):
        self._selected_cat = cat
        for c, b in self._cat_btns.items():
            active = (c == cat)
            b.BackColor = c_hex("#2563EB" if active else "#F1F5F9")
            b.ForeColor = c_hex("#FFFFFF" if active else "#475569")
            b.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold if active else SD.FontStyle.Regular)
        self.refresh_list()

    def _copy_snippet(self, item):
        try:
            WF.Clipboard.SetText(item["content"])
            self.lbl_toast.Text = f"✓ [{item['title']}] 복사 완료!"
            self.lbl_toast.Visible = True
            self.lbl_toast.BringToFront()
            self._toast_timer.Stop()
            self._toast_timer.Start()
        except Exception:
            pass

    def _hide_toast(self, s, e):
        self._toast_timer.Stop()
        self.lbl_toast.Visible = False

    def _open_official_doc_builder(self):
        """K-에듀파인 공문서 기본 서식을 입력한 항목대로 즉시 만들어 클립보드에 복사합니다."""
        dlg = WF.Form()
        dlg.Text = "공문서 기본 서식 빠른 생성기 (K-에듀파인 붙여넣기용)"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.BackColor = c_hex("#FFFFFF")
        dlg.Size = SD.Size(500, 560)

        today = datetime.date.today()
        wd_kr = ["월", "화", "수", "목", "금", "토", "일"][today.weekday()]
        today_str = f"{today.year}. {today.month}. {today.day}."

        def add_row(label_txt, y, default_txt="", multi_h=24):
            lb = WF.Label()
            lb.Text = label_txt
            lb.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
            lb.ForeColor = c_hex("#334155")
            lb.Location = SD.Point(16, y + 3)
            lb.Size = SD.Size(102, 20)
            dlg.Controls.Add(lb)

            tb = WF.TextBox()
            tb.Font = SD.Font("Malgun Gothic", 9.2)
            tb.Location = SD.Point(122, y)
            tb.Size = SD.Size(350, multi_h)
            if multi_h > 30:
                tb.Multiline = True
                tb.ScrollBars = WF.ScrollBars.Vertical
            tb.Text = default_txt
            dlg.Controls.Add(tb)
            return tb

        tb_ref = add_row("관련 문서번호:", 14, "")
        tb_subj = add_row("안건 / 제목:", 46, "OO 운영 계획")
        tb_when = add_row("일시 (가.):", 78, f"{today_str}({wd_kr}) 09:00~12:00")
        tb_where = add_row("장소 (나.):", 110, "본교 OO실")
        tb_target = add_row("대상 (다.):", 142, "O학년 O반")
        tb_details = add_row("내용 (줄바꿈):", 174, "세부 내용 1\r\n세부 내용 2", 52)
        tb_att = add_row("붙임 (줄바꿈):", 234, "관련 서식 1부", 44)

        lbl_prev = WF.Label()
        lbl_prev.Text = "미리보기 (항목 기호·2칸 띄어쓰기·끝. 자동 정렬)"
        lbl_prev.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
        lbl_prev.ForeColor = c_hex("#059669")
        lbl_prev.Location = SD.Point(16, 286)
        lbl_prev.AutoSize = True
        dlg.Controls.Add(lbl_prev)

        tb_prev = WF.TextBox()
        tb_prev.Multiline = True
        tb_prev.ReadOnly = True
        tb_prev.ScrollBars = WF.ScrollBars.Vertical
        tb_prev.BackColor = c_hex("#F8FAFC")
        tb_prev.Font = SD.Font("Malgun Gothic", 9.0)
        tb_prev.Location = SD.Point(16, 308)
        tb_prev.Size = SD.Size(456, 158)
        dlg.Controls.Add(tb_prev)

        def refresh_prev(s=None, e=None):
            tb_prev.Text = build_official_doc_text(
                tb_ref.Text, tb_subj.Text, tb_when.Text, tb_where.Text,
                tb_target.Text, tb_details.Text, tb_att.Text,
            )

        for tb in (tb_ref, tb_subj, tb_when, tb_where, tb_target, tb_details, tb_att):
            tb.TextChanged += refresh_prev
        refresh_prev()

        btn_copy = make_flat_button("클립보드 복사 (Ctrl+V 바로 붙여넣기)", "#059669", "#FFFFFF", (248, 36), 9.5, True)
        btn_copy.Location = SD.Point(16, 478)

        def on_copy_doc(s, e):
            txt = tb_prev.Text
            try:
                WF.Clipboard.SetText(txt)
            except Exception:
                pass
            self.lbl_toast.Text = "✓ 공문서 서식이 클립보드에 복사되었습니다!"
            self.lbl_toast.Visible = True
            self.lbl_toast.BringToFront()
            self._toast_timer.Stop()
            self._toast_timer.Start()
            dlg.Close()

        btn_copy.Click += on_copy_doc
        dlg.Controls.Add(btn_copy)

        btn_save = make_flat_button("상용구로 저장", "#2563EB", "#FFFFFF", (112, 36), 9.0, True)
        btn_save.Location = SD.Point(272, 478)

        def on_save_doc(s, e):
            title_s = f"[공문] {(tb_subj.Text or '기본 서식').strip()}"
            self.manager.data["snippets"].insert(0, {
                "id": f"sn_{uuid.uuid4().hex[:8]}",
                "category": "공문·생기부",
                "title": title_s,
                "content": tb_prev.Text.replace("\r\n", "\n"),
            })
            self.manager.save()
            self.refresh_list()
            on_copy_doc(s, e)

        btn_save.Click += on_save_doc
        dlg.Controls.Add(btn_save)

        btn_close = make_flat_button("닫기", "#F1F5F9", "#334155", (80, 36), 9.0, False, "#CBD5E1")
        btn_close.Location = SD.Point(392, 478)
        btn_close.Click += lambda s, e: dlg.Close()
        dlg.Controls.Add(btn_close)

        dlg.ShowDialog(self)
        dlg.Dispose()

    def _open_editor(self, existing):
        dlg = WF.Form()
        dlg.Text = "상용구 수정" if existing else "새 상용구 추가"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.Size = SD.Size(400, 320)

        l_cat = WF.Label()
        l_cat.Text = "분류:"
        l_cat.Font = SD.Font("Malgun Gothic", 9.0)
        l_cat.Location = SD.Point(16, 16)
        l_cat.Size = SD.Size(44, 22)
        dlg.Controls.Add(l_cat)

        cmb = WF.ComboBox()
        cmb.DropDownStyle = WF.ComboBoxStyle.DropDownList
        cmb.Font = SD.Font("Malgun Gothic", 9.0)
        cmb.Location = SD.Point(64, 13)
        cmb.Size = SD.Size(130, 26)
        cats = [c for c in SNIPPET_CATEGORIES if c != "전체"]
        for c in cats:
            cmb.Items.Add(c)
        cmb.SelectedIndex = cats.index(existing["category"]) if (existing and existing.get("category") in cats) else 0
        dlg.Controls.Add(cmb)

        l_title = WF.Label()
        l_title.Text = "제목:"
        l_title.Font = SD.Font("Malgun Gothic", 9.0)
        l_title.Location = SD.Point(16, 50)
        l_title.Size = SD.Size(44, 22)
        dlg.Controls.Add(l_title)

        tb_title = WF.TextBox()
        tb_title.Text = existing["title"] if existing else ""
        tb_title.Font = SD.Font("Malgun Gothic", 9.5)
        tb_title.Location = SD.Point(64, 47)
        tb_title.Size = SD.Size(304, 26)
        dlg.Controls.Add(tb_title)

        l_body = WF.Label()
        l_body.Text = "복사할 문구:"
        l_body.Font = SD.Font("Malgun Gothic", 9.0)
        l_body.Location = SD.Point(16, 82)
        l_body.AutoSize = True
        dlg.Controls.Add(l_body)

        tb_body = WF.TextBox()
        tb_body.Multiline = True
        tb_body.ScrollBars = WF.ScrollBars.Vertical
        tb_body.Text = existing["content"] if existing else ""
        tb_body.Font = SD.Font("Malgun Gothic", 9.5)
        tb_body.Location = SD.Point(16, 104)
        tb_body.Size = SD.Size(352, 128)
        dlg.Controls.Add(tb_body)

        btn_ok = make_flat_button("저장", "#2563EB", "#FFFFFF", (84, 30), 9.0, True)
        btn_ok.Location = SD.Point(194, 242)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (84, 30), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(284, 242)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)

        if dlg.ShowDialog(self) == WF.DialogResult.OK and tb_title.Text.strip() and tb_body.Text.strip():
            cat_val = cats[cmb.SelectedIndex]
            if existing:
                existing["category"] = cat_val
                existing["title"] = tb_title.Text.strip()
                existing["content"] = tb_body.Text.strip()
            else:
                self.manager.data["snippets"].insert(0, {
                    "id": f"sn_{uuid.uuid4().hex[:8]}",
                    "category": cat_val,
                    "title": tb_title.Text.strip(),
                    "content": tb_body.Text.strip(),
                })
            self.manager.save()
            self.refresh_list()
        dlg.Dispose()

    def _delete_snippet(self, sid):
        self.manager.data["snippets"] = [x for x in self.manager.data["snippets"] if x.get("id") != sid]
        self.manager.save()
        self.refresh_list()

    def refresh_list(self):
        q = self.tb_search.Text.strip().lower()
        self.list_panel.SuspendLayout()
        self.list_panel.Controls.Clear()

        items = []
        for it in self.manager.data.get("snippets", []):
            if self._selected_cat != "전체" and it.get("category") != self._selected_cat:
                continue
            if q and (q not in it.get("title", "").lower()) and (q not in it.get("content", "").lower()):
                continue
            items.append(it)

        if not items:
            empty = WF.Label()
            empty.Text = "일치하는 상용구가 없습니다."
            empty.Font = SD.Font("Malgun Gothic", 9.2)
            empty.ForeColor = c_hex("#64748B")
            empty.TextAlign = SD.ContentAlignment.MiddleCenter
            empty.Size = SD.Size(396, 80)
            self.list_panel.Controls.Add(empty)
        else:
            for it in items:
                card = WF.Panel()
                card.Size = SD.Size(396, 82)
                card.BackColor = c_hex("#FFFFFF")
                card.Margin = WF.Padding(4, 4, 4, 2)
                card.Cursor = WF.Cursors.Hand

                cat_lbl = WF.Label()
                cat_lbl.Text = it.get("category", "기타")
                cat_lbl.Font = SD.Font("Malgun Gothic", 7.8, SD.FontStyle.Bold)
                cat_lbl.ForeColor = c_hex("#2563EB")
                cat_lbl.BackColor = c_hex("#EFF6FF")
                cat_lbl.TextAlign = SD.ContentAlignment.MiddleCenter
                cat_lbl.Location = SD.Point(10, 9)
                cat_lbl.Size = SD.Size(68, 18)
                card.Controls.Add(cat_lbl)

                title_lbl = WF.Label()
                title_lbl.Text = it.get("title", "")
                title_lbl.Font = SD.Font("Malgun Gothic", 9.6, SD.FontStyle.Bold)
                title_lbl.ForeColor = c_hex("#0F172A")
                title_lbl.Location = SD.Point(84, 8)
                title_lbl.Size = SD.Size(210, 20)
                card.Controls.Add(title_lbl)

                preview = it.get("content", "").replace("\r", "").replace("\n", " ")
                if len(preview) > 58:
                    preview = preview[:58] + "..."
                body_lbl = WF.Label()
                body_lbl.Text = preview
                body_lbl.Font = SD.Font("Malgun Gothic", 8.5)
                body_lbl.ForeColor = c_hex("#475569")
                body_lbl.Location = SD.Point(10, 34)
                body_lbl.Size = SD.Size(374, 38)
                card.Controls.Add(body_lbl)

                btn_copy = make_flat_button("복사", "#10B981", "#FFFFFF", (42, 22), 8.0, True)
                btn_copy.Location = SD.Point(298, 7)
                btn_copy.Click += (lambda item: (lambda s, e: self._copy_snippet(item)))(it)
                card.Controls.Add(btn_copy)

                btn_edit = make_flat_button("수정", "#F1F5F9", "#475569", (42, 22), 7.8, False)
                btn_edit.Location = SD.Point(344, 7)
                btn_edit.Click += (lambda item: (lambda s, e: self._open_editor(item)))(it)
                card.Controls.Add(btn_edit)

                # 카드 본문 클릭 시 바로 복사
                copy_fn = (lambda item: (lambda s, e: self._copy_snippet(item)))(it)
                card.Click += copy_fn
                title_lbl.Click += copy_fn
                body_lbl.Click += copy_fn
                cat_lbl.Click += copy_fn

                # 우클릭으로 삭제
                ctx = WF.ContextMenuStrip()
                mi_del = ctx.Items.Add("이 상용구 삭제")
                mi_del.Click += (lambda sid: (lambda s, e: self._delete_snippet(sid)))(it["id"])
                card.ContextMenuStrip = ctx

                self.list_panel.Controls.Add(card)

        self.list_panel.ResumeLayout()


# ═══════════════════════════════════════════════════════════════════════════════
# 학생 랜덤 뽑기 (RandomPickerForm — 명단 관리 · 중복 제외 · 룰렛 효과 · 교실 TV 크게 보기)
# ═══════════════════════════════════════════════════════════════════════════════
def parse_student_names(raw_text):
    """줄바꿈·쉼표·탭으로 구분된 학생 명단 텍스트를 깔끔한 이름 리스트로 파싱합니다."""
    if not raw_text:
        return []
    # 쉼표, 탭, 세미콜론, 줄바꿈 모두 구분자로 처리
    parts = re.split(r"[\r\n,;\t]+", str(raw_text))
    out = []
    seen = set()
    for p in parts:
        # "1. 김철수" 또는 "1) 김철수" 앞 번호가 붙어있어도 자연스럽게 허용하되 공백 정리
        name = p.strip()
        if not name:
            continue
        if name not in seen:
            seen.add(name)
            out.append(name)
    return out


def play_roulette_tick_async():
    def _run():
        try:
            winsound.Beep(740, 32)
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()


def play_winner_fanfare_async():
    def _run():
        try:
            for freq, dur in [(523, 95), (659, 95), (784, 110), (1047, 280)]:
                winsound.Beep(freq, dur)
                time.sleep(0.02)
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()


class RandomPickerForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True

        self._tv_mode = False
        self._spinning = False
        self._spin_step = 0
        self._spin_total_steps = 18
        self._pending_winners = []
        self._display_names = []

        self._normal_size = (410, 485)
        self._tv_size = (580, 620)
        self.Size = SD.Size(*self._normal_size)

        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 100)

        self._build_ui()
        self.refresh_state()

        self._spin_timer = WF.Timer()
        self._spin_timer.Interval = 55
        self._spin_timer.Tick += self._on_spin_tick

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _pconf(self):
        return self.manager.data.setdefault("picker", {
            "students": [],
            "picked": [],
            "no_repeat": True,
        })

    def _build_ui(self):
        # ── 상단 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 44)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#FDF2F8")
        self.hdr.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "우리 반 학생 뽑기"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 10.8, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#831843")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 11)
        self.hdr.Controls.Add(self.lbl_title)

        self.btn_tv = make_flat_button("TV 크게", "#FCE7F3", "#BE185D", (66, 24), 8.2, True, "#F9A8D4")
        self.btn_tv.Location = SD.Point(self.hdr.Width - 134, 10)
        self.btn_tv.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.btn_tv.Click += self._toggle_tv_mode
        self.hdr.Controls.Add(self.btn_tv)

        self.btn_pin = PinButton(pinned=True, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#FDF2F8"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 8)
        self.btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#FDF2F8", "#9D174D", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 8)
        self.btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))
        self.Controls.Add(self.hdr)

        # ── 상단 옵션 바 (명단 편집 · 인원 수 · 중복 제외 · 남은 인원) ──
        self.opt_bar = WF.Panel()
        self.opt_bar.Location = SD.Point(14, 52)
        self.opt_bar.Size = SD.Size(self.Width - 28, 34)
        self.opt_bar.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

        self.btn_roster = make_flat_button("명단 편집", "#F1F5F9", "#334155", (76, 26), 8.6, True, "#CBD5E1")
        self.btn_roster.Location = SD.Point(0, 4)
        self.btn_roster.Click += lambda s, e: self._open_roster_editor()
        self.opt_bar.Controls.Add(self.btn_roster)

        self.cmb_count = WF.ComboBox()
        self.cmb_count.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_count.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_count.Location = SD.Point(82, 5)
        self.cmb_count.Size = SD.Size(64, 24)
        for n in (1, 2, 3, 4, 5):
            self.cmb_count.Items.Add(f"{n}명")
        self.cmb_count.SelectedIndex = 0
        self.opt_bar.Controls.Add(self.cmb_count)

        self.chk_no_repeat = WF.CheckBox()
        self.chk_no_repeat.Text = "중복 제외"
        self.chk_no_repeat.Font = SD.Font("Malgun Gothic", 8.6)
        self.chk_no_repeat.ForeColor = c_hex("#334155")
        self.chk_no_repeat.AutoSize = True
        self.chk_no_repeat.Location = SD.Point(154, 7)
        self.chk_no_repeat.Checked = bool(self._pconf().get("no_repeat", True))
        self.chk_no_repeat.CheckedChanged += self._on_no_repeat_change
        self.opt_bar.Controls.Add(self.chk_no_repeat)

        self.lbl_remain = WF.Label()
        self.lbl_remain.Font = SD.Font("Malgun Gothic", 8.6, SD.FontStyle.Bold)
        self.lbl_remain.ForeColor = c_hex("#DB2777")
        self.lbl_remain.TextAlign = SD.ContentAlignment.MiddleRight
        self.lbl_remain.Location = SD.Point(self.opt_bar.Width - 134, 6)
        self.lbl_remain.Size = SD.Size(134, 22)
        self.lbl_remain.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        self.opt_bar.Controls.Add(self.lbl_remain)
        self.Controls.Add(self.opt_bar)

        # ── 중앙 결과 카드 (더블 버퍼 GDI+ 캔버스) ──
        self.stage = DoubleBufferedPanel()
        self.stage.Location = SD.Point(14, 94)
        self.stage.Size = SD.Size(self.Width - 28, 224)
        self.stage.BackColor = c_hex("#FFFFFF")
        self.stage.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Bottom | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.stage.Paint += self._on_stage_paint
        attach_magnetic_drag(self, (self.stage,))
        self.Controls.Add(self.stage)

        # ── 하단 버튼 & 뽑힌 기록 ──
        self.bottom_box = WF.Panel()
        self.bottom_box.Location = SD.Point(14, self.Height - 156)
        self.bottom_box.Size = SD.Size(self.Width - 28, 144)
        self.bottom_box.Anchor = WF.AnchorStyles.Bottom | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.Controls.Add(self.bottom_box)

        self.btn_pick = make_flat_button("뽑기 시작!", "#EC4899", "#FFFFFF", (256, 46), 12.0, True)
        self.btn_pick.Location = SD.Point(0, 0)
        self.btn_pick.Click += lambda s, e: self._start_pick()
        self.bottom_box.Controls.Add(self.btn_pick)

        self.btn_reset = make_flat_button("기록 초기화", "#F1F5F9", "#334155", (116, 46), 9.5, True, "#CBD5E1")
        self.btn_reset.Location = SD.Point(266, 0)
        self.btn_reset.Click += lambda s, e: self._reset_picked()
        self.bottom_box.Controls.Add(self.btn_reset)

        self.lbl_hist_hdr = WF.Label()
        self.lbl_hist_hdr.Text = "뽑힌 학생 순서"
        self.lbl_hist_hdr.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
        self.lbl_hist_hdr.ForeColor = c_hex("#64748B")
        self.lbl_hist_hdr.Location = SD.Point(2, 54)
        self.lbl_hist_hdr.AutoSize = True
        self.bottom_box.Controls.Add(self.lbl_hist_hdr)

        self.tb_history = WF.TextBox()
        self.tb_history.Multiline = True
        self.tb_history.ReadOnly = True
        self.tb_history.ScrollBars = WF.ScrollBars.Vertical
        self.tb_history.BackColor = c_hex("#F8FAFC")
        self.tb_history.BorderStyle = WF.BorderStyle.FixedSingle
        self.tb_history.Font = SD.Font("Malgun Gothic", 9.0)
        self.tb_history.ForeColor = c_hex("#334155")
        self.tb_history.Location = SD.Point(0, 74)
        self.tb_history.Size = SD.Size(self.bottom_box.Width, 64)
        self.tb_history.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.bottom_box.Controls.Add(self.tb_history)

        self._relayout_bottom()

    def _relayout_bottom(self):
        w = self.Width - 28
        pw = int(w * 0.68)
        self.btn_pick.Size = SD.Size(pw, 46)
        self.btn_pick.Location = SD.Point(0, 0)
        self.btn_reset.Size = SD.Size(w - pw - 10, 46)
        self.btn_reset.Location = SD.Point(pw + 10, 0)

    def _toggle_tv_mode(self, s, e):
        self._tv_mode = not self._tv_mode
        if self._tv_mode:
            self.Size = SD.Size(*self._tv_size)
            self.btn_tv.Text = "기본 크기"
            scr, _, _ = pick_tv_screen(self.manager.data.get("timetable", {}).get("tv_monitor_index"))
            wa = scr.WorkingArea
            self.Location = SD.Point(
                wa.Left + (wa.Width - self.Width) // 2,
                wa.Top + (wa.Height - self.Height) // 2,
            )
        else:
            self.Size = SD.Size(*self._normal_size)
            self.btn_tv.Text = "TV 크게"
            wa = WF.Screen.PrimaryScreen.WorkingArea
            self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 100)
        self._relayout_bottom()
        self.stage.Invalidate()
        self.Invalidate()

    def _on_no_repeat_change(self, s, e):
        self._pconf()["no_repeat"] = bool(self.chk_no_repeat.Checked)
        self.manager.save()
        self.refresh_state()

    def _get_pool(self):
        pc = self._pconf()
        students = list(pc.get("students") or [])
        if pc.get("no_repeat", True):
            picked_set = set(pc.get("picked") or [])
            return [x for x in students if x not in picked_set]
        return students

    def refresh_state(self):
        pc = self._pconf()
        students = pc.get("students") or []
        picked = pc.get("picked") or []
        pool = self._get_pool()
        if not students:
            self.lbl_remain.Text = "명단 없음"
        elif pc.get("no_repeat", True):
            self.lbl_remain.Text = f"남은 인원 {len(pool)}/{len(students)}명"
        else:
            self.lbl_remain.Text = f"전체 {len(students)}명"

        self.tb_history.Text = "  →  ".join(picked) if picked else "(아직 뽑힌 학생이 없습니다)"
        self.stage.Invalidate()

    def _start_pick(self):
        if self._spinning:
            return
        pc = self._pconf()
        students = pc.get("students") or []
        if not students:
            self._open_roster_editor()
            return

        pool = self._get_pool()
        if not pool:
            if WF.MessageBox.Show(
                "모든 학생이 한 번씩 뽑혔습니다!\n뽑기 기록을 초기화하고 다시 시작할까요?",
                "학생 뽑기",
                WF.MessageBoxButtons.YesNo,
                WF.MessageBoxIcon.Question,
            ) == WF.DialogResult.Yes:
                self._reset_picked()
                pool = self._get_pool()
            else:
                return

        want = min(self.cmb_count.SelectedIndex + 1, len(pool))
        self._pending_winners = random.sample(pool, want)
        self._spinning = True
        self._spin_step = 0
        self._spin_total_steps = 16
        self.btn_pick.Enabled = False
        self.btn_pick.Text = "두근두근 뽑는 중..."
        self._spin_timer.Interval = 50
        self._spin_timer.Start()

    def _on_spin_tick(self, s, e):
        self._spin_step += 1
        pool = self._get_pool() or self._pconf().get("students") or ["?"]
        want = max(1, len(self._pending_winners))

        if self._spin_step < self._spin_total_steps:
            # 점점 느려지는 슬롯 머신 감속 효과
            self._spin_timer.Interval = 45 + int((self._spin_step ** 2) * 1.15)
            self._display_names = [random.choice(pool) for _ in range(want)]
            if self._spin_step % 2 == 1:
                play_roulette_tick_async()
            self.stage.Invalidate()
        else:
            self._spin_timer.Stop()
            self._spinning = False
            self._display_names = list(self._pending_winners)
            pc = self._pconf()
            pc.setdefault("picked", []).extend(self._pending_winners)
            self.manager.save()
            self.btn_pick.Enabled = True
            self.btn_pick.Text = "뽑기 시작!"
            play_winner_fanfare_async()
            self.refresh_state()

    def _reset_picked(self):
        self._pconf()["picked"] = []
        self._display_names = []
        self.manager.save()
        self.refresh_state()

    def _open_roster_editor(self):
        dlg = WF.Form()
        dlg.Text = "학생 명단 입력 · 관리"
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True
        dlg.BackColor = c_hex("#FFFFFF")
        dlg.Size = SD.Size(400, 440)

        lbl = WF.Label()
        lbl.Text = "학생 이름을 한 줄에 한 명씩(또는 쉼표로 구분해) 붙여넣으세요:"
        lbl.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
        lbl.ForeColor = c_hex("#334155")
        lbl.Location = SD.Point(16, 14)
        lbl.AutoSize = True
        dlg.Controls.Add(lbl)

        tb = WF.TextBox()
        tb.Multiline = True
        tb.ScrollBars = WF.ScrollBars.Vertical
        tb.Font = SD.Font("Malgun Gothic", 10.0)
        tb.Location = SD.Point(16, 38)
        tb.Size = SD.Size(352, 290)
        tb.Text = "\r\n".join(self._pconf().get("students") or [])
        dlg.Controls.Add(tb)

        # 노션 아동명부가 연결되어 있다면 1클릭 불러오기 지원!
        btn_notion = make_flat_button("노션 명부 가져오기", "#F1F5F9", "#334155", (134, 32), 8.6, True, "#CBD5E1")
        btn_notion.Location = SD.Point(16, 344)

        def on_load_notion(s, e):
            names = []
            try:
                qn = getattr(self.manager.app, "quick_note", None)
                if qn and getattr(qn, "roster", None):
                    for r in qn.roster:
                        nm = r.get("name") if isinstance(r, dict) else str(r)
                        if nm and nm.strip():
                            names.append(nm.strip())
            except Exception:
                pass
            if names:
                tb.Text = "\r\n".join(names)
            else:
                WF.MessageBox.Show("연동된 노션 아동명부가 아직 없습니다.\n명단을 직접 붙여넣어 주세요!", "명단 가져오기", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)

        btn_notion.Click += on_load_notion
        dlg.Controls.Add(btn_notion)

        btn_ok = make_flat_button("저장", "#EC4899", "#FFFFFF", (96, 32), 9.2, True)
        btn_ok.Location = SD.Point(180, 344)
        btn_ok.DialogResult = WF.DialogResult.OK
        dlg.Controls.Add(btn_ok)

        btn_cancel = make_flat_button("취소", "#F1F5F9", "#334155", (84, 32), 9.0, False, "#CBD5E1")
        btn_cancel.Location = SD.Point(284, 344)
        btn_cancel.DialogResult = WF.DialogResult.Cancel
        dlg.Controls.Add(btn_cancel)

        if dlg.ShowDialog(self) == WF.DialogResult.OK:
            names = parse_student_names(tb.Text)
            pc = self._pconf()
            pc["students"] = names
            pc["picked"] = [x for x in (pc.get("picked") or []) if x in names]
            self._display_names = []
            self.manager.save()
            self.refresh_state()
        dlg.Dispose()

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#F9A8D4"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _on_stage_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit

        cw, ch = self.stage.Width, self.stage.Height
        rect = SD.RectangleF(2.0, 2.0, float(cw - 5), float(ch - 5))

        if self._spinning:
            bg_col = c_hex("#FFFBEB")
            bd_col = c_hex("#F59E0B")
        elif self._display_names:
            bg_col = c_hex("#FDF2F8")
            bd_col = c_hex("#EC4899")
        else:
            bg_col = c_hex("#F8FAFC")
            bd_col = c_hex("#E2E8F0")

        br = SD.SolidBrush(bg_col)
        pen = SD.Pen(bd_col, 2.5)
        g.FillRectangle(br, rect)
        g.DrawRectangle(pen, 2, 2, cw - 5, ch - 5)
        br.Dispose()
        pen.Dispose()

        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center

        students = self._pconf().get("students") or []
        if not students:
            f = SD.Font("Malgun Gothic", 11.0, SD.FontStyle.Bold)
            tb = SD.SolidBrush(c_hex("#64748B"))
            g.DrawString("상단 [명단 편집]을 눌러\n학생 이름을 먼저 입력해 주세요!", f, tb, rect, sf)
            f.Dispose()
            tb.Dispose()
        elif not self._display_names:
            f = SD.Font("Malgun Gothic", 14.0 if not self._tv_mode else 20.0, SD.FontStyle.Bold)
            tb = SD.SolidBrush(c_hex("#94A3B8"))
            g.DrawString("누가 뽑힐까요?\n[뽑기 시작!]을 눌러보세요", f, tb, rect, sf)
            f.Dispose()
            tb.Dispose()
        else:
            n = len(self._display_names)
            if n == 1:
                txt = self._display_names[0]
                f_sz = 36.0 if not self._tv_mode else 56.0
            elif n <= 3:
                txt = "   ".join(self._display_names)
                f_sz = 22.0 if not self._tv_mode else 34.0
            else:
                txt = "\n".join(["   ".join(self._display_names[:3]), "   ".join(self._display_names[3:])])
                f_sz = 18.0 if not self._tv_mode else 28.0

            tag_txt = "두근두근..." if self._spinning else "축하합니다! 당첨!"
            tag_f = SD.Font("Malgun Gothic", 10.5 if not self._tv_mode else 14.0, SD.FontStyle.Bold)
            tag_br = SD.SolidBrush(c_hex("#D97706" if self._spinning else "#DB2777"))
            g.DrawString(tag_txt, tag_f, tag_br, SD.RectangleF(8.0, 14.0, float(cw - 16), 28.0), sf)
            tag_f.Dispose()
            tag_br.Dispose()

            name_f = SD.Font("Malgun Gothic", float(f_sz), SD.FontStyle.Bold)
            name_br = SD.SolidBrush(c_hex("#92400E" if self._spinning else "#0F172A"))
            g.DrawString(txt, name_f, name_br, SD.RectangleF(12.0, 42.0, float(cw - 24), float(ch - 54)), sf)
            name_f.Dispose()
            name_br.Dispose()

        sf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 통합 관리자 (ClassroomToolsManager)
# ═══════════════════════════════════════════════════════════════════════════════
# 5. 화면 캡처 → 판서 바로 보내기 (ScreenCaptureOverlay)
# ═══════════════════════════════════════════════════════════════════════════════
def launch_panseo_with_image(image_path, open_board=False):
    """Panseo.exe를 캡처 이미지와 함께 실행합니다."""
    import subprocess
    exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tools", "Panseo.exe")
    if getattr(__import__("sys"), "frozen", False):
        base = getattr(__import__("sys"), "_MEIPASS", os.path.dirname(__import__("sys").executable))
        cand = os.path.join(base, "tools", "Panseo.exe")
        if os.path.exists(cand):
            exe = cand
    if not os.path.exists(exe):
        return False
    args = [exe, "--image", image_path]
    if open_board:
        args.append("--board")
    subprocess.Popen(args, cwd=os.path.dirname(exe))
    return True


class ScreenCaptureOverlay(WF.Form):
    """전체 가상 화면(듀얼 모니터 포함)에서 영역을 드래그 캡처해 Panseo 판서로 즉시 전송합니다."""

    def __init__(self, on_captured=None):
        super().__init__()
        self.on_captured = on_captured
        self._dragging = False
        self._start = SD.Point(0, 0)
        self._cur = SD.Point(0, 0)
        self._sel = SD.Rectangle(0, 0, 0, 0)

        vs = WF.SystemInformation.VirtualScreen
        self._vs = vs
        bmp = SD.Bitmap(vs.Width, vs.Height, SD.Imaging.PixelFormat.Format32bppArgb)
        g = SD.Graphics.FromImage(bmp)
        g.CopyFromScreen(vs.Left, vs.Top, 0, 0, vs.Size)
        g.Dispose()
        self._screen_bmp = bmp

        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.Location = SD.Point(vs.Left, vs.Top)
        self.Size = SD.Size(vs.Width, vs.Height)
        self.TopMost = True
        self.ShowInTaskbar = False
        self.KeyPreview = True
        self.DoubleBuffered = True
        self.Cursor = WF.Cursors.Cross
        self.Text = "화면 캡처 - 판서"

        self.Paint += self._on_paint
        self.MouseDown += self._on_mouse_down
        self.MouseMove += self._on_mouse_move
        self.MouseUp += self._on_mouse_up
        self.KeyDown += self._on_key_down
        self.FormClosed += self._on_closed

    def _on_closed(self, s, e):
        try:
            if self._screen_bmp is not None:
                self._screen_bmp.Dispose()
                self._screen_bmp = None
        except Exception:
            pass

    def _on_key_down(self, s, e):
        if e.KeyCode == WF.Keys.Escape:
            self.Close()

    def _on_mouse_down(self, s, e):
        if e.Button == WF.MouseButtons.Right:
            self.Close()
            return
        if e.Button == WF.MouseButtons.Left:
            self._dragging = True
            self._start = e.Location
            self._cur = e.Location
            self._sel = SD.Rectangle(e.X, e.Y, 0, 0)
            self.Invalidate()

    def _on_mouse_move(self, s, e):
        if self._dragging:
            self._cur = e.Location
            x = min(self._start.X, self._cur.X)
            y = min(self._start.Y, self._cur.Y)
            w = abs(self._cur.X - self._start.X)
            h = abs(self._cur.Y - self._start.Y)
            self._sel = SD.Rectangle(x, y, w, h)
            self.Invalidate()

    def _on_mouse_up(self, s, e):
        if not self._dragging or e.Button != WF.MouseButtons.Left:
            return
        self._dragging = False
        sel = self._sel
        if sel.Width < 12 or sel.Height < 12:
            self.Close()
            return
        try:
            crop = SD.Bitmap(sel.Width, sel.Height, SD.Imaging.PixelFormat.Format32bppArgb)
            gc = SD.Graphics.FromImage(crop)
            gc.DrawImage(
                self._screen_bmp,
                SD.Rectangle(0, 0, sel.Width, sel.Height),
                sel,
                SD.GraphicsUnit.Pixel,
            )
            gc.Dispose()
            import tempfile
            out_dir = os.path.join(tempfile.gettempdir(), "ssaemdesk_captures")
            os.makedirs(out_dir, exist_ok=True)
            out_path = os.path.join(out_dir, f"cap_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.png")
            crop.Save(out_path, SD.Imaging.ImageFormat.Png)
            try:
                WF.Clipboard.SetImage(crop)
            except Exception:
                pass
            crop.Dispose()
            self.Hide()
            if self.on_captured:
                self.on_captured(out_path)
            else:
                launch_panseo_with_image(out_path, open_board=False)
        except Exception:
            pass
        finally:
            self.Close()

    def _on_paint(self, s, e):
        g = e.Graphics
        g.DrawImage(self._screen_bmp, 0, 0)
        dim = SD.SolidBrush(SD.Color.FromArgb(105, 15, 23, 42))
        if self._dragging and self._sel.Width > 0 and self._sel.Height > 0:
            r = self._sel
            g.FillRectangle(dim, 0, 0, self.Width, r.Top)
            g.FillRectangle(dim, 0, r.Bottom, self.Width, self.Height - r.Bottom)
            g.FillRectangle(dim, 0, r.Top, r.Left, r.Height)
            g.FillRectangle(dim, r.Right, r.Top, self.Width - r.Right, r.Height)
            pen = SD.Pen(c_hex("#38BDF8"), 2)
            g.DrawRectangle(pen, r.X, r.Y, r.Width - 1, r.Height - 1)
            pen.Dispose()
            badge = f"{r.Width} x {r.Height} px"
            fnt = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            sz = g.MeasureString(badge, fnt)
            bx = r.X
            by = r.Y - int(sz.Height) - 10
            if by < 4:
                by = r.Bottom + 6
            bg = SD.SolidBrush(c_hex("#0F172A", 220))
            fg = SD.SolidBrush(SD.Color.White)
            g.FillRectangle(bg, bx, by, int(sz.Width) + 12, int(sz.Height) + 4)
            g.DrawString(badge, fnt, fg, float(bx + 6), float(by + 2))
            bg.Dispose()
            fg.Dispose()
            fnt.Dispose()
        else:
            g.FillRectangle(dim, 0, 0, self.Width, self.Height)
        dim.Dispose()

        # 상단 안내 배지 (주 모니터 중앙)
        try:
            wa = WF.Screen.PrimaryScreen.WorkingArea
            cx = wa.Left - self._vs.Left + wa.Width // 2
            cy = wa.Top - self._vs.Top + 26
        except Exception:
            cx, cy = self.Width // 2, 26
        hint = "드래그하여 영역을 선택하면 판서로 바로 전송됩니다   (Esc / 우클릭: 취소)"
        hf = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
        hsz = g.MeasureString(hint, hf)
        hw, hh = int(hsz.Width) + 28, int(hsz.Height) + 14
        hx, hy = cx - hw // 2, cy
        hbg = SD.SolidBrush(c_hex("#0F172A", 225))
        hbd = SD.Pen(c_hex("#38BDF8"), 1.5)
        hfg = SD.SolidBrush(SD.Color.White)
        g.FillRectangle(hbg, hx, hy, hw, hh)
        g.DrawRectangle(hbd, hx, hy, hw - 1, hh - 1)
        g.DrawString(hint, hf, hfg, float(hx + 14), float(hy + 7))
        hbg.Dispose()
        hbd.Dispose()
        hfg.Dispose()
        hf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 6. 다음 교시 · 쉬는시간 은은한 토스트 알림 (ClassBellToastForm)
# ═══════════════════════════════════════════════════════════════════════════════
SW_SHOWNOACTIVATE = 4


class ClassBellToastForm(WF.Form):
    """포커스를 빼앗지 않고 우하단에 은은하게 페이드 인/아웃되는 수업/쉬는시간 알림 카드."""

    def __init__(self, on_dismiss=None):
        super().__init__()
        self._on_dismiss = on_dismiss
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.ShowInTaskbar = False
        self.TopMost = True
        self.StartPosition = WF.FormStartPosition.Manual
        self.Size = SD.Size(480, 126)
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.Opacity = 0.0
        self.Cursor = WF.Cursors.Hand

        self._title = ""
        self._body = ""
        self._accent = "#10B981"
        self._phase = "idle"
        self._tick_count = 0

        self.Paint += self._on_paint
        self.Click += self._on_clicked

        self._timer = WF.Timer()
        self._timer.Interval = 40
        self._timer.Tick += self._on_tick

    def _on_clicked(self, s, e):
        self._start_fade_out()
        if self._on_dismiss:
            try:
                self._on_dismiss()
            except Exception:
                pass

    def show_toast(self, title, body, accent="#10B981", hold_ms=7500, screen=None):
        self._title = title
        self._body = body
        self._accent = accent
        self._hold_ticks = max(30, int(hold_ms / 40))
        self._phase = "in"
        self._tick_count = 0
        try:
            scr = screen if screen is not None else WF.Screen.PrimaryScreen
            wa = scr.WorkingArea
            tw = max(640, int(wa.Width * 0.52))
            th = max(320, int(wa.Height * 0.42))
            self.Size = SD.Size(tw, th)
            self.Location = SD.Point(
                wa.Left + (wa.Width - tw) // 2,
                wa.Top + (wa.Height - th) // 2,
            )
        except Exception:
            pass
        if not self.Visible:
            self.Opacity = 0.0
            self.Show()
            apply_rounded_corners(self.Handle)
        try:
            user32.ShowWindow(ctypes.c_void_p(int(self.Handle)), SW_SHOWNOACTIVATE)
        except Exception:
            pass
        self.Invalidate()
        self.Update()
        self._timer.Start()

    def _start_fade_out(self):
        if self._phase != "out":
            self._phase = "out"
            self._tick_count = 0
            self._timer.Start()

    def _on_tick(self, s, e):
        if self._phase == "in":
            op = min(0.95, self.Opacity + 0.12)
            self.Opacity = op
            if op >= 0.95:
                self._phase = "hold"
                self._tick_count = 0
        elif self._phase == "hold":
            self._tick_count += 1
            if self._tick_count >= self._hold_ticks:
                self._phase = "out"
        elif self._phase == "out":
            op = max(0.0, self.Opacity - 0.08)
            self.Opacity = op
            if op <= 0.0:
                self._timer.Stop()
                self._phase = "idle"
                self.Hide()

    def _on_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit

        w, h = self.Width, self.Height
        # 상단 컬러 헤더 바
        bar_h = max(16, int(h * 0.055))
        acc_br = SD.SolidBrush(c_hex(self._accent))
        g.FillRectangle(acc_br, 0, 0, w, bar_h)
        acc_br.Dispose()

        # 은은한 상단 배경 틴트
        tint_br = SD.SolidBrush(c_hex(self._accent, 22))
        g.FillRectangle(tint_br, 0, bar_h, w, int(h * 0.44))
        tint_br.Dispose()

        bd = SD.Pen(c_hex(self._accent), 3)
        g.DrawRectangle(bd, 1, 1, w - 3, h - 3)
        bd.Dispose()

        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center

        t_size = max(24.0, min(46.0, h * 0.11))
        b_size = max(18.0, min(32.0, h * 0.075))
        tf = SD.Font("Malgun Gothic", t_size, SD.FontStyle.Bold)
        bf = SD.Font("Malgun Gothic", b_size)
        hf = SD.Font("Malgun Gothic", 10.5)
        tbr = SD.SolidBrush(c_hex("#0F172A"))
        bbr = SD.SolidBrush(c_hex("#334155"))
        hbr = SD.SolidBrush(c_hex("#64748B"))

        g.DrawString(
            self._title, tf, tbr,
            SD.RectangleF(28.0, float(bar_h + 12), float(w - 56), float(h * 0.42)), sf,
        )
        g.DrawString(
            self._body, bf, bbr,
            SD.RectangleF(28.0, float(bar_h + h * 0.42), float(w - 56), float(h * 0.36)), sf,
        )
        g.DrawString("화면 아무 곳이나 클릭하면 닫힙니다", hf, hbr, SD.RectangleF(0.0, float(h - 38), float(w), 28.0), sf)
        tbr.Dispose(); bbr.Dispose(); hbr.Dispose()
        tf.Dispose(); bf.Dispose(); hf.Dispose(); sf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 7. 자리 바꾸기 & 모둠 점수판 (SeatScoreboardForm + TV 창 2종)
# ═══════════════════════════════════════════════════════════════════════════════
GROUP_COLORS = [
    ("#2563EB", "#EFF6FF"),
    ("#059669", "#ECFDF5"),
    ("#D97706", "#FFFBEB"),
    ("#DC2626", "#FEF2F2"),
    ("#7C3AED", "#F5F3FF"),
    ("#0891B2", "#ECFEFF"),
    ("#DB2777", "#FDF2F8"),
    ("#4F46E5", "#EEF2FF"),
]


def _draw_seat_grid(g, rect, rows, cols, assignments, locked, empty_seats, board_top=True, font_scale=1.0):
    g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
    g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit
    pad = max(8, int(12 * font_scale))
    board_h = max(28, int(34 * font_scale))
    bw = int(rect.Width * 0.42)
    bx = rect.Left + (rect.Width - bw) // 2
    by = rect.Top + pad if board_top else rect.Bottom - pad - board_h

    b_br = SD.SolidBrush(c_hex("#1E293B"))
    b_fg = SD.SolidBrush(SD.Color.White)
    bf = SD.Font("Malgun Gothic", 9.5 * font_scale, SD.FontStyle.Bold)
    sf = SD.StringFormat()
    sf.Alignment = SD.StringAlignment.Center
    sf.LineAlignment = SD.StringAlignment.Center
    g.FillRectangle(b_br, bx, by, bw, board_h)
    g.DrawString("칠  판", bf, b_fg, SD.RectangleF(float(bx), float(by), float(bw), float(board_h)), sf)
    b_br.Dispose(); b_fg.Dispose(); bf.Dispose()

    top = (by + board_h + pad) if board_top else (rect.Top + pad)
    avail_h = rect.Height - board_h - pad * 3
    avail_w = rect.Width - pad * 2
    gap = max(6, int(8 * font_scale))
    cw = max(32, (avail_w - gap * (cols - 1)) // max(1, cols))
    ch = max(28, (avail_h - gap * (rows - 1)) // max(1, rows))

    cell_rects = {}
    nf = SD.Font("Malgun Gothic", max(8.0, min(20.0, ch * 0.27)), SD.FontStyle.Bold)
    tag_f = SD.Font("Malgun Gothic", max(6.8, 7.2 * font_scale))

    for r in range(rows):
        for c in range(cols):
            key = f"{r},{c}"
            x = rect.Left + pad + c * (cw + gap)
            y = top + r * (ch + gap)
            cr = SD.Rectangle(x, y, cw, ch)
            cell_rects[key] = cr
            is_empty = key in empty_seats
            is_locked = key in locked
            name = assignments.get(key, "")

            if is_empty:
                bg = SD.SolidBrush(c_hex("#F1F5F9"))
                pen = SD.Pen(c_hex("#CBD5E1"), 1)
                pen.DashStyle = SD2D.DashStyle.Dash
                fg = SD.SolidBrush(c_hex("#94A3B8"))
            elif is_locked:
                bg = SD.SolidBrush(c_hex("#FEF3C7"))
                pen = SD.Pen(c_hex("#D97706"), 2)
                fg = SD.SolidBrush(c_hex("#92400E"))
            elif name:
                bg = SD.SolidBrush(c_hex("#FFFFFF"))
                pen = SD.Pen(c_hex("#93C5FD"), 1.5)
                fg = SD.SolidBrush(c_hex("#0F172A"))
            else:
                bg = SD.SolidBrush(c_hex("#F8FAFC"))
                pen = SD.Pen(c_hex("#E2E8F0"), 1)
                fg = SD.SolidBrush(c_hex("#94A3B8"))

            g.FillRectangle(bg, cr)
            g.DrawRectangle(pen, x, y, cw - 1, ch - 1)
            label = "빈자리" if is_empty else (name if name else "-")
            g.DrawString(label, nf, fg, SD.RectangleF(float(x + 2), float(y + 2), float(cw - 4), float(ch - 4)), sf)
            if is_locked and not is_empty:
                lbr = SD.SolidBrush(c_hex("#B45309"))
                g.DrawString("고정", tag_f, lbr, float(x + 4), float(y + 2))
                lbr.Dispose()
            bg.Dispose(); pen.Dispose(); fg.Dispose()

    nf.Dispose(); tag_f.Dispose(); sf.Dispose()
    return cell_rects


class TvSeatForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.BackColor = c_hex("#F8FAFC")
        self.DoubleBuffered = True
        self.TopMost = True
        self.Text = "우리 반 자리 배치 (TV)"
        self.Paint += self._on_paint
        self.KeyDown += lambda s, e: self.Hide() if e.KeyCode == WF.Keys.Escape else None
        self.DoubleClick += lambda s, e: self.Hide()
        btn_close = make_flat_button("닫기", "#334155", "#FFFFFF", (58, 28), 8.5, True)
        btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_close.Click += lambda s, e: self.Hide()
        self.btn_close = btn_close
        self.Controls.Add(btn_close)

    def place_on_tv(self):
        scr, _, _ = pick_tv_screen()
        wa = scr.WorkingArea
        self.Location = SD.Point(wa.Left, wa.Top)
        self.Size = SD.Size(wa.Width, wa.Height)
        self.btn_close.Location = SD.Point(wa.Width - 74, 14)
        self.Invalidate()

    def _on_paint(self, s, e):
        g = e.Graphics
        st = self.manager.data.get("seats", {})
        hdr = SD.Font("Malgun Gothic", 18.0, SD.FontStyle.Bold)
        hbr = SD.SolidBrush(c_hex("#0F172A"))
        g.DrawString("우리 반 자리 배치", hdr, hbr, 24.0, 14.0)
        hdr.Dispose(); hbr.Dispose()
        area = SD.Rectangle(24, 58, self.Width - 48, self.Height - 78)
        _draw_seat_grid(
            g, area,
            int(st.get("rows", 4)), int(st.get("cols", 5)),
            st.get("assignments") or {},
            set(st.get("locked") or []),
            set(st.get("empty") or []),
            bool(st.get("board_top", True)),
            font_scale=1.35,
        )


class TvScoreboardForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.BackColor = c_hex("#0F172A")
        self.DoubleBuffered = True
        self.TopMost = True
        self.Text = "모둠 점수판 (TV)"
        self.Paint += self._on_paint
        self.KeyDown += lambda s, e: self.Hide() if e.KeyCode == WF.Keys.Escape else None
        self.DoubleClick += lambda s, e: self.Hide()
        btn_close = make_flat_button("닫기", "#334155", "#FFFFFF", (58, 28), 8.5, True)
        btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_close.Click += lambda s, e: self.Hide()
        self.btn_close = btn_close
        self.Controls.Add(btn_close)

    def place_on_tv(self):
        scr, _, _ = pick_tv_screen()
        wa = scr.WorkingArea
        self.Location = SD.Point(wa.Left, wa.Top)
        self.Size = SD.Size(wa.Width, wa.Height)
        self.btn_close.Location = SD.Point(wa.Width - 74, 14)
        self.Invalidate()

    def _on_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit
        groups = self.manager.data.get("scoreboard", {}).get("groups") or []
        hdr = SD.Font("Malgun Gothic", 22.0, SD.FontStyle.Bold)
        hbr = SD.SolidBrush(SD.Color.White)
        g.DrawString("모둠 점수판", hdr, hbr, 32.0, 20.0)
        hdr.Dispose(); hbr.Dispose()
        if not groups:
            return
        max_sc = max([max(1, int(gr.get("score", 0))) for gr in groups] + [10])
        n = len(groups)
        cols = min(4, n)
        rows = (n + cols - 1) // cols
        pad, gap = 32, 20
        top = 86
        cw = (self.Width - pad * 2 - gap * (cols - 1)) // cols
        ch = (self.Height - top - pad - gap * (rows - 1)) // rows
        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center
        nf = SD.Font("Malgun Gothic", 18.0, SD.FontStyle.Bold)
        sc_f = SD.Font("Malgun Gothic", max(32.0, min(72.0, ch * 0.36)), SD.FontStyle.Bold)
        mf = SD.Font("Malgun Gothic", 11.0)
        for i, gr in enumerate(groups):
            r, c = divmod(i, cols)
            x = pad + c * (cw + gap)
            y = top + r * (ch + gap)
            fg_hex, _ = GROUP_COLORS[i % len(GROUP_COLORS)]
            bg_br = SD.SolidBrush(c_hex("#1E293B"))
            bd = SD.Pen(c_hex(fg_hex), 3)
            g.FillRectangle(bg_br, x, y, cw, ch)
            g.DrawRectangle(bd, x, y, cw - 1, ch - 1)
            bar_h = 10
            bar_w = int((cw - 40) * max(0.0, min(1.0, int(gr.get("score", 0)) / float(max_sc))))
            tbar = SD.SolidBrush(c_hex("#334155"))
            fbar = SD.SolidBrush(c_hex(fg_hex))
            g.FillRectangle(tbar, x + 20, y + ch - 28, cw - 40, bar_h)
            if bar_w > 0:
                g.FillRectangle(fbar, x + 20, y + ch - 28, bar_w, bar_h)
            nbr = SD.SolidBrush(c_hex(fg_hex))
            wbr = SD.SolidBrush(SD.Color.White)
            mbr = SD.SolidBrush(c_hex("#CBD5E1"))
            g.DrawString(gr.get("name", f"{i+1}모둠"), nf, nbr, SD.RectangleF(float(x), float(y + 12), float(cw), 38.0), sf)
            g.DrawString(str(int(gr.get("score", 0))), sc_f, wbr, SD.RectangleF(float(x), float(y + 46), float(cw), float(ch - 104)), sf)
            mem_txt = ", ".join(gr.get("members") or [])
            if mem_txt:
                g.DrawString(mem_txt, mf, mbr, SD.RectangleF(float(x + 12), float(y + ch - 58), float(cw - 24), 26.0), sf)
            bg_br.Dispose(); bd.Dispose(); tbar.Dispose(); fbar.Dispose()
            nbr.Dispose(); wbr.Dispose(); mbr.Dispose()
        nf.Dispose(); sc_f.Dispose(); mf.Dispose(); sf.Dispose()


class SeatScoreboardForm(WF.Form):
    """자리 바꾸기 & 모둠 점수판 통합 WinForms 창."""

    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self._cell_rects = {}
        self._mode = "seats"

        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.CenterScreen
        self.Size = SD.Size(700, 520)
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.TopMost = True
        self.Text = "자리 바꾸기 · 모둠 점수판"

        # 상단 헤더
        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Size = SD.Size(698, 42)
        hdr.BackColor = c_hex("#2563EB")
        lbl = WF.Label()
        lbl.Text = "자리 바꾸기 · 모둠 점수판"
        lbl.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        lbl.ForeColor = SD.Color.White
        lbl.AutoSize = True
        lbl.Location = SD.Point(14, 11)
        hdr.Controls.Add(lbl)

        self.btn_tab_seats = make_flat_button("자리 바꾸기", "#FFFFFF", "#1D4ED8", (88, 26), 8.6, True)
        self.btn_tab_seats.Location = SD.Point(220, 8)
        self.btn_tab_seats.Click += lambda s, e: self._switch_tab("seats")
        hdr.Controls.Add(self.btn_tab_seats)

        self.btn_tab_score = make_flat_button("모둠 점수판", "#1D4ED8", "#DBEAFE", (88, 26), 8.6, True)
        self.btn_tab_score.Location = SD.Point(314, 8)
        self.btn_tab_score.Click += lambda s, e: self._switch_tab("score")
        hdr.Controls.Add(self.btn_tab_score)

        btn_x = make_flat_button("닫기", "#1E40AF", "#FFFFFF", (52, 26), 8.5, True)
        btn_x.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_x.Location = SD.Point(hdr.Width - 62, 8)
        btn_x.Click += lambda s, e: self.Hide()
        hdr.Controls.Add(btn_x)
        attach_magnetic_drag(self, [hdr, lbl])
        self.Controls.Add(hdr)

        # 자리 바꾸기 패널
        self.pnl_seats = WF.Panel()
        self.pnl_seats.Dock = WF.DockStyle.Fill
        self.pnl_seats.BackColor = c_hex("#F8FAFC")

        sbar = WF.Panel()
        sbar.Dock = WF.DockStyle.Top
        sbar.Size = SD.Size(698, 42)
        sbar.BackColor = c_hex("#FFFFFF")

        l_r = WF.Label(); l_r.Text = "행:"; l_r.AutoSize = True; l_r.Location = SD.Point(10, 12); l_r.Font = SD.Font("Malgun Gothic", 8.8)
        sbar.Controls.Add(l_r)
        self.cmb_rows = WF.ComboBox(); self.cmb_rows.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_rows.Location = SD.Point(34, 8); self.cmb_rows.Size = SD.Size(44, 24)
        for v in range(3, 8): self.cmb_rows.Items.Add(str(v))
        self.cmb_rows.SelectedIndexChanged += self._on_grid_dim_change
        sbar.Controls.Add(self.cmb_rows)

        l_c = WF.Label(); l_c.Text = "열:"; l_c.AutoSize = True; l_c.Location = SD.Point(84, 12); l_c.Font = SD.Font("Malgun Gothic", 8.8)
        sbar.Controls.Add(l_c)
        self.cmb_cols = WF.ComboBox(); self.cmb_cols.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_cols.Location = SD.Point(108, 8); self.cmb_cols.Size = SD.Size(44, 24)
        for v in range(3, 8): self.cmb_cols.Items.Add(str(v))
        self.cmb_cols.SelectedIndexChanged += self._on_grid_dim_change
        sbar.Controls.Add(self.cmb_cols)

        self.btn_board_pos = make_flat_button("칠판: 위", "#F1F5F9", "#334155", (74, 28), 8.5, False, "#CBD5E1")
        self.btn_board_pos.Location = SD.Point(160, 7)
        self.btn_board_pos.Click += self._on_toggle_board_pos
        sbar.Controls.Add(self.btn_board_pos)

        btn_shuffle = make_flat_button("랜덤 배치", "#2563EB", "#FFFFFF", (84, 28), 8.8, True)
        btn_shuffle.Location = SD.Point(242, 7)
        btn_shuffle.Click += self._on_shuffle_seats
        sbar.Controls.Add(btn_shuffle)

        btn_copy_img = make_flat_button("이미지 복사", "#0EA5E9", "#FFFFFF", (86, 28), 8.5, True)
        btn_copy_img.Location = SD.Point(332, 7)
        btn_copy_img.Click += self._on_copy_seat_image
        sbar.Controls.Add(btn_copy_img)

        btn_tv_seat = make_flat_button("크게 띄우기", "#0F172A", "#FFFFFF", (78, 28), 8.5, True)
        btn_tv_seat.Location = SD.Point(424, 7)
        btn_tv_seat.Click += lambda s, e: self.manager.toggle_tv_seat()
        sbar.Controls.Add(btn_tv_seat)

        self.lbl_seat_hint = WF.Label()
        self.lbl_seat_hint.Text = "칸 클릭: 고정 / 빈자리 / 해제"
        self.lbl_seat_hint.Font = SD.Font("Malgun Gothic", 7.8)
        self.lbl_seat_hint.ForeColor = c_hex("#64748B")
        self.lbl_seat_hint.TextAlign = SD.ContentAlignment.MiddleRight
        self.lbl_seat_hint.Location = SD.Point(500, 11)
        self.lbl_seat_hint.Size = SD.Size(188, 20)
        sbar.Controls.Add(self.lbl_seat_hint)
        self.pnl_seats.Controls.Add(sbar)

        self.seat_canvas = DoubleBufferedPanel()
        self.seat_canvas.Dock = WF.DockStyle.Fill
        self.seat_canvas.BackColor = c_hex("#F8FAFC")
        self.seat_canvas.Paint += self._on_seat_paint
        self.seat_canvas.MouseDown += self._on_seat_click
        self.pnl_seats.Controls.Add(self.seat_canvas)
        self.seat_canvas.BringToFront()

        # 모둠 점수판 패널
        self.pnl_score = WF.Panel()
        self.pnl_score.Dock = WF.DockStyle.Fill
        self.pnl_score.BackColor = c_hex("#F8FAFC")
        self.pnl_score.Visible = False

        gbar = WF.Panel()
        gbar.Dock = WF.DockStyle.Top
        gbar.Size = SD.Size(698, 42)
        gbar.BackColor = c_hex("#FFFFFF")
        lg = WF.Label(); lg.Text = "모둠 수:"; lg.AutoSize = True; lg.Location = SD.Point(12, 12); lg.Font = SD.Font("Malgun Gothic", 8.8)
        gbar.Controls.Add(lg)
        self.cmb_gcount = WF.ComboBox(); self.cmb_gcount.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_gcount.Location = SD.Point(68, 8); self.cmb_gcount.Size = SD.Size(56, 24)
        for v in range(2, 9): self.cmb_gcount.Items.Add(f"{v}모둠")
        self.cmb_gcount.SelectedIndexChanged += self._on_group_count_change
        gbar.Controls.Add(self.cmb_gcount)

        btn_auto_grp = make_flat_button("명부 자동 배정", "#059669", "#FFFFFF", (102, 28), 8.6, True)
        btn_auto_grp.Location = SD.Point(134, 7)
        btn_auto_grp.Click += self._on_auto_assign_groups
        gbar.Controls.Add(btn_auto_grp)

        btn_reset_sc = make_flat_button("점수 초기화", "#FEF2F2", "#DC2626", (86, 28), 8.5, True, "#FECACA")
        btn_reset_sc.Location = SD.Point(244, 7)
        btn_reset_sc.Click += self._on_reset_scores
        gbar.Controls.Add(btn_reset_sc)

        btn_tv_sc = make_flat_button("크게 띄우기", "#0F172A", "#FFFFFF", (78, 28), 8.5, True)
        btn_tv_sc.Location = SD.Point(338, 7)
        btn_tv_sc.Click += lambda s, e: self.manager.toggle_tv_scoreboard()
        gbar.Controls.Add(btn_tv_sc)
        self.pnl_score.Controls.Add(gbar)

        self.grp_flow = WF.FlowLayoutPanel()
        self.grp_flow.Dock = WF.DockStyle.Fill
        self.grp_flow.AutoScroll = True
        self.grp_flow.Padding = WF.Padding(12, 12, 12, 12)
        self.pnl_score.Controls.Add(self.grp_flow)
        self.grp_flow.BringToFront()

        self.Controls.Add(self.pnl_seats)
        self.Controls.Add(self.pnl_score)
        self.pnl_seats.BringToFront()
        self.Paint += lambda s, e: e.Graphics.DrawRectangle(SD.Pen(c_hex("#93C5FD"), 1), 0, 0, self.Width - 1, self.Height - 1)
        self.KeyDown += lambda s, e: self.Hide() if e.KeyCode == WF.Keys.Escape else None
        self.Load += lambda s, e: apply_rounded_corners(self.Handle)
        self.refresh_state()

    def _sconf(self):
        return self.manager.data.setdefault("seats", {"rows": 4, "cols": 5, "board_top": True, "assignments": {}, "locked": [], "empty": []})

    def _gconf(self):
        return self.manager.data.setdefault("scoreboard", {"groups": [
            {"name": f"{i+1}모둠", "score": 0, "members": []} for i in range(4)
        ]})

    def _switch_tab(self, mode):
        self._mode = mode
        if mode == "seats":
            self.pnl_seats.Visible = True
            self.pnl_score.Visible = False
            self.pnl_seats.BringToFront()
            self.btn_tab_seats.BackColor = c_hex("#FFFFFF"); self.btn_tab_seats.ForeColor = c_hex("#1D4ED8")
            self.btn_tab_score.BackColor = c_hex("#1D4ED8"); self.btn_tab_score.ForeColor = c_hex("#DBEAFE")
        else:
            self.pnl_seats.Visible = False
            self.pnl_score.Visible = True
            self.pnl_score.BringToFront()
            self.btn_tab_score.BackColor = c_hex("#FFFFFF"); self.btn_tab_score.ForeColor = c_hex("#1D4ED8")
            self.btn_tab_seats.BackColor = c_hex("#1D4ED8"); self.btn_tab_seats.ForeColor = c_hex("#DBEAFE")
            self._rebuild_group_cards()

    def refresh_state(self):
        st = self._sconf()
        r = max(3, min(7, int(st.get("rows", 4))))
        c = max(3, min(7, int(st.get("cols", 5))))
        self._suppress_dim = True
        self.cmb_rows.SelectedIndex = r - 3
        self.cmb_cols.SelectedIndex = c - 3
        self.btn_board_pos.Text = "칠판: 위" if st.get("board_top", True) else "칠판: 아래"
        groups = self._gconf().get("groups") or []
        gc = max(2, min(8, len(groups) if groups else 4))
        self.cmb_gcount.SelectedIndex = gc - 2
        self._suppress_dim = False
        self.seat_canvas.Invalidate()
        if self._mode == "score":
            self._rebuild_group_cards()

    def _on_grid_dim_change(self, s, e):
        if getattr(self, "_suppress_dim", False):
            return
        st = self._sconf()
        st["rows"] = self.cmb_rows.SelectedIndex + 3
        st["cols"] = self.cmb_cols.SelectedIndex + 3
        self.manager.save()
        self.seat_canvas.Invalidate()
        self.manager.refresh_tv_seat_if_open()

    def _on_toggle_board_pos(self, s, e):
        st = self._sconf()
        st["board_top"] = not bool(st.get("board_top", True))
        self.btn_board_pos.Text = "칠판: 위" if st["board_top"] else "칠판: 아래"
        self.manager.save()
        self.seat_canvas.Invalidate()
        self.manager.refresh_tv_seat_if_open()

    def _on_shuffle_seats(self, s, e):
        st = self._sconf()
        rows, cols = int(st.get("rows", 4)), int(st.get("cols", 5))
        locked = set(st.get("locked") or [])
        empty = set(st.get("empty") or [])
        assign = dict(st.get("assignments") or {})
        students = list(self.manager.data.get("picker", {}).get("students") or [])
        if not students:
            WF.MessageBox.Show(self, "학생 명부가 비어 있습니다.\n'우리 반 학생 뽑기'에서 명부를 먼저 입력해 주세요.", "자리 바꾸기")
            return
        fixed_names = {assign.get(k) for k in locked if k not in empty and assign.get(k)}
        pool = [nm for nm in students if nm not in fixed_names]
        random.shuffle(pool)
        new_assign = {}
        pi = 0
        for r in range(rows):
            for c in range(cols):
                k = f"{r},{c}"
                if k in empty:
                    continue
                if k in locked and assign.get(k):
                    new_assign[k] = assign[k]
                elif pi < len(pool):
                    new_assign[k] = pool[pi]
                    pi += 1
        st["assignments"] = new_assign
        self.manager.save()
        self.seat_canvas.Invalidate()
        self.manager.refresh_tv_seat_if_open()
        play_winner_fanfare_async()

    def _on_copy_seat_image(self, s, e):
        st = self._sconf()
        bmp = SD.Bitmap(1200, 820)
        g = SD.Graphics.FromImage(bmp)
        g.Clear(c_hex("#F8FAFC"))
        hdr = SD.Font("Malgun Gothic", 18.0, SD.FontStyle.Bold)
        hbr = SD.SolidBrush(c_hex("#0F172A"))
        g.DrawString(f"우리 반 자리 배치 ({datetime.date.today().strftime('%Y-%m-%d')})", hdr, hbr, 24.0, 14.0)
        hdr.Dispose(); hbr.Dispose()
        _draw_seat_grid(
            g, SD.Rectangle(24, 58, 1152, 740),
            int(st.get("rows", 4)), int(st.get("cols", 5)),
            st.get("assignments") or {},
            set(st.get("locked") or []),
            set(st.get("empty") or []),
            bool(st.get("board_top", True)),
            font_scale=1.25,
        )
        g.Dispose()
        try:
            WF.Clipboard.SetImage(bmp)
            self.lbl_seat_hint.Text = "이미지 복사 완료!"
        except Exception:
            self.lbl_seat_hint.Text = "복사 실패"
        bmp.Dispose()

    def _on_seat_paint(self, s, e):
        st = self._sconf()
        self._cell_rects = _draw_seat_grid(
            e.Graphics,
            SD.Rectangle(6, 6, self.seat_canvas.Width - 12, self.seat_canvas.Height - 12),
            int(st.get("rows", 4)), int(st.get("cols", 5)),
            st.get("assignments") or {},
            set(st.get("locked") or []),
            set(st.get("empty") or []),
            bool(st.get("board_top", True)),
            font_scale=1.0,
        )

    def _on_seat_click(self, s, e):
        hit = None
        for k, rect in self._cell_rects.items():
            if rect.Contains(e.Location):
                hit = k
                break
        if not hit:
            return
        st = self._sconf()
        locked = set(st.get("locked") or [])
        empty = set(st.get("empty") or [])
        if hit in empty:
            empty.discard(hit)
        elif hit in locked:
            locked.discard(hit)
            empty.add(hit)
            (st.get("assignments") or {}).pop(hit, None)
        else:
            locked.add(hit)
        st["locked"] = sorted(locked)
        st["empty"] = sorted(empty)
        self.manager.save()
        self.seat_canvas.Invalidate()
        self.manager.refresh_tv_seat_if_open()

    def _on_group_count_change(self, s, e):
        if getattr(self, "_suppress_dim", False):
            return
        n = self.cmb_gcount.SelectedIndex + 2
        gc = self._gconf()
        groups = list(gc.get("groups") or [])
        while len(groups) < n:
            groups.append({"name": f"{len(groups)+1}모둠", "score": 0, "members": []})
        groups = groups[:n]
        gc["groups"] = groups
        self.manager.save()
        self._rebuild_group_cards()
        self.manager.refresh_tv_scoreboard_if_open()

    def _on_auto_assign_groups(self, s, e):
        students = list(self.manager.data.get("picker", {}).get("students") or [])
        if not students:
            WF.MessageBox.Show(self, "학생 명부가 비어 있습니다.\n'우리 반 학생 뽑기'에서 명부를 먼저 입력해 주세요.", "모둠 점수판")
            return
        random.shuffle(students)
        groups = self._gconf().get("groups") or []
        for g in groups:
            g["members"] = []
        for idx, nm in enumerate(students):
            groups[idx % len(groups)]["members"].append(nm)
        self.manager.save()
        self._rebuild_group_cards()
        self.manager.refresh_tv_scoreboard_if_open()

    def _on_reset_scores(self, s, e):
        if WF.MessageBox.Show(self, "모든 모둠 점수를 0점으로 초기화할까요?", "점수 초기화", WF.MessageBoxButtons.YesNo) != WF.DialogResult.Yes:
            return
        for gr in (self._gconf().get("groups") or []):
            gr["score"] = 0
        self.manager.save()
        self._rebuild_group_cards()
        self.manager.refresh_tv_scoreboard_if_open()

    def _add_score(self, idx, delta):
        groups = self._gconf().get("groups") or []
        if 0 <= idx < len(groups):
            groups[idx]["score"] = int(groups[idx].get("score", 0)) + delta
            if delta > 0:
                play_roulette_tick_async()
            self.manager.save()
            self._rebuild_group_cards()
            self.manager.refresh_tv_scoreboard_if_open()

    def _rebuild_group_cards(self):
        self.grp_flow.SuspendLayout()
        self.grp_flow.Controls.Clear()
        groups = self._gconf().get("groups") or []
        for i, gr in enumerate(groups):
            fg_hex, bg_hex = GROUP_COLORS[i % len(GROUP_COLORS)]
            card = WF.Panel()
            card.Size = SD.Size(156, 178)
            card.Margin = WF.Padding(6, 6, 6, 6)
            card.BackColor = c_hex(bg_hex)
            def _make_paint(fc):
                return lambda s, e: e.Graphics.DrawRectangle(SD.Pen(c_hex(fc), 2), 0, 0, s.Width - 1, s.Height - 1)
            card.Paint += _make_paint(fg_hex)

            lbl_n = WF.Label()
            lbl_n.Text = gr.get("name", f"{i+1}모둠")
            lbl_n.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
            lbl_n.ForeColor = c_hex(fg_hex)
            lbl_n.TextAlign = SD.ContentAlignment.MiddleCenter
            lbl_n.Location = SD.Point(6, 10)
            lbl_n.Size = SD.Size(144, 24)
            card.Controls.Add(lbl_n)

            lbl_sc = WF.Label()
            lbl_sc.Text = str(int(gr.get("score", 0)))
            lbl_sc.Font = SD.Font("Malgun Gothic", 28.0, SD.FontStyle.Bold)
            lbl_sc.ForeColor = c_hex("#0F172A")
            lbl_sc.TextAlign = SD.ContentAlignment.MiddleCenter
            lbl_sc.Location = SD.Point(6, 36)
            lbl_sc.Size = SD.Size(144, 52)
            card.Controls.Add(lbl_sc)

            lbl_m = WF.Label()
            mems = gr.get("members") or []
            lbl_m.Text = ", ".join(mems) if mems else "(모둠원 미배정)"
            lbl_m.Font = SD.Font("Malgun Gothic", 7.6)
            lbl_m.ForeColor = c_hex("#64748B")
            lbl_m.TextAlign = SD.ContentAlignment.TopCenter
            lbl_m.Location = SD.Point(8, 92)
            lbl_m.Size = SD.Size(140, 38)
            card.Controls.Add(lbl_m)

            b_m1 = make_flat_button("-1", "#F1F5F9", "#475569", (42, 30), 9.0, True, "#CBD5E1")
            b_m1.Location = SD.Point(10, 136)
            b_m1.Click += (lambda s, e, ix=i: self._add_score(ix, -1))
            card.Controls.Add(b_m1)

            b_p1 = make_flat_button("+1", fg_hex, "#FFFFFF", (44, 30), 9.0, True)
            b_p1.Location = SD.Point(56, 136)
            b_p1.Click += (lambda s, e, ix=i: self._add_score(ix, 1))
            card.Controls.Add(b_p1)

            b_p5 = make_flat_button("+5", "#0F172A", "#FFFFFF", (42, 30), 9.0, True)
            b_p5.Location = SD.Point(104, 136)
            b_p5.Click += (lambda s, e, ix=i: self._add_score(ix, 5))
            card.Controls.Add(b_p5)

            self.grp_flow.Controls.Add(card)
        self.grp_flow.ResumeLayout()


# ═══════════════════════════════════════════════════════════════════════════════
# 8. 알림장 원클릭 생성기 (NoticeGeneratorForm + TvNoticeForm)
# ═══════════════════════════════════════════════════════════════════════════════
DEFAULT_NOTICE_CHIPS = [
    "실내화 챙기기", "체육복 착용", "물통 지참", "가정통신문 배부",
    "독서록 제출", "우산 챙기기", "수행평가 안내", "학부모 확인서",
]


class TvNoticeForm(WF.Form):
    def __init__(self):
        super().__init__()
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.BackColor = c_hex("#14532D")
        self.TopMost = True
        self.Text = "오늘의 알림장 (TV)"

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "오늘의 알림장"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 26.0, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#FEF08A")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(40, 28)
        self.Controls.Add(self.lbl_title)

        self.lbl_body = WF.Label()
        self.lbl_body.Font = SD.Font("Malgun Gothic", 22.0, SD.FontStyle.Bold)
        self.lbl_body.ForeColor = SD.Color.White
        self.lbl_body.Location = SD.Point(44, 96)
        self.Controls.Add(self.lbl_body)

        btn_close = make_flat_button("닫기", "#166534", "#FFFFFF", (66, 30), 9.0, True)
        btn_close.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_close.Click += lambda s, e: self.Hide()
        self.btn_close = btn_close
        self.Controls.Add(btn_close)
        self.KeyDown += lambda s, e: self.Hide() if e.KeyCode == WF.Keys.Escape else None
        self.DoubleClick += lambda s, e: self.Hide()

    def show_notice(self, title, body):
        scr, _, _ = pick_tv_screen()
        wa = scr.WorkingArea
        self.Location = SD.Point(wa.Left, wa.Top)
        self.Size = SD.Size(wa.Width, wa.Height)
        self.lbl_title.Text = title
        self.lbl_body.Text = body
        self.lbl_body.Size = SD.Size(wa.Width - 88, wa.Height - 130)
        self.btn_close.Location = SD.Point(wa.Width - 86, 26)
        self.Show()
        self.BringToFront()


class NoticeGeneratorForm(WF.Form):
    """NEIS 시간표 + 학사일정 D-Day + 준비물 상용구 칩을 결합한 알림장 원클릭 생성기."""

    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self._selected_chips = set()

        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.CenterScreen
        self.Size = SD.Size(600, 480)
        self.BackColor = c_hex("#FFFFFF")
        self.TopMost = True
        self.Text = "알림장 원클릭 생성기"

        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Size = SD.Size(598, 42)
        hdr.BackColor = c_hex("#0D9488")
        lbl = WF.Label()
        lbl.Text = "알림장 원클릭 생성기"
        lbl.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        lbl.ForeColor = SD.Color.White
        lbl.AutoSize = True
        lbl.Location = SD.Point(14, 11)
        hdr.Controls.Add(lbl)
        btn_x = make_flat_button("닫기", "#0F766E", "#FFFFFF", (52, 26), 8.5, True)
        btn_x.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_x.Location = SD.Point(hdr.Width - 62, 8)
        btn_x.Click += lambda s, e: self.Hide()
        hdr.Controls.Add(btn_x)
        attach_magnetic_drag(self, [hdr, lbl])
        self.Controls.Add(hdr)

        top_bar = WF.Panel()
        top_bar.Dock = WF.DockStyle.Top
        top_bar.Size = SD.Size(598, 44)
        top_bar.BackColor = c_hex("#F8FAFC")

        ld = WF.Label(); ld.Text = "대상 날짜:"; ld.AutoSize = True; ld.Location = SD.Point(12, 13); ld.Font = SD.Font("Malgun Gothic", 8.8)
        top_bar.Controls.Add(ld)
        self.dtp = WF.DateTimePicker()
        self.dtp.Format = WF.DateTimePickerFormat.Short
        self.dtp.Location = SD.Point(76, 10)
        self.dtp.Size = SD.Size(112, 24)
        tmr = datetime.date.today() + datetime.timedelta(days=1)
        if tmr.weekday() == 5:
            tmr += datetime.timedelta(days=2)
        elif tmr.weekday() == 6:
            tmr += datetime.timedelta(days=1)
        from System import DateTime as SysDT
        self.dtp.Value = SysDT(tmr.year, tmr.month, tmr.day)
        top_bar.Controls.Add(self.dtp)

        btn_auto = make_flat_button("자동 완성", "#0D9488", "#FFFFFF", (84, 28), 8.8, True)
        btn_auto.Location = SD.Point(198, 8)
        btn_auto.Click += lambda s, e: self.generate_notice()
        top_bar.Controls.Add(btn_auto)

        btn_add_chip = make_flat_button("+ 칩 추가", "#F1F5F9", "#334155", (74, 28), 8.4, False, "#CBD5E1")
        btn_add_chip.Location = SD.Point(290, 8)
        btn_add_chip.Click += self._on_add_chip
        top_bar.Controls.Add(btn_add_chip)

        self.lbl_status = WF.Label()
        self.lbl_status.Text = ""
        self.lbl_status.Font = SD.Font("Malgun Gothic", 8.3)
        self.lbl_status.ForeColor = c_hex("#0F766E")
        self.lbl_status.TextAlign = SD.ContentAlignment.MiddleRight
        self.lbl_status.Location = SD.Point(374, 12)
        self.lbl_status.Size = SD.Size(212, 20)
        top_bar.Controls.Add(self.lbl_status)
        self.Controls.Add(top_bar)

        self.chip_flow = WF.FlowLayoutPanel()
        self.chip_flow.Dock = WF.DockStyle.Top
        self.chip_flow.Size = SD.Size(598, 68)
        self.chip_flow.Padding = WF.Padding(10, 6, 10, 6)
        self.chip_flow.BackColor = c_hex("#FFFFFF")
        self.Controls.Add(self.chip_flow)

        self.tb = WF.TextBox()
        self.tb.Multiline = True
        self.tb.ScrollBars = WF.ScrollBars.Vertical
        self.tb.Font = SD.Font("Malgun Gothic", 10.5)
        self.tb.Dock = WF.DockStyle.Fill
        self.tb.BackColor = c_hex("#FFFBEB")
        self.tb.ForeColor = c_hex("#0F172A")
        self.tb.BorderStyle = WF.BorderStyle.FixedSingle
        self.Controls.Add(self.tb)

        bot = WF.Panel()
        bot.Dock = WF.DockStyle.Bottom
        bot.Size = SD.Size(598, 48)
        bot.BackColor = c_hex("#F8FAFC")

        btn_copy = make_flat_button("알림장 복사", "#0D9488", "#FFFFFF", (102, 32), 9.0, True)
        btn_copy.Location = SD.Point(14, 8)
        btn_copy.Click += self._on_copy
        bot.Controls.Add(btn_copy)

        btn_qr = make_flat_button("QR로 띄우기", "#0F766E", "#FFFFFF", (102, 32), 9.0, True)
        btn_qr.Location = SD.Point(124, 8)
        btn_qr.Click += self._on_qr
        bot.Controls.Add(btn_qr)

        btn_tv = make_flat_button("크게 띄우기", "#14532D", "#FFFFFF", (102, 32), 9.0, True)
        btn_tv.Location = SD.Point(234, 8)
        btn_tv.Click += lambda s, e: self.manager.show_tv_notice(
            f"{self.dtp.Value.Month}월 {self.dtp.Value.Day}일 알림장", self.tb.Text
        )
        bot.Controls.Add(btn_tv)

        btn_sb = make_flat_button("알림장 웹 보내기", "#D97706", "#FFFFFF", (128, 32), 9.0, True)
        btn_sb.Location = SD.Point(344, 8)
        btn_sb.Click += self._on_send_schoolbell
        bot.Controls.Add(btn_sb)
        self.Controls.Add(bot)

        self.tb.BringToFront()
        self.Paint += lambda s, e: e.Graphics.DrawRectangle(SD.Pen(c_hex("#5EEAD4"), 1), 0, 0, self.Width - 1, self.Height - 1)
        self.KeyDown += lambda s, e: self.Hide() if e.KeyCode == WF.Keys.Escape else None
        self.Load += lambda s, e: apply_rounded_corners(self.Handle)
        self._rebuild_chips()
        self.generate_notice()

    def _on_send_schoolbell(self, s, e):
        txt = (self.tb.Text or "").strip()
        if not txt:
            return
        try:
            WF.Clipboard.SetText(txt)
        except Exception:
            pass
        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        title_str = lines[0] if lines else f"{self.dtp.Value.Month}월 {self.dtp.Value.Day}일 알림장"
        body_str = "\n".join(lines[1:]).strip() if len(lines) > 1 else txt
        self.manager.open_schoolbell_sender(title_str, body_str, txt)

    def _chips(self):
        cfg = self.manager.data.setdefault("notice", {"chips": list(DEFAULT_NOTICE_CHIPS)})
        return cfg.setdefault("chips", list(DEFAULT_NOTICE_CHIPS))

    def _rebuild_chips(self):
        self.chip_flow.Controls.Clear()
        for ch in self._chips():
            sel = ch in self._selected_chips
            b = make_flat_button(
                ch, "#0D9488" if sel else "#F1F5F9",
                "#FFFFFF" if sel else "#334155",
                (max(72, len(ch) * 12 + 18), 26), 8.2, sel,
                "#0F766E" if sel else "#CBD5E1",
            )
            b.Margin = WF.Padding(3, 3, 3, 3)
            b.Click += (lambda s, e, c=ch: self._toggle_chip(c))
            self.chip_flow.Controls.Add(b)

    def _toggle_chip(self, ch):
        if ch in self._selected_chips:
            self._selected_chips.discard(ch)
        else:
            self._selected_chips.add(ch)
        self._rebuild_chips()
        self.generate_notice()

    def _on_add_chip(self, s, e):
        dlg = WF.Form()
        dlg.Text = "준비물/안내 칩 추가"
        dlg.Size = SD.Size(320, 130)
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.MaximizeBox = False; dlg.MinimizeBox = False
        tb = WF.TextBox(); tb.Location = SD.Point(14, 16); tb.Size = SD.Size(276, 26)
        dlg.Controls.Add(tb)
        ok = WF.Button(); ok.Text = "추가"; ok.DialogResult = WF.DialogResult.OK; ok.Location = SD.Point(214, 52)
        dlg.AcceptButton = ok; dlg.Controls.Add(ok)
        if dlg.ShowDialog(self) == WF.DialogResult.OK and tb.Text.strip():
            txt = tb.Text.strip()
            chips = self._chips()
            if txt not in chips:
                chips.append(txt)
                self._selected_chips.add(txt)
                self.manager.save()
                self._rebuild_chips()
                self.generate_notice()
        dlg.Dispose()

    def generate_notice(self):
        v = self.dtp.Value
        target_d = datetime.date(v.Year, v.Month, v.Day)
        wd = target_d.weekday()
        wd_txt = WEEKDAY_NAMES[wd] if wd < 5 else ("토" if wd == 5 else "일")
        lines = [f"[{target_d.month}월 {target_d.day}일({wd_txt}) 알림장]"]
        num = 1
        if wd < 5:
            grid = self.manager.data.get("timetable", {}).get("grid", {}).get(str(wd), {})
            ordered = [f"{p}교시 {grid[str(p)]}" for p in range(1, 8) if grid.get(str(p))]
            if ordered:
                lines.append(f"{num}. 시간표: " + ", ".join(ordered))
                num += 1
        upcoming = []
        for it in self.manager.data.get("ddays", []):
            try:
                y, m, d = map(int, it["date"].split("-"))
                diff = (datetime.date(y, m, d) - target_d).days
                if 0 <= diff <= 7:
                    tag = "당일" if diff == 0 else f"D-{diff}"
                    upcoming.append(f"{it['title']}({tag})")
            except Exception:
                continue
        if upcoming:
            lines.append(f"{num}. 학사일정: " + ", ".join(upcoming[:3]))
            num += 1
        for ch in self._chips():
            if ch in self._selected_chips:
                lines.append(f"{num}. {ch}")
                num += 1
        if num == 1:
            lines.append("1. 안전하고 즐거운 하루 보내기")
        self.tb.Text = "\r\n".join(lines)
        self.lbl_status.Text = "자동 생성 완료"

    def _on_copy(self, s, e):
        try:
            WF.Clipboard.SetText(self.tb.Text)
            self.lbl_status.Text = "클립보드 복사 완료!"
        except Exception:
            self.lbl_status.Text = "복사 실패"

    def _on_qr(self, s, e):
        try:
            import subprocess, sys, tempfile
            tf = os.path.join(tempfile.gettempdir(), "ssaemdesk_notice_qr.txt")
            with open(tf, "w", encoding="utf-8") as f:
                f.write(self.tb.Text)
            if getattr(sys, "frozen", False):
                cmd = [sys.executable, "--qrmaker", "--text-file", tf]
            else:
                gw = os.path.join(os.path.dirname(os.path.abspath(__file__)), "google_widget.py")
                pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
                if not os.path.exists(pyw):
                    pyw = sys.executable
                cmd = [pyw, gw, "--qrmaker", "--text-file", tf]
            subprocess.Popen(cmd, cwd=os.path.dirname(os.path.abspath(__file__)))
            self.lbl_status.Text = "QR 창 열기 완료"
        except Exception:
            self.lbl_status.Text = "QR 실행 실패"


# ═══════════════════════════════════════════════════════════════════════════════
# 매니저
# ═══════════════════════════════════════════════════════════════════════════════
class ClassroomToolsManager:
    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self.data_path = os.path.join(data_dir, "classroom_tools.json")
        self.data = self._load()
        self.sync_annual_timetable_to_today(save_if_changed=not getattr(app, "test_mode", False))

        self.timer_form = None
        self.timetable_form = None
        self.tv_timetable_form = None
        self.snippets_form = None
        self.picker_form = None
        self.seat_form = None
        self.tv_seat_form = None
        self.tv_scoreboard_form = None
        self.notice_form = None
        self.tv_notice_form = None
        self.toast_form = None
        self.toast_tv_form = None
        self._capture_overlay = None
        self._last_alerted_key = None
        self._alerted_keys = set()
        self._stop_flag = False

        # 수업/쉬는시간 은은한 알림 감시 스레드
        if not getattr(app, "test_mode", False):
            threading.Thread(target=self._period_alert_loop, daemon=True).start()

    def sync_annual_timetable_to_today(self, save_if_changed=True):
        """저장된 이지에듀 연간시간표가 있으면 오늘(이번 주)에 해당하는 주차로 자동 동기화합니다."""
        if not ezedu_sync:
            return False
        tt = self.data.get("timetable") or {}
        weeks = tt.get("annual_weeks") or []
        if not weeks or not tt.get("annual_auto_week", True):
            return False
        idx = ezedu_sync.pick_annual_week_index(weeks)
        if not (0 <= idx < len(weeks)):
            return False
        if int(tt.get("annual_week_idx", -1)) == idx and any((tt.get("grid") or {}).values()):
            return False
        wk = weeks[idx]
        tt["annual_week_idx"] = idx
        tt["grid"] = {str(d): dict(wk.get("grid", {}).get(str(d), {})) for d in range(5)}
        if save_if_changed:
            self.save()
        return True

    def _default_data(self):
        return {
            "timetable": {
                "grade": 3,
                "class_nm": 1,
                "alert_3min": True,
                "alert_lead_min": 3,
                "alert_break": True,
                "period_times": [dict(x) for x in DEFAULT_PERIOD_TIMES],
                "grid": {str(d): {} for d in range(5)},
            },
            "ddays": [],
            "snippets": [dict(x) for x in DEFAULT_SNIPPETS],
            "picker": {
                "students": [],
                "picked": [],
                "no_repeat": True,
            },
            "seats": {
                "rows": 4,
                "cols": 5,
                "board_top": True,
                "assignments": {},
                "locked": [],
                "empty": [],
            },
            "scoreboard": {
                "groups": [
                    {"name": f"{i+1}모둠", "score": 0, "members": []} for i in range(4)
                ],
            },
            "notice": {
                "chips": list(DEFAULT_NOTICE_CHIPS),
            },
            "ezedu": {
                "ics_url": "",
                "progress": [],
                "hours": [],
            },
            "doc_templates_v1": True,
        }

    def _load(self):
        d = self._default_data()
        try:
            if os.path.exists(self.data_path):
                with open(self.data_path, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    if isinstance(raw.get("timetable"), dict):
                        d["timetable"].update(raw["timetable"])
                    if isinstance(raw.get("ddays"), list):
                        d["ddays"] = raw["ddays"]
                    if isinstance(raw.get("snippets"), list) and raw["snippets"]:
                        d["snippets"] = raw["snippets"]
                    if isinstance(raw.get("picker"), dict):
                        d["picker"].update(raw["picker"])
                    if isinstance(raw.get("seats"), dict):
                        d["seats"].update(raw["seats"])
                    if isinstance(raw.get("scoreboard"), dict):
                        d["scoreboard"].update(raw["scoreboard"])
                    if isinstance(raw.get("notice"), dict):
                        d["notice"].update(raw["notice"])
                    if isinstance(raw.get("ezedu"), dict):
                        d["ezedu"].update(raw["ezedu"])
                    if not raw.get("doc_templates_v1"):
                        existing_ids = {x.get("id") for x in d["snippets"]}
                        to_add = [dict(x) for x in OFFICIAL_DOC_SNIPPETS if x["id"] not in existing_ids]
                        if to_add:
                            d["snippets"] = to_add + d["snippets"]
                        d["doc_templates_v1"] = True
        except Exception:
            pass
        return d

    def save(self):
        if getattr(self.app, "test_mode", False):
            return
        try:
            os.makedirs(self.data_dir, exist_ok=True)
            with open(self.data_path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
            if getattr(self.app, "cloud_sync", None):
                self.app.cloud_sync.notify_local_change()
        except Exception:
            pass

    def get_next_progress_for_subject(self, subject):
        """교과명에 해당하는 다음 미완료 진도(단원·차시·학습주제) 1줄 요약을 반환합니다."""
        s = (subject or "").strip()
        if not s:
            return ""
        prog = self.data.get("ezedu", {}).get("progress") or []
        for it in prog:
            if it.get("done"):
                continue
            ps = (it.get("subject") or "").strip()
            if ps and (ps == s or ps in s or s in ps):
                parts = [p for p in (it.get("unit", ""), it.get("chasi", ""), it.get("topic", "")) if p]
                txt = " · ".join(parts)
                return txt if len(txt) <= 28 else txt[:27] + "…"
        return ""

    # ── 현재/다음 교시 계산 ──
    def get_current_period_status(self):
        now = datetime.datetime.now()
        wd = now.weekday()
        if wd > 4:
            return "주말입니다 · 즐거운 휴식 되세요!", "평일(월~금)에 현재 교시가 자동 표시됩니다.", wd, None

        tt = self.data["timetable"]
        grid = tt.get("grid", {}).get(str(wd), {})
        times = tt.get("period_times", DEFAULT_PERIOD_TIMES)
        cur_min = now.hour * 60 + now.minute

        def _to_min(hhmm):
            try:
                h, m = map(int, hhmm.split(":"))
                return h * 60 + m
            except Exception:
                return -1

        parsed = []
        for pt in times:
            s_m, e_m = _to_min(pt["start"]), _to_min(pt["end"])
            if s_m >= 0 and e_m >= 0:
                parsed.append((pt["period"], s_m, e_m, pt["start"], pt["end"]))

        for idx, (p, s_m, e_m, s_str, e_str) in enumerate(parsed):
            subj = grid.get(str(p), "") or f"{p}교시"
            if s_m <= cur_min < e_m:
                nxt_txt = ""
                if idx + 1 < len(parsed):
                    np = parsed[idx + 1][0]
                    ns = grid.get(str(np), "") or f"{np}교시"
                    nxt_txt = f"  ·  다음: {np}교시 {ns}"
                rem = e_m - cur_min
                return f"지금 {p}교시 {subj}{nxt_txt}", f"{s_str}~{e_str} (종료까지 {rem}분)", wd, p
            if cur_min < s_m:
                diff = s_m - cur_min
                return f"쉬는 시간  ·  다음 {p}교시 {subj}", f"{s_str} 시작 ({diff}분 전)", wd, None

        return "오늘 정규 수업이 끝났습니다!", f"{WEEKDAY_NAMES[wd]}요일 방과 후 시간입니다.", wd, None

    def get_next_dday_text(self):
        today = datetime.date.today()
        best = None
        for it in self.data.get("ddays", []):
            try:
                y, m, d = map(int, it["date"].split("-"))
                diff = (datetime.date(y, m, d) - today).days
                if diff >= 0 and (best is None or diff < best[0]):
                    best = (diff, it["title"])
            except Exception:
                continue
        if not best:
            return "다가오는 D-Day 없음"
        diff, title = best
        short_t = title if len(title) <= 9 else title[:8] + "…"
        tag = "D-Day" if diff == 0 else f"D-{diff}"
        return f"{tag}  {short_t}"

    def _period_alert_loop(self):
        while not self._stop_flag:
            try:
                time.sleep(15)
                tt = self.data.get("timetable", {})
                if not tt.get("alert_3min", True):
                    continue
                now = datetime.datetime.now()
                wd = now.weekday()
                if wd > 4:
                    continue
                today_tag = now.strftime("%Y%m%d")
                cur_min = now.hour * 60 + now.minute
                lead = int(tt.get("alert_lead_min", 3) or 3)
                alert_break = bool(tt.get("alert_break", True))
                grid = tt.get("grid", {}).get(str(wd), {})
                parsed = []
                for pt in tt.get("period_times", DEFAULT_PERIOD_TIMES):
                    try:
                        sh, sm = map(int, pt["start"].split(":"))
                        eh, em = map(int, pt["end"].split(":"))
                        parsed.append((pt["period"], sh * 60 + sm, eh * 60 + em, pt["start"], pt["end"]))
                    except Exception:
                        continue
                for idx, (p, s_m, e_m, s_str, e_str) in enumerate(parsed):
                    subj = (grid.get(str(p), "") or "").strip()
                    if subj and s_m - cur_min == lead:
                        akey = f"{today_tag}_pre_{p}"
                        if akey not in self._alerted_keys:
                            self._alerted_keys.add(akey)
                            self._show_bell_toast(
                                f"{lead}분 후 {p}교시 시작 ({s_str})",
                                f"다음 수업: [{subj}]",
                                accent="#10B981",
                                chime=True,
                            )
                    if alert_break and subj and cur_min == e_m and idx + 1 < len(parsed):
                        np, ns_m, _, ns_str, _ = parsed[idx + 1]
                        nsubj = (grid.get(str(np), "") or "").strip()
                        if not nsubj:
                            continue
                        gap = ns_m - e_m
                        bkey = f"{today_tag}_brk_{p}"
                        if bkey not in self._alerted_keys:
                            self._alerted_keys.add(bkey)
                            if gap >= 30:
                                self._show_bell_toast(
                                    f"즐거운 점심시간! ({e_str}~{ns_str})",
                                    f"다음: {np}교시 [{nsubj}]",
                                    accent="#F59E0B",
                                    chime=False,
                                )
                            else:
                                self._show_bell_toast(
                                    f"{p}교시 끝 · {gap}분 쉬는시간",
                                    f"다음: {np}교시 [{nsubj}] ({ns_str})",
                                    accent="#3B82F6",
                                    chime=False,
                                )
            except Exception:
                pass

    def _dismiss_all_toasts(self):
        for tf in (self.toast_form, self.toast_tv_form):
            try:
                if tf is not None and not tf.IsDisposed and tf.Visible:
                    tf._start_fade_out()
            except Exception:
                pass

    def _show_bell_toast(self, title, body, accent="#10B981", chime=True):
        if chime:
            tt_cfg = self.data.get("timetable", {})
            play_chime_async(
                tt_cfg.get("bell_sound", "orgel"),
                tt_cfg.get("bell_custom_path", ""),
            )
        def _ui():
            try:
                if self.toast_form is None or self.toast_form.IsDisposed:
                    self.toast_form = ClassBellToastForm(on_dismiss=self._dismiss_all_toasts)
                pri = WF.Screen.PrimaryScreen
                self.toast_form.show_toast(title, body, accent=accent, screen=pri)

                tt = self.data.get("timetable", {})
                if tt.get("toast_on_tv", True):
                    tv_scr, _, total = pick_tv_screen(tt.get("tv_monitor_index"))
                    if total >= 2 and tv_scr is not None and tv_scr.DeviceName != pri.DeviceName:
                        if self.toast_tv_form is None or self.toast_tv_form.IsDisposed:
                            self.toast_tv_form = ClassBellToastForm(on_dismiss=self._dismiss_all_toasts)
                        self.toast_tv_form.show_toast(title, body, accent=accent, screen=tv_scr)
            except Exception:
                pass
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_ui)

    def _show_period_alert(self, period, subj, start_str):
        self._show_bell_toast(
            f"수업 3분 전 ({start_str})",
            f"곧 {period}교시 [{subj}] 수업이 시작됩니다!",
            accent="#10B981",
            chime=True,
        )

    # ── 토글 / 상태 조회 ──
    def toggle_timer(self):
        def _do():
            if self.timer_form is None or self.timer_form.IsDisposed:
                self.timer_form = VisualTimerForm(self)
                self.timer_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.timer_form.Visible:
                self.timer_form.Hide()
            else:
                self.timer_form.Show()
                self.timer_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def toggle_timetable(self):
        def _do():
            if self.timetable_form is None or self.timetable_form.IsDisposed:
                self.timetable_form = TimetableDdayForm(self)
                self.timetable_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.timetable_form.Visible:
                self.timetable_form.Hide()
            else:
                self.sync_annual_timetable_to_today(save_if_changed=True)
                self.timetable_form.refresh_all()
                self.timetable_form.Show()
                self.timetable_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def is_tv_open(self):
        return bool(self.tv_timetable_form and not self.tv_timetable_form.IsDisposed and self.tv_timetable_form.Visible)

    def refresh_tv_if_open(self):
        if self.is_tv_open():
            try:
                self.tv_timetable_form.refresh_content()
            except Exception:
                pass

    def toggle_tv_timetable(self):
        def _do():
            if self.tv_timetable_form is None or self.tv_timetable_form.IsDisposed:
                self.tv_timetable_form = TvTimetableForm(self)
                self.tv_timetable_form.VisibleChanged += lambda s, e: (
                    self.timetable_form.update_tv_button_state()
                    if self.timetable_form and not self.timetable_form.IsDisposed else None
                )
            if self.tv_timetable_form.Visible:
                self.tv_timetable_form.Hide()
            else:
                self.tv_timetable_form.place_on_tv_monitor()
                self.tv_timetable_form.refresh_content()
                self.tv_timetable_form.Show()
            if self.timetable_form and not self.timetable_form.IsDisposed:
                self.timetable_form.update_tv_button_state()
        self.app.dock.ui(_do)

    def toggle_snippets(self):
        def _do():
            if self.snippets_form is None or self.snippets_form.IsDisposed:
                self.snippets_form = SnippetsForm(self)
                self.snippets_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.snippets_form.Visible:
                self.snippets_form.Hide()
            else:
                self.snippets_form.refresh_list()
                self.snippets_form.Show()
                self.snippets_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def toggle_picker(self):
        def _do():
            if self.picker_form is None or self.picker_form.IsDisposed:
                self.picker_form = RandomPickerForm(self)
                self.picker_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.picker_form.Visible:
                self.picker_form.Hide()
            else:
                self.picker_form.refresh_state()
                self.picker_form.Show()
                self.picker_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def start_capture_to_panseo(self):
        def _do():
            try:
                ov = ScreenCaptureOverlay()
                self._capture_overlay = ov
                ov.Show()
                ov.BringToFront()
                ov.Activate()
            except Exception:
                pass
        self.app.dock.ui(_do)

    def toggle_seat(self):
        def _do():
            if self.seat_form is None or self.seat_form.IsDisposed:
                self.seat_form = SeatScoreboardForm(self)
                self.seat_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.seat_form.Visible:
                self.seat_form.Hide()
            else:
                self.seat_form.refresh_state()
                self.seat_form.Show()
                self.seat_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def toggle_tv_seat(self):
        def _do():
            if self.tv_seat_form is None or self.tv_seat_form.IsDisposed:
                self.tv_seat_form = TvSeatForm(self)
            if self.tv_seat_form.Visible:
                self.tv_seat_form.Hide()
            else:
                self.tv_seat_form.place_on_tv()
                self.tv_seat_form.Show()
                self.tv_seat_form.BringToFront()
        self.app.dock.ui(_do)

    def refresh_tv_seat_if_open(self):
        if self.tv_seat_form and not self.tv_seat_form.IsDisposed and self.tv_seat_form.Visible:
            self.tv_seat_form.Invalidate()

    def toggle_tv_scoreboard(self):
        def _do():
            if self.tv_scoreboard_form is None or self.tv_scoreboard_form.IsDisposed:
                self.tv_scoreboard_form = TvScoreboardForm(self)
            if self.tv_scoreboard_form.Visible:
                self.tv_scoreboard_form.Hide()
            else:
                self.tv_scoreboard_form.place_on_tv()
                self.tv_scoreboard_form.Show()
                self.tv_scoreboard_form.BringToFront()
        self.app.dock.ui(_do)

    def refresh_tv_scoreboard_if_open(self):
        if self.tv_scoreboard_form and not self.tv_scoreboard_form.IsDisposed and self.tv_scoreboard_form.Visible:
            self.tv_scoreboard_form.Invalidate()

    def toggle_notice(self):
        def _do():
            if self.notice_form is None or self.notice_form.IsDisposed:
                self.notice_form = NoticeGeneratorForm(self)
                self.notice_form.VisibleChanged += lambda s, e: self._notify_dock()
            if self.notice_form.Visible:
                self.notice_form.Hide()
            else:
                self.notice_form.generate_notice()
                self.notice_form.Show()
                self.notice_form.BringToFront()
            self._notify_dock()
        self.app.dock.ui(_do)

    def open_schoolbell_sender(self, title_str, body_str, full_text):
        """학교종이 PC 웹(로그인 유지 내장 WebView2)을 열고 알림장 제목·본문 자동 채우기 도우미 바를 띄웁니다."""
        try:
            import webview
        except Exception:
            import webbrowser
            webbrowser.open("https://www.schoolbell-e.com")
            return

        ncfg = self.data.setdefault("notice", {})
        url = (ncfg.get("schoolbell_url") or "").strip() or "https://www.schoolbell-e.com"
        mgr = self

        class SchoolbellApi:
            def save_default_url(self, cur_url):
                u = (cur_url or "").strip()
                if u.startswith("http"):
                    mgr.data.setdefault("notice", {})["schoolbell_url"] = u
                    mgr.save()
                    return True
                return False

            def copy_full(self):
                def _cp():
                    try:
                        WF.Clipboard.SetText(full_text)
                    except Exception:
                        pass
                if hasattr(mgr.app, "dock") and mgr.app.dock:
                    mgr.app.dock.ui(_cp)
                return True

        js_title = json.dumps(title_str, ensure_ascii=False)
        js_body = json.dumps(body_str, ensure_ascii=False)
        js_full = json.dumps(full_text, ensure_ascii=False)
        helper_js = f"""
(() => {{
  const TITLE = {js_title};
  const BODY = {js_body};
  const FULL = {js_full};

  function setNativeVal(el, val) {{
    if (!el) return false;
    el.focus();
    if (el.isContentEditable) {{
      el.innerText = val;
      el.dispatchEvent(new Event('input', {{ bubbles: true }}));
      return true;
    }}
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
    if (setter) setter.call(el, val);
    else el.value = val;
    el.dispatchEvent(new Event('input', {{ bubbles: true }}));
    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
    return true;
  }}

  function autoFill() {{
    const docs = [document];
    document.querySelectorAll('iframe').forEach(fr => {{
      try {{ if (fr.contentDocument) docs.push(fr.contentDocument); }} catch (e) {{}}
    }});
    let filledT = false, filledB = false;
    for (const d of docs) {{
      const inputs = Array.from(d.querySelectorAll('input[type="text"], input:not([type])'))
        .filter(el => el.offsetParent !== null && !el.closest('#ssaemdesk-sb-bar') && el.offsetWidth > 120);
      if (!filledT && inputs.length > 0) {{
        const titleEl = inputs.find(el => /제목|title/i.test((el.placeholder || '') + (el.name || '') + (el.id || ''))) || inputs[0];
        filledT = setNativeVal(titleEl, TITLE);
      }}
      const areas = Array.from(d.querySelectorAll('textarea, [contenteditable="true"], .ql-editor, .ProseMirror, .se-content'))
        .filter(el => el.offsetParent !== null && !el.closest('#ssaemdesk-sb-bar'));
      if (!filledB && areas.length > 0) {{
        filledB = setNativeVal(areas[0], filledT ? BODY : FULL);
      }}
    }}
    const st = document.getElementById('ssaemdesk-sb-st');
    if (st) {{
      st.textContent = (filledT || filledB)
        ? '✓ 알림장 자동 입력 완료! 확인 후 [등록]을 누르세요.'
        : '글쓰기 화면으로 이동한 뒤 다시 눌러주세요 (Ctrl+V도 가능)';
    }}
  }}

  function ensureBar() {{
    if (document.getElementById('ssaemdesk-sb-bar')) return;
    const bar = document.createElement('div');
    bar.id = 'ssaemdesk-sb-bar';
    bar.style.cssText = 'position:fixed;top:0;left:0;right:0;height:42px;z-index:2147483647;background:linear-gradient(90deg,#0F766E,#0284C7);color:#fff;display:flex;align-items:center;gap:8px;padding:0 12px;font:13px "Malgun Gothic",sans-serif;box-shadow:0 2px 8px rgba(0,0,0,0.22);';
    bar.innerHTML = `
      <strong style="margin-right:2px;">알림장 전송</strong>
      <select id="sd-sb-site" style="background:#fff;color:#0F172A;border:0;border-radius:6px;padding:4px 6px;font:12px 'Malgun Gothic',sans-serif;cursor:pointer;">
        <option value="">플랫폼 이동...</option>
        <option value="https://www.schoolbell-e.com">학교종이</option>
        <option value="https://www.classting.com">클래스팅</option>
        <option value="https://www.hiclass.net">하이클래스</option>
        <option value="https://school.iamservice.net">아이엠스쿨</option>
      </select>
      <button id="sd-sb-fill" style="background:#FACC15;color:#0F172A;border:0;border-radius:6px;padding:5px 10px;font-weight:bold;cursor:pointer;">제목·본문 자동 채우기</button>
      <button id="sd-sb-pin" style="background:rgba(255,255,255,0.2);color:#fff;border:1px solid rgba(255,255,255,0.35);border-radius:6px;padding:5px 9px;cursor:pointer;">기본 주소로 기억</button>
      <button id="sd-sb-copy" style="background:rgba(255,255,255,0.16);color:#fff;border:1px solid rgba(255,255,255,0.3);border-radius:6px;padding:5px 9px;cursor:pointer;">다시 복사</button>
      <span id="ssaemdesk-sb-st" style="margin-left:auto;font-size:12px;opacity:0.95;">클립보드 복사 완료 (Ctrl+V 가능)</span>
    `;
    document.body.style.paddingTop = '42px';
    document.body.appendChild(bar);
    document.getElementById('sd-sb-site').onchange = (ev) => {{
      if (ev.target.value) location.href = ev.target.value;
    }};
    document.getElementById('sd-sb-fill').onclick = autoFill;
    document.getElementById('sd-sb-copy').onclick = () => {{
      if (window.pywebview?.api?.copy_full) window.pywebview.api.copy_full();
      const st = document.getElementById('ssaemdesk-sb-st');
      if (st) st.textContent = '✓ 클립보드에 다시 복사했습니다!';
    }};
    document.getElementById('sd-sb-pin').onclick = async () => {{
      if (window.pywebview?.api?.save_default_url) {{
        await window.pywebview.api.save_default_url(location.href);
        const st = document.getElementById('ssaemdesk-sb-st');
        if (st) st.textContent = '✓ 이 화면을 기본 주소로 저장했습니다!';
      }}
    }};
  }}
  ensureBar();
  if (!window.__sdSbInterval) {{
    window.__sdSbInterval = setInterval(ensureBar, 1500);
  }}
}})();
"""
        try:
            wa = WF.Screen.PrimaryScreen.WorkingArea
            w = min(1180, max(860, int(wa.Width * 0.78)))
            h = min(860, max(640, int(wa.Height * 0.86)))
            win = webview.create_window(
                "알림장 웹 보내기 — 쌤 데스크",
                url=url,
                js_api=SchoolbellApi(),
                x=wa.Left + (wa.Width - w) // 2,
                y=wa.Top + (wa.Height - h) // 2,
                width=w,
                height=h,
                on_top=False,
            )

            def _inject():
                for delay in (0.4, 1.4):
                    time.sleep(delay)
                    try:
                        win.evaluate_js(helper_js)
                    except Exception:
                        break

            win.events.loaded += lambda: threading.Thread(target=_inject, daemon=True).start()
        except Exception:
            import webbrowser
            webbrowser.open(url)

    def show_tv_notice(self, title, body):
        def _do():
            if self.tv_notice_form is None or self.tv_notice_form.IsDisposed:
                self.tv_notice_form = TvNoticeForm()
            self.tv_notice_form.show_notice(title, body)
        self.app.dock.ui(_do)

    def is_active(self, key):
        try:
            if key == "timer":
                return bool(self.timer_form and not self.timer_form.IsDisposed and self.timer_form.Visible)
            if key == "timetable":
                return bool(self.timetable_form and not self.timetable_form.IsDisposed and self.timetable_form.Visible)
            if key == "snippets":
                return bool(self.snippets_form and not self.snippets_form.IsDisposed and self.snippets_form.Visible)
            if key == "picker":
                return bool(self.picker_form and not self.picker_form.IsDisposed and self.picker_form.Visible)
            if key == "seat":
                return bool(self.seat_form and not self.seat_form.IsDisposed and self.seat_form.Visible)
            if key == "notice":
                return bool(self.notice_form and not self.notice_form.IsDisposed and self.notice_form.Visible)
        except Exception:
            pass
        return False

    def hide_non_class_tools(self):
        """수업 모드 진입 시 개인/업무 도구(상용구) 숨김."""
        def _do():
            if self.snippets_form and not self.snippets_form.IsDisposed and self.snippets_form.Visible:
                self.snippets_form.Hide()
            self._notify_dock()
        self.app.dock.ui(_do)

    def hide_all(self):
        def _do():
            for f in (
                self.timer_form, self.timetable_form, self.snippets_form,
                self.picker_form, self.seat_form, self.notice_form,
            ):
                if f and not f.IsDisposed and f.Visible:
                    f.Hide()
            self._notify_dock()
        self.app.dock.ui(_do)

    def close_all(self):
        self._stop_flag = True
        def _do():
            for f in (
                self.timer_form, self.timetable_form, self.tv_timetable_form,
                self.snippets_form, self.picker_form, self.seat_form,
                self.tv_seat_form, self.tv_scoreboard_form, self.notice_form,
                self.tv_notice_form, self.toast_form, self.toast_tv_form,
            ):
                if f and not f.IsDisposed:
                    try:
                        f.Close()
                    except Exception:
                        pass
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_do)

    def _notify_dock(self):
        try:
            if hasattr(self.app, "dock") and self.app.dock:
                self.app.dock.refresh()
        except Exception:
            pass
