# -*- coding: utf-8 -*-
"""
Google 통합 위젯 런처 독 (구글 캘린더 · Google Keep · Google Tasks · 아침활동)
- 평소에는 단 하나의 깔끔한 [통합 런처 바]로 합쳐져 있다가, 원하는 아이콘을 원클릭하면 개별 창으로 펼쳐집니다.
- 여러 위젯(예: 캘린더 + 할 일)을 동시에 열어 둘 수도 있고, 각 창 상단의 [▲ 접기]나 런처 바 버튼을 누르면 다시 바 하나로 합체됩니다.
- 가로 바(1줄) ↔ 세로 카드(묶음) 원클릭 전환 지원.
- 충북소통메신저 받은쪽지 별표 클릭 시 Google Keep 자동 저장 및 캘린더/할 일 등록 제안 기능 완벽 유지.
"""

import os
import sys

BASE_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, BASE_SCRIPT_DIR)

# QR 코드 생성기 서브모드 (--qrmaker): 무거운 WebView2 로드 없이 0.1초 만에 즉시 실행
if "--qrmaker" in sys.argv:
    import qrmaker_tool
    qrmaker_tool.main()
    sys.exit(0)

import ctypes
import datetime
import io
import json
import re
import ssl
import string
import subprocess
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
import winreg
from ctypes import wintypes

import pystray
import webview
from PIL import Image, ImageDraw, ImageFont

try:
    import schedule  # 같은 폴더의 schedule.py (쪽지에서 날짜/마감 찾기)
except Exception:
    schedule = None

try:
    import notion_client as nc
    import smart_organizer as so
except Exception:
    nc = None
    so = None

try:
    import sticky_memo
except Exception:
    sticky_memo = None

try:
    import classroom_tools
except Exception:
    classroom_tools = None

try:
    import auto_updater
except Exception:
    auto_updater = None

try:
    import doc_toolkit
except Exception:
    doc_toolkit = None

try:
    import cloud_sync
except Exception:
    cloud_sync = None

try:
    import class_magic
except Exception:
    class_magic = None

try:
    import quick_print
except Exception:
    quick_print = None

try:
    import purchase_req
except Exception:
    purchase_req = None


def get_resource_path(*parts):
    """소스 실행 및 PyInstaller 설치본(.exe) 양쪽에서 리소스 경로를 정확히 찾습니다."""
    candidates = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidates.append(os.path.join(sys._MEIPASS, *parts))
        candidates.append(os.path.join(os.path.dirname(sys.executable), *parts))
    candidates.append(os.path.join(BASE_SCRIPT_DIR, *parts))
    for c in candidates:
        if os.path.exists(c):
            return c
    return candidates[0]

# ---------------------------------------------------------------- 경로 및 상수
APP_NAME = "SsaemDesk"
DISPLAY_APP_NAME = "쌤 데스크"
DATA_DIR = os.path.join(os.environ["APPDATA"], "GoogleWidget")  # 기존 구글 로그인 세션·설정 100% 그대로 승계!
CONFIG_PATH = os.path.join(DATA_DIR, "config.json")
STORAGE_PATH = os.path.join(DATA_DIR, "webview")
LOG_PATH = os.path.join(DATA_DIR, "widget_error.log")
MEAL_CACHE_PATH = os.path.join(DATA_DIR, "meal_cache.json")
ICON_DIR = get_resource_path("icons")
LEGACY_CAL_CONFIG = r"c:\Users\USER\Desktop\구글캘린더_위젯\config.json"
LEGACY_MEAL_DIR = r"c:\Users\USER\Desktop\도안초_급식위젯"
LEGACY_MEAL_CONFIG = os.path.join(LEGACY_MEAL_DIR, "config.json")
LEGACY_MEAL_CACHE = os.path.join(LEGACY_MEAL_DIR, "meal_cache.json")

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36 Edg/140.0.0.0"
)

WEB_WIDGET_ORDER = ["calendar", "keep", "tasks", "morning", "meal"]
CLASSROOM_TOOL_ORDER = ["timer", "timetable", "picker", "seat", "notice", "snippets"]
TOOL_ORDER = ["panseo", "capture", "qr", "zoomit", "snipaste", "picpick", "everything"]
DOCK_ORDER = [
    "calendar", "keep", "tasks", "morning", "meal",
    "quicknote", "memo", "timer", "timetable", "picker", "seat", "notice", "magic", "snippets", "poomui", "converter", "quickprint",
    "panseo", "capture", "qr", "zoomit", "snipaste", "picpick", "everything",
]
CLASS_MODE_KEYS = ["morning", "meal", "timer", "timetable", "picker", "seat", "notice", "magic", "panseo", "capture", "qr", "zoomit", "snipaste"]
WIDGET_ORDER = WEB_WIDGET_ORDER  # 호환 유지

WIDGETS = {
    "calendar": {
        "title": "구글 캘린더",
        "short": "캘린더",
        "url": "https://calendar.google.com/calendar/u/0/r",
        "rgb": (26, 115, 232),
        "hover_rgb": (52, 132, 240),
        "tint_rgb": (232, 240, 254),
        "icon": "calendar.png",
        "x": -4, "y": 0, "width": 1881, "height": 993,
    },
    "keep": {
        "title": "Google Keep",
        "short": "Keep",
        "url": "https://keep.google.com/",
        "rgb": (227, 148, 0),
        "hover_rgb": (242, 166, 18),
        "tint_rgb": (254, 247, 224),
        "icon": "keep.png",
        "x": 2018, "y": 112, "width": 495, "height": 900,
    },
    "tasks": {
        "title": "Google Tasks",
        "short": "Tasks",
        "url": "https://tasks.google.com/embed/?origin=https://calendar.google.com&fullWidth=1",
        "rgb": (26, 115, 232),
        "hover_rgb": (52, 132, 240),
        "tint_rgb": (232, 240, 254),
        "icon": "tasks.png",
        "x": 2525, "y": 112, "width": 376, "height": 900,
    },
    "morning": {
        "title": "아침활동",
        "short": "아침활동",
        "url": "",
        "rgb": (46, 158, 91),
        "hover_rgb": (62, 178, 108),
        "tint_rgb": (230, 244, 234),
        "icon": "morning.png",
        "x": 2913, "y": 112, "width": 405, "height": 450,
    },
    "meal": {
        "title": "오늘의 급식",
        "header_short": "학교 급식",
        "short": "급식",
        "url": "local://meal",
        "is_local_meal": True,
        "rgb": (15, 118, 110),
        "hover_rgb": (13, 148, 136),
        "tint_rgb": (204, 251, 241),
        "icon": "meal.png",
        "x": 3423, "y": 94, "width": 356, "height": 515,
    },
    "quicknote": {
        "title": "노션 디지털 교무수첩",
        "header_short": "노션 교무수첩",
        "short": "교무수첩",
        "is_quicknote": True,
        "rgb": (55, 53, 47),
        "hover_rgb": (85, 83, 78),
        "tint_rgb": (241, 241, 239),
        "icon": "quicknote.png",
    },
    "memo": {
        "title": "바탕화면 메모",
        "header_short": "바탕화면 메모",
        "short": "메모",
        "is_sticky_memo": True,
        "rgb": (202, 138, 4),
        "hover_rgb": (234, 179, 8),
        "tint_rgb": (255, 252, 232),
        "icon": "memo.png",
    },
    "timer": {
        "title": "수업 비주얼 타이머",
        "header_short": "수업 타이머",
        "short": "타이머",
        "is_classroom_tool": True,
        "rgb": (16, 185, 129),
        "hover_rgb": (5, 150, 105),
        "tint_rgb": (236, 253, 245),
        "icon": "timer.png",
    },
    "timetable": {
        "title": "우리 반 시간표 · 학사일정 D-Day",
        "header_short": "시간표·D-Day",
        "short": "시간표",
        "is_classroom_tool": True,
        "rgb": (79, 70, 229),
        "hover_rgb": (67, 56, 202),
        "tint_rgb": (238, 242, 255),
        "icon": "timetable.png",
    },
    "picker": {
        "title": "우리 반 학생 뽑기",
        "header_short": "학생 뽑기",
        "short": "뽑기",
        "is_classroom_tool": True,
        "rgb": (236, 72, 153),
        "hover_rgb": (219, 39, 119),
        "tint_rgb": (253, 242, 248),
        "icon": "picker.png",
    },
    "seat": {
        "title": "자리 바꾸기 · 모둠 점수판",
        "header_short": "자리·점수판",
        "short": "자리/점수",
        "is_classroom_tool": True,
        "rgb": (37, 99, 235),
        "hover_rgb": (29, 78, 216),
        "tint_rgb": (239, 246, 255),
        "icon": "seat.png",
    },
    "notice": {
        "title": "알림장 원클릭 생성기",
        "header_short": "알림장",
        "short": "알림장",
        "is_classroom_tool": True,
        "rgb": (13, 148, 136),
        "hover_rgb": (15, 118, 110),
        "tint_rgb": (204, 251, 241),
        "icon": "notice.png",
    },
    "magic": {
        "title": "교실 매직 5종 (소음 · 효과음 · 구슬병/신호등 · 유튜브 · 스포트라이트)",
        "header_short": "교실 매직",
        "short": "교실매직",
        "is_class_magic": True,
        "rgb": (124, 58, 237),
        "hover_rgb": (109, 40, 217),
        "tint_rgb": (245, 243, 255),
        "icon": "magic.png",
    },
    "snippets": {
        "title": "상용구 클립보드",
        "header_short": "상용구",
        "short": "상용구",
        "is_classroom_tool": True,
        "rgb": (217, 119, 6),
        "hover_rgb": (180, 83, 9),
        "tint_rgb": (254, 243, 199),
        "icon": "snippets.png",
    },
    "converter": {
        "title": "문서 · OCR · PDF · 모자이크 · 누끼(배경제거)",
        "header_short": "변환·누끼",
        "short": "변환·누끼",
        "is_doc_toolkit": True,
        "rgb": (2, 132, 199),
        "hover_rgb": (3, 105, 161),
        "tint_rgb": (224, 242, 254),
        "icon": "converter.png",
    },
    "poomui": {
        "title": "스샷 품의서 (물품 스샷 → K-에듀파인 품의서 자동 작성)",
        "header_short": "품의서",
        "short": "품의서",
        "is_purchase_req": True,
        "rgb": (13, 148, 136),
        "hover_rgb": (15, 118, 110),
        "tint_rgb": (204, 251, 241),
        "icon": "poomui.png",
    },
    "quickprint": {
        "title": "빠른 인쇄 (문서를 끌어다 놓으면 인쇄창 바로 열림!)",
        "header_short": "빠른인쇄",
        "short": "빠른인쇄",
        "is_quick_print": True,
        "rgb": (37, 99, 235),
        "hover_rgb": (29, 78, 216),
        "tint_rgb": (219, 234, 254),
        "icon": "quickprint.png",
    },
    "panseo": {
        "title": "교실 칠판 판서",
        "header_short": "판서",
        "short": "판서",
        "is_external_tool": True,
        "rgb": (180, 83, 9),
        "hover_rgb": (217, 119, 6),
        "tint_rgb": (254, 243, 199),
        "icon": "panseo.png",
    },
    "capture": {
        "title": "화면 캡처 → 판서 보내기",
        "header_short": "캡처→판서",
        "short": "캡처판서",
        "is_external_tool": True,
        "rgb": (2, 132, 199),
        "hover_rgb": (3, 105, 161),
        "tint_rgb": (224, 242, 254),
        "icon": "capture.png",
    },
    "qr": {
        "title": "QR코드 생성",
        "header_short": "QR코드 생성",
        "short": "QR생성",
        "is_external_tool": True,
        "rgb": (12, 107, 88),
        "hover_rgb": (15, 132, 108),
        "tint_rgb": (209, 250, 229),
        "icon": "qr.png",
    },
    "zoomit": {
        "title": "ZoomIt (화면 확대 · 판서)",
        "header_short": "ZoomIt",
        "short": "ZoomIt",
        "is_external_tool": True,
        "rgb": (37, 99, 235),
        "hover_rgb": (29, 78, 216),
        "tint_rgb": (219, 234, 254),
        "icon": "zoomit.png",
        "download_url": "https://learn.microsoft.com/sysinternals/downloads/zoomit",
    },
    "snipaste": {
        "title": "Snipaste (캡처 · 화면 고정)",
        "header_short": "Snipaste",
        "short": "Snipaste",
        "is_external_tool": True,
        "rgb": (13, 148, 136),
        "hover_rgb": (15, 118, 110),
        "tint_rgb": (204, 251, 241),
        "icon": "snipaste.png",
        "download_url": "https://www.snipaste.com/",
    },
    "picpick": {
        "title": "PicPick (캡처 · 이미지 편집)",
        "header_short": "PicPick",
        "short": "PicPick",
        "is_external_tool": True,
        "rgb": (234, 88, 12),
        "hover_rgb": (194, 65, 12),
        "tint_rgb": (255, 237, 213),
        "icon": "picpick.png",
        "download_url": "https://picpick.app/ko/",
    },
    "everything": {
        "title": "Everything (초고속 파일 검색)",
        "header_short": "Everything",
        "short": "Everything",
        "is_external_tool": True,
        "rgb": (217, 119, 6),
        "hover_rgb": (180, 83, 9),
        "tint_rgb": (254, 243, 199),
        "icon": "everything.png",
        "download_url": "https://www.voidtools.com/",
    },
}

# 논리 픽셀 기본 치수 (96 DPI 기준, 초슬림 아이콘 전용 바 동적 계산)
SLIM_THICKNESS = 48
SLIM_DOUBLE_THICKNESS = 86
SLIM_MINI_SIZE = 48

DOCK_CATEGORIES = [
    ("cat_work",  "업무 · 구글", (26, 115, 232),  (232, 240, 254), ["calendar", "keep", "tasks", "quicknote", "memo", "snippets", "poomui"]),
    ("cat_class", "교실 수업",   (16, 185, 129),  (236, 253, 245), ["morning", "meal", "timer", "timetable", "picker", "seat", "notice", "magic"]),
    ("cat_tool",  "판서 · 변환 · 인쇄", (2, 132, 199),   (224, 242, 254), ["converter", "quickprint", "panseo", "capture", "qr"]),
    ("cat_util",  "PC 유틸",     (217, 119, 6),   (254, 243, 199), ["zoomit", "snipaste", "picpick", "everything"]),
]
DOCK_CAT_MAP = {c[0]: c for c in DOCK_CATEGORIES}


def get_drawer_categories(active_keys):
    """서랍 모드에서 표시할 (활성 앱이 1개 이상 있는) 카테고리 목록을 반환합니다."""
    aset = set(active_keys or DOCK_ORDER)
    out = []
    for cid, title, rgb, tint, members in DOCK_CATEGORIES:
        m = [k for k in members if k in aset]
        if m:
            out.append((cid, title, rgb, tint, m))
    return out
DOCK_HORIZ_W, DOCK_HORIZ_H = 540, SLIM_THICKNESS
DOCK_VERT_W, DOCK_VERT_H = SLIM_THICKNESS, 540
HEADER_LOGICAL_H = 42
FOOTER_LOGICAL_H = 14
SIDE_BORDER_LOGICAL_W = 5
MIN_WIN_W, MIN_WIN_H = 320, 280
PARK_X, PARK_Y = -14000, -14000


def get_active_dock_keys(cfg, class_mode=False):
    """사용자 맞춤 설정에서 활성화된 런처 바 버튼 목록을 순서대로 반환합니다.
    수업 모드(class_mode=True)에서는 수업 안전 도구만 남깁니다.
    """
    enabled = cfg.get("enabled_items")
    if not isinstance(enabled, list):
        keys = list(DOCK_ORDER)
    else:
        keys = [k for k in DOCK_ORDER if k in enabled]
    if class_mode:
        c_keys = [k for k in keys if k in CLASS_MODE_KEYS]
        return c_keys if c_keys else ["timer", "timetable"]
    return keys if keys else ["calendar"]


def calc_dock_logical_size(active_keys=None, orientation="vertical", minimized=False, layout_mode="single"):
    """활성 기능 개수, 접힘 상태, 레이아웃 모드(1줄/2줄/서랍)에 맞춰 런처 바 논리 크기를 계산합니다."""
    if minimized:
        return SLIM_MINI_SIZE, SLIM_MINI_SIZE
    keys = active_keys if active_keys else DOCK_ORDER
    if layout_mode == "drawer":
        n = max(1, len(get_drawer_categories(keys)))
        thick = SLIM_THICKNESS
        length = 128 + 37 * n
    elif layout_mode == "double":
        n = max(1, len(keys))
        rows = (n + 1) // 2
        thick = SLIM_DOUBLE_THICKNESS
        length = 128 + 37 * rows
    else:
        n = max(1, len(keys))
        thick = SLIM_THICKNESS
        length = 128 + 37 * n
    if orientation == "horizontal":
        return length, thick
    return thick, length

WEEKDAYS_KR = ["월", "화", "수", "목", "금", "토", "일"]
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"

# ---------------------------------------------------------------- Win32 API
user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
try:
    dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
except Exception:
    dwmapi = None

user32.FindWindowW.restype = wintypes.HWND
user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
user32.GetForegroundWindow.restype = wintypes.HWND
user32.SetForegroundWindow.argtypes = [wintypes.HWND]
user32.SetWindowPos.argtypes = [
    wintypes.HWND, wintypes.HWND,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_uint,
]
user32.GetWindowLongPtrW.restype = ctypes.c_ssize_t
user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t]
user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.IsIconic.argtypes = [wintypes.HWND]
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]

kernel32.GlobalAlloc.restype = ctypes.c_void_p
kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
user32.GetClipboardData.restype = ctypes.c_void_p
user32.SetClipboardData.restype = ctypes.c_void_p
user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
user32.GetClipboardSequenceNumber.restype = wintypes.DWORD
user32.WindowFromPoint.restype = wintypes.HWND
user32.WindowFromPoint.argtypes = [wintypes.POINT]
user32.GetAncestor.restype = wintypes.HWND
user32.GetAncestor.argtypes = [wintypes.HWND, ctypes.c_uint]
user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetDpiForWindow.argtypes = [wintypes.HWND]
user32.GetWindowDC.restype = wintypes.HDC
user32.GetWindowDC.argtypes = [wintypes.HWND]
user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
user32.PrintWindow.argtypes = [wintypes.HWND, wintypes.HDC, ctypes.c_uint]
gdi32.CreateCompatibleDC.restype = wintypes.HDC
gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
gdi32.CreateCompatibleBitmap.restype = wintypes.HBITMAP
gdi32.CreateCompatibleBitmap.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
gdi32.SelectObject.restype = wintypes.HGDIOBJ
gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
gdi32.DeleteDC.argtypes = [wintypes.HDC]
gdi32.GetDIBits.argtypes = [
    wintypes.HDC, wintypes.HBITMAP, ctypes.c_uint, ctypes.c_uint,
    ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
]

SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_NOZORDER = 0x0004
SWP_NOACTIVATE = 0x0010
SWP_SHOWWINDOW = 0x0040
GWL_EXSTYLE = -20
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_APPWINDOW = 0x00040000
SW_RESTORE = 9

CF_UNICODETEXT = 13
VK_LBUTTON, VK_CONTROL, VK_A, VK_C = 0x01, 0x11, 0x41, 0x43
KEYEVENTF_KEYUP = 0x0002


def log_error(msg):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.datetime.now().isoformat(timespec='seconds')}] {msg}\n")
    except Exception:
        pass


def snap_rect_to_screen_edges(nx, ny, w, h, scale=1.0, snap_px=20):
    """창을 드래그할 때 현재 모니터 작업 영역(WorkingArea)의 상·하·좌·우 및 4모서리에 자석처럼 탁탁 붙입니다.
    Alt 키를 누른 채 드래그하면 일시적으로 자석 흡착을 해제합니다.
    """
    try:
        import System.Drawing as SD
        import System.Windows.Forms as WF

        if (WF.Control.ModifierKeys & WF.Keys.Alt) == WF.Keys.Alt:
            return int(nx), int(ny)

        cx = int(nx + w // 2)
        cy = int(ny + h // 2)
        wa = WF.Screen.FromPoint(SD.Point(cx, cy)).WorkingArea
        thresh = max(10, round(snap_px * float(scale or 1.0)))

        if abs(nx - wa.Left) <= thresh:
            nx = wa.Left
        elif abs((nx + w) - wa.Right) <= thresh:
            nx = wa.Right - w

        if abs(ny - wa.Top) <= thresh:
            ny = wa.Top
        elif abs((ny + h) - wa.Bottom) <= thresh:
            ny = wa.Bottom - h
    except Exception:
        pass
    return int(nx), int(ny)


def apply_rounded_corners(hwnd):
    if not dwmapi or not hwnd:
        return
    try:
        pref = ctypes.c_int(2)  # DWMWCP_ROUND
        dwmapi.DwmSetWindowAttribute(
            wintypes.HWND(hwnd), 33, ctypes.byref(pref), ctypes.sizeof(pref)
        )
    except Exception:
        pass


def hide_from_taskbar(hwnd):
    if not hwnd:
        return
    try:
        ex = user32.GetWindowLongPtrW(hwnd, GWL_EXSTYLE)
        user32.SetWindowLongPtrW(hwnd, GWL_EXSTYLE, (ex | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW)
    except Exception:
        pass


def stop_conflicting_widget_processes():
    """재실행 시 이전 SsaemDesk/GoogleWidget 및 개별 파이썬 위젯 프로세스를 모두 깔끔하게 정리합니다."""
    my_pid = os.getpid()
    ps_cmd = (
        f"Get-CimInstance Win32_Process | Where-Object {{ "
        f"$_.ProcessId -ne {my_pid} -and $_.CommandLine -notlike '*--qrmaker*' -and ("
        f"($_.Name -in @('SsaemDesk.exe', 'GoogleWidget.exe')) -or "
        f"($_.Name -like 'python*' -and ($_.CommandLine -like '*google_widget.py*' -or $_.CommandLine -like '*calendar_widget.pyw*' -or $_.CommandLine -like '*meal_widget.pyw*' -or $_.CommandLine -like '*quick_note_app.pyw*'))"
        f") }} | ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }}"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_cmd],
            timeout=6,
            creationflags=0x08000000,
        )
        time.sleep(0.5)
    except Exception:
        pass


# ---------------------------------------------------------------- 설정 로드 및 마이그레이션
def load_config():
    cfg = {}
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
    except (OSError, ValueError):
        cfg = {}

    had_existing_unified = os.path.exists(CONFIG_PATH) and cfg.get("unified_version", 0) >= 2
    is_first_unified = not had_existing_unified
    old_widgets = cfg.get("widgets", {})
    had_meal = "meal" in old_widgets

    legacy_cal = {}
    if os.path.exists(LEGACY_CAL_CONFIG):
        try:
            with open(LEGACY_CAL_CONFIG, encoding="utf-8") as f:
                legacy_cal = json.load(f)
        except Exception:
            legacy_cal = {}

    legacy_meal = {}
    if os.path.exists(LEGACY_MEAL_CONFIG):
        try:
            with open(LEGACY_MEAL_CONFIG, encoding="utf-8") as f:
                legacy_meal = json.load(f)
        except Exception:
            legacy_meal = {}

    # 통합 독(Dock) 설정 (기존 사용자 설정 100% 보존)
    dock = cfg.setdefault("dock", {})
    if is_first_unified:
        old_xs = [w.get("x") for w in old_widgets.values() if isinstance(w.get("x"), (int, float)) and w.get("x") > -1000]
        old_ys = [w.get("y") for w in old_widgets.values() if isinstance(w.get("y"), (int, float)) and w.get("y") > -500]
        dock.setdefault("x", int(min(old_xs)) if old_xs else 2017)
        dock.setdefault("y", max(10, int(min(old_ys)) - 5) if old_ys else 42)
    else:
        dock.setdefault("x", 2017)
        dock.setdefault("y", 42)
    dock.setdefault("orientation", "vertical")
    dock.setdefault("on_top", True)
    dock.setdefault("minimized", False)

    widgets_cfg = cfg.setdefault("widgets", {})
    for key in WIDGET_ORDER:
        d = WIDGETS[key]
        w = widgets_cfg.setdefault(key, {})

        if is_first_unified and key != "meal":
            if key == "calendar" and legacy_cal:
                w["x"] = int(legacy_cal.get("exp_x") if legacy_cal.get("exp_x") is not None else d["x"])
                w["y"] = int(legacy_cal.get("exp_y") if legacy_cal.get("exp_y") is not None else d["y"])
                w["width"] = int(legacy_cal.get("exp_w") or d["width"])
                w["height"] = int(legacy_cal.get("exp_h") or d["height"])
            else:
                w["x"] = d["x"]
                w["y"] = d["y"]
                w["width"] = int(w.get("width") or d["width"])
                w["height"] = int(w.get("height") or d["height"])
            w["collapsed"] = True
            w["on_top"] = True

        if key == "meal" and not had_meal:
            if legacy_meal.get("x") is not None:
                w["x"] = int(legacy_meal["x"])
            if legacy_meal.get("y") is not None:
                w["y"] = max(40, int(legacy_meal["y"]))
            w["show_allergy"] = bool(legacy_meal.get("show_allergy", False))
            w["api_key"] = str(legacy_meal.get("api_key", ""))
            w["collapsed"] = True
            w["on_top"] = True

        w.setdefault("x", d["x"])
        w.setdefault("y", d["y"])
        w.setdefault("width", d["width"])
        w.setdefault("height", d["height"])
        w.setdefault("url", d["url"])
        w.setdefault("collapsed", True)
        w.setdefault("on_top", True)
        if key == "meal":
            w.setdefault("show_allergy", False)
            w.setdefault("api_key", "")
            if had_existing_unified or legacy_meal:
                w.setdefault("atpt_code", "M10")
                w.setdefault("schul_code", "8092021")
                w.setdefault("school_name", "증평 도안초등학교")
            else:
                w.setdefault("atpt_code", "")
                w.setdefault("schul_code", "")
                w.setdefault("school_name", "")

    prev_ver = int(cfg.get("unified_version", 0) or 0)
    if had_existing_unified:
        cfg.setdefault("setup_completed", True)
        cfg.setdefault("enabled_items", list(DOCK_ORDER))
        if prev_ver < 5 and isinstance(cfg.get("enabled_items"), list) and "memo" not in cfg["enabled_items"]:
            ei = list(cfg["enabled_items"])
            ins_at = (ei.index("quicknote") + 1) if "quicknote" in ei else len(ei)
            ei.insert(ins_at, "memo")
            cfg["enabled_items"] = ei
        if prev_ver < 6:
            dock["orientation"] = "vertical"
            dock["minimized"] = False
        if prev_ver < 7 and isinstance(cfg.get("enabled_items"), list):
            ei = list(cfg["enabled_items"])
            ins_at = (ei.index("memo") + 1) if "memo" in ei else len(ei)
            for nk in ("timer", "timetable", "snippets"):
                if nk not in ei:
                    ei.insert(ins_at, nk)
                    ins_at += 1
            cfg["enabled_items"] = ei
        if prev_ver < 8 and isinstance(cfg.get("enabled_items"), list) and "picker" not in cfg["enabled_items"]:
            ei = list(cfg["enabled_items"])
            ins_at = (ei.index("timetable") + 1) if "timetable" in ei else len(ei)
            ei.insert(ins_at, "picker")
            cfg["enabled_items"] = ei
        if prev_ver < 10 and isinstance(cfg.get("enabled_items"), list):
            ei = list(cfg["enabled_items"])
            ins_at = (ei.index("picker") + 1) if "picker" in ei else len(ei)
            for nk in ("seat", "notice"):
                if nk not in ei:
                    ei.insert(ins_at, nk)
                    ins_at += 1
            if "capture" not in ei:
                cap_at = (ei.index("panseo") + 1) if "panseo" in ei else len(ei)
                ei.insert(cap_at, "capture")
            cfg["enabled_items"] = ei
        if prev_ver < 14 and isinstance(cfg.get("enabled_items"), list):
            ei = [k for k in cfg["enabled_items"] if k != "bakkum"]
            ins_at = (ei.index("picker") + 1) if "picker" in ei else len(ei)
            for nk in ("seat", "notice", "magic"):
                if nk not in ei:
                    ei.insert(ins_at, nk)
                    ins_at += 1
            if "converter" not in ei:
                conv_at = (ei.index("snippets") + 1) if "snippets" in ei else len(ei)
                ei.insert(conv_at, "converter")
            if "capture" not in ei:
                cap_at = (ei.index("panseo") + 1) if "panseo" in ei else len(ei)
                ei.insert(cap_at, "capture")
            for ext_k in ("zoomit", "snipaste", "picpick", "everything"):
                if ext_k not in ei:
                    ei.append(ext_k)
            cfg["enabled_items"] = ei
        if prev_ver < 16 and isinstance(cfg.get("enabled_items"), list):
            ei = list(cfg["enabled_items"])
            if "quickprint" not in ei:
                qp_at = (ei.index("converter") + 1) if "converter" in ei else len(ei)
                ei.insert(qp_at, "quickprint")
            cfg["enabled_items"] = ei
        if prev_ver < 17 and isinstance(cfg.get("enabled_items"), list):
            ei = list(cfg["enabled_items"])
            if "poomui" not in ei:
                pm_at = (ei.index("snippets") + 1) if "snippets" in ei else len(ei)
                ei.insert(pm_at, "poomui")
            cfg["enabled_items"] = ei
    else:
        cfg.setdefault("setup_completed", False)
        cfg.setdefault(
            "enabled_items",
            ["calendar", "keep", "tasks", "meal", "quicknote", "memo", "timer", "timetable", "picker", "seat", "notice", "magic", "snippets", "poomui", "converter", "quickprint", "panseo", "capture", "qr", "zoomit", "snipaste", "picpick", "everything"],
        )

    cfg.setdefault("messenger_to_keep", True)
    cfg.setdefault("schedule_suggest", True)
    cfg.setdefault("auto_update", {
        "enabled": True,
        "github_repo": auto_updater.DEFAULT_GITHUB_REPO if auto_updater else "",
        "folder": "",
        "last_installed_sig": "",
        "skipped_sig": "",
    })
    if not (cfg["auto_update"].get("github_repo") or "").strip():
        cfg["auto_update"]["github_repo"] = auto_updater.DEFAULT_GITHUB_REPO if auto_updater else ""
    if prev_ver < 15:
        cfg.setdefault("dock", {})
        if "layout_mode" not in cfg["dock"]:
            cfg["dock"]["layout_mode"] = "double"
    cfg["unified_version"] = 17
    return cfg


def save_config(cfg):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        tmp = CONFIG_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        os.replace(tmp, CONFIG_PATH)
    except Exception:
        pass


# ---------------------------------------------------------------- 폰트 및 고해상도 아이콘/UI 렌더러
_FONT_CACHE = {}
_ICON_RAW_CACHE = {}


def get_kr_font(size_px, bold=False):
    key = (int(size_px), bool(bold))
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    candidates = (
        [r"C:\Windows\Fonts\malgunbd.ttf", r"C:\Windows\Fonts\segoeuib.ttf"]
        if bold
        else [r"C:\Windows\Fonts\malgun.ttf", r"C:\Windows\Fonts\segoeui.ttf"]
    )
    font = None
    for p in candidates:
        if os.path.exists(p):
            try:
                font = ImageFont.truetype(p, max(8, int(size_px)))
                break
            except Exception:
                pass
    if font is None:
        font = ImageFont.load_default()
    _FONT_CACHE[key] = font
    return font


def get_widget_icon_rgba(key, box_px):
    """비율 왜곡 없이 정사각형(box_px x box_px) 안에 중앙 정렬된 공식 아이콘 RGBA를 반환합니다."""
    sz = max(12, int(box_px))
    if key not in _ICON_RAW_CACHE:
        icon_file = os.path.join(ICON_DIR, WIDGETS[key]["icon"])
        if os.path.exists(icon_file):
            try:
                _ICON_RAW_CACHE[key] = Image.open(icon_file).convert("RGBA")
            except Exception:
                _ICON_RAW_CACHE[key] = None
        else:
            _ICON_RAW_CACHE[key] = None

    src = _ICON_RAW_CACHE.get(key)
    canvas = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
    if src is not None:
        sw, sh = src.size
        ratio = min(sz / max(1, sw), sz / max(1, sh))
        nw, nh = max(1, round(sw * ratio)), max(1, round(sh * ratio))
        resized = src.resize((nw, nh), Image.Resampling.LANCZOS)
        canvas.alpha_composite(resized, ((sz - nw) // 2, (sz - nh) // 2))
    else:
        d = ImageDraw.Draw(canvas)
        d.rounded_rectangle((2, 2, sz - 2, sz - 2), radius=sz // 4, fill=(*WIDGETS[key]["rgb"], 255))
    return canvas


def pil_to_net_bitmap(pil_img):
    import System.Drawing as SD
    from System.IO import MemoryStream

    buf = io.BytesIO()
    pil_img.save(buf, format="PNG")
    ms = MemoryStream(buf.getvalue())
    tmp = SD.Bitmap(ms)
    bmp = SD.Bitmap(tmp)
    tmp.Dispose()
    ms.Dispose()
    return bmp


def _get_category_folder_icon_rgba(cat_id, members, box_px):
    """서랍 모드용 2x2 미니 아이콘 폴더 이미지를 생성합니다."""
    sz = max(16, int(box_px))
    canvas = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
    d = ImageDraw.Draw(canvas)
    _, _, rgb, tint, _ = DOCK_CAT_MAP[cat_id]
    d.rounded_rectangle((0, 0, sz - 1, sz - 1), radius=max(4, sz // 4), fill=(*tint, 255), outline=(*rgb, 150), width=max(1, sz // 18))
    pad = max(2, sz // 9)
    gap = max(1, sz // 16)
    cell = max(4, (sz - pad * 2 - gap) // 2)
    for idx, mk in enumerate(members[:4]):
        r, c = idx // 2, idx % 2
        mini = get_widget_icon_rgba(mk, cell)
        canvas.alpha_composite(mini, (pad + c * (cell + gap), pad + r * (cell + gap)))
    return canvas


# --- 통합 초슬림 아이콘 메뉴바(Dock) 레이아웃 및 렌더링
def compute_dock_hitboxes(width_px, height_px, orientation="vertical", scale=1.0, active_keys=None, minimized=False, layout_mode="single"):
    """초슬림 아이콘 메뉴바 내부 각 버튼의 물리 픽셀 영역(x1, y1, x2, y2)을 계산합니다."""
    w, h = int(width_px), int(height_px)
    if minimized:
        return {"dock_expand": (0, 0, w, h)}

    raw_keys = list(active_keys) if active_keys else list(DOCK_ORDER)
    if not raw_keys:
        raw_keys = ["calendar"]
    if layout_mode == "drawer":
        keys = [c[0] for c in get_drawer_categories(raw_keys)] or ["cat_work"]
    else:
        keys = raw_keys

    s = scale
    boxes = {}
    pad_cross = round(6 * s)
    is_double = (layout_mode == "double")

    if orientation == "vertical":
        x1, x2 = pad_cross, w - pad_cross
        boxes["dock_collapse"] = (x1, round(6 * s), x2, round(38 * s))
        y_cur = round(48 * s)
        slot_h = round(34 * s)
        gap = round(3 * s)
        if is_double:
            col_w = round(34 * s)
            col_gap = max(round(4 * s), (w - 2 * pad_cross - 2 * col_w))
            for idx, key in enumerate(keys):
                r, c = idx // 2, idx % 2
                bx1 = pad_cross + c * (col_w + col_gap)
                by1 = y_cur + r * (slot_h + gap)
                boxes[key] = (bx1, by1, bx1 + col_w, by1 + slot_h)
        else:
            for key in keys:
                boxes[key] = (x1, y_cur, x2, y_cur + slot_h)
                y_cur += slot_h + gap
        boxes["dock_mode"] = (x1, h - round(72 * s), x2, h - round(44 * s))
        boxes["dock_settings"] = (x1, h - round(39 * s), x2, h - round(9 * s))
    else:
        y1, y2 = pad_cross, h - pad_cross
        boxes["dock_collapse"] = (round(6 * s), y1, round(38 * s), y2)
        x_cur = round(48 * s)
        slot_w = round(34 * s)
        gap = round(3 * s)
        if is_double:
            row_h = round(34 * s)
            row_gap = max(round(4 * s), (h - 2 * pad_cross - 2 * row_h))
            for idx, key in enumerate(keys):
                c, r = idx // 2, idx % 2
                bx1 = x_cur + c * (slot_w + gap)
                by1 = pad_cross + r * (row_h + row_gap)
                boxes[key] = (bx1, by1, bx1 + slot_w, by1 + row_h)
        else:
            for key in keys:
                boxes[key] = (x_cur, y1, x_cur + slot_w, y2)
                x_cur += slot_w + gap
        boxes["dock_mode"] = (w - round(72 * s), y1, w - round(44 * s), y2)
        boxes["dock_settings"] = (w - round(39 * s), y1, w - round(9 * s), y2)

    return boxes


def _get_brand_icon_rgba(box_px):
    sz = max(14, int(box_px))
    if "_brand" not in _ICON_RAW_CACHE:
        p = os.path.join(ICON_DIR, "ssaem_desk.png")
        try:
            _ICON_RAW_CACHE["_brand"] = Image.open(p).convert("RGBA") if os.path.exists(p) else None
        except Exception:
            _ICON_RAW_CACHE["_brand"] = None
    src = _ICON_RAW_CACHE.get("_brand")
    if src is not None:
        return src.resize((sz, sz), Image.Resampling.LANCZOS)
    return get_widget_icon_rgba("calendar", sz)


def render_dock_pil(width_px, height_px, orientation="vertical", scale=1.0,
                    open_states=None, dock_on_top=True, hover_key=None,
                    active_keys=None, meal_school_name="", minimized=False, class_mode=False, layout_mode="single"):
    """초슬림 순백 아이콘 메뉴바(1줄/2줄/서랍 + 수업모드/업무모드 + 미니 접기)를 2배 슈퍼샘플링으로 렌더링합니다."""
    raw_keys = list(active_keys) if active_keys else list(DOCK_ORDER)
    if not raw_keys:
        raw_keys = ["calendar"]
    drawer_cats = get_drawer_categories(raw_keys) if layout_mode == "drawer" else []
    keys = [c[0] for c in drawer_cats] if layout_mode == "drawer" else raw_keys
    if not keys:
        keys = ["calendar"]
    w = max(44, int(width_px))
    h = max(44, int(height_px))
    ss = 2
    W, H = w * ss, h * ss
    s = scale * ss
    open_states = open_states or {}

    img = Image.new("RGBA", (W, H), (255, 255, 255, 255))
    draw = ImageDraw.Draw(img)

    # 순백 미니멀 카드 + 테두리 (수업 모드일 때는 산뜻한 에메랄드 테두리!)
    border_col = (16, 185, 129, 255) if class_mode else (226, 230, 236, 255)
    border_w = max(3, round(1.8 * s)) if class_mode else max(2, round(1.2 * s))
    draw.rounded_rectangle(
        (round(0.8 * s), round(0.8 * s), W - round(1.2 * s), H - round(1.2 * s)),
        radius=round(13 * s),
        fill=(255, 255, 255, 255),
        outline=border_col,
        width=border_w,
    )

    if minimized:
        if hover_key == "dock_expand":
            draw.rounded_rectangle(
                (round(4 * s), round(4 * s), W - round(4 * s), H - round(4 * s)),
                radius=round(10 * s),
                fill=(243, 246, 250, 255),
            )
        ico_sz = round(26 * s)
        ico = _get_brand_icon_rgba(ico_sz)
        img.alpha_composite(ico, ((W - ico_sz) // 2, (H - ico_sz) // 2))
        if class_mode or any(open_states.values()):
            dr = round(3.5 * s)
            dcx, dcy = W - round(9 * s), H - round(9 * s)
            dot_c = (16, 185, 129, 255) if class_mode else (26, 115, 232, 255)
            draw.ellipse((dcx - dr, dcy - dr, dcx + dr, dcy + dr), fill=dot_c)
        return img.convert("RGB").resize((w, h), Image.Resampling.LANCZOS)

    boxes = compute_dock_hitboxes(
        w, h, orientation=orientation, scale=scale, active_keys=raw_keys, minimized=False, layout_mode=layout_mode
    )

    # 1) 상단(또는 좌측) × 미니 접기 버튼
    cx1, cy1, cx2, cy2 = [v * ss for v in boxes["dock_collapse"]]
    ccx, ccy = (cx1 + cx2) // 2, (cy1 + cy2) // 2
    if hover_key == "dock_collapse":
        r_hov = round(13 * s)
        draw.ellipse((ccx - r_hov, ccy - r_hov, ccx + r_hov, ccy + r_hov), fill=(241, 243, 246, 255))
    arm = round(5.0 * s)
    x_col = (55, 65, 81, 255) if hover_key == "dock_collapse" else (110, 118, 129, 255)
    lw_stroke = max(2, round(1.5 * s))
    draw.line([(ccx - arm, ccy - arm), (ccx + arm, ccy + arm)], fill=x_col, width=lw_stroke)
    draw.line([(ccx + arm, ccy - arm), (ccx - arm, ccy + arm)], fill=x_col, width=lw_stroke)

    # 얇은 구분선 (상단 X 아래 / 하단 모드+설정 위)
    div_col = (232, 235, 240, 255)
    if orientation == "vertical":
        draw.line([(round(12 * s), round(42 * s)), (W - round(12 * s), round(42 * s))], fill=div_col, width=max(1, round(1 * s)))
        draw.line([(round(12 * s), H - round(78 * s)), (W - round(12 * s), H - round(78 * s))], fill=div_col, width=max(1, round(1 * s)))
    else:
        draw.line([(round(42 * s), round(12 * s)), (round(42 * s), H - round(12 * s))], fill=div_col, width=max(1, round(1 * s)))
        draw.line([(W - round(78 * s), round(12 * s)), (W - round(78 * s), H - round(12 * s))], fill=div_col, width=max(1, round(1 * s)))

    # 2) 중앙 활성 앱/도구 아이콘들 (또는 서랍 폴더 아이콘들)
    cat_members_map = {c[0]: c[4] for c in drawer_cats}
    for key in keys:
        is_cat = key in DOCK_CAT_MAP
        if is_cat:
            _, _, c_rgb, c_tint, _ = DOCK_CAT_MAP[key]
            members = cat_members_map.get(key, [])
            is_open = any(bool(open_states.get(mk, False)) for mk in members)
            rgb, tint_rgb = c_rgb, c_tint
        else:
            meta = WIDGETS[key]
            is_open = bool(open_states.get(key, False))
            rgb, tint_rgb = meta["rgb"], meta["tint_rgb"]
        is_hov = hover_key == key
        x1, y1, x2, y2 = [v * ss for v in boxes[key]]
        rad = round(9 * s)

        if is_open:
            draw.rounded_rectangle(
                (x1, y1, x2, y2),
                radius=rad,
                fill=(*tint_rgb, 255),
                outline=(*rgb, 140),
                width=max(2, round(1.2 * s)),
            )
        elif is_hov:
            draw.rounded_rectangle(
                (x1, y1, x2, y2),
                radius=rad,
                fill=(241, 244, 249, 255),
            )

        icon_sz = round(24 * s) if is_cat else round(22 * s)
        ix = x1 + ((x2 - x1) - icon_sz) // 2
        iy = y1 + ((y2 - y1) - icon_sz) // 2
        if is_cat:
            img.alpha_composite(_get_category_folder_icon_rgba(key, cat_members_map.get(key, []), icon_sz), (ix, iy))
        else:
            img.alpha_composite(get_widget_icon_rgba(key, icon_sz), (ix, iy))

        if is_open:
            dr = round(2.6 * s)
            dcx = x2 - round(4.5 * s)
            dcy = y2 - round(4.5 * s)
            draw.ellipse((dcx - dr - 1, dcy - dr - 1, dcx + dr + 1, dcy + dr + 1), fill=(255, 255, 255, 255))
            draw.ellipse((dcx - dr, dcy - dr, dcx + dr, dcy + dr), fill=(*rgb, 255))

    # 3) 하단 [수업] / [업무] 원클릭 모드 전환 알약 버튼
    mx1, my1, mx2, my2 = [v * ss for v in boxes["dock_mode"]]
    m_hov = (hover_key == "dock_mode")
    if class_mode:
        m_bg = (5, 150, 105, 255) if m_hov else (16, 185, 129, 255)
        m_fg = (255, 255, 255, 255)
        m_txt = "수업"
    else:
        m_bg = (226, 232, 240, 255) if m_hov else (241, 245, 249, 255)
        m_fg = (51, 65, 85, 255)
        m_txt = "업무"
    draw.rounded_rectangle((mx1, my1, mx2, my2), radius=round(8 * s), fill=m_bg)
    f_mode = get_kr_font(round(10.0 * s), bold=True)
    mb = draw.textbbox((0, 0), m_txt, font=f_mode)
    mtx = mx1 + ((mx2 - mx1) - (mb[2] - mb[0])) // 2 - mb[0]
    mty = my1 + ((my2 - my1) - (mb[3] - mb[1])) // 2 - mb[1]
    draw.text((mtx, mty), m_txt, font=f_mode, fill=m_fg)

    # 4) 최하단(또는 최우측) 원형 + (기능 추가 · 맞춤 설정) 버튼
    px1, py1, px2, py2 = [v * ss for v in boxes["dock_settings"]]
    pcx, pcy = (px1 + px2) // 2, (py1 + py2) // 2
    pr = round(12.5 * s)
    p_bg = (229, 234, 240, 255) if hover_key == "dock_settings" else (242, 244, 247, 255)
    p_fg = (31, 41, 55, 255) if hover_key == "dock_settings" else (95, 104, 117, 255)
    draw.ellipse((pcx - pr, pcy - pr, pcx + pr, pcy + pr), fill=p_bg)
    parm = round(5.0 * s)
    draw.line([(pcx - parm, pcy), (pcx + parm, pcy)], fill=p_fg, width=lw_stroke)
    draw.line([(pcx, pcy - parm), (pcx, pcy + parm)], fill=p_fg, width=lw_stroke)

    return img.convert("RGB").resize((w, h), Image.Resampling.LANCZOS)


# --- 개별 위젯 창 상단 헤더 / 하단 리사이즈 바 렌더링
def compute_win_header_buttons(width_px, height_px, scale=1.0):
    w = max(280, int(width_px))
    h = max(30, int(height_px))
    s = scale
    compact = w < round(430 * s)
    btn_h = round(26 * s)
    by1 = (h - btn_h) // 2
    by2 = by1 + btn_h
    gap = round(4 * s if compact else 5 * s)
    right = w - round(8 * s)

    fold_w = round(74 * s if compact else 84 * s)
    fold_rect = (right - fold_w, by1, right, by2)
    right = fold_rect[0] - gap

    pin_w = round(64 * s if compact else 74 * s)
    pin_rect = (right - pin_w, by1, right, by2)
    right = pin_rect[0] - gap

    reload_w = round(42 * s if compact else 58 * s)
    reload_rect = (right - reload_w, by1, right, by2)
    right = reload_rect[0] - gap

    home_w = round(38 * s if compact else 42 * s)
    home_rect = (right - home_w, by1, right, by2)

    return {
        "collapse": fold_rect,
        "pin": pin_rect,
        "reload": reload_rect,
        "home": home_rect,
    }


def render_win_header_pil(key, width_px, height_px, scale=1.0, hover_btn=None, on_top=True,
                          custom_title=None, custom_short=None):
    meta = WIDGETS[key]
    w = max(280, int(width_px))
    h = max(30, int(height_px))
    compact = w < round(430 * scale)
    ss = 2
    W, H = w * ss, h * ss
    s = scale * ss

    hdr_bg = (15, 118, 110, 255) if key == "meal" else (32, 33, 36, 255)
    hdr_line = (13, 98, 91, 255) if key == "meal" else (60, 64, 67, 255)
    img = Image.new("RGBA", (W, H), hdr_bg)
    draw = ImageDraw.Draw(img)
    draw.line([(0, H - ss), (W, H - ss)], fill=hdr_line, width=ss)

    ix = round(10 * s if compact else 12 * s)
    isz = round(22 * s if compact else 23 * s)
    iy = (H - isz) // 2
    img.alpha_composite(get_widget_icon_rgba(key, isz), (ix, iy))

    btns = compute_win_header_buttons(w, h, scale=scale)
    f_title = get_kr_font(round(12.5 * s if compact else 13 * s), bold=True)
    title_txt = custom_title or meta["title"]
    tb = draw.textbbox((0, 0), title_txt, font=f_title)
    tx = ix + isz + round(7 * s) - tb[0]
    if tx + (tb[2] - tb[0]) > btns["home"][0] * ss - round(8 * s):
        title_txt = custom_short or meta.get("header_short", meta["short"])
        tb = draw.textbbox((0, 0), title_txt, font=f_title)

    ty = (H - (tb[3] - tb[1])) // 2 - tb[1]
    draw.text((tx, ty), title_txt, font=f_title, fill=(255, 255, 255, 255))

    if btns["home"][0] * ss > tx + (tb[2] - tb[0]) + round(190 * s):
        f_hint = get_kr_font(round(10.5 * s), bold=False)
        hint = "·  드래그: 이동 / 테두리: 크기 조절"
        hb = draw.textbbox((0, 0), hint, font=f_hint)
        draw.text(
            (tx + (tb[2] - tb[0]) + round(8 * s), (H - (hb[3] - hb[1])) // 2 - hb[1]),
            hint, font=f_hint, fill=(204, 251, 241, 210) if key == "meal" else (145, 152, 160, 255),
        )

    f_btn = get_kr_font(round(10.5 * s if compact else 10.8 * s), bold=True)
    f_fold = get_kr_font(round(11 * s if compact else 11.5 * s), bold=True)

    def pill(rect, text, bg, fg, font_obj):
        x1, y1, x2, y2 = [v * ss for v in rect]
        draw.rounded_rectangle((x1, y1, x2, y2), radius=(y2 - y1) // 2, fill=bg)
        lb = draw.textbbox((0, 0), text, font=font_obj)
        lx = x1 + ((x2 - x1) - (lb[2] - lb[0])) // 2 - lb[0]
        ly = y1 + ((y2 - y1) - (lb[3] - lb[1])) // 2 - lb[1]
        draw.text((lx, ly), text, font=font_obj, fill=fg)

    sub_bg_norm = (17, 94, 89, 255) if key == "meal" else (48, 50, 54, 255)
    sub_bg_hov = (20, 145, 134, 255) if key == "meal" else (72, 75, 80, 255)

    pill(
        btns["home"], "오늘" if key == "meal" else "홈",
        sub_bg_hov if hover_btn == "home" else sub_bg_norm,
        (240, 253, 250, 255) if key == "meal" else (232, 234, 237, 255), f_btn,
    )
    pill(
        btns["reload"], "갱신" if compact else "새로고침",
        sub_bg_hov if hover_btn == "reload" else sub_bg_norm,
        (240, 253, 250, 255) if key == "meal" else (232, 234, 237, 255), f_btn,
    )
    if on_top:
        p_bg = (30, 105, 210, 255) if hover_btn == "pin" else (25, 90, 185, 255)
        p_txt = "● 고정" if compact else "● 항상위"
    else:
        p_bg = sub_bg_hov if hover_btn == "pin" else sub_bg_norm
        p_txt = "○ 일반" if compact else "○ 일반창"
    pill(btns["pin"], p_txt, p_bg, (255, 255, 255, 255), f_btn)

    if key == "meal":
        c_bg = (255, 255, 255, 255) if hover_btn == "collapse" else (240, 253, 250, 255)
        c_fg = (15, 118, 110, 255)
    else:
        c_rgb = meta["hover_rgb"] if hover_btn == "collapse" else meta["rgb"]
        c_bg = (*c_rgb, 255)
        c_fg = (255, 255, 255, 255)
    pill(btns["collapse"], "▲ 접기", c_bg, c_fg, f_fold)

    return img.convert("RGB").resize((w, h), Image.Resampling.LANCZOS)


def render_win_footer_pil(width_px, height_px, scale=1.0):
    w = max(120, int(width_px))
    h = max(8, int(height_px))
    img = Image.new("RGB", (w, h), (32, 33, 36))
    draw = ImageDraw.Draw(img)
    draw.line([(0, 0), (w, 0)], fill=(60, 64, 67), width=1)
    bar_w = round(40 * scale)
    cy = h // 2
    draw.line([(w // 2 - bar_w // 2, cy), (w // 2 + bar_w // 2, cy)], fill=(128, 134, 139), width=2)
    for offset in (4, 8, 12):
        ox = round(offset * scale)
        draw.line([(w - ox, h - 2), (w - 2, h - ox)], fill=(154, 160, 166), width=1)
        draw.line([(ox, h - 2), (2, h - ox)], fill=(154, 160, 166), width=1)
    return img


class DockTooltipPopup:
    """초슬림 아이콘 메뉴바 전용 즉시 반응형 화이트 카드 말풍선 툴팁 (포커스 비탈취 · 클릭 투과)."""

    GWL_EXSTYLE = -20
    WS_EX_TRANSPARENT = 0x00000020
    WS_EX_TOOLWINDOW = 0x00000080
    WS_EX_NOACTIVATE = 0x08000000
    HWND_TOPMOST = -1
    SW_HIDE = 0

    def __init__(self):
        self.form = None
        self.hwnd = None
        self._font = None
        self._visible = False
        self._text = ""
        self._paint_ref = None

    def _ensure_created(self):
        if self.form is not None and not self.form.IsDisposed:
            return
        import System.Drawing as SD
        import System.Drawing.Drawing2D as SD2D
        import System.Windows.Forms as WF

        f = WF.Form()
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.DoubleBuffered = True
        f.BackColor = SD.Color.FromArgb(255, 255, 255, 255)
        f.Size = SD.Size(120, 32)
        f.Location = SD.Point(PARK_X, PARK_Y)
        self._font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Bold)

        def on_paint(s, e):
            g = e.Graphics
            g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
            g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit
            w, h = f.Width, f.Height
            bg = SD.SolidBrush(SD.Color.FromArgb(255, 255, 255, 255))
            g.FillRectangle(bg, 0, 0, w, h)
            bg.Dispose()
            pen = SD.Pen(SD.Color.FromArgb(255, 203, 213, 225), 1.0)
            g.DrawRectangle(pen, 0, 0, w - 1, h - 1)
            pen.Dispose()
            if self._text:
                sf = SD.StringFormat()
                sf.Alignment = SD.StringAlignment.Center
                sf.LineAlignment = SD.StringAlignment.Center
                fg = SD.SolidBrush(SD.Color.FromArgb(255, 30, 41, 59))
                g.DrawString(self._text, self._font, fg, SD.RectangleF(0.0, 0.0, float(w), float(h)), sf)
                fg.Dispose()
                sf.Dispose()

        self._paint_ref = on_paint
        f.Paint += on_paint

        # 먼저 오프스크린에서 Show()해 WinForms 컨트롤 페인트 사이클을 정상 활성화한 뒤 숨김
        f.Show()
        self.form = f
        self.hwnd = f.Handle.ToInt64()
        try:
            ex = user32.GetWindowLongPtrW(self.hwnd, self.GWL_EXSTYLE)
            user32.SetWindowLongPtrW(
                self.hwnd,
                self.GWL_EXSTYLE,
                ex | self.WS_EX_TOOLWINDOW | self.WS_EX_NOACTIVATE | self.WS_EX_TRANSPARENT,
            )
        except Exception:
            pass
        apply_rounded_corners(self.hwnd)
        user32.ShowWindow(self.hwnd, self.SW_HIDE)

    def show_near(self, text, anchor_rect, orientation="vertical", scale=1.0):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        if not text:
            self.hide()
            return
        self._ensure_created()
        self._text = text

        sz = WF.TextRenderer.MeasureText(text, self._font)
        tw = max(round(58 * scale), sz.Width + round(24 * scale))
        th = max(round(30 * scale), sz.Height + round(12 * scale))

        bx, by, bw, bh = anchor_rect
        wa = WF.Screen.FromPoint(SD.Point(bx + bw // 2, by + bh // 2)).WorkingArea
        gap = round(10 * scale)

        if orientation == "vertical":
            if (bx + bw // 2) > (wa.Left + wa.Width // 2):
                tx = bx - tw - gap
            else:
                tx = bx + bw + gap
            ty = by + (bh - th) // 2
        else:
            tx = bx + (bw - tw) // 2
            if (by + bh // 2) > (wa.Top + wa.Height // 2):
                ty = by - th - gap
            else:
                ty = by + bh + gap

        tx = max(wa.Left + 6, min(wa.Right - tw - 6, int(tx)))
        ty = max(wa.Top + 6, min(wa.Bottom - th - 6, int(ty)))

        self.form.Size = SD.Size(tw, th)
        user32.SetWindowPos(
            self.hwnd,
            wintypes.HWND(self.HWND_TOPMOST),
            tx, ty, tw, th,
            SWP_NOACTIVATE | SWP_SHOWWINDOW,
        )
        self.form.Invalidate()
        self.form.Update()
        self._visible = True

    def hide(self):
        if self._visible and self.hwnd:
            try:
                user32.ShowWindow(self.hwnd, self.SW_HIDE)
            except Exception:
                pass
            self._visible = False


class DockDrawerPopup:
    """서랍 모드에서 카테고리 폴더 클릭 시 바 바로 옆에 열리는 순백 화이트 카드 서랍 팝업."""

    def __init__(self, dock):
        self.dock = dock
        self.form = None
        self.cur_cat = None

    def close(self):
        if self.form is not None and not self.form.IsDisposed:
            try:
                self.form.Close()
            except Exception:
                pass
        self.form = None
        self.cur_cat = None

    def toggle(self, cat_id, btn_rect):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible and self.cur_cat == cat_id:
            self.close()
            return
        self.close()
        if cat_id not in DOCK_CAT_MAP:
            return
        active_set = set(self.dock.active_keys())
        _, title, rgb, tint, all_members = DOCK_CAT_MAP[cat_id]
        members = [k for k in all_members if k in active_set]
        if not members:
            return

        import System.Drawing as SD
        import System.Windows.Forms as WF

        cols = 2
        rows = (len(members) + cols - 1) // cols
        cell_w, cell_h = 132, 40
        pad, gap = 10, 6
        hdr_h = 30
        pw = pad * 2 + cols * cell_w + (cols - 1) * gap
        ph = pad * 2 + hdr_h + rows * cell_h + max(0, rows - 1) * gap

        f = WF.Form()
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.KeyPreview = True
        f.BackColor = SD.Color.White
        f.Size = SD.Size(pw, ph)

        def _on_paint(s, e):
            pen = SD.Pen(SD.Color.FromArgb(203, 213, 225), 1.5)
            e.Graphics.DrawRectangle(pen, 0, 0, f.Width - 1, f.Height - 1)
            pen.Dispose()

        f.Paint += _on_paint
        f.Deactivate += lambda s, e: self.close()
        f.KeyDown += lambda s, e: self.close() if e.KeyCode == WF.Keys.Escape else None

        lbl = WF.Label()
        lbl.Text = title
        lbl.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
        lbl.ForeColor = SD.Color.FromArgb(*rgb)
        lbl.Location = SD.Point(pad + 2, pad)
        lbl.Size = SD.Size(pw - pad * 2, 22)
        f.Controls.Add(lbl)

        for idx, mk in enumerate(members):
            r, c = idx // cols, idx % cols
            bx = pad + c * (cell_w + gap)
            by = pad + hdr_h + r * (cell_h + gap)
            meta = WIDGETS[mk]
            btn = WF.Button()
            btn.FlatStyle = WF.FlatStyle.Flat
            btn.FlatAppearance.BorderSize = 1
            btn.FlatAppearance.BorderColor = SD.Color.FromArgb(226, 232, 240)
            btn.FlatAppearance.MouseOverBackColor = SD.Color.FromArgb(*meta["tint_rgb"])
            btn.BackColor = SD.Color.FromArgb(248, 250, 252)
            btn.ForeColor = SD.Color.FromArgb(15, 23, 42)
            btn.Font = SD.Font("Malgun Gothic", 8.6, SD.FontStyle.Bold)
            btn.Text = "  " + meta.get("short", meta["title"])
            btn.TextAlign = SD.ContentAlignment.MiddleLeft
            btn.ImageAlign = SD.ContentAlignment.MiddleLeft
            btn.TextImageRelation = WF.TextImageRelation.ImageBeforeText
            btn.Padding = WF.Padding(6, 0, 4, 0)
            btn.Location = SD.Point(bx, by)
            btn.Size = SD.Size(cell_w, cell_h)
            btn.Cursor = WF.Cursors.Hand
            try:
                btn.Image = pil_to_net_bitmap(get_widget_icon_rgba(mk, 22))
            except Exception:
                pass
            btn.Click += (lambda key: (lambda s, e: (self.close(), self.dock.trigger_key(key))))(mk)
            f.Controls.Add(btn)

        bx0, by0, bw0, bh0 = btn_rect
        scr = WF.Screen.FromPoint(SD.Point(bx0 + bw0 // 2, by0 + bh0 // 2))
        wa = scr.WorkingArea
        orient = self.dock.conf.get("orientation", "vertical")
        if orient == "vertical":
            px = (bx0 - pw - 8) if (bx0 + bw0 // 2) > (wa.Left + wa.Width // 2) else (bx0 + bw0 + 8)
            py = by0
        else:
            px = bx0
            py = (by0 - ph - 8) if (by0 + bh0 // 2) > (wa.Top + wa.Height // 2) else (by0 + bh0 + 8)
        px = max(wa.Left + 6, min(wa.Right - pw - 6, int(px)))
        py = max(wa.Top + 6, min(wa.Bottom - ph - 6, int(py)))
        f.Location = SD.Point(px, py)

        self.form = f
        self.cur_cat = cat_id
        f.Show()
        apply_rounded_corners(f.Handle.ToInt64())
        f.Activate()


class ZoomItLauncherPopup:
    """ZoomIt 아이콘 클릭 시 바 바로 옆에 열리는 원클릭 기능 리모컨 & 그리기 치트시트."""

    def __init__(self, dock):
        self.dock = dock
        self.form = None

    def close(self):
        if self.form is not None and not self.form.IsDisposed:
            try:
                self.form.Close()
            except Exception:
                pass
        self.form = None

    def toggle(self, btn_rect):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.close()
            return
        self.close()

        import System.Drawing as SD
        import System.Windows.Forms as WF

        pw, ph = 296, 258
        f = WF.Form()
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.KeyPreview = True
        f.BackColor = SD.Color.White
        f.Size = SD.Size(pw, ph)

        def _on_paint(s, e):
            pen = SD.Pen(SD.Color.FromArgb(147, 197, 253), 1.6)
            e.Graphics.DrawRectangle(pen, 0, 0, f.Width - 1, f.Height - 1)
            pen.Dispose()

        f.Paint += _on_paint
        f.Deactivate += lambda s, e: self.close()
        f.KeyDown += lambda s, e: self.close() if e.KeyCode == WF.Keys.Escape else None

        lbl = WF.Label()
        lbl.Text = "ZoomIt 원클릭 리모컨"
        lbl.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
        lbl.ForeColor = SD.Color.FromArgb(29, 78, 216)
        lbl.Location = SD.Point(12, 10)
        lbl.Size = SD.Size(220, 22)
        f.Controls.Add(lbl)

        btn_x = WF.Button()
        btn_x.FlatStyle = WF.FlatStyle.Flat
        btn_x.FlatAppearance.BorderSize = 0
        btn_x.BackColor = SD.Color.White
        btn_x.ForeColor = SD.Color.FromArgb(100, 116, 139)
        btn_x.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
        btn_x.Text = "×"
        btn_x.Location = SD.Point(pw - 32, 6)
        btn_x.Size = SD.Size(24, 24)
        btn_x.Click += lambda s, e: self.close()
        f.Controls.Add(btn_x)

        actions = [
            ("화면 확대 (Ctrl+1)",      0x31, (219, 234, 254), (29, 78, 216)),
            ("바로 화면 필기 (Ctrl+2)", 0x32, (254, 226, 226), (185, 28, 28)),
            ("라이브 줌 (Ctrl+4)",      0x34, (224, 242, 254), (3, 105, 161)),
            ("카운트 타이머 (Ctrl+3)",  0x33, (254, 243, 199), (180, 83, 9)),
            ("화면 녹화 (Ctrl+5)",      0x35, (243, 232, 255), (109, 40, 217)),
            ("영역 캡처 (Ctrl+6)",      0x36, (209, 250, 229), (4, 120, 87)),
        ]

        def _fire(vk):
            self.close()
            self.dock.app.tools["zoomit"].trigger_zoomit_vk(vk)

        for idx, (txt, vk, bg_rgb, fg_rgb) in enumerate(actions):
            r, c = idx // 2, idx % 2
            b = WF.Button()
            b.FlatStyle = WF.FlatStyle.Flat
            b.FlatAppearance.BorderSize = 1
            b.FlatAppearance.BorderColor = SD.Color.FromArgb(226, 232, 240)
            b.BackColor = SD.Color.FromArgb(*bg_rgb)
            b.ForeColor = SD.Color.FromArgb(*fg_rgb)
            b.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
            b.Text = txt
            b.Location = SD.Point(12 + c * 138, 38 + r * 46)
            b.Size = SD.Size(132, 40)
            b.Cursor = WF.Cursors.Hand
            b.Click += (lambda code: (lambda s, e: _fire(code)))(vk)
            f.Controls.Add(b)

        # 하단 필기 단축키 치트시트
        tip = WF.Label()
        tip.Text = (
            "[필기 중 꿀팁]\n"
            "R 빨강 · G 초록 · B 파랑 · Y 노랑 · O 주황\n"
            "W 흰칠판 · K 검정칠판 · T 글자 · E 지우기\n"
            "휠: 펜굵기/확대 · 우클릭 또는 ESC: 종료"
        )
        tip.Font = SD.Font("Malgun Gothic", 7.8)
        tip.ForeColor = SD.Color.FromArgb(71, 85, 105)
        tip.BackColor = SD.Color.FromArgb(248, 250, 252)
        tip.Location = SD.Point(12, 180)
        tip.Size = SD.Size(270, 66)
        tip.Padding = WF.Padding(6, 5, 6, 4)
        f.Controls.Add(tip)

        bx0, by0, bw0, bh0 = btn_rect
        scr = WF.Screen.FromPoint(SD.Point(bx0 + bw0 // 2, by0 + bh0 // 2))
        wa = scr.WorkingArea
        orient = self.dock.conf.get("orientation", "vertical")
        if orient == "vertical":
            px = (bx0 - pw - 8) if (bx0 + bw0 // 2) > (wa.Left + wa.Width // 2) else (bx0 + bw0 + 8)
            py = by0
        else:
            px = bx0
            py = (by0 - ph - 8) if (by0 + bh0 // 2) > (wa.Top + wa.Height // 2) else (by0 + bh0 + 8)
        px = max(wa.Left + 6, min(wa.Right - pw - 6, int(px)))
        py = max(wa.Top + 6, min(wa.Bottom - ph - 6, int(py)))
        f.Location = SD.Point(px, py)

        self.form = f
        f.Show()
        apply_rounded_corners(f.Handle.ToInt64())
        f.Activate()


# ---------------------------------------------------------------- 통합 런처 바 (순수 WinForms 창)
class UnifiedDock:
    """활성화된 위젯과 교실 도구를 하나로 묶어주는 동적 메인 런처 바 창."""

    def __init__(self, app):
        self.app = app
        self.conf = app.cfg["dock"]
        self.form = None
        self.pic = None
        self.hwnd = None
        self.scale = 1.0
        self.hover_key = None
        self.ctx_menu = None

        self._refs = []
        self._drag_active = False
        self._drag_moved = False
        self._drag_start_mouse = (0, 0)
        self._drag_start_win = (0, 0)
        self._clicked_key = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def active_keys(self):
        return get_active_dock_keys(self.app.cfg, class_mode=getattr(self.app, "class_mode", False))

    def layout_mode(self):
        m = self.conf.get("layout_mode", "double")
        return m if m in ("single", "double", "drawer") else "double"

    def set_layout_mode(self, mode):
        if mode not in ("single", "double", "drawer"):
            return
        if hasattr(self, "drawer_popup") and self.drawer_popup:
            self.drawer_popup.close()
        self.conf["layout_mode"] = mode
        self.resize_and_redraw()
        self.app.schedule_save()
        self.app.refresh_tray()

    def phys_size(self):
        lw, lh = calc_dock_logical_size(
            self.active_keys(),
            self.conf.get("orientation", "vertical"),
            minimized=bool(self.conf.get("minimized", False)),
            layout_mode=self.layout_mode(),
        )
        return round(lw * self.scale), round(lh * self.scale)

    def resolve_pos(self):
        import System.Windows.Forms as WF
        dw, dh = self.phys_size()
        x, y = self.conf.get("x", 2017), self.conf.get("y", 42)
        for scr in WF.Screen.AllScreens:
            wa = scr.WorkingArea
            if x + dw > wa.Left + 20 and x < wa.Right - 20 and y + dh > wa.Top + 4 and y < wa.Bottom - 16:
                return int(x), int(y)
        prim = WF.Screen.PrimaryScreen.WorkingArea
        fx = prim.Right - dw - round(32 * self.scale)
        fy = prim.Top + round(32 * self.scale)
        self.conf["x"], self.conf["y"] = int(fx), int(fy)
        return int(fx), int(fy)

    def button_screen_rect(self, key):
        """애니메이션 시작/종료 지점으로 사용할 해당 앱 버튼의 화면 물리 좌표를 반환합니다."""
        if not self.form or self.form.IsDisposed:
            return (self.conf.get("x", 400), self.conf.get("y", 40), 52, 52)
        fx, fy = self.form.Location.X, self.form.Location.Y
        dw, dh = self.phys_size()
        boxes = compute_dock_hitboxes(
            dw, dh,
            self.conf.get("orientation", "vertical"),
            self.scale,
            active_keys=self.active_keys(),
            minimized=bool(self.conf.get("minimized", False)),
            layout_mode=self.layout_mode(),
        )
        if key in boxes:
            x1, y1, x2, y2 = boxes[key]
            return (fx + x1, fy + y1, max(40, x2 - x1), max(40, y2 - y1))
        return (fx, fy, dw, dh)

    def _tooltip_text_for(self, key):
        if key == "dock_collapse":
            return "메뉴바 접기 (작은 아이콘으로)"
        if key == "dock_expand":
            return "쌤 데스크 메뉴바 펼치기"
        if key == "dock_mode":
            if getattr(self.app, "class_mode", False):
                return "수업 모드 ON (클릭 시 업무 모드 복귀)"
            return "업무 모드 (클릭 시 수업 모드 전환 · 개인창 숨김)"
        if key == "dock_settings":
            return "기능 추가 · 맞춤 설정 (+)"
        if key in DOCK_CAT_MAP:
            return f"{DOCK_CAT_MAP[key][1]} 서랍 열기"
        if key == "meal":
            sn = (self.app.cfg.get("widgets", {}).get("meal", {}).get("school_name") or "").strip()
            return f"{sn} 오늘의 급식" if sn else "오늘의 급식"
        if key == "timer":
            return "수업 비주얼 타이머 · 스톱워치"
        if key == "snippets":
            return "상용구 클립보드 · 공문서 생성"
        if key == "memo":
            return "바탕화면 메모 (포스트잇)"
        if key in WIDGETS:
            return WIDGETS[key]["title"]
        return ""

    def create_on_ui_thread(self, scale=1.0):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        self.scale = float(scale or 1.0)
        dw, dh = self.phys_size()
        dx, dy = self.resolve_pos()

        form = WF.Form()
        form.Text = DISPLAY_APP_NAME
        form.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        form.StartPosition = WF.FormStartPosition.Manual
        form.Location = SD.Point(dx, dy)
        form.Size = SD.Size(dw, dh)
        form.BackColor = SD.Color.FromArgb(255, 255, 255, 255)
        form.TopMost = bool(self.conf.get("on_top", True))
        form.ShowInTaskbar = False

        pic = WF.PictureBox()
        pic.Dock = WF.DockStyle.Fill
        pic.BackColor = SD.Color.FromArgb(255, 255, 255, 255)
        form.Controls.Add(pic)

        self.dock_tip = DockTooltipPopup()
        self.drawer_popup = DockDrawerPopup(self)
        self.zoomit_popup = ZoomItLauncherPopup(self)

        self.form = form
        self.pic = pic
        form.Show()

        self.hwnd = form.Handle.ToInt64()
        hide_from_taskbar(self.hwnd)
        apply_rounded_corners(self.hwnd)
        user32.SetWindowPos(self.hwnd, 0, dx, dy, dw, dh, SWP_NOZORDER | SWP_SHOWWINDOW)

        def hit_at(x, y):
            w_cur, h_cur = max(40, pic.Width), max(40, pic.Height)
            boxes = compute_dock_hitboxes(
                w_cur, h_cur,
                self.conf.get("orientation", "vertical"),
                self.scale,
                active_keys=self.active_keys(),
                minimized=bool(self.conf.get("minimized", False)),
                layout_mode=self.layout_mode(),
            )
            for k, (x1, y1, x2, y2) in boxes.items():
                if x1 <= x <= x2 and y1 <= y <= y2:
                    return k
            return None

        def on_move(s, e):
            if self._drag_active:
                pt = WF.Control.MousePosition
                mx = pt.X - self._drag_start_mouse[0]
                my = pt.Y - self._drag_start_mouse[1]
                thresh = round(7 * self.scale)
                if not self._drag_moved and (mx * mx + my * my) < (thresh * thresh):
                    return
                self._drag_moved = True
                nx = self._drag_start_win[0] + mx
                ny = self._drag_start_win[1] + my
                nx, ny = snap_rect_to_screen_edges(nx, ny, form.Width, form.Height, scale=self.scale)
                user32.SetWindowPos(self.hwnd, 0, nx, ny, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE)
                return

            hk = hit_at(e.X, e.Y)
            pic.Cursor = WF.Cursors.Hand if hk else WF.Cursors.SizeAll
            if hk != self.hover_key:
                self.hover_key = hk
                if hk:
                    tip_txt = self._tooltip_text_for(hk)
                    rect = self.button_screen_rect(hk)
                    self.dock_tip.show_near(
                        tip_txt,
                        rect,
                        orientation=self.conf.get("orientation", "vertical"),
                        scale=self.scale,
                    )
                else:
                    self.dock_tip.hide()
                self.redraw_ui()

        def on_leave(s, e):
            self.dock_tip.hide()
            if self.hover_key is not None:
                self.hover_key = None
                self.redraw_ui()

        def on_down(s, e):
            self.dock_tip.hide()
            if e.Button == WF.MouseButtons.Left:
                pt = WF.Control.MousePosition
                self._drag_active = True
                self._drag_moved = False
                self._clicked_key = hit_at(e.X, e.Y)
                self._drag_start_mouse = (pt.X, pt.Y)
                self._drag_start_win = (form.Location.X, form.Location.Y)

        def on_up(s, e):
            if e.Button == WF.MouseButtons.Right:
                self._show_context_menu_ui()
                return
            if e.Button != WF.MouseButtons.Left or not self._drag_active:
                return

            was_moved = self._drag_moved
            ck = self._clicked_key
            self._drag_active = False
            self._drag_moved = False
            self._clicked_key = None

            if was_moved:
                self.conf["x"] = form.Location.X
                self.conf["y"] = form.Location.Y
                self.app.schedule_save()
                return

            if ck == "dock_collapse" or ck == "dock_expand":
                if self.drawer_popup:
                    self.drawer_popup.close()
                self.toggle_minimized()
            elif ck == "dock_mode":
                if self.drawer_popup:
                    self.drawer_popup.close()
                self.app.toggle_class_mode()
            elif ck in DOCK_CAT_MAP:
                self.drawer_popup.toggle(ck, self.button_screen_rect(ck))
            else:
                self.trigger_key(ck)

        pic.MouseMove += self._keep(on_move)
        pic.MouseLeave += self._keep(on_leave)
        pic.MouseDown += self._keep(on_down)
        pic.MouseUp += self._keep(on_up)

        # 독(Dock)의 🖨️ 빠른 인쇄 아이콘에 문서 직접 드래그앤드롭 지원
        form.AllowDrop = True
        pic.AllowDrop = True

        def on_dock_drag_over(s, e):
            if not e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                e.Effect = getattr(WF.DragDropEffects, "None")
                return
            pt = pic.PointToClient(SD.Point(e.X, e.Y))
            hk = hit_at(pt.X, pt.Y)
            if hk in ("quickprint", "cat_tool"):
                e.Effect = WF.DragDropEffects.Copy
                if hk != self.hover_key:
                    self.hover_key = hk
                    rect = self.button_screen_rect(hk)
                    self.dock_tip.show_near(
                        "🖨️ 놓으면 바로 인쇄창이 열립니다!",
                        rect,
                        orientation=self.conf.get("orientation", "vertical"),
                        scale=self.scale,
                    )
                    self.redraw_ui()
            else:
                e.Effect = getattr(WF.DragDropEffects, "None")
                if self.hover_key is not None:
                    self.hover_key = None
                    self.dock_tip.hide()
                    self.redraw_ui()

        def on_dock_drag_leave(s, e):
            self.dock_tip.hide()
            if self.hover_key is not None:
                self.hover_key = None
                self.redraw_ui()

        def on_dock_drag_drop(s, e):
            self.dock_tip.hide()
            self.hover_key = None
            self.redraw_ui()
            if not e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                return
            pt = pic.PointToClient(SD.Point(e.X, e.Y))
            hk = hit_at(pt.X, pt.Y)
            if hk in ("quickprint", "cat_tool") and getattr(self.app, "quick_print", None):
                files = list(e.Data.GetData(WF.DataFormats.FileDrop))
                if files:
                    self.app.quick_print.print_dropped_files(files)

        for tgt in (form, pic):
            tgt.DragEnter += self._keep(on_dock_drag_over)
            tgt.DragOver += self._keep(on_dock_drag_over)
            tgt.DragLeave += self._keep(on_dock_drag_leave)
            tgt.DragDrop += self._keep(on_dock_drag_drop)

        self.redraw_ui()

    def trigger_key(self, ck):
        if not ck:
            return
        if ck in WEB_WIDGET_ORDER:
            self.app.widgets[ck].toggle_collapsed()
        elif ck == "quicknote" and self.app.quick_note:
            self.app.quick_note.toggle_collapsed()
        elif ck == "memo" and self.app.sticky_memo:
            self.app.sticky_memo.toggle_from_dock()
        elif ck == "timer" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_timer()
        elif ck == "timetable" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_timetable()
        elif ck == "picker" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_picker()
        elif ck == "seat" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_seat()
        elif ck == "notice" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_notice()
        elif ck == "magic" and getattr(self.app, "class_magic", None):
            self.app.class_magic.toggle()
        elif ck == "snippets" and self.app.classroom_tools:
            self.app.classroom_tools.toggle_snippets()
        elif ck == "converter" and self.app.doc_toolkit:
            self.app.doc_toolkit.toggle()
        elif ck == "quickprint" and getattr(self.app, "quick_print", None):
            self.app.quick_print.toggle()
        elif ck == "poomui" and getattr(self.app, "purchase_req", None):
            self.app.purchase_req.toggle()
        elif ck == "capture" and self.app.classroom_tools:
            self.app.classroom_tools.start_capture_to_panseo()
        elif ck == "zoomit" and getattr(self, "zoomit_popup", None):
            self.zoomit_popup.toggle(self.button_screen_rect("zoomit"))
        elif ck in TOOL_ORDER:
            self.app.tools[ck].trigger()
        elif ck == "dock_settings":
            self.app.open_setup_wizard()
        elif ck == "dock_orient":
            self.toggle_orientation()
        elif ck == "dock_pin":
            self.toggle_pin()

    def toggle_minimized(self):
        self.conf["minimized"] = not bool(self.conf.get("minimized", False))
        self.resize_and_redraw()
        self.app.schedule_save()
        self.app.refresh_tray()

    def ui(self, fn):
        from System import Action
        if self.form is None or self.form.IsDisposed:
            return
        if self.form.InvokeRequired:
            act = Action(fn)
            self._refs.append(act)
            if len(self._refs) > 250:
                self._refs = self._refs[-120:]
            self.form.BeginInvoke(act)
        else:
            fn()

    def redraw_ui(self):
        if self.pic is None or self.pic.IsDisposed:
            return
        dw, dh = self.phys_size()
        open_states = {k: not w.conf.get("collapsed", True) for k, w in self.app.widgets.items()}
        if self.app.quick_note:
            open_states["quicknote"] = bool(self.app.quick_note.visible)
        if self.app.sticky_memo:
            open_states["memo"] = bool(self.app.sticky_memo.is_active())
        if self.app.classroom_tools:
            for ck in CLASSROOM_TOOL_ORDER:
                open_states[ck] = self.app.classroom_tools.is_active(ck)
        if self.app.doc_toolkit:
            open_states["converter"] = self.app.doc_toolkit.is_active()
        if getattr(self.app, "quick_print", None):
            open_states["quickprint"] = self.app.quick_print.is_active()
        if getattr(self.app, "purchase_req", None):
            open_states["poomui"] = self.app.purchase_req.is_active()
        if getattr(self.app, "class_magic", None):
            open_states["magic"] = self.app.class_magic.is_active()
        for tk_key, tool in self.app.tools.items():
            open_states[tk_key] = tool.is_active()
        meal_school = (self.app.cfg.get("widgets", {}).get("meal", {}).get("school_name") or "").strip()
        pil_img = render_dock_pil(
            dw, dh,
            orientation=self.conf.get("orientation", "vertical"),
            scale=self.scale,
            open_states=open_states,
            dock_on_top=bool(self.conf.get("on_top", True)),
            hover_key=self.hover_key,
            active_keys=self.active_keys(),
            meal_school_name=meal_school,
            minimized=bool(self.conf.get("minimized", False)),
            class_mode=bool(getattr(self.app, "class_mode", False)),
            layout_mode=self.layout_mode(),
        )
        bmp = pil_to_net_bitmap(pil_img)
        old = self.pic.Image
        self.pic.Image = bmp
        if old is not None:
            try:
                old.Dispose()
            except Exception:
                pass

    def refresh(self):
        self.ui(self.redraw_ui)

    def resize_and_redraw(self):
        def _apply():
            if not self.hwnd:
                return
            dw, dh = self.phys_size()
            dx, dy = self.resolve_pos()
            user32.SetWindowPos(self.hwnd, 0, dx, dy, dw, dh, SWP_NOZORDER | SWP_SHOWWINDOW)
            self.hover_key = None
            self.redraw_ui()
        self.ui(_apply)

    def toggle_orientation(self):
        cur = self.conf.get("orientation", "horizontal")
        self.conf["orientation"] = "vertical" if cur == "horizontal" else "horizontal"
        self.resize_and_redraw()
        self.app.schedule_save()
        self.app.refresh_tray()

    def toggle_pin(self):
        self.conf["on_top"] = not bool(self.conf.get("on_top", True))

        def _apply():
            if self.form and not self.form.IsDisposed:
                self.form.TopMost = bool(self.conf["on_top"])
            self.redraw_ui()

        self.ui(_apply)
        self.app.schedule_save()
        self.app.refresh_tray()

    def _show_context_menu_ui(self):
        import System.Windows.Forms as WF

        menu = WF.ContextMenuStrip()
        active = self.active_keys()

        def add_item(text, callback, checked=False):
            item = WF.ToolStripMenuItem(text)
            item.Checked = bool(checked)
            item.Click += self._keep(lambda s, e: callback())
            menu.Items.Add(item)

        add_item("⚙️ 쌤 데스크 맞춤 설정 (구글·노션·학교·기능 선택)", self.app.open_setup_wizard)
        if getattr(self.app, "cloud_sync", None):
            add_item("☁️ PC 간 데이터 동기화 · 백업/복원", self.app.cloud_sync.open_dialog)
        if self.app.updater:
            add_item("🔄 업데이트 확인 (GitHub · 공유폴더)", lambda: threading.Thread(target=self.app.updater.check_now, kwargs={"manual": True}, daemon=True).start())
        add_item(
            "💼 업무 모드로 복귀 (개인 창·메모 복원)" if self.app.class_mode else "🎬 수업 모드로 전환 (개인 창·메모 숨김)",
            self.app.toggle_class_mode,
            checked=self.app.class_mode,
        )
        menu.Items.Add(WF.ToolStripSeparator())
        lm = self.layout_mode()
        add_item("📐 바 모양: 2줄 (콤팩트 · 추천)", lambda: self.set_layout_mode("double"), checked=(lm == "double"))
        add_item("📐 바 모양: 카테고리 서랍 (초미니)", lambda: self.set_layout_mode("drawer"), checked=(lm == "drawer"))
        add_item("📐 바 모양: 1줄 (슬림)", lambda: self.set_layout_mode("single"), checked=(lm == "single"))
        menu.Items.Add(WF.ToolStripSeparator())

        for k in WEB_WIDGET_ORDER:
            if k not in active:
                continue
            w = self.app.widgets[k]
            is_open = not w.conf.get("collapsed", True)
            add_item(f"{w.display_title()}  ({'열림' if is_open else '접힘'})", w.toggle_collapsed, checked=is_open)

        if "quicknote" in active and self.app.quick_note:
            qn_open = bool(self.app.quick_note.visible)
            add_item(f"노션 디지털 교무수첩  ({'열림' if qn_open else '접힘'})", self.app.quick_note.toggle_collapsed, checked=qn_open)

        if "memo" in active and self.app.sticky_memo:
            menu.Items.Add(WF.ToolStripSeparator())
            add_item("📝 메모 홈 열기", self.app.sticky_memo.show_home, checked=bool(self.app.sticky_memo.home and self.app.sticky_memo.home.is_open()))
            add_item("➕ 새 바탕화면 메모 붙이기", self.app.sticky_memo.create_new_memo)

        if self.app.classroom_tools:
            ct_active = [k for k in CLASSROOM_TOOL_ORDER if k in active]
            if ct_active:
                menu.Items.Add(WF.ToolStripSeparator())
                if "timer" in ct_active:
                    add_item("⏱️ 수업 비주얼 타이머", self.app.classroom_tools.toggle_timer, checked=self.app.classroom_tools.is_active("timer"))
                if "timetable" in ct_active:
                    add_item("🕒 우리 반 시간표 · 학사일정 D-Day", self.app.classroom_tools.toggle_timetable, checked=self.app.classroom_tools.is_active("timetable"))
                if "picker" in ct_active:
                    add_item("🎲 우리 반 학생 뽑기", self.app.classroom_tools.toggle_picker, checked=self.app.classroom_tools.is_active("picker"))
                if "seat" in ct_active:
                    add_item("🪑 자리 바꾸기 · 모둠 점수판", self.app.classroom_tools.toggle_seat, checked=self.app.classroom_tools.is_active("seat"))
                if "notice" in ct_active:
                    add_item("📋 알림장 원클릭 생성기", self.app.classroom_tools.toggle_notice, checked=self.app.classroom_tools.is_active("notice"))
                if "snippets" in ct_active:
                    add_item("✂️ 상용구 클립보드", self.app.classroom_tools.toggle_snippets, checked=self.app.classroom_tools.is_active("snippets"))

        active_tools = [tk for tk in TOOL_ORDER if tk in active]
        if active_tools:
            menu.Items.Add(WF.ToolStripSeparator())
            for tk_key in active_tools:
                if tk_key == "capture":
                    add_item("📸 화면 캡처 → 판서 보내기", lambda: self.app.classroom_tools.start_capture_to_panseo() if self.app.classroom_tools else None)
                    continue
                tool = self.app.tools[tk_key]
                act = tool.is_active()
                add_item(f"{WIDGETS[tk_key]['title']}  ({'실행중' if act else '실행'})", tool.trigger, checked=act)

        menu.Items.Add(WF.ToolStripSeparator())
        add_item("▲ 열린 창 모두 접기", self.app.collapse_all)
        add_item(
            "⇅ 세로 카드 모드로 보기" if self.conf.get("orientation") == "horizontal" else "⇄ 가로 바 모드로 보기",
            self.toggle_orientation,
        )
        add_item("📌 런처 바 항상 위에 띄우기", self.toggle_pin, checked=self.conf.get("on_top", True))
        add_item("📍 전체 위치 초기화", self.app.reset_positions)
        menu.Items.Add(WF.ToolStripSeparator())
        add_item(
            "⭐ 소통메신저 쪽지 별표 → Keep 저장",
            self.app.toggle_messenger,
            checked=self.app.cfg.get("messenger_to_keep", True),
        )
        add_item(
            "🗓 쪽지에서 일정/할 일 찾아 물어보기",
            self.app.toggle_schedule,
            checked=self.app.cfg.get("schedule_suggest", True),
        )
        add_item("🚀 윈도우 시작 시 자동 실행", self.app.toggle_autostart, checked=self.app.autostart_enabled())
        menu.Items.Add(WF.ToolStripSeparator())
        add_item("✕ 위젯 종료", self.app.quit)

        self.ctx_menu = menu
        menu.Show(WF.Control.MousePosition)


# ---------------------------------------------------------------- 전국 학교 급식 (NEIS 실시간 학교 검색 & 식단 연동 내장 앱)
DEFAULT_ATPT_CODE = "M10"       # 충청북도교육청 (기존 사용자 호환 기본값)
DEFAULT_SCHUL_CODE = "8092021"  # 증평 도안초등학교 (기존 사용자 호환 기본값)

ALLERGY_MAP = {
    "1": "난류", "2": "우유", "3": "메밀", "4": "땅콩", "5": "대두",
    "6": "밀", "7": "고등어", "8": "게", "9": "새우", "10": "돼지고기",
    "11": "복숭아", "12": "토마토", "13": "아황산류", "14": "호두",
    "15": "닭고기", "16": "쇠고기", "17": "오징어", "18": "조개류", "19": "잣",
}


def search_neis_schools(query, api_key=""):
    """NEIS 공개 학교기본정보 API로 전국 초·중·고·특수학교를 실시간 검색합니다."""
    q = (query or "").strip()
    if not q:
        return {"ok": False, "schools": [], "error": "학교 이름을 입력해 주세요."}
    params = {
        "Type": "json",
        "pIndex": 1,
        "pSize": 30,
        "SCHUL_NM": q,
    }
    if api_key:
        params["KEY"] = api_key
    url = "https://open.neis.go.kr/hub/schoolInfo?" + urllib.parse.urlencode(params)
    try:
        ctx = ssl.create_default_context()
        req = urllib.request.Request(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SsaemDesk/4.0"},
        )
        with urllib.request.urlopen(req, timeout=8, context=ctx) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception as e:
        return {"ok": False, "schools": [], "error": f"학교 검색 중 네트워크 오류가 발생했습니다. ({type(e).__name__})"}

    if "schoolInfo" not in data:
        return {"ok": True, "schools": []}

    try:
        rows = data["schoolInfo"][1]["row"]
    except (IndexError, KeyError, TypeError):
        return {"ok": True, "schools": []}

    schools = []
    for r in rows:
        schools.append({
            "schoolName": r.get("SCHUL_NM", ""),
            "officeName": r.get("ATPT_OFCDC_SC_NM", ""),
            "atptCode": r.get("ATPT_OFCDC_SC_CODE", ""),
            "schulCode": r.get("SD_SCHUL_CODE", ""),
            "address": r.get("ORG_RDNMA", "") or r.get("ORG_RDNDA", ""),
            "kind": r.get("SCHUL_KND_SC_NM", ""),
        })
    return {"ok": True, "schools": schools}


def _clean_dish_line(raw_line):
    line = raw_line.strip()
    if not line:
        return None, []
    allergy_nums = []
    match = re.search(r"\(?([0-9]+(?:\.[0-9]+)*\.?)\)?\s*$", line)
    if match:
        nums_str = match.group(1).strip(".")
        nums = [n for n in nums_str.split(".") if n.isdigit() and 1 <= int(n) <= 19]
        if nums:
            allergy_nums = nums
            line = line[:match.start()].strip()
    line = re.sub(r"^[*\-•]+\s*", "", line).strip()
    return line, allergy_nums


def fetch_meal_from_neis(ymd_str, api_key="", atpt_code="", schul_code=""):
    if not atpt_code or not schul_code:
        return {
            "status": "unconfigured",
            "meals": [],
            "message": "아직 근무하시는 학교가 선택되지 않았습니다.\n아래 버튼이나 런처 바의 [설정]에서 학교를 검색해 선택해 주세요.",
        }
    params = {
        "Type": "json",
        "ATPT_OFCDC_SC_CODE": atpt_code,
        "SD_SCHUL_CODE": schul_code,
        "MLSV_YMD": ymd_str,
    }
    if api_key:
        params["KEY"] = api_key
    url = "https://open.neis.go.kr/hub/mealServiceDietInfo?" + urllib.parse.urlencode(params)
    try:
        ctx = ssl.create_default_context()
        req = urllib.request.Request(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SsaemDesk/4.0"},
        )
        with urllib.request.urlopen(req, timeout=8, context=ctx) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception as e:
        return {
            "status": "error",
            "meals": [],
            "message": f"인터넷 연결을 확인해주세요.\n({type(e).__name__})",
        }

    if "mealServiceDietInfo" not in data:
        result = data.get("RESULT", {})
        if result.get("CODE") == "INFO-200":
            return {
                "status": "empty",
                "meals": [],
                "message": "등록된 급식 메뉴가 없습니다.\n(주말·공휴일·방학 또는 식단 미등록)",
            }
        return {
            "status": "error",
            "meals": [],
            "message": result.get("MESSAGE", "급식 정보를 불러오지 못했습니다."),
        }

    try:
        rows = data["mealServiceDietInfo"][1]["row"]
    except (IndexError, KeyError, TypeError):
        return {"status": "empty", "meals": [], "message": "급식 데이터 형식을 읽지 못했습니다."}

    meals = []
    for row in rows:
        raw_ddish = row.get("DDISH_NM", "")
        parts = re.split(r"<br\s*/?>|\n", raw_ddish, flags=re.IGNORECASE)
        dishes = []
        for p in parts:
            name, allergies = _clean_dish_line(p)
            if name:
                dishes.append({
                    "name": name,
                    "allergies": allergies,
                    "allergy_names": [ALLERGY_MAP.get(a, a) for a in allergies],
                })
        meals.append({
            "type": row.get("MMEAL_SC_NM", "중식"),
            "dishes": dishes,
            "cal": row.get("CAL_INFO", ""),
        })
    return {"status": "ok", "meals": meals, "message": ""}


class MealApi:
    """급식 위젯 WebView2에서 호출하는 Python API."""

    def __init__(self, managed_widget):
        self._w = managed_widget
        self._lock = threading.Lock()
        self._cache = self._load_initial_cache()

    def _load_initial_cache(self):
        cache = {}
        for p in (LEGACY_MEAL_CACHE, MEAL_CACHE_PATH):
            if os.path.exists(p):
                try:
                    with open(p, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    if isinstance(d, dict):
                        cache.update(d)
                except Exception:
                    pass
        return cache

    def _save_cache(self):
        try:
            os.makedirs(DATA_DIR, exist_ok=True)
            with open(MEAL_CACHE_PATH, "w", encoding="utf-8") as f:
                json.dump(self._cache, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def get_init_prefs(self):
        return {
            "show_allergy": bool(self._w.conf.get("show_allergy", False)),
            "today": datetime.date.today().isoformat(),
            "school_name": (self._w.conf.get("school_name") or "").strip(),
        }

    def set_show_allergy(self, show):
        self._w.conf["show_allergy"] = bool(show)
        self._w.app.schedule_save()
        return {"show_allergy": self._w.conf["show_allergy"]}

    def open_settings(self):
        self._w.app.open_setup_wizard()
        return True

    def get_meal(self, ymd, force=False):
        ymd = str(ymd).replace("-", "").strip()
        atpt = (self._w.conf.get("atpt_code") or "").strip()
        schul = (self._w.conf.get("schul_code") or "").strip()
        if not atpt or not schul:
            return fetch_meal_from_neis(ymd, "", "", "")

        cache_key = f"{atpt}:{schul}:{ymd}"
        with self._lock:
            hit = None
            if not force:
                if cache_key in self._cache and self._cache[cache_key].get("status") == "ok":
                    hit = dict(self._cache[cache_key])
                elif schul == DEFAULT_SCHUL_CODE and ymd in self._cache and self._cache[ymd].get("status") == "ok":
                    hit = dict(self._cache[ymd])
            if hit:
                for m in hit.get("meals", []):
                    for d in m.get("dishes", []):
                        if "allergy_names" not in d:
                            d["allergy_names"] = [ALLERGY_MAP.get(a, a) for a in d.get("allergies", [])]
                hit["updated_at"] = datetime.datetime.now().strftime("%H:%M")
                return hit

        res = fetch_meal_from_neis(ymd, self._w.conf.get("api_key", ""), atpt_code=atpt, schul_code=schul)
        res["updated_at"] = datetime.datetime.now().strftime("%H:%M")
        if res.get("status") == "ok":
            with self._lock:
                self._cache[cache_key] = res
                self._save_cache()
        return res


MEAL_HTML = r"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<style>
  :root { color-scheme: light; }
  * { box-sizing: border-box; user-select: none; }
  html, body {
    margin: 0; padding: 0; height: 100%; background: #ffffff;
    font-family: 'Malgun Gothic', 'Segoe UI', sans-serif; color: #1e293b;
    display: flex; flex-direction: column; overflow: hidden;
  }
  .school-sub {
    background: #0f766e; color: #e6fffa; padding: 6px 14px 8px;
    font-size: 12.5px; font-weight: 700; display: flex; align-items: center; justify-content: space-between; gap: 6px;
  }
  .school-cfg-btn {
    background: rgba(255,255,255,0.16); color: #f0fdfa; border: none; border-radius: 5px;
    padding: 2px 8px; font: 700 11px 'Malgun Gothic', sans-serif; cursor: pointer;
  }
  .school-cfg-btn:hover { background: rgba(255,255,255,0.28); }
  .nav {
    background: #f0fdfa; border-bottom: 1px solid #e2e8f0;
    height: 44px; padding: 0 12px; display: flex; align-items: center; gap: 6px; flex-shrink: 0;
  }
  .nav-arrow {
    background: #ccfbf1; color: #0f766e; border: none; border-radius: 6px;
    width: 32px; height: 28px; font: 700 12px 'Malgun Gothic', sans-serif;
    cursor: pointer; transition: background .12s;
  }
  .nav-arrow:hover { background: #99f6e4; }
  .date-txt {
    flex: 1; text-align: center; font-size: 13.5px; font-weight: 700; color: #134e4a;
    letter-spacing: -0.2px;
  }
  .today-btn {
    background: #0d9488; color: #ffffff; border: none; border-radius: 6px;
    height: 28px; padding: 0 10px; font: 700 11.5px 'Malgun Gothic', sans-serif;
    cursor: pointer; transition: background .12s;
  }
  .today-btn:hover { background: #0f766e; }
  .body {
    flex: 1; overflow-y: auto; padding: 14px 18px; background: #ffffff;
  }
  .badges {
    display: flex; align-items: center; justify-content: space-between; margin-bottom: 12px;
  }
  .badge-type {
    background: #fef3c7; color: #b45309; font-size: 12px; font-weight: 700;
    padding: 4px 10px; border-radius: 6px;
  }
  .badge-cal {
    background: #dcfce7; color: #15803d; font-size: 12px; font-weight: 700;
    padding: 4px 10px; border-radius: 6px;
  }
  .dish-list { list-style: none; margin: 0; padding: 0; }
  .dish-item {
    display: flex; align-items: baseline; gap: 8px; padding: 6px 2px;
    font-size: 14.5px; font-weight: 700; color: #1e293b;
  }
  .bullet { color: #0d9488; font-size: 15px; font-weight: 900; line-height: 1; }
  .allergy {
    font-size: 11px; font-weight: 500; color: #94a3b8; cursor: help;
  }
  .empty-box {
    background: #f8fafc; border-radius: 10px; padding: 28px 16px; margin-top: 8px;
    text-align: center; color: #475569;
  }
  .empty-ico { font-size: 28px; margin-bottom: 8px; }
  .empty-msg { font-size: 12.5px; line-height: 1.55; white-space: pre-line; margin-bottom: 14px; }
  .action-btn {
    background: #0f766e; color: #ffffff; border: none; border-radius: 7px;
    padding: 7px 14px; font: 700 12px 'Malgun Gothic', sans-serif; cursor: pointer;
  }
  .action-btn:hover { background: #115e59; }
  .footer {
    height: 34px; background: #f8fafc; border-top: 1px solid #f1f5f9;
    padding: 0 12px; display: flex; align-items: center; justify-content: space-between; flex-shrink: 0;
  }
  .allergy-toggle {
    background: transparent; border: none; color: #64748b; font: 600 11px 'Malgun Gothic', sans-serif;
    cursor: pointer; padding: 4px 6px; border-radius: 4px;
  }
  .allergy-toggle:hover { background: #e2e8f0; color: #334155; }
  .status { font-size: 11px; color: #94a3b8; }
</style>
</head>
<body>
  <div class="school-sub">
    <span id="schoolTitleLbl">🏫 오늘의 급식</span>
    <button class="school-cfg-btn" id="schoolCfgBtn" title="학교 변경">학교 변경</button>
  </div>
  <div class="nav">
    <button class="nav-arrow" id="prevBtn" title="이전 날">◀</button>
    <div class="date-txt" id="dateLbl">불러오는 중...</div>
    <button class="nav-arrow" id="nextBtn" title="다음 날">▶</button>
    <button class="today-btn" id="todayBtn">오늘</button>
  </div>
  <div class="body" id="bodyArea"></div>
  <div class="footer">
    <button class="allergy-toggle" id="allergyBtn">알레르기 번호 표시</button>
    <span class="status" id="statusLbl">NEIS 실시간 연동</span>
  </div>
<script>
(function() {
  const WK = ['일', '월', '화', '수', '목', '금', '토'];
  let curDate = new Date();
  let realTodayStr = fmtIso(new Date());
  let showAllergy = false;
  let lastResult = null;
  let lastAutoRefreshKey = '';

  function pad(n) { return String(n).padStart(2, '0'); }
  function fmtIso(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function fmtYmd(d) { return d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()); }
  function addDays(d, n) { const r = new Date(d); r.setDate(r.getDate() + n); return r; }

  function setSchoolBanner(name) {
    const clean = (name || '').trim();
    document.getElementById('schoolTitleLbl').textContent = clean ? ('🏫 ' + clean + ' 오늘의 급식') : '🏫 학교를 설정해 주세요';
  }

  function formatLabel(d) {
    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const target = new Date(d.getFullYear(), d.getMonth(), d.getDate());
    const diff = Math.round((target - today) / 86400000);
    let suffix = '';
    if (diff === 0) suffix = ' · 오늘';
    else if (diff === 1) suffix = ' · 내일';
    else if (diff === -1) suffix = ' · 어제';
    return d.getFullYear() + '. ' + pad(d.getMonth() + 1) + '. ' + pad(d.getDate()) + ' (' + WK[d.getDay()] + ')' + suffix;
  }

  function syncAllergyBtn() {
    document.getElementById('allergyBtn').textContent = showAllergy ? '알레르기 번호 숨기기' : '알레르기 번호 표시';
  }

  function render(res) {
    lastResult = res;
    const body = document.getElementById('bodyArea');
    body.textContent = '';
    if (res.updated_at) {
      document.getElementById('statusLbl').textContent = '업데이트 ' + res.updated_at;
    }

    if (res.status === 'ok' && res.meals && res.meals.length > 0) {
      const meal = res.meals[0];
      const badges = document.createElement('div');
      badges.className = 'badges';

      const bType = document.createElement('span');
      bType.className = 'badge-type';
      bType.textContent = '🍱 ' + (meal.type || '중식');
      badges.appendChild(bType);

      if (meal.cal) {
        const bCal = document.createElement('span');
        bCal.className = 'badge-cal';
        bCal.textContent = '🔥 ' + meal.cal;
        badges.appendChild(bCal);
      }
      body.appendChild(badges);

      const ul = document.createElement('ul');
      ul.className = 'dish-list';
      (meal.dishes || []).forEach(item => {
        const li = document.createElement('li');
        li.className = 'dish-item';
        const bul = document.createElement('span');
        bul.className = 'bullet';
        bul.textContent = '•';
        const nm = document.createElement('span');
        nm.textContent = item.name;
        li.append(bul, nm);

        if (showAllergy && item.allergies && item.allergies.length) {
          const al = document.createElement('span');
          al.className = 'allergy';
          al.textContent = '(' + item.allergies.join('.') + ')';
          if (item.allergy_names && item.allergy_names.length) {
            al.title = item.allergy_names.join(', ');
          }
          li.appendChild(al);
        }
        ul.appendChild(li);
      });
      body.appendChild(ul);
    } else {
      const box = document.createElement('div');
      box.className = 'empty-box';
      const ico = document.createElement('div');
      ico.className = 'empty-ico';
      ico.textContent = res.status === 'unconfigured' ? '🏫' : (res.status === 'empty' ? '🗓️' : '⚠️');
      const msg = document.createElement('div');
      msg.className = 'empty-msg';
      msg.textContent = res.message || '급식 정보가 없습니다.';
      const btn = document.createElement('button');
      btn.className = 'action-btn';
      if (res.status === 'unconfigured') {
        btn.textContent = '우리 학교 검색·설정하기 ▶';
        btn.onclick = () => window.pywebview && window.pywebview.api && window.pywebview.api.open_settings();
      } else if (res.status === 'empty') {
        btn.textContent = '다음 등교일 급식 보기 ▶';
        btn.onclick = () => {
          let d = addDays(curDate, 1);
          while (d.getDay() === 0 || d.getDay() === 6) d = addDays(d, 1);
          curDate = d;
          loadDate(false);
        };
      } else {
        btn.textContent = '다시 시도';
        btn.onclick = () => loadDate(true);
      }
      box.append(ico, msg, btn);
      body.appendChild(box);
    }
  }

  async function loadDate(force) {
    document.getElementById('dateLbl').textContent = formatLabel(curDate);
    document.getElementById('statusLbl').textContent = '조회 중...';
    if (!window.pywebview || !window.pywebview.api) return;
    try {
      const res = await window.pywebview.api.get_meal(fmtYmd(curDate), !!force);
      render(res);
    } catch (e) {
      render({status: 'error', meals: [], message: '식단 조회 중 오류가 발생했습니다.'});
    }
  }

  window.__mealGoToday = function() {
    curDate = new Date();
    loadDate(false);
  };
  window.__mealForceRefresh = function() {
    loadDate(true);
  };
  window.__mealUpdateSchool = function(schoolName) {
    setSchoolBanner(schoolName);
    loadDate(true);
  };

  document.getElementById('schoolCfgBtn').onclick = () => {
    if (window.pywebview && window.pywebview.api) window.pywebview.api.open_settings();
  };
  document.getElementById('prevBtn').onclick = () => { curDate = addDays(curDate, -1); loadDate(false); };
  document.getElementById('nextBtn').onclick = () => { curDate = addDays(curDate, 1); loadDate(false); };
  document.getElementById('todayBtn').onclick = () => window.__mealGoToday();
  document.getElementById('allergyBtn').onclick = async () => {
    showAllergy = !showAllergy;
    syncAllergyBtn();
    if (lastResult) render(lastResult);
    if (window.pywebview && window.pywebview.api) {
      await window.pywebview.api.set_show_allergy(showAllergy);
    }
  };

  async function start() {
    if (window.pywebview && window.pywebview.api) {
      const prefs = await window.pywebview.api.get_init_prefs();
      showAllergy = !!prefs.show_allergy;
      setSchoolBanner(prefs.school_name);
      syncAllergyBtn();
      await loadDate(false);
    }
  }

  if (window.pywebview && window.pywebview.api) start();
  else window.addEventListener('pywebviewready', start);

  // 자정 날짜 자동 전환 및 아침 7시·8시 최신 식단 새로고침
  setInterval(() => {
    const now = new Date();
    const nowIso = fmtIso(now);
    if (nowIso !== realTodayStr) {
      const wasViewingToday = (fmtIso(curDate) === realTodayStr);
      realTodayStr = nowIso;
      if (wasViewingToday) {
        curDate = now;
        loadDate(true);
      } else {
        document.getElementById('dateLbl').textContent = formatLabel(curDate);
      }
    }
    if ((now.getHours() === 7 || now.getHours() === 8) && now.getMinutes() === 0) {
      const key = nowIso + ':' + now.getHours();
      if (lastAutoRefreshKey !== key) {
        lastAutoRefreshKey = key;
        if (fmtIso(curDate) === nowIso) loadDate(true);
      }
    }
  }, 45000);
})();
</script>
</body>
</html>
"""

MORNING_EMPTY_HTML = r"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8">
<style>
  body { margin: 0; height: 100vh; display: flex; align-items: center; justify-content: center;
         background: #f8fafc; font-family: 'Malgun Gothic', sans-serif; color: #334155; }
  .card { background: #fff; border: 1px solid #e2e8f0; border-radius: 14px; padding: 28px 24px;
          max-width: 320px; text-align: center; box-shadow: 0 6px 20px rgba(15,23,42,.05); }
  h2 { margin: 8px 0 10px; font-size: 16px; color: #166534; }
  p { margin: 0 0 16px; font-size: 12.5px; line-height: 1.6; color: #64748b; }
  button { background: #2e9e5b; color: #fff; border: none; border-radius: 8px; padding: 9px 16px;
           font: 700 12.5px 'Malgun Gothic', sans-serif; cursor: pointer; }
  button:hover { background: #25854b; }
</style></head>
<body>
  <div class="card">
    <div style="font-size:32px;">🌱</div>
    <h2>아침활동 링크를 설정해 주세요</h2>
    <p>학급에서 사용하는 아침활동 웹페이지(패들렛, 타이머, 구글 사이트 등) 주소를 [설정]에서 입력하면 원클릭으로 열립니다.</p>
    <button onclick="window.pywebview && window.pywebview.api && window.pywebview.api.open_settings()">맞춤 설정 열기</button>
  </div>
</body></html>
"""


class MorningEmptyApi:
    def __init__(self, app):
        self._app = app

    def open_settings(self):
        self._app.open_setup_wizard()
        return True


# ---------------------------------------------------------------- 개별 확장형 위젯 창 (Calendar / Keep / Tasks / 아침활동 / 급식)
class ManagedWidget:
    def __init__(self, app, key):
        self.app = app
        self.key = key
        self.meta = WIDGETS[key]
        self.conf = app.cfg["widgets"][key]
        self.title = f"{self.meta['title']} · 통합위젯"

        self.form = None
        self.wv = None
        self.hwnd = None
        self.scale = 1.0
        self.setup_done = threading.Event()

        self.header_box = None
        self.footer_box = None
        self.left_grip = None
        self.right_grip = None
        self.hover_btn = None

        self._anim_lock = threading.Lock()
        self._refs = []
        self._drag_active = False
        self._drag_moved = False
        self._drag_start_mouse = (0, 0)
        self._drag_start_win = (0, 0)
        self._resize_mode = None
        self._resize_start_mouse = (0, 0)
        self._resize_start_rect = (0, 0, 0, 0)

        init_x = PARK_X if self.conf.get("collapsed", True) else self.conf["x"]
        init_y = PARK_Y if self.conf.get("collapsed", True) else self.conf["y"]
        is_meal = bool(self.meta.get("is_local_meal"))
        self.meal_api = MealApi(self) if is_meal else None

        win_kwargs = dict(
            x=init_x,
            y=init_y,
            width=max(MIN_WIN_W, int(self.conf["width"])),
            height=max(MIN_WIN_H, int(self.conf["height"])),
            min_size=(MIN_WIN_W, MIN_WIN_H),
            frameless=True,
            easy_drag=False,
            on_top=False,
            focus=not self.conf.get("collapsed", True),
            background_color="#FFFFFF",
            text_select=True,
            zoomable=True,
        )
        if app.test_mode:
            self.window = webview.create_window(self.title, url="about:blank", **win_kwargs)
        elif is_meal:
            self.window = webview.create_window(self.title, html=MEAL_HTML, js_api=self.meal_api, **win_kwargs)
        elif not (self.conf.get("url") or "").strip():
            self.window = webview.create_window(
                self.title, html=MORNING_EMPTY_HTML, js_api=MorningEmptyApi(app), **win_kwargs
            )
        else:
            self.window = webview.create_window(self.title, url=self.conf["url"], **win_kwargs)

        self.window.events.shown += self._on_shown

    def display_title(self):
        if self.key == "meal":
            sn = (self.conf.get("school_name") or "").strip()
            return f"{sn} 오늘의 급식" if sn else "오늘의 급식"
        return self.meta["title"]

    def display_short_title(self):
        if self.key == "meal":
            sn = (self.conf.get("school_name") or "").strip()
            if sn:
                short_sn = sn.replace("초등학교", "초").replace("중학교", "중").replace("고등학교", "고")
                return f"{short_sn} 급식"
        return self.meta.get("header_short", self.meta["short"])

    def apply_url(self, new_url):
        clean = (new_url or "").strip()
        self.conf["url"] = clean
        try:
            if clean:
                self.window.load_url(clean)
            else:
                self.window.load_html(MORNING_EMPTY_HTML)
        except Exception:
            pass

    def refresh_school_info(self):
        self._ui(self._redraw_header_ui)
        sn = (self.conf.get("school_name") or "").strip()
        js = f"window.__mealUpdateSchool && window.__mealUpdateSchool({json.dumps(sn, ensure_ascii=False)})"
        threading.Thread(target=lambda: self._safe_eval_js(js), daemon=True).start()

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def _ui(self, fn):
        from System import Action
        if self.form is None or self.form.IsDisposed:
            return
        if self.form.InvokeRequired:
            act = Action(fn)
            self._refs.append(act)
            if len(self._refs) > 200:
                self._refs = self._refs[-100:]
            self.form.BeginInvoke(act)
        else:
            fn()

    def _ui_sync(self, fn):
        from System import Action
        if self.form is None or self.form.IsDisposed:
            return
        if self.form.InvokeRequired:
            act = Action(fn)
            self.form.Invoke(act)
        else:
            fn()

    def _resolve_open_rect(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        w = max(round(MIN_WIN_W * self.scale), int(self.conf.get("width", self.meta["width"])))
        h = max(round(MIN_WIN_H * self.scale), int(self.conf.get("height", self.meta["height"])))
        x = int(self.conf.get("x", self.meta["x"]))
        y = int(self.conf.get("y", self.meta["y"]))

        scr = WF.Screen.FromPoint(SD.Point(x + 80, y + 40))
        wa = scr.WorkingArea
        margin = round(6 * self.scale)
        w = min(w, wa.Width - margin * 2)
        h = min(h, wa.Height - margin * 2)
        x = max(wa.Left - 6, min(x, wa.Right - w + 6))
        y = max(wa.Top, min(y, wa.Bottom - h + 6))
        return x, y, w, h

    def _redraw_header_ui(self):
        if self.header_box is None or self.header_box.IsDisposed:
            return
        w = max(280, self.header_box.Width or int(self.conf.get("width", 500)))
        h = round(HEADER_LOGICAL_H * self.scale)
        pil_img = render_win_header_pil(
            self.key, w, h, scale=self.scale,
            hover_btn=self.hover_btn,
            on_top=bool(self.conf.get("on_top", True)),
            custom_title=self.display_title(),
            custom_short=self.display_short_title(),
        )
        bmp = pil_to_net_bitmap(pil_img)
        old = self.header_box.Image
        self.header_box.Image = bmp
        if old is not None:
            try:
                old.Dispose()
            except Exception:
                pass

    def _redraw_footer_ui(self):
        if self.footer_box is None or self.footer_box.IsDisposed:
            return
        w = max(200, self.footer_box.Width or int(self.conf.get("width", 500)))
        h = round(FOOTER_LOGICAL_H * self.scale)
        bmp = pil_to_net_bitmap(render_win_footer_pil(w, h, scale=self.scale))
        old = self.footer_box.Image
        self.footer_box.Image = bmp
        if old is not None:
            try:
                old.Dispose()
            except Exception:
                pass

    def _apply_topmost_ui(self):
        if self.form is None or self.form.IsDisposed:
            return
        want = bool(self.conf.get("on_top", True)) and not bool(self.conf.get("collapsed", True))
        self.form.TopMost = want

    def _on_shown(self):
        for _ in range(50):
            if getattr(self.window, "native", None) is not None:
                self.form = self.window.native
                break
            time.sleep(0.05)
        if self.form is not None:
            self._ui_sync(self._setup_chrome_ui)
        self.setup_done.set()

    def _setup_chrome_ui(self):
        try:
            import System.Drawing as SD
            import System.Windows.Forms as WF

            self.wv = self.form.webview
            self.scale = float(getattr(self.form, "_scale", 1.0) or 1.0)
            self.hwnd = self.form.Handle.ToInt64()

            hide_from_taskbar(self.hwnd)
            apply_rounded_corners(self.hwnd)

            hdr_h = round(HEADER_LOGICAL_H * self.scale)
            ftr_h = round(FOOTER_LOGICAL_H * self.scale)
            side_w = max(4, round(SIDE_BORDER_LOGICAL_W * self.scale))

            header = WF.PictureBox()
            header.Dock = WF.DockStyle.Top
            header.Height = hdr_h
            header.BackColor = SD.Color.FromArgb(255, 32, 33, 36)

            footer = WF.PictureBox()
            footer.Dock = WF.DockStyle.Bottom
            footer.Height = ftr_h
            footer.BackColor = SD.Color.FromArgb(255, 32, 33, 36)

            left_grip = WF.Panel()
            left_grip.Dock = WF.DockStyle.Left
            left_grip.Width = side_w
            left_grip.BackColor = SD.Color.FromArgb(255, 32, 33, 36)
            left_grip.Cursor = WF.Cursors.SizeWE

            right_grip = WF.Panel()
            right_grip.Dock = WF.DockStyle.Right
            right_grip.Width = side_w
            right_grip.BackColor = SD.Color.FromArgb(255, 32, 33, 36)
            right_grip.Cursor = WF.Cursors.SizeWE

            self.header_box = header
            self.footer_box = footer
            self.left_grip = left_grip
            self.right_grip = right_grip

            self.form.Controls.Add(left_grip)
            self.form.Controls.Add(right_grip)
            self.form.Controls.Add(footer)
            self.form.Controls.Add(header)

            self.left_grip.SendToBack()
            self.right_grip.SendToBack()
            self.footer_box.SendToBack()
            self.header_box.SendToBack()
            self.wv.BringToFront()
            self.form.PerformLayout()

            # --- 상단 헤더 이벤트
            def hit_btn(x, y):
                btns = compute_win_header_buttons(header.Width, header.Height, scale=self.scale)
                for name, (x1, y1, x2, y2) in btns.items():
                    if x1 <= x <= x2 and y1 <= y <= y2:
                        return name
                return None

            def on_hdr_move(s, e):
                if self._drag_active:
                    pt = WF.Control.MousePosition
                    dx = pt.X - self._drag_start_mouse[0]
                    dy = pt.Y - self._drag_start_mouse[1]
                    thresh = round(6 * self.scale)
                    if not self._drag_moved and (dx * dx + dy * dy) < (thresh * thresh):
                        return
                    self._drag_moved = True
                    nx = self._drag_start_win[0] + dx
                    ny = self._drag_start_win[1] + dy
                    nx, ny = snap_rect_to_screen_edges(nx, ny, self.form.Width, self.form.Height, scale=self.scale)
                    user32.SetWindowPos(
                        self.hwnd, 0,
                        nx, ny,
                        0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
                    )
                    return
                hb = hit_btn(e.X, e.Y)
                header.Cursor = WF.Cursors.Hand if hb else WF.Cursors.SizeAll
                if hb != self.hover_btn:
                    self.hover_btn = hb
                    self._redraw_header_ui()

            def on_hdr_leave(s, e):
                if self.hover_btn is not None:
                    self.hover_btn = None
                    self._redraw_header_ui()

            def on_hdr_down(s, e):
                if e.Button == WF.MouseButtons.Left and hit_btn(e.X, e.Y) is None:
                    pt = WF.Control.MousePosition
                    self._drag_active = True
                    self._drag_moved = False
                    self._drag_start_mouse = (pt.X, pt.Y)
                    self._drag_start_win = (self.form.Location.X, self.form.Location.Y)

            def on_hdr_up(s, e):
                if e.Button != WF.MouseButtons.Left:
                    return
                if self._drag_active:
                    moved = self._drag_moved
                    self._drag_active = False
                    self._drag_moved = False
                    if moved and self.form.Location.X > -5000:
                        self.conf["x"] = self.form.Location.X
                        self.conf["y"] = self.form.Location.Y
                        self.app.schedule_save()
                    return

                hb = hit_btn(e.X, e.Y)
                if hb == "collapse":
                    self.set_collapsed(True)
                elif hb == "pin":
                    self.toggle_on_top()
                elif hb == "reload":
                    self.reload_page()
                elif hb == "home":
                    self.go_home()

            def on_hdr_dbl(s, e):
                if hit_btn(e.X, e.Y) is None:
                    self.set_collapsed(True)

            header.MouseMove += self._keep(on_hdr_move)
            header.MouseLeave += self._keep(on_hdr_leave)
            header.MouseDown += self._keep(on_hdr_down)
            header.MouseUp += self._keep(on_hdr_up)
            header.DoubleClick += self._keep(on_hdr_dbl)

            # --- 리사이즈 이벤트 (하단 & 좌/우 테두리)
            def begin_resize(mode):
                pt = WF.Control.MousePosition
                self._resize_mode = mode
                self._resize_start_mouse = (pt.X, pt.Y)
                self._resize_start_rect = (
                    self.form.Location.X, self.form.Location.Y,
                    self.form.Width, self.form.Height,
                )

            def update_resize():
                if not self._resize_mode:
                    return
                pt = WF.Control.MousePosition
                dx = pt.X - self._resize_start_mouse[0]
                dy = pt.Y - self._resize_start_mouse[1]
                rx, ry, rw, rh = self._resize_start_rect
                min_w = round(MIN_WIN_W * self.scale)
                min_h = round(MIN_WIN_H * self.scale)
                nx, ny, nw, nh = rx, ry, rw, rh
                if "s" in self._resize_mode:
                    nh = max(min_h, rh + dy)
                if "e" in self._resize_mode:
                    nw = max(min_w, rw + dx)
                elif "w" in self._resize_mode:
                    nw = max(min_w, rw - dx)
                    nx = rx + (rw - nw)
                user32.SetWindowPos(self.hwnd, 0, nx, ny, nw, nh, SWP_NOZORDER | SWP_NOACTIVATE)

            def end_resize():
                if not self._resize_mode:
                    return
                self._resize_mode = None
                if self.form.Location.X > -5000:
                    self.conf["x"] = self.form.Location.X
                    self.conf["y"] = self.form.Location.Y
                    self.conf["width"] = self.form.Width
                    self.conf["height"] = self.form.Height
                    self.app.schedule_save()
                self._redraw_header_ui()
                self._redraw_footer_ui()

            def ftr_mode(x):
                c = round(36 * self.scale)
                if x >= footer.Width - c:
                    return "se"
                if x <= c:
                    return "sw"
                return "s"

            def on_ftr_move(s, e):
                if self._resize_mode:
                    update_resize()
                    return
                m = ftr_mode(e.X)
                footer.Cursor = WF.Cursors.SizeNWSE if m == "se" else (WF.Cursors.SizeNESW if m == "sw" else WF.Cursors.SizeNS)

            footer.MouseMove += self._keep(on_ftr_move)
            footer.MouseDown += self._keep(lambda s, e: begin_resize(ftr_mode(e.X)) if e.Button == WF.MouseButtons.Left else None)
            footer.MouseUp += self._keep(lambda s, e: end_resize())

            def bind_side(grip, code):
                def s_move(s, e):
                    if self._resize_mode:
                        update_resize()
                        return
                    ch = round(40 * self.scale)
                    if e.Y >= grip.Height - ch:
                        grip.Cursor = WF.Cursors.SizeNESW if code == "w" else WF.Cursors.SizeNWSE
                    else:
                        grip.Cursor = WF.Cursors.SizeWE

                def s_down(s, e):
                    if e.Button == WF.MouseButtons.Left:
                        ch = round(40 * self.scale)
                        begin_resize(("s" + code) if e.Y >= grip.Height - ch else code)

                grip.MouseMove += self._keep(s_move)
                grip.MouseDown += self._keep(s_down)
                grip.MouseUp += self._keep(lambda s, e: end_resize())

            bind_side(left_grip, "w")
            bind_side(right_grip, "e")

            def on_resize(s, e):
                if not self.conf.get("collapsed", True) and not self._anim_lock.locked():
                    self._redraw_header_ui()
                    self._redraw_footer_ui()

            self.form.Resize += self._keep(on_resize)

            # 초기 배치
            ex, ey, ew, eh = self._resolve_open_rect()
            if self.conf.get("collapsed", True):
                user32.SetWindowPos(self.hwnd, 0, PARK_X, PARK_Y, ew, eh, SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW)
            else:
                user32.SetWindowPos(self.hwnd, 0, ex, ey, ew, eh, SWP_NOZORDER | SWP_SHOWWINDOW)
            self._redraw_header_ui()
            self._redraw_footer_ui()
            self._apply_topmost_ui()
        except Exception:
            log_error(traceback.format_exc())

    def _animate(self, r0, r1, steps=7, duration=0.11):
        x0, y0, w0, h0 = r0
        x1, y1, w1, h1 = r1
        flags = SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW
        for i in range(1, steps + 1):
            t = i / steps
            ease = 1.0 - (1.0 - t) ** 3
            user32.SetWindowPos(
                self.hwnd, 0,
                round(x0 + (x1 - x0) * ease),
                round(y0 + (y1 - y0) * ease),
                round(w0 + (w1 - w0) * ease),
                round(h0 + (h1 - h0) * ease),
                flags,
            )
            time.sleep(duration / steps)

    def toggle_collapsed(self):
        self.set_collapsed(not bool(self.conf.get("collapsed", True)))

    def set_collapsed(self, make_collapsed):
        threading.Thread(target=self._collapsed_worker, args=(bool(make_collapsed),), daemon=True).start()

    def _collapsed_worker(self, make_collapsed):
        self.setup_done.wait(10)
        if not self.hwnd:
            return
        with self._anim_lock:
            if bool(self.conf.get("collapsed", True)) == make_collapsed:
                if not make_collapsed:
                    user32.SetForegroundWindow(self.hwnd)
                return

            btn_rect = self.app.dock.button_screen_rect(self.key) if self.app.dock else (400, 40, 180, 46)
            if not make_collapsed:
                # [펼치기] 런처 바 버튼 위치에서 부드럽게 확대
                ex, ey, ew, eh = self._resolve_open_rect()
                self.conf["collapsed"] = False
                self.app.dock.refresh()
                self._animate(btn_rect, (ex, ey, ew, eh))
                self._ui_sync(lambda: (self._apply_topmost_ui(), self._redraw_header_ui(), self._redraw_footer_ui()))
                user32.SetForegroundWindow(self.hwnd)
            else:
                # [접기] 현재 크기/위치 저장 후 런처 바 안으로 쏙 축소하고 화면 밖 대기
                if self.form and not self.form.IsDisposed and self.form.Location.X > -5000:
                    cur_x, cur_y = self.form.Location.X, self.form.Location.Y
                    cur_w, cur_h = self.form.Width, self.form.Height
                    if cur_w >= round(MIN_WIN_W * self.scale) and cur_h >= round(MIN_WIN_H * self.scale):
                        self.conf["x"], self.conf["y"] = cur_x, cur_y
                        self.conf["width"], self.conf["height"] = cur_w, cur_h
                else:
                    cur_x, cur_y, cur_w, cur_h = self._resolve_open_rect()

                self.conf["collapsed"] = True
                self.hover_btn = None
                self._ui_sync(self._apply_topmost_ui)
                self.app.dock.refresh()
                self._animate((cur_x, cur_y, cur_w, cur_h), btn_rect)
                # 다음번 펼칠 때 레이아웃 리플로우가 없도록 원래 크기로 화면 밖 파킹
                user32.SetWindowPos(
                    self.hwnd, 0, PARK_X, PARK_Y, cur_w, cur_h,
                    SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
                )
                if self.app.dock and self.app.dock.hwnd:
                    user32.SetForegroundWindow(self.app.dock.hwnd)

            self.app.schedule_save()
            self.app.refresh_tray()

    def toggle_on_top(self):
        self.conf["on_top"] = not bool(self.conf.get("on_top", True))
        self._ui(lambda: (self._apply_topmost_ui(), self._redraw_header_ui()))
        self.app.schedule_save()
        self.app.refresh_tray()

    def reload_page(self):
        if self.meta.get("is_local_meal"):
            threading.Thread(
                target=lambda: self._safe_eval_js("window.__mealForceRefresh && window.__mealForceRefresh()"),
                daemon=True,
            ).start()
            return

        def _do():
            try:
                if self.wv and self.wv.CoreWebView2:
                    self.wv.CoreWebView2.Reload()
                elif (self.conf.get("url") or "").strip():
                    self.window.load_url(self.conf["url"])
            except Exception:
                pass
        self._ui(_do)

    def go_home(self):
        if self.meta.get("is_local_meal"):
            threading.Thread(
                target=lambda: self._safe_eval_js("window.__mealGoToday && window.__mealGoToday()"),
                daemon=True,
            ).start()
            return
        try:
            target = (self.conf.get("url") or self.meta.get("url") or "").strip()
            if target:
                self.window.load_url(target)
            elif self.key == "morning":
                self.window.load_html(MORNING_EMPTY_HTML)
        except Exception:
            pass

    def _safe_eval_js(self, script):
        try:
            self.window.evaluate_js(script)
        except Exception:
            pass


# ---------------------------------------------------------------- 기존 소통메신저 연동 도우미들 (100% 보존)
KEEP_CREATE_JS = r"""
(() => {
  const TITLE = %(title)s, BODY = %(body)s, LABEL = %(label)s;
  const st = window.__gwSave = {done: false, ok: false, log: []};
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const vis = n => !!(n && (n.offsetWidth || n.offsetHeight));
  const press = n => {
    const r = n.getBoundingClientRect();
    const o = {bubbles: true, cancelable: true, view: window, clientX: r.x + 8, clientY: r.y + 8, button: 0};
    for (const t of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'])
      n.dispatchEvent(new (t.startsWith('pointer') ? PointerEvent : MouseEvent)(t, o));
  };
  const typeInto = async (n, text) => {
    n.focus();
    await sleep(150);
    if (n.innerText.trim()) {
      document.execCommand('selectAll'); document.execCommand('delete');
      await sleep(300);
    }
    document.execCommand('insertText', false, text);
    await sleep(300);
  };
  const cardCount = () => [...document.querySelectorAll('div[role="textbox"][contenteditable="false"]')]
    .filter(n => vis(n) && n.innerText.trim() === TITLE.trim()).length;
  const waitFor = async (fn, ms) => {
    for (let t = 0; t < ms; t += 200) { const v = fn(); if (v) return v; await sleep(200); }
    return null;
  };
  (async () => {
    try {
      const body = await waitFor(() => [...document.querySelectorAll(
        'div[role="combobox"][contenteditable="true"]')].find(vis), 15000);
      if (!body) throw new Error('메모 작성 칸을 찾지 못함');
      press(body); body.focus();
      const isClose = b => vis(b) && /^(닫기|Close)$/.test((b.innerText || '').trim());
      let box = null;
      await waitFor(() => {
        for (let c = body.parentElement, i = 0; c && i < 12; c = c.parentElement, i++) {
          if ([...c.querySelectorAll('[role="button"]')].some(isClose)) { box = c; return true; }
        }
        return false;
      }, 5000);
      if (!box) throw new Error('닫기 버튼을 찾지 못함');
      const title = [...box.querySelectorAll('div[role="textbox"][contenteditable="true"]')].find(vis);
      if (!title) throw new Error('제목 칸을 찾지 못함');
      const before = cardCount();
      await typeInto(title, TITLE);
      await typeInto(body, BODY);
      if (!body.innerText.trim()) throw new Error('본문 입력 실패');
      const close = [...box.querySelectorAll('[role="button"]')].find(isClose);
      press(close);
      const added = await waitFor(() => cardCount() > before, 15000);
      st.ok = !!added;
      if (!added) st.log.push('메모 목록에서 새 메모를 확인하지 못함');
    } catch (e) { st.log.push(String(e)); }
    st.done = true;
  })();
  return true;
})()
"""


class KeepSaver:
    TITLE = "Keep 저장 도우미"

    def __init__(self):
        self.window = None
        self.loaded = threading.Event()
        self.lock = threading.Lock()

    def _ensure_window(self):
        if self.window is None:
            self.loaded.clear()
            self.window = webview.create_window(
                self.TITLE, url="https://keep.google.com/",
                x=-3000, y=-3000, width=900, height=800,
                frameless=True, focus=False, background_color="#FFFFFF",
            )
            self.window.events.loaded += self.loaded.set
            self.window.events.shown += lambda: hide_from_taskbar(user32.FindWindowW(None, self.TITLE))
        return self.loaded.wait(60)

    def _open_label(self, label):
        target = "#label/" + urllib.parse.quote(label, safe="") if label else ""
        current = self.window.evaluate_js("location.hash") or ""
        if urllib.parse.unquote(current) == urllib.parse.unquote(target):
            return
        self.window.evaluate_js(f"location.hash = {json.dumps(target)}")
        time.sleep(2.5)

    def save(self, title, body, label=None):
        with self.lock:
            if not self._ensure_window():
                return False, "Keep 페이지를 불러오지 못했습니다"
            try:
                self._open_label(label)
            except Exception as e:
                return False, f"라벨 화면을 열지 못했습니다: {e}"
            js = KEEP_CREATE_JS % {
                "title": json.dumps(title, ensure_ascii=False),
                "body": json.dumps(body, ensure_ascii=False),
                "label": json.dumps(label or "", ensure_ascii=False),
            }
            try:
                self.window.evaluate_js(js)
                for _ in range(150):
                    time.sleep(0.2)
                    st = self.window.evaluate_js("window.__gwSave")
                    if st and st.get("done"):
                        return bool(st.get("ok")), "; ".join(st.get("log") or [])
            except Exception as e:
                return False, str(e)
            return False, "시간 초과"


TASK_ADD_JS = string.Template(r"""
(() => {
  const TITLE = $title, DAY = $day, MONTH = $month, YEAR = $year;
  const st = window.__gwTask = {done: false, ok: false, log: []};
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const vis = n => !!(n && (n.offsetWidth || n.offsetHeight));
  const press = n => {
    const r = n.getBoundingClientRect();
    const o = {bubbles: true, cancelable: true, view: window,
               clientX: r.x + r.width / 2, clientY: r.y + r.height / 2, button: 0};
    for (const t of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'])
      n.dispatchEvent(new (t.startsWith('pointer') ? PointerEvent : MouseEvent)(t, o));
  };
  const waitFor = async (fn, ms) => {
    for (let t = 0; t < ms; t += 200) { const v = fn(); if (v) return v; await sleep(200); }
    return null;
  };
  const buttons = () => [...document.querySelectorAll('button, [role="button"]')].filter(vis);
  (async () => {
    try {
      const findTitle = () => [...document.querySelectorAll('textarea')].find(
        n => vis(n) && n.getAttribute('aria-label') === '할 일 제목');
      let ta = null;
      for (let attempt = 0; attempt < 4 && !ta; attempt++) {
        const add = await waitFor(() => buttons().find(b => /할 일 추가/.test(b.innerText || '')), 20000);
        if (!add) throw new Error('할 일 추가 버튼을 찾지 못함');
        press(add);
        ta = await waitFor(findTitle, 5000);
        if (!ta) await sleep(1500);
      }
      if (!ta) throw new Error('제목 입력칸을 찾지 못함');
      ta.focus();
      Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set.call(ta, TITLE);
      ta.dispatchEvent(new Event('input', {bubbles: true}));
      await sleep(600);
      if (DAY) {
        const dateBtn = buttons().find(b => b.getAttribute('aria-label') === '날짜/시간 추가');
        if (!dateBtn) throw new Error('날짜 버튼을 찾지 못함');
        press(dateBtn);
        const dlg = await waitFor(() => [...document.querySelectorAll('[role="dialog"]')].find(
          n => vis(n) && n.getAttribute('aria-label') === '날짜 선택 도구'), 8000);
        if (!dlg) throw new Error('날짜 선택 창이 열리지 않음');
        for (let i = 0; i < 24; i++) {
          const m = dlg.innerText.match(/(\d{4})년\s*(\d{1,2})월/);
          if (!m) break;
          const cur = parseInt(m[1], 10) * 12 + parseInt(m[2], 10);
          const want = YEAR * 12 + MONTH;
          if (cur === want) break;
          const nav = buttons().find(b => b.getAttribute('aria-label') === (cur < want ? '다음 달' : '이전 달'));
          if (!nav) throw new Error('달 이동 버튼을 찾지 못함');
          press(nav);
          await sleep(400);
        }
        const tds = [...dlg.querySelectorAll('td')].filter(vis);
        const start = tds.map(td => parseInt(td.innerText.trim(), 10)).indexOf(1);
        const cell = tds[start + DAY - 1];
        if (!cell || parseInt(cell.innerText.trim(), 10) !== DAY) throw new Error('날짜 칸을 찾지 못함');
        press(cell.querySelector('button') || cell);
        await sleep(600);
        const done = buttons().find(b => (b.innerText || '').trim() === '완료');
        if (!done) throw new Error('완료 버튼을 찾지 못함');
        press(done);
        await sleep(1500);
      } else {
        ta.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', keyCode: 13, bubbles: true}));
        await sleep(1200);
      }
      const row = await waitFor(() => [...document.querySelectorAll('[role="listitem"]')]
        .filter(vis).find(n => (n.innerText || '').includes(TITLE)), 8000);
      st.ok = !!row;
    } catch (e) { st.log.push(String(e)); }
    st.done = true;
  })();
  return true;
})()
""")

CALENDAR_SAVE_JS = r"""
(() => {
  const st = window.__gwCal = {done: false, ok: false, log: []};
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const vis = n => !!(n && (n.offsetWidth || n.offsetHeight));
  const press = n => {
    const r = n.getBoundingClientRect();
    const o = {bubbles: true, cancelable: true, view: window,
               clientX: r.x + r.width / 2, clientY: r.y + r.height / 2, button: 0};
    for (const t of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'])
      n.dispatchEvent(new (t.startsWith('pointer') ? PointerEvent : MouseEvent)(t, o));
  };
  const waitFor = async (fn, ms) => {
    for (let t = 0; t < ms; t += 200) { const v = fn(); if (v) return v; await sleep(200); }
    return null;
  };
  (async () => {
    try {
      const save = await waitFor(() => [...document.querySelectorAll('button, [role="button"]')]
        .filter(vis).find(b => (b.getAttribute('aria-label') || b.innerText || '').trim() === '저장'), 25000);
      if (!save) throw new Error('저장 버튼을 찾지 못함 (로그인 상태를 확인하세요)');
      press(save);
      const left = await waitFor(() => !location.href.includes('eventedit'), 20000);
      st.ok = !!left;
    } catch (e) { st.log.push(String(e)); }
    st.done = true;
  })();
  return true;
})()
"""

CONFIRM_HTML = string.Template(r"""
<!doctype html><meta charset="utf-8">
<style>
  :root { color-scheme: light; }
  body { margin: 0; font: 13px 'Malgun Gothic', 'Segoe UI', sans-serif; background: #f8f9fa; color: #202124; }
  .wrap { padding: 14px 16px 12px; }
  h1 { font-size: 15px; margin: 0 0 10px; display: flex; align-items: center; gap: 6px; }
  .note { background: #fff; border: 1px solid #dadce0; border-radius: 8px; padding: 8px 10px;
          max-height: 92px; overflow: auto; white-space: pre-wrap; color: #5f6368; font-size: 12px; }
  .kinds { display: flex; gap: 8px; margin: 12px 0 10px; }
  .kinds label { flex: 1; border: 2px solid #dadce0; border-radius: 8px; padding: 9px 8px; text-align: center;
                 background: #fff; cursor: pointer; font-weight: 600; }
  .kinds input { display: none; }
  .kinds input:checked + span { color: #1a73e8; }
  .kinds label:has(input:checked) { border-color: #1a73e8; background: #e8f0fe; }
  label.row { display: block; margin-bottom: 9px; font-weight: 600; font-size: 12px; color: #3c4043; }
  input[type=text], input[type=date], input[type=time] {
    width: 100%; box-sizing: border-box; margin-top: 4px; padding: 7px 9px; font: inherit;
    border: 1px solid #dadce0; border-radius: 6px; background: #fff; }
  .times { display: flex; gap: 8px; }
  .times > label { flex: 1; }
  .hint { font-size: 11px; color: #80868b; margin: 2px 0 10px; }
  .buttons { display: flex; gap: 8px; justify-content: flex-end; margin-top: 4px; }
  button { font: inherit; font-weight: 600; padding: 8px 18px; border-radius: 6px; cursor: pointer; }
  .cancel { background: #fff; border: 1px solid #dadce0; color: #3c4043; }
  .ok { background: #1a73e8; border: 1px solid #1a73e8; color: #fff; }
  #busy { display: none; text-align: center; color: #1a73e8; font-weight: 600; padding: 6px; }
</style>
<div class="wrap">
  <h1>📅 이 쪽지에서 일정을 찾았어요</h1>
  <div class="note">$preview</div>
  <div class="kinds">
    <label><input type="radio" name="kind" value="event" $event_checked><span>📅 캘린더 일정</span></label>
    <label><input type="radio" name="kind" value="task" $task_checked><span>✅ 할 일 (마감)</span></label>
  </div>
  <label class="row">제목<input type="text" id="title" value="$title"></label>
  <label class="row">날짜<input type="date" id="date" value="$date"></label>
  <div class="times" id="timebox">
    <label class="row">시작 시간<input type="time" id="start" value="$time"></label>
    <label class="row">종료 시간<input type="time" id="end" value=""></label>
  </div>
  <div class="hint" id="hint"></div>
  <div id="busy">등록하는 중… 잠시만 기다려 주세요</div>
  <div class="buttons">
    <button class="cancel" id="cancel">취소</button>
    <button class="ok" id="ok">추가하기</button>
  </div>
</div>
<script>
  const $$ = s => document.querySelector(s);
  const kind = () => document.querySelector('input[name=kind]:checked').value;
  function sync() {
    const isTask = kind() === 'task';
    $$('#timebox').style.display = isTask ? 'none' : 'flex';
    $$('#hint').textContent = isTask
      ? '할 일에는 날짜만 저장됩니다 (구글 할 일 특성).'
      : '시작 시간을 비우면 종일 일정으로 등록됩니다.';
  }
  document.querySelectorAll('input[name=kind]').forEach(r => r.addEventListener('change', sync));
  sync();
  $$('#cancel').onclick = () => window.pywebview.api.cancel();
  $$('#ok').onclick = () => {
    $$('#ok').disabled = $$('#cancel').disabled = true;
    $$('#busy').style.display = 'block';
    window.pywebview.api.submit({
      kind: kind(), title: $$('#title').value.trim(),
      date: $$('#date').value, start: $$('#start').value, end: $$('#end').value,
    });
  };
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') window.pywebview.api.cancel();
    if (e.key === 'Enter' && e.target.tagName !== 'BUTTON') $$('#ok').click();
  });
  $$('#title').focus();
</script>
""")


class ConfirmDialog:
    TITLE = "일정 추가 확인"

    def __init__(self, app):
        self.app = app
        self.window = None
        self.result = None
        self.closed = threading.Event()

    class Api:
        def __init__(self, dialog):
            self._d = dialog

        def submit(self, payload):
            self._d.result = payload
            self._d.closed.set()

        def cancel(self):
            self._d.result = None
            self._d.closed.set()

    def ask(self, suggestion, preview):
        import html
        self.result, self.closed = None, threading.Event()
        page = CONFIRM_HTML.substitute(
            preview=html.escape(preview[:300]),
            title=html.escape(suggestion["title"], quote=True),
            date=suggestion["date"], time=suggestion["time"],
            event_checked="checked" if suggestion["kind"] == "event" else "",
            task_checked="checked" if suggestion["kind"] == "task" else "",
        )
        screen = webview.screens[0]
        self.window = webview.create_window(
            self.TITLE, html=page, js_api=ConfirmDialog.Api(self),
            width=430, height=520, x=(screen.width - 430) // 2, y=max(40, (screen.height - 520) // 2),
            on_top=True, resizable=False, background_color="#f8f9fa",
        )
        self.window.events.closed += self.closed.set
        time.sleep(0.6)
        try:
            self.window.show()
        except Exception:
            pass
        for _ in range(20):
            hwnd = user32.FindWindowW(None, self.TITLE)
            if hwnd and user32.IsWindowVisible(hwnd):
                user32.SetForegroundWindow(hwnd)
                break
            time.sleep(0.2)
        self.closed.wait(300)
        try:
            self.window.destroy()
        except Exception:
            pass
        self.window = None
        return self.result


class GoogleAdder:
    TITLE = "일정 등록 도우미"
    TASK_TITLE = "할 일 등록 도우미"
    TASKS_URL = "https://tasks.google.com/embed/?origin=https://calendar.google.com&fullWidth=1"

    def __init__(self):
        self.window = None
        self.task_window = None
        self.lock = threading.Lock()

    def _ensure_window(self, url, expect, timeout=45):
        if self.window is None:
            self.window = webview.create_window(
                self.TITLE, url=url, x=-3000, y=-3000, width=1100, height=860,
                frameless=True, focus=False, background_color="#FFFFFF",
            )
            self.window.events.shown += self._hide_from_taskbar
            time.sleep(3)
        else:
            self.window.load_url(url)
            time.sleep(1.5)
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                state = self.window.evaluate_js("[location.href, document.readyState, !!document.body]")
            except Exception:
                state = None
            if state and expect in state[0] and state[1] in ("interactive", "complete") and state[2]:
                time.sleep(1.5)
                return True
            time.sleep(0.5)
        return False

    def _hide_from_taskbar(self):
        for t in (self.TITLE, self.TASK_TITLE):
            hwnd = user32.FindWindowW(None, t)
            if hwnd:
                hide_from_taskbar(hwnd)

    def _ensure_task_window(self, timeout=60):
        if self.task_window is None:
            self.task_window = webview.create_window(
                self.TASK_TITLE, url=self.TASKS_URL, x=-3000, y=-2000, width=900, height=800,
                frameless=True, focus=False, background_color="#FFFFFF",
            )
            self.task_window.events.shown += self._hide_from_taskbar
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                ready = self.task_window.evaluate_js(
                    "!!document.body && [...document.querySelectorAll('button')]"
                    ".some(b => /할 일 추가/.test(b.innerText || ''))"
                )
            except Exception:
                ready = False
            if ready:
                time.sleep(1.0)
                return True
            time.sleep(0.5)
        return False

    def _wait_state(self, var, timeout=40, window=None):
        window = window or self.window
        for _ in range(timeout * 5):
            time.sleep(0.2)
            st = window.evaluate_js(f"window.{var}")
            if st and st.get("done"):
                return bool(st.get("ok")), "; ".join(st.get("log") or [])
        return False, "시간 초과"

    def add_event(self, title, date, start_time, end_time, details):
        with self.lock:
            ymd = date.replace("-", "")
            if start_time:
                st = start_time.replace(":", "") + "00"
                et = (end_time or start_time).replace(":", "") + "00"
                if et <= st:
                    hour, minute = int(start_time[:2]), int(start_time[3:5])
                    et = f"{(hour + 1) % 24:02d}{minute:02d}00"
                dates = f"{ymd}T{st}/{ymd}T{et}"
            else:
                nxt = (datetime.date.fromisoformat(date) + datetime.timedelta(days=1)).isoformat()
                dates = f"{ymd}/{nxt.replace('-', '')}"
            params = urllib.parse.urlencode({
                "action": "TEMPLATE", "text": title, "dates": dates,
                "details": details or "", "ctz": "Asia/Seoul",
            })
            try:
                if not self._ensure_window("https://calendar.google.com/calendar/render?" + params, "calendar.google.com"):
                    return False, "캘린더 페이지를 불러오지 못했습니다"
                self.window.evaluate_js(CALENDAR_SAVE_JS)
                return self._wait_state("__gwCal")
            except Exception as e:
                return False, str(e)

    def add_task(self, title, date):
        with self.lock:
            try:
                if not self._ensure_task_window():
                    return False, "할 일 페이지를 불러오지 못했습니다"
                d = datetime.date.fromisoformat(date) if date else None
                js = TASK_ADD_JS.substitute(
                    title=json.dumps(title, ensure_ascii=False),
                    day=d.day if d else 0, month=d.month if d else 0, year=d.year if d else 0,
                )
                self.task_window.evaluate_js(js)
                ok, reason = self._wait_state("__gwTask", window=self.task_window)
                return ok, reason
            except Exception as e:
                return False, str(e)
            finally:
                if self.task_window is not None:
                    try:
                        self.task_window.destroy()
                    except Exception:
                        pass
                    self.task_window = None


def clipboard_get_text():
    for _ in range(10):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.05)
    else:
        return None
    try:
        handle = user32.GetClipboardData(CF_UNICODETEXT)
        if not handle:
            return None
        ptr = kernel32.GlobalLock(handle)
        try:
            return ctypes.wstring_at(ptr)
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()


def clipboard_set_text(text):
    data = ctypes.create_unicode_buffer(text)
    size = ctypes.sizeof(data)
    for _ in range(10):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.05)
    else:
        return False
    try:
        user32.EmptyClipboard()
        handle = kernel32.GlobalAlloc(0x0002, size)
        ptr = kernel32.GlobalLock(handle)
        ctypes.memmove(ptr, data, size)
        kernel32.GlobalUnlock(handle)
        return bool(user32.SetClipboardData(CF_UNICODETEXT, handle))
    finally:
        user32.CloseClipboard()


class _BIH(ctypes.Structure):
    _fields_ = [
        ("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_int32), ("biHeight", ctypes.c_int32),
        ("biPlanes", ctypes.c_uint16), ("biBitCount", ctypes.c_uint16),
        ("biCompression", ctypes.c_uint32), ("biSizeImage", ctypes.c_uint32),
        ("biXPelsPerMeter", ctypes.c_int32), ("biYPelsPerMeter", ctypes.c_int32),
        ("biClrUsed", ctypes.c_uint32), ("biClrImportant", ctypes.c_uint32),
    ]


def capture_window(hwnd):
    r = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    w, h = r.right - r.left, r.bottom - r.top
    if w <= 0 or h <= 0:
        return None
    hdc = user32.GetWindowDC(hwnd)
    mdc = gdi32.CreateCompatibleDC(hdc)
    bmp = gdi32.CreateCompatibleBitmap(hdc, w, h)
    gdi32.SelectObject(mdc, bmp)
    try:
        user32.PrintWindow(hwnd, mdc, 2)
        bih = _BIH(ctypes.sizeof(_BIH), w, -h, 1, 32, 0, 0, 0, 0, 0, 0)
        buf = ctypes.create_string_buffer(w * h * 4)
        gdi32.GetDIBits(mdc, bmp, 0, h, buf, ctypes.byref(bih), 0)
        return Image.frombuffer("RGBA", (w, h), buf, "raw", "BGRA", 0, 1).convert("RGB")
    finally:
        gdi32.DeleteObject(bmp)
        gdi32.DeleteDC(mdc)
        user32.ReleaseDC(hwnd, hdc)


def ocr_lines(img):
    try:
        import asyncio
        from winrt.windows.globalization import Language
        from winrt.windows.graphics.imaging import BitmapPixelFormat, SoftwareBitmap
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.storage.streams import DataWriter
    except ImportError:
        return []
    img = img.resize((img.width * 3, img.height * 3), Image.Resampling.LANCZOS).convert("RGBA")
    writer = DataWriter()
    writer.write_bytes(bytes(img.tobytes("raw", "BGRA")))
    bitmap = SoftwareBitmap.create_copy_from_buffer(
        writer.detach_buffer(), BitmapPixelFormat.BGRA8, img.width, img.height
    )
    engine = OcrEngine.try_create_from_language(Language("ko"))
    if engine is None:
        return []

    async def run():
        return await engine.recognize_async(bitmap)

    try:
        return [line.text for line in asyncio.run(run()).lines]
    except Exception:
        return []


class MessengerWatcher:
    NOTE_CLASS = "TFrmViewNote.UnicodeClass"
    LABEL = "소통메신저 쪽지"
    STAR_BOX = (6, 38, 28, 60)
    SUBJECT_BOX = (82, 36, None, 62)
    HEADER_BOX = (0, 62, None, 110)

    def __init__(self, app):
        self.app = app
        self.recent = {}

    def enabled(self):
        return self.app.cfg.get("messenger_to_keep", True)

    def run(self):
        was_down, pressed = False, None
        while True:
            time.sleep(0.03)
            down = bool(user32.GetAsyncKeyState(VK_LBUTTON) & 0x8000)
            if down and not was_down:
                pressed = self._star_under_cursor() if self.enabled() else None
            elif was_down and not down and pressed:
                threading.Thread(target=self._after_star_click, args=pressed, daemon=True).start()
                pressed = None
            was_down = down

    def _star_under_cursor(self):
        pt = wintypes.POINT()
        user32.GetCursorPos(ctypes.byref(pt))
        hwnd = user32.GetAncestor(user32.WindowFromPoint(pt), 2)
        if not hwnd:
            return None
        cls = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(hwnd, cls, 64)
        if cls.value != self.NOTE_CLASS:
            return None
        r = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(r))
        s = (user32.GetDpiForWindow(hwnd) or 96) / 96
        x, y = (pt.x - r.left) / s, (pt.y - r.top) / s
        x0, y0, x1, y1 = self.STAR_BOX
        if x0 <= x <= x1 and y0 <= y <= y1:
            return hwnd, self._star_on(hwnd)
        return None

    def _crop(self, img, box, hwnd):
        s = (user32.GetDpiForWindow(hwnd) or 96) / 96
        x0, y0, x1, y1 = box
        return img.crop((int(x0 * s), int(y0 * s), img.width if x1 is None else int(x1 * s), int(y1 * s)))

    def _star_on(self, hwnd):
        img = capture_window(hwnd)
        if img is None:
            return False
        star = self._crop(img, self.STAR_BOX, hwnd)
        orange = sum(1 for (r, g, b) in star.getdata() if r > 150 and r - b > 90 and g < 160)
        return orange >= 8

    def _after_star_click(self, hwnd, was_on):
        if was_on:
            return
        for _ in range(8):
            time.sleep(0.2)
            if self._star_on(hwnd):
                break
        else:
            return
        self.save_note(hwnd)

    def _copy_body(self, hwnd):
        if user32.GetForegroundWindow() != hwnd:
            return None
        old = clipboard_get_text()
        seq = user32.GetClipboardSequenceNumber()
        for vk in (VK_A, VK_C):
            user32.keybd_event(VK_CONTROL, 0, 0, 0)
            user32.keybd_event(vk, 0, 0, 0)
            user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)
            user32.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, 0)
            time.sleep(0.12)
        text = None
        for _ in range(20):
            if user32.GetClipboardSequenceNumber() != seq:
                time.sleep(0.05)
                text = clipboard_get_text()
                break
            time.sleep(0.05)
        if old is not None:
            clipboard_set_text(old)
        if not text:
            return None
        return text.replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n").strip()

    def _read_header(self, hwnd):
        img = capture_window(hwnd)
        if img is None:
            return {}
        info = {}
        subject = [
            ln for ln in ocr_lines(self._crop(img, self.SUBJECT_BOX, hwnd))
            if ln.strip() not in ("중요", "받은쪽지", "보낸쪽지")
        ]
        if subject:
            info["subject"] = " ".join(subject).strip()
        for ln in ocr_lines(self._crop(img, self.HEADER_BOX, hwnd)):
            ln = ln.strip()
            if "보낸" in ln and ":" in ln:
                info["sender"] = ln.split(":", 1)[1].strip()
            elif "시" in ln and "분" in ln and ln.startswith("("):
                info["time"] = ln.strip("()").replace("오늘", time.strftime("%m월 %d일"))
        return info

    def save_note(self, hwnd):
        body = self._copy_body(hwnd)
        if not body:
            self.app.notify("쪽지 내용을 읽지 못했어요", "쪽지 창을 클릭한 뒤 별을 다시 눌러 주세요.")
            return
        now = time.time()
        self.recent = {k: t for k, t in self.recent.items() if now - t < 600}
        if body in self.recent:
            return
        self.recent[body] = now

        info = self._read_header(hwnd)
        first_line = next((ln.strip() for ln in body.splitlines() if ln.strip()), "쪽지")
        title = info.get("subject") or first_line[:60]
        footer = []
        if info.get("sender"):
            footer.append(f"보낸사람: {info['sender']}")
        if info.get("time"):
            footer.append(f"받은 시각: {info['time']}")
        footer.append(f"충북소통메신저에서 저장 · {time.strftime('%Y-%m-%d %H:%M')}")
        note = body + "\n\n" + "\n".join(footer)

        ok, reason = self.app.keep_saver.save(title, note, label=self.LABEL)
        if ok:
            self.app.notify("Keep에 저장했어요 ⭐", title)
        else:
            self.recent.pop(body, None)
            self.app.notify("Keep 저장 실패", reason[:200] or "알 수 없는 오류")

        if self.app.cfg.get("schedule_suggest", True) and schedule is not None:
            self.suggest_schedule(body, title)

    def suggest_schedule(self, body, title):
        try:
            suggestion = schedule.analyze(body, title)
        except Exception as e:
            suggestion = None
            self.app.notify("일정 분석 실패", str(e)[:150])
        if not suggestion:
            return
        answer = self.app.confirm_dialog.ask(suggestion, body)
        if not answer or not answer.get("date"):
            return
        details = body[:600] + f"\n\n(충북소통메신저 쪽지 · {time.strftime('%Y-%m-%d %H:%M')} 저장)"
        if answer["kind"] == "event":
            ok, reason = self.app.google_adder.add_event(
                answer["title"], answer["date"], answer.get("start", ""), answer.get("end", ""), details
            )
            what = "캘린더 일정"
        else:
            ok, reason = self.app.google_adder.add_task(answer["title"], answer["date"])
            what = "할 일"
        when = answer["date"] + (" " + answer["start"] if answer.get("start") and answer["kind"] == "event" else "")
        if ok:
            self.app.notify(f"{what}에 추가했어요", f"{answer['title']} · {when}")
        else:
            self.app.notify(f"{what} 추가 실패", reason[:200] or "알 수 없는 오류")


# ---------------------------------------------------------------- 외부 교실 도구 런처 (판서 / QR코드 생성)
user32.PostMessageW.argtypes = [wintypes.HWND, ctypes.c_uint, wintypes.WPARAM, wintypes.LPARAM]
WM_CLOSE = 0x0010


def _read_run_reg_exe(name_substr):
    """HKCU/HKLM Run 레지스트리에서 실행 파일 경로를 추출합니다."""
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(hive, r"Software\Microsoft\Windows\CurrentVersion\Run") as rk:
                idx = 0
                while True:
                    try:
                        vname, val, _ = winreg.EnumValue(rk, idx)
                        idx += 1
                    except OSError:
                        break
                    if name_substr.lower() in vname.lower() or name_substr.lower() in str(val).lower():
                        s = str(val).strip()
                        if s.startswith('"'):
                            p = s.split('"', 2)[1]
                        else:
                            p = s.split(" ")[0]
                        if os.path.isfile(p):
                            return p
        except Exception:
            pass
    return ""


def find_installed_tool_exe(key):
    """PC에 설치된 ZoomIt, Snipaste, PicPick, Everything 실행 경로를 자동 탐색합니다."""
    la = os.environ.get("LOCALAPPDATA", "")
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    tmp = os.environ.get("TEMP", "")
    home = os.path.expanduser("~")

    cands = []
    if key == "everything":
        cands = [
            os.path.join(pf, "Everything", "Everything.exe"),
            os.path.join(pf86, "Everything", "Everything.exe"),
            os.path.join(pf, "Everything 1.5a", "Everything64.exe"),
            os.path.join(la, "Programs", "Everything", "Everything.exe"),
            _read_run_reg_exe("Everything"),
        ]
    elif key == "picpick":
        cands = [
            os.path.join(pf86, "PicPick", "picpick.exe"),
            os.path.join(pf, "PicPick", "picpick.exe"),
            os.path.join(la, "Programs", "PicPick", "picpick.exe"),
            _read_run_reg_exe("PicPick"),
        ]
    elif key == "snipaste":
        cands = [
            os.path.join(la, "Microsoft", "WindowsApps", "Snipaste.exe"),
            os.path.join(pf, "Snipaste", "Snipaste.exe"),
            os.path.join(pf86, "Snipaste", "Snipaste.exe"),
            os.path.join(la, "Programs", "Snipaste", "Snipaste.exe"),
            _read_run_reg_exe("Snipaste"),
        ]
    elif key == "zoomit":
        cands = [
            _read_run_reg_exe("ZoomIt"),
            os.path.join(tmp, "ZoomIt64.exe"),
            os.path.join(tmp, "ZoomIt.exe"),
            os.path.join(pf, "Sysinternals", "ZoomIt64.exe"),
            os.path.join(pf, "Sysinternals", "ZoomIt.exe"),
            os.path.join(pf, "PowerToys", "ZoomIt64.exe"),
            os.path.join(home, "Desktop", "ZoomIt64.exe"),
            os.path.join(home, "Desktop", "ZoomIt.exe"),
            os.path.join(home, "Downloads", "ZoomIt64.exe"),
            os.path.join(home, "Downloads", "ZoomIt.exe"),
        ]
    for p in cands:
        if p and os.path.isfile(p):
            return p
    return ""


def _send_ctrl_key(vk_code):
    """Ctrl + vk_code 전역 단축키를 부드럽게 전송합니다 (ZoomIt 즉시 실행용)."""
    VK_CONTROL = 0x11
    KEYEVENTF_KEYUP = 0x0002
    user32.keybd_event(VK_CONTROL, 0, 0, 0)
    time.sleep(0.02)
    user32.keybd_event(vk_code, 0, 0, 0)
    time.sleep(0.03)
    user32.keybd_event(vk_code, 0, KEYEVENTF_KEYUP, 0)
    time.sleep(0.02)
    user32.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, 0)


class ExternalToolRunner:
    """판서(Panseo.exe), QR코드(--qrmaker), ZoomIt, Snipaste, PicPick, Everything 실행을 담당합니다."""

    def __init__(self, app, key):
        self.app = app
        self.key = key
        self.meta = WIDGETS[key]
        self.proc = None

    def is_active(self):
        if self.key == "qr":
            hwnd = user32.FindWindowW(None, "QR 코드 생성")
            return bool(hwnd and user32.IsWindowVisible(hwnd))
        if self.key in ("zoomit", "snipaste", "picpick", "everything"):
            return False
        return self.proc is not None and self.proc.poll() is None

    def trigger(self, *args):
        threading.Thread(target=self._run_action, daemon=True).start()

    def trigger_zoomit_vk(self, vk_code):
        threading.Thread(target=self._run_zoomit_vk, args=(vk_code,), daemon=True).start()

    def _run_zoomit_vk(self, vk_code):
        try:
            exe = find_installed_tool_exe("zoomit")
            if not exe:
                self._ask_download_if_missing()
                return
            try:
                out = subprocess.check_output(
                    ["tasklist", "/FI", "IMAGENAME eq ZoomIt64.exe"],
                    creationflags=0x08000000,
                    text=True,
                    errors="ignore",
                )
                if "ZoomIt64.exe" not in out:
                    subprocess.Popen([exe], cwd=os.path.dirname(exe))
                    time.sleep(0.55)
            except Exception:
                subprocess.Popen([exe], cwd=os.path.dirname(exe))
                time.sleep(0.55)
            time.sleep(0.18)
            _send_ctrl_key(vk_code)
        except Exception:
            log_error(traceback.format_exc())

    def _ask_download_if_missing(self):
        title = self.meta.get("title", self.key)
        dl = self.meta.get("download_url", "")
        def _ask():
            import System.Windows.Forms as WF
            msg = f"이 PC에 [{title}]이(가) 설치되어 있지 않습니다.\n\n공식 다운로드 페이지를 열까요?"
            if WF.MessageBox.Show(msg, "쌤 데스크", WF.MessageBoxButtons.YesNo, WF.MessageBoxIcon.Information) == WF.DialogResult.Yes:
                if dl:
                    import webbrowser
                    webbrowser.open(dl)
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_ask)

    def _run_action(self):
        try:
            if self.key == "panseo":
                exe = get_resource_path("tools", "Panseo.exe")
                if os.path.exists(exe):
                    self.proc = subprocess.Popen([exe], cwd=os.path.dirname(exe))
            elif self.key == "qr":
                hwnd = user32.FindWindowW(None, "QR 코드 생성")
                if hwnd and user32.IsWindowVisible(hwnd):
                    user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
                    time.sleep(0.18)
                else:
                    if getattr(sys, "frozen", False):
                        cmd = [sys.executable, "--qrmaker"]
                    else:
                        pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
                        if not os.path.exists(pyw):
                            pyw = sys.executable
                        cmd = [pyw, os.path.abspath(__file__), "--qrmaker"]
                    self.proc = subprocess.Popen(cmd, cwd=BASE_SCRIPT_DIR)
                    time.sleep(0.25)
            elif self.key == "snipaste":
                exe = find_installed_tool_exe("snipaste")
                if not exe:
                    self._ask_download_if_missing()
                else:
                    subprocess.Popen([exe, "snip"], creationflags=0x08000000)
            elif self.key == "zoomit":
                exe = find_installed_tool_exe("zoomit")
                if not exe:
                    self._ask_download_if_missing()
                else:
                    # ZoomIt 실행 보장 후 0.25초 뒤 Ctrl+1(화면 확대 · 클릭 시 판서) 전송
                    try:
                        out = subprocess.check_output(
                            ["tasklist", "/FI", "IMAGENAME eq ZoomIt64.exe"],
                            creationflags=0x08000000,
                            text=True,
                            errors="ignore",
                        )
                        if "ZoomIt64.exe" not in out:
                            subprocess.Popen([exe], cwd=os.path.dirname(exe))
                            time.sleep(0.55)
                    except Exception:
                        subprocess.Popen([exe], cwd=os.path.dirname(exe))
                        time.sleep(0.55)
                    time.sleep(0.15)
                    _send_ctrl_key(0x31)  # Ctrl+1 (ZoomIt 확대 모드)
            elif self.key in ("picpick", "everything"):
                exe = find_installed_tool_exe(self.key)
                if not exe:
                    self._ask_download_if_missing()
                else:
                    subprocess.Popen([exe], cwd=os.path.dirname(exe))
        except Exception:
            log_error(traceback.format_exc())
        self.app.dock.refresh()
        self.app.refresh_tray()


# ---------------------------------------------------------------- 내장 디지털 교무수첩 톡 (카카오톡 스타일 + Notion 연동 + 전역 단축키)
WM_HOTKEY = 0x0312
WM_QUIT_MSG = 0x0012
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
MOD_NOREPEAT = 0x4000
WS_EX_LAYERED = 0x00080000
LWA_ALPHA = 0x00000002

_QN_VK_MAP = {
    "SPACE": 0x20, "N": 0x4E, "Q": 0x51,
    "F8": 0x77, "F9": 0x78, "F10": 0x79,
}


def _parse_qn_hotkey(hk_str):
    parts = [p.strip().upper() for p in (hk_str or "Ctrl+Shift+Space").split("+") if p.strip()]
    mods = MOD_NOREPEAT
    vk = _QN_VK_MAP["SPACE"]
    for p in parts:
        if p in ("CTRL", "CONTROL"):
            mods |= MOD_CONTROL
        elif p == "ALT":
            mods |= MOD_ALT
        elif p == "SHIFT":
            mods |= MOD_SHIFT
        elif p in _QN_VK_MAP:
            vk = _QN_VK_MAP[p]
        elif len(p) == 1 and "A" <= p <= "Z":
            vk = ord(p)
    return mods, vk


class QuickNoteBridgeApi:
    """kakao_ui.html 프론트엔드와 연결되는 Python API 브리지."""

    def __init__(self, qn):
        self._qn = qn

    def get_initial_state(self):
        return {
            "roster": self._qn.roster,
            "history": nc.load_history()[:15] if nc else [],
            "config": {
                "hotkey": self._qn.cfg.get("hotkey", "Ctrl+Shift+Space"),
                "className": self._qn.cfg.get("className", "1반"),
                "enterToSend": self._qn.cfg.get("enterToSend", True),
                "hideAfterSave": self._qn.cfg.get("hideAfterSave", False),
                "alwaysOnTop": self._qn.cfg.get("alwaysOnTop", True),
                "opacity": self._qn.cfg.get("opacity", 100),
            },
        }

    def quick_detect(self, text, forced_cat="auto"):
        if not so or not nc:
            return None
        info = so.quick_analyze(text, self._qn.roster, forced_category=forced_cat)
        if not info:
            return None
        cat = info["category"]
        badge = nc.CATEGORY_LABELS.get(cat, cat)
        if cat == "subject" and info.get("subject"):
            badge = f"교과({info['subject']})"
        elif cat == "creative":
            badge = info.get("creativeArea") or "창체"
        elif cat == "attendance":
            badge = f"출결({info.get('attendanceReason', '질병')})"
        elif cat == "counseling":
            badge = f"상담({info.get('counselingMethod', '면담')})"
        return {
            "cat": cat,
            "badge": badge,
            "students": [s["name"] for s in info.get("students") or []],
            "date": info.get("date"),
        }

    def prepare_record(self, raw_text, forced_cat="auto"):
        try:
            rec = so.organize_note(raw_text, self._qn.roster, self._qn.cfg, forced_category=forced_cat)
            rec["categoryLabel"] = nc.CATEGORY_LABELS.get(rec["category"], rec["category"])
            return {"ok": True, "record": rec}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def save_prepared_record(self, rec):
        try:
            entry = nc.create_notion_entries(rec, self._qn.cfg)
            if self._qn.cfg.get("hideAfterSave"):
                threading.Timer(0.6, lambda: self._qn.set_collapsed(True)).start()
            return {"ok": True, "entry": entry}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def submit_note(self, raw_text, forced_cat="auto"):
        try:
            rec = so.organize_note(raw_text, self._qn.roster, self._qn.cfg, forced_category=forced_cat)
            entry = nc.create_notion_entries(rec, self._qn.cfg)
            if self._qn.cfg.get("hideAfterSave"):
                threading.Timer(0.6, lambda: self._qn.set_collapsed(True)).start()
            return {"ok": True, "entry": entry}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def undo_entry(self, hist_id):
        try:
            target = next((h for h in nc.load_history() if h.get("id") == hist_id), None)
            if not target:
                return {"ok": False, "error": "기록을 찾을 수 없습니다."}
            pids = [p["id"] for p in target.get("pages") or [] if p.get("id")]
            if pids:
                nc.archive_notion_pages(pids, self._qn.cfg)
            nc.remove_history_by_id(hist_id)
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def open_url(self, url):
        if url:
            webbrowser.open(url)
        return True

    def hide_window(self):
        self._qn.set_collapsed(True)
        return True

    def set_opacity(self, val):
        pct = max(45, min(100, int(val)))
        self._qn.cfg["opacity"] = pct
        if nc:
            nc.save_config(self._qn.cfg)
        self._qn.apply_win32_opacity(pct)
        return True

    def set_always_on_top(self, flag):
        flag = bool(flag)
        self._qn.cfg["alwaysOnTop"] = flag
        if nc:
            nc.save_config(self._qn.cfg)
        self._qn.apply_topmost()
        return True

    def sync_roster(self):
        try:
            students = nc.sync_roster(self._qn.cfg)
            self._qn.roster = students
            return {"ok": True, "roster": students}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def get_settings(self):
        c = self._qn.cfg
        return {
            "hotkey": c.get("hotkey", "Ctrl+Shift+Space"),
            "className": c.get("className", "1반"),
            "enterToSend": c.get("enterToSend", True),
            "hideAfterSave": c.get("hideAfterSave", False),
            "startupEnabled": self._qn.app.autostart_enabled(),
            "notionApiKey": c.get("notionApiKey", ""),
            "useAiWhenAvailable": c.get("useAiWhenAvailable", True),
            "aiProvider": c.get("aiProvider", "gemini"),
            "aiApiKey": c.get("aiApiKey", ""),
        }

    def save_settings(self, payload):
        c = self._qn.cfg
        old_hk = c.get("hotkey")
        c["hotkey"] = payload.get("hotkey") or "Ctrl+Shift+Space"
        c["className"] = payload.get("className") or "1반"
        c["enterToSend"] = bool(payload.get("enterToSend", True))
        c["hideAfterSave"] = bool(payload.get("hideAfterSave", False))
        c["notionApiKey"] = (payload.get("notionApiKey") or "").strip()
        c["useAiWhenAvailable"] = bool(payload.get("useAiWhenAvailable", True))
        c["aiProvider"] = payload.get("aiProvider") or "gemini"
        c["aiApiKey"] = (payload.get("aiApiKey") or "").strip()
        if nc:
            nc.save_config(c)
        if c["hotkey"] != old_hk:
            self._qn.start_hotkey_listener()
        threading.Thread(target=self._qn.bg_sync_roster, daemon=True).start()
        return {"ok": True}

    def create_shortcut(self):
        return {"ok": True, "path": "쌤 데스크 런처 바에 통합되어 있습니다."}

    def open_full_wizard(self):
        self._qn.app.open_setup_wizard()
        return True

    def quit_app(self):
        # 전체 쌤 데스크가 꺼지지 않도록 교무수첩 창만 안전하게 접기
        self._qn.set_collapsed(True)
        return True


class EmbeddedQuickNote:
    """쌤 데스크에 내장된 노션(Notion) 스타일 디지털 교무수첩."""

    TITLE = "노션 디지털 교무수첩"

    def __init__(self, app):
        self.app = app
        self.cfg = nc.load_config() if nc else {}
        if "enterToSend" not in self.cfg:
            self.cfg["enterToSend"] = True
            self.cfg["hideAfterSave"] = False
            if nc:
                nc.save_config(self.cfg)
        self.roster = (nc.load_roster_cache().get("students") or []) if nc else []

        self.visible = False
        self.form = None
        self.hwnd = None
        self.scale = 1.0
        self.hotkey_thread_id = None
        self.setup_done = threading.Event()
        self._anim_lock = threading.Lock()

        size = self.cfg.get("windowSize")
        w = int(size[0]) if isinstance(size, list) and len(size) == 2 else 390
        h = int(size[1]) if isinstance(size, list) and len(size) == 2 else 590

        html_path = get_resource_path("kakao_ui.html")
        if not app.test_mode and os.path.exists(html_path):
            with open(html_path, "r", encoding="utf-8") as f:
                html_content = f.read()
            self.window = webview.create_window(
                self.TITLE,
                html=html_content,
                js_api=QuickNoteBridgeApi(self),
                x=PARK_X, y=PARK_Y,
                width=w, height=h,
                min_size=(340, 430),
                resizable=True,
                frameless=True,
                easy_drag=False,
                shadow=True,
                on_top=False,
                focus=False,
                background_color="#FFFFFF",
            )
        else:
            self.window = webview.create_window(
                self.TITLE, url="about:blank",
                x=PARK_X, y=PARK_Y, width=w, height=h,
                frameless=True, focus=False,
            )

        self.window.events.shown += self._on_shown
        self.window.events.moved += self._on_moved
        self.window.events.resized += self._on_resized

    def _on_shown(self):
        for _ in range(50):
            if getattr(self.window, "native", None) is not None:
                self.form = self.window.native
                break
            time.sleep(0.05)
        if self.form is not None:
            self.scale = float(getattr(self.form, "_scale", 1.0) or 1.0)
            self.hwnd = self.form.Handle.ToInt64()
            hide_from_taskbar(self.hwnd)
            apply_rounded_corners(self.hwnd)
            _, _, w, h = self._resolve_open_rect()
            user32.SetWindowPos(self.hwnd, 0, PARK_X, PARK_Y, w, h, SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW)
        self.setup_done.set()

    def _on_moved(self, x, y):
        if self.visible and not self._anim_lock.locked() and self.form and self.form.Location.X > -5000:
            self.cfg["windowPos"] = [int(self.form.Location.X), int(self.form.Location.Y)]
            if nc:
                nc.save_config(self.cfg)

    def _on_resized(self, width, height):
        if self.visible and not self._anim_lock.locked() and self.form and self.form.Width >= 320:
            self.cfg["windowSize"] = [int(self.form.Width), int(self.form.Height)]
            if nc:
                nc.save_config(self.cfg)

    def _resolve_open_rect(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        size = self.cfg.get("windowSize")
        w = int(size[0]) if isinstance(size, list) and len(size) == 2 else round(390 * self.scale)
        h = int(size[1]) if isinstance(size, list) and len(size) == 2 else round(590 * self.scale)
        pos = self.cfg.get("windowPos")
        if isinstance(pos, list) and len(pos) == 2 and pos[0] > -5000:
            x, y = int(pos[0]), int(pos[1])
        else:
            prim = WF.Screen.PrimaryScreen.WorkingArea
            x = prim.Right - w - round(40 * self.scale)
            y = prim.Top + round(96 * self.scale)

        scr = WF.Screen.FromPoint(SD.Point(x + 80, y + 40))
        wa = scr.WorkingArea
        w = max(round(340 * self.scale), min(w, wa.Width - 20))
        h = max(round(430 * self.scale), min(h, wa.Height - 20))
        x = max(wa.Left + 4, min(x, wa.Right - w - 4))
        y = max(wa.Top + 4, min(y, wa.Bottom - h - 4))
        return x, y, w, h

    def apply_win32_opacity(self, pct):
        if not self.hwnd:
            return
        pct = max(45, min(100, int(pct)))
        style = user32.GetWindowLongPtrW(self.hwnd, GWL_EXSTYLE)
        user32.SetWindowLongPtrW(self.hwnd, GWL_EXSTYLE, style | WS_EX_LAYERED)
        alpha = int(255 * (pct / 100.0))
        ctypes.windll.user32.SetLayeredWindowAttributes(wintypes.HWND(self.hwnd), 0, alpha, LWA_ALPHA)

    def apply_topmost(self):
        from System import Action
        if not self.form or self.form.IsDisposed:
            return
        want = bool(self.cfg.get("alwaysOnTop", True)) and self.visible
        if self.form.InvokeRequired:
            self.form.Invoke(Action(lambda: setattr(self.form, "TopMost", want)))
        else:
            self.form.TopMost = want

    def _animate(self, r0, r1, steps=7, duration=0.11):
        x0, y0, w0, h0 = r0
        x1, y1, w1, h1 = r1
        flags = SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW
        for i in range(1, steps + 1):
            t = i / steps
            ease = 1.0 - (1.0 - t) ** 3
            user32.SetWindowPos(
                self.hwnd, 0,
                round(x0 + (x1 - x0) * ease),
                round(y0 + (y1 - y0) * ease),
                round(w0 + (w1 - w0) * ease),
                round(h0 + (h1 - h0) * ease),
                flags,
            )
            time.sleep(duration / steps)

    def toggle_collapsed(self, *args):
        self.set_collapsed(self.visible)

    def set_collapsed(self, make_collapsed):
        threading.Thread(target=self._worker, args=(bool(make_collapsed),), daemon=True).start()

    def _worker(self, make_collapsed):
        self.setup_done.wait(10)
        if not self.hwnd:
            return
        with self._anim_lock:
            want_visible = not make_collapsed
            if self.visible == want_visible:
                if want_visible:
                    user32.SetForegroundWindow(self.hwnd)
                return

            btn_rect = self.app.dock.button_screen_rect("quicknote") if self.app.dock else (400, 40, 180, 46)
            if want_visible:
                ex, ey, ew, eh = self._resolve_open_rect()
                self.visible = True
                self.app.dock.refresh()
                self._animate(btn_rect, (ex, ey, ew, eh))
                self.apply_topmost()
                if self.cfg.get("opacity", 100) < 100:
                    self.apply_win32_opacity(self.cfg["opacity"])
                user32.SetForegroundWindow(self.hwnd)
                try:
                    self.window.evaluate_js("window.focusComposer && window.focusComposer();")
                except Exception:
                    pass
            else:
                if self.form and not self.form.IsDisposed and self.form.Location.X > -5000:
                    cur_x, cur_y = self.form.Location.X, self.form.Location.Y
                    cur_w, cur_h = self.form.Width, self.form.Height
                    if cur_w >= 320 and cur_h >= 380:
                        self.cfg["windowPos"] = [cur_x, cur_y]
                        self.cfg["windowSize"] = [cur_w, cur_h]
                        if nc:
                            nc.save_config(self.cfg)
                else:
                    cur_x, cur_y, cur_w, cur_h = self._resolve_open_rect()

                self.visible = False
                self.apply_topmost()
                self.app.dock.refresh()
                self._animate((cur_x, cur_y, cur_w, cur_h), btn_rect)
                user32.SetWindowPos(
                    self.hwnd, 0, PARK_X, PARK_Y, cur_w, cur_h,
                    SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
                )
                if self.app.dock and self.app.dock.hwnd:
                    user32.SetForegroundWindow(self.app.dock.hwnd)

            self.app.refresh_tray()

    def bg_sync_roster(self):
        if not nc:
            return
        try:
            students = nc.sync_roster(self.cfg)
            if students:
                self.roster = students
                js_arg = json.dumps(students, ensure_ascii=False)
                self.window.evaluate_js(f"window.onRosterUpdated && window.onRosterUpdated({js_arg});")
        except Exception:
            pass

    def stop_hotkey_listener(self):
        tid = self.hotkey_thread_id
        self.hotkey_thread_id = None
        if tid:
            try:
                ctypes.windll.user32.PostThreadMessageW(tid, WM_QUIT_MSG, 0, 0)
            except Exception:
                pass

    def start_hotkey_listener(self):
        self.stop_hotkey_listener()
        mods, vk = _parse_qn_hotkey(self.cfg.get("hotkey", "Ctrl+Shift+Space"))

        def _loop():
            my_tid = kernel32.GetCurrentThreadId()
            self.hotkey_thread_id = my_tid
            if not ctypes.windll.user32.RegisterHotKey(None, 1, mods, vk):
                ctypes.windll.user32.RegisterHotKey(None, 1, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, _QN_VK_MAP["SPACE"])
            msg = wintypes.MSG()
            while ctypes.windll.user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
                if msg.message == WM_HOTKEY and "quicknote" in get_active_dock_keys(self.app.cfg):
                    self.toggle_collapsed()
                ctypes.windll.user32.TranslateMessage(ctypes.byref(msg))
                ctypes.windll.user32.DispatchMessageW(ctypes.byref(msg))
            ctypes.windll.user32.UnregisterHotKey(None, 1)
            if self.hotkey_thread_id == my_tid:
                self.hotkey_thread_id = None

        threading.Thread(target=_loop, daemon=True).start()

    def start_services(self):
        if (self.cfg.get("notionApiKey") or "").strip():
            threading.Thread(target=self.bg_sync_roster, daemon=True).start()
        self.start_hotkey_listener()


# ---------------------------------------------------------------- 첫 실행 온보딩 및 맞춤 설정 마법사 (구글 로그인 · 노션 연동/제외 · 학교 검색)
GOOGLE_DETECT_EMAIL_JS = r"""
(() => {
  const href = location.href || '';
  if (href.includes('accounts.google.com') || href.includes('/ServiceLogin')) {
    return {loggedIn: false, email: ''};
  }
  const nodes = [...document.querySelectorAll('[data-email], a[aria-label*="@"], button[aria-label*="@"], div[aria-label*="@"]')];
  for (const el of nodes) {
    const de = el.getAttribute('data-email') || '';
    if (de.includes('@')) return {loggedIn: true, email: de.trim()};
    const m = (el.getAttribute('aria-label') || '').match(/[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}/);
    if (m) return {loggedIn: true, email: m[0]};
  }
  if (href.includes('calendar.google.com/calendar') && document.readyState === 'complete') {
    const hasSignIn = [...document.querySelectorAll('a, button')].some(
      n => /^(로그인|Sign in)$/i.test((n.innerText || '').trim())
    );
    if (!hasSignIn) return {loggedIn: true, email: ''};
  }
  return {loggedIn: false, email: ''};
})()
"""


class SetupWizardApi:
    """setup_wizard.html 프론트엔드와 연결되는 Python API 브리지."""

    def __init__(self, dialog):
        self._d = dialog

    def get_init_data(self):
        app = self._d.app
        cfg = app.cfg
        active = get_active_dock_keys(cfg)
        qn_cfg = app.quick_note.cfg if app.quick_note else {}
        meal_cfg = cfg.get("widgets", {}).get("meal", {})
        morning_cfg = cfg.get("widgets", {}).get("morning", {})
        return {
            "isFirstRun": not bool(cfg.get("setup_completed", False)),
            "googleStatus": self._d.detect_google_status(),
            "enabledItems": active,
            "useNotion": "quicknote" in active,
            "morningUrl": morning_cfg.get("url", ""),
            "meal": {
                "schoolName": meal_cfg.get("school_name", ""),
                "atptCode": meal_cfg.get("atpt_code", ""),
                "schulCode": meal_cfg.get("schul_code", ""),
            },
            "autostart": app.autostart_enabled(),
            "messengerToKeep": bool(cfg.get("messenger_to_keep", True)),
            "appVersion": auto_updater.APP_VERSION if auto_updater else "5.2",
            "autoUpdate": {
                "enabled": bool(cfg.get("auto_update", {}).get("enabled", True)),
                "githubRepo": str(cfg.get("auto_update", {}).get("github_repo", "")),
                "folder": str(cfg.get("auto_update", {}).get("folder", "")),
            },
            "notion": {
                "notionApiKey": qn_cfg.get("notionApiKey", ""),
                "className": qn_cfg.get("className", "1반"),
                "hotkey": qn_cfg.get("hotkey", "Ctrl+Shift+Space"),
                "aiProvider": qn_cfg.get("aiProvider", "gemini"),
                "aiApiKey": qn_cfg.get("aiApiKey", ""),
                "dataSources": dict(qn_cfg.get("dataSources") or {}),
            },
        }

    def check_google_status(self):
        return self._d.detect_google_status()

    def open_google_login(self, logout_first=False):
        threading.Thread(target=self._d.open_google_login_popup, args=(bool(logout_first),), daemon=True).start()
        return {"ok": True}

    def open_external_url(self, url):
        if url:
            webbrowser.open(url)
        return True

    def search_schools(self, query):
        meal_key = self._d.app.cfg.get("widgets", {}).get("meal", {}).get("api_key", "")
        return search_neis_schools(query, api_key=meal_key)

    def discover_notion(self, api_key):
        if not nc:
            return {"ok": False, "error": "노션 모듈을 불러올 수 없습니다."}
        try:
            return nc.discover_notion_workspace(api_key)
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def provision_notion_dbs(self, api_key, parent_page_raw, class_name="1반"):
        if not nc:
            return {"ok": False, "error": "노션 모듈을 불러올 수 없습니다."}
        try:
            ds_map = nc.provision_teacher_notebook(api_key, parent_page_raw, class_name=class_name or "1반")
            return {"ok": True, "dataSources": ds_map}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def save_all(self, payload):
        self._d.apply_and_save(payload or {})
        return {"ok": True}

    def browse_update_folder(self, current_path=""):
        if not self._d.app.updater:
            return ""
        return self._d.app.updater.browse_folder_dialog(current_path or "")

    def check_update_now(self, folder="", github_repo=""):
        if not self._d.app.updater:
            return {"available": False, "reason": "no_updater"}
        return self._d.app.updater.check_now(
            manual=True,
            custom_folder=(folder or "").strip(),
            custom_repo=(github_repo or "").strip(),
        )

    def close_wizard(self):
        self._d.close()
        return True


class SetupWizardDialog:
    """쌤 데스크 초기 맞춤 설정 및 상시 환경설정 창 관리."""

    TITLE_INIT = "쌤 데스크 초기 맞춤 설정"
    TITLE_NORM = "쌤 데스크 맞춤 설정"
    LOGIN_TITLE = "구글 계정 로그인 · 쌤 데스크"

    def __init__(self, app):
        self.app = app
        self.window = None
        self.login_window = None
        self._lock = threading.Lock()

    def detect_google_status(self):
        cal = self.app.widgets.get("calendar")
        if not cal or not cal.window:
            return {"loggedIn": False, "email": ""}
        try:
            res = cal.window.evaluate_js(GOOGLE_DETECT_EMAIL_JS)
            if isinstance(res, dict):
                return {"loggedIn": bool(res.get("loggedIn")), "email": str(res.get("email") or "")}
        except Exception:
            pass
        return {"loggedIn": False, "email": ""}

    def _notify_wizard_google_status(self, st):
        if not self.window:
            return
        try:
            arg = json.dumps(st, ensure_ascii=False)
            self.window.evaluate_js(f"window.__onGoogleStatusUpdate && window.__onGoogleStatusUpdate({arg});")
        except Exception:
            pass

    def open(self, is_first_run=False):
        threading.Thread(target=self._open_worker, args=(bool(is_first_run),), daemon=True).start()

    def _open_worker(self, is_first_run):
        with self._lock:
            if self.window is not None:
                for t in (self.TITLE_INIT, self.TITLE_NORM):
                    hwnd = user32.FindWindowW(None, t)
                    if hwnd:
                        user32.ShowWindow(hwnd, SW_RESTORE)
                        user32.SetForegroundWindow(hwnd)
                        return
            html_path = get_resource_path("setup_wizard.html")
            if not os.path.exists(html_path):
                return
            with open(html_path, "r", encoding="utf-8") as f:
                html_content = f.read()

            title = self.TITLE_INIT if is_first_run else self.TITLE_NORM
            try:
                scr = webview.screens[0]
                ww, wh = 710, min(800, max(640, scr.height - 90))
                wx = max(20, (scr.width - ww) // 2)
                wy = max(24, (scr.height - wh) // 2)
            except Exception:
                ww, wh, wx, wy = 710, 760, 180, 60

            win = webview.create_window(
                title,
                html=html_content,
                js_api=SetupWizardApi(self),
                x=wx, y=wy, width=ww, height=wh,
                min_size=(600, 560),
                resizable=True,
                on_top=False,
                background_color="#F1F5F9",
            )
            self.window = win

            def _on_closed():
                if self.window is win:
                    self.window = None

            win.events.closed += _on_closed

        time.sleep(0.35)
        hwnd = user32.FindWindowW(None, title)
        if hwnd:
            apply_rounded_corners(hwnd)
            user32.SetForegroundWindow(hwnd)

    def open_google_login_popup(self, logout_first=False):
        if self.login_window is not None:
            hwnd = user32.FindWindowW(None, self.LOGIN_TITLE)
            if hwnd:
                if logout_first:
                    try:
                        self.login_window.load_url(
                            "https://accounts.google.com/Logout?hl=ko&continue="
                            "https%3A%2F%2Faccounts.google.com%2FServiceLogin%3Fhl%3Dko%26continue%3D"
                            "https%253A%252F%252Fcalendar.google.com%252Fcalendar%252Fu%252F0%252Fr"
                        )
                    except Exception:
                        pass
                user32.ShowWindow(hwnd, SW_RESTORE)
                user32.SetForegroundWindow(hwnd)
                return

        if logout_first:
            target_url = (
                "https://accounts.google.com/Logout?hl=ko&continue="
                "https%3A%2F%2Faccounts.google.com%2FServiceLogin%3Fhl%3Dko%26continue%3D"
                "https%253A%252F%252Fcalendar.google.com%252Fcalendar%252Fu%252F0%252Fr"
            )
        else:
            target_url = (
                "https://accounts.google.com/AccountChooser?hl=ko&continue="
                "https%3A%2F%2Fcalendar.google.com%2Fcalendar%2Fu%2F0%2Fr"
            )

        try:
            scr = webview.screens[0]
            lw, lh = 560, 700
            lx = max(30, (scr.width - lw) // 2)
            ly = max(30, (scr.height - lh) // 2)
        except Exception:
            lw, lh, lx, ly = 560, 700, 220, 80

        closed_evt = threading.Event()
        lwin = webview.create_window(
            self.LOGIN_TITLE,
            url=target_url,
            x=lx, y=ly, width=lw, height=lh,
            min_size=(420, 520),
            resizable=True,
            on_top=True,
            background_color="#FFFFFF",
        )
        self.login_window = lwin

        def _on_login_closed():
            closed_evt.set()
            if self.login_window is lwin:
                self.login_window = None
            self.app.reload_google_widgets()
            time.sleep(2.0)
            self._notify_wizard_google_status(self.detect_google_status())

        lwin.events.closed += _on_login_closed

        # 로그인 완료(구글 캘린더 진입) 자동 감지 루프
        saw_accounts = False
        while not closed_evt.is_set():
            time.sleep(0.8)
            if closed_evt.is_set():
                break
            try:
                href = lwin.evaluate_js("location.href") or ""
            except Exception:
                continue
            if "accounts.google.com" in href:
                saw_accounts = True
            elif "calendar.google.com/calendar" in href:
                st = None
                try:
                    st = lwin.evaluate_js(GOOGLE_DETECT_EMAIL_JS)
                except Exception:
                    pass
                status_obj = {
                    "loggedIn": True,
                    "email": (st.get("email") if isinstance(st, dict) else "") or "",
                }
                self.app.reload_google_widgets()
                self._notify_wizard_google_status(status_obj)
                if saw_accounts:
                    time.sleep(1.0)
                    try:
                        lwin.destroy()
                    except Exception:
                        pass
                    break

    def apply_and_save(self, payload):
        app = self.app
        cfg = app.cfg

        use_notion = bool(payload.get("useNotion", True))
        raw_enabled = payload.get("enabledItems") or list(DOCK_ORDER)
        enabled = [k for k in DOCK_ORDER if k in raw_enabled]
        if use_notion and "quicknote" not in enabled:
            idx = enabled.index("meal") + 1 if "meal" in enabled else len(enabled)
            enabled.insert(idx, "quicknote")
        elif not use_notion and "quicknote" in enabled:
            enabled = [k for k in enabled if k != "quicknote"]
        if not enabled:
            enabled = ["calendar"]

        cfg["enabled_items"] = enabled
        cfg["setup_completed"] = True
        cfg["messenger_to_keep"] = bool(payload.get("messengerToKeep", True))

        # 자동 업데이트 설정 반영 (GitHub Releases + 공유 폴더)
        au_in = payload.get("autoUpdate") or {}
        au_cfg = cfg.setdefault("auto_update", {"enabled": True, "github_repo": "", "folder": "", "last_installed_sig": "", "skipped_sig": ""})
        au_cfg["enabled"] = bool(au_in.get("enabled", True))
        au_cfg["github_repo"] = (au_in.get("githubRepo") or "").strip()
        au_cfg["folder"] = (au_in.get("folder") or "").strip()

        # 아침활동 링크 반영
        new_morning_url = (payload.get("morningUrl") or "").strip()
        old_morning_url = (cfg["widgets"]["morning"].get("url") or "").strip()
        cfg["widgets"]["morning"]["url"] = new_morning_url
        if new_morning_url != old_morning_url and "morning" in app.widgets:
            app.widgets["morning"].apply_url(new_morning_url)

        # 급식 학교 설정 반영
        meal_in = payload.get("meal") or {}
        meal_cfg = cfg["widgets"]["meal"]
        new_sn = (meal_in.get("schoolName") or "").strip()
        new_atpt = (meal_in.get("atptCode") or "").strip()
        new_schul = (meal_in.get("schulCode") or "").strip()
        school_changed = (
            new_sn != meal_cfg.get("school_name", "")
            or new_atpt != meal_cfg.get("atpt_code", "")
            or new_schul != meal_cfg.get("schul_code", "")
        )
        meal_cfg["school_name"] = new_sn
        meal_cfg["atpt_code"] = new_atpt
        meal_cfg["schul_code"] = new_schul
        if school_changed and "meal" in app.widgets:
            app.widgets["meal"].refresh_school_info()

        # 자동 실행 설정 반영
        want_auto = bool(payload.get("autostart", True))
        if want_auto != app.autostart_enabled():
            app.set_autostart(want_auto)

        # 노션 교무수첩 설정 반영
        n_in = payload.get("notion") or {}
        if app.quick_note:
            qcfg = app.quick_note.cfg
            qcfg["notionApiKey"] = (n_in.get("notionApiKey") or "").strip()
            qcfg["className"] = (n_in.get("className") or "1반").strip() or "1반"
            qcfg["hotkey"] = (n_in.get("hotkey") or "Ctrl+Shift+Space").strip()
            qcfg["aiProvider"] = (n_in.get("aiProvider") or "gemini").strip()
            qcfg["aiApiKey"] = (n_in.get("aiApiKey") or "").strip()
            ds_in = n_in.get("dataSources") or {}
            if isinstance(ds_in, dict):
                ds_clean = dict(qcfg.get("dataSources") or {})
                for k, v in ds_in.items():
                    ds_clean[k] = nc.extract_notion_id(v) if nc else (v or "").strip()
                qcfg["dataSources"] = ds_clean
            if nc:
                nc.save_config(qcfg)

        with app._lock:
            save_config(cfg)

        app.apply_runtime_settings()
        threading.Timer(0.15, self.close).start()

    def close(self):
        win = self.window
        self.window = None
        if win is not None:
            try:
                win.destroy()
            except Exception:
                pass


# ---------------------------------------------------------------- 통합 App 컨트롤러 (쌤 데스크)
class App:
    def __init__(self, test_mode=False):
        self.test_mode = test_mode
        self.cfg = load_config()
        self.dock = UnifiedDock(self)
        self.widgets = {k: ManagedWidget(self, k) for k in WEB_WIDGET_ORDER}
        self.quick_note = EmbeddedQuickNote(self)
        self.sticky_memo = sticky_memo.StickyMemoManager(self, DATA_DIR) if sticky_memo else None
        self.classroom_tools = classroom_tools.ClassroomToolsManager(self, DATA_DIR) if classroom_tools else None
        self.doc_toolkit = doc_toolkit.DocToolkitManager(self) if doc_toolkit else None
        self.quick_print = quick_print.QuickPrintManager(self) if quick_print else None
        self.purchase_req = purchase_req.PurchaseReqManager(self, DATA_DIR) if purchase_req else None
        self.class_magic = class_magic.ClassMagicManager(self, DATA_DIR) if class_magic else None
        self.cloud_sync = cloud_sync.CloudSyncManager(self, DATA_DIR) if cloud_sync else None
        self.updater = auto_updater.SharedDriveAutoUpdater(self) if auto_updater else None
        self.class_mode = False
        self.tools = {k: ExternalToolRunner(self, k) for k in TOOL_ORDER}
        self.keep_saver = KeepSaver()
        self.messenger = MessengerWatcher(self)
        self.google_adder = GoogleAdder()
        self.confirm_dialog = ConfirmDialog(self)
        self.setup_wizard = SetupWizardDialog(self)
        self._save_at = 0.0
        self._last_tool_states = {}
        self._lock = threading.Lock()
        self.tray = None

    def open_setup_wizard(self, is_first_run=False):
        self.setup_wizard.open(is_first_run=is_first_run)

    def reload_google_widgets(self):
        for gk in ("calendar", "keep", "tasks"):
            w = self.widgets.get(gk)
            if w:
                w.go_home()

    def send_memo_to_notion(self, title, body):
        """바탕화면 메모 내용을 노션 디지털 교무수첩 입력창으로 1클릭 전송합니다."""
        if not self.quick_note:
            return
        combined = " ".join(p for p in ((title or "").strip(), (body or "").strip()) if p).strip()
        if not combined:
            return

        def _worker():
            self.quick_note.set_collapsed(False)
            time.sleep(0.32)
            js_txt = json.dumps(combined, ensure_ascii=False)
            js = (
                "(() => {"
                "  const el = document.getElementById('composerInput');"
                f"  if (!el) return; el.value = {js_txt};"
                "  el.dispatchEvent(new Event('input')); el.focus();"
                "})();"
            )
            try:
                self.quick_note.window.evaluate_js(js)
            except Exception:
                pass

        threading.Thread(target=_worker, daemon=True).start()

    def send_memo_to_calendar(self, title, body):
        """바탕화면 메모 내용을 구글 캘린더 일정 / 할 일 등록 창으로 1클릭 전송합니다."""
        full_text = "\n".join(p for p in ((title or "").strip(), (body or "").strip()) if p).strip()
        if not full_text:
            return

        def _worker():
            suggestion = None
            if schedule:
                try:
                    suggestion = schedule.suggest_event(full_text)
                except Exception:
                    suggestion = None
            if not suggestion:
                first_line = (title or "").strip() or full_text.splitlines()[0][:40]
                suggestion = {
                    "kind": "event",
                    "title": first_line,
                    "date": datetime.date.today().isoformat(),
                    "time": "",
                }
            answer = self.confirm_dialog.ask(suggestion, full_text)
            if not answer or not answer.get("date"):
                return
            details = full_text[:600] + f"\n\n(쌤 데스크 바탕화면 메모 · {time.strftime('%Y-%m-%d %H:%M')})"
            if answer["kind"] == "event":
                ok, reason = self.google_adder.add_event(
                    answer["title"], answer["date"], answer.get("start", ""), answer.get("end", ""), details
                )
                what = "캘린더 일정"
            else:
                ok, reason = self.google_adder.add_task(answer["title"], answer["date"])
                what = "할 일"
            if ok:
                self.notify(f"{what}에 추가했어요", f"{answer['title']} · {answer['date']}")
            else:
                self.notify(f"{what} 추가 실패", reason[:180] or "알 수 없는 오류")

        threading.Thread(target=_worker, daemon=True).start()

    def apply_runtime_settings(self):
        """맞춤 설정 변경 사항(기능 빼기/추가, 노션 단축키 활성/해제, 런처 바 크기 조정)을 재시작 없이 즉시 반영합니다."""
        active = get_active_dock_keys(self.cfg)
        for k, w in self.widgets.items():
            if k not in active and not w.conf.get("collapsed", True):
                w.set_collapsed(True)

        if self.quick_note:
            if "quicknote" in active:
                self.quick_note.start_hotkey_listener()
                if (self.quick_note.cfg.get("notionApiKey") or "").strip():
                    threading.Thread(target=self.quick_note.bg_sync_roster, daemon=True).start()
            else:
                if self.quick_note.visible:
                    self.quick_note.set_collapsed(True)
                self.quick_note.stop_hotkey_listener()

        if self.sticky_memo:
            if "memo" in active:
                self.sticky_memo.start_services()
                self.sticky_memo.restore_open_memos()
            else:
                self.sticky_memo.hide_all()

        if self.doc_toolkit and "converter" not in active:
            self.doc_toolkit.hide()
        if getattr(self, "quick_print", None) and "quickprint" not in active:
            self.quick_print.hide()
        if getattr(self, "purchase_req", None) and "poomui" not in active:
            self.purchase_req.hide()
        if getattr(self, "class_magic", None) and "magic" not in active:
            self.class_magic.hide()

        self.dock.resize_and_redraw()
        self.refresh_tray(rebuild=True)

    def schedule_save(self):
        self._save_at = time.time() + 0.8
        if getattr(self, "cloud_sync", None):
            self.cloud_sync.notify_local_change()

    def toggle_class_mode(self, *args):
        self.set_class_mode(not self.class_mode)

    def set_class_mode(self, enabled):
        """수업 모드 ↔ 업무 모드 원클릭 전환.
        수업 모드 ON: 캘린더·Keep·Tasks·교무수첩·상용구·바탕화면 메모를 즉시 숨기고 수업 도구만 표시.
        업무 모드 복귀: 숨겼던 바탕화면 메모와 전체 런처 바를 원상태로 복원.
        """
        want = bool(enabled)
        if want == self.class_mode:
            return
        self.class_mode = want
        if want:
            for k in ("calendar", "keep", "tasks"):
                w = self.widgets.get(k)
                if w and not w.conf.get("collapsed", True):
                    w.set_collapsed(True)
            if self.quick_note and self.quick_note.visible:
                self.quick_note.set_collapsed(True)
            if self.classroom_tools:
                self.classroom_tools.hide_non_class_tools()
            if self.doc_toolkit:
                self.doc_toolkit.hide()
            if getattr(self, "quick_print", None):
                self.quick_print.hide()
            if getattr(self, "purchase_req", None):
                self.purchase_req.hide()
            if self.sticky_memo:
                self.sticky_memo.suspend_for_class_mode()
        else:
            if self.sticky_memo and "memo" in get_active_dock_keys(self.cfg, class_mode=False):
                self.sticky_memo.resume_from_class_mode()

        self.dock.resize_and_redraw()
        self.refresh_tray(rebuild=True)

    def collapse_all(self, *args):
        for w in self.widgets.values():
            if not w.conf.get("collapsed", True):
                w.set_collapsed(True)
        if self.quick_note and self.quick_note.visible:
            self.quick_note.set_collapsed(True)
        if self.sticky_memo:
            self.sticky_memo.hide_home()
        if self.classroom_tools:
            self.classroom_tools.hide_all()
        if self.doc_toolkit:
            self.doc_toolkit.hide()
        if getattr(self, "quick_print", None):
            self.quick_print.hide()
        if getattr(self, "purchase_req", None):
            self.purchase_req.hide()
        if getattr(self, "class_magic", None):
            self.class_magic.hide()

    def _background(self):
        while True:
            time.sleep(1.0)
            if self.dock.hwnd and user32.IsIconic(self.dock.hwnd):
                user32.ShowWindow(self.dock.hwnd, SW_RESTORE)
            for w in self.widgets.values():
                if w.hwnd and not w.conf.get("collapsed", True) and user32.IsIconic(w.hwnd):
                    user32.ShowWindow(w.hwnd, SW_RESTORE)

            # 판서/QR 실행 상태 변화 감지 시 런처 바 점(●) 자동 갱신
            cur_tool_states = {k: t.is_active() for k, t in self.tools.items()}
            if cur_tool_states != self._last_tool_states:
                self._last_tool_states = cur_tool_states
                self.dock.refresh()
                self.refresh_tray()

            if self._save_at and time.time() >= self._save_at:
                self._save_at = 0.0
                with self._lock:
                    save_config(self.cfg)

    @staticmethod
    def _run_command():
        if getattr(sys, "frozen", False):
            return f'"{sys.executable}"'
        pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        return f'"{pyw}" "{os.path.abspath(__file__)}"'

    def autostart_enabled(self, item=None):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
                winreg.QueryValueEx(k, APP_NAME)
                return True
        except OSError:
            return False

    def set_autostart(self, want_enabled):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
                if want_enabled:
                    winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ, self._run_command())
                elif self.autostart_enabled():
                    winreg.DeleteValue(k, APP_NAME)
        except OSError:
            pass
        self.refresh_tray()

    def toggle_autostart(self, *args):
        self.set_autostart(not self.autostart_enabled())

    @staticmethod
    def _icon_image():
        sd_png = get_resource_path("icons", "ssaem_desk.png")
        if os.path.exists(sd_png):
            try:
                return Image.open(sd_png).convert("RGBA").resize((64, 64), Image.Resampling.LANCZOS)
            except Exception:
                pass
        img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
        img.alpha_composite(get_widget_icon_rgba("calendar", 58), (3, 3))
        return img

    def _build_menu(self):
        active = get_active_dock_keys(self.cfg)

        def make_toggle(w):
            return lambda: w.toggle_collapsed()

        def make_checked(w):
            return lambda item: not bool(w.conf.get("collapsed", True))

        def make_tool_trigger(runner):
            return lambda: runner.trigger()

        def make_tool_checked(runner):
            return lambda item: runner.is_active()

        items = [
            pystray.MenuItem("⚙️ 쌤 데스크 맞춤 설정", lambda: self.open_setup_wizard()),
            pystray.MenuItem(
                "☁️ PC 간 데이터 동기화 · 백업/복원",
                lambda: self.cloud_sync.open_dialog() if self.cloud_sync else None,
            ),
            pystray.MenuItem(
                "🔄 업데이트 확인 (GitHub · 공유폴더)",
                lambda: threading.Thread(target=self.updater.check_now, kwargs={"manual": True}, daemon=True).start() if self.updater else None,
            ),
            pystray.MenuItem(
                "💼 업무 모드로 복귀" if self.class_mode else "🎬 수업 모드로 전환",
                lambda: self.toggle_class_mode(),
                checked=lambda item: bool(self.class_mode),
            ),
            pystray.Menu.SEPARATOR,
        ]
        for k in WEB_WIDGET_ORDER:
            if k not in active:
                continue
            w = self.widgets[k]
            items.append(pystray.MenuItem(f"{w.display_title()} 열기/접기", make_toggle(w), checked=make_checked(w)))
        if "quicknote" in active and self.quick_note:
            items.append(pystray.MenuItem(
                "노션 디지털 교무수첩 열기/접기",
                lambda: self.quick_note.toggle_collapsed(),
                checked=lambda item: bool(self.quick_note.visible),
            ))
        if "memo" in active and self.sticky_memo:
            items.append(pystray.Menu.SEPARATOR)
            items.append(pystray.MenuItem(
                "📝 메모 홈 열기",
                lambda: self.sticky_memo.show_home(),
                checked=lambda item: bool(self.sticky_memo.home and self.sticky_memo.home.is_open()),
            ))
            items.append(pystray.MenuItem(
                "➕ 새 바탕화면 메모 붙이기",
                lambda: self.sticky_memo.create_new_memo(),
            ))
        if self.classroom_tools:
            ct_active = [k for k in CLASSROOM_TOOL_ORDER if k in active]
            if ct_active:
                items.append(pystray.Menu.SEPARATOR)
                if "timer" in ct_active:
                    items.append(pystray.MenuItem(
                        "⏱️ 수업 비주얼 타이머",
                        lambda: self.classroom_tools.toggle_timer(),
                        checked=lambda item: self.classroom_tools.is_active("timer"),
                    ))
                if "timetable" in ct_active:
                    items.append(pystray.MenuItem(
                        "🕒 우리 반 시간표 · 학사일정 D-Day",
                        lambda: self.classroom_tools.toggle_timetable(),
                        checked=lambda item: self.classroom_tools.is_active("timetable"),
                    ))
                if "picker" in ct_active:
                    items.append(pystray.MenuItem(
                        "🎲 우리 반 학생 뽑기",
                        lambda: self.classroom_tools.toggle_picker(),
                        checked=lambda item: self.classroom_tools.is_active("picker"),
                    ))
                if "seat" in ct_active:
                    items.append(pystray.MenuItem(
                        "🪑 자리 바꾸기 · 모둠 점수판",
                        lambda: self.classroom_tools.toggle_seat(),
                        checked=lambda item: self.classroom_tools.is_active("seat"),
                    ))
                if "notice" in ct_active:
                    items.append(pystray.MenuItem(
                        "📋 알림장 원클릭 생성기",
                        lambda: self.classroom_tools.toggle_notice(),
                        checked=lambda item: self.classroom_tools.is_active("notice"),
                    ))
                if "snippets" in ct_active:
                    items.append(pystray.MenuItem(
                        "✂️ 상용구 클립보드",
                        lambda: self.classroom_tools.toggle_snippets(),
                        checked=lambda item: self.classroom_tools.is_active("snippets"),
                    ))
        if "magic" in active and getattr(self, "class_magic", None):
            items.append(pystray.MenuItem(
                "✨ 교실 매직 5종 (소음·효과음·구슬병·유튜브·스포트라이트)",
                lambda: self.class_magic.toggle(),
                checked=lambda item: self.class_magic.is_active(),
            ))
        if "converter" in active and self.doc_toolkit:
            items.append(pystray.MenuItem(
                "📄 문서 · OCR · PDF · 모자이크 · 누끼(배경제거)",
                lambda: self.doc_toolkit.toggle(),
                checked=lambda item: self.doc_toolkit.is_active(),
            ))
        if "quickprint" in active and getattr(self, "quick_print", None):
            items.append(pystray.MenuItem(
                "🖨️ 빠른 인쇄 (드래그&드롭)",
                lambda: self.quick_print.toggle(),
                checked=lambda item: self.quick_print.is_active(),
            ))
        if "poomui" in active and getattr(self, "purchase_req", None):
            items.append(pystray.MenuItem(
                "🧾 스샷 품의서 (K-에듀파인)",
                lambda: self.purchase_req.toggle(),
                checked=lambda item: self.purchase_req.is_active(),
            ))
        active_tools = [tk for tk in TOOL_ORDER if tk in active]
        if active_tools:
            items.append(pystray.Menu.SEPARATOR)
            for tk_key in active_tools:
                if tk_key == "capture":
                    items.append(pystray.MenuItem(
                        "📸 화면 캡처 → 판서 보내기",
                        lambda: self.classroom_tools.start_capture_to_panseo() if self.classroom_tools else None,
                    ))
                    continue
                t = self.tools[tk_key]
                items.append(pystray.MenuItem(
                    f"{t.meta['title']} 실행",
                    make_tool_trigger(t),
                    checked=make_tool_checked(t),
                ))
        items += [
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("▲ 열린 창 모두 접기", self.collapse_all),
            pystray.MenuItem("📐 바 모양: 2줄 (콤팩트)", lambda: self.dock.set_layout_mode("double"), checked=lambda item: self.dock.layout_mode() == "double"),
            pystray.MenuItem("📐 바 모양: 카테고리 서랍 (초미니)", lambda: self.dock.set_layout_mode("drawer"), checked=lambda item: self.dock.layout_mode() == "drawer"),
            pystray.MenuItem("📐 바 모양: 1줄 (슬림)", lambda: self.dock.set_layout_mode("single"), checked=lambda item: self.dock.layout_mode() == "single"),
            pystray.MenuItem("⇅ 런처 바 가로/세로 전환", lambda: self.dock.toggle_orientation()),
            pystray.MenuItem(
                "📌 런처 바 항상 위에 띄우기",
                lambda: self.dock.toggle_pin(),
                checked=lambda item: bool(self.dock.conf.get("on_top", True)),
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(
                "소통메신저 쪽지 별표 → Keep 저장",
                self.toggle_messenger,
                checked=lambda item: self.cfg.get("messenger_to_keep", True),
            ),
            pystray.MenuItem(
                "쪽지에서 일정/할 일 찾아 물어보기",
                self.toggle_schedule,
                checked=lambda item: self.cfg.get("schedule_suggest", True),
            ),
            pystray.MenuItem("윈도우 시작 시 자동 실행", self.toggle_autostart, checked=self.autostart_enabled),
            pystray.MenuItem("위치 초기화", self.reset_positions),
            pystray.MenuItem("종료", self.quit),
        ]
        return pystray.Menu(*items)

    def notify(self, title, message):
        if self.tray:
            try:
                self.tray.notify(message, title)
            except Exception:
                pass

    def toggle_messenger(self):
        self.cfg["messenger_to_keep"] = not self.cfg.get("messenger_to_keep", True)
        self.schedule_save()
        self.refresh_tray()

    def toggle_schedule(self):
        self.cfg["schedule_suggest"] = not self.cfg.get("schedule_suggest", True)
        self.schedule_save()
        self.refresh_tray()

    def refresh_tray(self, rebuild=False):
        if self.tray:
            try:
                if rebuild:
                    self.tray.menu = self._build_menu()
                self.tray.update_menu()
            except Exception:
                pass

    def reset_positions(self, *args):
        import System.Windows.Forms as WF
        prim = WF.Screen.PrimaryScreen.WorkingArea
        dw, dh = self.dock.phys_size()
        self.dock.conf["x"] = prim.Right - dw - round(36 * self.dock.scale)
        self.dock.conf["y"] = prim.Top + round(32 * self.dock.scale)
        if self.dock.hwnd:
            user32.SetWindowPos(
                self.dock.hwnd, 0, self.dock.conf["x"], self.dock.conf["y"], dw, dh,
                SWP_NOZORDER | SWP_SHOWWINDOW,
            )
            self.dock.refresh()

        for k in WIDGET_ORDER:
            d = WIDGETS[k]
            w = self.widgets[k]
            w.conf.update(x=d["x"], y=d["y"], width=d["width"], height=d["height"])
            if not w.conf.get("collapsed", True) and w.hwnd:
                ex, ey, ew, eh = w._resolve_open_rect()
                user32.SetWindowPos(w.hwnd, 0, ex, ey, ew, eh, SWP_NOZORDER | SWP_SHOWWINDOW)
        self.schedule_save()

    def quit(self, *args):
        if not self.test_mode:
            with self._lock:
                save_config(self.cfg)
        if self.tray:
            try:
                self.tray.stop()
            except Exception:
                pass
        os._exit(0)

    def _on_started(self):
        # 첫 번째 위젯의 WinForms STA 스레드를 빌려 통합 런처 바(Dock)를 생성합니다.
        first_w = self.widgets[WIDGET_ORDER[0]]
        first_w.setup_done.wait(15)
        from System import Action
        if first_w.form is not None:
            first_w.form.Invoke(Action(lambda: self.dock.create_on_ui_thread(scale=first_w.scale)))

        if not self.test_mode:
            save_config(self.cfg)

        if self.test_mode:
            for w in self.widgets.values():
                w.setup_done.wait(10)
            self.quick_note.setup_done.wait(10)
            assert self.dock.hwnd, "Dock HWND not created"
            w_full, h_full = self.dock.form.Width, self.dock.form.Height

            # 펼치기 및 접기 통합 동작 검증 (캘린더 + 교무수첩)
            cal = self.widgets["calendar"]
            cal._collapsed_worker(False)
            assert not cal.conf["collapsed"] and cal.form.Location.X > -5000
            cal._collapsed_worker(True)
            assert cal.conf["collapsed"]

            self.quick_note._worker(False)
            assert self.quick_note.visible and self.quick_note.form.Location.X > -5000

            # '노션 안 씀(기능 빼기)' 적용 시 교무수첩 자동 닫힘 + 슬림 바 동적 축소 검증!
            orig_items = list(self.cfg.get("enabled_items", DOCK_ORDER))
            self.cfg["enabled_items"] = [k for k in orig_items if k != "quicknote"]
            self.apply_runtime_settings()
            time.sleep(0.35)
            assert "quicknote" not in self.dock.active_keys(), "quicknote should be excluded"
            assert not self.quick_note.visible, "quicknote should auto-hide when disabled"
            assert (self.dock.form.Height < h_full) or (self.dock.form.Width < w_full), "Slim dock did not shrink"
            w_shrunk, h_shrunk = self.dock.form.Width, self.dock.form.Height

            # 다시 켰을 때 복원 검증
            self.cfg["enabled_items"] = orig_items
            self.apply_runtime_settings()
            time.sleep(0.25)
            assert (self.dock.form.Width, self.dock.form.Height) == (w_full, h_full)

            # X 미니 접기 → 복원 검증
            self.dock.toggle_minimized()
            time.sleep(0.2)
            assert self.dock.form.Width <= 65 and self.dock.form.Height <= 65
            self.dock.toggle_minimized()
            time.sleep(0.2)

            self.dock.toggle_orientation()
            self.dock.toggle_orientation()

            # 바탕화면 메모 8대 기능 통합 검증 (생성 → 체크리스트 → 제목줄 접기 → 글자확대 → 투명도/잠금 → X 보관 → 메모 홈)
            if self.sticky_memo:
                self.sticky_memo.create_new_memo()
                time.sleep(0.35)
                assert len(self.sticky_memo.open_forms) >= 1, "Sticky memo form did not open"
                mid = next(iter(self.sticky_memo.open_forms.keys()))
                nf = self.sticky_memo.open_forms[mid]
                self.dock.ui(lambda: (
                    nf.toggle_mode(),
                    nf.adjust_font_size(2.0),
                    nf.set_opacity(85),
                    nf.toggle_lock(),
                    nf.toggle_shade(),
                ))
                time.sleep(0.25)
                assert nf.memo["mode"] == "checklist" and nf.memo["shaded"] and nf.memo["locked"]
                self.dock.ui(lambda: (nf.toggle_shade(), nf.toggle_mode(), nf.close_to_home()))
                time.sleep(0.25)
                assert mid not in self.sticky_memo.open_forms, "Sticky memo did not close"
                assert any(m["id"] == mid for m in self.sticky_memo.store.get("memos", [])), "Closed memo lost from Memo Home"
                self.sticky_memo.show_home()
                time.sleep(0.25)
                assert self.sticky_memo.home and self.sticky_memo.home.is_open(), "Memo Home did not open"
                self.sticky_memo.hide_home()
                time.sleep(0.2)

            # 교실 도구 3종(타이머·시간표/D-Day·상용구) 및 [수업 모드] ↔ [업무 모드] 전환 검증
            if self.classroom_tools:
                self.classroom_tools.toggle_timer()
                self.classroom_tools.toggle_timetable()
                self.classroom_tools.toggle_snippets()
                time.sleep(0.35)
                assert self.classroom_tools.is_active("timer"), "VisualTimerForm did not open"
                assert self.classroom_tools.is_active("timetable"), "TimetableDdayForm did not open"
                assert self.classroom_tools.is_active("snippets"), "SnippetsForm did not open"

                # 수업 모드 ON -> 개인창/상용구 자동 숨김 + 슬림 바 축소 검증
                self.set_class_mode(True)
                time.sleep(0.35)
                assert self.class_mode is True
                assert not self.classroom_tools.is_active("snippets"), "Snippets should hide in class mode"
                assert self.classroom_tools.is_active("timer"), "Timer should stay open in class mode"
                assert "calendar" not in self.dock.active_keys(), "Calendar should be hidden from dock in class mode"
                assert (self.dock.form.Height < h_full) or (self.dock.form.Width < w_full), "Dock should shrink in class mode"

                # 업무 모드 복귀 -> 원래 크기 복원 검증
                self.set_class_mode(False)
                time.sleep(0.3)
                assert self.class_mode is False
                assert (self.dock.form.Width, self.dock.form.Height) == (w_full, h_full)
                self.classroom_tools.hide_all()
                time.sleep(0.2)

            print("SSAEMDESK_LIVE_TEST_OK", w_full, "->", w_shrunk, flush=True)
            self.quit()
            return

        if "quicknote" in get_active_dock_keys(self.cfg):
            self.quick_note.start_services()
        if "memo" in get_active_dock_keys(self.cfg) and self.sticky_memo:
            self.sticky_memo.start_services()
            self.sticky_memo.restore_open_memos()
        self.tray = pystray.Icon(APP_NAME, self._icon_image(), DISPLAY_APP_NAME, self._build_menu())
        self.tray.run_detached()
        threading.Thread(target=self._background, daemon=True).start()
        threading.Thread(target=self.messenger.run, daemon=True).start()
        if self.updater:
            self.updater.start()
        if self.cloud_sync:
            self.cloud_sync.start()

        # 새 PC(처음 설치 후 첫 실행)에서는 맞춤 설정 마법사를 자동으로 열어 안내합니다!
        if not self.cfg.get("setup_completed", False):
            threading.Timer(0.6, lambda: self.open_setup_wizard(is_first_run=True)).start()

    def run(self):
        t_storage = os.path.join(os.environ.get("TEMP", "."), "gw_test_webview") if self.test_mode else STORAGE_PATH
        os.makedirs(t_storage, exist_ok=True)
        webview.start(
            self._on_started,
            gui="edgechromium",
            user_agent=USER_AGENT,
            private_mode=False,
            storage_path=t_storage,
        )


def run_selftest(preview_dir=None):
    import clr
    clr.AddReference("System.Drawing")
    clr.AddReference("System.Windows.Forms")

    assert os.path.exists(get_resource_path("tools", "Panseo.exe")), "Panseo.exe missing"
    assert os.path.exists(get_resource_path("kakao_ui.html")), "kakao_ui.html missing"
    assert os.path.exists(get_resource_path("setup_wizard.html")), "setup_wizard.html missing"
    import qrmaker_tool  # noqa: F401
    import notion_client  # noqa: F401
    import smart_organizer  # noqa: F401
    import sticky_memo as _sm  # noqa: F401
    import classroom_tools as _ct  # noqa: F401
    import auto_updater as _au  # noqa: F401
    import ezedu_sync as _ez  # noqa: F401

    w12v, h12v = calc_dock_logical_size(DOCK_ORDER, "vertical")
    w12h, h12h = calc_dock_logical_size(DOCK_ORDER, "horizontal")
    wcv, hcv = calc_dock_logical_size(CLASS_MODE_KEYS, "vertical")
    wm, hm = calc_dock_logical_size(DOCK_ORDER, "vertical", minimized=True)

    v_slim = render_dock_pil(w12v, h12v, "vertical", 1.0, {"calendar": True, "memo": True, "timer": True}, True, active_keys=DOCK_ORDER)
    h_slim = render_dock_pil(w12h, h12h, "horizontal", 1.0, {"calendar": True, "quicknote": True, "timetable": True}, True, active_keys=DOCK_ORDER)
    c_slim = render_dock_pil(wcv, hcv, "vertical", 1.0, {"timer": True, "timetable": True}, True, active_keys=CLASS_MODE_KEYS, class_mode=True)
    mini_pill = render_dock_pil(wm, hm, "vertical", 1.0, {"calendar": True}, True, active_keys=DOCK_ORDER, minimized=True)
    w_hdr = render_win_header_pil("calendar", 920, HEADER_LOGICAL_H, 1.0, None, True)
    m_hdr = render_win_header_pil("meal", 356, HEADER_LOGICAL_H, 1.0, None, True, custom_title="청주 한솔초 오늘의 급식", custom_short="한솔초 급식")

    for im in (v_slim, h_slim, c_slim, mini_pill, w_hdr, m_hdr):
        bmp = pil_to_net_bitmap(im)
        assert bmp.Width == im.width and bmp.Height == im.height
        bmp.Dispose()

    if preview_dir:
        os.makedirs(preview_dir, exist_ok=True)
        v_slim.save(os.path.join(preview_dir, "slim_dock_vert.png"))
        h_slim.save(os.path.join(preview_dir, "slim_dock_horiz.png"))
        c_slim.save(os.path.join(preview_dir, "slim_dock_classmode.png"))
        mini_pill.save(os.path.join(preview_dir, "slim_dock_mini.png"))

    print("SSAEMDESK_SLIM_SELFTEST_OK")


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        pdir = sys.argv[sys.argv.index("--selftest") + 1] if len(sys.argv) > sys.argv.index("--selftest") + 1 else None
        run_selftest(pdir)
        sys.exit(0)

    if "--test-live" in sys.argv:
        App(test_mode=True).run()
        sys.exit(0)

    stop_conflicting_widget_processes()
    App().run()
