# -*- coding: utf-8 -*-
"""
쌤 데스크 바탕화면 메모 Pro (카카오톡 바탕화면 메모 감성 + 교실·업무 8대 꿀기능)
1) 체크리스트(할 일) 모드 (클릭 완료 + 취소선 + Enter 새 항목)
2) 제목줄만 남기고 접기 (더블클릭 / ▲ 버튼 — 교실 TV 미러링 프라이버시 보호)
3) 글자 크기 자유 조절 (Ctrl+마우스 휠 / A-·A+ — 교실 안내문 크게 띄우기)
4) 메모 알람 / 리마인더 (10분·30분·1시간 뒤 / 시:분 지정 → 자동 팝업 & 알림)
5) 쌤 데스크 원클릭 연동 (메모 → 노션 교무수첩 / 구글 캘린더·할 일 보내기)
6) 이미지·캡처 붙여넣기 (Ctrl+V 스크린샷/시간표 첨부 & 클릭 확대)
7) 투명도 조절(45~100%) & 위치 잠금(실수 드래그 방지)
8) 전역 단축키(Ctrl+Alt+M)로 어디서든 0.1초 새 메모 띄우기
"""

import ctypes
import datetime
import json
import os
import threading
import time
import uuid
from ctypes import wintypes

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
try:
    dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
except Exception:
    dwmapi = None

SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_NOZORDER = 0x0004
SWP_NOACTIVATE = 0x0010
SWP_SHOWWINDOW = 0x0040
GWL_EXSTYLE = -20
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_APPWINDOW = 0x00040000

WM_HOTKEY = 0x0312
WM_QUIT_MSG = 0x0012
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_NOREPEAT = 0x4000

MEMO_COLORS = {
    "cream": {
        "name": "크림",
        "bg": (255, 252, 232),
        "border": (235, 227, 181),
        "hover": (246, 240, 206),
        "dot": (250, 224, 110),
        "ink": (25, 25, 25),
        "muted": (148, 140, 116),
    },
    "mint": {
        "name": "민트",
        "bg": (235, 251, 243),
        "border": (190, 234, 212),
        "hover": (214, 245, 230),
        "dot": (118, 222, 176),
        "ink": (22, 34, 28),
        "muted": (106, 148, 128),
    },
    "sky": {
        "name": "스카이",
        "bg": (238, 246, 255),
        "border": (196, 221, 250),
        "hover": (218, 235, 255),
        "dot": (134, 191, 250),
        "ink": (22, 30, 42),
        "muted": (110, 134, 166),
    },
    "peach": {
        "name": "피치",
        "bg": (255, 241, 238),
        "border": (246, 204, 196),
        "hover": (253, 226, 220),
        "dot": (249, 164, 148),
        "ink": (38, 24, 22),
        "muted": (164, 124, 116),
    },
    "lavender": {
        "name": "라벤더",
        "bg": (245, 240, 255),
        "border": (218, 202, 250),
        "hover": (232, 222, 255),
        "dot": (194, 164, 250),
        "ink": (32, 24, 44),
        "muted": (136, 120, 166),
    },
    "white": {
        "name": "화이트",
        "bg": (255, 255, 255),
        "border": (224, 226, 232),
        "hover": (241, 243, 247),
        "dot": (226, 230, 236),
        "ink": (25, 25, 25),
        "muted": (140, 145, 155),
    },
}

COLOR_ORDER = ["cream", "mint", "sky", "peach", "lavender", "white"]


def _apply_rounded_corners(hwnd):
    if not dwmapi or not hwnd:
        return
    try:
        pref = ctypes.c_int(2)  # DWMWCP_ROUND
        dwmapi.DwmSetWindowAttribute(
            wintypes.HWND(hwnd), 33, ctypes.byref(pref), ctypes.sizeof(pref)
        )
    except Exception:
        pass


def _hide_from_taskbar(hwnd):
    if not hwnd:
        return
    try:
        ex = user32.GetWindowLongPtrW(hwnd, GWL_EXSTYLE)
        user32.SetWindowLongPtrW(hwnd, GWL_EXSTYLE, (ex | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW)
    except Exception:
        pass


def _rgb_color(rgb):
    import System.Drawing as SD
    return SD.Color.FromArgb(255, int(rgb[0]), int(rgb[1]), int(rgb[2]))


def _snap_to_screen_edges(nx, ny, w, h, scale=1.0, snap_px=20):
    """바탕화면 메모 및 메모 홈 드래그 시 모니터 가장자리·모서리에 자석처럼 흡착합니다 (Alt 키로 일시 해제)."""
    try:
        import System.Drawing as SD
        import System.Windows.Forms as WF

        if (WF.Control.ModifierKeys & WF.Keys.Alt) == WF.Keys.Alt:
            return int(nx), int(ny)

        wa = WF.Screen.FromPoint(SD.Point(int(nx + w // 2), int(ny + h // 2))).WorkingArea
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


def _now_iso():
    return datetime.datetime.now().isoformat(timespec="seconds")


def _fmt_short_dt(iso_str):
    if not iso_str:
        return ""
    try:
        dt = datetime.datetime.fromisoformat(iso_str)
        return dt.strftime("%m.%d %H:%M")
    except Exception:
        return iso_str[:10]


def _fmt_alarm_badge(alarm_str):
    if not alarm_str:
        return ""
    try:
        dt = datetime.datetime.strptime(alarm_str, "%Y-%m-%d %H:%M")
        today = datetime.date.today()
        if dt.date() == today:
            return f"⏰ 오늘 {dt.strftime('%H:%M')}"
        if dt.date() == today + datetime.timedelta(days=1):
            return f"⏰ 내일 {dt.strftime('%H:%M')}"
        return f"⏰ {dt.strftime('%m/%d %H:%M')}"
    except Exception:
        return f"⏰ {alarm_str}"


def _ensure_memo_defaults(m):
    m.setdefault("title", "")
    m.setdefault("body", "")
    m.setdefault("color", "cream")
    m.setdefault("open", True)
    m.setdefault("on_top", False)
    m.setdefault("mode", "text")  # "text" | "checklist"
    m.setdefault("checklist", [])
    m.setdefault("shaded", False)
    m.setdefault("expanded_height", int(m.get("height") or 348))
    m.setdefault("font_size", 10.2)
    m.setdefault("opacity", 100)
    m.setdefault("locked", False)
    m.setdefault("alarm_at", "")
    m.setdefault("alarm_fired", False)
    m.setdefault("image_path", "")
    return m


def make_welcome_memo():
    now = _now_iso()
    return _ensure_memo_defaults({
        "id": f"m_{uuid.uuid4().hex[:10]}",
        "title": "쌤 데스크 바탕화면 메모",
        "body": (
            "일정, 할 일, 수업 준비물처럼 자주 볼 내용을\n"
            "바탕화면에 붙여두세요.\n\n"
            "• ×로 닫아도 [메모 홈]에 안전하게 남아요.\n"
            "• 상단에 마우스를 올리면 체크리스트(☑), 접기(▲),\n"
            "  알람(⏰), 노션·캘린더 보내기(↗), 색상·투명도(⋯)!\n"
            "• Ctrl+V로 캡처 이미지 첨부 · Ctrl+휠로 글자 확대\n"
            "• 어디서든 Ctrl+Alt+M으로 0.1초 새 메모!"
        ),
        "color": "cream",
        "open": True,
        "on_top": False,
        "x": None,
        "y": None,
        "width": 324,
        "height": 360,
        "created_at": now,
        "updated_at": now,
    })


# ---------------------------------------------------------------- 알람 설정 미니 팝업
def show_alarm_dialog(parent_form, memo, on_save_cb, scale=1.0):
    import System.Drawing as SD
    import System.Windows.Forms as WF

    s = float(scale or 1.0)
    dlg = WF.Form()
    dlg.Text = "메모 알람 설정"
    dlg.FormBorderStyle = WF.FormBorderStyle.FixedToolWindow
    dlg.StartPosition = WF.FormStartPosition.Manual
    dlg.Size = SD.Size(round(290 * s), round(226 * s))
    dlg.BackColor = SD.Color.FromArgb(255, 255, 255, 255)
    dlg.TopMost = True

    if parent_form and not parent_form.IsDisposed:
        px = max(20, parent_form.Location.X + 20)
        py = max(20, parent_form.Location.Y + 42)
        dlg.Location = SD.Point(px, py)
    else:
        dlg.StartPosition = WF.FormStartPosition.CenterScreen

    refs = []

    def keep(fn):
        refs.append(fn)
        return fn

    lbl = WF.Label()
    lbl.Text = "⏰ 빠른 알람 선택"
    lbl.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
    lbl.Location = SD.Point(round(14 * s), round(12 * s))
    lbl.AutoSize = True
    dlg.Controls.Add(lbl)

    def apply_dt(dt_obj):
        on_save_cb(dt_obj.strftime("%Y-%m-%d %H:%M"))
        dlg.Close()

    qx = round(14 * s)
    for label_txt, mins in (("10분 뒤", 10), ("30분 뒤", 30), ("1시간 뒤", 60)):
        b = WF.Button()
        b.Text = label_txt
        b.FlatStyle = WF.FlatStyle.Flat
        b.BackColor = SD.Color.FromArgb(255, 241, 245, 249)
        b.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
        b.Size = SD.Size(round(78 * s), round(28 * s))
        b.Location = SD.Point(qx, round(38 * s))
        b.Click += keep(lambda snd, ev, m=mins: apply_dt(datetime.datetime.now() + datetime.timedelta(minutes=m)))
        dlg.Controls.Add(b)
        qx += round(84 * s)

    lbl2 = WF.Label()
    lbl2.Text = "직접 시간 지정 (시 : 분)"
    lbl2.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
    lbl2.Location = SD.Point(round(14 * s), round(78 * s))
    lbl2.AutoSize = True
    dlg.Controls.Add(lbl2)

    day_cb = WF.ComboBox()
    day_cb.DropDownStyle = WF.ComboBoxStyle.DropDownList
    day_cb.Items.Add("오늘")
    day_cb.Items.Add("내일")
    day_cb.SelectedIndex = 0
    day_cb.Font = SD.Font("Malgun Gothic", 9.5)
    day_cb.Location = SD.Point(round(14 * s), round(102 * s))
    day_cb.Size = SD.Size(round(68 * s), round(26 * s))
    dlg.Controls.Add(day_cb)

    now = datetime.datetime.now() + datetime.timedelta(minutes=10)
    init_h, init_m = now.hour, now.minute
    if memo.get("alarm_at"):
        try:
            old_dt = datetime.datetime.strptime(memo["alarm_at"], "%Y-%m-%d %H:%M")
            init_h, init_m = old_dt.hour, old_dt.minute
            if old_dt.date() > datetime.date.today():
                day_cb.SelectedIndex = 1
        except Exception:
            pass

    from System import Decimal

    num_h = WF.NumericUpDown()
    num_h.Minimum = Decimal(0)
    num_h.Maximum = Decimal(23)
    num_h.Value = Decimal(int(init_h))
    num_h.Font = SD.Font("Malgun Gothic", 10.0)
    num_h.Location = SD.Point(round(90 * s), round(102 * s))
    num_h.Size = SD.Size(round(58 * s), round(26 * s))
    dlg.Controls.Add(num_h)

    colon = WF.Label()
    colon.Text = ":"
    colon.Font = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
    colon.Location = SD.Point(round(152 * s), round(104 * s))
    colon.AutoSize = True
    dlg.Controls.Add(colon)

    num_m = WF.NumericUpDown()
    num_m.Minimum = Decimal(0)
    num_m.Maximum = Decimal(59)
    num_m.Value = Decimal(int(init_m))
    num_m.Font = SD.Font("Malgun Gothic", 10.0)
    num_m.Location = SD.Point(round(166 * s), round(102 * s))
    num_m.Size = SD.Size(round(58 * s), round(26 * s))
    dlg.Controls.Add(num_m)

    btn_clear = WF.Button()
    btn_clear.Text = "알람 해제"
    btn_clear.FlatStyle = WF.FlatStyle.Flat
    btn_clear.BackColor = SD.Color.FromArgb(255, 254, 242, 242)
    btn_clear.ForeColor = SD.Color.FromArgb(255, 185, 28, 28)
    btn_clear.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
    btn_clear.Size = SD.Size(round(92 * s), round(30 * s))
    btn_clear.Location = SD.Point(round(14 * s), round(144 * s))
    btn_clear.Click += keep(lambda snd, ev: (on_save_cb(""), dlg.Close()))
    dlg.Controls.Add(btn_clear)

    btn_ok = WF.Button()
    btn_ok.Text = "알람 저장"
    btn_ok.FlatStyle = WF.FlatStyle.Flat
    btn_ok.BackColor = SD.Color.FromArgb(255, 37, 99, 235)
    btn_ok.ForeColor = SD.Color.FromArgb(255, 255, 255, 255)
    btn_ok.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
    btn_ok.Size = SD.Size(round(140 * s), round(30 * s))
    btn_ok.Location = SD.Point(round(114 * s), round(144 * s))

    def on_ok(snd, ev):
        base_date = datetime.date.today() + datetime.timedelta(days=int(day_cb.SelectedIndex))
        hh = Decimal.ToInt32(num_h.Value)
        mm = Decimal.ToInt32(num_m.Value)
        target = datetime.datetime(base_date.year, base_date.month, base_date.day, hh, mm)
        apply_dt(target)

    btn_ok.Click += keep(on_ok)
    dlg.Controls.Add(btn_ok)
    dlg.Show()


# ---------------------------------------------------------------- 개별 바탕화면 메모(포스트잇) 창
class StickyNoteForm:
    """초미니멀 종이 감성 + 8대 꿀기능을 모두 담은 WinForms 바탕화면 메모 창."""

    def __init__(self, manager, memo_data, scale=1.0):
        self.mgr = manager
        self.memo = _ensure_memo_defaults(memo_data)
        self.scale = float(scale or 1.0)
        self.form = None
        self.hwnd = None
        self._refs = []

        self._top_bar = None
        self._tools_panel = None
        self._close_btn = None
        self._shade_btn = None
        self._mode_btn = None
        self._alarm_btn = None
        self._content = None
        self._spacer = None
        self._title_tb = None
        self._body_tb = None
        self._checklist_panel = None
        self._img_wrap = None
        self._img_box = None
        self._status_bar = None
        self._grip = None
        self._ctx_menu = None
        self._send_menu = None

        self._drag_active = False
        self._drag_start_mouse = (0, 0)
        self._drag_start_win = (0, 0)
        self._resize_active = False
        self._resize_start_mouse = (0, 0)
        self._resize_start_size = (324, 360)
        self._toolbar_visible = False

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def _theme(self):
        return MEMO_COLORS.get(self.memo.get("color", "cream"), MEMO_COLORS["cream"])

    def _font_size(self):
        return max(8.5, min(28.0, float(self.memo.get("font_size", 10.2) or 10.2)))

    def _shaded_height(self):
        return round(46 * self.scale)

    def _resolve_rect(self):
        import System.Windows.Forms as WF

        s = self.scale
        w = max(round(240 * s), int(self.memo.get("width") or round(324 * s)))
        h = max(round(180 * s), int(self.memo.get("expanded_height") or self.memo.get("height") or round(360 * s)))
        self.memo["expanded_height"] = int(h)
        disp_h = self._shaded_height() if self.memo.get("shaded") else h

        x = self.memo.get("x")
        y = self.memo.get("y")
        if isinstance(x, (int, float)) and isinstance(y, (int, float)):
            for scr in WF.Screen.AllScreens:
                wa = scr.WorkingArea
                if x + w > wa.Left + 30 and x < wa.Right - 30 and y + disp_h > wa.Top + 20 and y < wa.Bottom - 20:
                    return int(x), int(y), int(w), int(disp_h)

        prim = WF.Screen.PrimaryScreen.WorkingArea
        open_cnt = len(self.mgr.open_forms)
        offset = (open_cnt % 6) * round(28 * s)
        fx = prim.Right - w - round(84 * s) - offset
        fy = prim.Top + round(84 * s) + offset
        fx = max(prim.Left + 20, fx)
        fy = max(prim.Top + 20, min(fy, prim.Bottom - disp_h - 20))
        self.memo["x"], self.memo["y"] = int(fx), int(fy)
        self.memo["width"], self.memo["height"] = int(w), int(h)
        return int(fx), int(fy), int(w), int(disp_h)

    def create_and_show(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        s = self.scale
        th = self._theme()
        bg_c = _rgb_color(th["bg"])
        ink_c = _rgb_color(th["ink"])
        muted_c = _rgb_color(th["muted"])
        fs = self._font_size()

        x, y, w, h = self._resolve_rect()

        form = WF.Form()
        form.Text = self.memo.get("title") or "바탕화면 메모"
        form.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        form.StartPosition = WF.FormStartPosition.Manual
        form.Location = SD.Point(x, y)
        form.Size = SD.Size(w, h)
        form.MinimumSize = SD.Size(round(230 * s), self._shaded_height())
        form.BackColor = bg_c
        form.TopMost = bool(self.memo.get("on_top", False))
        form.Opacity = max(0.45, min(1.0, int(self.memo.get("opacity", 100)) / 100.0))
        form.ShowInTaskbar = False
        form.Padding = WF.Padding(1)

        def on_form_paint(sender, e):
            pen = SD.Pen(_rgb_color(self._theme()["border"]), 1)
            e.Graphics.DrawRectangle(pen, 0, 0, form.ClientSize.Width - 1, form.ClientSize.Height - 1)
            pen.Dispose()

        form.Paint += self._keep(on_form_paint)

        # 1) 상단 드래그 & 호버 툴바 영역
        top_h = round(34 * s)
        top_bar = WF.Panel()
        top_bar.Dock = WF.DockStyle.Top
        top_bar.Height = top_h
        top_bar.BackColor = bg_c
        top_bar.Cursor = WF.Cursors.Default if self.memo.get("locked") else WF.Cursors.SizeAll

        # 우측 상단 닫기(×) — 항상 은은하게 표시
        close_btn = WF.Label()
        close_btn.Text = "×"
        close_btn.Font = SD.Font("Segoe UI", 14.5, SD.FontStyle.Regular)
        close_btn.ForeColor = muted_c
        close_btn.BackColor = bg_c
        close_btn.Size = SD.Size(round(30 * s), round(28 * s))
        close_btn.TextAlign = SD.ContentAlignment.MiddleCenter
        close_btn.Dock = WF.DockStyle.Right
        close_btn.Cursor = WF.Cursors.Hand

        def on_close_enter(snd, ev):
            close_btn.ForeColor = _rgb_color(self._theme()["ink"])
            close_btn.BackColor = _rgb_color(self._theme()["hover"])
            self._set_toolbar_visible(True)

        def on_close_leave(snd, ev):
            close_btn.ForeColor = _rgb_color(self._theme()["muted"])
            close_btn.BackColor = _rgb_color(self._theme()["bg"])

        close_btn.MouseEnter += self._keep(on_close_enter)
        close_btn.MouseLeave += self._keep(on_close_leave)
        close_btn.Click += self._keep(lambda snd, ev: self.close_to_home())

        # 우측 상단 항상 위 고정 압정(핀) 아이콘 버튼 — × 바로 왼쪽에 상시 배치
        pin_btn = WF.Panel()
        pin_btn.Size = SD.Size(round(28 * s), round(28 * s))
        pin_btn.Dock = WF.DockStyle.Right
        pin_btn.BackColor = bg_c
        pin_btn.Cursor = WF.Cursors.Hand
        self._pin_hover = False
        self._pin_btn = pin_btn

        def on_pin_paint(snd, ev):
            import System.Drawing.Drawing2D as DD
            g = ev.Graphics
            g.SmoothingMode = DD.SmoothingMode.AntiAlias
            pinned = bool(self.memo.get("on_top", False))
            pw, ph = pin_btn.Width, pin_btn.Height
            cx, cy = pw / 2.0, ph / 2.0

            if self._pin_hover:
                br_h = SD.SolidBrush(_rgb_color(self._theme()["hover"]))
                g.FillEllipse(br_h, cx - 10 * s, cy - 10 * s, 20 * s, 20 * s)
                br_h.Dispose()
            elif pinned:
                br_a = SD.SolidBrush(SD.Color.FromArgb(32, 37, 99, 235))
                g.FillEllipse(br_a, cx - 10 * s, cy - 10 * s, 20 * s, 20 * s)
                br_a.Dispose()

            col = SD.Color.FromArgb(255, 37, 99, 235) if pinned else _rgb_color(self._theme()["muted"])
            pen = SD.Pen(col, max(1.3, 1.5 * s))
            br = SD.SolidBrush(col)

            state = g.Save()
            g.TranslateTransform(cx, cy)
            if not pinned:
                g.RotateTransform(35.0)
            # 압정 머리 + 몸통 + 바늘 (깔끔한 벡터 압정)
            g.DrawLine(pen, -3.5 * s, -5.5 * s, 3.5 * s, -5.5 * s)
            if pinned:
                g.FillRectangle(br, -2.5 * s, -5.0 * s, 5.0 * s, 4.8 * s)
                g.FillRectangle(br, -4.5 * s, -0.5 * s, 9.0 * s, 1.8 * s)
            else:
                g.DrawRectangle(pen, -2.3 * s, -5.0 * s, 4.6 * s, 4.5 * s)
                g.DrawLine(pen, -4.5 * s, 0.0, 4.5 * s, 0.0)
            g.DrawLine(pen, 0.0, 0.8 * s, 0.0, 6.2 * s)
            g.Restore(state)
            pen.Dispose()
            br.Dispose()

        def on_pin_enter(snd, ev):
            self._pin_hover = True
            pin_btn.Invalidate()
            self._set_toolbar_visible(True)

        def on_pin_leave(snd, ev):
            self._pin_hover = False
            pin_btn.Invalidate()

        pin_btn.Paint += self._keep(on_pin_paint)
        pin_btn.MouseEnter += self._keep(on_pin_enter)
        pin_btn.MouseLeave += self._keep(on_pin_leave)
        pin_btn.Click += self._keep(lambda snd, ev: self.toggle_pin())

        # 좌측 호버 툴바 (+ / 홈 / ☑ / ▲ / ⏰ / ↗ / ⋯)
        tools_panel = WF.Panel()
        tools_panel.Dock = WF.DockStyle.Left
        tools_panel.Width = round(184 * s)
        tools_panel.BackColor = bg_c
        tools_panel.Visible = False

        tt = WF.ToolTip()
        tt.InitialDelay = 180
        tt.SetToolTip(pin_btn, "항상 위에 고정됨 (클릭하여 해제)" if self.memo.get("on_top") else "항상 위에 고정 (압정)")
        tt.SetToolTip(close_btn, "닫기 (메모 홈에 안전 보관)")
        self._tt = tt
        tx = round(6 * s)

        def make_mini_btn(txt, tip_text, click_fn, width_px=24, font_sz=10.0, bold=False):
            nonlocal tx
            lbl = WF.Label()
            lbl.Text = txt
            lbl.Font = SD.Font("Malgun Gothic", font_sz, SD.FontStyle.Bold if bold else SD.FontStyle.Regular)
            lbl.ForeColor = muted_c
            lbl.BackColor = bg_c
            lbl.Location = SD.Point(tx, round(5 * s))
            lbl.Size = SD.Size(round(width_px * s), round(24 * s))
            lbl.TextAlign = SD.ContentAlignment.MiddleCenter
            lbl.Cursor = WF.Cursors.Hand
            tt.SetToolTip(lbl, tip_text)
            tx += round((width_px + 2) * s)

            def _ent(snd, ev, l=lbl):
                l.ForeColor = _rgb_color(self._theme()["ink"])
                l.BackColor = _rgb_color(self._theme()["hover"])
                self._set_toolbar_visible(True)

            def _lv(snd, ev, l=lbl):
                l.ForeColor = _rgb_color(self._theme()["muted"])
                l.BackColor = _rgb_color(self._theme()["bg"])

            lbl.MouseEnter += self._keep(_ent)
            lbl.MouseLeave += self._keep(_lv)
            lbl.Click += self._keep(lambda snd, ev, fn=click_fn: fn())
            tools_panel.Controls.Add(lbl)
            return lbl

        make_mini_btn("+", "새 바탕화면 메모 (Ctrl+Alt+M)", lambda: self.mgr.create_new_memo(color=self.memo.get("color", "cream")), 22, 12.0, True)
        make_mini_btn("홈", "메모 홈 열기", lambda: self.mgr.show_home(), 24, 8.6, True)
        self._mode_btn = make_mini_btn("☑", "체크리스트 / 일반 메모 전환", self.toggle_mode, 24, 10.5, False)
        self._shade_btn = make_mini_btn(
            "▼" if self.memo.get("shaded") else "▲",
            "제목줄만 남기고 접기 / 펼치기 (더블클릭)",
            self.toggle_shade,
            24,
            9.2,
            True,
        )
        self._alarm_btn = make_mini_btn("⏰", "메모 알람 설정", self.open_alarm_popup, 24, 9.8, False)
        make_mini_btn("↗", "노션 교무수첩 / 구글 캘린더로 보내기", self._show_send_menu, 24, 10.5, True)
        make_mini_btn("⋯", "색상 · 글자크기 · 투명도 · 잠금 · 이미지", self._show_context_menu, 24, 11.0, True)

        top_bar.Controls.Add(tools_panel)
        top_bar.Controls.Add(pin_btn)
        top_bar.Controls.Add(close_btn)

        # 접힘(Shaded) 상태일 때 상단 바에 제목을 보여주는 라벨
        shade_title = WF.Label()
        shade_title.Text = self.memo.get("title") or "(제목 없음)"
        shade_title.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
        shade_title.ForeColor = ink_c
        shade_title.BackColor = bg_c
        shade_title.Dock = WF.DockStyle.Fill
        shade_title.TextAlign = SD.ContentAlignment.MiddleLeft
        shade_title.Padding = WF.Padding(round(12 * s), 0, 0, 0)
        shade_title.AutoEllipsis = True
        shade_title.Visible = bool(self.memo.get("shaded"))
        self._shade_title = shade_title
        top_bar.Controls.Add(shade_title)
        shade_title.SendToBack()

        def on_drag_down(snd, ev):
            if ev.Button == WF.MouseButtons.Right:
                self._show_context_menu()
                return
            if ev.Button == WF.MouseButtons.Left and not self.memo.get("locked"):
                pt = WF.Control.MousePosition
                self._drag_active = True
                self._drag_start_mouse = (pt.X, pt.Y)
                self._drag_start_win = (form.Location.X, form.Location.Y)

        def on_drag_move(snd, ev):
            self._set_toolbar_visible(True)
            if self._drag_active:
                pt = WF.Control.MousePosition
                nx = self._drag_start_win[0] + (pt.X - self._drag_start_mouse[0])
                ny = self._drag_start_win[1] + (pt.Y - self._drag_start_mouse[1])
                nx, ny = _snap_to_screen_edges(nx, ny, form.Width, form.Height, scale=self.scale)
                user32.SetWindowPos(self.hwnd, 0, nx, ny, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE)

        def on_drag_up(snd, ev):
            if self._drag_active:
                self._drag_active = False
                self.memo["x"] = form.Location.X
                self.memo["y"] = form.Location.Y
                self.mgr.save_now()

        for drag_ctrl in (top_bar, shade_title):
            drag_ctrl.MouseDown += self._keep(on_drag_down)
            drag_ctrl.MouseMove += self._keep(on_drag_move)
            drag_ctrl.MouseUp += self._keep(on_drag_up)
            drag_ctrl.DoubleClick += self._keep(lambda snd, ev: self.toggle_shade())
            drag_ctrl.MouseEnter += self._keep(lambda snd, ev: self._set_toolbar_visible(True))

        # 2) 하단 상태 배지 줄 (알람 / 잠금 / 고정 표시 — 아무것도 없으면 높이 0으로 숨겨 초미니멀 유지!)
        status_bar = WF.Label()
        status_bar.Dock = WF.DockStyle.Bottom
        status_bar.Height = round(22 * s)
        status_bar.BackColor = bg_c
        status_bar.ForeColor = muted_c
        status_bar.Font = SD.Font("Malgun Gothic", 8.2, SD.FontStyle.Bold)
        status_bar.Padding = WF.Padding(round(18 * s), 0, round(20 * s), round(3 * s))
        status_bar.TextAlign = SD.ContentAlignment.MiddleLeft
        status_bar.Cursor = WF.Cursors.Hand
        status_bar.Click += self._keep(lambda snd, ev: self.open_alarm_popup())
        self._status_bar = status_bar

        # 3) 본문 컨테이너 (사진과 동일한 넉넉한 여백)
        content = WF.Panel()
        content.Dock = WF.DockStyle.Fill
        content.BackColor = bg_c
        pad_x = round(20 * s)
        pad_b = round(14 * s)
        content.Padding = WF.Padding(pad_x, round(4 * s), pad_x, pad_b)
        content.Visible = not bool(self.memo.get("shaded"))

        # 제목 입력칸 (첫 줄 굵게)
        title_tb = WF.TextBox()
        title_tb.Dock = WF.DockStyle.Top
        title_tb.BorderStyle = getattr(WF.BorderStyle, "None")
        title_tb.BackColor = bg_c
        title_tb.ForeColor = ink_c
        title_tb.Font = SD.Font("Malgun Gothic", fs + 1.3, SD.FontStyle.Bold)
        title_tb.Text = self.memo.get("title") or ""
        title_tb.Height = round((fs + 14) * s)

        spacer = WF.Panel()
        spacer.Dock = WF.DockStyle.Top
        spacer.Height = round(4 * s)
        spacer.BackColor = bg_c

        # 일반 텍스트 본문
        body_tb = WF.TextBox()
        body_tb.Dock = WF.DockStyle.Fill
        body_tb.Multiline = True
        body_tb.AcceptsReturn = True
        body_tb.WordWrap = True
        body_tb.BorderStyle = getattr(WF.BorderStyle, "None")
        body_tb.ScrollBars = getattr(WF.ScrollBars, "None")
        body_tb.BackColor = bg_c
        body_tb.ForeColor = ink_c
        body_tb.Font = SD.Font("Malgun Gothic", fs, SD.FontStyle.Regular)
        body_tb.Text = (self.memo.get("body") or "").replace("\r\n", "\n").replace("\n", "\r\n")

        # 체크리스트 패널
        checklist_panel = WF.Panel()
        checklist_panel.Dock = WF.DockStyle.Fill
        checklist_panel.AutoScroll = True
        checklist_panel.BackColor = bg_c
        checklist_panel.Visible = False

        # 첨부 이미지 영역 (Ctrl+V 캡처 이미지 표시)
        img_wrap = WF.Panel()
        img_wrap.Dock = WF.DockStyle.Bottom
        img_wrap.Height = round(136 * s)
        img_wrap.BackColor = bg_c
        img_wrap.Padding = WF.Padding(0, round(6 * s), 0, 0)
        img_wrap.Visible = False

        img_box = WF.PictureBox()
        img_box.Dock = WF.DockStyle.Fill
        img_box.SizeMode = WF.PictureBoxSizeMode.Zoom
        img_box.BackColor = bg_c
        img_box.Cursor = WF.Cursors.Hand
        img_box.Click += self._keep(lambda snd, ev: self.open_attached_image())
        img_box.MouseUp += self._keep(lambda snd, ev: self._show_context_menu() if ev.Button == WF.MouseButtons.Right else None)
        img_wrap.Controls.Add(img_box)

        def on_title_changed(snd, ev):
            self.memo["title"] = title_tb.Text
            self.memo["updated_at"] = _now_iso()
            form.Text = title_tb.Text or "바탕화면 메모"
            shade_title.Text = title_tb.Text or "(제목 없음)"
            self.mgr.schedule_save()
            self.mgr.refresh_home_if_open()

        def on_body_changed(snd, ev):
            self.memo["body"] = body_tb.Text.replace("\r\n", "\n")
            self.memo["updated_at"] = _now_iso()
            self.mgr.schedule_save()
            self.mgr.refresh_home_if_open()

        def on_title_keydown(snd, ev):
            if ev.KeyCode == WF.Keys.Enter:
                ev.SuppressKeyPress = True
                if self.memo.get("mode") == "checklist":
                    self._focus_first_checklist_item()
                else:
                    body_tb.Focus()
                    body_tb.SelectionStart = 0
            elif ev.Control and ev.KeyCode == WF.Keys.A:
                ev.SuppressKeyPress = True
                title_tb.SelectAll()
            elif ev.Control and ev.KeyCode == WF.Keys.V:
                if self.try_paste_image_from_clipboard():
                    ev.SuppressKeyPress = True

        def on_body_keydown(snd, ev):
            if ev.Control and ev.KeyCode == WF.Keys.A:
                ev.SuppressKeyPress = True
                body_tb.SelectAll()
            elif ev.Control and ev.KeyCode == WF.Keys.V:
                if self.try_paste_image_from_clipboard():
                    ev.SuppressKeyPress = True

        def on_ctrl_wheel(snd, ev):
            if WF.Control.ModifierKeys == WF.Keys.Control:
                self.adjust_font_size(1.5 if ev.Delta > 0 else -1.5)

        title_tb.TextChanged += self._keep(on_title_changed)
        title_tb.KeyDown += self._keep(on_title_keydown)
        title_tb.MouseWheel += self._keep(on_ctrl_wheel)
        body_tb.TextChanged += self._keep(on_body_changed)
        body_tb.KeyDown += self._keep(on_body_keydown)
        body_tb.MouseWheel += self._keep(on_ctrl_wheel)
        checklist_panel.MouseWheel += self._keep(on_ctrl_wheel)

        body_tb.MouseEnter += self._keep(lambda snd, ev: self._set_toolbar_visible(False))
        title_tb.MouseEnter += self._keep(lambda snd, ev: self._set_toolbar_visible(False))
        checklist_panel.MouseEnter += self._keep(lambda snd, ev: self._set_toolbar_visible(False))

        def on_right_click(snd, ev):
            if ev.Button == WF.MouseButtons.Right:
                self._show_context_menu()

        content.MouseUp += self._keep(on_right_click)
        spacer.MouseUp += self._keep(on_right_click)
        checklist_panel.MouseUp += self._keep(on_right_click)

        content.Controls.Add(body_tb)
        content.Controls.Add(checklist_panel)
        content.Controls.Add(img_wrap)
        content.Controls.Add(spacer)
        content.Controls.Add(title_tb)

        # 4) 우측 하단 리사이즈 그립
        grip_sz = round(16 * s)
        grip = WF.Panel()
        grip.Size = SD.Size(grip_sz, grip_sz)
        grip.Location = SD.Point(w - grip_sz - 2, h - grip_sz - 2)
        grip.Anchor = WF.AnchorStyles.Bottom | WF.AnchorStyles.Right
        grip.BackColor = bg_c
        grip.Cursor = WF.Cursors.Default if self.memo.get("locked") else WF.Cursors.SizeNWSE
        grip.Visible = not bool(self.memo.get("shaded"))

        def on_grip_paint(snd, ev):
            if self.memo.get("locked"):
                return
            c = _rgb_color(self._theme()["border"])
            pen = SD.Pen(c, 1)
            for off in (4, 8):
                o = round(off * s)
                ev.Graphics.DrawLine(pen, grip.Width - o, grip.Height - 2, grip.Width - 2, grip.Height - o)
            pen.Dispose()

        def on_grip_down(snd, ev):
            if ev.Button == WF.MouseButtons.Left and not self.memo.get("locked") and not self.memo.get("shaded"):
                pt = WF.Control.MousePosition
                self._resize_active = True
                self._resize_start_mouse = (pt.X, pt.Y)
                self._resize_start_size = (form.Width, form.Height)

        def on_grip_move(snd, ev):
            if self._resize_active:
                pt = WF.Control.MousePosition
                nw = max(round(230 * s), min(round(920 * s), self._resize_start_size[0] + (pt.X - self._resize_start_mouse[0])))
                nh = max(round(180 * s), min(round(920 * s), self._resize_start_size[1] + (pt.Y - self._resize_start_mouse[1])))
                user32.SetWindowPos(self.hwnd, 0, 0, 0, nw, nh, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE)
                form.Invalidate()

        def on_grip_up(snd, ev):
            if self._resize_active:
                self._resize_active = False
                self.memo["width"] = form.Width
                self.memo["height"] = form.Height
                self.memo["expanded_height"] = form.Height
                self.mgr.save_now()
                form.Invalidate()

        grip.Paint += self._keep(on_grip_paint)
        grip.MouseDown += self._keep(on_grip_down)
        grip.MouseMove += self._keep(on_grip_move)
        grip.MouseUp += self._keep(on_grip_up)

        form.Controls.Add(content)
        form.Controls.Add(status_bar)
        form.Controls.Add(top_bar)
        form.Controls.Add(grip)
        grip.BringToFront()

        form.Deactivate += self._keep(lambda snd, ev: self._set_toolbar_visible(False))

        self.form = form
        self._top_bar = top_bar
        self._tools_panel = tools_panel
        self._close_btn = close_btn
        self._content = content
        self._spacer = spacer
        self._title_tb = title_tb
        self._body_tb = body_tb
        self._checklist_panel = checklist_panel
        self._img_wrap = img_wrap
        self._img_box = img_box
        self._grip = grip

        self._sync_mode_ui()
        self._load_attached_image_ui()
        self._refresh_status_bar()

        form.Show()
        self.hwnd = form.Handle.ToInt64()
        _hide_from_taskbar(self.hwnd)
        _apply_rounded_corners(self.hwnd)
        user32.SetWindowPos(self.hwnd, 0, x, y, w, h, SWP_NOZORDER | SWP_SHOWWINDOW)
        try:
            body_tb.SelectionStart = len(body_tb.Text)
            body_tb.SelectionLength = 0
            title_tb.SelectionStart = len(title_tb.Text)
            title_tb.SelectionLength = 0
        except Exception:
            pass

    def _set_toolbar_visible(self, visible):
        if self._tools_panel is None or self._tools_panel.IsDisposed:
            return
        v = bool(visible)
        if self._toolbar_visible != v:
            self._toolbar_visible = v
            self._tools_panel.Visible = v
            if self._shade_title and not self._shade_title.IsDisposed:
                self._shade_title.Visible = bool(self.memo.get("shaded")) and not v

    def _refresh_status_bar(self):
        if not self._status_bar or self._status_bar.IsDisposed:
            return
        parts = []
        if self.memo.get("alarm_at"):
            parts.append(_fmt_alarm_badge(self.memo["alarm_at"]))
        if self.memo.get("locked"):
            parts.append("[위치 잠금]")
        if parts and not self.memo.get("shaded"):
            self._status_bar.Text = "   ".join(parts)
            self._status_bar.Visible = True
        else:
            self._status_bar.Text = ""
            self._status_bar.Visible = False

    # --- 1) 체크리스트 모드
    def toggle_mode(self):
        if self.memo.get("shaded"):
            self.toggle_shade()
        cur = self.memo.get("mode", "text")
        if cur == "text":
            lines = [ln.strip() for ln in (self.memo.get("body") or "").splitlines() if ln.strip()]
            if not lines:
                lines = [""]
            self.memo["checklist"] = [{"text": ln, "done": False} for ln in lines]
            self.memo["mode"] = "checklist"
        else:
            items = self.memo.get("checklist") or []
            self.memo["body"] = "\n".join(it.get("text", "") for it in items if it.get("text", "").strip())
            if self._body_tb and not self._body_tb.IsDisposed:
                self._body_tb.Text = self.memo["body"].replace("\n", "\r\n")
            self.memo["mode"] = "text"
        self.memo["updated_at"] = _now_iso()
        self._sync_mode_ui()
        self.mgr.save_now()
        self.mgr.refresh_home_if_open()

    def _sync_mode_ui(self):
        is_chk = self.memo.get("mode") == "checklist"
        if self._body_tb and not self._body_tb.IsDisposed:
            self._body_tb.Visible = not is_chk
        if self._checklist_panel and not self._checklist_panel.IsDisposed:
            self._checklist_panel.Visible = is_chk
            if is_chk:
                self._rebuild_checklist_ui()

    def _focus_first_checklist_item(self):
        if not self._checklist_panel or self._checklist_panel.IsDisposed:
            return
        for c in self._checklist_panel.Controls:
            for sub in c.Controls:
                if sub.GetType().Name == "TextBox":
                    sub.Focus()
                    return

    def _rebuild_checklist_ui(self, focus_index=None):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        if not self._checklist_panel or self._checklist_panel.IsDisposed:
            return
        s = self.scale
        th = self._theme()
        bg_c = _rgb_color(th["bg"])
        ink_c = _rgb_color(th["ink"])
        muted_c = _rgb_color(th["muted"])
        fs = self._font_size()

        items = self.memo.setdefault("checklist", [])
        if not items:
            items.append({"text": "", "done": False})

        self._checklist_panel.SuspendLayout()
        self._checklist_panel.Controls.Clear()

        row_h = round((fs + 16) * s)
        cy = 0
        focus_target = None

        for idx, item in enumerate(items):
            row = WF.Panel()
            row.Location = SD.Point(0, cy)
            row.Size = SD.Size(max(160, self._checklist_panel.ClientSize.Width - round(8 * s)), row_h)
            row.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
            row.BackColor = bg_c

            done = bool(item.get("done", False))
            chk = WF.Label()
            chk.Text = "☑" if done else "☐"
            chk.Font = SD.Font("Segoe UI Symbol", fs + 1.5, SD.FontStyle.Regular)
            chk.ForeColor = muted_c if done else ink_c
            chk.BackColor = bg_c
            chk.Size = SD.Size(round((fs + 13) * s), row_h)
            chk.Location = SD.Point(0, 0)
            chk.TextAlign = SD.ContentAlignment.MiddleLeft
            chk.Cursor = WF.Cursors.Hand

            tb = WF.TextBox()
            tb.BorderStyle = getattr(WF.BorderStyle, "None")
            tb.BackColor = bg_c
            tb.ForeColor = muted_c if done else ink_c
            tb.Font = SD.Font("Malgun Gothic", fs, SD.FontStyle.Strikeout if done else SD.FontStyle.Regular)
            tb.Text = item.get("text") or ""
            tb.Location = SD.Point(round((fs + 14) * s), round(3 * s))
            tb.Size = SD.Size(max(100, row.Width - round((fs + 18) * s)), row_h - round(4 * s))
            tb.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right

            def _toggle_done(snd, ev, i=idx):
                items[i]["done"] = not bool(items[i].get("done"))
                self.memo["updated_at"] = _now_iso()
                self.mgr.save_now()
                self._rebuild_checklist_ui()
                self.mgr.refresh_home_if_open()

            def _on_txt(snd, ev, i=idx, box=tb):
                if i < len(items):
                    items[i]["text"] = box.Text
                    self.memo["updated_at"] = _now_iso()
                    self.mgr.schedule_save()
                    self.mgr.refresh_home_if_open()

            def _on_kd(snd, ev, i=idx, box=tb):
                if ev.KeyCode == WF.Keys.Enter:
                    ev.SuppressKeyPress = True
                    items.insert(i + 1, {"text": "", "done": False})
                    self.mgr.save_now()
                    self._rebuild_checklist_ui(focus_index=i + 1)
                elif ev.KeyCode == WF.Keys.Back and not box.Text and len(items) > 1:
                    ev.SuppressKeyPress = True
                    items.pop(i)
                    self.mgr.save_now()
                    self._rebuild_checklist_ui(focus_index=max(0, i - 1))
                elif ev.Control and ev.KeyCode == WF.Keys.V:
                    if self.try_paste_image_from_clipboard():
                        ev.SuppressKeyPress = True

            chk.Click += self._keep(_toggle_done)
            tb.TextChanged += self._keep(_on_txt)
            tb.KeyDown += self._keep(_on_kd)
            tb.MouseWheel += self._keep(lambda snd, ev: self.adjust_font_size(1.5 if ev.Delta > 0 else -1.5) if WF.Control.ModifierKeys == WF.Keys.Control else None)

            row.Controls.Add(chk)
            row.Controls.Add(tb)
            self._checklist_panel.Controls.Add(row)
            if focus_index == idx:
                focus_target = tb
            cy += row_h + round(2 * s)

        add_lbl = WF.Label()
        add_lbl.Text = "+ 항목 추가"
        add_lbl.Font = SD.Font("Malgun Gothic", max(8.5, fs - 1.0), SD.FontStyle.Bold)
        add_lbl.ForeColor = muted_c
        add_lbl.BackColor = bg_c
        add_lbl.Location = SD.Point(round(2 * s), cy + round(4 * s))
        add_lbl.AutoSize = True
        add_lbl.Cursor = WF.Cursors.Hand
        add_lbl.Click += self._keep(lambda snd, ev: (items.append({"text": "", "done": False}), self.mgr.save_now(), self._rebuild_checklist_ui(focus_index=len(items) - 1)))
        self._checklist_panel.Controls.Add(add_lbl)

        self._checklist_panel.ResumeLayout(True)
        if focus_target is not None:
            focus_target.Focus()
            focus_target.SelectionStart = len(focus_target.Text)

    # --- 2) 제목줄만 남기고 접기 / 펼치기
    def toggle_shade(self):
        if not self.form or self.form.IsDisposed:
            return
        want_shade = not bool(self.memo.get("shaded", False))
        if want_shade:
            self.memo["expanded_height"] = max(round(180 * self.scale), self.form.Height)
            self.memo["shaded"] = True
            new_h = self._shaded_height()
        else:
            self.memo["shaded"] = False
            new_h = max(round(180 * self.scale), int(self.memo.get("expanded_height") or round(360 * self.scale)))

        self._content.Visible = not want_shade
        self._grip.Visible = not want_shade
        self._shade_title.Visible = want_shade and not self._toolbar_visible
        self._shade_btn.Text = "▼" if want_shade else "▲"
        self._refresh_status_bar()
        user32.SetWindowPos(self.hwnd, 0, 0, 0, self.form.Width, new_h, SWP_NOMOVE | SWP_NOZORDER | SWP_SHOWWINDOW)
        self.form.Invalidate()
        self.mgr.save_now()

    # --- 3) 글자 크기 자유 조절
    def adjust_font_size(self, delta=0.0, absolute=None):
        import System.Drawing as SD
        cur = self._font_size()
        new_sz = round(max(8.5, min(28.0, float(absolute) if absolute is not None else (cur + delta))), 1)
        if new_sz == cur:
            return
        self.memo["font_size"] = new_sz
        if self._title_tb and not self._title_tb.IsDisposed:
            self._title_tb.Font = SD.Font("Malgun Gothic", new_sz + 1.3, SD.FontStyle.Bold)
            self._title_tb.Height = round((new_sz + 14) * self.scale)
        if self._body_tb and not self._body_tb.IsDisposed:
            self._body_tb.Font = SD.Font("Malgun Gothic", new_sz, SD.FontStyle.Regular)
        if self.memo.get("mode") == "checklist":
            self._rebuild_checklist_ui()
        self.mgr.save_now()

    # --- 4) 알람 설정
    def open_alarm_popup(self):
        def _on_save(alarm_str):
            self.memo["alarm_at"] = alarm_str
            self.memo["alarm_fired"] = False
            self._refresh_status_bar()
            self.mgr.save_now()
            self.mgr.refresh_home_if_open()

        show_alarm_dialog(self.form, self.memo, _on_save, scale=self.scale)

    # --- 5) 노션 / 구글 캘린더로 보내기
    def _plain_full_text(self):
        t = (self.memo.get("title") or "").strip()
        if self.memo.get("mode") == "checklist":
            lines = [f"{'[완료] ' if it.get('done') else ''}{it.get('text', '').strip()}" for it in (self.memo.get("checklist") or []) if it.get("text", "").strip()]
            b = "\n".join(lines)
        else:
            b = (self.memo.get("body") or "").strip()
        return t, b

    def _show_send_menu(self):
        import System.Windows.Forms as WF

        menu = WF.ContextMenuStrip()
        it1 = WF.ToolStripMenuItem("📓 노션 교무수첩으로 보내기")
        it1.Click += self._keep(lambda s, e: self.mgr.send_to_notion(*self._plain_full_text()))
        it2 = WF.ToolStripMenuItem("📅 구글 캘린더 / 할 일로 보내기")
        it2.Click += self._keep(lambda s, e: self.mgr.send_to_calendar(*self._plain_full_text()))
        menu.Items.Add(it1)
        menu.Items.Add(it2)
        self._send_menu = menu
        menu.Show(WF.Control.MousePosition)

    # --- 6) 이미지·캡처 붙여넣기 (Ctrl+V)
    def try_paste_image_from_clipboard(self):
        import System.Drawing.Imaging as SDI
        import System.Windows.Forms as WF

        try:
            if not WF.Clipboard.ContainsImage():
                return False
            img = WF.Clipboard.GetImage()
            if img is None:
                return False
            img_dir = os.path.join(self.mgr.data_dir, "memo_images")
            os.makedirs(img_dir, exist_ok=True)
            img_path = os.path.join(img_dir, f"{self.memo['id']}_{int(time.time())}.png")
            img.Save(img_path, SDI.ImageFormat.Png)
            img.Dispose()
            old_p = self.memo.get("image_path")
            self.memo["image_path"] = img_path
            self.memo["updated_at"] = _now_iso()
            self._load_attached_image_ui()
            self.mgr.save_now()
            self.mgr.refresh_home_if_open()
            if old_p and old_p != img_path and os.path.exists(old_p):
                try:
                    os.remove(old_p)
                except Exception:
                    pass
            return True
        except Exception:
            return False

    def _load_attached_image_ui(self):
        import System.Drawing as SD
        from System.IO import MemoryStream

        if not self._img_wrap or self._img_wrap.IsDisposed:
            return
        p = self.memo.get("image_path") or ""
        if p and os.path.exists(p):
            try:
                with open(p, "rb") as f:
                    raw = f.read()
                ms = MemoryStream(raw)
                tmp = SD.Image.FromStream(ms)
                bmp = SD.Bitmap(tmp)
                tmp.Dispose()
                ms.Dispose()
                old = self._img_box.Image
                self._img_box.Image = bmp
                if old is not None:
                    old.Dispose()
                self._img_wrap.Visible = True
                return
            except Exception:
                pass
        self._img_wrap.Visible = False

    def open_attached_image(self):
        p = self.memo.get("image_path") or ""
        if p and os.path.exists(p):
            try:
                os.startfile(p)
            except Exception:
                pass

    def remove_attached_image(self):
        p = self.memo.get("image_path") or ""
        self.memo["image_path"] = ""
        if self._img_box and self._img_box.Image is not None:
            old = self._img_box.Image
            self._img_box.Image = None
            try:
                old.Dispose()
            except Exception:
                pass
        if self._img_wrap and not self._img_wrap.IsDisposed:
            self._img_wrap.Visible = False
        if p and os.path.exists(p):
            try:
                os.remove(p)
            except Exception:
                pass
        self.mgr.save_now()
        self.mgr.refresh_home_if_open()

    # --- 7) 투명도 & 위치 잠금 & 색상 & 핀
    def set_opacity(self, pct):
        val = max(45, min(100, int(pct)))
        self.memo["opacity"] = val
        if self.form and not self.form.IsDisposed:
            self.form.Opacity = val / 100.0
        self.mgr.save_now()

    def toggle_lock(self):
        import System.Windows.Forms as WF
        self.memo["locked"] = not bool(self.memo.get("locked", False))
        locked = bool(self.memo["locked"])
        if self._top_bar and not self._top_bar.IsDisposed:
            self._top_bar.Cursor = WF.Cursors.Default if locked else WF.Cursors.SizeAll
        if self._grip and not self._grip.IsDisposed:
            self._grip.Cursor = WF.Cursors.Default if locked else WF.Cursors.SizeNWSE
            self._grip.Invalidate()
        self._refresh_status_bar()
        self.mgr.save_now()

    def set_color(self, color_key):
        if color_key not in MEMO_COLORS:
            return
        self.memo["color"] = color_key
        th = self._theme()
        bg_c = _rgb_color(th["bg"])
        ink_c = _rgb_color(th["ink"])
        muted_c = _rgb_color(th["muted"])
        for ctrl in (
            self.form, self._top_bar, self._tools_panel, self._close_btn, self._pin_btn, self._shade_title,
            self._content, self._spacer, self._title_tb, self._body_tb,
            self._checklist_panel, self._img_wrap, self._img_box, self._status_bar, self._grip,
        ):
            if ctrl and not ctrl.IsDisposed:
                ctrl.BackColor = bg_c
        if self._pin_btn and not self._pin_btn.IsDisposed:
            self._pin_btn.Invalidate()
        for child in self._tools_panel.Controls:
            child.BackColor = bg_c
            child.ForeColor = muted_c
        if self._title_tb and not self._title_tb.IsDisposed:
            self._title_tb.ForeColor = ink_c
        if self._body_tb and not self._body_tb.IsDisposed:
            self._body_tb.ForeColor = ink_c
        if self._shade_title and not self._shade_title.IsDisposed:
            self._shade_title.ForeColor = ink_c
        if self._close_btn and not self._close_btn.IsDisposed:
            self._close_btn.ForeColor = muted_c
        if self._status_bar and not self._status_bar.IsDisposed:
            self._status_bar.ForeColor = muted_c
        if self.memo.get("mode") == "checklist":
            self._rebuild_checklist_ui()
        if self.form and not self.form.IsDisposed:
            self.form.Invalidate()
        if self._grip and not self._grip.IsDisposed:
            self._grip.Invalidate()
        self.mgr.save_now()
        self.mgr.refresh_home_if_open()

    def toggle_pin(self):
        self.memo["on_top"] = not bool(self.memo.get("on_top", False))
        if self.form and not self.form.IsDisposed:
            self.form.TopMost = bool(self.memo["on_top"])
        if self._pin_btn and not self._pin_btn.IsDisposed:
            self._pin_btn.Invalidate()
            if getattr(self, "_tt", None):
                self._tt.SetToolTip(
                    self._pin_btn,
                    "항상 위에 고정됨 (클릭하여 해제)" if self.memo["on_top"] else "항상 위에 고정 (압정)",
                )
        self._refresh_status_bar()
        self.mgr.save_now()

    def bring_to_front(self):
        if self.form and not self.form.IsDisposed:
            self.form.Show()
            self.form.Activate()
            if self.hwnd:
                user32.SetForegroundWindow(self.hwnd)

    def focus_title(self):
        if self._title_tb and not self._title_tb.IsDisposed and not self.memo.get("shaded"):
            self._title_tb.Focus()

    def close_to_home(self):
        """X 버튼: 메모를 삭제하지 않고 닫아 [메모 홈]에 안전하게 보관합니다."""
        self.memo["open"] = False
        if self.form and not self.form.IsDisposed:
            self.memo["x"] = self.form.Location.X
            self.memo["y"] = self.form.Location.Y
            self.memo["width"] = self.form.Width
            if not self.memo.get("shaded"):
                self.memo["height"] = self.form.Height
                self.memo["expanded_height"] = self.form.Height
        self.dispose()
        self.mgr.on_note_closed(self.memo["id"])

    def dispose(self):
        if self._img_box and self._img_box.Image is not None:
            try:
                self._img_box.Image.Dispose()
                self._img_box.Image = None
            except Exception:
                pass
        if self.form and not self.form.IsDisposed:
            try:
                self.form.Close()
                self.form.Dispose()
            except Exception:
                pass
        self.form = None
        self.hwnd = None

    def _show_context_menu(self):
        import System.Windows.Forms as WF

        menu = WF.ContextMenuStrip()

        def add(text, cb, checked=False, parent=None):
            it = WF.ToolStripMenuItem(text)
            it.Checked = bool(checked)
            it.Click += self._keep(lambda s, e: cb())
            (parent.DropDownItems if parent else menu.Items).Add(it)
            return it

        add("➕ 새 바탕화면 메모 붙이기 (Ctrl+Alt+M)", lambda: self.mgr.create_new_memo(color=self.memo.get("color", "cream")))
        add("📋 메모 홈 열기", lambda: self.mgr.show_home())
        menu.Items.Add(WF.ToolStripSeparator())

        add("☑️ 체크리스트(할 일) 모드", self.toggle_mode, checked=(self.memo.get("mode") == "checklist"))
        add("📁 제목줄만 남기고 접기", self.toggle_shade, checked=bool(self.memo.get("shaded")))
        add("⏰ 알람(리마인더) 설정...", self.open_alarm_popup, checked=bool(self.memo.get("alarm_at")))
        menu.Items.Add(WF.ToolStripSeparator())

        # 색상 서브메뉴
        color_sub = WF.ToolStripMenuItem("🎨 메모지 색상")
        for ck in COLOR_ORDER:
            add(MEMO_COLORS[ck]["name"], lambda k=ck: self.set_color(k), checked=(self.memo.get("color") == ck), parent=color_sub)
        menu.Items.Add(color_sub)

        # 글자 크기 서브메뉴
        font_sub = WF.ToolStripMenuItem(f"🔎 글자 크기 ({self._font_size():.0f}pt · Ctrl+휠)")
        add("크게 (+2pt)", lambda: self.adjust_font_size(2.0), parent=font_sub)
        add("작게 (-2pt)", lambda: self.adjust_font_size(-2.0), parent=font_sub)
        add("교실 TV용 크게 (18pt)", lambda: self.adjust_font_size(absolute=18.0), parent=font_sub)
        add("기본 크기 (10pt)", lambda: self.adjust_font_size(absolute=10.2), parent=font_sub)
        menu.Items.Add(font_sub)

        # 투명도 서브메뉴
        op_sub = WF.ToolStripMenuItem(f"👻 투명도 ({int(self.memo.get('opacity', 100))}%)")
        for pct in (100, 90, 80, 65, 50):
            add(f"{pct}%", lambda p=pct: self.set_opacity(p), checked=(int(self.memo.get("opacity", 100)) == pct), parent=op_sub)
        menu.Items.Add(op_sub)

        add("📌 항상 위에 고정", self.toggle_pin, checked=bool(self.memo.get("on_top", False)))
        add("🔒 위치·크기 잠금", self.toggle_lock, checked=bool(self.memo.get("locked", False)))
        menu.Items.Add(WF.ToolStripSeparator())

        add("🖼 클립보드 이미지 붙여넣기 (Ctrl+V)", self.try_paste_image_from_clipboard)
        if self.memo.get("image_path"):
            add("🔍 첨부 이미지 크게 보기", self.open_attached_image)
            add("✕ 첨부 이미지 제거", self.remove_attached_image)
        menu.Items.Add(WF.ToolStripSeparator())

        add("📓 노션 교무수첩으로 보내기", lambda: self.mgr.send_to_notion(*self._plain_full_text()))
        add("📅 구글 캘린더 / 할 일로 보내기", lambda: self.mgr.send_to_calendar(*self._plain_full_text()))
        menu.Items.Add(WF.ToolStripSeparator())

        add("✕ 닫기 (메모 홈에 보관)", self.close_to_home)
        add("🗑 이 메모 영구 삭제", lambda: self.mgr.delete_memo(self.memo["id"]))

        self._ctx_menu = menu
        menu.Show(WF.Control.MousePosition)


# ---------------------------------------------------------------- 메모 홈 (저장된 모든 메모 관리 창)
class MemoHomeForm:
    """닫아둔 메모와 바탕화면에 열린 메모를 한눈에 모아보고 다시 열 수 있는 [메모 홈] 창."""

    def __init__(self, manager, scale=1.0):
        self.mgr = manager
        self.scale = float(scale or 1.0)
        self.form = None
        self.hwnd = None
        self._refs = []
        self._search_tb = None
        self._list_panel = None
        self._count_lbl = None
        self._drag_active = False
        self._drag_start_mouse = (0, 0)
        self._drag_start_win = (0, 0)

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_open(self):
        return bool(self.form and not self.form.IsDisposed and self.form.Visible)

    def show_or_focus(self):
        if self.is_open():
            self.rebuild_list()
            self.form.Activate()
            if self.hwnd:
                user32.SetForegroundWindow(self.hwnd)
            return
        self._create()

    def hide(self):
        if self.form and not self.form.IsDisposed:
            self.mgr.store["home_pos"] = {
                "x": self.form.Location.X,
                "y": self.form.Location.Y,
                "width": self.form.Width,
                "height": self.form.Height,
            }
            self.mgr.save_now()
            try:
                self.form.Close()
                self.form.Dispose()
            except Exception:
                pass
        self.form = None
        self.hwnd = None
        self.mgr.notify_dock()

    def _create(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        s = self.scale
        hp = self.mgr.store.get("home_pos") or {}
        w = max(round(340 * s), int(hp.get("width") or round(376 * s)))
        h = max(round(420 * s), int(hp.get("height") or round(540 * s)))

        prim = WF.Screen.PrimaryScreen.WorkingArea
        x = hp.get("x")
        y = hp.get("y")
        valid_pos = False
        if isinstance(x, (int, float)) and isinstance(y, (int, float)):
            for scr in WF.Screen.AllScreens:
                wa = scr.WorkingArea
                if x + w > wa.Left + 30 and x < wa.Right - 30 and y + h > wa.Top + 20 and y < wa.Bottom - 20:
                    valid_pos = True
                    break
        if not valid_pos:
            x = prim.Right - w - round(76 * s)
            y = prim.Top + round(64 * s)

        form = WF.Form()
        form.Text = "메모 홈 · 쌤 데스크"
        form.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        form.StartPosition = WF.FormStartPosition.Manual
        form.Location = SD.Point(int(x), int(y))
        form.Size = SD.Size(int(w), int(h))
        form.BackColor = SD.Color.FromArgb(255, 248, 250, 252)
        form.TopMost = True
        form.ShowInTaskbar = False
        form.Padding = WF.Padding(1)

        def on_paint(snd, ev):
            pen = SD.Pen(SD.Color.FromArgb(255, 203, 213, 225), 1)
            ev.Graphics.DrawRectangle(pen, 0, 0, form.ClientSize.Width - 1, form.ClientSize.Height - 1)
            pen.Dispose()

        form.Paint += self._keep(on_paint)

        # 헤더
        hdr = WF.Panel()
        hdr.Size = SD.Size(int(w) - 2, round(50 * s))
        hdr.Dock = WF.DockStyle.Top
        hdr.BackColor = SD.Color.FromArgb(255, 255, 255, 255)
        hdr.Cursor = WF.Cursors.SizeAll

        title_lbl = WF.Label()
        title_lbl.Text = "메모 홈"
        title_lbl.Font = SD.Font("Malgun Gothic", 12.5, SD.FontStyle.Bold)
        title_lbl.ForeColor = SD.Color.FromArgb(255, 30, 41, 59)
        title_lbl.AutoSize = True
        title_lbl.Location = SD.Point(round(16 * s), round(13 * s))

        count_lbl = WF.Label()
        count_lbl.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
        count_lbl.ForeColor = SD.Color.FromArgb(255, 100, 116, 139)
        count_lbl.AutoSize = True
        count_lbl.Location = SD.Point(round(88 * s), round(17 * s))

        new_btn = WF.Button()
        new_btn.Text = "+ 새 메모"
        new_btn.FlatStyle = WF.FlatStyle.Flat
        new_btn.FlatAppearance.BorderSize = 0
        new_btn.BackColor = SD.Color.FromArgb(255, 217, 160, 18)
        new_btn.ForeColor = SD.Color.FromArgb(255, 255, 255, 255)
        new_btn.Font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Bold)
        new_btn.Size = SD.Size(round(78 * s), round(28 * s))
        new_btn.Location = SD.Point(hdr.Width - round(120 * s), round(11 * s))
        new_btn.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        new_btn.Cursor = WF.Cursors.Hand
        new_btn.Click += self._keep(lambda snd, ev: self.mgr.create_new_memo())

        cls_btn = WF.Label()
        cls_btn.Text = "×"
        cls_btn.Font = SD.Font("Segoe UI", 14.5, SD.FontStyle.Regular)
        cls_btn.ForeColor = SD.Color.FromArgb(255, 100, 116, 139)
        cls_btn.Size = SD.Size(round(32 * s), round(28 * s))
        cls_btn.Location = SD.Point(hdr.Width - round(38 * s), round(10 * s))
        cls_btn.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        cls_btn.TextAlign = SD.ContentAlignment.MiddleCenter
        cls_btn.Cursor = WF.Cursors.Hand
        cls_btn.Click += self._keep(lambda snd, ev: self.hide())

        def on_hdr_down(snd, ev):
            if ev.Button == WF.MouseButtons.Left:
                pt = WF.Control.MousePosition
                self._drag_active = True
                self._drag_start_mouse = (pt.X, pt.Y)
                self._drag_start_win = (form.Location.X, form.Location.Y)

        def on_hdr_move(snd, ev):
            if self._drag_active:
                pt = WF.Control.MousePosition
                nx = self._drag_start_win[0] + (pt.X - self._drag_start_mouse[0])
                ny = self._drag_start_win[1] + (pt.Y - self._drag_start_mouse[1])
                nx, ny = _snap_to_screen_edges(nx, ny, form.Width, form.Height, scale=self.scale)
                user32.SetWindowPos(self.hwnd, 0, nx, ny, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE)

        def on_hdr_up(snd, ev):
            if self._drag_active:
                self._drag_active = False
                self.mgr.store["home_pos"] = {
                    "x": form.Location.X, "y": form.Location.Y,
                    "width": form.Width, "height": form.Height,
                }
                self.mgr.save_now()

        for c in (hdr, title_lbl, count_lbl):
            c.MouseDown += self._keep(on_hdr_down)
            c.MouseMove += self._keep(on_hdr_move)
            c.MouseUp += self._keep(on_hdr_up)

        hdr.Controls.Add(title_lbl)
        hdr.Controls.Add(count_lbl)
        hdr.Controls.Add(new_btn)
        hdr.Controls.Add(cls_btn)

        # 검색 영역
        search_wrap = WF.Panel()
        search_wrap.Dock = WF.DockStyle.Top
        search_wrap.Height = round(42 * s)
        search_wrap.BackColor = SD.Color.FromArgb(255, 248, 250, 252)
        search_wrap.Padding = WF.Padding(round(12 * s), round(7 * s), round(12 * s), round(6 * s))

        search_tb = WF.TextBox()
        search_tb.Dock = WF.DockStyle.Fill
        search_tb.Font = SD.Font("Malgun Gothic", 9.8, SD.FontStyle.Regular)
        search_tb.Text = ""
        search_tb.TextChanged += self._keep(lambda snd, ev: self.rebuild_list())
        search_wrap.Controls.Add(search_tb)

        # 안내 푸터
        footer = WF.Label()
        footer.Dock = WF.DockStyle.Bottom
        footer.Height = round(28 * s)
        footer.BackColor = SD.Color.FromArgb(255, 241, 245, 249)
        footer.ForeColor = SD.Color.FromArgb(255, 100, 116, 139)
        footer.Font = SD.Font("Malgun Gothic", 8.1, SD.FontStyle.Regular)
        footer.Text = "  Ctrl+Alt+M: 어디서든 새 메모 · ×로 닫은 메모도 여기 안전 보관"
        footer.TextAlign = SD.ContentAlignment.MiddleLeft

        # 스크롤 카드 리스트
        list_panel = WF.Panel()
        list_panel.Dock = WF.DockStyle.Fill
        list_panel.AutoScroll = True
        list_panel.BackColor = SD.Color.FromArgb(255, 248, 250, 252)
        list_panel.Padding = WF.Padding(round(12 * s), round(4 * s), round(12 * s), round(12 * s))

        form.Controls.Add(list_panel)
        form.Controls.Add(search_wrap)
        form.Controls.Add(hdr)
        form.Controls.Add(footer)

        self.form = form
        self._search_tb = search_tb
        self._list_panel = list_panel
        self._count_lbl = count_lbl

        self.rebuild_list()
        form.Show()
        self.hwnd = form.Handle.ToInt64()
        _hide_from_taskbar(self.hwnd)
        _apply_rounded_corners(self.hwnd)
        user32.SetWindowPos(self.hwnd, 0, int(x), int(y), int(w), int(h), SWP_NOZORDER | SWP_SHOWWINDOW)
        self.mgr.notify_dock()

    def rebuild_list(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        if not self._list_panel or self._list_panel.IsDisposed:
            return
        s = self.scale
        q = (self._search_tb.Text or "").strip().lower() if self._search_tb else ""

        memos = [_ensure_memo_defaults(m) for m in (self.mgr.store.get("memos") or [])]
        open_ms = sorted([m for m in memos if m.get("open")], key=lambda m: m.get("updated_at") or "", reverse=True)
        closed_ms = sorted([m for m in memos if not m.get("open")], key=lambda m: m.get("updated_at") or "", reverse=True)
        ordered = open_ms + closed_ms

        if self._count_lbl and not self._count_lbl.IsDisposed:
            self._count_lbl.Text = f"총 {len(ordered)}개 (열림 {len(open_ms)})"

        def _searchable(m):
            chk_txt = " ".join(it.get("text", "") for it in (m.get("checklist") or []))
            return ((m.get("title") or "") + " " + (m.get("body") or "") + " " + chk_txt).lower()

        filtered = [m for m in ordered if not q or q in _searchable(m)]

        self._list_panel.SuspendLayout()
        self._list_panel.Controls.Clear()

        card_w = max(round(260 * s), self._list_panel.ClientSize.Width - round(32 * s))
        cy = round(4 * s)

        if not filtered:
            empty_lbl = WF.Label()
            empty_lbl.Text = "저장된 메모가 없습니다.\n[+ 새 메모] 또는 Ctrl+Alt+M으로 바탕화면에 붙여보세요."
            empty_lbl.Font = SD.Font("Malgun Gothic", 9.6, SD.FontStyle.Regular)
            empty_lbl.ForeColor = SD.Color.FromArgb(255, 148, 163, 184)
            empty_lbl.TextAlign = SD.ContentAlignment.MiddleCenter
            empty_lbl.Location = SD.Point(round(12 * s), round(40 * s))
            empty_lbl.Size = SD.Size(card_w, round(70 * s))
            self._list_panel.Controls.Add(empty_lbl)
        else:
            for m in filtered:
                mid = m["id"]
                th = MEMO_COLORS.get(m.get("color", "cream"), MEMO_COLORS["cream"])
                is_open = bool(m.get("open", False))

                card = WF.Panel()
                card.Location = SD.Point(round(12 * s), cy)
                card.Size = SD.Size(card_w, round(108 * s))
                card.BackColor = _rgb_color(th["bg"])
                card.Cursor = WF.Cursors.Hand

                def _paint_card(snd, ev, bcol=th["border"], pnl=card):
                    pen = SD.Pen(_rgb_color(bcol), 1)
                    ev.Graphics.DrawRectangle(pen, 0, 0, pnl.Width - 1, pnl.Height - 1)
                    pen.Dispose()

                card.Paint += self._keep(_paint_card)

                t_txt = (m.get("title") or "").strip()
                if m.get("mode") == "checklist":
                    items = [it for it in (m.get("checklist") or []) if it.get("text", "").strip()]
                    done_n = sum(1 for it in items if it.get("done"))
                    preview = f"☑ {done_n}/{len(items)} 완료 · " + ", ".join(it.get("text", "") for it in items[:3])
                    if not t_txt:
                        t_txt = items[0]["text"][:24] if items else "(빈 체크리스트)"
                else:
                    b_txt = (m.get("body") or "").strip()
                    preview = " ".join(b_txt.splitlines())[:76] if b_txt else "내용 없음"
                    if not t_txt:
                        t_txt = (b_txt.splitlines()[0][:24] if b_txt else "(빈 메모)")

                tags = []
                if m.get("image_path"):
                    tags.append("🖼")
                if m.get("alarm_at"):
                    tags.append("⏰")
                if tags:
                    t_txt = " ".join(tags) + " " + t_txt

                lbl_t = WF.Label()
                lbl_t.Text = t_txt
                lbl_t.Font = SD.Font("Malgun Gothic", 10.2, SD.FontStyle.Bold)
                lbl_t.ForeColor = _rgb_color(th["ink"])
                lbl_t.Location = SD.Point(round(12 * s), round(10 * s))
                lbl_t.Size = SD.Size(card_w - round(98 * s), round(20 * s))
                lbl_t.AutoEllipsis = True

                badge = WF.Label()
                badge.Text = "열림 ●" if is_open else "보관됨"
                badge.Font = SD.Font("Malgun Gothic", 8.2, SD.FontStyle.Bold)
                badge.ForeColor = SD.Color.FromArgb(255, 22, 128, 61) if is_open else SD.Color.FromArgb(255, 115, 125, 140)
                badge.Location = SD.Point(card_w - round(84 * s), round(10 * s))
                badge.Size = SD.Size(round(72 * s), round(18 * s))
                badge.TextAlign = SD.ContentAlignment.MiddleRight

                lbl_b = WF.Label()
                lbl_b.Text = preview
                lbl_b.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Regular)
                lbl_b.ForeColor = SD.Color.FromArgb(255, 71, 85, 105)
                lbl_b.Location = SD.Point(round(12 * s), round(34 * s))
                lbl_b.Size = SD.Size(card_w - round(24 * s), round(34 * s))
                lbl_b.AutoEllipsis = True

                dt_txt = _fmt_short_dt(m.get("updated_at"))
                if m.get("alarm_at"):
                    dt_txt = _fmt_alarm_badge(m["alarm_at"])
                lbl_dt = WF.Label()
                lbl_dt.Text = dt_txt
                lbl_dt.Font = SD.Font("Malgun Gothic", 8.2, SD.FontStyle.Regular)
                lbl_dt.ForeColor = _rgb_color(th["muted"])
                lbl_dt.Location = SD.Point(round(12 * s), round(77 * s))
                lbl_dt.Size = SD.Size(round(130 * s), round(20 * s))

                open_btn = WF.Label()
                open_btn.Text = "앞으로" if is_open else "바탕화면에 열기"
                open_btn.Font = SD.Font("Malgun Gothic", 8.4, SD.FontStyle.Bold)
                open_btn.ForeColor = SD.Color.FromArgb(255, 30, 64, 175)
                open_btn.BackColor = _rgb_color(th["hover"])
                open_btn.Location = SD.Point(card_w - round(154 * s), round(74 * s))
                open_btn.Size = SD.Size(round(98 * s), round(22 * s))
                open_btn.TextAlign = SD.ContentAlignment.MiddleCenter
                open_btn.Cursor = WF.Cursors.Hand
                open_btn.Click += self._keep(lambda snd, ev, _id=mid: self.mgr.open_memo(_id))

                del_btn = WF.Label()
                del_btn.Text = "삭제"
                del_btn.Font = SD.Font("Malgun Gothic", 8.4, SD.FontStyle.Bold)
                del_btn.ForeColor = SD.Color.FromArgb(255, 185, 28, 28)
                del_btn.BackColor = _rgb_color(th["bg"])
                del_btn.Location = SD.Point(card_w - round(50 * s), round(74 * s))
                del_btn.Size = SD.Size(round(38 * s), round(22 * s))
                del_btn.TextAlign = SD.ContentAlignment.MiddleCenter
                del_btn.Cursor = WF.Cursors.Hand
                del_btn.Click += self._keep(lambda snd, ev, _id=mid: self.mgr.delete_memo(_id))

                for clickable in (card, lbl_t, lbl_b):
                    clickable.Click += self._keep(lambda snd, ev, _id=mid: self.mgr.open_memo(_id))

                card.Controls.Add(lbl_t)
                card.Controls.Add(badge)
                card.Controls.Add(lbl_b)
                card.Controls.Add(lbl_dt)
                card.Controls.Add(open_btn)
                card.Controls.Add(del_btn)
                self._list_panel.Controls.Add(card)
                cy += round(116 * s)

        self._list_panel.ResumeLayout(True)


# ---------------------------------------------------------------- 통합 바탕화면 메모 매니저
class StickyMemoManager:
    """쌤 데스크에 통합되어 바탕화면 메모 8대 기능, 알람 감시, Ctrl+Alt+M 전역 단축키를 총괄합니다."""

    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self.store_path = os.path.join(data_dir, "sticky_memos.json")
        self._lock = threading.Lock()
        self._save_timer = None
        self.store = self._load_store()
        self.open_forms = {}  # memo_id -> StickyNoteForm
        self.home = None
        self._hotkey_tid = None
        self._alarm_started = False

    def _load_store(self):
        if os.path.exists(self.store_path):
            try:
                with open(self.store_path, "r", encoding="utf-8") as f:
                    d = json.load(f)
                if isinstance(d, dict) and isinstance(d.get("memos"), list):
                    d["memos"] = [_ensure_memo_defaults(m) for m in d["memos"]]
                    return d
            except Exception:
                pass
        return {"home_pos": {}, "memos": [], "initialized": False}

    def save_now(self):
        if getattr(self.app, "test_mode", False):
            return
        with self._lock:
            if self._save_timer:
                try:
                    self._save_timer.cancel()
                except Exception:
                    pass
                self._save_timer = None
            try:
                os.makedirs(self.data_dir, exist_ok=True)
                tmp = self.store_path + ".tmp"
                with open(tmp, "w", encoding="utf-8") as f:
                    json.dump(self.store, f, ensure_ascii=False, indent=2)
                os.replace(tmp, self.store_path)
                if getattr(self.app, "cloud_sync", None):
                    self.app.cloud_sync.notify_local_change()
            except Exception:
                pass

    def reload_from_disk(self):
        """외부 동기화(cloud_sync)로 갱신된 sticky_memos.json을 다시 읽어 메모 홈을 갱신합니다."""
        try:
            self.store = self._load()
            if self.home and not self.home.IsDisposed:
                self.app.dock.ui(lambda: self.home.refresh_list())
        except Exception:
            pass

    def schedule_save(self):
        if getattr(self.app, "test_mode", False):
            return
        with self._lock:
            if self._save_timer:
                try:
                    self._save_timer.cancel()
                except Exception:
                    pass
            self._save_timer = threading.Timer(0.45, self.save_now)
            self._save_timer.daemon = True
            self._save_timer.start()

    def _ui(self, fn):
        if self.app and self.app.dock:
            self.app.dock.ui(fn)
        else:
            fn()

    def _scale(self):
        return float(getattr(self.app.dock, "scale", 1.0) if self.app and self.app.dock else 1.0)

    def notify_dock(self):
        if self.app and self.app.dock:
            self.app.dock.refresh()
        if self.app:
            self.app.refresh_tray()

    def is_active(self):
        if self.home and self.home.is_open():
            return True
        return len(self.open_forms) > 0

    # --- 8) 전역 단축키 (Ctrl+Alt+M) & 알람 워처
    def start_services(self):
        self.start_hotkey_listener()
        if not self._alarm_started:
            self._alarm_started = True
            threading.Thread(target=self._alarm_loop, daemon=True).start()

    def stop_hotkey_listener(self):
        tid = self._hotkey_tid
        self._hotkey_tid = None
        if tid:
            try:
                ctypes.windll.user32.PostThreadMessageW(tid, WM_QUIT_MSG, 0, 0)
            except Exception:
                pass

    def start_hotkey_listener(self):
        self.stop_hotkey_listener()

        def _loop():
            my_tid = kernel32.GetCurrentThreadId()
            self._hotkey_tid = my_tid
            # Ctrl+Alt+M (0x4D)
            ctypes.windll.user32.RegisterHotKey(None, 2, MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x4D)
            msg = wintypes.MSG()
            while ctypes.windll.user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
                if msg.message == WM_HOTKEY:
                    self.create_new_memo()
                ctypes.windll.user32.TranslateMessage(ctypes.byref(msg))
                ctypes.windll.user32.DispatchMessageW(ctypes.byref(msg))
            ctypes.windll.user32.UnregisterHotKey(None, 2)
            if self._hotkey_tid == my_tid:
                self._hotkey_tid = None

        threading.Thread(target=_loop, daemon=True).start()

    def _alarm_loop(self):
        while True:
            time.sleep(10.0)
            now = datetime.datetime.now()
            for m in list(self.store.get("memos") or []):
                a_str = (m.get("alarm_at") or "").strip()
                if not a_str or m.get("alarm_fired"):
                    continue
                try:
                    dt = datetime.datetime.strptime(a_str, "%Y-%m-%d %H:%M")
                except Exception:
                    continue
                if now >= dt:
                    m["alarm_fired"] = True
                    m["alarm_at"] = ""
                    self.save_now()
                    self._trigger_alarm_ui(m)

    def _trigger_alarm_ui(self, memo):
        def _do():
            if memo.get("shaded"):
                memo["shaded"] = False
            nf = self._open_memo_ui(memo, focus=True)
            if nf and nf.form and not nf.form.IsDisposed:
                was_top = nf.form.TopMost
                nf.form.TopMost = True
                nf.bring_to_front()
                nf._refresh_status_bar()
                if not was_top:
                    threading.Timer(3.5, lambda: self._ui(lambda: setattr(nf.form, "TopMost", bool(memo.get("on_top", False))) if nf.form and not nf.form.IsDisposed else None)).start()
            try:
                ctypes.windll.user32.MessageBeep(0x00000040)
            except Exception:
                pass
            if self.app:
                self.app.notify("⏰ 바탕화면 메모 알람", memo.get("title") or (memo.get("body") or "")[:60] or "설정한 알람 시간입니다!")
            self.refresh_home_if_open()
            self.notify_dock()
        self._ui(_do)

    # --- 5) 노션 / 구글 캘린더 원클릭 연동
    def send_to_notion(self, title, body):
        if self.app and hasattr(self.app, "send_memo_to_notion"):
            self.app.send_memo_to_notion(title, body)

    def send_to_calendar(self, title, body):
        if self.app and hasattr(self.app, "send_memo_to_calendar"):
            self.app.send_memo_to_calendar(title, body)

    # --- 기본 메모 열기/생성/보관/삭제
    def restore_open_memos(self):
        def _do():
            for m in list(self.store.get("memos") or []):
                if m.get("open"):
                    self._open_memo_ui(m)
            self.notify_dock()
        self._ui(_do)

    def _open_memo_ui(self, memo, focus=False):
        mid = memo["id"]
        memo["open"] = True
        existing = self.open_forms.get(mid)
        if existing and existing.form and not existing.form.IsDisposed:
            existing.bring_to_front()
            return existing
        nf = StickyNoteForm(self, memo, scale=self._scale())
        nf.create_and_show()
        self.open_forms[mid] = nf
        if focus:
            nf.bring_to_front()
            nf.focus_title()
        return nf

    def open_memo(self, memo_id):
        def _do():
            m = next((x for x in self.store.get("memos") or [] if x["id"] == memo_id), None)
            if not m:
                return
            self._open_memo_ui(m, focus=True)
            self.save_now()
            self.refresh_home_if_open()
            self.notify_dock()
        self._ui(_do)

    def create_new_memo(self, color="cream"):
        def _do():
            now = _now_iso()
            memo = _ensure_memo_defaults({
                "id": f"m_{uuid.uuid4().hex[:10]}",
                "title": "",
                "body": "",
                "color": color if color in MEMO_COLORS else "cream",
                "open": True,
                "on_top": False,
                "x": None,
                "y": None,
                "width": round(324 * self._scale()),
                "height": round(360 * self._scale()),
                "created_at": now,
                "updated_at": now,
            })
            self.store.setdefault("memos", []).insert(0, memo)
            self.store["initialized"] = True
            self._open_memo_ui(memo, focus=True)
            self.save_now()
            self.refresh_home_if_open()
            self.notify_dock()
        self._ui(_do)

    def toggle_from_dock(self):
        def _do():
            if not self.store.get("initialized") and not self.store.get("memos"):
                welcome = make_welcome_memo()
                self.store["memos"] = [welcome]
                self.store["initialized"] = True
                self._open_memo_ui(welcome, focus=True)
                self.save_now()
                self.notify_dock()
                return
            if self.home and self.home.is_open():
                self.home.hide()
            else:
                self._show_home_ui()
        self._ui(_do)

    def _show_home_ui(self):
        if self.home is None:
            self.home = MemoHomeForm(self, scale=self._scale())
        self.home.scale = self._scale()
        self.home.show_or_focus()

    def show_home(self):
        self._ui(self._show_home_ui)

    def hide_home(self):
        def _do():
            if self.home and self.home.is_open():
                self.home.hide()
        self._ui(_do)

    def refresh_home_if_open(self):
        if self.home and self.home.is_open():
            self.home.rebuild_list()

    def on_note_closed(self, memo_id):
        self.open_forms.pop(memo_id, None)
        self.save_now()
        self.refresh_home_if_open()
        self.notify_dock()

    def delete_memo(self, memo_id):
        def _do():
            target = next((m for m in self.store.get("memos") or [] if m["id"] == memo_id), None)
            nf = self.open_forms.pop(memo_id, None)
            if nf:
                nf.dispose()
            if target and target.get("image_path") and os.path.exists(target["image_path"]):
                try:
                    os.remove(target["image_path"])
                except Exception:
                    pass
            self.store["memos"] = [m for m in self.store.get("memos") or [] if m["id"] != memo_id]
            self.save_now()
            self.refresh_home_if_open()
            self.notify_dock()
        self._ui(_do)

    def suspend_for_class_mode(self):
        """수업 모드 진입 시 열려 있는 바탕화면 메모들을 삭제·보관 변경 없이 임시로 숨깁니다."""
        def _do():
            self._class_suspended_ids = [
                mid for mid, nf in self.open_forms.items()
                if nf.form and not nf.form.IsDisposed and nf.form.Visible
            ]
            for mid in self._class_suspended_ids:
                nf = self.open_forms.get(mid)
                if nf and nf.form and not nf.form.IsDisposed:
                    nf.form.Hide()
            if self.home and self.home.is_open():
                self.home.hide()
            self.notify_dock()
        self._ui(_do)

    def resume_from_class_mode(self):
        """업무 모드 복귀 시 수업 모드에서 임시 숨김했던 바탕화면 메모들을 그대로 복원합니다."""
        def _do():
            ids = getattr(self, "_class_suspended_ids", None) or []
            for mid in ids:
                nf = self.open_forms.get(mid)
                if nf and nf.form and not nf.form.IsDisposed:
                    nf.form.Show()
            self._class_suspended_ids = []
            self.notify_dock()
        self._ui(_do)

    def hide_all(self):
        self.stop_hotkey_listener()
        def _do():
            for nf in list(self.open_forms.values()):
                nf.dispose()
            self.open_forms.clear()
            if self.home and self.home.is_open():
                self.home.hide()
            self.notify_dock()
        self._ui(_do)
