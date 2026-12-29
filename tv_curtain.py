# -*- coding: utf-8 -*-
r"""
쌤 데스크 — 교실 TV 화면 가리기 (tv_curtain.py)
- 듀얼 모니터(확장 모드)에서 학생들이 보는 **교실 TV(보조 모니터)**만 1클릭으로 가리고,
  선생님 모니터는 그대로 보면서 나이스·메신저·정답 확인 등 자유롭게 작업할 수 있습니다!
- 3가지 가리기 모드:
  1) 시계 + 안내 문구 (기본 · 깔끔한 다크 화면 + 현재 시각 + 학생 안내 문구)
  2) 완전 암전 (순수 블랙 · 눈부심 차단)
  3) 현재 TV 화면 정지 (프리즈 · TV에 띄워둔 문제/교과서 화면을 그대로 얼려둠)
- 선생님 모니터 상단에 초슬림 미니 컨트롤 바가 떠서 가림 상태를 한눈에 확인하고
  모드 전환 · 문구 변경 · 1클릭 해제가 가능합니다.
- 전역 단축키: Ctrl + Alt + B (어느 프로그램에서든 즉시 교실 TV 가리기 / 해제)
"""

import ctypes
import datetime
import threading

user32 = ctypes.windll.user32
dwmapi = ctypes.windll.dwmapi
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
WM_HOTKEY = 0x0312
HOTKEY_ID = 0x5456  # 'TV'

PRESET_MESSAGES = [
    "잠시 화면을 준비 중입니다 😊",
    "선생님을 주목해 주세요! 👀",
    "조용히 자리에 앉아 기다려 주세요",
    "교과서와 필기도구를 준비해 주세요 ✏️",
    "쉬는 시간입니다 · 다음 수업을 준비해요",
]


def _apply_rounded(hwnd):
    try:
        pref = ctypes.c_int(DWMWCP_ROUND)
        dwmapi.DwmSetWindowAttribute(
            int(hwnd), DWMWA_WINDOW_CORNER_PREFERENCE,
            ctypes.byref(pref), ctypes.sizeof(pref),
        )
    except Exception:
        pass


def pick_student_tv_screen(preferred_idx=None):
    """학생들이 보는 교실 TV(보조 모니터)를 자동 선택합니다."""
    import System.Windows.Forms as WF
    screens = list(WF.Screen.AllScreens)
    if not screens:
        return WF.Screen.PrimaryScreen, 0, 1
    if preferred_idx is not None and 0 <= int(preferred_idx) < len(screens):
        return screens[int(preferred_idx)], int(preferred_idx), len(screens)
    # 기본: Primary가 아닌 첫 번째 모니터(교실 TV) 우선!
    for i, s in enumerate(screens):
        if not s.Primary:
            return s, i, len(screens)
    return screens[0], 0, len(screens)


def capture_screen_bitmap(scr):
    """지정한 모니터(scr.Bounds)의 현재 화면을 GDI+ Bitmap으로 캡처합니다 (화면 정지용)."""
    import System.Drawing as SD
    b = scr.Bounds
    bmp = SD.Bitmap(max(1, int(b.Width)), max(1, int(b.Height)))
    g = SD.Graphics.FromImage(bmp)
    try:
        g.CopyFromScreen(b.X, b.Y, 0, 0, b.Size)
    finally:
        g.Dispose()
    return bmp


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 교실 TV 전체화면 커튼 창 (TvCurtainForm)
# ═══════════════════════════════════════════════════════════════════════════════
class TvCurtainForm:
    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self.pic_freeze = None
        self.lbl_clock = None
        self.lbl_date = None
        self.lbl_msg = None
        self.lbl_hint = None
        self._timer = None
        self._refs = []
        self._freeze_bmp = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_visible(self):
        return bool(self.form is not None and not self.form.IsDisposed and self.form.Visible)

    def _build(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        f = WF.Form()
        f.Text = "쌤 데스크 — 교실 TV 화면 가리기"
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.BackColor = SD.Color.FromArgb(11, 17, 32)
        f.KeyPreview = True
        self.form = f

        def on_key(s, e):
            if e.KeyCode == WF.Keys.Escape:
                self.mgr.hide_curtain()

        f.KeyDown += self._keep(on_key)
        f.DoubleClick += self._keep(lambda s, e: self.mgr.hide_curtain())

        # 화면 정지(프리즈)용 PictureBox
        pic = WF.PictureBox()
        pic.Dock = WF.DockStyle.Fill
        pic.SizeMode = WF.PictureBoxSizeMode.StretchImage
        pic.Visible = False
        pic.DoubleClick += self._keep(lambda s, e: self.mgr.hide_curtain())
        self.pic_freeze = pic
        f.Controls.Add(pic)

        # 시계 + 안내 문구 레이아웃 (중앙 정렬)
        lbl_date = WF.Label()
        lbl_date.AutoSize = False
        lbl_date.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_date.ForeColor = SD.Color.FromArgb(148, 163, 184)
        lbl_date.Font = SD.Font("맑은 고딕", 24, SD.FontStyle.Bold)
        lbl_date.BackColor = SD.Color.Transparent
        self.lbl_date = lbl_date

        lbl_clock = WF.Label()
        lbl_clock.AutoSize = False
        lbl_clock.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_clock.ForeColor = SD.Color.White
        lbl_clock.Font = SD.Font("Segoe UI", 96, SD.FontStyle.Bold)
        lbl_clock.BackColor = SD.Color.Transparent
        self.lbl_clock = lbl_clock

        lbl_msg = WF.Label()
        lbl_msg.AutoSize = False
        lbl_msg.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_msg.ForeColor = SD.Color.FromArgb(125, 211, 252)
        lbl_msg.Font = SD.Font("맑은 고딕", 32, SD.FontStyle.Bold)
        lbl_msg.BackColor = SD.Color.Transparent
        self.lbl_msg = lbl_msg

        lbl_hint = WF.Label()
        lbl_hint.AutoSize = False
        lbl_hint.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_hint.ForeColor = SD.Color.FromArgb(51, 65, 85)
        lbl_hint.Font = SD.Font("맑은 고딕", 11)
        lbl_hint.Text = "쌤 데스크 TV 화면 가리기 작동 중 · 해제: 선생님 화면 컨트롤 바 또는 Ctrl+Alt+B / ESC"
        lbl_hint.BackColor = SD.Color.Transparent
        self.lbl_hint = lbl_hint

        for lb in (lbl_date, lbl_clock, lbl_msg, lbl_hint):
            lb.DoubleClick += self._keep(lambda s, e: self.mgr.hide_curtain())
            f.Controls.Add(lb)

        t = WF.Timer()
        t.Interval = 1000
        t.Tick += self._keep(lambda s, e: self._tick_clock())
        self._timer = t

    def _layout_labels(self, w, h):
        cy = h // 2
        self.lbl_date.SetBounds(40, max(20, cy - 175), max(100, w - 80), 48)
        self.lbl_clock.SetBounds(40, max(60, cy - 125), max(100, w - 80), 165)
        self.lbl_msg.SetBounds(40, cy + 58, max(100, w - 80), 80)
        self.lbl_hint.SetBounds(40, max(0, h - 44), max(100, w - 80), 30)

    def _tick_clock(self):
        if not self.is_visible() or self.mgr.mode != "clock":
            return
        now = datetime.datetime.now()
        wd = "월화수목금토일"[now.weekday()]
        self.lbl_date.Text = f"{now.year}년 {now.month}월 {now.day}일 ({wd})"
        self.lbl_clock.Text = now.strftime("%H:%M")

    def show_on_screen(self, scr, mode="clock", message="", freeze_bmp=None):
        import System.Drawing as SD
        if self.form is None or self.form.IsDisposed:
            self._build()

        b = scr.Bounds
        self.form.Bounds = SD.Rectangle(b.X, b.Y, b.Width, b.Height)
        self._layout_labels(b.Width, b.Height)

        if self._freeze_bmp is not None and self._freeze_bmp is not freeze_bmp:
            try:
                self._freeze_bmp.Dispose()
            except Exception:
                pass
            self._freeze_bmp = None

        if mode == "freeze" and freeze_bmp is not None:
            self._freeze_bmp = freeze_bmp
            self.pic_freeze.Image = freeze_bmp
            self.pic_freeze.Visible = True
            self.pic_freeze.BringToFront()
            for lb in (self.lbl_date, self.lbl_clock, self.lbl_msg, self.lbl_hint):
                lb.Visible = False
            self._timer.Stop()
        elif mode == "black":
            self.pic_freeze.Visible = False
            self.form.BackColor = SD.Color.Black
            for lb in (self.lbl_date, self.lbl_clock, self.lbl_msg, self.lbl_hint):
                lb.Visible = False
            self._timer.Stop()
        else:
            self.pic_freeze.Visible = False
            self.form.BackColor = SD.Color.FromArgb(11, 17, 32)
            self.lbl_msg.Text = message or PRESET_MESSAGES[0]
            for lb in (self.lbl_date, self.lbl_clock, self.lbl_msg, self.lbl_hint):
                lb.Visible = True
            self._tick_clock()
            self._timer.Start()

        if not self.form.Visible:
            self.form.Show()
        self.form.Bounds = SD.Rectangle(b.X, b.Y, b.Width, b.Height)
        self.form.TopMost = True

    def hide(self):
        if self._timer is not None:
            self._timer.Stop()
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()
        if self._freeze_bmp is not None:
            try:
                self.pic_freeze.Image = None
                self._freeze_bmp.Dispose()
            except Exception:
                pass
            self._freeze_bmp = None


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 선생님 모니터 전용 미니 컨트롤 바 (CurtainControlPill)
# ═══════════════════════════════════════════════════════════════════════════════
class CurtainControlPill:
    """TV 화면이 가려진 동안 선생님 모니터 상단에 떠서 상태를 알려주고 1클릭 제어하는 미니 바."""

    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self._refs = []
        self.lbl_state = None
        self.btn_clock = None
        self.btn_black = None
        self.btn_freeze = None
        self.btn_switch = None
        self._drag = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def _build(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        f = WF.Form()
        f.Text = "TV 가리기 제어"
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.Size = SD.Size(618, 44)
        f.BackColor = SD.Color.FromArgb(15, 23, 42)
        self.form = f

        f.Shown += self._keep(lambda s, e: _apply_rounded(f.Handle))

        def on_md(s, e):
            if e.Button == WF.MouseButtons.Left:
                self._drag = (WF.Control.MousePosition.X - f.Left, WF.Control.MousePosition.Y - f.Top)

        def on_mm(s, e):
            if self._drag is not None:
                pt = WF.Control.MousePosition
                f.Location = SD.Point(pt.X - self._drag[0], pt.Y - self._drag[1])

        def on_mu(s, e):
            self._drag = None

        lbl = WF.Label()
        lbl.Text = "🔴 TV 가림 중"
        lbl.ForeColor = SD.Color.FromArgb(248, 113, 113)
        lbl.Font = SD.Font("맑은 고딕", 9.0, SD.FontStyle.Bold)
        lbl.AutoSize = False
        lbl.Size = SD.Size(118, 44)
        lbl.Location = SD.Point(10, 0)
        lbl.TextAlign = SD.ContentAlignment.MiddleLeft
        lbl.Cursor = WF.Cursors.SizeAll
        lbl.MouseDown += self._keep(on_md)
        lbl.MouseMove += self._keep(on_mm)
        lbl.MouseUp += self._keep(on_mu)
        self.lbl_state = lbl
        f.Controls.Add(lbl)

        def mk_btn(text, x, w, bg_rgb, fg_rgb=(255, 255, 255)):
            b = WF.Button()
            b.Text = text
            b.Location = SD.Point(x, 7)
            b.Size = SD.Size(w, 30)
            b.FlatStyle = WF.FlatStyle.Flat
            b.FlatAppearance.BorderSize = 0
            b.BackColor = SD.Color.FromArgb(*bg_rgb)
            b.ForeColor = SD.Color.FromArgb(*fg_rgb)
            b.Font = SD.Font("맑은 고딕", 8.3, SD.FontStyle.Bold)
            b.Cursor = WF.Cursors.Hand
            f.Controls.Add(b)
            return b

        self.btn_clock = mk_btn("🕒 시계+문구", 130, 86, (79, 70, 229))
        self.btn_clock.Click += self._keep(lambda s, e: self.mgr.set_mode("clock"))

        self.btn_black = mk_btn("⬛ 암전", 220, 62, (51, 65, 85))
        self.btn_black.Click += self._keep(lambda s, e: self.mgr.set_mode("black"))

        self.btn_freeze = mk_btn("❄️ 화면정지", 286, 82, (51, 65, 85))
        self.btn_freeze.Click += self._keep(lambda s, e: self.mgr.set_mode("freeze"))

        btn_msg = mk_btn("✏️ 문구", 372, 62, (30, 41, 59))
        btn_msg.Click += self._keep(lambda s, e: self._edit_message())

        self.btn_switch = mk_btn("🖥️ 전환", 438, 62, (30, 41, 59))
        self.btn_switch.Click += self._keep(lambda s, e: self.mgr.cycle_monitor())

        btn_off = mk_btn("🔓 해제", 506, 102, (16, 185, 129))
        btn_off.Click += self._keep(lambda s, e: self.mgr.hide_curtain())

        f.MouseDown += self._keep(on_md)
        f.MouseMove += self._keep(on_mm)
        f.MouseUp += self._keep(on_mu)

    def _edit_message(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        dlg = WF.Form()
        dlg.Text = "교실 TV 안내 문구 변경"
        dlg.Size = SD.Size(420, 230)
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterScreen
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True

        lb = WF.Label()
        lb.Text = "학생들에게 보여줄 안내 문구를 입력하거나 선택하세요:"
        lb.Location = SD.Point(16, 14)
        lb.Size = SD.Size(375, 22)
        dlg.Controls.Add(lb)

        cmb = WF.ComboBox()
        cmb.Location = SD.Point(16, 42)
        cmb.Size = SD.Size(372, 26)
        for m in PRESET_MESSAGES:
            cmb.Items.Add(m)
        cmb.Text = self.mgr.message
        dlg.Controls.Add(cmb)

        b_ok = WF.Button()
        b_ok.Text = "적용"
        b_ok.DialogResult = WF.DialogResult.OK
        b_ok.Location = SD.Point(220, 140)
        b_ok.Size = SD.Size(80, 32)
        dlg.Controls.Add(b_ok)

        b_no = WF.Button()
        b_no.Text = "취소"
        b_no.DialogResult = WF.DialogResult.Cancel
        b_no.Location = SD.Point(308, 140)
        b_no.Size = SD.Size(80, 32)
        dlg.Controls.Add(b_no)

        if dlg.ShowDialog(self.form) == WF.DialogResult.OK:
            txt = (cmb.Text or "").strip()
            if txt:
                self.mgr.message = txt
                self.mgr.set_mode("clock")
        dlg.Dispose()

    def update_state(self, mode, mon_idx, mon_total):
        import System.Drawing as SD
        if self.form is None or self.form.IsDisposed:
            return
        if mode == "freeze":
            self.lbl_state.Text = f"❄️ TV 정지 ({mon_idx+1}/{mon_total})"
            self.lbl_state.ForeColor = SD.Color.FromArgb(56, 189, 248)
        elif mode == "black":
            self.lbl_state.Text = f"⬛ TV 암전 ({mon_idx+1}/{mon_total})"
            self.lbl_state.ForeColor = SD.Color.FromArgb(248, 113, 113)
        else:
            self.lbl_state.Text = f"🔴 TV 가림 ({mon_idx+1}/{mon_total})"
            self.lbl_state.ForeColor = SD.Color.FromArgb(248, 113, 113)

        act = SD.Color.FromArgb(79, 70, 229)
        idle = SD.Color.FromArgb(51, 65, 85)
        self.btn_clock.BackColor = act if mode == "clock" else idle
        self.btn_black.BackColor = act if mode == "black" else idle
        self.btn_freeze.BackColor = act if mode == "freeze" else idle
        self.btn_switch.Enabled = (mon_total >= 2)

    def show_on_teacher_monitor(self, mode, mon_idx, mon_total):
        import System.Drawing as SD
        import System.Windows.Forms as WF
        if self.form is None or self.form.IsDisposed:
            self._build()
        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.form.Location = SD.Point(wa.Left + (wa.Width - self.form.Width) // 2, wa.Top + 14)
        self.update_state(mode, mon_idx, mon_total)
        if not self.form.Visible:
            self.form.Show()
        self.form.TopMost = True

    def hide(self):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()


# ═══════════════════════════════════════════════════════════════════════════════
# 3. 교실 TV 화면 가리기 매니저 (TvCurtainManager)
# ═══════════════════════════════════════════════════════════════════════════════
class TvCurtainManager:
    """쌤 데스크 메인 앱과 연동되는 교실 TV 화면 가리기 매니저."""

    def __init__(self, app):
        self.app = app
        self.curtain = TvCurtainForm(self)
        self.pill = CurtainControlPill(self)
        self.mode = "clock"  # 'clock' | 'black' | 'freeze'
        self.message = PRESET_MESSAGES[0]
        self.monitor_idx = None
        self._hk_stop = False
        self._hk_tid = None

        if not getattr(app, "test_mode", False):
            self.start_hotkey()

    def is_active(self):
        return self.curtain.is_visible()

    def _run_ui(self, fn):
        if self.app and getattr(self.app, "dock", None) and self.app.dock.form and not self.app.dock.form.IsDisposed:
            self.app.dock.ui(fn)
        else:
            fn()

    def toggle(self):
        if self.is_active():
            self.hide_curtain()
        else:
            self.show_curtain()

    def show_curtain(self, mode=None):
        def _do():
            if mode:
                self.mode = mode
            scr, idx, total = pick_student_tv_screen(self.monitor_idx)
            self.monitor_idx = idx

            freeze_bmp = None
            if self.mode == "freeze":
                was_vis = self.curtain.is_visible()
                if was_vis:
                    self.curtain.hide()
                    import System.Windows.Forms as WF
                    WF.Application.DoEvents()
                try:
                    freeze_bmp = capture_screen_bitmap(scr)
                except Exception:
                    freeze_bmp = None

            self.curtain.show_on_screen(scr, mode=self.mode, message=self.message, freeze_bmp=freeze_bmp)
            self.pill.show_on_teacher_monitor(self.mode, idx, total)
            if self.app and getattr(self.app, "dock", None):
                self.app.dock.redraw_ui()
                self.app.refresh_tray()
        self._run_ui(_do)

    def set_mode(self, mode):
        self.mode = mode
        if self.is_active():
            self.show_curtain(mode=mode)

    def cycle_monitor(self):
        import System.Windows.Forms as WF
        screens = list(WF.Screen.AllScreens)
        if len(screens) < 2:
            return
        cur = 0 if self.monitor_idx is None else int(self.monitor_idx)
        self.monitor_idx = (cur + 1) % len(screens)
        if self.is_active():
            self.show_curtain()

    def hide_curtain(self):
        def _do():
            self.curtain.hide()
            self.pill.hide()
            if self.app and getattr(self.app, "dock", None):
                self.app.dock.redraw_ui()
                self.app.refresh_tray()
        self._run_ui(_do)

    def start_hotkey(self):
        """전역 단축키 Ctrl+Alt+B로 어느 창에서든 교실 TV 화면 가리기 즉시 토글."""
        def _loop():
            import ctypes.wintypes as wt
            kernel32 = ctypes.windll.kernel32
            self._hk_tid = kernel32.GetCurrentThreadId()
            if not user32.RegisterHotKey(None, HOTKEY_ID, MOD_CONTROL | MOD_ALT, ord("B")):
                return
            msg = wt.MSG()
            try:
                while not self._hk_stop:
                    rc = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                    if rc <= 0:
                        break
                    if msg.message == WM_HOTKEY and msg.wParam == HOTKEY_ID:
                        self.toggle()
            finally:
                try:
                    user32.UnregisterHotKey(None, HOTKEY_ID)
                except Exception:
                    pass

        threading.Thread(target=_loop, daemon=True).start()

    def stop_hotkey(self):
        self._hk_stop = True
        if self._hk_tid:
            try:
                user32.PostThreadMessageW(self._hk_tid, 0x0012, 0, 0)  # WM_QUIT
            except Exception:
                pass
