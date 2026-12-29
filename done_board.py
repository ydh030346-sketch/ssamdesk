# -*- coding: utf-8 -*-
r"""
쌤 데스크 — 다했어요! 과제·준비물 제출 체크판 (done_board.py)
- 학생 명단을 클릭(좌클릭: ✓ 제출 완료 / 우클릭: 🟡 보충·결석)하면
  실시간 진행률과 미제출 명단이 한눈에 정리됩니다.
- 기존 '우리 반 학생 뽑기' 및 '노션 교무수첩' 아동명부 자동 연동!
- 여러 과제/활동을 목록으로 관리하고 자동 저장(done_board.json).
- 📺 교실 TV 띄우기: 보조 모니터(교실 TV·전자칠판)에 대형 보드를 띄워
  학생들이 직접 자기 이름을 눌러 '다했어요!' 체크할 수 있으며 선생님 PC와 실시간 동기화됩니다!
"""

import ctypes
import datetime
import io
import json
import math
import os
import struct
import threading
import uuid
import wave

try:
    import winsound
except Exception:
    winsound = None

dwmapi = ctypes.windll.dwmapi
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2

TASK_PRESETS = [
    "수학 익힘책 제출",
    "국어 활동지 제출",
    "독서록 제출",
    "가정통신문 회신",
    "준비물 확인",
    "받아쓰기 완료",
    "청소·정리정돈 완료",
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


def _make_chime_wav(notes, sr=22050, vol=0.22):
    """부드러운 사인파 차임 WAV 바이트를 메모리에서 생성합니다."""
    buf = io.BytesIO()
    with wave.open(buf, "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        frames = bytearray()
        for freq, dur_ms in notes:
            n_samples = int(sr * dur_ms / 1000.0)
            for i in range(n_samples):
                t = i / sr
                env = min(1.0, i / max(1, sr * 0.012)) * math.exp(-3.8 * t / max(0.05, dur_ms / 1000.0))
                val = int(32767 * vol * env * math.sin(2.0 * math.pi * freq * t))
                frames.extend(struct.pack("<h", max(-32768, min(32767, val))))
        wf.writeframes(bytes(frames))
    return buf.getvalue()


_WAV_POP = None
_WAV_FANFARE = None


def _play_check_sound(all_done=False):
    if winsound is None:
        return
    global _WAV_POP, _WAV_FANFARE
    try:
        if all_done:
            if _WAV_FANFARE is None:
                _WAV_FANFARE = _make_chime_wav([(523.25, 110), (659.25, 110), (783.99, 130), (1046.50, 340)], vol=0.26)
            winsound.PlaySound(_WAV_FANFARE, winsound.SND_MEMORY | winsound.SND_ASYNC)
        else:
            if _WAV_POP is None:
                _WAV_POP = _make_chime_wav([(659.25, 65), (987.77, 130)], vol=0.18)
            winsound.PlaySound(_WAV_POP, winsound.SND_MEMORY | winsound.SND_ASYNC)
    except Exception:
        pass


def _pick_tv_screen():
    import System.Windows.Forms as WF
    screens = list(WF.Screen.AllScreens)
    for s in screens:
        if not s.Primary:
            return s
    return WF.Screen.PrimaryScreen


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 교실 TV 대형 체크 보드 (TvDoneBoardForm)
# ═══════════════════════════════════════════════════════════════════════════════
class TvDoneBoardForm:
    """교실 TV(보조 모니터)에 크게 띄워 학생들도 직접 보고 누를 수 있는 대형 '다했어요!' 보드."""

    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self._refs = []
        self.lbl_title = None
        self.lbl_prog = None
        self.pb_fill = None
        self.pb_bg = None
        self.lbl_cele = None
        self.grid_panel = None
        self._tile_btns = []

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_visible(self):
        return bool(self.form is not None and not self.form.IsDisposed and self.form.Visible)

    def _build(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        f = WF.Form()
        f.Text = "쌤 데스크 — 다했어요! (교실 TV)"
        f.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        f.StartPosition = WF.FormStartPosition.Manual
        f.ShowInTaskbar = False
        f.TopMost = True
        f.BackColor = SD.Color.FromArgb(15, 23, 42)
        f.KeyPreview = True
        self.form = f

        def on_key(s, e):
            if e.KeyCode == WF.Keys.Escape:
                self.hide()

        f.KeyDown += self._keep(on_key)

        # 상단 헤더
        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Height = 112
        hdr.BackColor = SD.Color.FromArgb(15, 23, 42)
        hdr.Padding = WF.Padding(32, 16, 32, 10)
        f.Controls.Add(hdr)

        lbl_t = WF.Label()
        lbl_t.Text = "✅ 다했어요!"
        lbl_t.ForeColor = SD.Color.White
        lbl_t.Font = SD.Font("맑은 고딕", 28, SD.FontStyle.Bold)
        lbl_t.AutoSize = True
        lbl_t.Location = SD.Point(32, 14)
        self.lbl_title = lbl_t
        hdr.Controls.Add(lbl_t)

        lbl_p = WF.Label()
        lbl_p.Text = "0 / 0명 완료 (0%)"
        lbl_p.ForeColor = SD.Color.FromArgb(52, 211, 153)
        lbl_p.Font = SD.Font("맑은 고딕", 24, SD.FontStyle.Bold)
        lbl_p.AutoSize = True
        lbl_p.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        lbl_p.Location = SD.Point(900, 18)
        self.lbl_prog = lbl_p
        hdr.Controls.Add(lbl_p)

        btn_x = WF.Button()
        btn_x.Text = "× TV 닫기"
        btn_x.Size = SD.Size(96, 36)
        btn_x.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_x.Location = SD.Point(1160, 16)
        btn_x.FlatStyle = WF.FlatStyle.Flat
        btn_x.FlatAppearance.BorderSize = 0
        btn_x.BackColor = SD.Color.FromArgb(51, 65, 85)
        btn_x.ForeColor = SD.Color.White
        btn_x.Font = SD.Font("맑은 고딕", 10.5, SD.FontStyle.Bold)
        btn_x.Cursor = WF.Cursors.Hand
        btn_x.Click += self._keep(lambda s, e: self.hide())
        hdr.Controls.Add(btn_x)

        # 대형 진행률 바
        pb_bg = WF.Panel()
        pb_bg.Location = SD.Point(32, 76)
        pb_bg.Size = SD.Size(1200, 22)
        pb_bg.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        pb_bg.BackColor = SD.Color.FromArgb(30, 41, 59)
        self.pb_bg = pb_bg
        hdr.Controls.Add(pb_bg)

        pb_fill = WF.Panel()
        pb_fill.Location = SD.Point(0, 0)
        pb_fill.Size = SD.Size(0, 22)
        pb_fill.BackColor = SD.Color.FromArgb(16, 185, 129)
        self.pb_fill = pb_fill
        pb_bg.Controls.Add(pb_fill)

        # 전원 완료 축하 배너
        lbl_c = WF.Label()
        lbl_c.Dock = WF.DockStyle.Top
        lbl_c.Height = 56
        lbl_c.BackColor = SD.Color.FromArgb(6, 95, 70)
        lbl_c.ForeColor = SD.Color.FromArgb(254, 240, 138)
        lbl_c.Font = SD.Font("맑은 고딕", 22, SD.FontStyle.Bold)
        lbl_c.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_c.Text = "🎉 우리 반 전원 완료! 모두 정말 잘했어요! 🎉"
        lbl_c.Visible = False
        self.lbl_cele = lbl_c
        f.Controls.Add(lbl_c)

        # 학생 카드 영역
        gp = WF.Panel()
        gp.Dock = WF.DockStyle.Fill
        gp.BackColor = SD.Color.FromArgb(15, 23, 42)
        gp.Padding = WF.Padding(28, 12, 28, 24)
        self.grid_panel = gp
        f.Controls.Add(gp)
        gp.BringToFront()

    def show(self):
        import System.Drawing as SD
        if self.form is None or self.form.IsDisposed:
            self._build()
        scr = _pick_tv_screen()
        b = scr.Bounds
        self.form.Bounds = SD.Rectangle(b.X, b.Y, b.Width, b.Height)
        if not self.form.Visible:
            self.form.Show()
        self.form.Bounds = SD.Rectangle(b.X, b.Y, b.Width, b.Height)
        self.refresh()

    def hide(self):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()
        self.mgr.refresh_teacher_tv_btn()

    def refresh(self):
        if not self.is_visible():
            return
        import System.Drawing as SD
        import System.Windows.Forms as WF

        task = self.mgr.current_task()
        students = self.mgr.data.get("students") or []
        states = task.get("states") or {}
        hide_names = bool(self.mgr.data.get("tv_hide_names", False))

        total = len(students)
        done_cnt = sum(1 for st in students if states.get(st) == "done")
        pct = int(round(done_cnt * 100.0 / total)) if total > 0 else 0

        self.lbl_title.Text = f"✅  {task.get('title', '다했어요!')}"
        self.lbl_prog.Text = f"{done_cnt} / {total}명 완료 ({pct}%)"
        self.lbl_prog.Left = max(420, self.form.ClientSize.Width - self.lbl_prog.Width - 150)

        bar_w = max(100, self.form.ClientSize.Width - 64)
        self.pb_bg.Width = bar_w
        self.pb_fill.Width = int(round(bar_w * pct / 100.0))
        self.lbl_cele.Visible = (total > 0 and done_cnt == total)

        self.grid_panel.SuspendLayout()
        self.grid_panel.Controls.Clear()
        self._tile_btns = []

        if total == 0:
            lb = WF.Label()
            lb.Text = "학생 명단을 먼저 입력해 주세요!"
            lb.ForeColor = SD.Color.FromArgb(148, 163, 184)
            lb.Font = SD.Font("맑은 고딕", 24, SD.FontStyle.Bold)
            lb.Dock = WF.DockStyle.Fill
            lb.TextAlign = SD.ContentAlignment.MiddleCenter
            self.grid_panel.Controls.Add(lb)
            self.grid_panel.ResumeLayout()
            return

        gw = max(400, self.grid_panel.ClientSize.Width - 56)
        gh = max(300, self.grid_panel.ClientSize.Height - 36)
        cols = 5 if total <= 25 else (6 if total <= 36 else 7)
        rows = max(1, math.ceil(total / cols))
        gap = 14
        cw = max(90, (gw - gap * (cols - 1)) // cols)
        ch = max(64, (gh - gap * (rows - 1)) // rows)
        font_sz = 20 if ch >= 110 else (16 if ch >= 80 else 13)

        for idx, name in enumerate(students):
            r = idx // cols
            c = idx % cols
            st_val = states.get(name, "")
            btn = WF.Button()
            btn.FlatStyle = WF.FlatStyle.Flat
            btn.FlatAppearance.BorderSize = 2
            btn.Location = SD.Point(28 + c * (cw + gap), 12 + r * (ch + gap))
            btn.Size = SD.Size(cw, ch)
            btn.Font = SD.Font("맑은 고딕", font_sz, SD.FontStyle.Bold)
            btn.Cursor = WF.Cursors.Hand
            btn.TabStop = False

            disp = f"{idx + 1}번" if hide_names else f"{idx + 1}. {name}"
            if st_val == "done":
                btn.Text = f"✓ {disp}"
                btn.BackColor = SD.Color.FromArgb(16, 185, 129)
                btn.ForeColor = SD.Color.White
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(52, 211, 153)
            elif st_val == "check":
                btn.Text = f"★ {disp}"
                btn.BackColor = SD.Color.FromArgb(245, 158, 11)
                btn.ForeColor = SD.Color.White
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(252, 211, 77)
            else:
                btn.Text = disp
                btn.BackColor = SD.Color.FromArgb(30, 41, 59)
                btn.ForeColor = SD.Color.FromArgb(226, 232, 240)
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(71, 85, 105)

            def _mk_click(st_name):
                def _fn(s, e):
                    self.mgr.toggle_student(st_name, right_click=False)
                return _fn

            btn.Click += self._keep(_mk_click(name))
            self.grid_panel.Controls.Add(btn)
            self._tile_btns.append(btn)

        self.grid_panel.ResumeLayout()


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 선생님 관리 창 (DoneBoardForm)
# ═══════════════════════════════════════════════════════════════════════════════
class DoneBoardForm:
    """과제별 학생 제출 현황을 1클릭으로 체크하고 교실 TV에 띄우는 관리 창."""

    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self._refs = []
        self._topmost = True
        self._updating_cmb = False

        self.cmb_task = None
        self.btn_tv = None
        self.lbl_prog = None
        self.pb_bg = None
        self.pb_fill = None
        self.chk_sound = None
        self.chk_hide_name = None
        self.grid_panel = None
        self.lbl_missing = None
        self.lbl_status = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_visible(self):
        return bool(self.form is not None and not self.form.IsDisposed and self.form.Visible)

    def show(self):
        if self.form is None or self.form.IsDisposed:
            self._build()
        self.mgr.sync_default_roster_if_empty()
        self.refresh_all()
        if not self.form.Visible:
            self.form.Show()
        self.form.Activate()
        self.form.BringToFront()

    def hide(self):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()

    def set_status(self, txt):
        if self.lbl_status is not None and not self.lbl_status.IsDisposed:
            self.lbl_status.Text = txt

    def update_tv_btn(self):
        if self.btn_tv is None or self.btn_tv.IsDisposed:
            return
        import System.Drawing as SD
        on = self.mgr.tv_form.is_visible()
        self.btn_tv.Text = "📺 TV 끄기" if on else "📺 교실 TV 띄우기"
        self.btn_tv.BackColor = SD.Color.FromArgb(239, 68, 68) if on else SD.Color.FromArgb(5, 150, 105)

    def _build(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        f = WF.Form()
        f.Text = "쌤 데스크 — 다했어요! (과제·준비물 체크판)"
        f.Size = SD.Size(780, 610)
        f.MinimumSize = SD.Size(680, 520)
        f.StartPosition = WF.FormStartPosition.CenterScreen
        f.BackColor = SD.Color.FromArgb(248, 250, 252)
        f.Font = SD.Font("맑은 고딕", 9.0)
        f.TopMost = self._topmost
        self.form = f

        def on_closing(s, e):
            e.Cancel = True
            f.Hide()
            if self.mgr.app and getattr(self.mgr.app, "dock", None):
                self.mgr.app.dock.redraw_ui()

        f.FormClosing += self._keep(on_closing)
        f.Shown += self._keep(lambda s, e: _apply_rounded(f.Handle))
        f.Resize += self._keep(lambda s, e: self._refresh_grid())

        def mk_btn(text, bg_rgb, fg_rgb, w, h=28):
            b = WF.Button()
            b.Text = text
            b.Size = SD.Size(w, h)
            b.FlatStyle = WF.FlatStyle.Flat
            b.FlatAppearance.BorderSize = 0
            b.BackColor = SD.Color.FromArgb(*bg_rgb)
            b.ForeColor = SD.Color.FromArgb(*fg_rgb)
            b.Font = SD.Font("맑은 고딕", 8.5, SD.FontStyle.Bold)
            b.Cursor = WF.Cursors.Hand
            return b

        # ── 1) 상단 헤더 ──
        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Height = 52
        hdr.BackColor = SD.Color.FromArgb(16, 185, 129)
        f.Controls.Add(hdr)

        lbl_h = WF.Label()
        lbl_h.Text = "✅  다했어요! — 과제·준비물 제출 체크판"
        lbl_h.ForeColor = SD.Color.White
        lbl_h.Font = SD.Font("맑은 고딕", 12.0, SD.FontStyle.Bold)
        lbl_h.AutoSize = True
        lbl_h.Location = SD.Point(16, 14)
        hdr.Controls.Add(lbl_h)

        btn_tv = mk_btn("📺 교실 TV 띄우기", (5, 150, 105), (255, 255, 255), 124, 30)
        btn_tv.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_tv.Location = SD.Point(542, 11)
        btn_tv.Click += self._keep(lambda s, e: self.mgr.toggle_tv())
        self.btn_tv = btn_tv
        hdr.Controls.Add(btn_tv)

        btn_pin = mk_btn("📌 항상 위", (4, 120, 87), (255, 255, 255), 84, 30)
        btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_pin.Location = SD.Point(672, 11)

        def toggle_pin(s, e):
            self._topmost = not self._topmost
            f.TopMost = self._topmost
            btn_pin.Text = "📌 항상 위" if self._topmost else "고정 해제"
            btn_pin.BackColor = SD.Color.FromArgb(4, 120, 87) if self._topmost else SD.Color.FromArgb(52, 211, 153)

        btn_pin.Click += self._keep(toggle_pin)
        hdr.Controls.Add(btn_pin)

        # ── 2) 과제 선택 & 관리 바 ──
        tbar = WF.Panel()
        tbar.Dock = WF.DockStyle.Top
        tbar.Height = 44
        tbar.BackColor = SD.Color.White
        tbar.Padding = WF.Padding(12, 7, 12, 6)

        cmb = WF.ComboBox()
        cmb.DropDownStyle = WF.ComboBoxStyle.DropDownList
        cmb.Location = SD.Point(14, 9)
        cmb.Size = SD.Size(270, 26)
        cmb.Font = SD.Font("맑은 고딕", 9.2, SD.FontStyle.Bold)
        self.cmb_task = cmb

        def on_task_change(s, e):
            if self._updating_cmb:
                return
            idx = cmb.SelectedIndex
            tasks = self.mgr.data.get("tasks") or []
            if 0 <= idx < len(tasks):
                self.mgr.data["active_task_id"] = tasks[idx]["id"]
                self.mgr.save()
                self.refresh_all()

        cmb.SelectedIndexChanged += self._keep(on_task_change)
        tbar.Controls.Add(cmb)

        b_new = mk_btn("+ 새 과제", (37, 99, 235), (255, 255, 255), 76, 28)
        b_new.Location = SD.Point(290, 8)
        b_new.Click += self._keep(self._on_add_task)
        tbar.Controls.Add(b_new)

        b_del = mk_btn("🗑️ 삭제", (239, 68, 68), (255, 255, 255), 68, 28)
        b_del.Location = SD.Point(370, 8)
        b_del.Click += self._keep(self._on_delete_task)
        tbar.Controls.Add(b_del)

        b_rst = mk_btn("🔄 초기화", (241, 245, 249), (51, 65, 85), 74, 28)
        b_rst.Location = SD.Point(442, 8)
        b_rst.Click += self._keep(self._on_reset_task)
        tbar.Controls.Add(b_rst)

        b_all = mk_btn("✓ 전원완료", (209, 250, 229), (4, 120, 87), 82, 28)
        b_all.Location = SD.Point(520, 8)
        b_all.Click += self._keep(self._on_mark_all_done)
        tbar.Controls.Add(b_all)

        b_ros = mk_btn("👥 명단 편집", (79, 70, 229), (255, 255, 255), 94, 28)
        b_ros.Location = SD.Point(606, 8)
        b_ros.Click += self._keep(self._on_edit_roster)
        tbar.Controls.Add(b_ros)

        # ── 3) 실시간 진행률 바 & 옵션 ──
        pbar = WF.Panel()
        pbar.Dock = WF.DockStyle.Top
        pbar.Height = 52
        pbar.BackColor = SD.Color.FromArgb(241, 245, 249)

        lbl_p = WF.Label()
        lbl_p.Text = "완료 0 / 0명 (0%)"
        lbl_p.Font = SD.Font("맑은 고딕", 9.8, SD.FontStyle.Bold)
        lbl_p.ForeColor = SD.Color.FromArgb(15, 23, 42)
        lbl_p.AutoSize = True
        lbl_p.Location = SD.Point(16, 6)
        self.lbl_prog = lbl_p
        pbar.Controls.Add(lbl_p)

        b_copy = mk_btn("📋 미제출 명단 복사", (13, 148, 136), (255, 255, 255), 132, 24)
        b_copy.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        b_copy.Location = SD.Point(434, 4)
        b_copy.Click += self._keep(self._on_copy_missing)
        pbar.Controls.Add(b_copy)

        chk_snd = WF.CheckBox()
        chk_snd.Text = "효과음"
        chk_snd.Checked = bool(self.mgr.data.get("sound_enabled", True))
        chk_snd.AutoSize = True
        chk_snd.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        chk_snd.Location = SD.Point(574, 7)
        chk_snd.CheckedChanged += self._keep(lambda s, e: self._on_toggle_sound())
        self.chk_sound = chk_snd
        pbar.Controls.Add(chk_snd)

        chk_hn = WF.CheckBox()
        chk_hn.Text = "TV 번호만"
        chk_hn.Checked = bool(self.mgr.data.get("tv_hide_names", False))
        chk_hn.AutoSize = True
        chk_hn.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        chk_hn.Location = SD.Point(642, 7)
        chk_hn.CheckedChanged += self._keep(lambda s, e: self._on_toggle_hide_names())
        self.chk_hide_name = chk_hn
        pbar.Controls.Add(chk_hn)

        pb_bg = WF.Panel()
        pb_bg.Location = SD.Point(16, 32)
        pb_bg.Size = SD.Size(730, 12)
        pb_bg.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        pb_bg.BackColor = SD.Color.FromArgb(203, 213, 225)
        self.pb_bg = pb_bg
        pbar.Controls.Add(pb_bg)

        pb_fill = WF.Panel()
        pb_fill.Location = SD.Point(0, 0)
        pb_fill.Size = SD.Size(0, 12)
        pb_fill.BackColor = SD.Color.FromArgb(16, 185, 129)
        self.pb_fill = pb_fill
        pb_bg.Controls.Add(pb_fill)

        # ── 4) 하단 미제출 요약 & 안내 바 ──
        bot = WF.Panel()
        bot.Dock = WF.DockStyle.Bottom
        bot.Height = 62
        bot.BackColor = SD.Color.White
        bot.Padding = WF.Padding(14, 6, 14, 6)

        lbl_m = WF.Label()
        lbl_m.Dock = WF.DockStyle.Top
        lbl_m.Height = 28
        lbl_m.Text = "미제출: 없음"
        lbl_m.Font = SD.Font("맑은 고딕", 8.8, SD.FontStyle.Bold)
        lbl_m.ForeColor = SD.Color.FromArgb(220, 38, 38)
        lbl_m.AutoEllipsis = True
        self.lbl_missing = lbl_m
        bot.Controls.Add(lbl_m)

        lbl_s = WF.Label()
        lbl_s.Dock = WF.DockStyle.Bottom
        lbl_s.Height = 22
        lbl_s.Text = "💡 좌클릭: ✓ 다했어요!(제출 완료)  |  우클릭: ★ 보충·결석 표시  |  [📺 교실 TV 띄우기]로 전자칠판/TV 연동!"
        lbl_s.Font = SD.Font("맑은 고딕", 8.2)
        lbl_s.ForeColor = SD.Color.FromArgb(100, 116, 139)
        self.lbl_status = lbl_s
        bot.Controls.Add(lbl_s)

        # ── 5) 중앙 학생 카드 그리드 ──
        gp = WF.Panel()
        gp.Dock = WF.DockStyle.Fill
        gp.AutoScroll = True
        gp.BackColor = SD.Color.FromArgb(248, 250, 252)
        gp.Padding = WF.Padding(12)
        self.grid_panel = gp

        # Dock 순서: Fill -> Bottom -> Top 역순
        f.Controls.Add(gp)
        f.Controls.Add(bot)
        f.Controls.Add(pbar)
        f.Controls.Add(tbar)
        hdr.SendToBack()

    def _on_toggle_sound(self):
        self.mgr.data["sound_enabled"] = bool(self.chk_sound.Checked)
        self.mgr.save()

    def _on_toggle_hide_names(self):
        self.mgr.data["tv_hide_names"] = bool(self.chk_hide_name.Checked)
        self.mgr.save()
        self.mgr.tv_form.refresh()

    def _on_add_task(self, s, e):
        import System.Drawing as SD
        import System.Windows.Forms as WF
        dlg = WF.Form()
        dlg.Text = "새 과제 / 준비물 추가"
        dlg.Size = SD.Size(380, 185)
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True

        lb = WF.Label()
        lb.Text = "과제·활동 이름을 입력하거나 선택하세요:"
        lb.Location = SD.Point(16, 14)
        lb.Size = SD.Size(335, 22)
        dlg.Controls.Add(lb)

        cmb = WF.ComboBox()
        cmb.Location = SD.Point(16, 42)
        cmb.Size = SD.Size(332, 26)
        for p in TASK_PRESETS:
            cmb.Items.Add(p)
        cmb.Text = ""
        dlg.Controls.Add(cmb)

        b_ok = WF.Button()
        b_ok.Text = "추가"
        b_ok.DialogResult = WF.DialogResult.OK
        b_ok.Location = SD.Point(180, 98)
        b_ok.Size = SD.Size(80, 30)
        dlg.Controls.Add(b_ok)

        b_no = WF.Button()
        b_no.Text = "취소"
        b_no.DialogResult = WF.DialogResult.Cancel
        b_no.Location = SD.Point(268, 98)
        b_no.Size = SD.Size(80, 30)
        dlg.Controls.Add(b_no)

        if dlg.ShowDialog(self.form) == WF.DialogResult.OK:
            name = (cmb.Text or "").strip()
            if name:
                self.mgr.add_task(name)
                self.set_status(f"✅ 새 과제 추가됨: {name}")
        dlg.Dispose()

    def _on_delete_task(self, s, e):
        import System.Windows.Forms as WF
        tasks = self.mgr.data.get("tasks") or []
        if len(tasks) <= 1:
            self.set_status("최소 1개의 과제는 남겨두어야 합니다. 초기화 버튼을 이용해 주세요.")
            return
        cur = self.mgr.current_task()
        if WF.MessageBox.Show(
            f"'{cur['title']}' 과제를 삭제할까요?",
            "과제 삭제",
            WF.MessageBoxButtons.YesNo,
            WF.MessageBoxIcon.Question,
        ) == WF.DialogResult.Yes:
            self.mgr.delete_current_task()
            self.set_status("🗑️ 선택한 과제를 삭제했습니다.")

    def _on_reset_task(self, s, e):
        cur = self.mgr.current_task()
        cur["states"] = {}
        self.mgr.save()
        self.refresh_all()
        self.mgr.tv_form.refresh()
        self.set_status("🔄 현재 과제 체크를 모두 초기화했습니다.")

    def _on_mark_all_done(self, s, e):
        cur = self.mgr.current_task()
        for st in (self.mgr.data.get("students") or []):
            cur.setdefault("states", {})[st] = "done"
        self.mgr.save()
        if self.mgr.data.get("sound_enabled", True):
            _play_check_sound(all_done=True)
        self.refresh_all()
        self.mgr.tv_form.refresh()
        self.set_status("🎉 전원 완료 처리되었습니다!")

    def _on_copy_missing(self, s, e):
        import System.Windows.Forms as WF
        cur = self.mgr.current_task()
        students = self.mgr.data.get("students") or []
        states = cur.get("states") or {}
        missing = [f"{i+1}.{nm}" for i, nm in enumerate(students) if states.get(nm) != "done"]
        if not missing:
            txt = f"[{cur['title']}] 전원 제출 완료! 🎉"
        else:
            txt = f"[{cur['title']}] 미제출 ({len(missing)}명): {', '.join(missing)}"
        WF.Clipboard.SetText(txt)
        self.set_status(f"📋 클립보드에 복사됨: {txt[:60]}")

    def _on_edit_roster(self, s, e):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        dlg = WF.Form()
        dlg.Text = "우리 반 학생 명단 편집"
        dlg.Size = SD.Size(400, 440)
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True

        lb = WF.Label()
        lb.Text = "학생 이름을 한 줄에 한 명씩 입력하세요 (번호는 자동 부여):"
        lb.Location = SD.Point(14, 12)
        lb.Size = SD.Size(360, 22)
        dlg.Controls.Add(lb)

        tb = WF.TextBox()
        tb.Multiline = True
        tb.ScrollBars = WF.ScrollBars.Vertical
        tb.Location = SD.Point(14, 38)
        tb.Size = SD.Size(356, 295)
        tb.Font = SD.Font("맑은 고딕", 9.5)
        tb.Text = "\r\n".join(self.mgr.data.get("students") or [])
        dlg.Controls.Add(tb)

        b_sync = WF.Button()
        b_sync.Text = "📥 뽑기·노션 명부 불러오기"
        b_sync.Location = SD.Point(14, 344)
        b_sync.Size = SD.Size(176, 32)

        def on_pull(snd, ev):
            pulled = self.mgr.pull_roster_from_existing()
            if pulled:
                tb.Text = "\r\n".join(pulled)
            else:
                WF.MessageBox.Show("뽑기/노션에 저장된 명단이 없습니다. 직접 입력해 주세요.", "명단 불러오기")

        b_sync.Click += on_pull
        dlg.Controls.Add(b_sync)

        b_ok = WF.Button()
        b_ok.Text = "저장"
        b_ok.DialogResult = WF.DialogResult.OK
        b_ok.Location = SD.Point(202, 344)
        b_ok.Size = SD.Size(80, 32)
        dlg.Controls.Add(b_ok)

        b_no = WF.Button()
        b_no.Text = "취소"
        b_no.DialogResult = WF.DialogResult.Cancel
        b_no.Location = SD.Point(290, 344)
        b_no.Size = SD.Size(80, 32)
        dlg.Controls.Add(b_no)

        if dlg.ShowDialog(self.form) == WF.DialogResult.OK:
            names = [ln.strip() for ln in tb.Text.replace("\r", "").split("\n") if ln.strip()]
            self.mgr.data["students"] = names
            self.mgr.save()
            self.refresh_all()
            self.mgr.tv_form.refresh()
            self.set_status(f"👥 학생 명단 {len(names)}명 저장 완료!")
        dlg.Dispose()

    def refresh_all(self):
        if self.form is None or self.form.IsDisposed:
            return
        self._updating_cmb = True
        try:
            tasks = self.mgr.data.get("tasks") or []
            cur = self.mgr.current_task()
            students = self.mgr.data.get("students") or []
            total = len(students)

            self.cmb_task.Items.Clear()
            sel_i = 0
            for idx, t in enumerate(tasks):
                d_cnt = sum(1 for st in students if (t.get("states") or {}).get(st) == "done")
                self.cmb_task.Items.Add(f"[{t.get('created', '')}] {t.get('title', '')}  ({d_cnt}/{total})")
                if t["id"] == cur["id"]:
                    sel_i = idx
            if self.cmb_task.Items.Count > 0:
                self.cmb_task.SelectedIndex = sel_i
        finally:
            self._updating_cmb = False

        self.update_tv_btn()
        self._refresh_grid()

    def _refresh_grid(self):
        if self.grid_panel is None or self.grid_panel.IsDisposed:
            return
        import System.Drawing as SD
        import System.Windows.Forms as WF

        cur = self.mgr.current_task()
        students = self.mgr.data.get("students") or []
        states = cur.get("states") or {}
        total = len(students)
        done_cnt = sum(1 for st in students if states.get(st) == "done")
        check_cnt = sum(1 for st in students if states.get(st) == "check")
        pct = int(round(done_cnt * 100.0 / total)) if total > 0 else 0

        if total > 0 and done_cnt == total:
            self.lbl_prog.Text = f"🎉 전원 완료! {done_cnt} / {total}명 (100%)"
            self.lbl_prog.ForeColor = SD.Color.FromArgb(5, 150, 105)
        else:
            extra = f"  · 보충/확인 {check_cnt}명" if check_cnt else ""
            self.lbl_prog.Text = f"완료 {done_cnt} / {total}명 ({pct}%)  · 미제출 {total - done_cnt}명{extra}"
            self.lbl_prog.ForeColor = SD.Color.FromArgb(15, 23, 42)

        self.pb_fill.Width = int(round(self.pb_bg.Width * pct / 100.0))

        missing = [f"{i+1}.{nm}" for i, nm in enumerate(students) if states.get(nm) != "done"]
        if not students:
            self.lbl_missing.Text = "👥 [명단 편집]을 눌러 우리 반 학생 명단을 먼저 넣어주세요!"
            self.lbl_missing.ForeColor = SD.Color.FromArgb(79, 70, 229)
        elif not missing:
            self.lbl_missing.Text = "🎉 미제출 학생 없음 — 우리 반 전원 제출 완료!"
            self.lbl_missing.ForeColor = SD.Color.FromArgb(5, 150, 105)
        else:
            self.lbl_missing.Text = f"미제출 ({len(missing)}명): " + ", ".join(missing)
            self.lbl_missing.ForeColor = SD.Color.FromArgb(220, 38, 38)

        self.grid_panel.SuspendLayout()
        self.grid_panel.Controls.Clear()

        if not students:
            lb = WF.Label()
            lb.Text = "아직 등록된 학생 명단이 없습니다.\n우측 상단 [👥 명단 편집]을 눌러 이름을 입력하거나\n뽑기·노션 명부를 불러오세요!"
            lb.Font = SD.Font("맑은 고딕", 10.5)
            lb.ForeColor = SD.Color.FromArgb(100, 116, 139)
            lb.TextAlign = SD.ContentAlignment.MiddleCenter
            lb.Dock = WF.DockStyle.Fill
            self.grid_panel.Controls.Add(lb)
            self.grid_panel.ResumeLayout()
            return

        pw = max(480, self.grid_panel.ClientSize.Width - 34)
        cols = 5 if pw >= 620 else 4
        gap = 8
        cw = max(100, (pw - gap * (cols - 1)) // cols)
        ch = 54

        for idx, name in enumerate(students):
            r = idx // cols
            c = idx % cols
            st_val = states.get(name, "")
            btn = WF.Button()
            btn.FlatStyle = WF.FlatStyle.Flat
            btn.FlatAppearance.BorderSize = 1
            btn.Location = SD.Point(12 + c * (cw + gap), 10 + r * (ch + gap))
            btn.Size = SD.Size(cw, ch)
            btn.Font = SD.Font("맑은 고딕", 9.8, SD.FontStyle.Bold)
            btn.Cursor = WF.Cursors.Hand
            btn.TabStop = False

            if st_val == "done":
                btn.Text = f"✓ {idx + 1}. {name}"
                btn.BackColor = SD.Color.FromArgb(16, 185, 129)
                btn.ForeColor = SD.Color.White
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(5, 150, 105)
            elif st_val == "check":
                btn.Text = f"★ {idx + 1}. {name}"
                btn.BackColor = SD.Color.FromArgb(254, 243, 199)
                btn.ForeColor = SD.Color.FromArgb(180, 83, 9)
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(245, 158, 11)
            else:
                btn.Text = f"{idx + 1}. {name}"
                btn.BackColor = SD.Color.White
                btn.ForeColor = SD.Color.FromArgb(30, 41, 59)
                btn.FlatAppearance.BorderColor = SD.Color.FromArgb(203, 213, 225)

            def _mk_mouse(st_name):
                def _fn(s, e):
                    if e.Button == WF.MouseButtons.Right:
                        self.mgr.toggle_student(st_name, right_click=True)
                    elif e.Button == WF.MouseButtons.Left:
                        self.mgr.toggle_student(st_name, right_click=False)
                return _fn

            btn.MouseUp += self._keep(_mk_mouse(name))
            self.grid_panel.Controls.Add(btn)

        self.grid_panel.ResumeLayout()


# ═══════════════════════════════════════════════════════════════════════════════
# 3. 매니저 (DoneBoardManager)
# ═══════════════════════════════════════════════════════════════════════════════
class DoneBoardManager:
    """쌤 데스크 메인 앱과 연동되는 '다했어요!' 과제 체크판 매니저."""

    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self.data_path = os.path.join(data_dir, "done_board.json") if data_dir else None
        self.data = self._load()
        self.ui_form = DoneBoardForm(self)
        self.tv_form = TvDoneBoardForm(self)

    def _default_data(self):
        today = datetime.date.today().strftime("%m/%d")
        tid = f"t_{uuid.uuid4().hex[:8]}"
        return {
            "students": [],
            "tasks": [{"id": tid, "title": "오늘의 과제 제출", "created": today, "states": {}}],
            "active_task_id": tid,
            "sound_enabled": True,
            "tv_hide_names": False,
        }

    def _load(self):
        if self.data_path and os.path.exists(self.data_path):
            try:
                with open(self.data_path, "r", encoding="utf-8") as f:
                    d = json.load(f)
                if isinstance(d, dict) and d.get("tasks"):
                    d.setdefault("students", [])
                    d.setdefault("sound_enabled", True)
                    d.setdefault("tv_hide_names", False)
                    return d
            except Exception:
                pass
        return self._default_data()

    def save(self):
        if not self.data_path:
            return
        try:
            os.makedirs(os.path.dirname(self.data_path), exist_ok=True)
            tmp = self.data_path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
            os.replace(tmp, self.data_path)
            if self.app and getattr(self.app, "cloud_sync", None):
                self.app.cloud_sync.notify_local_change()
        except Exception:
            pass

    def pull_roster_from_existing(self):
        """기존 '우리 반 학생 뽑기' 또는 '노션 교무수첩' 아동명부에서 학생 명단을 자동으로 가져옵니다."""
        try:
            if self.app and getattr(self.app, "classroom_tools", None):
                st = list((self.app.classroom_tools.data.get("picker") or {}).get("students") or [])
                if st:
                    return st
        except Exception:
            pass
        if self.data_dir:
            ct_p = os.path.join(self.data_dir, "classroom_tools.json")
            if os.path.exists(ct_p):
                try:
                    with open(ct_p, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    st = list((d.get("picker") or {}).get("students") or [])
                    if st:
                        return st
                except Exception:
                    pass
            qn_p = os.path.join(self.data_dir, "quick_note_data", "roster_cache.json")
            if os.path.exists(qn_p):
                try:
                    with open(qn_p, "r", encoding="utf-8") as f:
                        r = json.load(f)
                    if isinstance(r, list):
                        names = [str(x.get("name") or x).strip() for x in r if (x.get("name") if isinstance(x, dict) else x)]
                        if names:
                            return names
                except Exception:
                    pass
        return []

    def sync_default_roster_if_empty(self):
        if not self.data.get("students"):
            pulled = self.pull_roster_from_existing()
            if pulled:
                self.data["students"] = pulled
                self.save()

    def current_task(self):
        tasks = self.data.get("tasks") or []
        if not tasks:
            self.data = self._default_data()
            tasks = self.data["tasks"]
        aid = self.data.get("active_task_id")
        for t in tasks:
            if t.get("id") == aid:
                return t
        self.data["active_task_id"] = tasks[0]["id"]
        return tasks[0]

    def add_task(self, title):
        today = datetime.date.today().strftime("%m/%d")
        tid = f"t_{uuid.uuid4().hex[:8]}"
        self.data.setdefault("tasks", []).insert(0, {
            "id": tid,
            "title": title.strip(),
            "created": today,
            "states": {},
        })
        self.data["active_task_id"] = tid
        self.save()
        self.ui_form.refresh_all()
        self.tv_form.refresh()

    def delete_current_task(self):
        cur = self.current_task()
        tasks = [t for t in (self.data.get("tasks") or []) if t.get("id") != cur["id"]]
        if not tasks:
            return
        self.data["tasks"] = tasks
        self.data["active_task_id"] = tasks[0]["id"]
        self.save()
        self.ui_form.refresh_all()
        self.tv_form.refresh()

    def toggle_student(self, name, right_click=False):
        cur = self.current_task()
        states = cur.setdefault("states", {})
        old = states.get(name, "")
        if right_click:
            states[name] = "" if old == "check" else "check"
        else:
            states[name] = "" if old == "done" else "done"

        self.save()
        students = self.data.get("students") or []
        if not right_click and states[name] == "done" and self.data.get("sound_enabled", True):
            all_done = bool(students) and all(states.get(st) == "done" for st in students)
            _play_check_sound(all_done=all_done)

        self.ui_form.refresh_all()
        self.tv_form.refresh()

    def is_active(self):
        return self.ui_form.is_visible() or self.tv_form.is_visible()

    def toggle(self):
        if self.ui_form.is_visible():
            self.ui_form.hide()
        else:
            self.ui_form.show()
        if self.app and getattr(self.app, "dock", None):
            self.app.dock.redraw_ui()

    def toggle_tv(self):
        if self.tv_form.is_visible():
            self.tv_form.hide()
        else:
            self.sync_default_roster_if_empty()
            self.tv_form.show()
        self.refresh_teacher_tv_btn()

    def refresh_teacher_tv_btn(self):
        self.ui_form.update_tv_btn()

    def hide(self):
        self.ui_form.hide()
        self.tv_form.hide()
