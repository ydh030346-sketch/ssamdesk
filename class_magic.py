# -*- coding: utf-8 -*-
"""
쌤 데스크 — 교실 매직 도구 5종 (class_magic.py)
  Tab 1. 소음 측정기     : winmm.dll 실시간 마이크 데시벨 게이지 · 경고음 · 교실 TV 크게
  Tab 2. 효과음 보드     : 박수·팡파레·딩동댕·땡·드럼롤·종소리·레벨업·집중 차임 8종 (숫자키 1~8)
  Tab 3. 구슬병 · 신호등 : 학급 칭찬 구슬병(목표 달성 팡파레) + 빨/노/초 교실 신호등 + TV 크게
  Tab 4. 유튜브 깔끔재생 : 추천영상·댓글 차단 교실 TV 전용 깔끔 재생기 + 수업 영상 즐겨찾기
  Tab 5. 스포트라이트    : 화면 어둡게 + 마우스 주변 환하게 비추기 + 휠 크기 조절 + 클릭 2배 돋보기
"""

import ctypes
from ctypes import wintypes
import json
import math
import os
import random
import re
import struct
import tempfile
import threading
import time
import wave
import winsound

import clr
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Drawing as SD
import System.Drawing.Drawing2D as SD2D
import System.Windows.Forms as WF

try:
    import webview
except Exception:
    webview = None

from classroom_tools import (
    apply_rounded_corners,
    attach_magnetic_drag,
    c_hex,
    make_flat_button,
    pick_tv_screen,
    PinButton,
)


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 교실 효과음 8종 WAV 합성기 (외부 파일 0개 · 즉시 캐싱 재생)
# ═══════════════════════════════════════════════════════════════════════════════
SFX_LIST = [
    ("clap",     "1. 박수 갈채",    "#10B981"),
    ("fanfare",  "2. 축하 팡파레",  "#F59E0B"),
    ("correct",  "3. 딩동댕 (정답)", "#0EA5E9"),
    ("wrong",    "4. 땡! (오답)",   "#EF4444"),
    ("drumroll", "5. 두구두구 드럼", "#8B5CF6"),
    ("bell",     "6. 시간 종료 벨", "#EC4899"),
    ("levelup",  "7. 성공 · 레벨업", "#14B8A6"),
    ("shh",      "8. 집중 차임",    "#6366F1"),
]


def _synth_sfx_wav(sfx_id):
    wav_path = os.path.join(tempfile.gettempdir(), f"ssaemdesk_sfx_{sfx_id}_v1.wav")
    if os.path.exists(wav_path) and os.path.getsize(wav_path) > 4000:
        return wav_path

    sr = 22050
    two_pi = 2.0 * math.pi
    rng = random.Random(42)

    if sfx_id == "clap":
        dur = 2.4
        n = int(sr * dur)
        buf = [0.0] * n
        # 여러 명이 손뼉 치는 듯한 필터드 노이즈 버스트
        for burst in range(34):
            t0 = burst * 0.062 + rng.uniform(-0.015, 0.015)
            if t0 < 0:
                t0 = 0.0
            i0 = int(t0 * sr)
            blen = int(0.055 * sr)
            amp = rng.uniform(0.18, 0.36) * (1.0 - max(0.0, (t0 - 1.6) / 0.85))
            prev = 0.0
            for k in range(blen):
                idx = i0 + k
                if idx >= n:
                    break
                t = k / float(sr)
                raw = rng.uniform(-1.0, 1.0)
                hp = raw - 0.72 * prev
                prev = raw
                env = math.exp(-t * 58.0)
                buf[idx] += hp * env * amp
    elif sfx_id == "fanfare":
        dur = 2.6
        n = int(sr * dur)
        buf = [0.0] * n
        notes = [
            (0.00, 523.25, 0.22, 0.25),  # C5
            (0.20, 523.25, 0.22, 0.25),  # C5
            (0.40, 523.25, 0.22, 0.25),  # C5
            (0.62, 659.25, 0.35, 0.28),  # E5
            (0.95, 783.99, 0.35, 0.28),  # G5
            (1.28, 1046.50, 1.25, 0.30), # C6
            (1.28, 783.99, 1.25, 0.20),  # G5
            (1.28, 659.25, 1.25, 0.20),  # E5
            (1.28, 523.25, 1.25, 0.18),  # C5
        ]
        for t0, f, d, a in notes:
            i0, i1 = int(t0 * sr), min(n, int((t0 + d) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.012) * math.exp(-t * 1.4)
                sig = (
                    math.sin(two_pi * f * t)
                    + 0.45 * math.sin(two_pi * f * 2 * t)
                    + 0.25 * math.sin(two_pi * f * 3 * t)
                    + 0.12 * math.sin(two_pi * f * 4 * t)
                )
                buf[i] += sig * env * a
    elif sfx_id == "correct":
        dur = 1.6
        n = int(sr * dur)
        buf = [0.0] * n
        for t0, f, d in ((0.00, 523.25, 0.55), (0.18, 659.25, 0.55), (0.36, 783.99, 0.65), (0.56, 1046.50, 1.0)):
            i0, i1 = int(t0 * sr), min(n, int((t0 + d) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.006) * math.exp(-t * 3.0)
                buf[i] += (math.sin(two_pi * f * t) + 0.28 * math.sin(two_pi * f * 2 * t)) * env * 0.28
    elif sfx_id == "wrong":
        dur = 0.95
        n = int(sr * dur)
        buf = [0.0] * n
        for t0, f, d in ((0.00, 185.0, 0.34), (0.36, 145.0, 0.55)):
            i0, i1 = int(t0 * sr), min(n, int((t0 + d) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.01) * math.exp(-t * 2.5)
                sig = (
                    math.sin(two_pi * f * t)
                    + 0.5 * math.sin(two_pi * f * 2 * t)
                    + 0.35 * math.sin(two_pi * f * 3 * t)
                )
                buf[i] += sig * env * 0.26
    elif sfx_id == "drumroll":
        dur = 2.6
        n = int(sr * dur)
        buf = [0.0] * n
        # 점점 빨라지고 커지는 스네어 롤 + 마지막 심벌/탐
        t = 0.0
        while t < 2.22:
            prog = t / 2.22
            amp = 0.08 + 0.34 * (prog ** 1.4)
            i0 = int(t * sr)
            blen = int(0.055 * sr)
            for k in range(blen):
                idx = i0 + k
                if idx >= n:
                    break
                lt = k / float(sr)
                env = math.exp(-lt * 45.0)
                tone = math.sin(two_pi * 195.0 * lt) * 0.55 + rng.uniform(-1.0, 1.0) * 0.45
                buf[idx] += tone * env * amp
            t += 0.072 - 0.032 * prog
        # 마지막 짠! 타격
        i0 = int(2.24 * sr)
        for k in range(min(n - i0, int(0.35 * sr))):
            lt = k / float(sr)
            buf[i0 + k] += (math.sin(two_pi * 130.0 * lt) * 0.6 + rng.uniform(-1.0, 1.0) * 0.4) * math.exp(-lt * 9.0) * 0.55
    elif sfx_id == "bell":
        dur = 1.8
        n = int(sr * dur)
        buf = [0.0] * n
        for t0 in (0.0, 0.32, 0.64):
            i0, i1 = int(t0 * sr), min(n, int((t0 + 1.1) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.005) * math.exp(-t * 3.2)
                sig = math.sin(two_pi * 1318.5 * t) + 0.35 * math.sin(two_pi * 2637.0 * t) * math.exp(-t * 5.0)
                buf[i] += sig * env * 0.25
    elif sfx_id == "levelup":
        dur = 1.7
        n = int(sr * dur)
        buf = [0.0] * n
        freqs = [523.25, 587.33, 659.25, 783.99, 880.0, 1046.5, 1318.5]
        for idx, f in enumerate(freqs):
            t0 = idx * 0.11
            d = 0.85 if idx == len(freqs) - 1 else 0.35
            i0, i1 = int(t0 * sr), min(n, int((t0 + d) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.008) * math.exp(-t * 3.5)
                buf[i] += (math.sin(two_pi * f * t) + 0.2 * math.sin(two_pi * f * 2 * t)) * env * 0.25
    else:  # shh (집중 차임)
        dur = 2.0
        n = int(sr * dur)
        buf = [0.0] * n
        for t0, f in ((0.0, 659.25), (0.45, 523.25)):
            i0, i1 = int(t0 * sr), min(n, int((t0 + 1.4) * sr))
            for i in range(i0, i1):
                t = (i - i0) / float(sr)
                env = min(1.0, t / 0.015) * math.exp(-t * 2.1)
                buf[i] += (math.sin(two_pi * f * t) + 0.18 * math.sin(two_pi * f * 2 * t)) * env * 0.26

    peak = max([abs(x) for x in buf] + [1e-6])
    scale = min(1.0, 0.85 / peak)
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


def play_sfx_async(sfx_id):
    def _run():
        try:
            wp = _synth_sfx_wav(sfx_id)
            winsound.PlaySound(wp, winsound.SND_FILENAME | winsound.SND_ASYNC)
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()


def stop_sfx():
    try:
        winsound.PlaySound(None, winsound.SND_PURGE)
    except Exception:
        pass


# ═══════════════════════════════════════════════════════════════════════════════
# 2. Windows winmm.dll 실시간 마이크 소음 측정기 (외부 패키지 0개)
# ═══════════════════════════════════════════════════════════════════════════════
class _WAVEFORMATEX(ctypes.Structure):
    _fields_ = [
        ("wFormatTag", wintypes.WORD),
        ("nChannels", wintypes.WORD),
        ("nSamplesPerSec", wintypes.DWORD),
        ("nAvgBytesPerSec", wintypes.DWORD),
        ("nBlockAlign", wintypes.WORD),
        ("wBitsPerSample", wintypes.WORD),
        ("cbSize", wintypes.WORD),
    ]


class _WAVEHDR(ctypes.Structure):
    _fields_ = [
        ("lpData", ctypes.c_char_p),
        ("dwBufferLength", wintypes.DWORD),
        ("dwBytesRecorded", wintypes.DWORD),
        ("dwUser", ctypes.c_size_t),
        ("dwFlags", wintypes.DWORD),
        ("dwLoops", wintypes.DWORD),
        ("lpNext", ctypes.c_void_p),
        ("reserved", ctypes.c_size_t),
    ]


class MicLevelMonitor:
    """Windows winmm.dll waveIn API로 외부 패키지 없이 실시간 마이크 음량(0~100)을 측정합니다."""

    def __init__(self, on_level, on_error=None):
        self.on_level = on_level
        self.on_error = on_error
        self._running = False
        self._thread = None

    def start(self):
        if self._running:
            return
        self._running = True
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def stop(self):
        self._running = False

    def _loop(self):
        try:
            winmm = ctypes.windll.winmm
            hwi = ctypes.c_void_p()
            sr = 16000
            fmt = _WAVEFORMATEX(1, 1, sr, sr * 2, 2, 16, 0)
            res = winmm.waveInOpen(ctypes.byref(hwi), 0xFFFFFFFF, ctypes.byref(fmt), 0, 0, 0)
            if res != 0:
                if self.on_error:
                    self.on_error("마이크를 찾을 수 없습니다. PC에 마이크가 연결되어 있는지 확인해 주세요.")
                self._running = False
                return

            buf_samples = 1600  # 100ms
            buf_bytes = buf_samples * 2
            raw_buf = ctypes.create_string_buffer(buf_bytes)
            hdr = _WAVEHDR()
            hdr.lpData = ctypes.cast(raw_buf, ctypes.c_char_p)
            hdr.dwBufferLength = buf_bytes
            hdr.dwFlags = 0

            winmm.waveInPrepareHeader(hwi, ctypes.byref(hdr), ctypes.sizeof(hdr))
            winmm.waveInStart(hwi)
            smooth = 0.0

            try:
                while self._running:
                    hdr.dwFlags &= ~0x00000001  # clear WHDR_DONE
                    hdr.dwBytesRecorded = 0
                    winmm.waveInAddBuffer(hwi, ctypes.byref(hdr), ctypes.sizeof(hdr))
                    waited = 0
                    while self._running and not (hdr.dwFlags & 0x00000001) and waited < 25:
                        time.sleep(0.015)
                        waited += 1
                    if not self._running:
                        break
                    data = raw_buf.raw[:buf_bytes]
                    samples = struct.unpack(f"<{buf_samples}h", data)
                    sq = sum(s * s for s in samples) / float(buf_samples)
                    rms = math.sqrt(sq)
                    # RMS -> 직관적인 0~100 소음 지수
                    db_norm = min(100.0, max(0.0, (math.log10(max(1.0, rms)) - 1.5) / 2.8 * 100.0))
                    smooth = smooth * 0.45 + db_norm * 0.55
                    if self.on_level:
                        self.on_level(int(round(smooth)))
            finally:
                try:
                    winmm.waveInStop(hwi)
                    winmm.waveInReset(hwi)
                    winmm.waveInUnprepareHeader(hwi, ctypes.byref(hdr), ctypes.sizeof(hdr))
                    winmm.waveInClose(hwi)
                except Exception:
                    pass
        except Exception as ex:
            if self.on_error:
                self.on_error(f"마이크 오류: {ex}")
        finally:
            self._running = False


# ═══════════════════════════════════════════════════════════════════════════════
# 3. 유튜브 URL 파서 & 깔끔 재생기 HTML 생성
# ═══════════════════════════════════════════════════════════════════════════════
def extract_youtube_id(url_or_id):
    s = (url_or_id or "").strip()
    if not s:
        return ""
    if re.fullmatch(r"[A-Za-z0-9_-]{11}", s):
        return s
    pats = [
        r"(?:v=|/v/|/embed/|youtu\.be/|/shorts/|/live/)([A-Za-z0-9_-]{11})",
    ]
    for p in pats:
        m = re.search(p, s)
        if m:
            return m.group(1)
    return ""


CLEAN_YT_INJECT_JS = r"""
(() => {
  if (document.getElementById('ssaemdesk-clean-yt-css')) return;
  const style = document.createElement('style');
  style.id = 'ssaemdesk-clean-yt-css';
  style.textContent = `
    html, body { background: #000 !important; overflow: hidden !important; margin: 0 !important; padding: 0 !important; }
    #masthead-container, #secondary, #below, #comments, #related, ytd-mini-guide-renderer,
    tp-yt-app-drawer, .ytp-ce-element, .ytp-endscreen-content, .ytp-pause-overlay,
    ytd-merch-shelf-renderer, #chat-container { display: none !important; }
    ytd-app, #page-manager, ytd-watch-flexy, #columns, #primary, #primary-inner, #player,
    #player-container-outer, #player-container-inner, #player-container, #ytd-player,
    #container.ytd-player, .html5-video-player {
      position: fixed !important; inset: 0 !important; width: 100vw !important; height: 100vh !important;
      max-width: 100vw !important; max-height: 100vh !important; margin: 0 !important; padding: 0 !important;
      background: #000 !important; z-index: 9990 !important;
    }
    video.html5-main-video {
      width: 100vw !important; height: 100vh !important; left: 0 !important; top: 0 !important; object-fit: contain !important;
    }
    #ssaemdesk-yt-close {
      position: fixed; top: 12px; right: 16px; z-index: 2147483647;
      background: rgba(15,23,42,0.82); color: #fff; border: 1px solid rgba(255,255,255,0.28);
      border-radius: 8px; padding: 7px 14px; font: bold 13px 'Malgun Gothic', sans-serif;
      cursor: pointer; opacity: 0.18; transition: opacity 0.2s;
    }
    #ssaemdesk-yt-close:hover { opacity: 1; background: #EF4444; }
  `;
  document.head.appendChild(style);
  const btn = document.createElement('button');
  btn.id = 'ssaemdesk-yt-close';
  btn.textContent = '× 닫기';
  btn.onclick = () => window.close();
  document.body.appendChild(btn);
  setTimeout(() => {
    const v = document.querySelector('video');
    if (v && v.paused) { v.play().catch(() => {}); }
  }, 700);
})();
"""


# ═══════════════════════════════════════════════════════════════════════════════
# 4. 수업 설명용 화면 스포트라이트 · 2배 돋보기 오버레이 (SpotlightOverlayForm)
# ═══════════════════════════════════════════════════════════════════════════════
class SpotlightOverlayForm(WF.Form):
    """전체 화면을 어둡게 덮고 마우스 주변만 환하게 비추거나 2배 돋보기로 확대합니다."""

    def __init__(self, initial_zoom=False):
        super().__init__()
        self._zoom2x = bool(initial_zoom)
        self._radius = 150

        vs = WF.SystemInformation.VirtualScreen
        self._vs = vs
        bmp = SD.Bitmap(vs.Width, vs.Height, SD.Imaging.PixelFormat.Format32bppArgb)
        g = SD.Graphics.FromImage(bmp)
        g.CopyFromScreen(vs.Left, vs.Top, 0, 0, vs.Size)
        g.Dispose()
        self._screen_bmp = bmp

        pt = WF.Control.MousePosition
        self._mx = pt.X - vs.Left
        self._my = pt.Y - vs.Top

        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.Location = SD.Point(vs.Left, vs.Top)
        self.Size = SD.Size(vs.Width, vs.Height)
        self.TopMost = True
        self.ShowInTaskbar = False
        self.KeyPreview = True
        self.DoubleBuffered = True
        self.Cursor = WF.Cursors.Cross
        self.Text = "수업 스포트라이트"

        self.Paint += self._on_paint
        self.MouseMove += self._on_move
        self.MouseDown += self._on_down
        self.MouseWheel += self._on_wheel
        self.KeyDown += self._on_key
        self.FormClosed += self._on_closed

    def _on_closed(self, s, e):
        try:
            if self._screen_bmp is not None:
                self._screen_bmp.Dispose()
                self._screen_bmp = None
        except Exception:
            pass

    def _on_key(self, s, e):
        if e.KeyCode == WF.Keys.Escape:
            self.Close()
        elif e.KeyCode == WF.Keys.M or e.KeyCode == WF.Keys.Space:
            self._zoom2x = not self._zoom2x
            self.Invalidate()

    def _on_move(self, s, e):
        self._mx, self._my = e.X, e.Y
        self.Invalidate()

    def _on_down(self, s, e):
        if e.Button == WF.MouseButtons.Right:
            self.Close()
        elif e.Button == WF.MouseButtons.Left:
            self._zoom2x = not self._zoom2x
            self.Invalidate()

    def _on_wheel(self, s, e):
        self._radius = max(70, min(380, self._radius + (22 if e.Delta > 0 else -22)))
        self.Invalidate()

    def _on_paint(self, s, e):
        g = e.Graphics
        if self._screen_bmp is None:
            return
        g.DrawImage(self._screen_bmp, 0, 0)
        dim = SD.SolidBrush(SD.Color.FromArgb(172, 10, 15, 30))
        g.FillRectangle(dim, 0, 0, self.Width, self.Height)
        dim.Dispose()

        r = self._radius
        cx, cy = self._mx, self._my
        path = SD2D.GraphicsPath()
        path.AddEllipse(cx - r, cy - r, r * 2, r * 2)
        old_clip = g.Clip
        g.SetClip(path)
        if self._zoom2x:
            g.InterpolationMode = SD2D.InterpolationMode.HighQualityBicubic
            src_r = max(10, r // 2)
            src_rect = SD.Rectangle(cx - src_r, cy - src_r, src_r * 2, src_r * 2)
            dst_rect = SD.Rectangle(cx - r, cy - r, r * 2, r * 2)
            g.DrawImage(self._screen_bmp, dst_rect, src_rect, SD.GraphicsUnit.Pixel)
        else:
            src_rect = SD.Rectangle(cx - r, cy - r, r * 2, r * 2)
            g.DrawImage(self._screen_bmp, src_rect, src_rect, SD.GraphicsUnit.Pixel)
        g.Clip = old_clip

        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        pen = SD.Pen(c_hex("#FACC15" if self._zoom2x else "#38BDF8"), 3.5)
        g.DrawEllipse(pen, cx - r, cy - r, r * 2, r * 2)
        pen.Dispose()
        path.Dispose()

        # 상단 안내 띠 (주 모니터 중앙)
        pri = WF.Screen.PrimaryScreen.Bounds
        bx = pri.Left - self._vs.Left + (pri.Width - 460) // 2
        by = pri.Top - self._vs.Top + 16
        bg_b = SD.SolidBrush(SD.Color.FromArgb(215, 15, 23, 42))
        g.FillRectangle(bg_b, bx, by, 460, 34)
        bg_b.Dispose()
        mode_txt = "2배 돋보기 ON" if self._zoom2x else "스포트라이트"
        tf = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
        tb = SD.SolidBrush(SD.Color.White)
        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center
        g.DrawString(f"[{mode_txt}]  좌클릭: 2배 돋보기 · 휠: 크기 조절 · 우클릭/ESC: 종료",
                     tf, tb, SD.RectangleF(bx, by, 460, 34), sf)
        tf.Dispose()
        tb.Dispose()
        sf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 5. 교실 TV 크게 띄우기 공용 창 (소음 측정기 / 구슬병 / 신호등)
# ═══════════════════════════════════════════════════════════════════════════════
class MagicTvForm(WF.Form):
    def __init__(self, mode, get_state_fn):
        super().__init__()
        self._mode = mode  # "noise" | "jar" | "light"
        self._get_state = get_state_fn
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.TopMost = True
        self.DoubleBuffered = True
        self.KeyPreview = True
        self.BackColor = c_hex("#0F172A")

        scr, _, _ = pick_tv_screen()
        self.Bounds = scr.Bounds
        self.Paint += self._on_paint
        self.KeyDown += lambda s, e: self.Close() if e.KeyCode == WF.Keys.Escape else None
        self.DoubleClick += lambda s, e: self.Close()

        btn_x = make_flat_button("× 닫기 (ESC)", "#1E293B", "#E2E8F0", (112, 34), 9.5, True, "#475569")
        btn_x.Location = SD.Point(self.Width - 132, 18)
        btn_x.Click += lambda s, e: self.Close()
        self.Controls.Add(btn_x)

    def refresh_view(self):
        if not self.IsDisposed:
            self.Invalidate()

    def _on_paint(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        g.TextRenderingHint = SD.Text.TextRenderingHint.ClearTypeGridFit
        w, h = self.Width, self.Height
        st = self._get_state()

        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center

        if self._mode == "noise":
            lv = st.get("noise_level", 0)
            th = st.get("noise_thresh", 65)
            if lv >= th:
                col, status_txt = "#EF4444", "너무 시끄러워요! 조용히 해 주세요"
            elif lv >= int(th * 0.72):
                col, status_txt = "#F59E0B", "목소리가 조금 커지고 있어요"
            else:
                col, status_txt = "#10B981", "아주 조용하고 멋져요!"

            # 큰 원형 게이지
            rad = min(w, h) // 4
            cx, cy = w // 2, h // 2 - 40
            p_bg = SD.Pen(c_hex("#1E293B"), 28)
            g.DrawEllipse(p_bg, cx - rad, cy - rad, rad * 2, rad * 2)
            p_bg.Dispose()
            p_fg = SD.Pen(c_hex(col), 28)
            p_fg.StartCap = SD2D.LineCap.Round
            p_fg.EndCap = SD2D.LineCap.Round
            g.DrawArc(p_fg, cx - rad, cy - rad, rad * 2, rad * 2, -90, int(360 * min(100, lv) / 100.0))
            p_fg.Dispose()

            f1 = SD.Font("Malgun Gothic", max(44, h // 10), SD.FontStyle.Bold)
            b1 = SD.SolidBrush(c_hex(col))
            g.DrawString(f"{lv}", f1, b1, SD.RectangleF(cx - rad, cy - rad, rad * 2, rad * 2), sf)
            f1.Dispose()
            b1.Dispose()

            f2 = SD.Font("Malgun Gothic", max(26, h // 22), SD.FontStyle.Bold)
            b2 = SD.SolidBrush(SD.Color.White)
            g.DrawString(status_txt, f2, b2, SD.RectangleF(40, cy + rad + 36, w - 80, 90), sf)
            f2.Dispose()
            b2.Dispose()

        elif self._mode == "jar":
            cnt = st.get("jar_count", 0)
            goal = max(1, st.get("jar_goal", 30))
            title = st.get("jar_title", "우리 반 칭찬 구슬병")
            f_t = SD.Font("Malgun Gothic", max(28, h // 20), SD.FontStyle.Bold)
            b_w = SD.SolidBrush(SD.Color.White)
            g.DrawString(f"{title}   ({cnt} / {goal})", f_t, b_w, SD.RectangleF(40, 24, w - 80, 72), sf)
            f_t.Dispose()
            b_w.Dispose()

            # 유리병 그리기
            jw = min(560, int(w * 0.42))
            jh = int(h * 0.68)
            jx = (w - jw) // 2
            jy = 115
            p_jar = SD.Pen(c_hex("#94A3B8"), 6)
            g.DrawRectangle(p_jar, jx, jy, jw, jh)
            p_jar.Dispose()

            cols = max(5, int(math.ceil(math.sqrt(goal))))
            rows = max(4, int(math.ceil(goal / float(cols))))
            cell = min((jw - 24) // cols, (jh - 24) // rows)
            palette = ["#FACC15", "#38BDF8", "#34D399", "#F472B6", "#A78BFA", "#FB923C"]
            for i in range(min(cnt, goal)):
                r_idx = i // cols
                c_idx = i % cols
                mx = jx + 12 + c_idx * cell + (jw - 24 - cols * cell) // 2
                my = jy + jh - 12 - (r_idx + 1) * cell
                br = SD.SolidBrush(c_hex(palette[i % len(palette)]))
                g.FillEllipse(br, mx + 3, my + 3, cell - 6, cell - 6)
                br.Dispose()
                hi = SD.SolidBrush(SD.Color.FromArgb(120, 255, 255, 255))
                g.FillEllipse(hi, mx + cell // 4, my + cell // 5, max(4, cell // 4), max(4, cell // 4))
                hi.Dispose()

        else:  # traffic light
            cur = st.get("light", "green")
            msg_map = {
                "red":    ("#EF4444", "멈춤 · 조용히 집중하세요"),
                "yellow": ("#FACC15", "정리 · 속삭이며 준비해요"),
                "green":  ("#22C55E", "자유롭게 활동하세요!"),
            }
            col, default_msg = msg_map.get(cur, msg_map["green"])
            msg = (st.get("light_msg") or "").strip() or default_msg

            # 3구 신호등 박스
            bw = min(260, w // 4)
            bh = int(h * 0.68)
            bx = (w - bw) // 2
            by = 48
            br_box = SD.SolidBrush(c_hex("#1E293B"))
            g.FillRectangle(br_box, bx, by, bw, bh)
            br_box.Dispose()

            r_d = min(bw - 44, (bh - 56) // 3)
            for idx, (lk, lc) in enumerate((("red", "#EF4444"), ("yellow", "#FACC15"), ("green", "#22C55E"))):
                ly = by + 18 + idx * (r_d + 12)
                lx = bx + (bw - r_d) // 2
                active = (lk == cur)
                br = SD.SolidBrush(c_hex(lc) if active else c_hex("#334155"))
                g.FillEllipse(br, lx, ly, r_d, r_d)
                br.Dispose()

            f_m = SD.Font("Malgun Gothic", max(32, h // 18), SD.FontStyle.Bold)
            b_m = SD.SolidBrush(c_hex(col))
            g.DrawString(msg, f_m, b_m, SD.RectangleF(40, by + bh + 20, w - 80, 90), sf)
            f_m.Dispose()
            b_m.Dispose()

        sf.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 6. 메인 창 (ClassMagicForm)
# ═══════════════════════════════════════════════════════════════════════════════
class ClassMagicForm(WF.Form):
    def __init__(self, manager):
        super().__init__()
        self.manager = manager
        self.app = manager.app
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.KeyPreview = True
        self.Size = SD.Size(640, 560)

        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 95, wa.Top + 90)

        self._noise_level = 0
        self._noise_last_warn = 0.0
        self._mic = None
        self._tv_form = None

        self._build_ui()
        self.Paint += self._on_form_paint
        self.KeyDown += self._on_form_key
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _get_live_state(self):
        d = self.manager.data
        return {
            "noise_level": self._noise_level,
            "noise_thresh": int(d.get("noise_thresh", 68)),
            "jar_count": int(d.get("jar_count", 0)),
            "jar_goal": int(d.get("jar_goal", 30)),
            "jar_title": d.get("jar_title", "우리 반 칭찬 구슬병"),
            "light": d.get("light", "green"),
            "light_msg": d.get("light_msg", ""),
        }

    def _build_ui(self):
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 44)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#F5F3FF")

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "교실 매직 도구 5종 (소음 · 효과음 · 구슬병/신호등 · 유튜브 · 스포트라이트)"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 9.6, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#4C1D95")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 12)
        self.hdr.Controls.Add(self.lbl_title)

        self.btn_pin = PinButton(pinned=True, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#F5F3FF"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 8)
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#F5F3FF", "#6D28D9", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 8)
        self.btn_close.Click += lambda s, e: self._hide_safely()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))
        self.Controls.Add(self.hdr)

        # 5개 탭 바
        self.tab_bar = WF.Panel()
        self.tab_bar.Location = SD.Point(14, 52)
        self.tab_bar.Size = SD.Size(self.Width - 28, 34)
        self.tab_bar.BackColor = c_hex("#F1F5F9")

        self._tab_btns = {}
        self._tab_panels = {}
        self._cur_tab = "noise"
        specs = [
            ("noise", "소음 측정기"),
            ("sfx",   "효과음 보드"),
            ("jar",   "구슬병 · 신호등"),
            ("yt",    "유튜브 깔끔재생"),
            ("spot",  "스포트라이트"),
        ]
        tw = (self.tab_bar.Width - 18) // 5
        for idx, (k, title) in enumerate(specs):
            b = make_flat_button(title, "#7C3AED" if idx == 0 else "#F1F5F9",
                                 "#FFFFFF" if idx == 0 else "#475569", (tw, 28), 8.6, idx == 0)
            b.Location = SD.Point(3 + idx * (tw + 3), 3)
            b.Click += (lambda key: (lambda s, e: self._switch_tab(key)))(k)
            self.tab_bar.Controls.Add(b)
            self._tab_btns[k] = b

            pnl = WF.Panel()
            pnl.Location = SD.Point(14, 94)
            pnl.Size = SD.Size(self.Width - 28, self.Height - 110)
            pnl.BackColor = c_hex("#FFFFFF")
            pnl.Visible = (idx == 0)
            self.Controls.Add(pnl)
            self._tab_panels[k] = pnl

        self.Controls.Add(self.tab_bar)

        self._build_noise_tab(self._tab_panels["noise"])
        self._build_sfx_tab(self._tab_panels["sfx"])
        self._build_jar_tab(self._tab_panels["jar"])
        self._build_yt_tab(self._tab_panels["yt"])
        self._build_spot_tab(self._tab_panels["spot"])

    def _hide_safely(self):
        self._stop_mic()
        self.Hide()

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#DDD6FE"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _switch_tab(self, key):
        self._cur_tab = key
        for k, b in self._tab_btns.items():
            act = (k == key)
            b.BackColor = c_hex("#7C3AED" if act else "#F1F5F9")
            b.ForeColor = c_hex("#FFFFFF" if act else "#475569")
            b.Font = SD.Font("Malgun Gothic", 8.6, SD.FontStyle.Bold if act else SD.FontStyle.Regular)
            self._tab_panels[k].Visible = act

    def _on_form_key(self, s, e):
        if self._cur_tab == "sfx":
            code = int(e.KeyCode)
            if 49 <= code <= 56:  # Keys D1..D8
                idx = code - 49
                play_sfx_async(SFX_LIST[idx][0])

    def _open_tv_window(self, mode):
        try:
            if self._tv_form is not None and not self._tv_form.IsDisposed:
                self._tv_form.Close()
        except Exception:
            pass
        self._tv_form = MagicTvForm(mode, self._get_live_state)
        self._tv_form.Show()

    # ── TAB 1: 교실 소음 측정기 ────────────────────────────────────────────────
    def _build_noise_tab(self, pnl):
        self.pic_noise = WF.PictureBox()
        self.pic_noise.Location = SD.Point(0, 6)
        self.pic_noise.Size = SD.Size(612, 260)
        self.pic_noise.BackColor = c_hex("#0F172A")
        self.pic_noise.Paint += self._paint_noise
        pnl.Controls.Add(self.pic_noise)

        self.lbl_noise_msg = WF.Label()
        self.lbl_noise_msg.Text = "[측정 시작]을 누르면 PC 마이크로 교실 소음을 실시간 측정합니다."
        self.lbl_noise_msg.Font = SD.Font("Malgun Gothic", 8.8)
        self.lbl_noise_msg.ForeColor = c_hex("#475569")
        self.lbl_noise_msg.Location = SD.Point(0, 276)
        self.lbl_noise_msg.Size = SD.Size(612, 22)
        pnl.Controls.Add(self.lbl_noise_msg)

        lbl_th = WF.Label()
        lbl_th.Text = "경고 기준:"
        lbl_th.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
        lbl_th.Location = SD.Point(0, 310)
        lbl_th.AutoSize = True
        pnl.Controls.Add(lbl_th)

        self.cmb_noise_th = WF.ComboBox()
        self.cmb_noise_th.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_noise_th.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_noise_th.Location = SD.Point(76, 307)
        self.cmb_noise_th.Size = SD.Size(150, 24)
        for it in ("조용한 자습 (55)", "보통 수업 (68)", "활발한 모둠 (80)"):
            self.cmb_noise_th.Items.Add(it)
        cur_th = int(self.manager.data.get("noise_thresh", 68))
        self.cmb_noise_th.SelectedIndex = 0 if cur_th <= 58 else (2 if cur_th >= 76 else 1)
        self.cmb_noise_th.SelectedIndexChanged += self._on_noise_th_chg
        pnl.Controls.Add(self.cmb_noise_th)

        self.chk_noise_beep = WF.CheckBox()
        self.chk_noise_beep.Text = "기준 초과 시 집중 차임 울림"
        self.chk_noise_beep.Font = SD.Font("Malgun Gothic", 8.6)
        self.chk_noise_beep.Location = SD.Point(242, 310)
        self.chk_noise_beep.AutoSize = True
        self.chk_noise_beep.Checked = True
        pnl.Controls.Add(self.chk_noise_beep)

        self.btn_noise_toggle = make_flat_button("마이크 측정 시작", "#7C3AED", "#FFFFFF", (296, 42), 10.2, True)
        self.btn_noise_toggle.Location = SD.Point(0, 356)
        self.btn_noise_toggle.Click += self._toggle_mic
        pnl.Controls.Add(self.btn_noise_toggle)

        btn_tv = make_flat_button("교실 TV에 크게 띄우기", "#0EA5E9", "#FFFFFF", (304, 42), 10.2, True)
        btn_tv.Location = SD.Point(308, 356)
        btn_tv.Click += lambda s, e: self._open_tv_window("noise")
        pnl.Controls.Add(btn_tv)

    def _on_noise_th_chg(self, s, e):
        vals = (55, 68, 80)
        self.manager.data["noise_thresh"] = vals[max(0, self.cmb_noise_th.SelectedIndex)]
        self.manager.save()
        self.pic_noise.Invalidate()

    def _toggle_mic(self, s, e):
        if self._mic is not None and self._mic._running:
            self._stop_mic()
        else:
            self._mic = MicLevelMonitor(on_level=self._on_mic_level, on_error=self._on_mic_error)
            self._mic.start()
            self.btn_noise_toggle.Text = "측정 중지"
            self.btn_noise_toggle.BackColor = c_hex("#EF4444")
            self.lbl_noise_msg.Text = "실시간 측정 중... (교실 소리가 커지면 색상이 변합니다)"

    def _stop_mic(self):
        if self._mic is not None:
            self._mic.stop()
            self._mic = None
        if hasattr(self, "btn_noise_toggle") and not self.btn_noise_toggle.IsDisposed:
            self.btn_noise_toggle.Text = "마이크 측정 시작"
            self.btn_noise_toggle.BackColor = c_hex("#7C3AED")

    def _on_mic_level(self, lv):
        self._noise_level = lv
        th = int(self.manager.data.get("noise_thresh", 68))
        if lv >= th and self.chk_noise_beep.Checked and (time.time() - self._noise_last_warn > 5.0):
            self._noise_last_warn = time.time()
            play_sfx_async("shh")

        def _u():
            if not self.IsDisposed and self.pic_noise is not None:
                self.pic_noise.Invalidate()
            if self._tv_form is not None and not self._tv_form.IsDisposed:
                self._tv_form.refresh_view()

        self.app.dock.ui(_u)

    def _on_mic_error(self, msg):
        def _u():
            self._stop_mic()
            self.lbl_noise_msg.Text = msg
        self.app.dock.ui(_u)

    def _paint_noise(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        w, h = self.pic_noise.Width, self.pic_noise.Height
        lv = self._noise_level
        th = int(self.manager.data.get("noise_thresh", 68))
        col = "#EF4444" if lv >= th else ("#F59E0B" if lv >= int(th * 0.72) else "#10B981")
        st_txt = "너무 시끄러워요!" if lv >= th else ("조금 커지고 있어요" if lv >= int(th * 0.72) else "조용하고 좋아요")

        cx, cy, r = 135, h // 2, 84
        p0 = SD.Pen(c_hex("#1E293B"), 16)
        g.DrawEllipse(p0, cx - r, cy - r, r * 2, r * 2)
        p0.Dispose()
        p1 = SD.Pen(c_hex(col), 16)
        g.DrawArc(p1, cx - r, cy - r, r * 2, r * 2, -90, int(360 * min(100, lv) / 100.0))
        p1.Dispose()

        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        sf.LineAlignment = SD.StringAlignment.Center
        f1 = SD.Font("Malgun Gothic", 28, SD.FontStyle.Bold)
        b1 = SD.SolidBrush(c_hex(col))
        g.DrawString(str(lv), f1, b1, SD.RectangleF(cx - r, cy - r, r * 2, r * 2), sf)
        f1.Dispose()
        b1.Dispose()

        f2 = SD.Font("Malgun Gothic", 18, SD.FontStyle.Bold)
        b2 = SD.SolidBrush(SD.Color.White)
        g.DrawString(st_txt, f2, b2, SD.RectangleF(245, 70, 350, 50))
        f2.Dispose()
        b2.Dispose()

        # 막대 바 + 기준선
        bx, by, bw, bh = 250, 145, 330, 26
        br_bg = SD.SolidBrush(c_hex("#1E293B"))
        g.FillRectangle(br_bg, bx, by, bw, bh)
        br_bg.Dispose()
        br_fg = SD.SolidBrush(c_hex(col))
        g.FillRectangle(br_fg, bx, by, int(bw * min(100, lv) / 100.0), bh)
        br_fg.Dispose()
        tx = bx + int(bw * th / 100.0)
        pt = SD.Pen(SD.Color.White, 2.5)
        g.DrawLine(pt, tx, by - 6, tx, by + bh + 6)
        pt.Dispose()
        sf.Dispose()

    # ── TAB 2: 교실 효과음 사운드보드 ──────────────────────────────────────────
    def _build_sfx_tab(self, pnl):
        lbl = WF.Label()
        lbl.Text = "버튼을 클릭하거나 키보드 숫자키 [1~8]을 누르면 즉시 교실 스피커로 재생됩니다!"
        lbl.Font = SD.Font("Malgun Gothic", 8.8)
        lbl.ForeColor = c_hex("#475569")
        lbl.Location = SD.Point(0, 4)
        lbl.Size = SD.Size(612, 22)
        pnl.Controls.Add(lbl)

        for idx, (sid, title, col) in enumerate(SFX_LIST):
            r = idx // 2
            c = idx % 2
            b = make_flat_button(title, col, "#FFFFFF", (298, 72), 12.0, True)
            b.Location = SD.Point(c * 314, 34 + r * 84)
            b.Click += (lambda k: (lambda s, e: play_sfx_async(k)))(sid)
            pnl.Controls.Add(b)

        btn_stop = make_flat_button("재생 중인 효과음 즉시 멈추기", "#F1F5F9", "#334155", (612, 36), 9.4, True, "#CBD5E1")
        btn_stop.Location = SD.Point(0, 376)
        btn_stop.Click += lambda s, e: stop_sfx()
        pnl.Controls.Add(btn_stop)

    # ── TAB 3: 학급 칭찬 구슬병 · 교실 신호등 ──────────────────────────────────
    def _build_jar_tab(self, pnl):
        # 좌측: 칭찬 구슬병
        self.pic_jar = WF.PictureBox()
        self.pic_jar.Location = SD.Point(0, 4)
        self.pic_jar.Size = SD.Size(310, 290)
        self.pic_jar.BackColor = c_hex("#0F172A")
        self.pic_jar.Paint += self._paint_jar_mini
        pnl.Controls.Add(self.pic_jar)

        b_p1 = make_flat_button("+1 구슬", "#10B981", "#FFFFFF", (98, 34), 9.2, True)
        b_p1.Location = SD.Point(0, 302)
        b_p1.Click += lambda s, e: self._add_marble(1)
        pnl.Controls.Add(b_p1)

        b_p5 = make_flat_button("+5 보너스", "#0EA5E9", "#FFFFFF", (102, 34), 9.2, True)
        b_p5.Location = SD.Point(104, 302)
        b_p5.Click += lambda s, e: self._add_marble(5)
        pnl.Controls.Add(b_p5)

        b_m1 = make_flat_button("-1", "#F1F5F9", "#475569", (44, 34), 9.0, True, "#CBD5E1")
        b_m1.Location = SD.Point(212, 302)
        b_m1.Click += lambda s, e: self._add_marble(-1)
        pnl.Controls.Add(b_m1)

        b_rst = make_flat_button("비움", "#FEF2F2", "#DC2626", (48, 34), 8.6, True, "#FECACA")
        b_rst.Location = SD.Point(262, 302)
        b_rst.Click += lambda s, e: self._set_marble(0)
        pnl.Controls.Add(b_rst)

        b_jar_tv = make_flat_button("구슬병 TV에 크게 띄우기", "#7C3AED", "#FFFFFF", (310, 38), 9.6, True)
        b_jar_tv.Location = SD.Point(0, 346)
        b_jar_tv.Click += lambda s, e: self._open_tv_window("jar")
        pnl.Controls.Add(b_jar_tv)

        # 우측: 교실 신호등
        lbl_l = WF.Label()
        lbl_l.Text = "교실 활동 신호등 (원클릭 전환)"
        lbl_l.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
        lbl_l.ForeColor = c_hex("#0F172A")
        lbl_l.Location = SD.Point(330, 6)
        lbl_l.Size = SD.Size(280, 22)
        pnl.Controls.Add(lbl_l)

        for idx, (lk, ltxt, lcol) in enumerate((
            ("red",    "빨강 · 멈춤 / 조용히 집중", "#EF4444"),
            ("yellow", "노랑 · 정리 / 속삭이며 준비", "#D97706"),
            ("green",  "초록 · 자유롭게 활동해요",   "#10B981"),
        )):
            bl = make_flat_button(ltxt, lcol, "#FFFFFF", (280, 66), 10.5, True)
            bl.Location = SD.Point(330, 36 + idx * 78)
            bl.Click += (lambda k: (lambda s, e: self._set_light(k)))(lk)
            pnl.Controls.Add(bl)

        self.txt_light_msg = WF.TextBox()
        self.txt_light_msg.Font = SD.Font("Malgun Gothic", 9.0)
        self.txt_light_msg.Location = SD.Point(330, 278)
        self.txt_light_msg.Size = SD.Size(280, 24)
        self.txt_light_msg.Text = self.manager.data.get("light_msg", "")
        pnl.Controls.Add(self.txt_light_msg)

        lbl_lm = WF.Label()
        lbl_lm.Text = "↑ 비워두면 신호등 기본 안내 문구 사용"
        lbl_lm.Font = SD.Font("Malgun Gothic", 8.0)
        lbl_lm.ForeColor = c_hex("#64748B")
        lbl_lm.Location = SD.Point(330, 306)
        lbl_lm.Size = SD.Size(280, 18)
        pnl.Controls.Add(lbl_lm)

        b_lt_tv = make_flat_button("신호등 TV에 크게 띄우기", "#0EA5E9", "#FFFFFF", (280, 38), 9.6, True)
        b_lt_tv.Location = SD.Point(330, 346)
        b_lt_tv.Click += lambda s, e: (
            self.manager.data.__setitem__("light_msg", self.txt_light_msg.Text.strip()),
            self.manager.save(),
            self._open_tv_window("light"),
        )
        pnl.Controls.Add(b_lt_tv)

    def _add_marble(self, delta):
        cur = int(self.manager.data.get("jar_count", 0))
        goal = max(1, int(self.manager.data.get("jar_goal", 30)))
        nxt = max(0, min(goal, cur + delta))
        self._set_marble(nxt, reached=(cur < goal and nxt >= goal), added=(delta > 0))

    def _set_marble(self, val, reached=False, added=False):
        self.manager.data["jar_count"] = max(0, int(val))
        self.manager.save()
        if reached:
            play_sfx_async("fanfare")
        elif added:
            play_sfx_async("levelup")
        self.pic_jar.Invalidate()
        if self._tv_form is not None and not self._tv_form.IsDisposed:
            self._tv_form.refresh_view()

    def _set_light(self, key):
        self.manager.data["light"] = key
        self.manager.data["light_msg"] = self.txt_light_msg.Text.strip()
        self.manager.save()
        play_sfx_async("shh" if key == "red" else "correct")
        if self._tv_form is not None and not self._tv_form.IsDisposed:
            self._tv_form.refresh_view()

    def _paint_jar_mini(self, s, e):
        g = e.Graphics
        g.SmoothingMode = SD2D.SmoothingMode.AntiAlias
        w, h = self.pic_jar.Width, self.pic_jar.Height
        cnt = int(self.manager.data.get("jar_count", 0))
        goal = max(1, int(self.manager.data.get("jar_goal", 30)))

        sf = SD.StringFormat()
        sf.Alignment = SD.StringAlignment.Center
        f = SD.Font("Malgun Gothic", 10.5, SD.FontStyle.Bold)
        bw = SD.SolidBrush(SD.Color.White)
        g.DrawString(f"칭찬 구슬병  {cnt} / {goal}", f, bw, SD.RectangleF(0, 8, w, 26), sf)
        f.Dispose()
        bw.Dispose()
        sf.Dispose()

        jx, jy, jw, jh = 40, 42, w - 80, h - 56
        p = SD.Pen(c_hex("#94A3B8"), 3)
        g.DrawRectangle(p, jx, jy, jw, jh)
        p.Dispose()

        cols = 6
        cell = min((jw - 12) // cols, (jh - 12) // 5)
        palette = ["#FACC15", "#38BDF8", "#34D399", "#F472B6", "#A78BFA", "#FB923C"]
        for i in range(min(cnt, goal)):
            r_idx = i // cols
            c_idx = i % cols
            mx = jx + 6 + c_idx * cell
            my = jy + jh - 6 - (r_idx + 1) * cell
            br = SD.SolidBrush(c_hex(palette[i % len(palette)]))
            g.FillEllipse(br, mx + 2, my + 2, cell - 4, cell - 4)
            br.Dispose()

    # ── TAB 4: 유튜브 교실 깔끔 재생기 ─────────────────────────────────────────
    def _build_yt_tab(self, pnl):
        lbl = WF.Label()
        lbl.Text = "유튜브 주소를 붙여넣으면 추천영상·댓글 없이 교실 TV에 깔끔하게 전체화면 재생합니다."
        lbl.Font = SD.Font("Malgun Gothic", 8.6)
        lbl.ForeColor = c_hex("#475569")
        lbl.Location = SD.Point(0, 4)
        lbl.Size = SD.Size(612, 20)
        pnl.Controls.Add(lbl)

        self.txt_yt_url = WF.TextBox()
        self.txt_yt_url.Font = SD.Font("Malgun Gothic", 9.5)
        self.txt_yt_url.Location = SD.Point(0, 32)
        self.txt_yt_url.Size = SD.Size(470, 28)
        pnl.Controls.Add(self.txt_yt_url)

        b_paste = make_flat_button("붙여넣기", "#F1F5F9", "#334155", (134, 28), 8.8, True, "#CBD5E1")
        b_paste.Location = SD.Point(478, 31)
        b_paste.Click += self._yt_paste
        pnl.Controls.Add(b_paste)

        b_play_tv = make_flat_button("교실 TV에 깔끔하게 크게 재생", "#EF4444", "#FFFFFF", (390, 42), 10.2, True)
        b_play_tv.Location = SD.Point(0, 70)
        b_play_tv.Click += lambda s, e: self._yt_play(on_tv=True)
        pnl.Controls.Add(b_play_tv)

        b_play_here = make_flat_button("내 모니터에서 재생", "#0EA5E9", "#FFFFFF", (212, 42), 9.6, True)
        b_play_here.Location = SD.Point(400, 70)
        b_play_here.Click += lambda s, e: self._yt_play(on_tv=False)
        pnl.Controls.Add(b_play_here)

        lbl_fav = WF.Label()
        lbl_fav.Text = "자주 쓰는 수업 영상 즐겨찾기 (더블클릭 시 바로 TV 재생)"
        lbl_fav.Font = SD.Font("Malgun Gothic", 8.8, SD.FontStyle.Bold)
        lbl_fav.ForeColor = c_hex("#334155")
        lbl_fav.Location = SD.Point(0, 128)
        lbl_fav.Size = SD.Size(440, 20)
        pnl.Controls.Add(lbl_fav)

        b_add_fav = make_flat_button("+ 현재 주소 저장", "#ECFDF5", "#047857", (130, 26), 8.4, True, "#A7F3D0")
        b_add_fav.Location = SD.Point(482, 124)
        b_add_fav.Click += self._yt_save_fav
        pnl.Controls.Add(b_add_fav)

        self.lb_yt = WF.ListBox()
        self.lb_yt.Location = SD.Point(0, 156)
        self.lb_yt.Size = SD.Size(612, 200)
        self.lb_yt.Font = SD.Font("Malgun Gothic", 9.2)
        self.lb_yt.BorderStyle = WF.BorderStyle.FixedSingle
        self.lb_yt.DoubleClick += self._yt_play_selected_fav
        pnl.Controls.Add(self.lb_yt)

        b_del_fav = make_flat_button("선택 즐겨찾기 삭제", "#FEF2F2", "#DC2626", (150, 30), 8.6, True, "#FECACA")
        b_del_fav.Location = SD.Point(0, 366)
        b_del_fav.Click += self._yt_del_fav
        pnl.Controls.Add(b_del_fav)

        self.lbl_yt_st = WF.Label()
        self.lbl_yt_st.Text = ""
        self.lbl_yt_st.Font = SD.Font("Malgun Gothic", 8.6)
        self.lbl_yt_st.ForeColor = c_hex("#0369A1")
        self.lbl_yt_st.Location = SD.Point(162, 372)
        self.lbl_yt_st.Size = SD.Size(450, 22)
        pnl.Controls.Add(self.lbl_yt_st)

        self._yt_refresh_list()

    def _yt_paste(self, s, e):
        try:
            if WF.Clipboard.ContainsText():
                self.txt_yt_url.Text = WF.Clipboard.GetText().strip()
        except Exception:
            pass

    def _yt_refresh_list(self):
        self.lb_yt.Items.Clear()
        for it in self.manager.data.get("yt_favs", []):
            self.lb_yt.Items.Add(f"{it.get('title', '수업 영상')}   ({it.get('vid', '')})")

    def _yt_save_fav(self, s, e):
        vid = extract_youtube_id(self.txt_yt_url.Text)
        if not vid:
            self.lbl_yt_st.Text = "유효한 유튜브 링크를 먼저 넣어주세요."
            return
        title = f"수업 영상 {len(self.manager.data.get('yt_favs', [])) + 1}"
        self.manager.data.setdefault("yt_favs", []).append({"title": title, "vid": vid})
        self.manager.save()
        self._yt_refresh_list()
        self.lbl_yt_st.Text = f"✓ 즐겨찾기에 저장했습니다 ({vid})"

    def _yt_del_fav(self, s, e):
        idx = self.lb_yt.SelectedIndex
        favs = self.manager.data.get("yt_favs", [])
        if 0 <= idx < len(favs):
            favs.pop(idx)
            self.manager.save()
            self._yt_refresh_list()

    def _yt_play_selected_fav(self, s, e):
        idx = self.lb_yt.SelectedIndex
        favs = self.manager.data.get("yt_favs", [])
        if 0 <= idx < len(favs):
            self._open_yt_player(favs[idx]["vid"], favs[idx].get("title", "수업 영상"), on_tv=True)

    def _yt_play(self, on_tv=True):
        vid = extract_youtube_id(self.txt_yt_url.Text)
        if not vid:
            self.lbl_yt_st.Text = "올바른 유튜브 주소(youtube.com 또는 youtu.be)를 넣어주세요."
            return
        self._open_yt_player(vid, "교실 깔끔 유튜브", on_tv=on_tv)

    def _open_yt_player(self, vid, title, on_tv=True):
        if webview is None:
            self.lbl_yt_st.Text = "내장 웹뷰를 찾을 수 없습니다."
            return
        scr = pick_tv_screen()[0] if on_tv else WF.Screen.PrimaryScreen
        b = scr.Bounds
        watch_url = f"https://www.youtube.com/watch?v={vid}"
        try:
            win = webview.create_window(
                f"{title} — 쌤 데스크",
                url=watch_url,
                x=b.Left,
                y=b.Top,
                width=b.Width,
                height=b.Height,
                fullscreen=False,
                on_top=True,
                background_color="#000000",
            )

            def _apply_clean():
                for delay in (0.3, 1.0, 2.2):
                    time.sleep(delay)
                    try:
                        win.evaluate_js(CLEAN_YT_INJECT_JS)
                    except Exception:
                        break

            win.events.loaded += lambda: threading.Thread(target=_apply_clean, daemon=True).start()
            self.lbl_yt_st.Text = f"✓ {'교실 TV' if on_tv else '주 모니터'}에 깔끔 재생기를 띄웠습니다!"
        except Exception as ex:
            self.lbl_yt_st.Text = f"재생기 오류: {ex}"

    # ── TAB 5: 화면 스포트라이트 · 2배 돋보기 ──────────────────────────────────
    def _build_spot_tab(self, pnl):
        card = WF.Panel()
        card.Location = SD.Point(0, 12)
        card.Size = SD.Size(612, 220)
        card.BackColor = c_hex("#F8FAFC")

        lbl1 = WF.Label()
        lbl1.Text = "수업 설명용 화면 스포트라이트 · 2배 돋보기"
        lbl1.Font = SD.Font("Malgun Gothic", 12.0, SD.FontStyle.Bold)
        lbl1.ForeColor = c_hex("#0F172A")
        lbl1.Location = SD.Point(20, 20)
        lbl1.Size = SD.Size(570, 28)
        card.Controls.Add(lbl1)

        lbl2 = WF.Label()
        lbl2.Text = (
            "교과서·PDF·학습지를 교실 TV에 띄워 설명할 때 아이들 시선을 한곳에 집중시킵니다.\n\n"
            "  • 마우스 이동 : 동그란 조명 영역이 마우스를 따라다닙니다.\n"
            "  • 마우스 휠   : 조명 원의 크기를 키우거나 줄입니다.\n"
            "  • 마우스 좌클릭 (또는 M / Space) : 2배 돋보기 모드 ON/OFF 전환!\n"
            "  • 우클릭 또는 ESC : 즉시 종료하고 원래 화면으로 돌아갑니다."
        )
        lbl2.Font = SD.Font("Malgun Gothic", 9.2)
        lbl2.ForeColor = c_hex("#334155")
        lbl2.Location = SD.Point(20, 62)
        lbl2.Size = SD.Size(572, 140)
        card.Controls.Add(lbl2)
        pnl.Controls.Add(card)

        b_spot = make_flat_button("스포트라이트 바로 켜기", "#7C3AED", "#FFFFFF", (298, 52), 11.0, True)
        b_spot.Location = SD.Point(0, 256)
        b_spot.Click += lambda s, e: self._launch_spotlight(zoom2x=False)
        pnl.Controls.Add(b_spot)

        b_zoom = make_flat_button("2배 돋보기로 바로 켜기", "#0EA5E9", "#FFFFFF", (302, 52), 11.0, True)
        b_zoom.Location = SD.Point(310, 256)
        b_zoom.Click += lambda s, e: self._launch_spotlight(zoom2x=True)
        pnl.Controls.Add(b_zoom)

    def _launch_spotlight(self, zoom2x=False):
        self.Hide()
        t = WF.Timer()
        t.Interval = 180

        def _go(s, e):
            t.Stop()
            t.Dispose()
            ov = SpotlightOverlayForm(initial_zoom=zoom2x)
            ov.Show()

        t.Tick += _go
        t.Start()


# ═══════════════════════════════════════════════════════════════════════════════
# 7. 매니저 (ClassMagicManager)
# ═══════════════════════════════════════════════════════════════════════════════
class ClassMagicManager:
    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self.data_path = os.path.join(data_dir, "class_magic.json")
        self.data = self._load()
        self.form = None

    def _load(self):
        default = {
            "noise_thresh": 68,
            "jar_count": 0,
            "jar_goal": 30,
            "jar_title": "우리 반 칭찬 구슬병",
            "light": "green",
            "light_msg": "",
            "yt_favs": [],
        }
        try:
            if os.path.isfile(self.data_path):
                with open(self.data_path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    default.update(loaded)
        except Exception:
            pass
        return default

    def save(self):
        if getattr(self.app, "test_mode", False):
            return
        try:
            os.makedirs(self.data_dir, exist_ok=True)
            with open(self.data_path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def toggle(self):
        def _do():
            if self.form is None or self.form.IsDisposed:
                self.form = ClassMagicForm(self)
                self.form.VisibleChanged += lambda s, e: self.app.dock.refresh()
            if self.form.Visible:
                self.form._hide_safely()
            else:
                self.form.Show()
                self.form.BringToFront()
            self.app.dock.refresh()
        self.app.dock.ui(_do)

    def is_active(self):
        return bool(self.form and not self.form.IsDisposed and self.form.Visible)

    def hide(self):
        def _do():
            if self.form and not self.form.IsDisposed and self.form.Visible:
                self.form._hide_safely()
                self.app.dock.refresh()
        self.app.dock.ui(_do)

    def close(self):
        def _do():
            if self.form and not self.form.IsDisposed:
                try:
                    self.form._stop_mic()
                    self.form.Close()
                except Exception:
                    pass
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_do)
