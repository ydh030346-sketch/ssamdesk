# -*- coding: utf-8 -*-
"""QR 코드 생성 — 링크를 넣으면 바로 QR 이미지를 만들어 주는 작은 창."""

import os
import re
import subprocess
import sys
import tkinter as tk
from tkinter import ttk

import qrcode
from PIL import Image, ImageTk

SAVE_SIZE = 1024          # 저장되는 PNG 한 변 길이(px)
PREVIEW_SIZE = 300        # 창에 보이는 미리보기 크기(px)
PIN_SIZE = 240            # 화면에 고정했을 때 처음 크기(px)
BORDER = 4                # QR 테두리 여백(모듈) — 스캐너가 코드를 찾는 데 필요
INK = "#17201C"
PAPER = "#FFFFFF"
MUTED = "#5E6B64"
ACCENT = "#0C6B58"
DANGER = "#A33A2A"
FONT = "맑은 고딕"


def desktop_dir():
    return os.path.join(os.path.expanduser("~"), "Desktop")


def save_dir():
    path = os.path.join(desktop_dir(), "QR 코드")
    os.makedirs(path, exist_ok=True)
    return path


def make_qr(text, target):
    """text를 담은 QR을 한 변 target px 근처 크기의 PIL 이미지로 만든다."""
    qr = qrcode.QRCode(
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        border=BORDER,
    )
    qr.add_data(text)
    qr.make(fit=True)
    modules = qr.modules_count + BORDER * 2
    qr.box_size = max(1, target // modules)
    img = qr.make_image(fill_color=INK, back_color=PAPER)
    img = img.get_image() if hasattr(img, "get_image") else img
    return img.convert("RGB"), qr.modules_count


def safe_name(text):
    base = re.sub(r"^https?://", "", text.strip())
    base = re.sub(r"[^0-9A-Za-z가-힣._-]+", "-", base).strip("-")[:40]
    return "qr-" + (base or "code") + ".png"


class Pin:
    """QR만 담아 화면 맨 위에 떠 있는 작은 창 — 드래그로 이동, 휠로 크기."""

    MIN, MAX, STEP = 110, 900, 1.15

    def __init__(self, app, text):
        self.app = app
        self.text = text
        self.size = PIN_SIZE
        self.alpha = 1.0
        self.photo = None
        self.drag = (0, 0)

        self.win = tk.Toplevel(app.root)
        self.win.overrideredirect(True)      # 제목 표시줄 없이 그림만
        self.win.attributes("-topmost", True)
        self.win.configure(bg=ACCENT)

        self.label = tk.Label(self.win, bd=0, bg=PAPER, cursor="fleur")
        self.label.pack(padx=2, pady=2)      # 2px 테두리로 흰 QR의 경계를 표시

        for widget in (self.win, self.label):
            widget.bind("<Button-1>", self.grab)
            widget.bind("<B1-Motion>", self.move)
            widget.bind("<Double-Button-1>", self.close)
            widget.bind("<MouseWheel>", self.zoom)
            widget.bind("<Control-MouseWheel>", self.fade)
            widget.bind("<Escape>", self.close)

        self.draw()
        self.place()
        app.pins.append(self)

    # --- 그리기 --------------------------------------------------------
    def draw(self):
        image, _ = make_qr(self.text, self.size)
        self.photo = ImageTk.PhotoImage(image)
        self.label.config(image=self.photo)

    def place(self):
        """마우스 옆에, 이미 뜬 핀과 겹치지 않게 계단식으로 놓는다."""
        offset = 22 * (len(self.app.pins) % 6)
        x = self.win.winfo_pointerx() + 24 + offset
        y = self.win.winfo_pointery() + 24 + offset
        self.win.update_idletasks()
        w, h = self.win.winfo_reqwidth(), self.win.winfo_reqheight()
        x = min(x, self.win.winfo_screenwidth() - w - 8)
        y = min(y, self.win.winfo_screenheight() - h - 8)
        self.win.geometry("+%d+%d" % (max(0, x), max(0, y)))

    # --- 조작 ----------------------------------------------------------
    def grab(self, event):
        self.drag = (event.x_root - self.win.winfo_x(),
                     event.y_root - self.win.winfo_y())
        self.win.focus_force()               # 클릭해 두면 Esc로 닫을 수 있다

    def move(self, event):
        self.win.geometry("+%d+%d" % (event.x_root - self.drag[0],
                                      event.y_root - self.drag[1]))

    def zoom(self, event):
        step = self.STEP if event.delta > 0 else 1 / self.STEP
        size = int(max(self.MIN, min(self.MAX, self.size * step)))
        if size != self.size:
            self.size = size
            self.draw()

    def fade(self, event):
        self.alpha = max(0.25, min(1.0, self.alpha + (0.08 if event.delta > 0 else -0.08)))
        self.win.attributes("-alpha", self.alpha)
        return "break"                       # 투명도 조절 중엔 크기를 건드리지 않는다

    def close(self, _event=None):
        if self in self.app.pins:
            self.app.pins.remove(self)
        self.win.destroy()
        self.app.pin_closed()


class App:
    def __init__(self, root):
        self.root = root
        self.image = None          # 저장용 원본
        self.preview = None        # tk가 참조를 붙들어야 해서 보관
        self.saved_path = None
        self.timer = None
        self.pins = []             # 화면에 떠 있는 고정 창들
        self.hidden = False        # 고정 창만 남기고 입력창을 숨긴 상태

        root.title("QR 코드 생성")
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.configure(bg=PAPER)
        root.resizable(False, False)

        wrap = tk.Frame(root, bg=PAPER, padx=22, pady=18)
        wrap.pack(fill="both", expand=True)

        tk.Label(
            wrap, text="링크 또는 텍스트", bg=PAPER, fg=MUTED,
            font=(FONT, 9, "bold"), anchor="w",
        ).pack(fill="x")

        self.entry = tk.Entry(
            wrap, font=("Consolas", 12), bg="#F2F4F0", fg=INK,
            relief="flat", insertbackground=ACCENT,
            highlightthickness=1, highlightbackground="#C3CCC3",
            highlightcolor=ACCENT,
        )
        self.entry.pack(fill="x", ipady=8, pady=(6, 0))
        self.entry.bind("<KeyRelease>", self.schedule)
        self.entry.bind("<Return>", lambda e: self.pin())
        self.entry.bind("<Control-s>", lambda e: self.save())
        self.entry.bind("<Escape>", lambda e: self.on_close())

        stage = tk.Frame(
            wrap, bg=PAPER, highlightthickness=1,
            highlightbackground="#DBE1DA",
            width=PREVIEW_SIZE + 24, height=PREVIEW_SIZE + 24,
        )
        stage.pack(pady=(16, 0))
        stage.pack_propagate(False)
        self.canvas = tk.Label(
            stage, bg=PAPER, fg="#8A938C", font=(FONT, 9),
            text="위에 링크를 붙여넣으면\n여기에 QR이 나옵니다",
        )
        self.canvas.pack(expand=True)

        self.pin_btn = tk.Button(
            wrap, text="화면에 고정  ( 항상 위 )", command=self.pin,
            bg=ACCENT, fg="#FFFFFF", activebackground="#0A5B4A",
            activeforeground="#FFFFFF", font=(FONT, 10, "bold"),
            relief="flat", cursor="hand2", pady=9,
        )
        self.pin_btn.pack(fill="x", pady=(14, 0))

        self.save_btn = tk.Button(
            wrap, text="바탕화면에 저장", command=self.save,
            bg=PAPER, fg=INK, font=(FONT, 10), relief="flat",
            cursor="hand2", pady=8, highlightthickness=1,
            highlightbackground="#C3CCC3",
        )
        self.save_btn.pack(fill="x", pady=(7, 0))

        row = tk.Frame(wrap, bg=PAPER)
        row.pack(fill="x", pady=(7, 0))
        for text, cmd in (("복사", self.copy), ("폴더 열기", self.open_folder)):
            tk.Button(
                row, text=text, command=cmd, bg=PAPER, fg=INK,
                font=(FONT, 9), relief="flat", cursor="hand2", pady=6,
                highlightthickness=1, highlightbackground="#C3CCC3",
            ).pack(side="left", expand=True, fill="x", padx=(0, 6))

        self.status = tk.Label(
            wrap, text="", bg=PAPER, fg=MUTED, font=(FONT, 9),
            wraplength=PREVIEW_SIZE + 24, justify="left", anchor="nw",
            height=2,  # 안내 문구가 길어져도 창 크기가 흔들리지 않게 미리 자리를 잡아 둔다
        )
        self.status.pack(fill="x", pady=(10, 0))

        self.prefill()
        self.center()
        self.entry.focus_set()

    # --- 입력 ---------------------------------------------------------
    def prefill(self):
        """명령줄(--text-file) 또는 클립보드 링크를 미리 넣어 준다."""
        init_text = None
        if "--text-file" in sys.argv:
            try:
                idx = sys.argv.index("--text-file")
                if idx + 1 < len(sys.argv) and os.path.exists(sys.argv[idx + 1]):
                    with open(sys.argv[idx + 1], "r", encoding="utf-8") as f:
                        init_text = f.read().strip()
            except Exception:
                init_text = None
        if init_text:
            self.entry.insert(0, init_text.replace("\r\n", " ").replace("\n", " | "))
            self.entry.select_range(0, "end")
            self.render()
            self.say("알림장 내용을 QR로 불러왔습니다. (줄바꿈은 ' | '로 변환)")
            return
        try:
            text = self.root.clipboard_get().strip()
        except tk.TclError:
            return
        if text and len(text) < 2000 and "\n" not in text:
            self.entry.insert(0, text)
            self.entry.select_range(0, "end")
            self.render()

    def schedule(self, _event=None):
        if self.timer:
            self.root.after_cancel(self.timer)
        self.timer = self.root.after(180, self.render)

    def say(self, message, error=False):
        self.status.config(text=message, fg=DANGER if error else MUTED)

    # --- 생성 ---------------------------------------------------------
    def render(self):
        self.timer = None
        text = self.entry.get().strip()
        self.saved_path = None
        if not text:
            self.image = None
            self.canvas.config(
                image="", text="위에 링크를 붙여넣으면\n여기에 QR이 나옵니다"
            )
            self.say("")
            return
        try:
            self.image, modules = make_qr(text, SAVE_SIZE)
            shown, _ = make_qr(text, PREVIEW_SIZE)
        except Exception:
            self.image = None
            self.canvas.config(image="", text="내용이 너무 깁니다")
            self.say("글자를 줄여 주세요. QR에 담을 수 있는 양을 넘었습니다.", True)
            return
        self.preview = ImageTk.PhotoImage(shown)
        self.canvas.config(image=self.preview, text="")
        self.say("%d×%d px · %d 모듈 · %d자" % (
            self.image.width, self.image.height, modules, len(text)))

    # --- 화면 고정 -----------------------------------------------------
    def pin(self):
        if self.timer:
            self.root.after_cancel(self.timer)
            self.render()
        if not self.image:
            self.say("먼저 링크나 텍스트를 넣어 주세요.", True)
            return
        Pin(self, self.entry.get().strip())
        self.say("화면 위에 고정했습니다 · 드래그 이동 · 휠 크기조절 · "
                 "Ctrl+휠 투명도 · 더블클릭 닫기")
        self.entry.focus_set()

    def pin_closed(self):
        """고정 창을 남겨 두려고 숨겨 놨다면, 마지막 하나가 닫힐 때 완전히 끝낸다."""
        if not self.pins and self.hidden:
            self.root.destroy()

    def on_close(self):
        """고정해 둔 QR이 있으면 입력창만 숨기고 화면의 QR은 남긴다."""
        if self.pins:
            self.hidden = True
            self.root.withdraw()
        else:
            self.root.destroy()

    # --- 내보내기 ------------------------------------------------------
    def save(self):
        if self.timer:
            self.root.after_cancel(self.timer)
            self.render()
        if not self.image:
            self.say("먼저 링크나 텍스트를 넣어 주세요.", True)
            return
        folder = save_dir()
        path = os.path.join(folder, safe_name(self.entry.get()))
        stem, ext = os.path.splitext(path)
        n = 2
        while os.path.exists(path):
            path = "%s-%d%s" % (stem, n, ext)
            n += 1
        try:
            self.image.save(path, "PNG")
        except OSError as err:
            self.say("저장하지 못했습니다: %s" % err, True)
            return
        self.saved_path = path
        self.say("저장했습니다 · 바탕화면 > QR 코드 > %s" % os.path.basename(path))

    def copy(self):
        if not self.image:
            self.say("먼저 링크나 텍스트를 넣어 주세요.", True)
            return
        if not self.saved_path:
            self.save()
            if not self.saved_path:
                return
        script = (
            "Add-Type -AssemblyName System.Drawing,System.Windows.Forms;"
            "$i=[System.Drawing.Image]::FromFile('%s');"
            "[System.Windows.Forms.Clipboard]::SetImage($i);$i.Dispose()"
            % self.saved_path.replace("'", "''")
        )
        try:
            subprocess.run(
                ["powershell", "-NoProfile", "-STA", "-Command", script],
                check=True, timeout=20,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            self.say("이미지를 복사했습니다. 붙여넣기(Ctrl+V) 하세요.")
        except Exception:
            self.say("복사하지 못했습니다. 저장된 파일을 쓰세요.", True)

    def open_folder(self):
        folder = save_dir()
        if self.saved_path and os.path.exists(self.saved_path):
            subprocess.Popen(["explorer", "/select,", self.saved_path])
        else:
            os.startfile(folder)

    # --- 창 ------------------------------------------------------------
    def center(self):
        self.root.update_idletasks()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 3
        self.root.geometry("+%d+%d" % (x, y))


def app_dir():
    """exe로 묶였을 때는 임시 해제 폴더, 아니면 스크립트가 있는 폴더."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def main():
    root = tk.Tk()
    icon = os.path.join(app_dir(), "tools", "qr.ico")
    if os.path.exists(icon):
        try:
            root.iconbitmap(icon)
        except tk.TclError:
            pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
