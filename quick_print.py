# -*- coding: utf-8 -*-
r"""
쌤 데스크 — 드래그앤드롭 빠른 인쇄 (quick_print.py)
- 문서를 독(Dock)의 🖨️ 아이콘 또는 '빠른 인쇄 드롭존' 창에 끌어다 놓으면
  Windows 표준 인쇄창(프린터 선택 · 양면 · 매수 · 쪽 범위)이 즉시 뜹니다.
- 지원 형식:
  · PDF (.pdf) — 0.1초 즉시 인쇄창
  · 이미지 (.png, .jpg, .jpeg, .bmp, .gif, .webp, .tif) — 0.1초 즉시 인쇄창
  · 텍스트 (.txt, .md, .csv, .log) — 맑은 고딕 A4 자동 조판 후 즉시 인쇄창
  · 한글/오피스 (.hwp, .hwpx, .docx, .doc, .rtf, .xlsx, .xls, .pptx, .ppt)
    — 백그라운드 고속 PDF 변환 후 표준 인쇄창 (COM 미설치 PC는 Windows 셸 print 자동 폴백)
- 여러 파일을 한 번에 끌어다 놓으면 순서대로 합쳐서 인쇄창 1번으로 일괄 인쇄!
"""

import ctypes
import os
import shutil
import tempfile
import threading
import time

try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

try:
    from PIL import Image, ImageOps
except Exception:
    Image = None
    ImageOps = None

try:
    import doc_toolkit
except Exception:
    doc_toolkit = None


PDF_EXTS = {".pdf"}
IMG_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"}
TXT_EXTS = {".txt", ".md", ".csv", ".log", ".json", ".xml", ".html", ".htm", ".py"}
OFFICE_EXTS = {".hwp", ".hwpx", ".docx", ".doc", ".rtf", ".xlsx", ".xls", ".pptx", ".ppt"}
ALL_PRINTABLE_EXTS = PDF_EXTS | IMG_EXTS | TXT_EXTS | OFFICE_EXTS

dwmapi = ctypes.windll.dwmapi
shell32 = ctypes.windll.shell32
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2


def _apply_rounded(hwnd):
    try:
        pref = ctypes.c_int(DWMWCP_ROUND)
        dwmapi.DwmSetWindowAttribute(
            int(hwnd), DWMWA_WINDOW_CORNER_PREFERENCE,
            ctypes.byref(pref), ctypes.sizeof(pref),
        )
    except Exception:
        pass


def _read_text_file(path):
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "utf-16"):
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read()
        except Exception:
            continue
    with open(path, "rb") as f:
        return f.read().decode("utf-8", errors="replace")


def _text_to_pdf(src_path, dst_pdf):
    """텍스트 파일을 맑은 고딕 A4 PDF로 깔끔하게 변환합니다."""
    if fitz is None:
        raise RuntimeError("PyMuPDF(fitz)가 설치되어 있지 않습니다.")
    text = _read_text_file(src_path).replace("\r\n", "\n").replace("\r", "\n")
    doc = fitz.open()
    page_w, page_h = 595.0, 842.0  # A4 pt
    margin_x, margin_y = 48.0, 52.0
    font_size = 10.5
    line_h = 16.0
    max_w = page_w - margin_x * 2

    font_path = r"C:\Windows\Fonts\malgun.ttf"
    use_fontfile = font_path if os.path.exists(font_path) else None
    font_obj = fitz.Font(fontfile=use_fontfile) if use_fontfile else fitz.Font("helv")

    # Word/char wrap lines to fit max_w
    wrapped_lines = []
    for raw_line in text.split("\n"):
        if not raw_line:
            wrapped_lines.append("")
            continue
        cur = ""
        for ch in raw_line:
            cand = cur + ch
            if font_obj.text_length(cand, fontsize=font_size) > max_w and cur:
                wrapped_lines.append(cur)
                cur = ch
            else:
                cur = cand
        if cur:
            wrapped_lines.append(cur)

    if not wrapped_lines:
        wrapped_lines = [""]

    lines_per_page = max(1, int((page_h - margin_y * 2) // line_h))
    for i in range(0, len(wrapped_lines), lines_per_page):
        page = doc.new_page(width=page_w, height=page_h)
        chunk = wrapped_lines[i:i + lines_per_page]
        tw = fitz.TextWriter(page.rect)
        y = margin_y + font_size
        for line in chunk:
            if line:
                tw.append((margin_x, y), line, font=font_obj, fontsize=font_size)
            y += line_h
        tw.write_text(page)

    doc.save(dst_pdf)
    doc.close()
    return dst_pdf


def _image_to_pdf(src_path, dst_pdf):
    if Image is None:
        raise RuntimeError("Pillow가 설치되어 있지 않습니다.")
    img = Image.open(src_path)
    if ImageOps is not None:
        img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA", "P"):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        bg.paste(img, mask=img.split()[-1] if img.mode in ("RGBA", "LA") else None)
        img = bg
    elif img.mode != "RGB":
        img = img.convert("RGB")
    img.save(dst_pdf, format="PDF", resolution=150.0)
    return dst_pdf


def _shell_print_fallback(path):
    """COM 변환이 불가능한 환경에서 Windows 기본 셸 'print' 동사로 폴백합니다."""
    rc = shell32.ShellExecuteW(0, "print", os.path.abspath(path), None, None, 1)
    return int(rc) > 32


def prepare_combined_pdf(paths, on_status=None):
    """
    주어진 파일 목록을 하나의 인쇄용 PDF로 준비합니다.
    반환: (combined_pdf_path, temp_dir, total_pages, shell_printed_names, errors)
    """
    temp_dir = tempfile.mkdtemp(prefix="ssaem_qprint_")
    pdf_parts = []
    shell_printed = []
    errors = []

    total = len(paths)
    for idx, raw_p in enumerate(paths, 1):
        p = os.path.abspath(raw_p)
        base = os.path.basename(p)
        if not os.path.isfile(p):
            errors.append(f"{base}: 파일을 찾을 수 없습니다.")
            continue
        ext = os.path.splitext(p)[1].lower()
        if on_status:
            on_status(f"인쇄 준비 중 ({idx}/{total}): {base}")

        try:
            if ext in PDF_EXTS:
                pdf_parts.append(p)
            elif ext in IMG_EXTS:
                out_pdf = os.path.join(temp_dir, f"part_{idx:03d}.pdf")
                _image_to_pdf(p, out_pdf)
                pdf_parts.append(out_pdf)
            elif ext in TXT_EXTS:
                out_pdf = os.path.join(temp_dir, f"part_{idx:03d}.pdf")
                _text_to_pdf(p, out_pdf)
                pdf_parts.append(out_pdf)
            elif ext in OFFICE_EXTS:
                out_pdf = os.path.join(temp_dir, f"part_{idx:03d}.pdf")
                if doc_toolkit and hasattr(doc_toolkit, "convert_office_to_pdf"):
                    try:
                        doc_toolkit.convert_office_to_pdf(p, out_pdf)
                        pdf_parts.append(out_pdf)
                        continue
                    except Exception as com_err:
                        # COM 실패 시 셸 print 폴백 시도
                        if _shell_print_fallback(p):
                            shell_printed.append(base)
                            continue
                        raise com_err
                else:
                    if _shell_print_fallback(p):
                        shell_printed.append(base)
                    else:
                        errors.append(f"{base}: 오피스/한글 변환기 또는 기본 인쇄 앱을 찾을 수 없습니다.")
            else:
                if _shell_print_fallback(p):
                    shell_printed.append(base)
                else:
                    errors.append(f"{base}: 지원하지 않는 형식({ext})입니다.")
        except Exception as exc:
            errors.append(f"{base}: {exc}")

    if not pdf_parts:
        shutil.rmtree(temp_dir, ignore_errors=True)
        return None, None, 0, shell_printed, errors

    if fitz is None:
        shutil.rmtree(temp_dir, ignore_errors=True)
        errors.append("PyMuPDF(fitz) 모듈을 불러올 수 없습니다.")
        return None, None, 0, shell_printed, errors

    if len(pdf_parts) == 1:
        single_pdf = pdf_parts[0]
        try:
            with fitz.open(single_pdf) as d:
                page_count = len(d)
        except Exception as exc:
            shutil.rmtree(temp_dir, ignore_errors=True)
            errors.append(f"PDF 열기 실패: {exc}")
            return None, None, 0, shell_printed, errors
        return single_pdf, temp_dir, page_count, shell_printed, errors

    combined = os.path.join(temp_dir, "combined_print_job.pdf")
    out_doc = fitz.open()
    try:
        for part in pdf_parts:
            with fitz.open(part) as src:
                out_doc.insert_pdf(src)
        page_count = len(out_doc)
        out_doc.save(combined)
    finally:
        out_doc.close()

    return combined, temp_dir, page_count, shell_printed, errors


def print_pdf_winforms(pdf_path, job_title="쌤 데스크 빠른 인쇄", silent=False, owner=None, dpi=300):
    """
    WinForms 표준 PrintDialog + PrintDocument로 PDF를 고화질(300 DPI) 인쇄합니다.
    반환: (printed: bool, page_count: int, message: str)
    """
    import System.Drawing as Drawing
    import System.Drawing.Drawing2D as Drawing2D
    import System.Drawing.Printing as Printing
    import System.IO as SysIO
    import System.Windows.Forms as WF

    doc = fitz.open(pdf_path)
    total_pages = len(doc)
    if total_pages <= 0:
        doc.close()
        return False, 0, "인쇄할 페이지가 없습니다."

    pdoc = Printing.PrintDocument()
    pdoc.DocumentName = job_title
    pdoc.PrinterSettings.MinimumPage = 1
    pdoc.PrinterSettings.MaximumPage = total_pages
    pdoc.PrinterSettings.FromPage = 1
    pdoc.PrinterSettings.ToPage = total_pages

    # 인쇄 전 범위 계산용 상태
    state = {"indices": list(range(total_pages)), "pos": 0, "printed": 0}

    def on_begin_print(s, e):
        ps = pdoc.PrinterSettings
        if ps.PrintRange == Printing.PrintRange.SomePages:
            fp = max(1, min(total_pages, int(ps.FromPage)))
            tp = max(fp, min(total_pages, int(ps.ToPage)))
            state["indices"] = list(range(fp - 1, tp))
        else:
            state["indices"] = list(range(total_pages))
        state["pos"] = 0
        state["printed"] = 0

    def on_query_page_settings(s, e):
        pos = state["pos"]
        if 0 <= pos < len(state["indices"]):
            pg = doc[state["indices"][pos]]
            e.PageSettings.Landscape = bool(pg.rect.width > pg.rect.height)

    def on_print_page(s, e):
        pos = state["pos"]
        if pos >= len(state["indices"]):
            e.HasMorePages = False
            return
        pg_idx = state["indices"][pos]
        pg = doc[pg_idx]
        zoom = dpi / 72.0
        pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        png_bytes = pix.tobytes("png")

        ms = SysIO.MemoryStream(bytes(png_bytes))
        try:
            img = Drawing.Image.FromStream(ms)
            try:
                bounds = e.PageBounds
                iw, ih = float(img.Width), float(img.Height)
                bw, bh = float(bounds.Width), float(bounds.Height)
                scale = min(bw / iw, bh / ih)
                dw = iw * scale
                dh = ih * scale
                dx = bounds.Left + (bw - dw) / 2.0
                dy = bounds.Top + (bh - dh) / 2.0

                e.Graphics.InterpolationMode = Drawing2D.InterpolationMode.HighQualityBicubic
                e.Graphics.SmoothingMode = Drawing2D.SmoothingMode.HighQuality
                e.Graphics.PixelOffsetMode = Drawing2D.PixelOffsetMode.HighQuality
                e.Graphics.DrawImage(img, Drawing.RectangleF(dx, dy, dw, dh))
            finally:
                img.Dispose()
        finally:
            ms.Dispose()

        state["pos"] += 1
        state["printed"] += 1
        e.HasMorePages = state["pos"] < len(state["indices"])

    pdoc.BeginPrint += on_begin_print
    pdoc.QueryPageSettings += on_query_page_settings
    pdoc.PrintPage += on_print_page

    try:
        if not silent:
            dlg = WF.PrintDialog()
            dlg.UseEXDialog = True
            dlg.AllowSomePages = True
            dlg.AllowSelection = False
            dlg.AllowCurrentPage = False
            dlg.Document = pdoc
            res = dlg.ShowDialog(owner) if (owner is not None and not owner.IsDisposed) else dlg.ShowDialog()
            if res != WF.DialogResult.OK:
                return False, 0, "인쇄가 취소되었습니다."

        pdoc.Print()
        printer_name = pdoc.PrinterSettings.PrinterName or "기본 프린터"
        return True, state["printed"], f"인쇄 전송 완료 ({state['printed']}쪽 · {printer_name})"
    finally:
        try:
            pdoc.Dispose()
        except Exception:
            pass
        try:
            doc.close()
        except Exception:
            pass


def get_default_printer_name():
    try:
        import System.Drawing.Printing as Printing
        ps = Printing.PrinterSettings()
        if ps.IsValid and ps.PrinterName:
            return str(ps.PrinterName)
    except Exception:
        pass
    return "기본 프린터 없음"


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 빠른 인쇄 드롭존 창 (QuickPrintForm) & 매니저 (QuickPrintManager)
# ═══════════════════════════════════════════════════════════════════════════════
class QuickPrintForm:
    """문서를 끌어다 놓으면 즉시 인쇄창을 띄우는 콤팩트 드롭존 창."""

    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self._refs = []
        self._hover_drop = False
        self._busy = False
        self._recent_files = []  # list of paths
        self._topmost = True

        self.drop_panel = None
        self.lbl_drop_title = None
        self.lbl_drop_sub = None
        self.rb_dialog = None
        self.rb_silent = None
        self.lbl_printer = None
        self.lst_recent = None
        self.lbl_status = None
        self.btn_pin = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_visible(self):
        return bool(self.form is not None and not self.form.IsDisposed and self.form.Visible)

    def show(self):
        if self.form is None or self.form.IsDisposed:
            self._build()
        self.lbl_printer.Text = f"🖨️ 기본 프린터: {get_default_printer_name()}"
        if not self.form.Visible:
            self.form.Show()
        self.form.Activate()
        self.form.BringToFront()

    def hide(self):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()

    def set_status(self, text, is_error=False):
        if self.form is None or self.form.IsDisposed or self.lbl_status is None:
            return
        import System.Drawing as Drawing
        from System import Action

        def _apply():
            if self.form is None or self.form.IsDisposed:
                return
            self.lbl_status.Text = text
            self.lbl_status.ForeColor = Drawing.Color.FromArgb(220, 38, 38) if is_error else Drawing.Color.FromArgb(71, 85, 105)

        if self.form.InvokeRequired:
            self.form.BeginInvoke(Action(_apply))
        else:
            _apply()

    def add_recent(self, paths):
        for p in paths:
            ap = os.path.abspath(p)
            if ap in self._recent_files:
                self._recent_files.remove(ap)
            self._recent_files.insert(0, ap)
        self._recent_files = self._recent_files[:8]
        self._refresh_recent_ui()

    def _refresh_recent_ui(self):
        if self.form is None or self.form.IsDisposed or self.lst_recent is None:
            return
        from System import Action

        def _apply():
            if self.lst_recent is None or self.lst_recent.IsDisposed:
                return
            self.lst_recent.Items.Clear()
            for p in self._recent_files:
                self.lst_recent.Items.Add(os.path.basename(p))

        if self.form.InvokeRequired:
            self.form.BeginInvoke(Action(_apply))
        else:
            _apply()

    def is_silent_mode(self):
        if self.rb_silent is not None and not self.rb_silent.IsDisposed:
            return bool(self.rb_silent.Checked)
        return False

    def _build(self):
        import System.Drawing as Drawing
        import System.Drawing.Drawing2D as Drawing2D
        import System.Windows.Forms as WF

        f = WF.Form()
        f.Text = "쌤 데스크 — 빠른 인쇄"
        f.Size = Drawing.Size(440, 490)
        f.MinimumSize = Drawing.Size(400, 430)
        f.StartPosition = WF.FormStartPosition.CenterScreen
        f.BackColor = Drawing.Color.FromArgb(248, 250, 252)
        f.Font = Drawing.Font("맑은 고딕", 9.5)
        f.TopMost = self._topmost
        f.AllowDrop = True
        self.form = f

        def on_closing(s, e):
            e.Cancel = True
            f.Hide()
            if self.mgr.app and getattr(self.mgr.app, "dock", None):
                self.mgr.app.dock.redraw_ui()

        f.FormClosing += self._keep(on_closing)
        f.Shown += self._keep(lambda s, e: _apply_rounded(f.Handle))

        # ── 상단 헤더 ──
        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Height = 52
        hdr.BackColor = Drawing.Color.FromArgb(37, 99, 235)
        hdr.Padding = WF.Padding(16, 0, 12, 0)
        f.Controls.Add(hdr)

        lbl_h = WF.Label()
        lbl_h.Text = "🖨️  빠른 인쇄 드롭존"
        lbl_h.ForeColor = Drawing.Color.White
        lbl_h.Font = Drawing.Font("맑은 고딕", 11.5, Drawing.FontStyle.Bold)
        lbl_h.AutoSize = True
        lbl_h.Location = Drawing.Point(16, 15)
        hdr.Controls.Add(lbl_h)

        btn_pin = WF.Button()
        btn_pin.Text = "📌 항상 위"
        btn_pin.Size = Drawing.Size(84, 30)
        btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_pin.Location = Drawing.Point(338, 11)
        btn_pin.FlatStyle = WF.FlatStyle.Flat
        btn_pin.FlatAppearance.BorderSize = 0
        btn_pin.BackColor = Drawing.Color.FromArgb(29, 78, 216)
        btn_pin.ForeColor = Drawing.Color.White
        btn_pin.Font = Drawing.Font("맑은 고딕", 8.5, Drawing.FontStyle.Bold)
        btn_pin.Cursor = WF.Cursors.Hand
        self.btn_pin = btn_pin

        def toggle_pin(s, e):
            self._topmost = not self._topmost
            f.TopMost = self._topmost
            btn_pin.BackColor = Drawing.Color.FromArgb(29, 78, 216) if self._topmost else Drawing.Color.FromArgb(96, 165, 250)
            btn_pin.Text = "📌 항상 위" if self._topmost else "고정 해제"

        btn_pin.Click += self._keep(toggle_pin)
        hdr.Controls.Add(btn_pin)

        # ── 메인 바디 ──
        body = WF.Panel()
        body.Dock = WF.DockStyle.Fill
        body.Padding = WF.Padding(16, 14, 16, 10)
        body.AllowDrop = True
        f.Controls.Add(body)
        body.BringToFront()

        # ── 드롭존 카드 ──
        dp = WF.Panel()
        dp.Dock = WF.DockStyle.Top
        dp.Height = 168
        dp.BackColor = Drawing.Color.White
        dp.Cursor = WF.Cursors.Hand
        dp.AllowDrop = True
        self.drop_panel = dp

        def on_dp_paint(s, e):
            g = e.Graphics
            g.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
            rect = Drawing.Rectangle(4, 4, dp.Width - 9, dp.Height - 9)
            fill_c = Drawing.Color.FromArgb(239, 246, 255) if self._hover_drop else Drawing.Color.White
            border_c = Drawing.Color.FromArgb(37, 99, 235) if self._hover_drop else Drawing.Color.FromArgb(147, 197, 253)
            br = Drawing.SolidBrush(fill_c)
            try:
                g.FillRectangle(br, rect)
            finally:
                br.Dispose()
            pen = Drawing.Pen(border_c, 2.2)
            pen.DashStyle = Drawing2D.DashStyle.Dash
            try:
                g.DrawRectangle(pen, rect)
            finally:
                pen.Dispose()

        dp.Paint += self._keep(on_dp_paint)

        lbl_ico = WF.Label()
        lbl_ico.Text = "📄 ➔ 🖨️"
        lbl_ico.Font = Drawing.Font("Segoe UI Emoji", 24)
        lbl_ico.AutoSize = False
        lbl_ico.TextAlign = Drawing.ContentAlignment.MiddleCenter
        lbl_ico.Dock = WF.DockStyle.Top
        lbl_ico.Height = 58
        lbl_ico.BackColor = Drawing.Color.Transparent
        lbl_ico.Padding = WF.Padding(0, 12, 0, 0)

        lbl_t = WF.Label()
        lbl_t.Text = "여기에 문서를 끌어다 놓으세요"
        lbl_t.Font = Drawing.Font("맑은 고딕", 12, Drawing.FontStyle.Bold)
        lbl_t.ForeColor = Drawing.Color.FromArgb(30, 58, 138)
        lbl_t.AutoSize = False
        lbl_t.TextAlign = Drawing.ContentAlignment.MiddleCenter
        lbl_t.Dock = WF.DockStyle.Top
        lbl_t.Height = 32
        lbl_t.BackColor = Drawing.Color.Transparent
        self.lbl_drop_title = lbl_t

        lbl_s = WF.Label()
        lbl_s.Text = "놓는 즉시 인쇄창이 바로 뜹니다! (클릭하여 파일 선택)\nPDF · 한글(HWP/HWPX) · 워드 · 엑셀 · PPT · 이미지 · 텍스트"
        lbl_s.Font = Drawing.Font("맑은 고딕", 8.5)
        lbl_s.ForeColor = Drawing.Color.FromArgb(100, 116, 139)
        lbl_s.AutoSize = False
        lbl_s.TextAlign = Drawing.ContentAlignment.MiddleCenter
        lbl_s.Dock = WF.DockStyle.Fill
        lbl_s.BackColor = Drawing.Color.Transparent
        self.lbl_drop_sub = lbl_s

        dp.Controls.Add(lbl_s)
        dp.Controls.Add(lbl_t)
        dp.Controls.Add(lbl_ico)

        def browse_files(s, e):
            ofd = WF.OpenFileDialog()
            ofd.Title = "인쇄할 문서 선택 (여러 파일 가능)"
            ofd.Multiselect = True
            ofd.Filter = (
                "인쇄 가능한 문서|*.pdf;*.hwp;*.hwpx;*.docx;*.doc;*.xlsx;*.xls;*.pptx;*.ppt;"
                "*.png;*.jpg;*.jpeg;*.bmp;*.webp;*.tif;*.txt;*.md;*.csv|모든 파일|*.*"
            )
            if ofd.ShowDialog(f) == WF.DialogResult.OK:
                files = list(ofd.FileNames)
                if files:
                    self.mgr.print_dropped_files(files, silent=self.is_silent_mode(), owner=f)

        for ctrl in (dp, lbl_ico, lbl_t, lbl_s):
            ctrl.Click += self._keep(browse_files)

        # ── 인쇄 방식 선택 + 기본 프린터 안내 ──
        opt_pnl = WF.Panel()
        opt_pnl.Dock = WF.DockStyle.Top
        opt_pnl.Height = 64
        opt_pnl.Padding = WF.Padding(2, 10, 2, 4)

        rb_dlg = WF.RadioButton()
        rb_dlg.Text = "인쇄창 바로 띄우기 (추천)"
        rb_dlg.Checked = True
        rb_dlg.AutoSize = True
        rb_dlg.Location = Drawing.Point(4, 10)
        rb_dlg.Font = Drawing.Font("맑은 고딕", 9.0, Drawing.FontStyle.Bold)
        rb_dlg.ForeColor = Drawing.Color.FromArgb(30, 41, 59)
        self.rb_dialog = rb_dlg

        rb_sil = WF.RadioButton()
        rb_sil.Text = "기본 프린터로 즉시 인쇄"
        rb_sil.AutoSize = True
        rb_sil.Location = Drawing.Point(205, 10)
        rb_sil.Font = Drawing.Font("맑은 고딕", 9.0)
        rb_sil.ForeColor = Drawing.Color.FromArgb(71, 85, 105)
        self.rb_silent = rb_sil

        lbl_pr = WF.Label()
        lbl_pr.Text = f"🖨️ 기본 프린터: {get_default_printer_name()}"
        lbl_pr.AutoSize = True
        lbl_pr.Location = Drawing.Point(4, 38)
        lbl_pr.Font = Drawing.Font("맑은 고딕", 8.5)
        lbl_pr.ForeColor = Drawing.Color.FromArgb(100, 116, 139)
        self.lbl_printer = lbl_pr

        opt_pnl.Controls.Add(rb_dlg)
        opt_pnl.Controls.Add(rb_sil)
        opt_pnl.Controls.Add(lbl_pr)

        # ── 최근 인쇄 목록 ──
        rec_hdr = WF.Panel()
        rec_hdr.Dock = WF.DockStyle.Top
        rec_hdr.Height = 28

        lbl_rec = WF.Label()
        lbl_rec.Text = "최근 인쇄한 문서 (더블클릭으로 다시 인쇄)"
        lbl_rec.Font = Drawing.Font("맑은 고딕", 8.5, Drawing.FontStyle.Bold)
        lbl_rec.ForeColor = Drawing.Color.FromArgb(71, 85, 105)
        lbl_rec.AutoSize = True
        lbl_rec.Location = Drawing.Point(2, 6)
        rec_hdr.Controls.Add(lbl_rec)

        lst = WF.ListBox()
        lst.Dock = WF.DockStyle.Fill
        lst.BorderStyle = WF.BorderStyle.FixedSingle
        lst.BackColor = Drawing.Color.White
        lst.Font = Drawing.Font("맑은 고딕", 9.0)
        lst.ItemHeight = 22
        self.lst_recent = lst

        def on_rec_dbl(s, e):
            idx = lst.SelectedIndex
            if 0 <= idx < len(self._recent_files):
                p = self._recent_files[idx]
                if os.path.exists(p):
                    self.mgr.print_dropped_files([p], silent=self.is_silent_mode(), owner=f)
                else:
                    self.set_status("원본 파일이 이동되거나 삭제되었습니다.", is_error=True)

        lst.DoubleClick += self._keep(on_rec_dbl)

        # ── 하단 상태바 ──
        st = WF.Label()
        st.Dock = WF.DockStyle.Bottom
        st.Height = 28
        st.Text = "준비됨 · 독의 🖨️ 아이콘에 파일을 바로 끌어다 놓아도 됩니다!"
        st.Font = Drawing.Font("맑은 고딕", 8.5)
        st.ForeColor = Drawing.Color.FromArgb(71, 85, 105)
        st.TextAlign = Drawing.ContentAlignment.MiddleLeft
        st.Padding = WF.Padding(14, 0, 14, 4)
        st.BackColor = Drawing.Color.FromArgb(241, 245, 249)
        self.lbl_status = st
        f.Controls.Add(st)

        # Dock 추가 순서 (Fill 먼저, Top은 아래→위 역순)
        body.Controls.Add(lst)
        body.Controls.Add(rec_hdr)
        body.Controls.Add(opt_pnl)
        body.Controls.Add(dp)

        # ── Drag & Drop 핸들러 (창 전체 어디에 놓아도 동작) ──
        def on_drag_enter(s, e):
            if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                e.Effect = WF.DragDropEffects.Copy
                self._hover_drop = True
                self.lbl_drop_title.Text = "여기에 놓으면 인쇄창이 바로 뜹니다!"
                dp.Invalidate()
            else:
                e.Effect = getattr(WF.DragDropEffects, "None")

        def on_drag_leave(s, e):
            if self._hover_drop:
                self._hover_drop = False
                self.lbl_drop_title.Text = "여기에 문서를 끌어다 놓으세요"
                dp.Invalidate()

        def on_drag_drop(s, e):
            self._hover_drop = False
            self.lbl_drop_title.Text = "여기에 문서를 끌어다 놓으세요"
            dp.Invalidate()
            if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                files = list(e.Data.GetData(WF.DataFormats.FileDrop))
                if files:
                    self.mgr.print_dropped_files(files, silent=self.is_silent_mode(), owner=f)

        for target in (f, body, dp, lbl_ico, lbl_t, lbl_s):
            target.AllowDrop = True
            target.DragEnter += self._keep(on_drag_enter)
            target.DragLeave += self._keep(on_drag_leave)
            target.DragDrop += self._keep(on_drag_drop)


class QuickPrintManager:
    """쌤 데스크 메인 앱과 연동되는 빠른 인쇄 매니저."""

    def __init__(self, app):
        self.app = app
        self.ui_form = QuickPrintForm(self)
        self._lock = threading.Lock()
        self._busy = False

    def is_active(self):
        return self.ui_form.is_visible()

    def toggle(self):
        if self.ui_form.is_visible():
            self.ui_form.hide()
        else:
            self.ui_form.show()
        if self.app and getattr(self.app, "dock", None):
            self.app.dock.redraw_ui()

    def hide(self):
        self.ui_form.hide()

    def _run_on_ui(self, fn):
        if self.app and getattr(self.app, "dock", None) and self.app.dock.form and not self.app.dock.form.IsDisposed:
            self.app.dock.ui(fn)
        elif self.ui_form.form and not self.ui_form.form.IsDisposed:
            from System import Action
            if self.ui_form.form.InvokeRequired:
                self.ui_form.form.BeginInvoke(Action(fn))
            else:
                fn()
        else:
            fn()

    def print_dropped_files(self, raw_paths, silent=None, owner=None):
        """
        드래그앤드롭된 파일 목록을 준비한 뒤 Windows 인쇄창을 띄웁니다.
        독(Dock) 아이콘에 바로 드롭해도 동작합니다!
        """
        files = []
        for p in (raw_paths or []):
            if os.path.isfile(p):
                files.append(os.path.abspath(p))
            elif os.path.isdir(p):
                for fn in sorted(os.listdir(p)):
                    fp = os.path.join(p, fn)
                    if os.path.isfile(fp) and os.path.splitext(fn)[1].lower() in ALL_PRINTABLE_EXTS:
                        files.append(fp)

        if not files:
            self.ui_form.set_status("인쇄할 수 있는 파일이 없습니다.", is_error=True)
            return

        if silent is None:
            silent = self.ui_form.is_silent_mode()

        with self._lock:
            if self._busy:
                self.ui_form.set_status("이전 인쇄 문서를 준비 중입니다. 잠시만 기다려 주세요.")
                return
            self._busy = True

        # 한글/오피스 파일이 포함되어 있으면 변환 상태를 보여주기 위해 드롭존 창이 닫혀 있을 때 잠깐 상태 표시
        has_office = any(os.path.splitext(p)[1].lower() in OFFICE_EXTS for p in files)
        if has_office:
            self.ui_form.set_status(f"문서 변환 및 인쇄 준비 중... ({os.path.basename(files[0])})")
        else:
            self.ui_form.set_status(f"인쇄창 여는 중... ({os.path.basename(files[0])})")

        def worker():
            temp_dir = None
            try:
                pdf_path, temp_dir, total_pages, shell_printed, errors = prepare_combined_pdf(
                    files, on_status=lambda msg: self.ui_form.set_status(msg)
                )

                if pdf_path:
                    title = os.path.basename(files[0]) if len(files) == 1 else f"{os.path.basename(files[0])} 외 {len(files) - 1}건"

                    def _do_print_ui():
                        try:
                            target_owner = owner
                            if target_owner is None and self.ui_form.is_visible():
                                target_owner = self.ui_form.form
                            ok, cnt, msg = print_pdf_winforms(
                                pdf_path,
                                job_title=title,
                                silent=bool(silent),
                                owner=target_owner,
                            )
                            if ok:
                                self.ui_form.add_recent(files)
                                self.ui_form.set_status(f"✅ {msg}")
                            else:
                                self.ui_form.set_status(msg)
                            if errors:
                                import System.Windows.Forms as WF
                                WF.MessageBox.Show(
                                    "일부 파일은 제외되었습니다:\n\n" + "\n".join(errors[:5]),
                                    "쌤 데스크 — 빠른 인쇄",
                                    WF.MessageBoxButtons.OK,
                                    WF.MessageBoxIcon.Warning,
                                )
                        except Exception as exc:
                            self.ui_form.set_status(f"인쇄 오류: {exc}", is_error=True)
                            try:
                                import System.Windows.Forms as WF
                                WF.MessageBox.Show(
                                    f"인쇄 중 오류가 발생했습니다.\n\n{exc}",
                                    "쌤 데스크 — 빠른 인쇄",
                                    WF.MessageBoxButtons.OK,
                                    WF.MessageBoxIcon.Error,
                                )
                            except Exception:
                                pass
                        finally:
                            if temp_dir:
                                shutil.rmtree(temp_dir, ignore_errors=True)
                            with self._lock:
                                self._busy = False

                    self._run_on_ui(_do_print_ui)
                    return

                # PDF 없이 셸 print만 성공했거나 오류만 발생한 경우
                def _finish_no_pdf():
                    try:
                        if shell_printed:
                            self.ui_form.add_recent(files)
                            self.ui_form.set_status(f"✅ 기본 앱으로 인쇄 요청 완료 ({len(shell_printed)}건)")
                        if errors:
                            self.ui_form.set_status(errors[0], is_error=True)
                            import System.Windows.Forms as WF
                            WF.MessageBox.Show(
                                "인쇄 준비에 실패했습니다:\n\n" + "\n".join(errors[:5]),
                                "쌤 데스크 — 빠른 인쇄",
                                WF.MessageBoxButtons.OK,
                                WF.MessageBoxIcon.Warning,
                            )
                    finally:
                        if temp_dir:
                            shutil.rmtree(temp_dir, ignore_errors=True)
                        with self._lock:
                            self._busy = False

                self._run_on_ui(_finish_no_pdf)
            except Exception as exc:
                if temp_dir:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                self.ui_form.set_status(f"오류: {exc}", is_error=True)
                with self._lock:
                    self._busy = False

        threading.Thread(target=worker, daemon=True).start()
