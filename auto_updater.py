# -*- coding: utf-8 -*-
r"""
쌤 데스크 — 하이브리드 자동 업데이터 (auto_updater.py)
  1. GitHub Releases (추천 · 제3자 포함 모든 PC 자동 감지 & 다운로드 진행률 표시)
     - Public GitHub 저장소(owner/repo)의 Latest Release에서 .exe 설치 파일을 자동 감지합니다.
  2. 공유 드라이브 폴더 (선택 · 구글 드라이브 G:\..., OneDrive, NAS 동기화 폴더)
     - 폴더에 새 `쌤데스크_설치.exe`를 올려두면 Windows PE 버전 정보와 수정 시각으로 자동 감지합니다.
- 새 버전 발견 시 깔끔한 알림창("지금 자동 업데이트 / 나중에 / 건너뛰기")을 띄우고,
  클릭 한 번으로 다운로드(또는 복사) → 자동 덮어설치(/SILENT) → 최신 버전 자동 재실행까지 처리합니다.
"""

import ctypes
import datetime
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request

APP_VERSION = "8.0.1"
# 본인 GitHub 저장소 기본값 — 제3자(와이프·동료 선생님) PC에서도 별도 설정 없이 자동 업데이트됩니다!
DEFAULT_GITHUB_REPO = "ydh030346-sketch/ssamdesk"

user32 = ctypes.windll.user32
dwmapi = ctypes.windll.dwmapi
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2


def parse_version_tuple(ver_str):
    """'5.2', 'v5.2.1', '5.2.0.0' 등을 4자리 정수 튜플로 변환합니다."""
    if not ver_str:
        return (0, 0, 0, 0)
    nums = [int(x) for x in re.findall(r"\d+", str(ver_str))]
    while len(nums) < 4:
        nums.append(0)
    return tuple(nums[:4])


def format_version(ver_tuple):
    """(5, 2, 0, 0) -> '5.2', (5, 2, 1, 0) -> '5.2.1'."""
    t = list(ver_tuple[:4])
    while len(t) > 2 and t[-1] == 0:
        t.pop()
    return ".".join(str(x) for x in t)


def normalize_github_repo(raw):
    """'https://github.com/owner/repo/releases' 또는 'owner/repo' -> 'owner/repo'."""
    s = (raw or "").strip()
    if not s:
        return ""
    m = re.search(r"github\.com/([^/\s]+)/([^/\s#?]+)", s, re.IGNORECASE)
    if m:
        owner, repo = m.group(1), m.group(2)
    else:
        parts = [p for p in s.strip("/").split("/") if p]
        if len(parts) < 2:
            return ""
        owner, repo = parts[0], parts[1]
    if repo.endswith(".git"):
        repo = repo[:-4]
    return f"{owner}/{repo}"


def read_pe_version(exe_path):
    """Windows .NET FileVersionInfo로 설치 파일(.exe)의 ProductVersion/FileVersion을 읽습니다."""
    try:
        import clr
        clr.AddReference("System")
        from System.Diagnostics import FileVersionInfo

        info = FileVersionInfo.GetVersionInfo(exe_path)
        for cand in (info.ProductVersion, info.FileVersion):
            if cand and re.search(r"\d+", str(cand)):
                return str(cand).strip()
    except Exception:
        pass
    return ""


def find_installer_in_path(folder_or_file):
    """공유 폴더(또는 직접 지정된 exe 경로)에서 가장 최신의 쌤데스크 설치 파일을 찾습니다."""
    p = (folder_or_file or "").strip().strip('"')
    if not p or not os.path.exists(p):
        return None
    if os.path.isfile(p) and p.lower().endswith(".exe"):
        return p
    if not os.path.isdir(p):
        return None

    exact = os.path.join(p, "쌤데스크_설치.exe")
    if os.path.isfile(exact):
        return exact

    candidates = []
    for pat in ("*쌤데스크*설치*.exe", "*SsaemDesk*Setup*.exe", "*SsaemDesk*설치*.exe"):
        candidates.extend(glob.glob(os.path.join(p, pat)))
    candidates = [c for c in set(candidates) if os.path.isfile(c)]
    if not candidates:
        return None
    candidates.sort(key=lambda x: os.path.getmtime(x), reverse=True)
    return candidates[0]


def is_file_ready(path, min_bytes=2 * 1024 * 1024):
    """구글 드라이브/OneDrive 동기화가 아직 진행 중인 불완전한 파일이 아닌지 확인합니다."""
    try:
        st1 = os.stat(path)
        if st1.st_size < min_bytes:
            return False
        with open(path, "rb") as f:
            f.read(64)
        time.sleep(0.35)
        st2 = os.stat(path)
        return st1.st_size == st2.st_size and st1.st_mtime == st2.st_mtime
    except Exception:
        return False


def get_current_exe_mtime():
    """현재 실행 중인 SsaemDesk.exe (또는 개발 중 스크립트)의 수정 시각을 반환합니다."""
    try:
        target = sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)
        return os.path.getmtime(target)
    except Exception:
        return 0.0


# ── GitHub Releases 검사 ─────────────────────────────────────────────────────
def _pick_exe_asset(assets):
    """Release 첨부파일 목록에서 쌤데스크 설치 .exe를 우선 선택합니다."""
    exes = [a for a in (assets or []) if str(a.get("name", "")).lower().endswith(".exe")]
    if not exes:
        return None
    for a in exes:
        nm = str(a.get("name", "")).lower()
        if "설치" in nm or "setup" in nm or "ssaemdesk" in nm:
            return a
    return exes[0]


def parse_github_release_payload(data, repo_slug, current_version=APP_VERSION, last_installed_sig="", skipped_sig="", ignore_skip=False):
    """GitHub Releases API JSON 응답을 표준 업데이트 정보 dict로 파싱합니다."""
    cur_t = parse_version_tuple(current_version)
    cur_str = format_version(cur_t)

    if not isinstance(data, dict):
        return {"available": False, "reason": "invalid_payload", "current_version": cur_str, "source": "github"}

    tag = str(data.get("tag_name") or data.get("name") or "").strip()
    asset = _pick_exe_asset(data.get("assets"))
    if not asset or not asset.get("browser_download_url"):
        return {"available": False, "reason": "no_exe_asset", "current_version": cur_str, "source": "github"}

    rem_t = parse_version_tuple(tag)
    rem_str = format_version(rem_t) if any(rem_t) else (tag or cur_str)
    size_bytes = int(asset.get("size") or 0)
    size_mb = round(size_bytes / (1024 * 1024), 1)
    updated_at = str(asset.get("updated_at") or data.get("published_at") or "")
    mtime_str = updated_at[:16].replace("T", " ") if len(updated_at) >= 16 else updated_at

    sig = f"gh|{repo_slug}|{rem_str}|{asset.get('id', '')}|{size_bytes}"
    body = str(data.get("body") or "").strip()
    first_note = body.splitlines()[0][:90].strip() if body else ""

    base = {
        "source": "github",
        "repo": repo_slug,
        "download_url": str(asset["browser_download_url"]),
        "asset_name": str(asset.get("name") or "쌤데스크_설치.exe"),
        "expected_size": size_bytes,
        "installer_path": "",
        "remote_version": rem_str,
        "current_version": cur_str,
        "mtime_str": mtime_str,
        "size_mb": size_mb,
        "sig": sig,
        "notes": first_note,
    }

    if not ignore_skip and skipped_sig and sig == skipped_sig:
        base["available"] = False
        base["reason"] = "skipped"
        return base

    if last_installed_sig and sig == last_installed_sig:
        base["available"] = False
        base["reason"] = "already_installed"
        return base

    if rem_t > cur_t:
        base["available"] = True
        base["reason"] = "newer_version"
        return base

    base["available"] = False
    base["reason"] = "up_to_date"
    return base


def inspect_github_update(github_repo, current_version=APP_VERSION, last_installed_sig="", skipped_sig="", ignore_skip=False, timeout=8):
    """GitHub Public 저장소의 최신 릴리스를 조회해 업데이트 가능 여부를 반환합니다."""
    cur_str = format_version(parse_version_tuple(current_version))
    slug = normalize_github_repo(github_repo)
    if not slug:
        return {"available": False, "reason": "no_repo", "current_version": cur_str, "source": "github"}

    url = f"https://api.github.com/repos/{slug}/releases/latest"
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": f"SsaemDesk/{cur_str}",
            "Accept": "application/vnd.github+json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
        data = json.loads(raw)
        return parse_github_release_payload(
            data, slug,
            current_version=current_version,
            last_installed_sig=last_installed_sig,
            skipped_sig=skipped_sig,
            ignore_skip=ignore_skip,
        )
    except urllib.error.HTTPError as e:
        reason = "release_not_found" if e.code == 404 else f"http_{e.code}"
        return {"available": False, "reason": reason, "current_version": cur_str, "source": "github", "repo": slug}
    except Exception as e:
        return {"available": False, "reason": f"network_error: {e}", "current_version": cur_str, "source": "github", "repo": slug}


# ── 공유 드라이브 폴더 검사 ──────────────────────────────────────────────────
def inspect_shared_update(folder_or_file, current_version=APP_VERSION, last_installed_sig="", skipped_sig="", ignore_skip=False):
    """공유 드라이브의 설치 파일을 검사해 업데이트 가능 여부를 반환합니다."""
    cur_t = parse_version_tuple(current_version)
    cur_str = format_version(cur_t)

    p = (folder_or_file or "").strip()
    if not p:
        return {"available": False, "reason": "no_folder", "current_version": cur_str, "source": "folder"}
    if not os.path.exists(p):
        return {"available": False, "reason": "folder_not_found", "current_version": cur_str, "source": "folder"}

    installer = find_installer_in_path(p)
    if not installer:
        return {"available": False, "reason": "installer_not_found", "current_version": cur_str, "source": "folder"}

    try:
        st = os.stat(installer)
    except Exception:
        return {"available": False, "reason": "stat_error", "current_version": cur_str, "source": "folder"}

    notes = ""
    json_ver = ""
    try:
        vjson = os.path.join(os.path.dirname(installer), "version.json")
        if os.path.isfile(vjson):
            with open(vjson, "r", encoding="utf-8") as f:
                vj = json.load(f)
            if isinstance(vj, dict):
                json_ver = str(vj.get("version", "")).strip()
                notes = str(vj.get("notes", "")).strip()
    except Exception:
        pass

    pe_ver = read_pe_version(installer)
    rem_ver_raw = pe_ver or json_ver or current_version
    rem_t = parse_version_tuple(rem_ver_raw)
    rem_str = format_version(rem_t)

    sig = f"dir|{rem_str}|{int(st.st_size)}|{int(st.st_mtime)}"
    mtime_str = datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")
    size_mb = round(st.st_size / (1024 * 1024), 1)

    base = {
        "source": "folder",
        "installer_path": installer,
        "download_url": "",
        "expected_size": int(st.st_size),
        "remote_version": rem_str,
        "current_version": cur_str,
        "mtime": st.st_mtime,
        "mtime_str": mtime_str,
        "size_mb": size_mb,
        "sig": sig,
        "notes": notes,
    }

    if not ignore_skip and skipped_sig and sig == skipped_sig:
        base["available"] = False
        base["reason"] = "skipped"
        return base

    if last_installed_sig and sig == last_installed_sig:
        base["available"] = False
        base["reason"] = "already_installed"
        return base

    if rem_t > cur_t:
        base["available"] = True
        base["reason"] = "newer_version"
        return base

    if rem_t == cur_t:
        cur_mtime = get_current_exe_mtime()
        if cur_mtime > 0 and (st.st_mtime > cur_mtime + 120):
            base["available"] = True
            base["reason"] = "newer_build"
            return base

    base["available"] = False
    base["reason"] = "up_to_date"
    return base


def _c_hex(h):
    import System.Drawing as SD
    h = h.lstrip("#")
    return SD.Color.FromArgb(255, int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _apply_round(hwnd):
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


class SharedDriveAutoUpdater:
    """GitHub Releases + 공유 드라이브 폴더 하이브리드 자동 업데이터."""

    CHECK_INTERVAL_SEC = 15 * 60  # 15분마다 자동 확인

    def __init__(self, app):
        self.app = app
        self._stop = False
        self._prompt_open = False
        self._session_dismissed_sig = ""
        self._checking = False

    def _conf(self):
        c = self.app.cfg.setdefault("auto_update", {
            "enabled": True,
            "github_repo": DEFAULT_GITHUB_REPO,
            "folder": "",
            "last_installed_sig": "",
            "skipped_sig": "",
        })
        if "github_repo" not in c:
            c["github_repo"] = DEFAULT_GITHUB_REPO
        return c

    def effective_github_repo(self, custom_repo=None):
        raw = custom_repo if custom_repo is not None else self._conf().get("github_repo", "")
        raw = (raw or "").strip() or DEFAULT_GITHUB_REPO
        return normalize_github_repo(raw)

    def start(self):
        if getattr(self.app, "test_mode", False):
            return
        threading.Thread(target=self._bg_loop, daemon=True).start()

    def stop(self):
        self._stop = True

    def _bg_loop(self):
        for _ in range(6):
            if self._stop:
                return
            time.sleep(1.0)

        while not self._stop:
            try:
                conf = self._conf()
                has_src = bool(self.effective_github_repo() or (conf.get("folder") or "").strip())
                if conf.get("enabled", True) and has_src:
                    self.check_now(manual=False)
            except Exception:
                pass
            for _ in range(self.CHECK_INTERVAL_SEC // 5):
                if self._stop:
                    return
                time.sleep(5.0)

    def browse_folder_dialog(self, initial_path=""):
        """네이티브 Windows 폴더 선택 창을 열어 공유 드라이브 경로를 반환합니다."""
        result_box = {"path": ""}
        evt = threading.Event()

        def _open():
            try:
                import clr
                clr.AddReference("System.Windows.Forms")
                import System.Windows.Forms as WF

                dlg = WF.FolderBrowserDialog()
                dlg.Description = "쌤데스크_설치.exe 를 업로드하는 공유 드라이브 폴더를 선택하세요."
                dlg.ShowNewFolderButton = False
                if initial_path and os.path.isdir(initial_path):
                    dlg.SelectedPath = initial_path
                elif os.path.isdir("G:\\"):
                    dlg.SelectedPath = "G:\\"
                if dlg.ShowDialog() == WF.DialogResult.OK:
                    result_box["path"] = dlg.SelectedPath
                dlg.Dispose()
            except Exception:
                pass
            finally:
                evt.set()

        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_open)
            evt.wait(120)
        return result_box["path"]

    def check_now(self, manual=False, custom_folder=None, custom_repo=None):
        """GitHub Releases와 공유 드라이브 폴더를 모두 검사해 가장 최신 업데이트를 찾습니다."""
        if self._checking:
            return {"available": False, "reason": "busy"}
        self._checking = True
        try:
            conf = self._conf()
            repo = self.effective_github_repo(custom_repo)
            folder = (custom_folder if custom_folder is not None else conf.get("folder", "")).strip()

            if not repo and not folder:
                if manual:
                    self._show_info_ui(
                        "업데이트 경로가 아직 지정되지 않았습니다.\n"
                        "[⚙️ 쌤 데스크 맞춤 설정] STEP 4에서 GitHub 저장소(owner/repo) 또는 공유 드라이브 폴더를 입력해 주세요!"
                    )
                return {"available": False, "reason": "no_source", "current_version": APP_VERSION}

            candidates = []
            errors = []

            # 1) GitHub Releases 확인
            if repo:
                gh_info = inspect_github_update(
                    repo,
                    current_version=APP_VERSION,
                    last_installed_sig=conf.get("last_installed_sig", ""),
                    skipped_sig=conf.get("skipped_sig", ""),
                    ignore_skip=manual,
                )
                if gh_info.get("available"):
                    candidates.append(gh_info)
                elif gh_info.get("reason") not in ("up_to_date", "already_installed", "skipped"):
                    errors.append(f"GitHub({repo}): {gh_info.get('reason')}")

            # 2) 공유 드라이브 폴더 확인
            if folder:
                dir_info = inspect_shared_update(
                    folder,
                    current_version=APP_VERSION,
                    last_installed_sig=conf.get("last_installed_sig", ""),
                    skipped_sig=conf.get("skipped_sig", ""),
                    ignore_skip=manual,
                )
                if dir_info.get("available"):
                    if is_file_ready(dir_info["installer_path"]):
                        candidates.append(dir_info)
                elif dir_info.get("reason") not in ("up_to_date", "already_installed", "skipped"):
                    errors.append(f"공유폴더: {dir_info.get('reason')}")

            if candidates:
                # 버전이 가장 높은 후보 선택 (같으면 로컬 폴더가 더 빠르므로 우선)
                candidates.sort(
                    key=lambda x: (parse_version_tuple(x.get("remote_version", "")), 1 if x.get("source") == "folder" else 0),
                    reverse=True,
                )
                best = candidates[0]
                if not manual and best.get("sig") == self._session_dismissed_sig:
                    return best
                self._show_update_prompt_ui(best)
                return best

            if manual:
                if errors and not any(r in str(errors) for r in ("up_to_date",)):
                    self._show_info_ui(
                        f"현재 버전: v{APP_VERSION}\n업데이트 확인 중 안내:\n" + "\n".join(errors) +
                        "\n\n(GitHub 저장소에 Public 릴리스와 .exe 파일이 올라가 있는지 확인해 주세요)"
                    )
                else:
                    self._show_info_ui(f"현재 최신 버전(v{APP_VERSION})을 사용 중입니다!")
            return {"available": False, "reason": "up_to_date", "current_version": APP_VERSION}
        finally:
            self._checking = False

    def _show_info_ui(self, message):
        def _do():
            try:
                import clr
                clr.AddReference("System.Windows.Forms")
                import System.Windows.Forms as WF
                WF.MessageBox.Show(message, "쌤 데스크 자동 업데이트", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
            except Exception:
                pass
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_do)

    def _show_update_prompt_ui(self, info):
        if self._prompt_open:
            return
        self._prompt_open = True

        def _do():
            try:
                import clr
                clr.AddReference("System.Windows.Forms")
                clr.AddReference("System.Drawing")
                import System.Drawing as SD
                import System.Windows.Forms as WF

                form = WF.Form()
                form.Text = "쌤 데스크 업데이트 알림"
                form.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
                form.StartPosition = WF.FormStartPosition.CenterScreen
                form.Size = SD.Size(440, 286)
                form.BackColor = _c_hex("#FFFFFF")
                form.TopMost = True
                form.ShowInTaskbar = True

                # 상단 헤더 바
                hdr = WF.Panel()
                hdr.Size = SD.Size(438, 46)
                hdr.Location = SD.Point(1, 1)
                hdr.BackColor = _c_hex("#1D4ED8")

                lbl_h = WF.Label()
                lbl_h.Text = "✨ 쌤 데스크 새 버전이 도착했습니다!"
                lbl_h.Font = SD.Font("Malgun Gothic", 11.0, SD.FontStyle.Bold)
                lbl_h.ForeColor = _c_hex("#FFFFFF")
                lbl_h.AutoSize = True
                lbl_h.Location = SD.Point(16, 12)
                hdr.Controls.Add(lbl_h)
                form.Controls.Add(hdr)

                # 버전 비교 카드
                card = WF.Panel()
                card.Location = SD.Point(18, 60)
                card.Size = SD.Size(404, 126)
                card.BackColor = _c_hex("#F8FAFC")

                tag = "새 버전" if info.get("reason") == "newer_version" else "최신 빌드"
                lbl_ver = WF.Label()
                lbl_ver.Text = f"현재 v{info['current_version']}   →   {tag} v{info['remote_version']}"
                lbl_ver.Font = SD.Font("Malgun Gothic", 11.5, SD.FontStyle.Bold)
                lbl_ver.ForeColor = _c_hex("#0F172A")
                lbl_ver.Location = SD.Point(14, 14)
                lbl_ver.Size = SD.Size(376, 26)
                card.Controls.Add(lbl_ver)

                src_desc = (
                    f"GitHub Releases ({info.get('repo', '')})"
                    if info.get("source") == "github"
                    else f"공유 폴더 ({os.path.dirname(info.get('installer_path', ''))})"
                )
                lbl_meta = WF.Label()
                lbl_meta.Text = f"배포 시각: {info.get('mtime_str', '')}  ({info.get('size_mb', 0)} MB)\n출처: {src_desc}"
                lbl_meta.Font = SD.Font("Malgun Gothic", 8.8)
                lbl_meta.ForeColor = _c_hex("#475569")
                lbl_meta.Location = SD.Point(14, 46)
                lbl_meta.Size = SD.Size(376, 40)
                card.Controls.Add(lbl_meta)

                lbl_hint = WF.Label()
                lbl_hint.Text = info.get("notes") or "기존 구글 로그인·노션·메모·시간표 데이터는 그대로 유지됩니다."
                lbl_hint.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
                lbl_hint.ForeColor = _c_hex("#059669")
                lbl_hint.Location = SD.Point(14, 94)
                lbl_hint.Size = SD.Size(376, 22)
                card.Controls.Add(lbl_hint)

                form.Controls.Add(card)

                # 다운로드 진행률 바 (클릭 시 표시)
                prog = WF.ProgressBar()
                prog.Location = SD.Point(18, 196)
                prog.Size = SD.Size(404, 12)
                prog.Minimum = 0
                prog.Maximum = 100
                prog.Value = 0
                prog.Visible = False
                form.Controls.Add(prog)

                lbl_prog = WF.Label()
                lbl_prog.Font = SD.Font("Malgun Gothic", 8.5, SD.FontStyle.Bold)
                lbl_prog.ForeColor = _c_hex("#1D4ED8")
                lbl_prog.Location = SD.Point(18, 211)
                lbl_prog.Size = SD.Size(404, 18)
                lbl_prog.Visible = False
                form.Controls.Add(lbl_prog)

                def mk_btn(text, bg, fg, loc, sz, bold=False, border=None):
                    b = WF.Button()
                    b.Text = text
                    b.FlatStyle = WF.FlatStyle.Flat
                    b.BackColor = _c_hex(bg)
                    b.ForeColor = _c_hex(fg)
                    b.FlatAppearance.BorderSize = 1 if border else 0
                    if border:
                        b.FlatAppearance.BorderColor = _c_hex(border)
                    b.Location = SD.Point(*loc)
                    b.Size = SD.Size(*sz)
                    b.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold if bold else SD.FontStyle.Regular)
                    b.Cursor = WF.Cursors.Hand
                    return b

                btn_go = mk_btn("🚀 지금 자동 업데이트", "#1D4ED8", "#FFFFFF", (18, 224), (192, 42), True)
                btn_later = mk_btn("나중에", "#F1F5F9", "#334155", (218, 224), (96, 42), False, "#CBD5E1")
                btn_skip = mk_btn("건너뛰기", "#FFFFFF", "#64748B", (322, 224), (100, 42), False, "#E2E8F0")

                def set_progress(pct, text):
                    def _upd():
                        if form.IsDisposed:
                            return
                        prog.Visible = True
                        lbl_prog.Visible = True
                        prog.Value = max(0, min(100, int(pct)))
                        lbl_prog.Text = text
                    self.app.dock.ui(_upd)

                def on_go(s, e):
                    btn_go.Enabled = False
                    btn_later.Enabled = False
                    btn_skip.Enabled = False
                    btn_go.Text = "업데이트 준비 중..."
                    prog.Visible = True
                    lbl_prog.Visible = True
                    lbl_prog.Text = "설치 파일 내려받는 중..."
                    threading.Thread(
                        target=self._download_and_install,
                        args=(info, set_progress, form),
                        daemon=True,
                    ).start()

                def on_later(s, e):
                    self._session_dismissed_sig = info.get("sig", "")
                    form.Close()

                def on_skip(s, e):
                    self._conf()["skipped_sig"] = info.get("sig", "")
                    self.app.schedule_save()
                    form.Close()

                btn_go.Click += on_go
                btn_later.Click += on_later
                btn_skip.Click += on_skip

                form.Controls.Add(btn_go)
                form.Controls.Add(btn_later)
                form.Controls.Add(btn_skip)

                def on_paint(s, e):
                    pen = SD.Pen(_c_hex("#CBD5E1"), 1)
                    e.Graphics.DrawRectangle(pen, 0, 0, form.Width - 1, form.Height - 1)
                    pen.Dispose()

                form.Paint += on_paint
                form.Shown += lambda s, e: _apply_round(form.Handle)
                form.FormClosed += lambda s, e: setattr(self, "_prompt_open", False)
                form.Show()
                form.BringToFront()
                form.Activate()
            except Exception:
                self._prompt_open = False

        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_do)

    def _download_and_install(self, info, set_progress, prompt_form):
        """GitHub 다운로드 또는 공유폴더 복사 → /SILENT 자동 덮어설치 + 재실행."""
        try:
            tmp_dir = os.path.join(tempfile.gettempdir(), "SsaemDesk_AutoUpdate")
            os.makedirs(tmp_dir, exist_ok=True)
            dst = os.path.join(tmp_dir, "쌤데스크_설치.exe")

            if info.get("source") == "github":
                url = info["download_url"]
                req = urllib.request.Request(url, headers={"User-Agent": f"SsaemDesk/{APP_VERSION}"})
                with urllib.request.urlopen(req, timeout=60) as resp:
                    total = int(resp.headers.get("Content-Length") or info.get("expected_size") or 0)
                    got = 0
                    last_ui = 0.0
                    with open(dst, "wb") as out:
                        while True:
                            chunk = resp.read(256 * 1024)
                            if not chunk:
                                break
                            out.write(chunk)
                            got += len(chunk)
                            now = time.monotonic()
                            if now - last_ui >= 0.12 or (total and got >= total):
                                last_ui = now
                                pct = int(got * 100 / total) if total > 0 else 50
                                mb_got = got / (1024 * 1024)
                                mb_tot = total / (1024 * 1024) if total > 0 else 0
                                txt = f"다운로드 중... {mb_got:.1f} / {mb_tot:.1f} MB ({pct}%)" if mb_tot else f"다운로드 중... {mb_got:.1f} MB"
                                set_progress(pct, txt)
                if os.path.getsize(dst) < 2 * 1024 * 1024:
                    raise RuntimeError("다운로드된 설치 파일 크기가 비정상적입니다.")
            else:
                set_progress(45, "공유 드라이브에서 설치 파일 복사 중...")
                shutil.copy2(info["installer_path"], dst)
                set_progress(100, "복사 완료! 자동 설치를 시작합니다...")

            set_progress(100, "자동 설치 시작 중... 잠시 후 최신 버전으로 재실행됩니다!")

            # 설치 기록 저장
            conf = self._conf()
            conf["last_installed_sig"] = info.get("sig", "")
            conf["skipped_sig"] = ""
            try:
                from google_widget import save_config
                save_config(self.app.cfg)
            except Exception:
                pass

            try:
                self.app.dock.ui(lambda: prompt_form.Close() if not prompt_form.IsDisposed else None)
            except Exception:
                pass

            creationflags = 0x00000008 | 0x00000200  # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
            subprocess.Popen(
                [dst, "/SILENT", "/SP-", "/NORESTART"],
                creationflags=creationflags,
                close_fds=True,
            )
            time.sleep(0.5)
            self.app.quit()
        except Exception as ex:
            try:
                self.app.dock.ui(lambda: prompt_form.Close() if not prompt_form.IsDisposed else None)
            except Exception:
                pass
            self._show_info_ui(f"자동 업데이트 중 오류가 발생했습니다:\n{ex}")
