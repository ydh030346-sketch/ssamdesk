# -*- coding: utf-8 -*-
"""
쌤 데스크 — 집·직장 PC 양방향 자동 동기화 & ZIP 백업/복원 (cloud_sync.py)
  - 구글 드라이브(G:\내 드라이브 등) · OneDrive · NAS 동기화 폴더 1번 지정으로 자동 동기화
  - 동기화 항목:
      1) 바탕화면 메모 (sticky_memos.json + memo_images/)
      2) 교실 도구 전체 (classroom_tools.json: 시간표, D-Day, 상용구, 학생명단, 자리/점수판, 알림장, 이지에듀)
      3) 공통 앱 설정 (enabled_items, 급식 학교, 아침활동 URL, 메신저 연동 등 — PC별 창 좌표는 보존!)
      4) 노션 디지털 교무수첩 설정 (quick_note_data/config.json)
  - 충돌 방지: 원자적 쓰기(.tmp -> replace), 직전 로컬 백업 자동 보관, 내용 해시 비교
  - 수동 ZIP 백업/복원: 언제든 단일 .zip 파일로 내보내기 & 불러오기
"""

import datetime
import hashlib
import json
import os
import shutil
import threading
import time
import zipfile

import clr
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Drawing as SD
import System.Windows.Forms as WF


SYNC_SUBDIR = "SsaemDesk_Sync"
MEMO_FILE = "sticky_memos.json"
CLASSROOM_FILE = "classroom_tools.json"
APP_CFG_SYNC_FILE = "app_settings_sync.json"
QUICKNOTE_REL = os.path.join("quick_note_data", "config.json")


def _file_sha256(path):
    if not path or not os.path.isfile(path):
        return ""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _atomic_copy(src, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    tmp = dst + f".tmp.{os.getpid()}"
    shutil.copy2(src, tmp)
    os.replace(tmp, dst)


def _atomic_write_json(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + f".tmp.{os.getpid()}"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def detect_suggested_sync_folders():
    """PC에 설치된 구글 드라이브 / OneDrive 경로를 자동 탐색해 추천 동기화 폴더를 반환합니다."""
    cands = []
    for g in (r"G:\내 드라이브", r"G:\My Drive", r"H:\내 드라이브", r"H:\My Drive"):
        if os.path.isdir(g):
            cands.append(("구글 드라이브", os.path.join(g, SYNC_SUBDIR)))
    for env_k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        od = os.environ.get(env_k, "")
        if od and os.path.isdir(od):
            p = os.path.join(od, SYNC_SUBDIR)
            if p not in [x[1] for x in cands]:
                cands.append(("OneDrive", p))
    return cands


def extract_portable_app_cfg(cfg):
    """로컬 config.json에서 PC 해상도/좌표를 제외한 공통 설정만 추출합니다."""
    w = cfg.get("widgets", {})
    meal = w.get("meal", {})
    morning = w.get("morning", {})
    return {
        "enabled_items": list(cfg.get("enabled_items", [])),
        "messenger_to_keep": bool(cfg.get("messenger_to_keep", True)),
        "schedule_suggest": bool(cfg.get("schedule_suggest", True)),
        "meal": {
            "office_code": meal.get("office_code", ""),
            "school_code": meal.get("school_code", ""),
            "school_name": meal.get("school_name", ""),
        },
        "morning_url": morning.get("url", ""),
    }


def merge_portable_app_cfg(cfg, portable):
    """공통 설정을 로컬 config.json에 병합합니다 (각 PC의 모니터 좌표/크기는 보존)."""
    if not isinstance(portable, dict):
        return False
    changed = False
    if isinstance(portable.get("enabled_items"), list) and portable["enabled_items"]:
        if cfg.get("enabled_items") != portable["enabled_items"]:
            cfg["enabled_items"] = list(portable["enabled_items"])
            changed = True
    for k in ("messenger_to_keep", "schedule_suggest"):
        if k in portable and cfg.get(k) != bool(portable[k]):
            cfg[k] = bool(portable[k])
            changed = True
    pm = portable.get("meal")
    if isinstance(pm, dict) and pm.get("school_code"):
        meal = cfg.setdefault("widgets", {}).setdefault("meal", {})
        for mk in ("office_code", "school_code", "school_name"):
            if pm.get(mk) and meal.get(mk) != pm.get(mk):
                meal[mk] = pm[mk]
                changed = True
    if portable.get("morning_url") is not None:
        morn = cfg.setdefault("widgets", {}).setdefault("morning", {})
        if morn.get("url", "") != portable.get("morning_url", ""):
            morn["url"] = portable.get("morning_url", "")
            changed = True
    return changed


class CloudSyncManager:
    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self._lock = threading.Lock()
        self._stop = False
        self._last_sync_text = ""
        self._last_push_req = 0.0
        self._thread = None

    def get_sync_cfg(self):
        sc = self.app.cfg.setdefault("cloud_sync", {
            "enabled": False,
            "folder": "",
            "sync_memo": True,
            "sync_classroom": True,
            "sync_settings": True,
            "last_sync": "",
        })
        return sc

    def get_sync_dir(self):
        sc = self.get_sync_cfg()
        folder = (sc.get("folder") or "").strip()
        if not folder:
            return ""
        return folder

    def start(self):
        if getattr(self.app, "test_mode", False):
            return
        if self._thread is not None:
            return
        self._thread = threading.Thread(target=self._bg_loop, daemon=True)
        self._thread.start()

    def stop(self):
        self._stop = True

    def notify_local_change(self):
        """로컬 데이터가 저장되었을 때 디바운스 후 클라우드로 푸시합니다."""
        sc = self.get_sync_cfg()
        if sc.get("enabled") and self.get_sync_dir():
            self._last_push_req = time.time() + 2.5

    def _bg_loop(self):
        # 시작 후 4초 뒤 초기 동기화 1회 실행
        time.sleep(4.0)
        if not self._stop:
            sc = self.get_sync_cfg()
            if sc.get("enabled") and self.get_sync_dir():
                try:
                    self.sync_now(silent=True)
                except Exception:
                    pass

        last_poll = time.time()
        while not self._stop:
            time.sleep(1.5)
            sc = self.get_sync_cfg()
            if not (sc.get("enabled") and self.get_sync_dir()):
                continue
            now = time.time()
            if self._last_push_req and now >= self._last_push_req:
                self._last_push_req = 0.0
                try:
                    self.sync_now(silent=True)
                except Exception:
                    pass
                last_poll = now
            elif now - last_poll >= 45.0:
                last_poll = now
                try:
                    self.sync_now(silent=True)
                except Exception:
                    pass

    def _backup_local_before_pull(self, local_path):
        if not os.path.isfile(local_path):
            return
        try:
            bdir = os.path.join(self.data_dir, "sync_backups")
            os.makedirs(bdir, exist_ok=True)
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            bname = f"{os.path.basename(local_path)}.{ts}.bak"
            shutil.copy2(local_path, os.path.join(bdir, bname))
            # 최근 10개만 보관
            baks = sorted(
                [os.path.join(bdir, f) for f in os.listdir(bdir) if f.endswith(".bak")],
                key=lambda p: os.path.getmtime(p),
                reverse=True,
            )
            for old in baks[10:]:
                try:
                    os.remove(old)
                except Exception:
                    pass
        except Exception:
            pass

    def _sync_single_file(self, local_path, remote_path):
        """mtime + sha256 기반으로 최신 파일을 양방향 동기화합니다. ('pulled'|'pushed'|'same')"""
        has_l = os.path.isfile(local_path)
        has_r = os.path.isfile(remote_path)
        if not has_l and not has_r:
            return "same"
        if has_l and not has_r:
            _atomic_copy(local_path, remote_path)
            return "pushed"
        if has_r and not has_l:
            _atomic_copy(remote_path, local_path)
            return "pulled"

        if _file_sha256(local_path) == _file_sha256(remote_path):
            return "same"

        lt = os.path.getmtime(local_path)
        rt = os.path.getmtime(remote_path)
        if rt > lt + 1.5:
            self._backup_local_before_pull(local_path)
            _atomic_copy(remote_path, local_path)
            return "pulled"
        else:
            _atomic_copy(local_path, remote_path)
            return "pushed"

    def _sync_memo_images(self, remote_dir):
        """바탕화면 메모에 붙여넣은 이미지 폴더(memo_images) 양방향 복사."""
        l_dir = os.path.join(self.data_dir, "memo_images")
        r_dir = os.path.join(remote_dir, "memo_images")
        pulled = pushed = 0
        if os.path.isdir(l_dir):
            os.makedirs(r_dir, exist_ok=True)
            for fn in os.listdir(l_dir):
                lp = os.path.join(l_dir, fn)
                rp = os.path.join(r_dir, fn)
                if os.path.isfile(lp) and not os.path.exists(rp):
                    _atomic_copy(lp, rp)
                    pushed += 1
        if os.path.isdir(r_dir):
            os.makedirs(l_dir, exist_ok=True)
            for fn in os.listdir(r_dir):
                rp = os.path.join(r_dir, fn)
                lp = os.path.join(l_dir, fn)
                if os.path.isfile(rp) and not os.path.exists(lp):
                    _atomic_copy(rp, lp)
                    pulled += 1
        return pulled, pushed

    def sync_now(self, silent=False):
        """클라우드 동기화 폴더와 즉시 양방향 동기화합니다."""
        with self._lock:
            sc = self.get_sync_cfg()
            rdir = self.get_sync_dir()
            if not rdir:
                return False, "동기화 폴더가 설정되지 않았습니다."
            try:
                os.makedirs(rdir, exist_ok=True)
            except Exception as ex:
                return False, f"동기화 폴더에 접근할 수 없습니다: {ex}"

            pulled_items = []
            pushed_items = []

            # 1) 바탕화면 메모
            if sc.get("sync_memo", True):
                st = self._sync_single_file(
                    os.path.join(self.data_dir, MEMO_FILE),
                    os.path.join(rdir, MEMO_FILE),
                )
                if st == "pulled":
                    pulled_items.append("메모")
                elif st == "pushed":
                    pushed_items.append("메모")
                self._sync_memo_images(rdir)

            # 2) 교실 도구 (시간표·D-Day·상용구·뽑기·자리/점수판·알림장·이지에듀)
            if sc.get("sync_classroom", True):
                st = self._sync_single_file(
                    os.path.join(self.data_dir, CLASSROOM_FILE),
                    os.path.join(rdir, CLASSROOM_FILE),
                )
                if st == "pulled":
                    pulled_items.append("시간표·교실도구")
                elif st == "pushed":
                    pushed_items.append("시간표·교실도구")

            # 3) 공통 앱 설정 (급식 학교·슬림 바 아이콘·노션 교무수첩)
            if sc.get("sync_settings", True):
                r_app = os.path.join(rdir, APP_CFG_SYNC_FILE)
                l_port = extract_portable_app_cfg(self.app.cfg)
                l_cfg_path = os.path.join(self.data_dir, "config.json")
                l_mt = os.path.getmtime(l_cfg_path) if os.path.isfile(l_cfg_path) else 0.0
                if os.path.isfile(r_app):
                    try:
                        with open(r_app, "r", encoding="utf-8") as f:
                            r_port = json.load(f)
                        r_mt = os.path.getmtime(r_app)
                        if r_port != l_port:
                            if r_mt > l_mt + 1.5:
                                if merge_portable_app_cfg(self.app.cfg, r_port):
                                    pulled_items.append("앱 설정")
                            else:
                                _atomic_write_json(r_app, l_port)
                                pushed_items.append("앱 설정")
                    except Exception:
                        _atomic_write_json(r_app, l_port)
                        pushed_items.append("앱 설정")
                else:
                    _atomic_write_json(r_app, l_port)
                    pushed_items.append("앱 설정")

                # 노션 교무수첩 설정
                st_qn = self._sync_single_file(
                    os.path.join(self.data_dir, QUICKNOTE_REL),
                    os.path.join(rdir, "quick_note_config.json"),
                )
                if st_qn == "pulled":
                    pulled_items.append("노션 교무수첩")
                elif st_qn == "pushed":
                    pushed_items.append("노션 교무수첩")

            # Pull 발생 시 실행 중인 모듈 즉시 리로드
            if pulled_items:
                self._reload_after_pull(pulled_items)

            ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            sc["last_sync"] = ts
            self._last_sync_text = ts
            if not getattr(self.app, "test_mode", False):
                self.app.schedule_save()

            if pulled_items and pushed_items:
                msg = f"동기화 완료 (가져옴: {', '.join(pulled_items)} / 올림: {', '.join(pushed_items)})"
            elif pulled_items:
                msg = f"다른 PC 변경사항 반영됨: {', '.join(pulled_items)}"
            elif pushed_items:
                msg = f"클라우드에 저장됨: {', '.join(pushed_items)}"
            else:
                msg = f"이미 최신 상태입니다 ({ts})"

            if pulled_items and silent and hasattr(self.app, "notify"):
                try:
                    self.app.notify("☁️ 쌤 데스크 자동 동기화", msg)
                except Exception:
                    pass
            return True, msg

    def _reload_after_pull(self, pulled_items):
        """클라우드에서 새 데이터를 받아온 직후 메모리 상태를 최신으로 반영합니다."""
        try:
            if "메모" in pulled_items and getattr(self.app, "sticky_memo", None):
                sm = self.app.sticky_memo
                if hasattr(sm, "reload_from_disk"):
                    sm.reload_from_disk()
                elif hasattr(sm, "load"):
                    sm.load()
            if "시간표·교실도구" in pulled_items and getattr(self.app, "classroom_tools", None):
                ct = self.app.classroom_tools
                if hasattr(ct, "load"):
                    ct.data = ct.load()
            if "앱 설정" in pulled_items and hasattr(self.app, "apply_runtime_settings"):
                self.app.apply_runtime_settings()
        except Exception:
            pass

    def export_backup_zip(self, dst_zip):
        """현재 PC의 모든 쌤 데스크 데이터를 단일 ZIP 파일로 백업합니다."""
        os.makedirs(os.path.dirname(os.path.abspath(dst_zip)), exist_ok=True)
        count = 0
        with zipfile.ZipFile(dst_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for fn in (MEMO_FILE, CLASSROOM_FILE):
                lp = os.path.join(self.data_dir, fn)
                if os.path.isfile(lp):
                    zf.write(lp, arcname=fn)
                    count += 1
            qn_p = os.path.join(self.data_dir, QUICKNOTE_REL)
            if os.path.isfile(qn_p):
                zf.write(qn_p, arcname="quick_note_config.json")
                count += 1
            port = extract_portable_app_cfg(self.app.cfg)
            zf.writestr(APP_CFG_SYNC_FILE, json.dumps(port, ensure_ascii=False, indent=2))
            count += 1
            img_dir = os.path.join(self.data_dir, "memo_images")
            if os.path.isdir(img_dir):
                for fn in os.listdir(img_dir):
                    ip = os.path.join(img_dir, fn)
                    if os.path.isfile(ip):
                        zf.write(ip, arcname=f"memo_images/{fn}")
                        count += 1
        return count

    def import_backup_zip(self, src_zip):
        """백업 ZIP 파일에서 데이터를 안전하게 복원합니다."""
        restored = []
        with zipfile.ZipFile(src_zip, "r") as zf:
            names = set(zf.namelist())
            for fn, label in ((MEMO_FILE, "메모"), (CLASSROOM_FILE, "시간표·교실도구")):
                if fn in names:
                    lp = os.path.join(self.data_dir, fn)
                    self._backup_local_before_pull(lp)
                    with open(lp, "wb") as f:
                        f.write(zf.read(fn))
                    restored.append(label)
            if "quick_note_config.json" in names:
                qp = os.path.join(self.data_dir, QUICKNOTE_REL)
                os.makedirs(os.path.dirname(qp), exist_ok=True)
                self._backup_local_before_pull(qp)
                with open(qp, "wb") as f:
                    f.write(zf.read("quick_note_config.json"))
                restored.append("노션 교무수첩")
            if APP_CFG_SYNC_FILE in names:
                port = json.loads(zf.read(APP_CFG_SYNC_FILE).decode("utf-8"))
                if merge_portable_app_cfg(self.app.cfg, port):
                    restored.append("앱 설정")
            for n in names:
                if n.startswith("memo_images/") and not n.endswith("/"):
                    out_p = os.path.join(self.data_dir, "memo_images", os.path.basename(n))
                    os.makedirs(os.path.dirname(out_p), exist_ok=True)
                    with open(out_p, "wb") as f:
                        f.write(zf.read(n))
        self._reload_after_pull(restored)
        if not getattr(self.app, "test_mode", False):
            self.app.schedule_save()
        return restored

    def open_dialog(self):
        """트레이 메뉴에서 여는 PC 간 동기화 & 백업/복원 전용 설정 창."""
        def _show():
            sc = self.get_sync_cfg()
            dlg = WF.Form()
            dlg.Text = "쌤 데스크 — PC 간 데이터 동기화 · 백업/복원"
            dlg.Size = SD.Size(520, 395)
            dlg.StartPosition = WF.FormStartPosition.CenterScreen
            dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
            dlg.MaximizeBox = False
            dlg.MinimizeBox = False
            dlg.TopMost = True
            dlg.BackColor = SD.Color.White

            lbl_h = WF.Label()
            lbl_h.Text = "집·직장 PC 간 메모·시간표·설정을 자동으로 똑같이 맞춰줍니다."
            lbl_h.Font = SD.Font("Malgun Gothic", 9.5, SD.FontStyle.Bold)
            lbl_h.ForeColor = SD.Color.FromArgb(15, 23, 42)
            lbl_h.Location = SD.Point(18, 14)
            lbl_h.Size = SD.Size(470, 22)
            dlg.Controls.Add(lbl_h)

            chk_en = WF.CheckBox()
            chk_en.Text = "동기화 폴더 자동 연동 켜기 (구글 드라이브 · OneDrive 추천)"
            chk_en.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            chk_en.ForeColor = SD.Color.FromArgb(2, 132, 199)
            chk_en.Location = SD.Point(18, 44)
            chk_en.Size = SD.Size(470, 24)
            chk_en.Checked = bool(sc.get("enabled", False))
            dlg.Controls.Add(chk_en)

            txt_dir = WF.TextBox()
            txt_dir.Font = SD.Font("Malgun Gothic", 8.8)
            txt_dir.Location = SD.Point(18, 74)
            txt_dir.Size = SD.Size(374, 24)
            txt_dir.Text = sc.get("folder", "")
            dlg.Controls.Add(txt_dir)

            btn_br = WF.Button()
            btn_br.Text = "폴더 선택"
            btn_br.Font = SD.Font("Malgun Gothic", 8.6)
            btn_br.Location = SD.Point(398, 72)
            btn_br.Size = SD.Size(90, 26)

            def _browse(s, e):
                fbd = WF.FolderBrowserDialog()
                fbd.Description = "구글 드라이브 또는 OneDrive 동기화 폴더를 선택하세요"
                if txt_dir.Text and os.path.isdir(txt_dir.Text):
                    fbd.SelectedPath = txt_dir.Text
                if fbd.ShowDialog(dlg) == WF.DialogResult.OK:
                    sel = fbd.SelectedPath
                    if os.path.basename(sel) != SYNC_SUBDIR:
                        sel = os.path.join(sel, SYNC_SUBDIR)
                    txt_dir.Text = sel
                    chk_en.Checked = True
                fbd.Dispose()

            btn_br.Click += _browse
            dlg.Controls.Add(btn_br)

            # 추천 드라이브 자동 감지 버튼
            sugs = detect_suggested_sync_folders()
            y_cur = 104
            if sugs:
                sx = 18
                for label, spath in sugs[:2]:
                    bs = WF.Button()
                    bs.Text = f"⚡ {label} 자동 지정"
                    bs.Font = SD.Font("Malgun Gothic", 8.2)
                    bs.Location = SD.Point(sx, y_cur)
                    bs.Size = SD.Size(165, 25)
                    bs.Click += (lambda p: (lambda s, e: (setattr(txt_dir, "Text", p), setattr(chk_en, "Checked", True))))(spath)
                    dlg.Controls.Add(bs)
                    sx += 174
                y_cur += 32

            # 동기화 항목 체크박스 3개
            lbl_i = WF.Label()
            lbl_i.Text = "동기화할 데이터 (각 PC의 모니터 창 위치는 그대로 유지됩니다)"
            lbl_i.Font = SD.Font("Malgun Gothic", 8.4)
            lbl_i.ForeColor = SD.Color.FromArgb(100, 116, 139)
            lbl_i.Location = SD.Point(18, y_cur + 2)
            lbl_i.Size = SD.Size(470, 18)
            dlg.Controls.Add(lbl_i)
            y_cur += 22

            chk_memo = WF.CheckBox()
            chk_memo.Text = "바탕화면 메모 (+ 붙여넣은 이미지)"
            chk_memo.Font = SD.Font("Malgun Gothic", 8.8)
            chk_memo.Location = SD.Point(22, y_cur)
            chk_memo.Size = SD.Size(460, 22)
            chk_memo.Checked = bool(sc.get("sync_memo", True))
            dlg.Controls.Add(chk_memo)
            y_cur += 24

            chk_cls = WF.CheckBox()
            chk_cls.Text = "시간표 · 학사일정 D-Day · 상용구 · 학생명단 · 자리/점수판 · 알림장"
            chk_cls.Font = SD.Font("Malgun Gothic", 8.8)
            chk_cls.Location = SD.Point(22, y_cur)
            chk_cls.Size = SD.Size(465, 22)
            chk_cls.Checked = bool(sc.get("sync_classroom", True))
            dlg.Controls.Add(chk_cls)
            y_cur += 24

            chk_set = WF.CheckBox()
            chk_set.Text = "급식 학교 · 슬림 바 아이콘 구성 · 노션 교무수첩 설정"
            chk_set.Font = SD.Font("Malgun Gothic", 8.8)
            chk_set.Location = SD.Point(22, y_cur)
            chk_set.Size = SD.Size(460, 22)
            chk_set.Checked = bool(sc.get("sync_settings", True))
            dlg.Controls.Add(chk_set)
            y_cur += 32

            lbl_st = WF.Label()
            last_t = sc.get("last_sync", "")
            lbl_st.Text = f"마지막 동기화: {last_t}" if last_t else "아직 동기화 전입니다."
            lbl_st.Font = SD.Font("Malgun Gothic", 8.4)
            lbl_st.ForeColor = SD.Color.FromArgb(15, 118, 110)
            lbl_st.Location = SD.Point(18, y_cur)
            lbl_st.Size = SD.Size(470, 20)
            dlg.Controls.Add(lbl_st)
            y_cur += 26

            # 수동 ZIP 백업 / 복원 + 지금 동기화 + 저장
            btn_exp = WF.Button()
            btn_exp.Text = "ZIP 백업 내보내기"
            btn_exp.Font = SD.Font("Malgun Gothic", 8.6)
            btn_exp.Location = SD.Point(18, y_cur)
            btn_exp.Size = SD.Size(128, 32)

            def _do_export(s, e):
                sfd = WF.SaveFileDialog()
                sfd.Filter = "ZIP 백업 파일|*.zip"
                sfd.FileName = f"쌤데스크_백업_{datetime.datetime.now().strftime('%Y%m%d')}.zip"
                if sfd.ShowDialog(dlg) == WF.DialogResult.OK:
                    try:
                        n = self.export_backup_zip(sfd.FileName)
                        lbl_st.Text = f"✓ ZIP 백업 완료 ({n}개 항목 저장됨)"
                    except Exception as ex:
                        lbl_st.Text = f"백업 오류: {ex}"
                sfd.Dispose()

            btn_exp.Click += _do_export
            dlg.Controls.Add(btn_exp)

            btn_imp = WF.Button()
            btn_imp.Text = "ZIP 백업 복원"
            btn_imp.Font = SD.Font("Malgun Gothic", 8.6)
            btn_imp.Location = SD.Point(152, y_cur)
            btn_imp.Size = SD.Size(108, 32)

            def _do_import(s, e):
                ofd = WF.OpenFileDialog()
                ofd.Filter = "ZIP 백업 파일|*.zip"
                if ofd.ShowDialog(dlg) == WF.DialogResult.OK:
                    try:
                        rest = self.import_backup_zip(ofd.FileName)
                        lbl_st.Text = f"✓ 복원 완료: {', '.join(rest) if rest else '완료'}"
                    except Exception as ex:
                        lbl_st.Text = f"복원 오류: {ex}"
                ofd.Dispose()

            btn_imp.Click += _do_import
            dlg.Controls.Add(btn_imp)

            btn_sync = WF.Button()
            btn_sync.Text = "저장 후 지금 동기화"
            btn_sync.Font = SD.Font("Malgun Gothic", 9.0, SD.FontStyle.Bold)
            btn_sync.BackColor = SD.Color.FromArgb(2, 132, 199)
            btn_sync.ForeColor = SD.Color.White
            btn_sync.FlatStyle = WF.FlatStyle.Flat
            btn_sync.Location = SD.Point(322, y_cur)
            btn_sync.Size = SD.Size(166, 32)

            def _save_and_sync(s, e):
                sc["enabled"] = bool(chk_en.Checked)
                sc["folder"] = txt_dir.Text.strip()
                sc["sync_memo"] = bool(chk_memo.Checked)
                sc["sync_classroom"] = bool(chk_cls.Checked)
                sc["sync_settings"] = bool(chk_set.Checked)
                self.app.schedule_save()
                if sc["enabled"] and sc["folder"]:
                    ok, msg = self.sync_now(silent=False)
                    lbl_st.Text = ("✓ " if ok else "오류: ") + msg
                else:
                    lbl_st.Text = "설정을 저장했습니다."

            btn_sync.Click += _save_and_sync
            dlg.Controls.Add(btn_sync)

            dlg.ShowDialog()
            dlg.Dispose()

        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_show)
