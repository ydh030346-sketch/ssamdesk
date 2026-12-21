# -*- coding: utf-8 -*-
"""
노션(Notion) 디지털 교무 수첩 범용 REST API 클라이언트
- 다중 사용자(선생님별 맞춤 노션 워크스페이스) 완벽 지원:
  1) 토큰 검증 및 연결된 페이지/데이터소스 자동 탐색 (discover_notion_workspace)
  2) 빈 노션 페이지에 교무수첩 6종 DB 원클릭 자동 생성 (provision_teacher_notebook)
  3) 사용자별 서로 다른 노션 DB 컬럼(속성) 스키마 자동 매칭 저장 (기존 4-1반 DB 100% 하위호환 포함)
"""

import datetime
import json
import os
import re
import ssl
import urllib.error
import urllib.request

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(os.environ.get("APPDATA", BASE_DIR), "GoogleWidget", "quick_note_data")
os.makedirs(DATA_DIR, exist_ok=True)

CONFIG_PATH = os.path.join(DATA_DIR, "config.json")
ROSTER_CACHE_PATH = os.path.join(DATA_DIR, "roster_cache.json")
HISTORY_PATH = os.path.join(DATA_DIR, "history.json")

SIBLING_CONFIG_PATH = os.path.join(
    os.path.expanduser("~"), "Desktop", "도안초_생기부_작성기", "data", "config.json"
)

# 새 설치본(다른 선생님 PC)에 개인 DB ID가 노출되지 않도록 기본값은 빈 문자열로 둡니다.
DEFAULT_DATA_SOURCES = {
    "roster": "",
    "observation": "",
    "attendance": "",
    "subject_creative": "",
    "counseling": "",
    "class_log": "",
}

CATEGORY_LABELS = {
    "auto": "자동",
    "observation": "관찰일지",
    "attendance": "출결사항",
    "subject": "교과누가",
    "creative": "창체누가",
    "counseling": "상담일지",
    "class_log": "수업일지",
}

NOTION_API_VERSION = "2025-09-03"
_SCHEMA_CACHE = {}


def _load_json(path, default_val):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default_val


def _save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp_path = path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def extract_notion_id(raw):
    """노션 URL 또는 UUID 문자열에서 32자리/하이픈 포맷 ID를 추출합니다."""
    s = (raw or "").strip()
    if not s:
        return ""
    m = re.search(r"([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})", s)
    if m:
        return m.group(1).lower()
    m2 = re.search(r"([0-9a-fA-F]{32})", s)
    if m2:
        h = m2.group(1).lower()
        return f"{h[:8]}-{h[8:12]}-{h[12:16]}-{h[16:20]}-{h[20:]}"
    return s


def load_config():
    default_cfg = {
        "notionApiKey": "",
        "aiProvider": "gemini",
        "aiModel": "gemini-2.5-flash",
        "aiApiKey": "",
        "useAiWhenAvailable": True,
        "hotkey": "Ctrl+Shift+Space",
        "hideAfterSave": False,
        "enterToSend": True,
        "alwaysOnTop": True,
        "opacity": 100,
        "className": "1반",
        "windowPos": None,
        "dataSources": dict(DEFAULT_DATA_SOURCES),
    }
    cfg = _load_json(CONFIG_PATH, {})
    merged = dict(default_cfg)
    merged.update(cfg)
    ds = dict(DEFAULT_DATA_SOURCES)
    if isinstance(cfg.get("dataSources"), dict):
        for k, v in cfg["dataSources"].items():
            ds[k] = extract_notion_id(v)
    merged["dataSources"] = ds

    changed = False
    if (not merged.get("notionApiKey") or not merged.get("aiApiKey")) and os.path.exists(SIBLING_CONFIG_PATH):
        sib = _load_json(SIBLING_CONFIG_PATH, {})
        if not merged.get("notionApiKey") and sib.get("notionApiKey"):
            merged["notionApiKey"] = sib["notionApiKey"].strip()
            changed = True
        if not merged.get("aiApiKey") and sib.get("apiKey"):
            merged["aiApiKey"] = sib["apiKey"].strip()
            changed = True
        if sib.get("provider") in ("gemini", "openai") and not cfg.get("aiProvider"):
            merged["aiProvider"] = sib["provider"]
            changed = True

    if changed or not os.path.exists(CONFIG_PATH):
        save_config(merged)
    return merged


def save_config(cfg):
    _save_json(CONFIG_PATH, cfg)


def load_roster_cache():
    return _load_json(ROSTER_CACHE_PATH, {"updatedAt": "", "students": []})


def load_history():
    return _load_json(HISTORY_PATH, [])


def append_history(entry):
    hist = load_history()
    hist.insert(0, entry)
    _save_json(HISTORY_PATH, hist[:100])


def remove_history_by_id(hist_id):
    hist = [h for h in load_history() if h.get("id") != hist_id]
    _save_json(HISTORY_PATH, hist)


def _rt(text):
    s = (text or "").strip()
    if not s:
        return []
    chunks = [s[i : i + 1900] for i in range(0, len(s), 1900)]
    return [{"type": "text", "text": {"content": c}} for c in chunks]


def _title_prop(text):
    s = (text or "").strip() or "-"
    return {"title": _rt(s[:1900])}


def _rich_text_prop(text):
    return {"rich_text": _rt(text)}


def _date_prop(start_date, end_date=None):
    if not start_date:
        start_date = datetime.date.today().isoformat()
    d = {"start": start_date}
    if end_date and end_date != start_date:
        d["end"] = end_date
    return {"date": d}


def _select_prop(option_name):
    if not option_name:
        return {"select": None}
    return {"select": {"name": str(option_name).strip()}}


def _relation_prop(page_ids):
    valid = []
    for pid in page_ids or []:
        clean = (pid or "").strip()
        if clean and clean not in valid:
            valid.append(clean)
    return {"relation": [{"id": pid} for pid in valid]}


def notion_request(path, api_key, method="POST", payload=None, timeout=20, api_version=None):
    clean_key = (api_key or "").strip()
    if not clean_key:
        raise ValueError("노션 API 토큰이 입력되지 않았습니다. [맞춤 설정]에서 노션 토큰을 입력해 주세요.")

    url = f"https://api.notion.com/v1/{path.lstrip('/')}"
    headers = {
        "Authorization": f"Bearer {clean_key}",
        "Notion-Version": api_version or NOTION_API_VERSION,
        "Content-Type": "application/json; charset=utf-8",
        "User-Agent": "SsaemDesk-QuickNote/3.0",
    }
    raw_body = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(url, data=raw_body, headers=headers, method=method)
    ctx = ssl.create_default_context()

    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        err_detail = ""
        try:
            err_json = json.loads(e.read().decode("utf-8"))
            err_detail = err_json.get("message", "")
        except Exception:
            pass
        if e.code == 401:
            raise RuntimeError(f"노션 인증 실패(401): 통합 토큰(ntn_... 또는 secret_...)을 확인해 주세요. ({err_detail})")
        if e.code == 404:
            raise RuntimeError(
                f"노션 페이지/데이터베이스 접근 권한이 없습니다(404). "
                f"노션 페이지 우측 상단 [...] → [연결(Connections)]에서 만든 통합을 추가해 주세요. ({err_detail})"
            )
        raise RuntimeError(f"노션 API 오류 (HTTP {e.code}): {err_detail or e.reason}")
    except urllib.error.URLError as ue:
        raise RuntimeError(f"네트워크 연결 실패: 인터넷 상태를 확인해 주세요. ({ue.reason})")


# ---------------------------------------------------------------- 노션 워크스페이스 자동 탐색 & 교무수첩 DB 자동 생성
def _extract_obj_title(obj):
    for field in ("title",):
        val = obj.get(field)
        if isinstance(val, list):
            t = "".join(x.get("plain_text", "") for x in val).strip()
            if t:
                return t
    props = obj.get("properties") or {}
    for p_val in props.values():
        if isinstance(p_val, dict) and p_val.get("type") == "title":
            arr = p_val.get("title")
            if isinstance(arr, list):
                t = "".join(x.get("plain_text", "") for x in arr).strip()
                if t:
                    return t
    return "제목 없음"


def discover_notion_workspace(api_key):
    """토큰 유효성을 검증하고 연결된 페이지 및 데이터소스(DB) 목록과 자동 매칭 결과를 반환합니다."""
    me = notion_request("users/me", api_key, method="GET")
    bot_name = me.get("name") or "Notion 통합"
    ws_name = ((me.get("bot") or {}).get("workspace_name")) or bot_name

    res = notion_request("search", api_key, method="POST", payload={"page_size": 100})
    pages = []
    sources = []
    for item in res.get("results") or []:
        obj_type = item.get("object")
        oid = item.get("id", "")
        title = _extract_obj_title(item)
        if obj_type == "data_source":
            sources.append({"id": oid, "title": title, "url": item.get("url", "")})
        elif obj_type == "database":
            # 2025-09-03 하위호환
            ds_list = item.get("data_sources") or []
            ds_id = ds_list[0]["id"] if ds_list else oid
            sources.append({"id": ds_id, "title": title, "url": item.get("url", "")})
        elif obj_type == "page":
            parent_type = (item.get("parent") or {}).get("type", "")
            # DB 행(row)이 아닌 일반 상위 페이지만 자동 생성 후보로 추천
            if parent_type in ("workspace", "page_id", "block_id"):
                pages.append({"id": oid, "title": title, "url": item.get("url", "")})

    # 제목 키워드로 6종 DB 자동 매칭
    matched = dict(DEFAULT_DATA_SOURCES)
    rules = [
        ("roster", ["명부", "학생 목록", "아동", "학생명단", "우리반"]),
        ("observation", ["관찰", "행동발달", "일상"]),
        ("attendance", ["출결", "결석", "출석"]),
        ("subject_creative", ["누가", "교과", "창체", "평가"]),
        ("counseling", ["상담", "학부모", "면담"]),
        ("class_log", ["수업일지", "수업 일지", "진도", "학급일지"]),
    ]
    for slot, keywords in rules:
        for src in sources:
            if any(kw in src["title"] for kw in keywords):
                matched[slot] = src["id"]
                break

    # 만약 매칭되지 않은 슬롯이 있는데 일반 메모용 DB가 1개 이상 있다면 첫 번째 DB로 폴백 연결 가능
    if sources and not any(matched.values()):
        first_id = sources[0]["id"]
        for slot in ("observation", "attendance", "subject_creative", "counseling", "class_log"):
            matched[slot] = first_id

    return {
        "ok": True,
        "workspaceName": ws_name,
        "botName": bot_name,
        "pages": pages[:30],
        "dataSources": sources[:40],
        "matched": matched,
    }


def _create_db_and_get_ds_id(api_key, parent_page_id, title, properties):
    """페이지 하위에 새 노션 DB를 만들고 2025-09-03 data_source_id를 반환합니다."""
    payload = {
        "parent": {"type": "page_id", "page_id": extract_notion_id(parent_page_id)},
        "title": [{"type": "text", "text": {"content": title}}],
        "properties": properties,
    }
    created = notion_request("databases", api_key, method="POST", payload=payload, api_version="2022-06-28")
    db_id = created.get("id", "")
    # 2025-09-03 버전으로 조회하여 data_source_id 획득
    db_meta = notion_request(f"databases/{db_id}", api_key, method="GET", api_version=NOTION_API_VERSION)
    ds_list = db_meta.get("data_sources") or []
    return ds_list[0]["id"] if ds_list else db_id, db_id


def provision_teacher_notebook(api_key, parent_page_id, class_name="1반"):
    """선생님이 공유한 빈 노션 페이지 안에 교무수첩 6종 DB를 한 번에 자동 생성하고 연결합니다."""
    pid = extract_notion_id(parent_page_id)
    if not pid:
        raise ValueError("교무수첩을 만들 노션 페이지를 선택하거나 페이지 링크를 입력해 주세요.")

    # 1. 아동명부
    roster_ds, roster_db_id = _create_db_and_get_ds_id(
        api_key, pid, f"📒 {class_name} 아동명부",
        {
            "이름": {"title": {}},
            "번호": {"number": {"format": "number"}},
            "비고": {"rich_text": {}},
        },
    )

    def rel_to_roster():
        return {"relation": {"database_id": roster_db_id, "single_property": {}}}

    # 2. 관찰일지
    obs_ds, _ = _create_db_and_get_ds_id(
        api_key, pid, "👓 관찰일지",
        {
            "날짜": {"title": {}},
            "관찰일": {"date": {}},
            "학생": rel_to_roster(),
            "관찰내용": {"rich_text": {}},
        },
    )

    # 3. 출결 관리
    att_ds, _ = _create_db_and_get_ds_id(
        api_key, pid, "🏥 출결 관리",
        {
            "Name": {"title": {}},
            "날짜": {"date": {}},
            "이름": rel_to_roster(),
            "결석사유": {
                "select": {
                    "options": [
                        {"name": "질병", "color": "yellow"},
                        {"name": "출석인정", "color": "green"},
                        {"name": "교외체험학습", "color": "blue"},
                        {"name": "경조사", "color": "purple"},
                        {"name": "법정전염병", "color": "orange"},
                        {"name": "미인정", "color": "red"},
                    ]
                }
            },
            "기타": {"rich_text": {}},
            "서류 수합(결석계 및 증빙)": {"checkbox": {}},
            "나이스 입력": {"checkbox": {}},
        },
    )

    # 4. 교과 및 창체 누가기록
    subj_ds, _ = _create_db_and_get_ds_id(
        api_key, pid, "📊 학생 교과 및 창체 누가기록",
        {
            "학생명": {"title": {}},
            "학생": rel_to_roster(),
            "반": {"select": {"options": [{"name": class_name, "color": "blue"}]}},
            "과목": {"select": {}},
            "평가일": {"date": {}},
            "평가유형": {"select": {}},
            "누가기록": {"rich_text": {}},
            "점수": {"number": {"format": "number"}},
            "등급": {"select": {}},
        },
    )

    # 5. 학생 상담일지
    coun_ds, _ = _create_db_and_get_ds_id(
        api_key, pid, "📕 학생 상담일지",
        {
            "날짜": {"title": {}},
            "학생": rel_to_roster(),
            "유형": {"select": {}},
            "상담방법": {"select": {"options": [{"name": "면담", "color": "green"}, {"name": "전화", "color": "blue"}, {"name": "기타", "color": "gray"}]}},
            "상담 내용": {"rich_text": {}},
        },
    )

    # 6. 수업일지
    cls_ds, _ = _create_db_and_get_ds_id(
        api_key, pid, "📙 수업일지",
        {
            "제목": {"title": {}},
            "날짜": {"date": {}},
            "과목": {"select": {}},
            "교시": {"select": {}},
            "진도 및 내용": {"rich_text": {}},
            "비고": {"rich_text": {}},
        },
    )

    ds_map = {
        "roster": roster_ds,
        "observation": obs_ds,
        "attendance": att_ds,
        "subject_creative": subj_ds,
        "counseling": coun_ds,
        "class_log": cls_ds,
    }
    _SCHEMA_CACHE.clear()
    return ds_map


# ---------------------------------------------------------------- 데이터소스 스키마 조회 및 유연한 속성 매핑
def _get_ds_schema(ds_id, api_key):
    if not ds_id:
        return {}
    if ds_id in _SCHEMA_CACHE:
        return _SCHEMA_CACHE[ds_id]
    try:
        meta = notion_request(f"data_sources/{ds_id}", api_key, method="GET")
        props = {k: v.get("type") for k, v in (meta.get("properties") or {}).items() if isinstance(v, dict)}
        _SCHEMA_CACHE[ds_id] = props
        return props
    except Exception:
        return {}


def _pick_prop(schema, ptype, preferred_names):
    """DB 스키마에서 선호 이름 중 일치하는 속성명을 찾고, 없으면 같은 타입의 첫 속성명을 반환합니다."""
    if not schema:
        return preferred_names[0] if preferred_names else None
    for nm in preferred_names:
        if schema.get(nm) == ptype:
            return nm
    for k, t in schema.items():
        if t == ptype:
            return k
    return None


def sync_roster(cfg=None):
    """노션 '아동명부'에서 학생 번호·이름·페이지 ID를 실시간 조회하여 로컬 캐시를 갱신합니다."""
    if cfg is None:
        cfg = load_config()
    api_key = (cfg.get("notionApiKey") or "").strip()
    roster_ds = (cfg.get("dataSources") or {}).get("roster", "").strip()
    if not api_key or not roster_ds:
        return []

    students = []
    cursor = None
    while True:
        body = {"page_size": 100}
        if cursor:
            body["start_cursor"] = cursor
        res = notion_request(f"data_sources/{roster_ds}/query", api_key, method="POST", payload=body)
        for pg in res.get("results") or []:
            pg_id = pg.get("id", "")
            props = pg.get("properties") or {}
            name = ""
            num = 999
            for p_name, p_val in props.items():
                p_type = p_val.get("type")
                if p_type == "title":
                    name = "".join(t.get("plain_text", "") for t in p_val.get("title", [])).strip()
                elif p_name in ("숫자", "번호", "출석번호") or p_type == "number":
                    val = p_val.get("number")
                    if isinstance(val, (int, float)):
                        num = int(val)
            if name:
                students.append({
                    "id": pg_id,
                    "num": num,
                    "name": name,
                    "givenName": name[1:] if len(name) >= 3 else name,
                    "url": pg.get("url", ""),
                })
        if not res.get("has_more") or not res.get("next_cursor"):
            break
        cursor = res["next_cursor"]

    students.sort(key=lambda s: (s["num"], s["name"]))
    cache_obj = {
        "updatedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "students": students,
    }
    _save_json(ROSTER_CACHE_PATH, cache_obj)
    return students


def get_students(cfg=None, force_refresh=False):
    if not force_refresh:
        cached = load_roster_cache().get("students") or []
        if cached:
            return cached
    try:
        return sync_roster(cfg)
    except Exception:
        return load_roster_cache().get("students") or []


def _format_dot_date(iso_date):
    try:
        parts = iso_date.split("-")
        return f"{parts[0]}.{parts[1]}.{parts[2]}."
    except Exception:
        return datetime.date.today().strftime("%Y.%m.%d.")


def _format_mmdd(iso_date):
    try:
        parts = iso_date.split("-")
        return f"{parts[1]}{parts[2]}"
    except Exception:
        return datetime.date.today().strftime("%m%d")


def _combine_polished_and_raw(polished, raw_text):
    p = (polished or "").strip()
    r = (raw_text or "").strip()
    if not p:
        return r
    if not r or p == r:
        return p
    return f"{p}\n[원문] {r}"


def _build_detail_blocks(category_label, polished, raw_text, keywords=None, extra_note=""):
    blocks = [
        {
            "object": "block",
            "type": "quote",
            "quote": {"rich_text": _rt(f"[{category_label}] {polished or raw_text}")},
        },
        {
            "object": "block",
            "type": "paragraph",
            "paragraph": {"rich_text": _rt(f"원문 메모: {raw_text}")},
        },
    ]
    if keywords:
        blocks.append({
            "object": "block",
            "type": "paragraph",
            "paragraph": {"rich_text": _rt("키워드: " + ", ".join(keywords))},
        })
    if extra_note:
        blocks.append({
            "object": "block",
            "type": "paragraph",
            "paragraph": {"rich_text": _rt(extra_note)},
        })
    return blocks


def _resolve_target_ds(ds_map, slot_name):
    ds_id = (ds_map.get(slot_name) or "").strip()
    if ds_id:
        return ds_id
    # 해당 슬롯 DB가 비어 있으면 연결된 다른 메모 DB 중 첫 번째로 안전 폴백
    for fallback_key in ("observation", "subject_creative", "class_log", "counseling", "attendance"):
        cand = (ds_map.get(fallback_key) or "").strip()
        if cand:
            return cand
    raise ValueError("연결된 노션 교무수첩 데이터베이스가 없습니다. [쌤 데스크 맞춤 설정]에서 노션 DB를 연결해 주세요.")


def create_notion_entries(record, cfg=None):
    """선생님별 노션 DB 스키마를 자동으로 감지하여 안전하게 기록을 생성합니다."""
    if cfg is None:
        cfg = load_config()
    api_key = cfg.get("notionApiKey", "")
    ds_map = cfg.get("dataSources") or {}

    cat = record.get("category", "observation")
    start_date = record.get("date") or datetime.date.today().isoformat()
    end_date = record.get("endDate") or None
    students = record.get("students") or []
    raw_text = (record.get("rawText") or "").strip()
    polished = (record.get("polishedText") or "").strip()
    summary = (record.get("summary") or "").strip()
    keywords = record.get("keywords") or []

    created_pages = []

    if cat == "observation":
        ds_id = _resolve_target_ds(ds_map, "observation")
        sc = _get_ds_schema(ds_id, api_key)
        title_str = _format_dot_date(start_date)
        combined_text = _combine_polished_and_raw(polished, raw_text)

        props = {}
        t_col = _pick_prop(sc, "title", ["날짜", "제목", "이름", "Name"])
        if t_col is not None:
            props[t_col] = _title_prop(title_str)
        d_col = _pick_prop(sc, "date", ["관찰일", "날짜", "일자"])
        if d_col:
            props[d_col] = _date_prop(start_date, end_date)
        r_col = _pick_prop(sc, "relation", ["학생", "이름", "아동"])
        if r_col and any(s.get("id") for s in students):
            props[r_col] = _relation_prop([s["id"] for s in students if s.get("id")])
        txt_col = _pick_prop(sc, "rich_text", ["관찰내용", "내용", "기록", "메모"])
        if txt_col:
            props[txt_col] = _rich_text_prop(combined_text)

        res = notion_request("pages", api_key, method="POST", payload={
            "parent": {"data_source_id": ds_id},
            "properties": props,
            "children": _build_detail_blocks("관찰일지", polished, raw_text, keywords),
        })
        created_pages.append({
            "id": res.get("id", ""),
            "url": res.get("url", ""),
            "title": f"{title_str} ({', '.join(s['name'] for s in students) or '미지정'})",
        })

    elif cat == "attendance":
        ds_id = _resolve_target_ds(ds_map, "attendance")
        sc = _get_ds_schema(ds_id, api_key)
        mmdd = _format_mmdd(start_date)
        reason = record.get("attendanceReason") or "질병"
        if reason not in ("질병", "미인정", "교외체험학습", "법정전염병", "경조사", "출석인정"):
            reason = "질병"
        etc_note = (record.get("attendanceDetail") or summary or polished or raw_text).strip()
        doc_submitted = bool(record.get("docSubmitted", False))
        neis_done = bool(record.get("neisEntered", False))

        targets = students if students else [{"id": "", "name": "미지정"}]
        for st in targets:
            row_title = f"{mmdd}_{st['name']}"
            props = {}
            t_col = _pick_prop(sc, "title", ["Name", "제목", "이름", "날짜"])
            if t_col is not None:
                props[t_col] = _title_prop(row_title)
            d_col = _pick_prop(sc, "date", ["날짜", "결석일", "일자"])
            if d_col:
                props[d_col] = _date_prop(start_date, end_date)
            s_col = _pick_prop(sc, "select", ["결석사유", "사유", "구분"])
            if s_col:
                props[s_col] = _select_prop(reason)
            txt_col = _pick_prop(sc, "rich_text", ["기타", "내용", "사유상세", "비고"])
            if txt_col:
                props[txt_col] = _rich_text_prop(etc_note)
            if sc.get("서류 수합(결석계 및 증빙)") == "checkbox":
                props["서류 수합(결석계 및 증빙)"] = {"checkbox": doc_submitted}
            if sc.get("나이스 입력") == "checkbox":
                props["나이스 입력"] = {"checkbox": neis_done}
            r_col = _pick_prop(sc, "relation", ["이름", "학생", "아동"])
            if r_col and st.get("id"):
                props[r_col] = _relation_prop([st["id"]])

            res = notion_request("pages", api_key, method="POST", payload={
                "parent": {"data_source_id": ds_id},
                "properties": props,
                "children": _build_detail_blocks(f"출결 · {reason}", etc_note, raw_text, keywords),
            })
            created_pages.append({"id": res.get("id", ""), "url": res.get("url", ""), "title": row_title})

    elif cat in ("subject", "creative"):
        ds_id = _resolve_target_ds(ds_map, "subject_creative")
        sc = _get_ds_schema(ds_id, api_key)
        if cat == "creative":
            sub_area = record.get("creativeArea") or "창체(자율)"
            if not sub_area.startswith("창체"):
                sub_area = f"창체({sub_area})"
            subject_val = sub_area
            eval_type = record.get("evalType") or "창체누가기록"
        else:
            subject_val = record.get("subject") or "교과통합"
            eval_type = record.get("evalType") or "수업관찰"

        class_name = cfg.get("className") or "1반"
        score_val = record.get("score")
        grade_val = record.get("grade")
        combined_text = _combine_polished_and_raw(polished, raw_text)
        short_topic = summary or subject_val

        targets = students if students else [{"id": "", "name": "학급공통"}]
        for st in targets:
            row_title = f"{st['name']} – {short_topic}" if short_topic not in st["name"] else st["name"]
            props = {}
            t_col = _pick_prop(sc, "title", ["학생명", "제목", "이름", "Name"])
            if t_col is not None:
                props[t_col] = _title_prop(row_title)
            if sc.get("반") == "select":
                props["반"] = _select_prop(class_name)
            if sc.get("과목") == "select":
                props["과목"] = _select_prop(subject_val)
            d_col = _pick_prop(sc, "date", ["평가일", "날짜", "일자"])
            if d_col:
                props[d_col] = _date_prop(start_date, end_date)
            if sc.get("평가유형") == "select":
                props["평가유형"] = _select_prop(eval_type)
            txt_col = _pick_prop(sc, "rich_text", ["누가기록", "내용", "기록"])
            if txt_col:
                props[txt_col] = _rich_text_prop(combined_text)
            r_col = _pick_prop(sc, "relation", ["학생", "이름", "아동"])
            if r_col and st.get("id"):
                props[r_col] = _relation_prop([st["id"]])
            if isinstance(score_val, (int, float)) and sc.get("점수") == "number":
                props["점수"] = {"number": float(score_val)}
            if grade_val in ("A+", "A", "B+", "B", "C+", "C", "D+", "D", "F") and sc.get("등급") == "select":
                props["등급"] = _select_prop(grade_val)

            res = notion_request("pages", api_key, method="POST", payload={
                "parent": {"data_source_id": ds_id},
                "properties": props,
                "children": _build_detail_blocks(
                    f"{'창체' if cat == 'creative' else '교과'} 누가기록 · {subject_val}",
                    polished, raw_text, keywords,
                ),
            })
            created_pages.append({"id": res.get("id", ""), "url": res.get("url", ""), "title": row_title})

    elif cat == "counseling":
        ds_id = _resolve_target_ds(ds_map, "counseling")
        sc = _get_ds_schema(ds_id, api_key)
        title_str = _format_dot_date(start_date)
        c_type = record.get("counselingType") or "기타"
        if c_type not in ("문제행동", "학교폭력", "성", "대인관계", "성격", "진로", "가정", "기타"):
            c_type = "기타"
        c_method = record.get("counselingMethod") or "면담"
        if c_method not in ("전화", "면담", "기타"):
            c_method = "면담"

        cell_summary = summary or polished or raw_text
        if polished and summary and polished != summary:
            cell_text = f"{summary} — {polished}"
        else:
            cell_text = _combine_polished_and_raw(polished or cell_summary, raw_text)

        props = {}
        t_col = _pick_prop(sc, "title", ["날짜", "제목", "이름", "Name"])
        if t_col is not None:
            props[t_col] = _title_prop(title_str)
        r_col = _pick_prop(sc, "relation", ["학생", "📒 2026. 질문 타이거즈(4-1반) 아동 명부", "이름", "아동"])
        if r_col and any(s.get("id") for s in students):
            props[r_col] = _relation_prop([s["id"] for s in students if s.get("id")])
        if sc.get("유형") == "select":
            props["유형"] = _select_prop(c_type)
        if sc.get("상담방법") == "select":
            props["상담방법"] = _select_prop(c_method)
        txt_col = _pick_prop(sc, "rich_text", ["상담 내용", "상담내용", "내용", "기록"])
        if txt_col:
            props[txt_col] = _rich_text_prop(cell_text)
        d_col = _pick_prop(sc, "date", ["상담일", "날짜", "일자"])
        if d_col:
            props[d_col] = _date_prop(start_date, end_date)

        res = notion_request("pages", api_key, method="POST", payload={
            "parent": {"data_source_id": ds_id},
            "properties": props,
            "children": _build_detail_blocks(
                f"학생 상담일지 ({c_method} · {c_type})",
                polished, raw_text, keywords,
                extra_note=f"참석/대상 학생: {', '.join(s['name'] for s in students) or '미지정'}",
            ),
        })
        created_pages.append({
            "id": res.get("id", ""),
            "url": res.get("url", ""),
            "title": f"{title_str} 상담 ({', '.join(s['name'] for s in students) or '미지정'})",
        })

    elif cat == "class_log":
        ds_id = _resolve_target_ds(ds_map, "class_log")
        sc = _get_ds_schema(ds_id, api_key)
        subj = record.get("subject") or ""
        period = record.get("period") or ""
        title_val = subj or summary or "수업 기록"

        props = {}
        t_col = _pick_prop(sc, "title", ["제목", "", "과목명", "Name"])
        if t_col is not None:
            props[t_col] = _title_prop(title_val)
        d_col = _pick_prop(sc, "date", ["날짜", "수업일", "일자"])
        if d_col:
            props[d_col] = _date_prop(start_date, end_date)
        txt_col = _pick_prop(sc, "rich_text", ["진도 및 내용", "내용", "수업내용"])
        if txt_col:
            props[txt_col] = _rich_text_prop(polished or raw_text)
        if sc.get("비고") == "rich_text":
            props["비고"] = _rich_text_prop(
                record.get("extraNote") or (f"[원문] {raw_text}" if polished and polished != raw_text else "")
            )
        if subj and sc.get("과목") == "select":
            props["과목"] = _select_prop(subj)
        if period in ("1교시", "2교시", "3교시", "4교시", "5교시", "6교시") and sc.get("교시") == "select":
            props["교시"] = _select_prop(period)

        res = notion_request("pages", api_key, method="POST", payload={
            "parent": {"data_source_id": ds_id},
            "properties": props,
            "children": _build_detail_blocks("수업일지", polished, raw_text, keywords),
        })
        created_pages.append({
            "id": res.get("id", ""),
            "url": res.get("url", ""),
            "title": f"{start_date} {period} {title_val}".strip(),
        })
    else:
        raise ValueError(f"지원하지 않는 분류입니다: {cat}")

    hist_entry = {
        "id": datetime.datetime.now().strftime("%Y%m%d%H%M%S%f"),
        "savedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "category": cat,
        "categoryLabel": CATEGORY_LABELS.get(cat, cat),
        "students": [s["name"] for s in students],
        "date": start_date,
        "summary": summary or (polished[:40] if polished else raw_text[:40]),
        "polishedText": polished,
        "rawText": raw_text,
        "engine": record.get("engine", "smart"),
        "pages": created_pages,
    }
    append_history(hist_entry)
    return hist_entry


def archive_notion_pages(page_ids, cfg=None):
    if cfg is None:
        cfg = load_config()
    api_key = cfg.get("notionApiKey", "")
    for pid in page_ids or []:
        if pid:
            notion_request(f"pages/{pid}", api_key, method="PATCH", payload={"archived": True})
