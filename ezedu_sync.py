# -*- coding: utf-8 -*-
"""
쌤 데스크 — 이지에듀(EzEdu) & 이지에듀투게더 연동 모듈 (ezedu_sync.py)
  1. 이지에듀투게더 → 구글 캘린더 iCal(.ics) 일정 자동 가져오기 (D-Day 연동)
  2. 이지에듀 엑셀(.xlsx / .csv) 순수 파이썬 파서 (추가 라이브러리 불필요):
     - 연간시간표 불러오기 (이번 주 월~금 자동 매칭)
     - 진도표 불러오기 (교과 · 단원 · 차시 · 학습주제 자동 인식)
     - 시수표 불러오기 (교과별 기준시수 · 누적시수 · 편차 자동 인식)
"""

import csv
import datetime
import io
import os
import re
import struct
import urllib.request
import uuid
import xml.etree.ElementTree as ET
import zipfile
import zlib


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 구글 캘린더 / 이지에듀투게더 iCal (.ics) 파서
# ═══════════════════════════════════════════════════════════════════════════════
def _unfold_ics_lines(raw_text):
    """RFC 5545 줄바꿈(CRLF + 공백/탭)을 한 줄로 합칩니다."""
    raw_text = raw_text.replace("\r\n", "\n").replace("\r", "\n")
    out = []
    for line in raw_text.split("\n"):
        if line.startswith((" ", "\t")) and out:
            out[-1] += line[1:]
        else:
            out.append(line)
    return out


def parse_ics_events(raw_text, days_ahead=180):
    """iCal(.ics) 텍스트에서 오늘~향후 days_ahead일간의 일정을 D-Day 형식으로 추출합니다."""
    today = datetime.date.today()
    end_dt = today + datetime.timedelta(days=days_ahead)
    lines = _unfold_ics_lines(raw_text)

    items = []
    seen = set()
    in_event = False
    cur_summary = ""
    cur_date = None

    for line in lines:
        if line == "BEGIN:VEVENT":
            in_event = True
            cur_summary = ""
            cur_date = None
            continue
        if line == "END:VEVENT":
            if in_event and cur_summary and cur_date:
                if today <= cur_date <= end_dt:
                    d_str = cur_date.isoformat()
                    k = (d_str, cur_summary)
                    if k not in seen:
                        seen.add(k)
                        items.append({
                            "id": f"ics_{d_str.replace('-', '')}_{abs(hash(cur_summary)) % 100000}",
                            "date": d_str,
                            "title": cur_summary,
                            "source": "투게더/구글",
                        })
            in_event = False
            continue
        if not in_event:
            continue

        if line.startswith("SUMMARY"):
            parts = line.split(":", 1)
            if len(parts) == 2:
                val = parts[1].replace("\\,", ",").replace("\\n", " ").replace("\\;", ";").strip()
                cur_summary = val
        elif line.startswith("DTSTART"):
            parts = line.split(":", 1)
            if len(parts) == 2:
                m = re.match(r"(\d{4})(\d{2})(\d{2})", parts[1].strip())
                if m:
                    try:
                        cur_date = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                    except Exception:
                        cur_date = None

    items.sort(key=lambda x: x["date"])
    return items


def fetch_ics_schedule(url_or_path, days_ahead=180, timeout=10):
    """웹 URL(https://...basic.ics) 또는 로컬 .ics 파일에서 학사/행사일정을 불러옵니다."""
    src = (url_or_path or "").strip().strip('"')
    if not src:
        raise ValueError("구글 캘린더 / 투게더 .ics 주소 또는 파일을 입력해 주세요.")

    if os.path.isfile(src):
        with open(src, "r", encoding="utf-8", errors="replace") as f:
            raw = f.read()
    elif src.lower().startswith(("http://", "https://")):
        req = urllib.request.Request(src, headers={"User-Agent": "SsaemDesk/6.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    else:
        raise ValueError("올바른 https:// .ics 주소 또는 로컬 .ics 파일 경로가 아닙니다.")

    return parse_ics_events(raw, days_ahead=days_ahead)


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 순수 파이썬 엑셀(.xlsx) & CSV 리더 (외부 패키지 0개)
# ═══════════════════════════════════════════════════════════════════════════════
def _col_letters_to_index(letters):
    idx = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _excel_serial_to_date(val):
    """엑셀 날짜 일련번호(예: 46377 -> 2026-12-21)를 date로 변환합니다."""
    try:
        n = float(val)
        if 35000 <= n <= 60000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))
    except Exception:
        pass
    return None


# ═══════════════════════════════════════════════════════════════════════════════
# 2-B. 순수 파이썬 한글(.hwpx / .hwp 5.0) 표 추출기 (한컴오피스 없이 0.02초 파싱)
# ═══════════════════════════════════════════════════════════════════════════════
def _read_hwpx_tables(path):
    """HWPX (ZIP + OWPML XML)에서 모든 표(<tbl>)를 [(table_name, rows), ...]로 추출합니다."""
    tables = []
    with zipfile.ZipFile(path, "r") as zf:
        sec_files = sorted(
            [n for n in zf.namelist() if re.match(r"Contents/section\d+\.xml$", n, re.IGNORECASE)],
            key=lambda x: int(re.findall(r"\d+", x)[-1]),
        )
        t_idx = 0
        for sf in sec_files:
            root = ET.fromstring(zf.read(sf))
            for el in root.iter():
                tag = el.tag.split("}")[-1]
                if tag != "tbl":
                    continue
                t_idx += 1
                rows = []
                for tr in el:
                    if tr.tag.split("}")[-1] != "tr":
                        continue
                    row_cells = []
                    for tc in tr:
                        if tc.tag.split("}")[-1] != "tc":
                            continue
                        paras = []
                        for p in tc.iter():
                            if p.tag.split("}")[-1] == "p":
                                p_txt = "".join(
                                    t.text or "" for t in p.iter() if t.tag.split("}")[-1] == "t"
                                ).strip()
                                if p_txt:
                                    paras.append(p_txt)
                        row_cells.append("\n".join(paras).strip())
                    if any(row_cells):
                        rows.append(row_cells)
                if rows:
                    tables.append((f"HWPX_Table{t_idx}", rows))
    return tables


def _read_ole2_streams(path):
    """최소 순수 파이썬 OLE2/CFBF 리더: HWP 5.0의 FileHeader 및 BodyText/Section* 스트림을 읽습니다."""
    with open(path, "rb") as f:
        data = f.read()
    if len(data) < 512 or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("올바른 HWP 5.0 파일이 아닙니다.")

    sector_shift = struct.unpack_from("<H", data, 30)[0]
    mini_shift = struct.unpack_from("<H", data, 32)[0]
    sec_size = 1 << sector_shift
    mini_size = 1 << mini_shift
    dir_start = struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    mini_fat_start = struct.unpack_from("<I", data, 60)[0]
    difat_start = struct.unpack_from("<I", data, 68)[0]
    difat_count = struct.unpack_from("<I", data, 72)[0]

    def sec_off(sid):
        return (sid + 1) * sec_size

    # FAT 섹터 목록 (헤더 내 109개 + DIFAT 체인)
    fat_secs = [s for s in struct.unpack_from("<109I", data, 76) if s < 0xFFFFFFFC]
    cur_difat = difat_start
    for _ in range(difat_count):
        if cur_difat >= 0xFFFFFFFC:
            break
        off = sec_off(cur_difat)
        cnt = sec_size // 4 - 1
        vals = struct.unpack_from(f"<{cnt}I", data, off)
        fat_secs.extend(s for s in vals if s < 0xFFFFFFFC)
        cur_difat = struct.unpack_from("<I", data, off + cnt * 4)[0]

    fat = []
    for fs in fat_secs:
        off = sec_off(fs)
        if off + sec_size <= len(data):
            fat.extend(struct.unpack_from(f"<{sec_size // 4}I", data, off))

    def read_chain(start_sid, expected_len=None):
        buf = bytearray()
        sid = start_sid
        visited = set()
        while sid < 0xFFFFFFFC and sid not in visited:
            visited.add(sid)
            off = sec_off(sid)
            if off + sec_size > len(data):
                break
            buf.extend(data[off : off + sec_size])
            if expected_len is not None and len(buf) >= expected_len:
                return bytes(buf[:expected_len])
            if sid >= len(fat):
                break
            sid = fat[sid]
        return bytes(buf[:expected_len] if expected_len is not None else buf)

    # 디렉터리 엔트리 파싱
    dir_bytes = read_chain(dir_start)
    entries = []
    for pos in range(0, len(dir_bytes), 128):
        ent = dir_bytes[pos : pos + 128]
        if len(ent) < 128:
            break
        name_len = struct.unpack_from("<H", ent, 64)[0]
        etype = ent[66]
        if etype == 0 or name_len < 2 or name_len > 64:
            continue
        name = ent[: name_len - 2].decode("utf-16le", errors="ignore")
        start_sid = struct.unpack_from("<I", ent, 116)[0]
        size = struct.unpack_from("<I", ent, 120)[0]
        entries.append((name, etype, start_sid, size))

    # Mini-FAT / Mini-Stream 준비
    mini_stream = b""
    mini_fat = []
    if entries and entries[0][1] == 5:  # Root Entry
        mini_stream = read_chain(entries[0][2], entries[0][3])
    if mini_fat_start < 0xFFFFFFFC:
        mf_bytes = read_chain(mini_fat_start)
        mini_fat = list(struct.unpack_from(f"<{len(mf_bytes) // 4}I", mf_bytes, 0))

    def read_mini_chain(start_sid, expected_len):
        buf = bytearray()
        sid = start_sid
        visited = set()
        while sid < 0xFFFFFFFC and sid not in visited:
            visited.add(sid)
            off = sid * mini_size
            if off + mini_size > len(mini_stream):
                break
            buf.extend(mini_stream[off : off + mini_size])
            if len(buf) >= expected_len:
                return bytes(buf[:expected_len])
            if sid >= len(mini_fat):
                break
            sid = mini_fat[sid]
        return bytes(buf[:expected_len])

    streams = {}
    for name, etype, start_sid, size in entries:
        if etype != 2:  # Stream only
            continue
        if size < mini_cutoff and mini_stream and mini_fat:
            streams[name] = read_mini_chain(start_sid, size)
        else:
            streams[name] = read_chain(start_sid, size)
    return streams


def _decode_hwp_para_text(payload):
    """HWP 5.0 HWPTAG_PARA_TEXT(67) 바이너리에서 제어 문자를 건너뛰고 순수 텍스트를 추출합니다."""
    out = []
    i = 0
    n = len(payload)
    # 16바이트(8 UTF-16 code units)를 차지하는 확장/인라인 제어 코드
    ext_codes = {1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23}
    while i + 1 < n:
        code = struct.unpack_from("<H", payload, i)[0]
        if code in ext_codes:
            i += 16
            continue
        if code in (10, 13):
            out.append("\n")
            i += 2
            continue
        if code == 9:
            out.append(" ")
            i += 2
            continue
        if code < 32:
            i += 2
            continue
        out.append(chr(code))
        i += 2
    return "".join(out).strip()


def _read_hwp_tables(path):
    """HWP 5.0 바이너리 파일에서 모든 표(HWPTAG_TABLE=77)를 [(table_name, rows), ...]로 추출합니다."""
    streams = _read_ole2_streams(path)
    header = streams.get("FileHeader", b"")
    compressed = bool(len(header) >= 40 and (struct.unpack_from("<I", header, 36)[0] & 1))

    sec_names = sorted(
        [k for k in streams.keys() if re.match(r"^Section\d+$", k)],
        key=lambda x: int(re.findall(r"\d+", x)[-1]),
    )
    tables = []
    t_idx = 0

    for sn in sec_names:
        raw = streams[sn]
        if compressed:
            try:
                raw = zlib.decompress(raw, -15)
            except Exception:
                continue

        # 레코드 스트림 파싱
        recs = []
        pos = 0
        n = len(raw)
        while pos + 4 <= n:
            hdr = struct.unpack_from("<I", raw, pos)[0]
            pos += 4
            tag_id = hdr & 0x3FF
            level = (hdr >> 10) & 0x3FF
            size = (hdr >> 20) & 0xFFF
            if size == 0xFFF:
                if pos + 4 > n:
                    break
                size = struct.unpack_from("<I", raw, pos)[0]
                pos += 4
            if pos + size > n:
                break
            recs.append((tag_id, level, raw[pos : pos + size]))
            pos += size

        # 표(77) → 셀 목록(72) → 문단 텍스트(67) 복원
        idx = 0
        while idx < len(recs):
            tag_id, level, payload = recs[idx]
            if tag_id == 77 and len(payload) >= 22:
                row_cnt = struct.unpack_from("<H", payload, 4)[0]
                col_cnt = struct.unpack_from("<H", payload, 6)[0]
                row_cell_counts = []
                if len(payload) >= 22 + row_cnt * 2:
                    row_cell_counts = list(struct.unpack_from(f"<{row_cnt}H", payload, 22))
                else:
                    row_cell_counts = [col_cnt] * row_cnt
                total_cells = sum(row_cell_counts)

                cells = []
                j = idx + 1
                cur_cell = None
                while j < len(recs):
                    t2, lv2, p2 = recs[j]
                    if lv2 < level:
                        break
                    if t2 == 72 and lv2 == level:
                        if cur_cell is not None:
                            cells.append("\n".join(cur_cell).strip())
                            if len(cells) >= total_cells:
                                break
                        cur_cell = []
                    elif t2 == 67 and cur_cell is not None:
                        txt = _decode_hwp_para_text(p2)
                        if txt:
                            cur_cell.append(txt)
                    j += 1
                if cur_cell is not None and len(cells) < total_cells:
                    cells.append("\n".join(cur_cell).strip())

                if cells:
                    t_idx += 1
                    rows = []
                    cpos = 0
                    for rc in row_cell_counts:
                        r_slice = cells[cpos : cpos + rc]
                        cpos += rc
                        if any(r_slice):
                            rows.append(r_slice)
                    if rows:
                        tables.append((f"HWP_Table{t_idx}", rows))
                idx = j
                continue
            idx += 1

    return tables


def read_spreadsheet_sheets(path):
    """
    .hwp, .hwpx, .xlsx, .csv 파일을 읽어 [(sheet_name, [[cell, ...], ...]), ...] 리스트로 반환합니다.
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == ".hwpx":
        tables = _read_hwpx_tables(path)
        if not tables:
            raise ValueError("HWPX 파일 안에서 표를 찾지 못했습니다.")
        return tables

    if ext == ".hwp":
        tables = _read_hwp_tables(path)
        if not tables:
            raise ValueError("HWP 파일 안에서 표를 찾지 못했습니다.\n(암호화되었거나 배포용 문서라면 한글에서 .hwpx 또는 .xlsx로 저장 후 불러와 주세요!)")
        return tables

    if ext == ".csv":
        for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
            try:
                with open(path, "r", encoding=enc) as f:
                    rows = list(csv.reader(f))
                return [("CSV", rows)]
            except Exception:
                continue
        raise ValueError("CSV 파일을 읽을 수 없습니다.")

    if ext != ".xlsx":
        raise ValueError("지원 형식은 .hwp, .hwpx, .xlsx, .csv 입니다.")

    sheets = []
    with zipfile.ZipFile(path, "r") as zf:
        # 1) 공유 문자열 테이블(sharedStrings.xml) 파싱
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    texts = []
                    for t in si.iter():
                        if t.tag.endswith("}t") or t.tag == "t":
                            if t.text:
                                texts.append(t.text)
                    shared.append("".join(texts))

        # 2) 시트 목록(workbook.xml)
        sheet_names = []
        if "xl/workbook.xml" in zf.namelist():
            wb = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wb.iter():
                if sh.tag.endswith("}sheet") or sh.tag == "sheet":
                    nm = sh.attrib.get("name", f"Sheet{len(sheet_names)+1}")
                    sheet_names.append(nm)

        ws_files = sorted(
            [n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)],
            key=lambda x: int(re.findall(r"\d+", x)[-1]),
        )

        for idx, wf in enumerate(ws_files):
            sname = sheet_names[idx] if idx < len(sheet_names) else f"Sheet{idx+1}"
            root = ET.fromstring(zf.read(wf))
            rows = []
            for row_el in root.iter():
                if not (row_el.tag.endswith("}row") or row_el.tag == "row"):
                    continue
                row_map = {}
                max_c = -1
                for c_el in row_el:
                    if not (c_el.tag.endswith("}c") or c_el.tag == "c"):
                        continue
                    ref = c_el.attrib.get("r", "")
                    m = re.match(r"([A-Za-z]+)", ref)
                    ci = _col_letters_to_index(m.group(1)) if m else (max_c + 1)
                    max_c = max(max_c, ci)
                    ctype = c_el.attrib.get("t", "")
                    val = ""
                    if ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.iter() if t.tag.endswith("}t") or t.tag == "t")
                    else:
                        v_el = next((ch for ch in c_el if ch.tag.endswith("}v") or ch.tag == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            raw_v = v_el.text
                            if ctype == "s":
                                try:
                                    val = shared[int(raw_v)]
                                except Exception:
                                    val = raw_v
                            else:
                                val = raw_v
                    row_map[ci] = str(val).strip()
                if max_c >= 0:
                    rows.append([row_map.get(i, "") for i in range(max_c + 1)])
            sheets.append((sname, rows))
    return sheets


# ═══════════════════════════════════════════════════════════════════════════════
# 3. 이지에듀 양식별 스마트 파서 (연간시간표 · 진도표 · 시수표)
# ═══════════════════════════════════════════════════════════════════════════════
def _try_parse_date(cell):
    s = (cell or "").strip()
    if not s:
        return None
    d = _excel_serial_to_date(s)
    if d:
        return d
    m = re.search(r"(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})", s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception:
            pass
    m2 = re.search(r"(\d{1,2})\s*[-./월]\s*(\d{1,2})", s)
    if m2:
        try:
            return datetime.date(datetime.date.today().year, int(m2.group(1)), int(m2.group(2)))
        except Exception:
            pass
    return None


def parse_ezedu_timetable(path):
    """
    이지에듀 연간/주간 시간표 엑셀에서 월~금 1~6교시 시간표를 추출합니다.
    - 이번 주 날짜 열이 있으면 이번 주 우선, 없으면 요일(월~금) 헤더 기준 추출.
    """
    sheets = read_spreadsheet_sheets(path)
    today = datetime.date.today()
    wd = today.weekday()
    monday = today - datetime.timedelta(days=wd) if wd < 5 else today + datetime.timedelta(days=7 - wd)
    week_dates = {monday + datetime.timedelta(days=d): d for d in range(5)}

    grid = {str(d): {} for d in range(5)}

    for _, rows in sheets:
        # 패턴 A: 헤더 행에 월/화/수/목/금 또는 이번 주 날짜가 있는 표
        for r_idx, row in enumerate(rows[:40]):
            day_cols = {}
            for c_idx, cell in enumerate(row):
                cs = (cell or "").strip()
                dt = _try_parse_date(cs)
                if dt in week_dates:
                    day_cols[week_dates[dt]] = c_idx
                    continue
                for d_i, w_kr in enumerate(["월", "화", "수", "목", "금"]):
                    if cs in (w_kr, f"{w_kr}요일") or cs.startswith(f"{w_kr}(") or cs.startswith(f"{w_kr}요일("):
                        day_cols.setdefault(d_i, c_idx)
            if len(day_cols) >= 3:
                for sub_r in rows[r_idx + 1 : r_idx + 14]:
                    row_txt = " ".join(sub_r[:3])
                    pm = re.search(r"([1-6])\s*교시|^([1-6])$", (sub_r[0] if sub_r else "").strip())
                    if not pm:
                        pm = re.search(r"([1-6])\s*교시", row_txt)
                    if not pm:
                        continue
                    p_num = pm.group(1) or pm.group(2)
                    for d_i, c_i in day_cols.items():
                        if c_i < len(sub_r):
                            val = sub_r[c_i].strip().splitlines()[0].strip()
                            # "국어(윤동희)" 같은 교사명 괄호는 깔끔하게 정리
                            val = re.sub(r"\([^)]*\)", "", val).strip()
                            if val and val not in ("-", "·", "성탄절", "공휴일", "휴업일"):
                                grid[str(d_i)][p_num] = val
                if any(grid[str(d)] for d in range(5)):
                    return grid

        # 패턴 B: 세로 날짜 목록(행마다 날짜 + 1교시..6교시 열)
        for r_idx, row in enumerate(rows):
            if not row:
                continue
            dt = _try_parse_date(row[0]) or (len(row) > 1 and _try_parse_date(row[1]))
            if dt in week_dates:
                d_i = week_dates[dt]
                # 날짜 다음 열부터 1~6교시로 읽기
                start_c = 1 if _try_parse_date(row[0]) else 2
                # 요일 열이 끼어 있으면 한 칸 건너뜀
                if start_c < len(row) and row[start_c].strip() in ("월", "화", "수", "목", "금"):
                    start_c += 1
                for p in range(1, 7):
                    ci = start_c + (p - 1)
                    if ci < len(row):
                        val = re.sub(r"\([^)]*\)", "", row[ci].strip()).strip()
                        if val and val not in ("-", "·"):
                            grid[str(d_i)][str(p)] = val

    if not any(grid[str(d)] for d in range(5)):
        raise ValueError("엑셀에서 월~금 시간표 영역을 찾지 못했습니다.\n(월·화·수·목·금 헤더와 1~6교시가 포함된 시트를 확인해 주세요)")
    return grid


def parse_ezedu_progress(path):
    """
    이지에듀 진도표 엑셀에서 [과목, 단원, 차시, 학습주제, 날짜] 목록을 추출합니다.
    """
    sheets = read_spreadsheet_sheets(path)
    items = []

    for sname, rows in sheets:
        hdr_idx = -1
        col_subj = col_unit = col_chasi = col_topic = col_date = -1

        for r_idx, row in enumerate(rows[:25]):
            joined = " ".join(row)
            if any(k in joined for k in ("단원", "차시", "학습주제", "학습내용", "진도", "교과")):
                for c_idx, cell in enumerate(row):
                    c = cell.replace(" ", "")
                    if col_subj < 0 and any(k in c for k in ("교과", "과목")):
                        col_subj = c_idx
                    elif col_unit < 0 and any(k in c for k in ("단원", "영역", "제재")):
                        col_unit = c_idx
                    elif col_chasi < 0 and "차시" in c:
                        col_chasi = c_idx
                    elif col_topic < 0 and any(k in c for k in ("학습주제", "학습내용", "주제", "활동내용", "수업내용", "진도")):
                        col_topic = c_idx
                    elif col_date < 0 and any(k in c for k in ("날짜", "일자", "월일", "예정일", "수업일")):
                        col_date = c_idx
                if col_topic >= 0 or col_unit >= 0 or col_chasi >= 0:
                    hdr_idx = r_idx
                    break

        if hdr_idx < 0:
            continue

        last_subj = sname if sname not in ("Sheet1", "CSV") else "교과"
        last_unit = ""

        for row in rows[hdr_idx + 1 :]:
            if not any(c.strip() for c in row):
                continue
            subj = row[col_subj].strip() if (0 <= col_subj < len(row)) else ""
            unit = row[col_unit].strip() if (0 <= col_unit < len(row)) else ""
            chasi = row[col_chasi].strip() if (0 <= col_chasi < len(row)) else ""
            topic = row[col_topic].strip() if (0 <= col_topic < len(row)) else ""
            d_raw = row[col_date].strip() if (0 <= col_date < len(row)) else ""

            if subj:
                last_subj = subj
            else:
                subj = last_subj

            if unit:
                last_unit = unit
            else:
                unit = last_unit

            if not topic and not chasi:
                continue

            dt = _try_parse_date(d_raw)
            d_str = dt.isoformat() if dt else d_raw

            items.append({
                "id": f"pr_{uuid.uuid4().hex[:8]}",
                "subject": subj,
                "unit": unit,
                "chasi": chasi,
                "topic": topic or unit,
                "date": d_str,
                "done": False,
            })

    if not items:
        raise ValueError("엑셀에서 진도표 열(교과·단원·차시·학습주제)을 찾지 못했습니다.")
    return items


def parse_ezedu_hours(path):
    """
    이지에듀 시수표 엑셀에서 [교과, 기준시수, 누적시수, 편차] 목록을 추출합니다.
    """
    sheets = read_spreadsheet_sheets(path)
    items = []

    def _to_int(v):
        m = re.search(r"-?\d+", str(v or "").replace(",", ""))
        return int(m.group(0)) if m else None

    for _, rows in sheets:
        hdr_idx = -1
        col_subj = col_plan = col_done = col_diff = -1

        for r_idx, row in enumerate(rows[:25]):
            joined = " ".join(row)
            if any(k in joined for k in ("시수", "편차", "기준", "누적", "배당")):
                for c_idx, cell in enumerate(row):
                    c = cell.replace(" ", "")
                    if col_subj < 0 and any(k in c for k in ("교과", "과목", "영역")):
                        col_subj = c_idx
                    elif col_plan < 0 and any(k in c for k in ("기준", "배당", "계획", "연간", "목표")):
                        col_plan = c_idx
                    elif col_done < 0 and any(k in c for k in ("누적", "이수", "실시", "현재", "운영")):
                        col_done = c_idx
                    elif col_diff < 0 and any(k in c for k in ("편차", "증감", "차이", "과부족")):
                        col_diff = c_idx
                if col_subj >= 0 and (col_plan >= 0 or col_done >= 0):
                    hdr_idx = r_idx
                    break

        if hdr_idx < 0:
            continue

        for row in rows[hdr_idx + 1 :]:
            if col_subj >= len(row):
                continue
            subj = row[col_subj].strip()
            if not subj or subj in ("계", "합계", "총계", "소계"):
                continue
            plan = _to_int(row[col_plan]) if (0 <= col_plan < len(row)) else None
            done = _to_int(row[col_done]) if (0 <= col_done < len(row)) else None
            diff = _to_int(row[col_diff]) if (0 <= col_diff < len(row)) else None
            if plan is None and done is None:
                continue
            plan = plan if plan is not None else 0
            done = done if done is not None else 0
            if diff is None:
                diff = done - plan
            items.append({
                "subject": subj,
                "plan": plan,
                "done": done,
                "diff": diff,
            })
        if items:
            break

    if not items:
        raise ValueError("엑셀에서 시수표 열(교과·기준시수·누적시수·편차)을 찾지 못했습니다.")
    return items
