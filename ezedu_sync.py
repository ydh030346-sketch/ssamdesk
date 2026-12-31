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
from xml.sax.saxutils import escape as _xml_escape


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
def _read_hwpx_tables_with_addrs(path):
    """HWPX에서 모든 표와 각 셀의 (colAddr, rowAddr), 섹션명, 섹션 내 표 순번을 함께 추출합니다."""
    tables = []
    with zipfile.ZipFile(path, "r") as zf:
        sec_files = sorted(
            [n for n in zf.namelist() if re.match(r"Contents/section\d+\.xml$", n, re.IGNORECASE)],
            key=lambda x: int(re.findall(r"\d+", x)[-1]),
        )
        t_idx = 0
        for sf in sec_files:
            root = ET.fromstring(zf.read(sf))
            t_in_sec = 0
            for el in root.iter():
                tag = el.tag.split("}")[-1]
                if tag != "tbl":
                    continue
                t_idx += 1
                rows = []
                addrs = []
                for tr in el:
                    if tr.tag.split("}")[-1] != "tr":
                        continue
                    row_cells = []
                    row_addrs = []
                    for tc in tr:
                        if tc.tag.split("}")[-1] != "tc":
                            continue
                        paras = []
                        col_a = row_a = None
                        for ch in tc:
                            if ch.tag.split("}")[-1] == "cellAddr":
                                try:
                                    col_a = int(ch.attrib.get("colAddr", "-1"))
                                    row_a = int(ch.attrib.get("rowAddr", "-1"))
                                except Exception:
                                    pass
                        for p in tc.iter():
                            if p.tag.split("}")[-1] == "p":
                                p_txt = "".join(
                                    t.text or "" for t in p.iter() if t.tag.split("}")[-1] == "t"
                                ).strip()
                                if p_txt:
                                    paras.append(p_txt)
                        row_cells.append("\n".join(paras).strip())
                        row_addrs.append((col_a, row_a))
                    if any(row_cells):
                        rows.append(row_cells)
                        addrs.append(row_addrs)
                if rows:
                    tables.append((f"HWPX_Table{t_idx}", rows, addrs, sf, t_in_sec))
                t_in_sec += 1
    return tables


def _read_hwpx_tables(path):
    """HWPX (ZIP + OWPML XML)에서 모든 표(<tbl>)를 [(table_name, rows), ...]로 추출합니다."""
    return [(nm, rows) for nm, rows, _, _, _ in _read_hwpx_tables_with_addrs(path)]


def update_hwpx_cells(hwpx_path, section_name, table_idx_in_sec, edits, make_backup=True):
    """
    원본 HWPX 파일의 지정된 표 셀(<hp:cellAddr colAddr=.. rowAddr=..>) 텍스트만
    서식·네임스페이스·테두리 100% 보존 상태로 무손실 수정합니다.
    edits: [(col_addr, row_addr, new_text), ...]
    """
    if not hwpx_path or not os.path.exists(hwpx_path):
        raise FileNotFoundError(f"원본 HWPX 파일을 찾을 수 없습니다: {hwpx_path}")
    if not hwpx_path.lower().endswith(".hwpx"):
        raise ValueError("직접 수정은 .hwpx 파일만 지원합니다.")

    # 최초 1회 안전 백업 생성
    if make_backup:
        stem, ext = os.path.splitext(hwpx_path)
        bak = f"{stem}_원본백업{ext}"
        if not os.path.exists(bak):
            try:
                import shutil
                shutil.copy2(hwpx_path, bak)
            except Exception:
                pass

    with zipfile.ZipFile(hwpx_path, "r") as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]

    sec_idx = -1
    for i, (info, _) in enumerate(entries):
        if info.filename == section_name:
            sec_idx = i
            break
    if sec_idx < 0:
        raise ValueError(f"HWPX 내부에서 {section_name}을 찾지 못했습니다.")

    xml_str = entries[sec_idx][1].decode("utf-8")

    # 섹션 내 table_idx_in_sec 번째 <hp:tbl ...> ... </hp:tbl> 범위 찾기 (중첩 안전)
    tbl_spans = []
    pos = 0
    while True:
        st = xml_str.find("<hp:tbl", pos)
        if st < 0:
            break
        depth = 0
        scan = st
        end_pos = -1
        while True:
            nxt_open = xml_str.find("<hp:tbl", scan)
            nxt_close = xml_str.find("</hp:tbl>", scan)
            if nxt_close < 0:
                break
            if 0 <= nxt_open < nxt_close:
                depth += 1
                scan = nxt_open + 7
            else:
                depth -= 1
                scan = nxt_close + 9
                if depth == 0:
                    end_pos = scan
                    break
        if end_pos < 0:
            break
        tbl_spans.append((st, end_pos))
        pos = end_pos

    if not (0 <= table_idx_in_sec < len(tbl_spans)):
        raise ValueError(f"표 인덱스({table_idx_in_sec})를 찾지 못했습니다.")

    t_start, t_end = tbl_spans[table_idx_in_sec]
    tbl_xml = xml_str[t_start:t_end]

    def _replace_tc_text(tc_xml, new_text):
        esc = _xml_escape(str(new_text or ""))
        tc_xml = re.sub(r"<hp:linesegarray>.*?</hp:linesegarray>", "", tc_xml, flags=re.DOTALL)
        t_pat = re.compile(r"<hp:t(?:\s[^>]*)?>.*?</hp:t>|<hp:t(?:\s[^>]*)?/>", re.DOTALL)
        cnt = [0]

        def _sub(m):
            cnt[0] += 1
            if cnt[0] == 1:
                return f"<hp:t>{esc}</hp:t>"
            return "<hp:t></hp:t>"

        new_tc, n = t_pat.subn(_sub, tc_xml)
        if n > 0:
            return new_tc
        run_pat = re.compile(r"(<hp:run[^>]*>)(</hp:run>)")
        new_tc, n2 = run_pat.subn(rf"\1<hp:t>{esc}</hp:t>\2", tc_xml, count=1)
        if n2 > 0:
            return new_tc
        run_self = re.compile(r"<hp:run([^/>]*)/>")
        new_tc, n3 = run_self.subn(rf"<hp:run\1><hp:t>{esc}</hp:t></hp:run>", tc_xml, count=1)
        return new_tc if n3 > 0 else tc_xml

    changed = 0
    for col_a, row_a, new_val in edits:
        if col_a is None or row_a is None or col_a < 0 or row_a < 0:
            continue
        marker_pat = re.compile(
            rf'<hp:cellAddr\s+colAddr="{int(col_a)}"\s+rowAddr="{int(row_a)}"'
        )
        m = marker_pat.search(tbl_xml)
        if not m:
            continue
        tc_start = tbl_xml.rfind("<hp:tc", 0, m.start())
        tc_end = tbl_xml.find("</hp:tc>", m.end())
        if tc_start < 0 or tc_end < 0:
            continue
        tc_end += len("</hp:tc>")
        old_tc = tbl_xml[tc_start:tc_end]
        new_tc = _replace_tc_text(old_tc, new_val)
        if new_tc != old_tc:
            tbl_xml = tbl_xml[:tc_start] + new_tc + tbl_xml[tc_end:]
            changed += 1

    if changed == 0:
        return False

    new_xml = xml_str[:t_start] + tbl_xml + xml_str[t_end:]
    entries[sec_idx] = (entries[sec_idx][0], new_xml.encode("utf-8"))

    tmp_path = hwpx_path + ".ssaem_tmp"
    with zipfile.ZipFile(tmp_path, "w") as zout:
        for info, data in entries:
            zout.writestr(info, data)
    os.replace(tmp_path, hwpx_path)
    return True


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


EZEDU_SUBJECT_MAP = {
    "국": "국어",
    "수": "수학",
    "사": "사회",
    "과": "과학",
    "영": "영어",
    "도": "도덕",
    "실": "실과",
    "체": "체육",
    "음": "음악",
    "미": "미술",
    "바": "바생활",
    "슬": "슬생활",
    "즐": "즐생활",
    "통": "통합",
    "자": "자율",
    "동": "동아리",
    "진": "진로",
    "봉": "봉사",
    "창": "창체",
    "독": "독서",
    "융": "융합",
    "보": "보건",
    "정": "정보",
    "한": "한자",
    "인": "인성",
    "안": "안전",
}

_HOLIDAY_KEYWORDS = (
    "신정", "설날", "삼일절", "3.1절", "어린이날", "석가탄신일", "부처님오신날",
    "현충일", "광복절", "추석", "개천절", "한글날", "성탄절", "크리스마스",
    "노동절", "근로자의날", "개교기념일", "재량휴업", "대체휴일", "대체공휴일",
    "선거일", "공휴일", "휴업일", "휴일", "임시휴업", "방학", "졸업식",
)


def _expand_ezedu_subject(raw):
    s = re.sub(r"\([^)]*\)", "", (raw or "").strip()).strip()
    if not s or s in ("-", "·", "."):
        return ""
    if s in EZEDU_SUBJECT_MAP:
        return EZEDU_SUBJECT_MAP[s]
    return s


def _detect_day_holiday(day_cells, day_idx, note_text):
    """이지에듀 연간시간표에서 하루치 셀들이 공휴일 글자('성','탄','절' 등)로 채워졌는지 판별합니다."""
    non_empty = [re.sub(r"\s+", "", c or "") for c in day_cells if (c or "").strip()]
    if not non_empty:
        return ""
    joined = "".join(non_empty)
    # 1) 셀을 이어 붙였을 때 알려진 공휴일/휴업일 키워드가 포함되는 경우
    for kw in _HOLIDAY_KEYWORDS:
        if kw in joined and len(joined) <= len(kw) + 2:
            return joined
    # 2) 비고란에 'M.D(요일) 행사명'이 있고, 하루 셀을 이어 붙인 글자가 그 행사명과 일치하는 경우
    w_kr = ["월", "화", "수", "목", "금"][day_idx]
    if note_text and len(joined) >= 2:
        for line in note_text.splitlines():
            if f"({w_kr})" in line and joined in re.sub(r"\s+", "", line):
                return joined
    return ""


def _parse_week_range(period_str, school_year):
    """'3. 3- 3. 6' 또는 '12.28- 1. 1' 문자열을 (start_date, end_date)로 변환합니다."""
    m = re.search(r"(\d{1,2})\s*[./]\s*(\d{1,2})\s*[-~]\s*(\d{1,2})\s*[./]\s*(\d{1,2})", period_str or "")
    if not m:
        return None, None
    m1, d1, m2, d2 = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
    y1 = school_year + 1 if m1 <= 2 else school_year
    y2 = school_year + 1 if m2 <= 2 else school_year
    try:
        sd = datetime.date(y1, m1, d1)
        ed = datetime.date(y2, m2, d2)
        if ed < sd:
            ed = datetime.date(y2 + 1, m2, d2)
        return sd, ed
    except Exception:
        return None, None


def pick_annual_week_index(weeks, target_date=None):
    """연간시간표 주차 목록에서 target_date(기본: 오늘)에 해당하는 주차 인덱스를 반환합니다."""
    if not weeks:
        return -1
    today = target_date or datetime.date.today()
    # 주말이면 다음 주 월요일 기준으로 검색
    if today.weekday() >= 5:
        today = today + datetime.timedelta(days=(7 - today.weekday()))

    best_idx = 0
    best_dist = 10**9
    for idx, w in enumerate(weeks):
        try:
            sd = datetime.date.fromisoformat(w["start_date"])
            ed = datetime.date.fromisoformat(w["end_date"])
        except Exception:
            continue
        # 월~금 주간 범위로 확장 (예: 화요일 개학 주라도 월요일 포함)
        mon = sd - datetime.timedelta(days=sd.weekday())
        fri = ed + datetime.timedelta(days=max(0, 4 - ed.weekday()))
        if mon <= today <= fri:
            return idx
        dist = min(abs((today - mon).days), abs((today - fri).days))
        if dist < best_dist:
            best_dist = dist
            best_idx = idx
    return best_idx


def parse_ezedu_annual_timetable(path):
    """
    이지에듀 '교육과정 연간시간운영계획 (시간표)' (.hwp/.hwpx/.xlsx/.csv) 양식을
    1학기·2학기 전체 주차별로 완벽하게 파싱합니다.
    반환:
      {
        "school_year": 2026,
        "school_name": "도안초등학교",
        "grade": 6,
        "class_nm": 1,
        "weeks": [
          {
            "semester": 1,
            "week_no": 1,
            "period_label": "3.3~3.6",
            "start_date": "2026-03-03",
            "end_date": "2026-03-06",
            "school_days": 4,
            "grid": {"0": {...}, "1": {...}, "2": {...}, "3": {...}, "4": {...}},
            "holidays": {"4": "신정"},
            "note": "..."
          }, ...
        ]
      }
      (이지에듀 연간시간표 양식이 아니면 None 반환)
    """
    sheets = read_spreadsheet_sheets(path)
    meta = {
        "school_year": datetime.date.today().year,
        "school_name": "",
        "grade": None,
        "class_nm": None,
        "weeks": [],
    }

    for _, rows in sheets:
        flat = [str(c).strip() for r in rows for c in r]
        if len(flat) < 40:
            continue

        # 헤더에서 학년도 / 학기 / 학교 / 학년·반 추출
        head_txt = " ".join(flat[:15])
        ym = re.search(r"(20\d{2})\s*학년도", head_txt)
        if ym:
            meta["school_year"] = int(ym.group(1))
        sm = re.search(r"([12])\s*학기", head_txt)
        semester = int(sm.group(1)) if sm else (2 if len(meta["weeks"]) > 0 else 1)
        cm = re.search(r"([가-힣]+초등학교|[가-힣]+초|[가-힣]+중학교|[가-힣]+고등학교)?\s*(\d+)\s*학년\s*(\d+)\s*반", head_txt)
        if cm:
            if cm.group(1):
                meta["school_name"] = cm.group(1).strip()
            meta["grade"] = int(cm.group(2))
            meta["class_nm"] = int(cm.group(3))

        # '비 고' 헤더 셀 위치 찾기
        bigo_idx = -1
        for i, cell in enumerate(flat[:25]):
            norm = re.sub(r"\s+", "", cell)
            if norm == "비고" and i >= 6:
                bigo_idx = i
                break
        if bigo_idx < 0:
            continue

        # '비고' 직후에 월~금 교시 번호('1','2',...,'P' x 5회)가 나옴 -> 하루 교시 수(P) 자동 감지
        p_start = bigo_idx + 1
        if p_start + 30 > len(flat) or flat[p_start] != "1":
            continue
        periods_per_day = 0
        for cand_p in (6, 7, 8, 5, 9, 10):
            expected = [str(k) for k in range(1, cand_p + 1)] * 5
            if flat[p_start : p_start + 5 * cand_p] == expected:
                periods_per_day = cand_p
                break
        if periods_per_day <= 0:
            continue

        row_stride = 3 + 5 * periods_per_day + 1  # 주 + 기간 + 수업일수 + (5*P) + 비고
        pos = p_start + 5 * periods_per_day

        while pos + row_stride <= len(flat):
            rec = flat[pos : pos + row_stride]
            wk_str, per_str, days_str = rec[0], rec[1], rec[2]
            note_str = rec[-1]
            # 합계 행이나 빈 행이면 중단
            if not wk_str.isdigit() or not re.search(r"\d+\s*[./]\s*\d+", per_str):
                break
            sd, ed = _parse_week_range(per_str, meta["school_year"])
            if not sd or not ed:
                pos += row_stride
                continue

            grid = {str(d): {} for d in range(5)}
            holidays = {}
            for d_i in range(5):
                day_cells = rec[3 + d_i * periods_per_day : 3 + (d_i + 1) * periods_per_day]
                hol = _detect_day_holiday(day_cells, d_i, note_str)
                if hol:
                    holidays[str(d_i)] = hol
                    continue
                # 1~6교시 반영 (7~8교시가 있을 경우 6교시까지 표준 시간표에 반영)
                for p_i in range(min(6, periods_per_day)):
                    subj = _expand_ezedu_subject(day_cells[p_i])
                    if subj:
                        grid[str(d_i)][str(p_i + 1)] = subj

            meta["weeks"].append({
                "semester": semester,
                "week_no": int(wk_str),
                "period_label": f"{sd.month}.{sd.day}~{ed.month}.{ed.day}",
                "start_date": sd.isoformat(),
                "end_date": ed.isoformat(),
                "school_days": int(days_str) if days_str.isdigit() else 0,
                "grid": grid,
                "holidays": holidays,
                "note": note_str,
            })
            pos += row_stride

    if not meta["weeks"]:
        return None
    return meta


def parse_ezedu_timetable(path):
    """
    이지에듀 연간/주간 시간표(.hwp/.hwpx/.xlsx/.csv)에서 월~금 1~6교시 시간표를 추출합니다.
    - 연간시간표 양식이면 오늘(이번 주)에 해당하는 주간 시간표를 자동 추출합니다.
    - 일반 주간 표이면 요일(월~금) 헤더 기준으로 추출합니다.
    """
    annual = parse_ezedu_annual_timetable(path)
    if annual and annual.get("weeks"):
        idx = pick_annual_week_index(annual["weeks"])
        if 0 <= idx < len(annual["weeks"]):
            return annual["weeks"][idx]["grid"]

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


def _normalize_subject_key(s):
    """과목명 매칭용 정규화 ('국어 교육과정 연간지도계획' -> '국어', '자율·자치활동' -> '자율')."""
    s = re.sub(r"\s+", "", str(s or ""))
    s = re.sub(r"교육과정.*$", "", s)
    s = re.sub(r"연간지도계획.*$", "", s)
    for k in ("국어", "수학", "사회", "과학", "영어", "도덕", "실과", "체육", "음악", "미술", "자율", "동아리", "진로", "봉사", "창체", "독서", "보건", "통합", "바른생활", "슬기로운생활", "즐거운생활"):
        if s.startswith(k):
            return k
    return s


def _weekday_date_in_range(sd, ed, w_kr):
    """(sd, ed) 주간 범위에서 요일('월'..'금')에 해당하는 정확한 날짜를 계산합니다."""
    wmap = {"월": 0, "화": 1, "수": 2, "목": 3, "금": 4}
    wd = wmap.get((w_kr or "").strip()[:1])
    if wd is None or sd is None:
        return None
    mon = sd - datetime.timedelta(days=sd.weekday())
    return mon + datetime.timedelta(days=wd)


def parse_ezedu_progress(path):
    """
    이지에듀 진도표(.hwpx/.hwp/.xlsx/.csv)에서
    [교과, 단원, 차시, 학습주제, 쪽수, 날짜, 주차] 목록을 정밀 추출합니다.
    - 'OOO 교육과정 연간지도계획' (주 | 기간 | 요일 | 단원명 | 차시 | 학습주제 | 쪽수 | 비고)
      병합 행(8열/6열) 구조를 완벽하게 파싱하여 모든 수업의 정확한 날짜(YYYY-MM-DD)를 계산합니다!
    """
    is_hwpx = path.lower().endswith(".hwpx")
    if is_hwpx:
        raw_sheets = _read_hwpx_tables_with_addrs(path)
    else:
        raw_sheets = [(sn, rs, None, "", -1) for sn, rs in read_spreadsheet_sheets(path)]
    items = []
    default_year = datetime.date.today().year

    for sname, rows, addrs, sec_file, t_in_sec in raw_sheets:
        if not rows:
            continue

        # ── 패턴 A: 이지에듀 공식 'OOO 교육과정 연간지도계획' 양식 (교과 + 창체 모두 지원) ──
        head_txt = " ".join(" ".join(r) for r in rows[:4])
        hdr_idx = -1
        is_changche = False
        for r_idx, row in enumerate(rows[:8]):
            norm_cells = [re.sub(r"\s+", "", c) for c in row]
            if "요일" in norm_cells and ("학습주제" in norm_cells or "학습내용" in norm_cells) and ("단원명" in norm_cells or "영역" in norm_cells):
                hdr_idx = r_idx
                is_changche = ("단원명" not in norm_cells and "영역" in norm_cells)
                break

        if hdr_idx >= 0:
            # 제목 행에서 과목명 추출 (예: '국어 교육과정 연간지도계획' -> '국어')
            subj_raw = ""
            for r in rows[:hdr_idx]:
                for c in r:
                    if "교육과정" in c or "지도계획" in c or "진도표" in c:
                        subj_raw = re.sub(r"교육과정.*|연간지도계획.*|진도표.*", "", c).strip()
                        break
                if subj_raw:
                    break
            # '창체(종합)'은 자율·동아리·진로와 중복되므로 건너뜀 (개별 창체 표가 뒤에 있음)
            if "창체(종합)" in subj_raw or "창체종합" in re.sub(r"\s+", "", subj_raw):
                continue
            subj_name = _normalize_subject_key(subj_raw) or subj_raw or sname

            ym = re.search(r"(20\d{2})\s*학년도", head_txt)
            sy = int(ym.group(1)) if ym else default_year
            sm = re.search(r"([12])\s*학기", head_txt)
            sem = int(sm.group(1)) if sm else 1

            cur_week = 0
            cur_sd = cur_ed = None
            cur_unit = ""

            for r_off, row in enumerate(rows[hdr_idx + 1:], hdr_idx + 1):
                if not any(c.strip() for c in row):
                    continue
                joined_r = "".join(row)
                if "총시수" in joined_r or "합계" in joined_r:
                    continue

                row_addrs = addrs[r_off] if (addrs is not None and r_off < len(addrs)) else None
                # 8열(주, 기간/날짜, 요일, ...) vs 6열(요일, ...)
                if len(row) >= 8 and (row[0].strip().isdigit() or re.search(r"\d+\s*[./]\s*\d+", row[1])):
                    if row[0].strip().isdigit():
                        cur_week = int(row[0].strip())
                    sd, ed = _parse_week_range(row[1], sy)
                    if sd and ed:
                        cur_sd, cur_ed = sd, ed
                    else:
                        d_single = _try_parse_date(row[1])
                        if d_single:
                            cur_sd = cur_ed = datetime.date(sy + 1 if d_single.month <= 2 else sy, d_single.month, d_single.day)
                    tail = [c.strip() for c in row[2:8]]
                    tail_addrs = row_addrs[2:8] if (row_addrs and len(row_addrs) >= 8) else None
                elif len(row) >= 6:
                    tail = [c.strip() for c in row[:6]]
                    tail_addrs = row_addrs[:6] if (row_addrs and len(row_addrs) >= 6) else None
                else:
                    continue

                hwpx_loc = None
                if is_hwpx and tail_addrs and sec_file:
                    if is_changche:
                        hwpx_loc = {
                            "section": sec_file,
                            "table_idx": t_in_sec,
                            "topic_addr": list(tail_addrs[1]),
                            "chasi_addr": list(tail_addrs[3]),
                            "unit_addr": list(tail_addrs[4]),
                            "pages_addr": None,
                        }
                    else:
                        hwpx_loc = {
                            "section": sec_file,
                            "table_idx": t_in_sec,
                            "unit_addr": list(tail_addrs[1]),
                            "chasi_addr": list(tail_addrs[2]),
                            "topic_addr": list(tail_addrs[3]),
                            "pages_addr": list(tail_addrs[4]),
                        }

                if is_changche:
                    # [요일, 학습주제, 활동내용, 차시, 영역, 비고]
                    w_kr, topic_a, topic_b, chasi, unit, note = tail
                    topic = f"{topic_a} - {topic_b}" if (topic_a and topic_b and topic_a != topic_b) else (topic_a or topic_b)
                    pages = ""
                else:
                    # [요일, 단원명, 차시, 학습주제, 쪽수, 비고]
                    w_kr, unit, chasi, topic, pages, note = tail

                if unit:
                    # '독서준비\n▼시수감축 (1/3)' -> 깔끔한 단원명
                    cur_unit = unit.splitlines()[0].strip()
                else:
                    unit = cur_unit

                if not topic and not chasi:
                    continue

                dt = _weekday_date_in_range(cur_sd, cur_ed, w_kr)
                d_str = dt.isoformat() if dt else ""

                # 한 셀에 여러 차시(\n 구분)가 묶여 있어도 깔끔하게 정리
                ch_lines = [x.strip() for x in chasi.splitlines() if x.strip()]
                tp_lines = [x.strip() for x in topic.splitlines() if x.strip()]
                pages_clean = pages.strip() if pages.strip() not in ("-", "·") else ""

                if len(ch_lines) > 1 and len(ch_lines) == len(tp_lines):
                    for ch_i, tp_i in zip(ch_lines, tp_lines):
                        items.append({
                            "id": f"pr_{uuid.uuid4().hex[:8]}",
                            "subject": subj_name,
                            "semester": sem,
                            "week_no": cur_week,
                            "weekday": w_kr[:1],
                            "unit": cur_unit,
                            "chasi": ch_i,
                            "topic": tp_i,
                            "pages": pages_clean,
                            "date": d_str,
                            "done": False,
                            "hwpx_loc": hwpx_loc,
                        })
                else:
                    ch_one = " · ".join(ch_lines) if ch_lines else ""
                    tp_one = tp_lines[0] if tp_lines else cur_unit
                    items.append({
                        "id": f"pr_{uuid.uuid4().hex[:8]}",
                        "subject": subj_name,
                        "semester": sem,
                        "week_no": cur_week,
                        "weekday": w_kr[:1],
                        "unit": cur_unit,
                        "chasi": ch_one,
                        "topic": tp_one,
                        "pages": pages_clean,
                        "date": d_str,
                        "done": False,
                        "hwpx_loc": hwpx_loc,
                    })
            continue

        # ── 패턴 B: 일반 엑셀/CSV 진도표 폴백 ──
        hdr_idx = -1
        col_subj = col_unit = col_chasi = col_topic = col_date = col_pages = -1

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
                    elif col_pages < 0 and any(k in c for k in ("쪽수", "페이지", "쪽")):
                        col_pages = c_idx
                if col_topic >= 0 or col_unit >= 0 or col_chasi >= 0:
                    hdr_idx = r_idx
                    break

        if hdr_idx < 0:
            continue

        last_subj = sname if sname not in ("Sheet1", "CSV") else "교과"
        last_unit = ""

        for row in rows[hdr_idx + 1:]:
            if not any(c.strip() for c in row):
                continue
            subj = row[col_subj].strip() if (0 <= col_subj < len(row)) else ""
            unit = row[col_unit].strip() if (0 <= col_unit < len(row)) else ""
            chasi = row[col_chasi].strip() if (0 <= col_chasi < len(row)) else ""
            topic = row[col_topic].strip() if (0 <= col_topic < len(row)) else ""
            d_raw = row[col_date].strip() if (0 <= col_date < len(row)) else ""
            pages = row[col_pages].strip() if (0 <= col_pages < len(row)) else ""

            if subj:
                last_subj = _normalize_subject_key(subj) or subj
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
                "pages": pages,
                "date": d_str,
                "done": False,
            })

    if not items:
        raise ValueError("파일에서 진도표 열(교과·단원·차시·학습주제)을 찾지 못했습니다.")
    return items


def match_day_progress_to_periods(progress_items, day_grid, target_date=None):
    """
    오늘(target_date)의 교시별 시간표(day_grid: {'1': '수학', '2': '음악', ...})에
    이지에듀 진도표의 정확한 학습주제·단원·차시·쪽수를 매칭해 반환합니다.
    반환: { '1': progress_item_dict, '2': progress_item_dict, ... }
    """
    if not progress_items or not day_grid:
        return {}
    t_date = target_date or datetime.date.today()
    t_iso = t_date.isoformat()

    # 1) 과목별 정확 날짜 일치 목록 / 미완료 순차 목록 준비
    by_date_subj = {}
    by_pending_subj = {}
    for it in progress_items:
        sk = _normalize_subject_key(it.get("subject", ""))
        if not sk:
            continue
        if it.get("date") == t_iso:
            by_date_subj.setdefault(sk, []).append(it)
        if not it.get("done"):
            by_pending_subj.setdefault(sk, []).append(it)

    result = {}
    used_ids = set()
    for p in range(1, 7):
        p_key = str(p)
        subj_raw = (day_grid.get(p_key) or "").strip()
        if not subj_raw:
            continue
        sk = _normalize_subject_key(subj_raw)
        if not sk:
            continue

        # 1순위: 오늘 날짜(YYYY-MM-DD)와 과목이 정확히 일치하는 진도
        picked = None
        for cand in by_date_subj.get(sk, []):
            if cand.get("id") not in used_ids:
                picked = cand
                break
        # 2순위: 오늘 날짜 진도가 없으면 해당 과목의 가장 앞 미완료 진도
        if picked is None:
            for cand in by_pending_subj.get(sk, []):
                if cand.get("id") not in used_ids:
                    picked = cand
                    break
        if picked is not None:
            used_ids.add(picked.get("id"))
            result[p_key] = picked
    return result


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
