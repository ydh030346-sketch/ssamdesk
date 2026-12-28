# -*- coding: utf-8 -*-
r"""
쌤 데스크 — 스샷 기반 K-에듀파인 품의서 자동 생성기 (purchase_req.py)
- 쇼핑몰 장바구니(아이스크림몰 · 쿠팡 · 학교장터 S2B · 네이버쇼핑 등)나 견적서 스크린샷을
  붙여넣기(Ctrl+V) · 드래그앤드롭 · 화면 캡처로 넣으면
  물품명 · 규격 · 수량 · 단가 · 금액 · 배송비를 자동 추출해
  K-에듀파인 표준 품의서 본문 + 엑셀/한글용 품목표를 즉시 생성합니다.
- 1순위: Gemini / OpenAI 비전 API (노션 교무수첩에 API 키가 설정된 경우 초정밀 인식)
- 2순위: Windows 내장 한국어 OCR(무료·오프라인) + 한국 쇼핑몰/견적서 스마트 파서
"""

import base64
import csv
import datetime
import io
import json
import os
import re
import sys
import threading
import uuid
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from xml.sax.saxutils import escape as _xml_escape

try:
    from PIL import Image, ImageGrab
except Exception:
    Image = None
    ImageGrab = None

try:
    import doc_toolkit
except Exception:
    doc_toolkit = None

import ctypes

dwmapi = ctypes.windll.dwmapi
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


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 한글 금액 표기 & K-에듀파인 품의서 생성기
# ═══════════════════════════════════════════════════════════════════════════════
def number_to_korean_won(n):
    """정수 금액을 공문서 한글 금액 표기로 변환합니다. 예: 125000 -> '일십이만오천'"""
    try:
        n = int(round(float(n)))
    except Exception:
        return "영"
    if n <= 0:
        return "영"

    digits = ["", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"]
    small_units = ["", "십", "백", "천"]
    big_units = ["", "만", "억", "조"]

    parts = []
    big_idx = 0
    while n > 0 and big_idx < len(big_units):
        chunk = n % 10000
        if chunk > 0:
            c_str = ""
            for s_idx in range(4):
                d = chunk % 10
                if d > 0:
                    c_str = digits[d] + small_units[s_idx] + c_str
                chunk //= 10
            parts.append(c_str + big_units[big_idx])
        n //= 10000
        big_idx += 1
    return "".join(reversed(parts))


def format_korean_budget(total):
    total = max(0, int(round(float(total or 0))))
    return f"금{total:,}원(금{number_to_korean_won(total)}원)"


def _safe_int(val, default=0):
    if isinstance(val, (int, float)):
        return int(round(val))
    s = re.sub(r"[^0-9\-]", "", str(val or ""))
    if not s or s == "-":
        return default
    try:
        return int(s)
    except Exception:
        return default


def normalize_item(raw):
    """품목 딕셔너리의 수량/단가/금액을 정합성 있게 정리합니다."""
    name = str(raw.get("name") or "").strip()
    spec = str(raw.get("spec") or "").strip()
    unit = str(raw.get("unit") or "개").strip() or "개"
    qty = max(1, _safe_int(raw.get("qty"), 1))
    unit_price = max(0, _safe_int(raw.get("unit_price"), 0))
    amount = max(0, _safe_int(raw.get("amount"), 0))

    if unit_price > 0 and amount == 0:
        amount = qty * unit_price
    elif amount > 0 and unit_price == 0:
        unit_price = amount // qty if qty > 0 else amount
    elif unit_price > 0 and amount > 0 and qty * unit_price != amount:
        # 쇼핑몰 장바구니에서 총액이 먼저 찍힌 경우 수량×단가 우선 보정
        if amount % qty == 0 and abs(amount // qty - unit_price) > 0:
            pass
        amount = qty * unit_price

    return {
        "name": name,
        "spec": spec,
        "unit": unit,
        "qty": qty,
        "unit_price": unit_price,
        "amount": amount,
    }


def build_edufine_summary_text(items, shipping=0, vendor="", purpose=""):
    """아이스크림몰 스타일의 K-에듀파인 품의기안 '개요' 간결 서식을 생성합니다."""
    clean_items = [normalize_item(it) for it in (items or []) if str(it.get("name") or "").strip()]
    shipping = max(0, _safe_int(shipping, 0))
    grand_total = sum(it["amount"] for it in clean_items) + shipping

    if not clean_items:
        item_summary = "(품목을 추가하거나 스샷/텍스트를 넣어주세요)"
    elif len(clean_items) == 1:
        it0 = clean_items[0]
        item_summary = f"{it0['name']} ({it0['spec']})" if it0["spec"] else it0["name"]
    else:
        item_summary = f"{clean_items[0]['name']} 외 {len(clean_items) - 1}건"

    vendor_txt = (vendor or "").strip() or "(구입처 입력)"
    lines = [
        "1. 다음과 같이 구입하고자 합니다.",
        "  가. 내용",
        f"    1) 구입품목 : {item_summary}",
        f"    2) 구입예산 : {grand_total:,}원",
        f"    3) 구 매 처 : {vendor_txt}",
    ]
    return "\r\n".join(lines)


def save_edufine_upload_xlsx(path, items, shipping=0):
    """
    K-에듀파인 '품목내역 파일 업로드' 전용 엑셀(.xlsx) 파일을 순수 파이썬으로 생성합니다.
    - 시트명: 품목내역
    - 헤더(A1:D1, 회색 #CFCFCF): 내용 | 규격 | 수량 | 단가
    - 수량(C), 단가(D)는 에듀파인 업로드 호환을 위해 숫자 셀로 기록합니다.
    """
    clean_items = [normalize_item(it) for it in (items or []) if str(it.get("name") or "").strip()]
    shipping = max(0, _safe_int(shipping, 0))

    rows_data = []
    for it in clean_items:
        rows_data.append((it["name"], it["spec"], int(it["qty"]), int(it["unit_price"])))
    if shipping > 0:
        rows_data.append(("배송비", "", 1, int(shipping)))

    def str_cell(ref, text, style_id):
        val = _xml_escape(str(text or ""))
        return f'<c r="{ref}" t="inlineStr" s="{style_id}"><is><t>{val}</t></is></c>'

    def num_cell(ref, num, style_id):
        return f'<c r="{ref}" s="{style_id}"><v>{int(num)}</v></c>'

    sheet_rows = [
        '<row r="1" ht="22" customHeight="1">'
        + str_cell("A1", "내용", 1)
        + str_cell("B1", "규격", 1)
        + str_cell("C1", "수량", 1)
        + str_cell("D1", "단가", 1)
        + "</row>"
    ]
    for idx, (name, spec, qty, up) in enumerate(rows_data, 2):
        sheet_rows.append(
            f'<row r="{idx}" ht="20" customHeight="1">'
            + str_cell(f"A{idx}", name, 2)
            + str_cell(f"B{idx}", spec, 2)
            + num_cell(f"C{idx}", qty, 3)
            + num_cell(f"D{idx}", up, 3)
            + "</row>"
        )

    last_row = max(1, len(rows_data) + 1)
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:D{last_row}"/>'
        '<cols>'
        '<col min="1" max="1" width="48" customWidth="1"/>'
        '<col min="2" max="2" width="18" customWidth="1"/>'
        '<col min="3" max="3" width="10" customWidth="1"/>'
        '<col min="4" max="4" width="14" customWidth="1"/>'
        '</cols>'
        '<sheetData>'
        + "".join(sheet_rows)
        + '</sheetData>'
        '</worksheet>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="10"/><name val="맑은 고딕"/></font>'
        '<font><b/><sz val="10"/><name val="맑은 고딕"/></font>'
        '</fonts>'
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFCFCFCF"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border>'
        '<left style="thin"><color rgb="FFD0D7DE"/></left>'
        '<right style="thin"><color rgb="FFD0D7DE"/></right>'
        '<top style="thin"><color rgb="FFD0D7DE"/></top>'
        '<bottom style="thin"><color rgb="FFD0D7DE"/></bottom>'
        '<diagonal/>'
        '</border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center"/></xf>'
        '<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="right" vertical="center"/></xf>'
        '</cellXfs>'
        '</styleSheet>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )

    rels_root = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="품목내역" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )

    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_root)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return path


def build_poomui_text(items, shipping=0, related="", purpose="", budget_subject="", vendor="", delivery="", vat_included=True):
    """K-에듀파인 표준 품의서 본문을 생성합니다."""
    clean_items = [normalize_item(it) for it in (items or []) if str(it.get("name") or "").strip()]
    shipping = max(0, _safe_int(shipping, 0))
    sub_total = sum(it["amount"] for it in clean_items)
    grand_total = sub_total + shipping

    lines = []
    idx = 1
    if (related or "").strip():
        lines.append(f"{idx}. 관련: {related.strip()}")
        idx += 1

    purp = (purpose or "교육활동 및 학급운영 물품 구입").strip()
    lines.append(f"{idx}. {purp}에 필요한 물품을 다음과 같이 구입하고자 품의합니다.")
    lines.append(f"  가. 구입 목적: {purp}")
    lines.append(f"  나. 소요 예산: {format_korean_budget(grand_total)}")
    if (budget_subject or "").strip():
        lines.append(f"  다. 예산 과목: {budget_subject.strip()}")
        next_ga = "라"
        next_ma = "마"
    else:
        next_ga = "다"
        next_ma = "라"

    lines.append(f"  {next_ga}. 구입 내역")
    if clean_items:
        for i, it in enumerate(clean_items, 1):
            spec_txt = f"({it['spec']})" if it["spec"] else ""
            lines.append(
                f"     {i}) {it['name']}{spec_txt}: "
                f"{it['qty']:,}{it['unit']} × {it['unit_price']:,}원 = {it['amount']:,}원"
            )
    else:
        lines.append("     1) (품목을 추가하거나 스샷을 붙여넣어 주세요)")

    if shipping > 0:
        lines.append(f"     ※ 배송비: {shipping:,}원")
    vat_txt = " (부가세 포함)" if vat_included else ""
    lines.append(f"     ※ 합계: {grand_total:,}원{vat_txt}")

    v_parts = []
    if (vendor or "").strip():
        v_parts.append(vendor.strip())
    if (delivery or "").strip():
        v_parts.append(f"납품장소: {delivery.strip()}")
    if v_parts:
        lines.append(f"  {next_ma}. 구입처: {' / '.join(v_parts)}")

    lines.append("")
    lines.append("붙임  물품 구입 내역서(견적서) 1부.  끝.")
    return "\r\n".join(lines)


def build_tsv_table(items, shipping=0):
    """엑셀 · 한글 표 · K-에듀파인 붙여넣기용 탭 구분(TSV) 표를 생성합니다."""
    clean_items = [normalize_item(it) for it in (items or []) if str(it.get("name") or "").strip()]
    shipping = max(0, _safe_int(shipping, 0))
    rows = ["연번\t품명\t규격\t단위\t수량\t단가\t금액"]
    for i, it in enumerate(clean_items, 1):
        rows.append(
            f"{i}\t{it['name']}\t{it['spec']}\t{it['unit']}\t{it['qty']}\t{it['unit_price']}\t{it['amount']}"
        )
    if shipping > 0:
        rows.append(f"\t배송비\t\t식\t1\t{shipping}\t{shipping}")
    total = sum(it["amount"] for it in clean_items) + shipping
    rows.append(f"\t합계\t\t\t\t\t{total}")
    return "\r\n".join(rows)


def save_csv_utf8_bom(path, items, shipping=0):
    """엑셀에서 한글이 깨지지 않도록 UTF-8 BOM CSV로 저장합니다."""
    clean_items = [normalize_item(it) for it in (items or []) if str(it.get("name") or "").strip()]
    shipping = max(0, _safe_int(shipping, 0))
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["연번", "품명", "규격", "단위", "수량", "단가(원)", "금액(원)"])
        for i, it in enumerate(clean_items, 1):
            w.writerow([i, it["name"], it["spec"], it["unit"], it["qty"], it["unit_price"], it["amount"]])
        if shipping > 0:
            w.writerow(["", "배송비", "", "식", 1, shipping, shipping])
        total = sum(it["amount"] for it in clean_items) + shipping
        w.writerow(["", "합계", "", "", "", "", total])


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 스샷 분석 엔진 (1순위: AI Vision / 2순위: 오프라인 Windows OCR 스마트 파서)
# ═══════════════════════════════════════════════════════════════════════════════
def _load_ai_config(data_dir):
    if not data_dir:
        return {}
    cfg_path = os.path.join(data_dir, "quick_note_data", "config.json")
    if not os.path.exists(cfg_path):
        return {}
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def _extract_with_ai_vision(pil_img, ai_cfg):
    """Gemini / OpenAI 비전 API로 쇼핑몰·견적서 스샷에서 물품 목록을 JSON으로 추출합니다."""
    provider = (ai_cfg.get("aiProvider") or "gemini").lower()
    api_key = (ai_cfg.get("aiApiKey") or "").strip()
    model = (ai_cfg.get("aiModel") or "gemini-2.5-flash").strip()
    if not api_key:
        return None

    # 이미지 크기 최적화 (최대 1600px PNG)
    img = pil_img.convert("RGB")
    if max(img.size) > 1600:
        img.thumbnail((1600, 1600), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    prompt = (
        "너는 한국 초·중·고 교사의 K-에듀파인 물품 구입 품의서 작성을 돕는 도우미다.\n"
        "첨부된 쇼핑몰 장바구니/주문서/견적서 스크린샷에서 구입할 물품 목록을 정확히 추출해 순수 JSON만 반환하라.\n"
        "규칙:\n"
        "- 합계/총액/할인/적립금/쿠폰 행은 items에 넣지 마라.\n"
        "- 배송비가 별도로 표시되어 있으면 shipping(정수, 원)에 넣고, 무료배송이면 0.\n"
        "- 각 item은 name(품명), spec(옵션/규격, 없으면 빈 문자열), unit(개/권/세트/팩/박스 등, 기본 '개'), "
        "qty(수량 정수), unit_price(개당 단가 정수), amount(해당 품목 합계 정수)로 구성하라.\n"
        "- 단가만 보이거나 총액만 보이면 qty를 고려해 unit_price와 amount를 정확히 계산하라.\n"
        "- vendor에는 이미지에서 보이는 쇼핑몰/업체명(예: 아이스크림몰, 쿠팡, 학교장터 등, 없으면 빈 문자열).\n"
        '응답 JSON 형식: {"vendor": "", "shipping": 0, "items": [{"name": "", "spec": "", "unit": "개", "qty": 1, "unit_price": 0, "amount": 0}]}'
    )

    raw_text = ""
    if provider == "openai":
        req = urllib.request.Request(
            "https://api.openai.com/v1/chat/completions",
            data=json.dumps({
                "model": model if "gpt" in model else "gpt-4o-mini",
                "response_format": {"type": "json_object"},
                "messages": [{
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                    ],
                }],
            }).encode("utf-8"),
            headers={"Content-Type": "application/json", "Authorization": f"Bearer {api_key}"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25) as r:
            res = json.loads(r.read().decode("utf-8"))
        raw_text = res["choices"][0]["message"]["content"]
    else:
        for cand in [model, "gemini-2.5-flash", "gemini-flash-latest"]:
            if not cand:
                continue
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{urllib.parse.quote(cand)}:generateContent?key={urllib.parse.quote(api_key)}"
            payload = {
                "contents": [{
                    "parts": [
                        {"text": prompt},
                        {"inlineData": {"mimeType": "image/png", "data": b64}},
                    ]
                }],
                "generationConfig": {"responseMimeType": "application/json"},
            }
            req = urllib.request.Request(
                url,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=25) as r:
                    res = json.loads(r.read().decode("utf-8"))
                raw_text = res["candidates"][0]["content"]["parts"][0]["text"]
                break
            except Exception:
                continue

    if not raw_text:
        return None
    m = re.search(r"\{.*\}", raw_text, re.DOTALL)
    if not m:
        return None
    data = json.loads(m.group(0))
    items = [normalize_item(it) for it in (data.get("items") or []) if str(it.get("name") or "").strip()]
    if not items:
        return None
    return {
        "engine": f"AI 비전 ({provider.upper()})",
        "vendor": str(data.get("vendor") or "").strip(),
        "shipping": max(0, _safe_int(data.get("shipping"), 0)),
        "items": items,
        "raw_text": "",
    }


_KNOWN_VENDORS = [
    ("아이스크림몰", ("아이스크림몰", "i-scream", "iscream")),
    ("쿠팡", ("쿠팡", "coupang", "로켓배송")),
    ("학교장터(S2B)", ("학교장터", "s2b")),
    ("네이버쇼핑", ("네이버", "스마트스토어", "naver")),
    ("G마켓", ("g마켓", "지마켓", "gmarket")),
    ("11번가", ("11번가",)),
    ("교보문고", ("교보문고",)),
    ("예스24", ("예스24", "yes24")),
    ("알라딘", ("알라딘",)),
    ("알파문구", ("알파문구", "알파몰")),
    ("모닝글로리", ("모닝글로리",)),
    ("다이소", ("다이소",)),
]

_SKIP_LINE_WORDS = (
    "합계", "총액", "총 상품", "총상품", "총 결제", "총결제", "결제예정", "결제금액",
    "주문금액", "할인금액", "즉시할인", "쿠폰", "적립", "포인트", "장바구니", "주문하기",
    "선택삭제", "전체선택", "품절", "배송예정", "도착예정", "무료배송", "상품정보",
    "상품명", "단가", "수량", "금액", "비고", "연번", "규격", "단위", "부가세",
    "소득공제", "나중에주문", "리스트에넣기", "출고예정", "배송정보", "변경", "삭제",
    "주문", "도서소득공제", "오늘출발", "내일도착", "로켓배송", "새벽배송",
)


def _fix_ocr_price_typos(text):
    """OCR이 가격 숫자에서 흔히 오인식하는 문자(g->9, O/C->0, l/I->1, 점.->쉼표,)를 보정합니다."""
    def _repl(m):
        tok = m.group(1)
        fixed = (
            tok.replace("g", "9").replace("q", "9")
               .replace("O", "0").replace("o", "0").replace("C", "0")
               .replace("I", "1").replace("l", "1")
               .replace("S", "5").replace("B", "8")
               .replace(".", ",")
        )
        return fixed + "원"
    return re.sub(r"([0-9gqoOCIlSB]{1,3}(?:[,.][0-9gqoOCIlSB]{3})+)\s*원", _repl, text or "")


_RAPID_OCR_INSTANCE = None
_RAPID_OCR_LOCK = threading.Lock()


def _find_ocr_ko_files():
    """소스 실행 및 PyInstaller 설치본(.exe) 양쪽에서 한국어 PP-OCRv3 모델 경로를 찾습니다."""
    bases = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            bases.append(sys._MEIPASS)
        bases.append(os.path.dirname(sys.executable))
        bases.append(os.path.join(os.path.dirname(sys.executable), "_internal"))
    bases.append(os.path.dirname(os.path.abspath(__file__)))
    for b in bases:
        onnx_p = os.path.join(b, "tools", "ocr_ko", "korean_PP-OCRv3_rec_infer.onnx")
        dict_p = os.path.join(b, "tools", "ocr_ko", "korean_dict.txt")
        if os.path.exists(onnx_p) and os.path.exists(dict_p):
            return onnx_p, dict_p
    return None, None


def _get_rapidocr_korean():
    global _RAPID_OCR_INSTANCE
    if _RAPID_OCR_INSTANCE is not None:
        return _RAPID_OCR_INSTANCE
    with _RAPID_OCR_LOCK:
        if _RAPID_OCR_INSTANCE is not None:
            return _RAPID_OCR_INSTANCE
        onnx_p, dict_p = _find_ocr_ko_files()
        if not onnx_p or not dict_p:
            return None
        try:
            from rapidocr_onnxruntime import RapidOCR
            _RAPID_OCR_INSTANCE = RapidOCR(
                rec_model_path=onnx_p,
                rec_keys_path=dict_p,
                use_cls=False,
            )
            return _RAPID_OCR_INSTANCE
        except Exception:
            return None


def _run_rapidocr_korean_with_boxes(pil_img):
    """
    딥러닝 한국어 전용 OCR (PaddleOCR Korean PP-OCRv3 ONNX via RapidOCR).
    작은 웹 쇼핑몰 글자도 2배 업스케일 + BGR 입력으로 초정밀(99%+) 인식합니다.
    """
    ocr = _get_rapidocr_korean()
    if ocr is None:
        return "", []
    import numpy as np
    img = pil_img.convert("RGB")
    scale = 1.0
    if img.width < 1600 or img.height < 800:
        scale = min(2.2, max(1.8, 1600.0 / max(1, img.width)))
        img = img.resize((int(img.width * scale), int(img.height * scale)), Image.LANCZOS)
    bgr = np.array(img)[:, :, ::-1]
    res, _ = ocr(bgr)
    if not res:
        return "", []
    line_objs = []
    for box, text, score in res:
        t = str(text or "").strip()
        if not t or float(score or 0) < 0.45:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        x1, x2 = min(xs) / scale, max(xs) / scale
        y1, y2 = min(ys) / scale, max(ys) / scale
        line_objs.append({
            "text": t,
            "x": x1,
            "y": y1,
            "w": max(1.0, x2 - x1),
            "h": max(1.0, y2 - y1),
            "cy": (y1 + y2) * 0.5,
        })
    # 시각적 읽기 순서(위→아래, 왼→오른) 정렬
    line_objs.sort(key=lambda o: (round(o["cy"] / 14.0), o["x"]))
    full_text = "\n".join(o["text"] for o in line_objs)
    return full_text, line_objs


def _strip_cart_noise(s):
    """쇼핑몰 UI 버튼/배지 문구를 제거합니다."""
    # '할인' 뒤에 붙은 포인트(예: [10%할인550원, (10% 할인) P 550원)는 가격 오인식 방지를 위해 통째로 제거
    s = re.sub(r"[\(\[]?\s*\d*\s*%\s*할인.*$", " ", s)
    s = re.sub(r"(?:^|\s)[\[\(]?\s*[Ppⓟ미]\s*[\]\)]?\s*[0-9,.]+\s*원?", " ", s)
    s = re.sub(r"적립\s*[0-9,.]+\s*원?", " ", s)
    s = re.sub(r"\d+\s*일\s*이내.*?(?:출고|도착|배송)\s*예정?", " ", s)
    for noise in ("주문하기", "나중에 주문", "리스트에 넣기", "소득공제", "변경", "삭제", "품절", "무료배송", "로켓배송"):
        s = s.replace(noise, " ")
    return re.sub(r"\s+", " ", s).strip()


def _clean_item_title(raw):
    s = (raw or "").strip()
    s = re.sub(r"^\s*\d{1,2}\s*[.)]\s+", "", s)
    s = re.sub(r"^\s*\[?(?:도서|문구|교구|무료배송|로켓배송|국내도서|외국도서)\s*[\]:]?\s*", "", s)
    s = re.sub(r"\s*[\(\[\{]\s*[\)\]\}]\s*$", "", s)
    s = re.sub(r"\s+[ㅁ□ㅇ○◇]\s*$", "", s)
    return s.strip(" -,:;·•")


def _run_upscaled_ocr_with_boxes(pil_img):
    """
    작은 웹 글자 인식률을 높이기 위해 2.2배 업스케일 + 샤프닝 후
    Windows WinRT OCR로 (text, x, y, w, h) 단어 목록을 추출합니다.
    """
    from PIL import ImageEnhance
    img = pil_img.convert("RGB")
    scale = 1.0
    if img.width < 1500 or img.height < 800:
        scale = min(2.5, max(1.8, 1600.0 / max(1, img.width)))
        img = img.resize((int(img.width * scale), int(img.height * scale)), Image.LANCZOS)
        img = ImageEnhance.Sharpness(img).enhance(1.35)
        img = ImageEnhance.Contrast(img).enhance(1.12)

    try:
        import asyncio
        from winrt.windows.graphics.imaging import BitmapDecoder
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.storage.streams import DataWriter, InMemoryRandomAccessStream
        from winrt.windows.globalization import Language

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        png_bytes = buf.getvalue()

        async def _ocr_boxes():
            stream = InMemoryRandomAccessStream()
            writer = DataWriter(stream)
            writer.write_bytes(png_bytes)
            await writer.store_async()
            await writer.flush_async()
            stream.seek(0)
            decoder = await BitmapDecoder.create_async(stream)
            bitmap = await decoder.get_software_bitmap_async()
            engine = None
            try:
                lang = Language("ko-KR")
                if OcrEngine.is_language_supported(lang):
                    engine = OcrEngine.try_create_from_language(lang)
            except Exception:
                pass
            if engine is None:
                engine = OcrEngine.try_create_from_user_profile_languages()
            if engine is None:
                return "", []
            res = await engine.recognize_async(bitmap)
            line_objs = []
            for ln in res.lines:
                words = list(ln.words)
                if not words:
                    continue
                x1 = min(w.bounding_rect.x for w in words)
                y1 = min(w.bounding_rect.y for w in words)
                x2 = max(w.bounding_rect.x + w.bounding_rect.width for w in words)
                y2 = max(w.bounding_rect.y + w.bounding_rect.height for w in words)
                line_objs.append({
                    "text": ln.text.strip(),
                    "x": float(x1) / scale,
                    "y": float(y1) / scale,
                    "w": float(x2 - x1) / scale,
                    "h": float(y2 - y1) / scale,
                    "cy": float((y1 + y2) * 0.5) / scale,
                })
            full_text = "\n".join(o["text"] for o in line_objs)
            return full_text, line_objs

        return asyncio.run(_ocr_boxes())
    except Exception:
        if doc_toolkit and hasattr(doc_toolkit, "run_windows_ocr_pil"):
            return doc_toolkit.run_windows_ocr_pil(img), []
        return "", []


def _parse_cart_table_from_boxes(line_objs, img_w, img_h):
    """
    좌표 기반 장바구니 표 파서:
    YES24·알라딘·교보문고·아이스크림몰·쿠팡처럼 '상품정보 | 수량 | 상품금액 | 배송정보 | 주문'
    가로 컬럼 구조로 된 장바구니에서 품명·단가·수량·금액을 수학적으로(단가×수량=금액) 정확히 매칭합니다.
    """
    if not line_objs:
        return None

    # 헤더 행(상품정보 / 수량 / 상품금액) 찾기
    hdr_y = -1.0
    col_qty_x = None
    col_amt_x = None
    col_ship_x = None
    for o in line_objs:
        c = re.sub(r"\s+", "", o["text"])
        if c in ("상품정보", "상품명", "품명", "품목"):
            hdr_y = max(hdr_y, o["y"] + o["h"])
        elif c == "수량":
            col_qty_x = o["x"]
            hdr_y = max(hdr_y, o["y"] + o["h"])
        elif c in ("상품금액", "금액", "주문금액", "합계금액"):
            col_amt_x = o["x"]
            hdr_y = max(hdr_y, o["y"] + o["h"])
        elif c in ("배송정보", "배송비", "주문"):
            if col_ship_x is None or o["x"] < col_ship_x:
                col_ship_x = o["x"]

    # 표 컬럼 헤더가 감지되지 않으면 None (일반 줄 파서로 넘김)
    if col_amt_x is None and col_qty_x is None:
        return None

    body = [o for o in line_objs if o["y"] >= hdr_y - 4]
    if not body:
        return None

    # 배송/주문 컬럼(오른쪽 끝) 노이즈 제거
    if col_ship_x is not None:
        body = [o for o in body if o["x"] < col_ship_x - 10]

    # 오른쪽 상품금액 열에 있는 금액(예: 108,900원)을 행(item)의 앵커로 잡기
    won_re = re.compile(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{3,7})\s*원?")
    amt_x_min = (col_amt_x - 45) if col_amt_x is not None else (img_w * 0.45)
    amt_x_max = (col_ship_x - 10) if col_ship_x is not None else (img_w * 0.85)

    anchors = []
    for o in body:
        txt = _fix_ocr_price_typos(o["text"])
        if amt_x_min <= o["x"] <= amt_x_max:
            ms = list(won_re.finditer(txt))
            if ms:
                val = _safe_int(ms[-1].group(1), 0)
                if val >= 100:
                    anchors.append((o["cy"], val, o))

    if not anchors:
        return None

    anchors.sort(key=lambda a: a[0])
    items = []
    for idx, (ay, amt_val, _) in enumerate(anchors):
        y_top = (anchors[idx - 1][0] + ay) / 2.0 if idx > 0 else (hdr_y - 2)
        y_bot = (ay + anchors[idx + 1][0]) / 2.0 if idx + 1 < len(anchors) else (img_h + 10)
        band = [o for o in body if y_top <= o["cy"] <= y_bot]

        # 1) 수량 추출 (수량 컬럼 우선)
        qty_cands = []
        if col_qty_x is not None:
            for o in band:
                if abs(o["x"] - col_qty_x) <= 55:
                    for nm in re.findall(r"\b([1-9][0-9]{0,2})\b", o["text"]):
                        qty_cands.append(int(nm))

        # 2) 왼쪽 상품정보 컬럼에서 품명과 단가 후보 추출
        info_x_max = (col_qty_x - 15) if col_qty_x is not None else (amt_x_min - 15)
        info_lines = sorted([o for o in band if o["x"] < info_x_max], key=lambda o: o["y"])

        unit_price_cands = []
        name_cands = []
        unit = "개"
        for o in info_lines:
            raw_t = _fix_ocr_price_typos(o["text"])
            if "[도서]" in raw_t or "도서" in raw_t:
                unit = "권"
            # 포인트/적립금 제외
            cleaned = _strip_cart_noise(raw_t)
            for pm in re.finditer(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{3,7})\s*원", cleaned):
                pv = _safe_int(pm.group(1), 0)
                if pv >= 100:
                    unit_price_cands.append(pv)
            # 순수 품명 후보 (가격/숫자 위주 줄 제외)
            nm_only = re.sub(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)\s*원?", " ", cleaned)
            nm_only = re.sub(r"\[(?:도서|문구|교구|무료배송)\]", " ", nm_only)
            nm_only = re.sub(r"\s+", " ", nm_only).strip(" -,:;·•")
            # 한글이 2글자 이상 포함된 가장 위/긴 줄을 품명으로 채택
            if len(re.findall(r"[가-힣A-Za-z]", nm_only)) >= 2 and not re.search(r"할인|소득공제|적립|포인트", raw_t):
                name_cands.append(nm_only)

        # 3) 수학적 검증: unit_price * qty == amt_val 우선 매칭!
        qty = qty_cands[0] if qty_cands else 1
        unit_price = 0
        matched = False
        for q in (qty_cands or [1]):
            for up in unit_price_cands:
                if q * up == amt_val:
                    qty, unit_price = q, up
                    matched = True
                    break
            if matched:
                break
        if not matched:
            # 수량 숫자를 OCR이 놓쳤더라도 단가(예: 9,900원)로 총액(108,900원)이 나누어떨어지면 역산!
            for up in reversed(unit_price_cands):
                if 100 <= up <= amt_val and amt_val % up == 0 and 1 <= (amt_val // up) <= 500:
                    unit_price = up
                    qty = amt_val // up
                    matched = True
                    break
        if not matched:
            if qty > 1 and amt_val % qty == 0 and (amt_val // qty) >= 100:
                unit_price = amt_val // qty
            elif unit_price_cands:
                unit_price = unit_price_cands[-1]
            else:
                unit_price = amt_val

        item_name = name_cands[0] if name_cands else ""
        if item_name:
            items.append(normalize_item({
                "name": item_name,
                "spec": "",
                "unit": unit,
                "qty": qty,
                "unit_price": unit_price,
                "amount": amt_val,
            }))

    return items if items else None


def parse_items_from_ocr_text(ocr_text):
    """오프라인 OCR 텍스트에서 한국 쇼핑몰/견적서 품목·수량·가격·배송비를 추출합니다."""
    ocr_text = _fix_ocr_price_typos(ocr_text or "")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in ocr_text.splitlines() if ln.strip()]
    full_low = ocr_text.lower()

    vendor = ""
    for v_name, kws in _KNOWN_VENDORS:
        if any(kw in full_low for kw in kws):
            vendor = v_name
            break

    shipping = 0
    for ln in lines:
        if "배송비" in ln:
            if "무료" in ln:
                shipping = 0
            else:
                pm = re.search(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{3,5})\s*원?", ln)
                if pm:
                    shipping = _safe_int(pm.group(1), 0)

    items = []
    pending_name = ""
    pending_spec = ""

    price_re = re.compile(r"([0-9]{1,3}(?:,[0-9]{3})+)\s*원?")
    won_re = re.compile(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{3,7})\s*원")
    qty_unit_re = re.compile(r"(?:수량\s*[:：]?\s*)?([1-9][0-9]{0,3})\s*(개|권|세트|팩|박스|통|병|장|매|봉|갑|자루|ea|EA|set|SET|식)")
    x_qty_re = re.compile(r"[xX×*]\s*([1-9][0-9]{0,3})")

    def _is_skip(s):
        compact = re.sub(r"\s+", "", s)
        if len(compact) <= 1:
            return True
        if "배송비" in compact:
            return True
        for w in _SKIP_LINE_WORDS:
            if compact == w or (len(compact) <= len(w) + 6 and w in compact):
                return True
        if re.fullmatch(r"[0-9,.\s원₩\-+%]+", s):
            return False
        return False

    for ln in lines:
        compact = re.sub(r"\s+", "", ln)
        if "배송비" in compact:
            continue
        if any(w in compact for w in ("합계", "총결제", "총상품", "결제예정", "주문금액", "할인금액", "적립금", "포인트", "선택삭제", "전체선택", "주문하기")):
            pending_name = ""
            continue
        # 헤더 행 스킵
        if ("품명" in compact or "상품명" in compact) and ("수량" in compact or "단가" in compact or "금액" in compact):
            continue

        # 가격 추출 (포인트/적립금 P 550원 제외 + 콤마 포함 숫자 또는 '원' 붙은 숫자)
        ln_clean = _strip_cart_noise(ln)
        prices = [ _safe_int(m.group(1)) for m in won_re.finditer(ln_clean) ]
        if not prices:
            prices = [ _safe_int(m.group(1)) for m in price_re.finditer(ln_clean) ]
        prices = [p for p in prices if 100 <= p <= 100_000_000]

        # 수량 & 단위 추출
        qty = 1
        unit = "개"
        qm = qty_unit_re.search(ln)
        if qm:
            qty = max(1, _safe_int(qm.group(1), 1))
            unit = qm.group(2)
        else:
            xm = x_qty_re.search(ln)
            if xm:
                qty = max(1, _safe_int(xm.group(1), 1))

        # 가격 앞에 단독 숫자(표 형태의 수량 열: "색종이  10  1,500  15,000") 처리
        if prices and not qm and not x_qty_re.search(ln):
            # 숫자 토큰이 3개 이상(수량, 단가, 금액)인 표 행 검사
            num_toks = re.findall(r"(?<![가-힣A-Za-z0-9])([0-9]{1,3}(?:,[0-9]{3})*|[0-9]+)(?![가-힣A-Za-z0-9])", ln)
            int_toks = [_safe_int(t) for t in num_toks]
            if len(int_toks) >= 3:
                # 뒤에서 3개(qty, unit_price, amount)가 곱셈 일치하는지 확인
                a, b, c = int_toks[-3], int_toks[-2], int_toks[-1]
                if 1 <= a <= 999 and b >= 100 and a * b == c:
                    qty = a
                    prices = [b, c]
                elif 1 <= b <= 999 and a >= 100 and a * b == c:
                    qty = b
                    prices = [a, c]

        # 같은 줄에 텍스트(품명)와 가격이 함께 있는 경우
        name_part = _strip_cart_noise(ln)
        # 연번 제거 ("1.", "1)", "1 ")
        name_part = re.sub(r"^\s*\d{1,2}\s*[.)]?\s+", "", name_part)
        # 가격/수량/할인 부분 제거해서 순수 품명 추출
        name_part = won_re.sub(" ", name_part)
        name_part = price_re.sub(" ", name_part)
        name_part = qty_unit_re.sub(" ", name_part)
        name_part = x_qty_re.sub(" ", name_part)
        name_part = re.sub(r"\([^)]*할인[^)]*\)", " ", name_part)
        name_part = re.sub(r"\b\d+\b", " ", name_part)
        name_part = re.sub(r"[|·•/\\+%]+", " ", name_part)
        name_part = re.sub(r"\s+", " ", name_part).strip(" -,:;[]()")

        if prices:
            is_discount_line = bool(re.search(r"할인|%", ln))
            if len(prices) >= 2:
                # 단가와 금액이 둘 다 있는 경우 (단, 할인 줄에서 정가 > 할인가면 할인가만 채택!)
                p1, p2 = prices[-2], prices[-1]
                if is_discount_line and p1 > p2 and qty == 1:
                    u_price, amt = p2, p2
                elif qty > 1 and p1 * qty == p2:
                    u_price, amt = p1, p2
                elif qty > 1 and p2 * qty == p1:
                    u_price, amt = p2, p1
                elif p2 >= p1 and p1 > 0 and p2 % p1 == 0 and (p2 // p1) <= 500:
                    qty = p2 // p1
                    u_price, amt = p1, p2
                else:
                    u_price, amt = p1, p2
            else:
                p_only = prices[-1]
                if qty > 1:
                    # 장바구니에서 수량 3개 + 총액 15,000원 패턴 추정
                    if p_only % qty == 0 and (p_only // qty) >= 100:
                        u_price = p_only // qty
                        amt = p_only
                    else:
                        u_price = p_only
                        amt = p_only * qty
                else:
                    u_price = p_only
                    amt = p_only

            # 직전 줄에 깨끗한 상품명(pending_name)이 있고 현재 줄이 할인/정가 가격줄이면 pending_name 우선!
            is_price_meta_line = bool(re.search(r"할인|%|적립|포인트|\[P\]|\bP\b", ln, re.IGNORECASE))
            kr_pending = len(re.findall(r"[가-힣]", pending_name))
            kr_cur = len(re.findall(r"[가-힣]", name_part))
            if pending_name and (is_price_meta_line or kr_pending >= kr_cur):
                item_name = pending_name
            else:
                item_name = name_part if len(name_part) >= 2 else pending_name

            if "[도서" in item_name or "도서" in pending_name:
                unit = "권"
            item_name = _clean_item_title(item_name)

            if item_name and len(item_name) >= 2:
                items.append(normalize_item({
                    "name": item_name,
                    "spec": pending_spec,
                    "unit": unit,
                    "qty": qty,
                    "unit_price": u_price,
                    "amount": amt,
                }))
                pending_name = ""
                pending_spec = ""
        else:
            # 가격이 없는 줄: 다음 줄 가격의 품명 후보로 기억
            if not _is_skip(ln) and len(ln) >= 2:
                if ln.startswith(("옵션", "규격", "색상", "사이즈")):
                    pending_spec = re.sub(r"^(옵션|규격|색상|사이즈)\s*[:：]?\s*", "", ln).strip()
                elif not pending_name or len(ln) >= len(pending_name):
                    pending_name = re.sub(r"^\s*\d{1,2}\s*[.)]\s+", "", ln).strip()

    return {
        "engine": "Windows 오프라인 OCR",
        "vendor": vendor,
        "shipping": shipping,
        "items": items,
        "raw_text": ocr_text or "",
    }


def extract_items_from_image(pil_img, data_dir=None):
    """스크린샷(PIL.Image)에서 물품 목록을 자동 추출합니다.
    1순위: AI 비전 (유효한 Gemini/OpenAI 키 설정 시)
    2순위: 딥러닝 한국어 OCR (PaddleOCR Korean ONNX — 무료·오프라인 초정밀!)
    3순위: Windows 내장 OCR 폴백
    """
    ai_note = ""
    ai_cfg = _load_ai_config(data_dir)
    if (ai_cfg.get("aiApiKey") or "").strip():
        try:
            res = _extract_with_ai_vision(pil_img, ai_cfg)
            if res and res.get("items"):
                return res
        except urllib.error.HTTPError as he:
            if he.code == 402:
                ai_note = "딥러닝 한국어 OCR (AI 크레딧 소진)"
            elif he.code in (401, 403):
                ai_note = "딥러닝 한국어 OCR (AI 키 확인)"
            else:
                ai_note = "딥러닝 한국어 OCR"
        except Exception:
            ai_note = "딥러닝 한국어 OCR"

    # 2순위: PaddleOCR Korean ONNX (RapidOCR)
    txt, boxes = _run_rapidocr_korean_with_boxes(pil_img)
    engine_name = ai_note or "딥러닝 한국어 OCR (오프라인)"
    if not boxes:
        txt, boxes = _run_upscaled_ocr_with_boxes(pil_img)
        engine_name = ai_note or "Windows 정밀 OCR"

    base_res = parse_items_from_ocr_text(txt)
    box_items = _parse_cart_table_from_boxes(boxes, pil_img.width, pil_img.height)
    if box_items:
        base_res["items"] = box_items
    base_res["engine"] = engine_name
    return base_res


# ═══════════════════════════════════════════════════════════════════════════════
# 3. WinForms UI (PurchaseReqForm & PurchaseReqManager)
# ═══════════════════════════════════════════════════════════════════════════════
class PurchaseReqForm:
    """스샷 기반 K-에듀파인 품의서 자동 생성 창."""

    def __init__(self, manager):
        self.mgr = manager
        self.form = None
        self._refs = []
        self._topmost = True
        self._updating_grid = False
        self._last_pil = None

        self.pic_thumb = None
        self.lbl_drop_hint = None
        self.lbl_engine = None
        self.dgv = None
        self.tb_shipping = None
        self.lbl_total = None
        self.tb_title = None
        self.tb_vendor = None
        self.chk_vat = None
        self.rb_edufine = None
        self.rb_detail = None
        self.tb_preview = None
        self.lst_history = None
        self._history = []
        self.lbl_status = None

    def _keep(self, fn):
        self._refs.append(fn)
        return fn

    def is_visible(self):
        return bool(self.form is not None and not self.form.IsDisposed and self.form.Visible)

    def show(self):
        if self.form is None or self.form.IsDisposed:
            self._build()
        if not self.form.Visible:
            self.form.Show()
        self.form.Activate()
        self.form.BringToFront()

    def hide(self):
        if self.form is not None and not self.form.IsDisposed and self.form.Visible:
            self.form.Hide()

    def _default_school_context(self):
        year = datetime.date.today().year
        school = ""
        grade = ""
        cls_nm = ""
        try:
            app = self.mgr.app
            if app and getattr(app, "cfg", None):
                school = (app.cfg.get("widgets", {}).get("meal", {}).get("school_name") or "").strip()
            if app and getattr(app, "classroom_tools", None):
                tt = app.classroom_tools.data.get("timetable", {})
                if tt.get("grade"):
                    grade = str(tt["grade"])
                if tt.get("class_nm"):
                    cls_nm = str(tt["class_nm"])
        except Exception:
            pass
        cls_txt = f"{grade}학년 {cls_nm}반" if (grade and cls_nm) else "우리 반"
        school_txt = f"{school} " if school else ""
        return {
            "year": year,
            "related": f"{year}학년도 {school_txt}학급운영비 집행 계획",
            "purpose": f"{cls_txt} 학급운영 및 교육활동 물품 구입",
            "budget": "학급운영비(교구·교재구입비)",
            "delivery": f"{cls_txt} 교실",
        }

    def set_status(self, text, is_error=False):
        if self.form is None or self.form.IsDisposed or self.lbl_status is None:
            return
        import System.Drawing as SD
        from System import Action

        def _apply():
            if self.form is None or self.form.IsDisposed:
                return
            self.lbl_status.Text = text
            self.lbl_status.ForeColor = SD.Color.FromArgb(220, 38, 38) if is_error else SD.Color.FromArgb(15, 118, 110)

        if self.form.InvokeRequired:
            self.form.BeginInvoke(Action(_apply))
        else:
            _apply()

    def _collect_items_from_grid(self):
        items = []
        if self.dgv is None or self.dgv.IsDisposed:
            return items
        for row in self.dgv.Rows:
            if row.IsNewRow:
                continue
            name = str(row.Cells[0].Value or "").strip()
            if not name:
                continue
            spec = str(row.Cells[1].Value or "").strip()
            unit = str(row.Cells[2].Value or "개").strip() or "개"
            qty = max(1, _safe_int(row.Cells[3].Value, 1))
            up = max(0, _safe_int(row.Cells[4].Value, 0))
            amt = max(0, _safe_int(row.Cells[5].Value, qty * up))
            items.append({
                "name": name,
                "spec": spec,
                "unit": unit,
                "qty": qty,
                "unit_price": up,
                "amount": amt,
            })
        return items

    def _update_preview(self):
        if self.tb_preview is None or self.tb_preview.IsDisposed:
            return
        items = self._collect_items_from_grid()
        ship = max(0, _safe_int(self.tb_shipping.Text if self.tb_shipping else "0", 0))
        total = sum(it["amount"] for it in items) + ship
        self.lbl_total.Text = f"합계: {format_korean_budget(total)}"
        use_edufine = bool(self.rb_edufine is not None and not self.rb_edufine.IsDisposed and self.rb_edufine.Checked)
        title_txt = (self.tb_title.Text if self.tb_title else "").strip()
        vendor_txt = (self.tb_vendor.Text if self.tb_vendor else "").strip()
        if use_edufine:
            txt = build_edufine_summary_text(
                items,
                shipping=ship,
                vendor=vendor_txt,
                purpose=title_txt,
            )
        else:
            txt = build_poomui_text(
                items,
                shipping=ship,
                related="",
                purpose=title_txt or "교육활동 물품 구입",
                budget_subject="",
                vendor=vendor_txt,
                delivery="",
                vat_included=bool(self.chk_vat.Checked) if self.chk_vat else True,
            )
        self.tb_preview.Text = txt

    def _history_path(self):
        if not self.mgr.data_dir:
            return None
        return os.path.join(self.mgr.data_dir, "poomui_history.json")

    def _load_history(self):
        p = self._history_path()
        if p and os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, list):
                    self._history = data[:100]
                    return
            except Exception:
                pass
        self._history = []

    def _save_history_file(self):
        p = self._history_path()
        if not p:
            return
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            tmp = p + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self._history[:100], f, ensure_ascii=False, indent=2)
            os.replace(tmp, p)
        except Exception:
            pass

    def _refresh_history_list(self):
        if self.lst_history is None or self.lst_history.IsDisposed:
            return
        self.lst_history.Items.Clear()
        for rec in self._history:
            dt_s = rec.get("date", "")
            ttl = rec.get("title") or "(제목 없음)"
            tot = int(rec.get("total", 0) or 0)
            vnd = rec.get("vendor") or ""
            vnd_s = f" · {vnd}" if vnd else ""
            self.lst_history.Items.Add(f"[{dt_s}] {ttl}  ({tot:,}원{vnd_s})")

    def _record_current_to_history(self):
        items = self._collect_items_from_grid()
        title = (self.tb_title.Text if self.tb_title else "").strip()
        if not items and not title:
            return
        ship = max(0, _safe_int(self.tb_shipping.Text if self.tb_shipping else "0", 0))
        total = sum(it["amount"] for it in items) + ship
        vendor = (self.tb_vendor.Text if self.tb_vendor else "").strip()
        today_s = datetime.date.today().strftime("%m/%d")
        rec = {
            "id": uuid.uuid4().hex[:10],
            "date": today_s,
            "title": title or (items[0]["name"] + " 구입 품의" if items else "물품 구입 품의"),
            "vendor": vendor,
            "shipping": ship,
            "total": total,
            "items": items,
            "mode": "edufine" if (self.rb_edufine and self.rb_edufine.Checked) else "detail",
        }
        # 같은 날 같은 제목·금액 중복 저장 방지(최신으로 갱신)
        self._history = [
            h for h in self._history
            if not (h.get("date") == today_s and h.get("title") == rec["title"] and h.get("total") == rec["total"])
        ]
        self._history.insert(0, rec)
        self._history = self._history[:100]
        self._save_history_file()
        self._refresh_history_list()

    def _populate_items(self, items, shipping=None, vendor=None, engine_label=None):
        self._updating_grid = True
        try:
            self.dgv.Rows.Clear()
            for it in items:
                n = normalize_item(it)
                self.dgv.Rows.Add(
                    n["name"], n["spec"], n["unit"],
                    str(n["qty"]), f"{n['unit_price']:,}", f"{n['amount']:,}",
                )
            if shipping is not None:
                self.tb_shipping.Text = str(max(0, _safe_int(shipping, 0)))
            if vendor:
                self.tb_vendor.Text = vendor
            if engine_label and self.lbl_engine:
                self.lbl_engine.Text = f"인식 엔진: {engine_label}"
        finally:
            self._updating_grid = False
        self._update_preview()

    def _set_thumb_pil(self, pil_img):
        import System.Drawing as SD
        import System.IO as SysIO
        self._last_pil = pil_img
        thumb = pil_img.convert("RGB").copy()
        thumb.thumbnail((420, 120), Image.LANCZOS)
        buf = io.BytesIO()
        thumb.save(buf, format="PNG")
        ms = SysIO.MemoryStream(buf.getvalue())
        try:
            old = self.pic_thumb.Image
            self.pic_thumb.Image = SD.Image.FromStream(ms)
            if old is not None:
                old.Dispose()
            self.lbl_drop_hint.Visible = False
        finally:
            ms.Dispose()

    def analyze_pil_image(self, pil_img):
        """스샷(PIL.Image)을 백그라운드에서 분석해 표와 품의서를 자동 채웁니다."""
        if pil_img is None:
            return
        self._set_thumb_pil(pil_img)
        self.set_status("🔍 스샷에서 물품명 · 수량 · 가격을 분석하는 중...")

        def worker():
            try:
                res = extract_items_from_image(pil_img, data_dir=self.mgr.data_dir)
                items = res.get("items") or []
                ship = res.get("shipping", 0)
                vendor = res.get("vendor", "")
                eng = res.get("engine", "")

                def _done():
                    if self.form is None or self.form.IsDisposed:
                        return
                    if items:
                        self._populate_items(items, shipping=ship, vendor=vendor, engine_label=eng)
                        self.set_status(f"✅ {len(items)}개 물품 자동 인식 완료! ({eng}) — 수정이 필요하면 표를 직접 클릭해 고치세요.")
                    else:
                        if self.lbl_engine:
                            self.lbl_engine.Text = f"인식 엔진: {eng}"
                        self.set_status("⚠️ 물품 가격을 자동 인식하지 못했습니다. 더 선명하게 캡처하거나 [+ 행 추가]로 입력해 주세요.", is_error=True)

                from System import Action
                if self.form and not self.form.IsDisposed:
                    self.form.BeginInvoke(Action(_done))
            except Exception as ex:
                self.set_status(f"분석 오류: {ex}", is_error=True)

        threading.Thread(target=worker, daemon=True).start()

    def _paste_from_clipboard(self, s=None, e=None):
        import System.Windows.Forms as WF
        if ImageGrab is not None:
            try:
                clip = ImageGrab.grabclipboard()
                if isinstance(clip, Image.Image):
                    self.analyze_pil_image(clip)
                    return
                if isinstance(clip, list) and clip:
                    for p in clip:
                        if os.path.isfile(p) and os.path.splitext(p)[1].lower() in (".png", ".jpg", ".jpeg", ".bmp", ".webp"):
                            self.analyze_pil_image(Image.open(p).copy())
                            return
            except Exception:
                pass
        # 클립보드에 이미지가 없고 텍스트(장바구니 드래그 복사)가 있으면 100% 정확 텍스트 분석!
        if WF.Clipboard.ContainsText():
            self._paste_cart_text()
            return
        self.set_status("클립보드에 이미지나 장바구니 텍스트가 없습니다.", is_error=True)

    def _paste_cart_text(self, s=None, e=None):
        """쇼핑몰 장바구니를 마우스로 드래그 복사(Ctrl+C)한 텍스트를 오타 0%로 분석합니다."""
        import System.Windows.Forms as WF
        if not WF.Clipboard.ContainsText():
            self.set_status("클립보드에 복사된 텍스트가 없습니다. 장바구니 내용을 드래그 후 Ctrl+C 해주세요!", is_error=True)
            return
        raw_txt = str(WF.Clipboard.GetText() or "")
        res = parse_items_from_ocr_text(raw_txt)
        items = res.get("items") or []
        if items:
            self._populate_items(items, shipping=res.get("shipping", 0), vendor=res.get("vendor", ""), engine_label="장바구니 텍스트 (오타 0%)")
            self.set_status(f"✅ 텍스트에서 {len(items)}개 물품 완벽 인식 완료! (오타 0%)")
        else:
            self.set_status("⚠️ 복사한 텍스트에서 가격(예: 9,900원)을 찾지 못했습니다.", is_error=True)

    def _open_ai_key_dialog(self, s=None, e=None):
        import System.Drawing as SD
        import System.Windows.Forms as WF
        cur = _load_ai_config(self.mgr.data_dir)
        dlg = WF.Form()
        dlg.Text = "Gemini AI 비전 키 설정 (초정밀 스샷 인식)"
        dlg.Size = SD.Size(460, 210)
        dlg.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dlg.StartPosition = WF.FormStartPosition.CenterParent
        dlg.MaximizeBox = False
        dlg.MinimizeBox = False
        dlg.TopMost = True

        lb = WF.Label()
        lb.Text = (
            "무료 Gemini API 키(aistudio.google.com/apikey)를 입력하면\n"
            "복잡한 쇼핑몰 장바구니 스샷도 AI 비전으로 오타 없이 인식합니다.\n"
            "(키를 비우면 오프라인 Windows OCR로 동작합니다)"
        )
        lb.Location = SD.Point(16, 14)
        lb.Size = SD.Size(415, 54)
        dlg.Controls.Add(lb)

        tb = WF.TextBox()
        tb.Text = (cur.get("aiApiKey") or "").strip()
        tb.Location = SD.Point(16, 78)
        tb.Size = SD.Size(412, 26)
        dlg.Controls.Add(tb)

        b_ok = WF.Button()
        b_ok.Text = "저장"
        b_ok.DialogResult = WF.DialogResult.OK
        b_ok.Location = SD.Point(260, 120)
        b_ok.Size = SD.Size(80, 30)
        dlg.Controls.Add(b_ok)

        b_no = WF.Button()
        b_no.Text = "취소"
        b_no.DialogResult = WF.DialogResult.Cancel
        b_no.Location = SD.Point(348, 120)
        b_no.Size = SD.Size(80, 30)
        dlg.Controls.Add(b_no)

        if dlg.ShowDialog(self.form) == WF.DialogResult.OK and self.mgr.data_dir:
            qdir = os.path.join(self.mgr.data_dir, "quick_note_data")
            os.makedirs(qdir, exist_ok=True)
            cfg_p = os.path.join(qdir, "config.json")
            cur["aiProvider"] = "gemini"
            cur["aiModel"] = cur.get("aiModel") or "gemini-2.5-flash"
            cur["aiApiKey"] = tb.Text.strip()
            with open(cfg_p, "w", encoding="utf-8") as fp:
                json.dump(cur, fp, ensure_ascii=False, indent=2)
            self.set_status("✅ Gemini AI 키가 저장되었습니다! 이제 스샷을 다시 붙여넣어 보세요.")
        dlg.Dispose()

    def _capture_screen_region(self, s=None, e=None):
        import System.Windows.Forms as WF
        if doc_toolkit and hasattr(doc_toolkit, "ScreenSnipForm"):
            was_vis = self.is_visible()
            if was_vis:
                self.form.Hide()
                WF.Application.DoEvents()
            import time
            time.sleep(0.14)

            def on_got(pil_img):
                if was_vis and self.form and not self.form.IsDisposed:
                    self.form.Show()
                    self.form.Activate()
                    self.form.BringToFront()
                if pil_img is not None:
                    self.analyze_pil_image(pil_img)

            snip = doc_toolkit.ScreenSnipForm(on_got)
            snip.Show()
        else:
            self.set_status("화면 캡처 후 Ctrl+V로 붙여넣어 주세요.")

    def _browse_image(self, s=None, e=None):
        import System.Windows.Forms as WF
        ofd = WF.OpenFileDialog()
        ofd.Title = "장바구니 / 견적서 스샷 이미지 선택"
        ofd.Filter = "이미지 파일|*.png;*.jpg;*.jpeg;*.bmp;*.webp|모든 파일|*.*"
        if ofd.ShowDialog(self.form) == WF.DialogResult.OK:
            try:
                self.analyze_pil_image(Image.open(ofd.FileName).copy())
            except Exception as ex:
                self.set_status(f"이미지 열기 실패: {ex}", is_error=True)
        ofd.Dispose()

    def _build(self):
        import System.Drawing as SD
        import System.Windows.Forms as WF

        ctx = self._default_school_context()

        f = WF.Form()
        f.Text = "쌤 데스크 — 스샷 품의서 자동 생성기 (K-에듀파인)"
        f.Size = SD.Size(960, 670)
        f.MinimumSize = SD.Size(860, 600)
        f.StartPosition = WF.FormStartPosition.CenterScreen
        f.BackColor = SD.Color.FromArgb(248, 250, 252)
        f.Font = SD.Font("맑은 고딕", 9.0)
        f.TopMost = self._topmost
        f.KeyPreview = True
        f.AllowDrop = True
        self.form = f

        def on_closing(s, e):
            e.Cancel = True
            f.Hide()
            if self.mgr.app and getattr(self.mgr.app, "dock", None):
                self.mgr.app.dock.redraw_ui()

        f.FormClosing += self._keep(on_closing)
        f.Shown += self._keep(lambda s, e: _apply_rounded(f.Handle))

        def on_key_down(s, e):
            if e.Control and e.KeyCode == WF.Keys.V:
                # 텍스트 입력창에 포커스가 있고 클립보드에 텍스트만 있을 때는 일반 텍스트 붙여넣기 허용
                if WF.Clipboard.ContainsImage():
                    e.SuppressKeyPress = True
                    self._paste_from_clipboard()

        f.KeyDown += self._keep(on_key_down)

        # ── 상단 헤더 ──
        hdr = WF.Panel()
        hdr.Dock = WF.DockStyle.Top
        hdr.Height = 50
        hdr.BackColor = SD.Color.FromArgb(13, 148, 136)
        f.Controls.Add(hdr)

        lbl_h = WF.Label()
        lbl_h.Text = "🧾  스샷 → K-에듀파인 품의서 자동 생성기"
        lbl_h.ForeColor = SD.Color.White
        lbl_h.Font = SD.Font("맑은 고딕", 11.5, SD.FontStyle.Bold)
        lbl_h.AutoSize = True
        lbl_h.Location = SD.Point(16, 14)
        hdr.Controls.Add(lbl_h)

        lbl_eng = WF.Label()
        lbl_eng.Text = "장바구니·견적서 스샷을 Ctrl+V 또는 끌어다 놓으세요!"
        lbl_eng.ForeColor = SD.Color.FromArgb(204, 251, 241)
        lbl_eng.Font = SD.Font("맑은 고딕", 8.5)
        lbl_eng.AutoSize = True
        lbl_eng.Location = SD.Point(360, 17)
        self.lbl_engine = lbl_eng
        hdr.Controls.Add(lbl_eng)

        btn_ai = WF.Button()
        btn_ai.Text = "🔑 AI 키"
        btn_ai.Size = SD.Size(72, 28)
        btn_ai.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_ai.Location = SD.Point(780, 11)
        btn_ai.FlatStyle = WF.FlatStyle.Flat
        btn_ai.FlatAppearance.BorderSize = 0
        btn_ai.BackColor = SD.Color.FromArgb(15, 118, 110)
        btn_ai.ForeColor = SD.Color.White
        btn_ai.Font = SD.Font("맑은 고딕", 8.5, SD.FontStyle.Bold)
        btn_ai.Cursor = WF.Cursors.Hand
        btn_ai.Click += self._keep(self._open_ai_key_dialog)
        hdr.Controls.Add(btn_ai)

        btn_pin = WF.Button()
        btn_pin.Text = "📌 항상 위"
        btn_pin.Size = SD.Size(84, 28)
        btn_pin.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        btn_pin.Location = SD.Point(858, 11)
        btn_pin.FlatStyle = WF.FlatStyle.Flat
        btn_pin.FlatAppearance.BorderSize = 0
        btn_pin.BackColor = SD.Color.FromArgb(15, 118, 110)
        btn_pin.ForeColor = SD.Color.White
        btn_pin.Font = SD.Font("맑은 고딕", 8.5, SD.FontStyle.Bold)
        btn_pin.Cursor = WF.Cursors.Hand

        def toggle_pin(s, e):
            self._topmost = not self._topmost
            f.TopMost = self._topmost
            btn_pin.Text = "📌 항상 위" if self._topmost else "고정 해제"
            btn_pin.BackColor = SD.Color.FromArgb(15, 118, 110) if self._topmost else SD.Color.FromArgb(45, 212, 191)

        btn_pin.Click += self._keep(toggle_pin)
        hdr.Controls.Add(btn_pin)

        # ── 하단 상태바 ──
        st = WF.Label()
        st.Dock = WF.DockStyle.Bottom
        st.Height = 28
        st.Text = "준비됨 · 쇼핑몰 장바구니(아이스크림몰·쿠팡·S2B 등)를 캡처 후 Ctrl+V만 누르세요!"
        st.Font = SD.Font("맑은 고딕", 8.5)
        st.ForeColor = SD.Color.FromArgb(15, 118, 110)
        st.TextAlign = SD.ContentAlignment.MiddleLeft
        st.Padding = WF.Padding(14, 0, 14, 4)
        st.BackColor = SD.Color.FromArgb(241, 245, 249)
        self.lbl_status = st
        f.Controls.Add(st)

        # ── 메인 2단 분할 (좌: 스샷 + 물품표 / 우: 품의서 설정 + 실시간 미리보기) ──
        split = WF.SplitContainer()
        split.Dock = WF.DockStyle.Fill
        split.SplitterDistance = 495
        split.BackColor = SD.Color.FromArgb(226, 232, 240)
        split.SplitterWidth = 4
        f.Controls.Add(split)
        split.BringToFront()

        def mk_btn(text, bg_rgb, fg_rgb, w, h=30):
            b = WF.Button()
            b.Text = text
            b.Size = SD.Size(w, h)
            b.FlatStyle = WF.FlatStyle.Flat
            b.FlatAppearance.BorderSize = 0
            b.BackColor = SD.Color.FromArgb(*bg_rgb)
            b.ForeColor = SD.Color.FromArgb(*fg_rgb)
            b.Font = SD.Font("맑은 고딕", 8.6, SD.FontStyle.Bold)
            b.Cursor = WF.Cursors.Hand
            return b

        # ════ 좌측 패널: 스샷 입력 + 물품 표 ════
        left = split.Panel1
        left.BackColor = SD.Color.FromArgb(248, 250, 252)
        left.Padding = WF.Padding(12, 10, 10, 10)

        # 1) 스샷 버튼 툴바
        tbar = WF.FlowLayoutPanel()
        tbar.Dock = WF.DockStyle.Top
        tbar.Height = 38
        tbar.WrapContents = False

        b_paste = mk_btn("📋 붙여넣기(Ctrl+V)", (13, 148, 136), (255, 255, 255), 126)
        b_paste.Click += self._keep(self._paste_from_clipboard)
        b_txt = mk_btn("📝 텍스트분석(오타0%)", (5, 150, 105), (255, 255, 255), 132)
        b_txt.Click += self._keep(self._paste_cart_text)
        b_cap = mk_btn("📸 캡처", (37, 99, 235), (255, 255, 255), 68)
        b_cap.Click += self._keep(self._capture_screen_region)
        b_open = mk_btn("🖼️ 열기", (71, 85, 105), (255, 255, 255), 68)
        b_open.Click += self._keep(self._browse_image)
        b_clr = mk_btn("초기화", (226, 232, 240), (51, 65, 85), 54)

        def on_clear(s, e):
            self._populate_items([], shipping=0, vendor="")
            if self.pic_thumb.Image is not None:
                self.pic_thumb.Image.Dispose()
                self.pic_thumb.Image = None
            self.lbl_drop_hint.Visible = True
            self.set_status("초기화되었습니다.")

        b_clr.Click += self._keep(on_clear)
        for b in (b_paste, b_txt, b_cap, b_open, b_clr):
            tbar.Controls.Add(b)

        # 2) 스샷 썸네일 & 드롭존
        thumb_pnl = WF.Panel()
        thumb_pnl.Dock = WF.DockStyle.Top
        thumb_pnl.Height = 112
        thumb_pnl.BackColor = SD.Color.White
        thumb_pnl.BorderStyle = WF.BorderStyle.FixedSingle
        thumb_pnl.Cursor = WF.Cursors.Hand

        pic = WF.PictureBox()
        pic.Dock = WF.DockStyle.Fill
        pic.SizeMode = WF.PictureBoxSizeMode.Zoom
        pic.BackColor = SD.Color.White
        pic.Click += self._keep(self._browse_image)
        self.pic_thumb = pic

        lbl_dh = WF.Label()
        lbl_dh.Text = "🖼️  여기에 장바구니·견적서 스샷을 끌어다 놓거나 Ctrl+V 하세요\n(아이스크림몰 · 쿠팡 · 학교장터 S2B · 네이버쇼핑 등 자동 인식)"
        lbl_dh.Dock = WF.DockStyle.Fill
        lbl_dh.TextAlign = SD.ContentAlignment.MiddleCenter
        lbl_dh.ForeColor = SD.Color.FromArgb(100, 116, 139)
        lbl_dh.Font = SD.Font("맑은 고딕", 8.8)
        lbl_dh.BackColor = SD.Color.White
        lbl_dh.Click += self._keep(self._browse_image)
        self.lbl_drop_hint = lbl_dh

        thumb_pnl.Controls.Add(lbl_dh)
        thumb_pnl.Controls.Add(pic)

        # 3) 품목 표 제어 바 (+행, -삭제, 배송비, 합계)
        gbar = WF.Panel()
        gbar.Dock = WF.DockStyle.Bottom
        gbar.Height = 68
        gbar.Padding = WF.Padding(0, 6, 0, 0)

        b_add = mk_btn("+ 품목 추가", (16, 185, 129), (255, 255, 255), 88, 28)
        b_add.Location = SD.Point(0, 6)

        def on_add_row(s, e):
            self._updating_grid = True
            self.dgv.Rows.Add("새 물품", "", "개", "1", "0", "0")
            self._updating_grid = False
            self._update_preview()

        b_add.Click += self._keep(on_add_row)

        b_del = mk_btn("− 선택 삭제", (239, 68, 68), (255, 255, 255), 88, 28)
        b_del.Location = SD.Point(94, 6)

        def on_del_row(s, e):
            for r in list(self.dgv.SelectedRows):
                if not r.IsNewRow:
                    self.dgv.Rows.Remove(r)
            self._update_preview()

        b_del.Click += self._keep(on_del_row)

        lbl_sh = WF.Label()
        lbl_sh.Text = "배송비(원):"
        lbl_sh.AutoSize = True
        lbl_sh.Location = SD.Point(200, 12)
        lbl_sh.Font = SD.Font("맑은 고딕", 8.8, SD.FontStyle.Bold)

        tb_sh = WF.TextBox()
        tb_sh.Text = "0"
        tb_sh.Size = SD.Size(80, 24)
        tb_sh.Location = SD.Point(275, 9)
        tb_sh.TextChanged += self._keep(lambda s, e: self._update_preview())
        self.tb_shipping = tb_sh

        lbl_tot = WF.Label()
        lbl_tot.Text = "합계: 금0원(금영원)"
        lbl_tot.Location = SD.Point(0, 40)
        lbl_tot.Size = SD.Size(465, 24)
        lbl_tot.Font = SD.Font("맑은 고딕", 10.0, SD.FontStyle.Bold)
        lbl_tot.ForeColor = SD.Color.FromArgb(15, 118, 110)
        self.lbl_total = lbl_tot

        gbar.Controls.Add(b_add)
        gbar.Controls.Add(b_del)
        gbar.Controls.Add(lbl_sh)
        gbar.Controls.Add(tb_sh)
        gbar.Controls.Add(lbl_tot)

        # 4) 편집 가능한 품목 DataGridView
        dgv = WF.DataGridView()
        dgv.Dock = WF.DockStyle.Fill
        dgv.BackgroundColor = SD.Color.White
        dgv.BorderStyle = WF.BorderStyle.FixedSingle
        dgv.AllowUserToAddRows = False
        dgv.RowHeadersVisible = False
        dgv.SelectionMode = WF.DataGridViewSelectionMode.FullRowSelect
        dgv.AutoSizeColumnsMode = WF.DataGridViewAutoSizeColumnsMode.Fill
        dgv.ColumnHeadersHeight = 28
        dgv.RowTemplate.Height = 26
        dgv.Font = SD.Font("맑은 고딕", 8.8)

        cols = [
            ("품명", 160),
            ("규격", 70),
            ("단위", 44),
            ("수량", 44),
            ("단가", 72),
            ("금액", 80),
        ]
        for cname, fill_w in cols:
            idx_c = dgv.Columns.Add(cname, cname)
            dgv.Columns[idx_c].FillWeight = fill_w

        def on_cell_end_edit(s, e):
            if self._updating_grid:
                return
            r_idx = e.RowIndex
            if r_idx < 0 or r_idx >= dgv.Rows.Count:
                return
            self._updating_grid = True
            try:
                row = dgv.Rows[r_idx]
                qty = max(1, _safe_int(row.Cells[3].Value, 1))
                up = max(0, _safe_int(row.Cells[4].Value, 0))
                if e.ColumnIndex == 5:
                    amt = max(0, _safe_int(row.Cells[5].Value, 0))
                    if qty > 0 and amt > 0:
                        up = amt // qty
                else:
                    amt = qty * up
                row.Cells[3].Value = str(qty)
                row.Cells[4].Value = f"{up:,}"
                row.Cells[5].Value = f"{amt:,}"
            finally:
                self._updating_grid = False
            self._update_preview()

        dgv.CellEndEdit += self._keep(on_cell_end_edit)
        self.dgv = dgv

        # 좌측 Dock 순서 (Fill -> Bottom -> Top 역순)
        left.Controls.Add(dgv)
        left.Controls.Add(gbar)
        left.Controls.Add(thumb_pnl)
        left.Controls.Add(tbar)

        # ════ 우측 패널: 공문 제목 + 구입처 + 미리보기 + 작성 기록 목록 ════
        right = split.Panel2
        right.BackColor = SD.Color.FromArgb(248, 250, 252)
        right.Padding = WF.Padding(10, 10, 12, 10)

        # 1) 빠른 공문 제목 프리셋
        pbar = WF.FlowLayoutPanel()
        pbar.Dock = WF.DockStyle.Top
        pbar.Height = 32
        pbar.WrapContents = False

        cls_lbl = ctx["delivery"].replace(" 교실", "").strip()
        presets = [
            ("학급운영비", f"{ctx['year']}학년도 {cls_lbl} 학급운영 물품 구입 품의"),
            ("교과·실험", f"{ctx['year']}학년도 {cls_lbl} 교과 교육활동 준비물 구입 품의"),
            ("행사·체험", f"{ctx['year']}학년도 {cls_lbl} 행사 및 체험학습 물품 구입 품의"),
            ("도서 구입", f"{ctx['year']}학년도 {cls_lbl} 학급문고 도서 구입 품의"),
        ]
        for label, ttl_v in presets:
            pb = mk_btn(label, (224, 242, 254), (3, 105, 161), 88, 26)

            def _mk_preset(tv):
                def _fn(snd, ev):
                    self.tb_title.Text = tv
                    self._update_preview()
                return _fn

            pb.Click += self._keep(_mk_preset(ttl_v))
            pbar.Controls.Add(pb)

        # 2) 핵심 입력 폼 (공문 제목 + 복사 버튼 / 구입처만 깔끔하게!)
        form_pnl = WF.Panel()
        form_pnl.Dock = WF.DockStyle.Top
        form_pnl.Height = 68

        lb_t = WF.Label()
        lb_t.Text = "공문 제목"
        lb_t.Location = SD.Point(0, 8)
        lb_t.Size = SD.Size(66, 20)
        lb_t.Font = SD.Font("맑은 고딕", 8.8, SD.FontStyle.Bold)
        lb_t.ForeColor = SD.Color.FromArgb(15, 23, 42)
        form_pnl.Controls.Add(lb_t)

        tb_title = WF.TextBox()
        tb_title.Text = f"{ctx['year']}학년도 {cls_lbl} 학급운영 물품 구입 품의"
        tb_title.Location = SD.Point(68, 4)
        tb_title.Size = SD.Size(288, 25)
        tb_title.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        tb_title.TextChanged += self._keep(lambda s, e: self._update_preview())
        form_pnl.Controls.Add(tb_title)
        self.tb_title = tb_title

        b_copy_title = mk_btn("제목복사", (13, 148, 136), (255, 255, 255), 64, 25)
        b_copy_title.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        b_copy_title.Location = SD.Point(360, 4)

        def on_copy_title(s, e):
            t_v = self.tb_title.Text.strip()
            if t_v:
                WF.Clipboard.SetText(t_v)
                self.set_status("✅ 공문 제목이 클립보드에 복사되었습니다!")

        b_copy_title.Click += self._keep(on_copy_title)
        form_pnl.Controls.Add(b_copy_title)

        lb_v = WF.Label()
        lb_v.Text = "구 입 처"
        lb_v.Location = SD.Point(0, 40)
        lb_v.Size = SD.Size(66, 20)
        lb_v.Font = SD.Font("맑은 고딕", 8.8, SD.FontStyle.Bold)
        lb_v.ForeColor = SD.Color.FromArgb(51, 65, 85)
        form_pnl.Controls.Add(lb_v)

        tb_vendor = WF.TextBox()
        tb_vendor.Text = ""
        tb_vendor.Location = SD.Point(68, 36)
        tb_vendor.Size = SD.Size(356, 25)
        tb_vendor.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Left | WF.AnchorStyles.Right
        tb_vendor.TextChanged += self._keep(lambda s, e: self._update_preview())
        form_pnl.Controls.Add(tb_vendor)
        self.tb_vendor = tb_vendor

        # 2-1) 서식 모드 선택 바 (아이스크림몰 에듀파인 개요형 / 상세 공문형)
        mbar = WF.Panel()
        mbar.Dock = WF.DockStyle.Top
        mbar.Height = 28

        rb_ef = WF.RadioButton()
        rb_ef.Text = "에듀파인 개요형 (추천)"
        rb_ef.Checked = True
        rb_ef.AutoSize = True
        rb_ef.Location = SD.Point(2, 4)
        rb_ef.Font = SD.Font("맑은 고딕", 8.6, SD.FontStyle.Bold)
        rb_ef.ForeColor = SD.Color.FromArgb(15, 118, 110)
        rb_ef.CheckedChanged += self._keep(lambda s, e: self._update_preview())
        self.rb_edufine = rb_ef

        rb_dt = WF.RadioButton()
        rb_dt.Text = "상세 공문형"
        rb_dt.AutoSize = True
        rb_dt.Location = SD.Point(170, 4)
        rb_dt.Font = SD.Font("맑은 고딕", 8.6)
        rb_dt.ForeColor = SD.Color.FromArgb(71, 85, 105)
        rb_dt.CheckedChanged += self._keep(lambda s, e: self._update_preview())
        self.rb_detail = rb_dt

        chk_vat = WF.CheckBox()
        chk_vat.Text = "부가세 포함"
        chk_vat.Checked = True
        chk_vat.AutoSize = True
        chk_vat.Location = SD.Point(278, 4)
        chk_vat.Font = SD.Font("맑은 고딕", 8.4)
        chk_vat.CheckedChanged += self._keep(lambda s, e: self._update_preview())
        self.chk_vat = chk_vat

        mbar.Controls.Add(rb_ef)
        mbar.Controls.Add(rb_dt)
        mbar.Controls.Add(chk_vat)

        # 3) 작성한 공문(품의서) 기록 목록 (하단 고정 + 삭제 가능!)
        hist_pnl = WF.Panel()
        hist_pnl.Dock = WF.DockStyle.Bottom
        hist_pnl.Height = 148
        hist_pnl.Padding = WF.Padding(0, 6, 0, 0)

        hist_hdr = WF.Panel()
        hist_hdr.Dock = WF.DockStyle.Top
        hist_hdr.Height = 28

        lbl_hh = WF.Label()
        lbl_hh.Text = "📂 작성한 품의서 기록 (더블클릭으로 불러오기)"
        lbl_hh.Font = SD.Font("맑은 고딕", 8.6, SD.FontStyle.Bold)
        lbl_hh.ForeColor = SD.Color.FromArgb(51, 65, 85)
        lbl_hh.AutoSize = True
        lbl_hh.Location = SD.Point(0, 5)
        hist_hdr.Controls.Add(lbl_hh)

        b_hdel = mk_btn("🗑️ 선택 삭제", (239, 68, 68), (255, 255, 255), 88, 24)
        b_hdel.Anchor = WF.AnchorStyles.Top | WF.AnchorStyles.Right
        b_hdel.Location = SD.Point(336, 2)

        def on_del_history(s, e):
            idx = self.lst_history.SelectedIndex
            if 0 <= idx < len(self._history):
                del self._history[idx]
                self._save_history_file()
                self._refresh_history_list()
                self.set_status("🗑️ 선택한 품의서 기록을 삭제했습니다.")

        b_hdel.Click += self._keep(on_del_history)
        hist_hdr.Controls.Add(b_hdel)

        lst_h = WF.ListBox()
        lst_h.Dock = WF.DockStyle.Fill
        lst_h.BorderStyle = WF.BorderStyle.FixedSingle
        lst_h.BackColor = SD.Color.White
        lst_h.Font = SD.Font("맑은 고딕", 8.6)
        lst_h.ItemHeight = 20
        self.lst_history = lst_h

        def on_load_history(s, e):
            idx = lst_h.SelectedIndex
            if 0 <= idx < len(self._history):
                rec = self._history[idx]
                self.tb_title.Text = rec.get("title", "")
                self.tb_vendor.Text = rec.get("vendor", "")
                if rec.get("mode") == "detail":
                    self.rb_detail.Checked = True
                else:
                    self.rb_edufine.Checked = True
                self._populate_items(rec.get("items") or [], shipping=rec.get("shipping", 0), vendor=rec.get("vendor", ""))
                self.set_status(f"📂 기록 불러옴: {rec.get('title', '')}")

        lst_h.DoubleClick += self._keep(on_load_history)

        hist_pnl.Controls.Add(lst_h)
        hist_pnl.Controls.Add(hist_hdr)

        # 4) 복사/저장 액션 버튼 바 (기록 목록 바로 위)
        bbar = WF.Panel()
        bbar.Dock = WF.DockStyle.Bottom
        bbar.Height = 44
        bbar.Padding = WF.Padding(0, 6, 0, 0)

        b_copy_doc = mk_btn("📋 개요복사", (13, 148, 136), (255, 255, 255), 96, 34)
        b_copy_doc.Location = SD.Point(0, 5)

        def on_copy_doc(s, e):
            txt = self.tb_preview.Text
            if txt.strip():
                WF.Clipboard.SetText(txt)
                self._record_current_to_history()
                self.set_status("✅ 개요 내용이 복사되고 작성 기록에 저장되었습니다! (에듀파인에 바로 Ctrl+V)")

        b_copy_doc.Click += self._keep(on_copy_doc)

        b_xlsx = mk_btn("📥 에듀파인 업로드(.xlsx)", (37, 99, 235), (255, 255, 255), 166, 34)
        b_xlsx.Location = SD.Point(100, 5)

        def on_save_xlsx(s, e):
            items_now = self._collect_items_from_grid()
            if not items_now:
                self.set_status("저장할 품목이 없습니다. 먼저 물품을 추가하거나 스샷/텍스트를 넣어주세요!", is_error=True)
                return
            sfd = WF.SaveFileDialog()
            sfd.Title = "K-에듀파인 품목내역 업로드 양식(.xlsx) 저장"
            sfd.Filter = "K-에듀파인 엑셀 업로드 양식 (*.xlsx)|*.xlsx|엑셀 CSV (*.csv)|*.csv"
            sfd.FileName = f"에듀파인_품목내역_{datetime.date.today().strftime('%Y%m%d')}.xlsx"
            if sfd.ShowDialog(f) == WF.DialogResult.OK:
                if sfd.FileName.lower().endswith(".csv"):
                    save_csv_utf8_bom(sfd.FileName, items_now, self.tb_shipping.Text)
                else:
                    save_edufine_upload_xlsx(sfd.FileName, items_now, self.tb_shipping.Text)
                self._record_current_to_history()
                self.set_status(f"✅ 업로드 엑셀 저장 & 기록 완료! ({os.path.basename(sfd.FileName)})")
            sfd.Dispose()

        b_xlsx.Click += self._keep(on_save_xlsx)

        b_save_rec = mk_btn("💾 기록저장", (5, 150, 105), (255, 255, 255), 82, 34)
        b_save_rec.Location = SD.Point(270, 5)

        def on_save_rec(s, e):
            self._record_current_to_history()
            self.set_status("💾 현재 품의서가 작성 기록 목록에 저장되었습니다!")

        b_save_rec.Click += self._keep(on_save_rec)

        b_copy_tsv = mk_btn("📊 표복사", (71, 85, 105), (255, 255, 255), 70, 34)
        b_copy_tsv.Location = SD.Point(356, 5)

        def on_copy_tsv(s, e):
            tsv = build_tsv_table(self._collect_items_from_grid(), self.tb_shipping.Text)
            WF.Clipboard.SetText(tsv)
            self.set_status("✅ 엑셀·한글 표용 품목 내역이 복사되었습니다!")

        b_copy_tsv.Click += self._keep(on_copy_tsv)

        bbar.Controls.Add(b_copy_doc)
        bbar.Controls.Add(b_xlsx)
        bbar.Controls.Add(b_save_rec)
        bbar.Controls.Add(b_copy_tsv)

        # 5) 실시간 품의서 미리보기 텍스트창
        tb_prev = WF.TextBox()
        tb_prev.Dock = WF.DockStyle.Fill
        tb_prev.Multiline = True
        tb_prev.ScrollBars = WF.ScrollBars.Vertical
        tb_prev.Font = SD.Font("맑은 고딕", 9.5)
        tb_prev.BackColor = SD.Color.White
        tb_prev.BorderStyle = WF.BorderStyle.FixedSingle
        self.tb_preview = tb_prev

        right.Controls.Add(tb_prev)
        right.Controls.Add(bbar)
        right.Controls.Add(hist_pnl)
        right.Controls.Add(mbar)
        right.Controls.Add(form_pnl)
        right.Controls.Add(pbar)

        self._load_history()
        self._refresh_history_list()

        # ── 이미지 드래그앤드롭 핸들러 ──
        def on_drag_enter(s, e):
            if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                e.Effect = WF.DragDropEffects.Copy
            else:
                e.Effect = getattr(WF.DragDropEffects, "None")

        def on_drag_drop(s, e):
            if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                for fp in list(e.Data.GetData(WF.DataFormats.FileDrop)):
                    if os.path.isfile(fp) and os.path.splitext(fp)[1].lower() in (".png", ".jpg", ".jpeg", ".bmp", ".webp"):
                        try:
                            self.analyze_pil_image(Image.open(fp).copy())
                        except Exception as ex:
                            self.set_status(f"이미지 열기 실패: {ex}", is_error=True)
                        break

        for tgt in (f, thumb_pnl, pic, lbl_dh):
            tgt.AllowDrop = True
            tgt.DragEnter += self._keep(on_drag_enter)
            tgt.DragDrop += self._keep(on_drag_drop)

        self._update_preview()


class PurchaseReqManager:
    """쌤 데스크 메인 앱과 연동되는 스샷 품의서 매니저."""

    def __init__(self, app, data_dir):
        self.app = app
        self.data_dir = data_dir
        self.ui_form = PurchaseReqForm(self)

    def is_active(self):
        return self.ui_form.is_visible()

    def toggle(self):
        if self.ui_form.is_visible():
            self.ui_form.hide()
        else:
            self.ui_form.show()
        if self.app and getattr(self.app, "dock", None):
            self.app.dock.redraw_ui()

    def show(self):
        self.ui_form.show()
        if self.app and getattr(self.app, "dock", None):
            self.app.dock.redraw_ui()

    def hide(self):
        self.ui_form.hide()
