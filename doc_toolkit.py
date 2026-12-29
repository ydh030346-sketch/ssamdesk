# -*- coding: utf-8 -*-
"""
쌤 데스크 — 올인원 문서·캡처·PDF·이미지 변환기 (doc_toolkit.py)
  Tab 1. 문서 변환      : 한글(.hwp/.hwpx) · 워드 · 엑셀 · PPT → PDF / PNG 이미지 일괄 변환
  Tab 2. 화면 캡처·OCR  : 드래그 영역 캡처 + 클립보드 이미지 → Windows 내장 한글/영어 OCR 즉시 추출
  Tab 3. PDF 도구       : PDF 합치기 · 페이지 추출/분할 · PDF → PNG 이미지 변환 (PyMuPDF)
  Tab 4. 이미지 도구    : PNG/JPG/WEBP 일괄 변환 · 크기 조절 · 교실 사진 용량 줄이기 (EXIF 회전 보정)
  Tab 5. 얼굴 모자이크  : YuNet 딥러닝 얼굴 자동 감지 · 클릭 ON/OFF 보정 · 드래그 수동 추가 · 일괄 저장/복사
  Tab 6. 배경 제거      : U2Net-P AI 자동 누끼 · 흰/단색 배경 투명화 · 여백 자동 자르기 · 투명 PNG 복사/일괄 저장
"""

import asyncio
import ctypes
import datetime
import io
import os
import subprocess
import sys
import tempfile
import threading
import time

from PIL import Image, ImageDraw, ImageFilter, ImageGrab, ImageOps

try:
    import numpy as np
except Exception:
    np = None

try:
    import onnxruntime as ort
except Exception:
    ort = None

import clr
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Drawing as SD
import System.Drawing.Drawing2D as SD2D
import System.Windows.Forms as WF

try:
    import pymupdf as fitz  # PyMuPDF
except Exception:
    fitz = None

from classroom_tools import (
    apply_rounded_corners,
    attach_magnetic_drag,
    c_hex,
    make_flat_button,
    PinButton,
)


# ═══════════════════════════════════════════════════════════════════════════════
# 1. 백엔드 엔진: Office/HWP COM 변환 · PyMuPDF · Windows OCR · Pillow
# ═══════════════════════════════════════════════════════════════════════════════
def convert_office_to_pdf(src_path, dst_pdf):
    """PC에 설치된 한컴오피스(한글) 또는 MS Office COM을 호출해 문서를 PDF로 변환합니다."""
    ext = os.path.splitext(src_path)[1].lower()
    src_abs = os.path.abspath(src_path)
    dst_abs = os.path.abspath(dst_pdf)
    os.makedirs(os.path.dirname(dst_abs), exist_ok=True)

    s_esc = src_abs.replace("'", "''")
    d_esc = dst_abs.replace("'", "''")

    if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff"):
        img = ImageOps.exif_transpose(Image.open(src_abs))
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            bg.paste(img, mask=img.split()[-1] if img.mode in ("RGBA", "LA") else None)
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        img.save(dst_abs, format="PDF", resolution=150.0)
        return dst_abs

    if ext in (".hwp", ".hwpx"):
        ps = (
            "$ErrorActionPreference='Stop'; "
            "$h = New-Object -ComObject HWPFrame.HwpObject; "
            "try { $h.RegisterModule('FilePathCheckDLL','FilePathCheckerModule') | Out-Null } catch {}; "
            f"$h.Open('{s_esc}', '', 'forceopen:true') | Out-Null; "
            f"$h.SaveAs('{d_esc}', 'PDF', '') | Out-Null; "
            "$h.Quit();"
        )
    elif ext in (".docx", ".doc", ".rtf"):
        ps = (
            "$ErrorActionPreference='Stop'; "
            "$w = New-Object -ComObject Word.Application; $w.Visible=$false; "
            f"$doc = $w.Documents.Open('{s_esc}', $false, $true); "
            f"$doc.ExportAsFixedFormat('{d_esc}', 17); "
            "$doc.Close($false); $w.Quit();"
        )
    elif ext in (".xlsx", ".xls"):
        ps = (
            "$ErrorActionPreference='Stop'; "
            "$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false; "
            f"$wb = $x.Workbooks.Open('{s_esc}', 0, $true); "
            f"$wb.ExportAsFixedFormat(0, '{d_esc}'); "
            "$wb.Close($false); $x.Quit();"
        )
    elif ext in (".pptx", ".ppt"):
        ps = (
            "$ErrorActionPreference='Stop'; "
            "$p = New-Object -ComObject PowerPoint.Application; "
            f"$prs = $p.Presentations.Open('{s_esc}', $true, $false, $false); "
            f"$prs.SaveAs('{d_esc}', 32); "
            "$prs.Close(); $p.Quit();"
        )
    else:
        raise ValueError(f"지원하지 않는 문서 형식입니다: {ext}")

    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
        capture_output=True,
        text=True,
        timeout=90,
        creationflags=0x08000000,  # CREATE_NO_WINDOW
    )
    if res.returncode != 0 or not os.path.exists(dst_abs):
        err = (res.stderr or res.stdout or "").strip()
        raise RuntimeError(f"변환 실패 ({os.path.basename(src_path)}): {err[:220]}")
    return dst_abs


def pdf_to_pngs(pdf_path, out_dir, dpi=200):
    """PyMuPDF(fitz)로 PDF의 모든 페이지를 고해상도 PNG 이미지로 변환합니다."""
    if fitz is None:
        raise RuntimeError("PDF 엔진(PyMuPDF)을 불러올 수 없습니다.")
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(pdf_path))[0]
    doc = fitz.open(pdf_path)
    out_files = []
    zoom = dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)
    try:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_p = os.path.join(out_dir, f"{stem}_{i:03d}.png")
            pix.save(out_p)
            out_files.append(out_p)
    finally:
        doc.close()
    return out_files


def merge_pdfs(pdf_paths, out_pdf):
    """여러 PDF 파일을 순서대로 하나의 PDF로 합칩니다."""
    if fitz is None:
        raise RuntimeError("PDF 엔진(PyMuPDF)을 불러올 수 없습니다.")
    merged = fitz.open()
    try:
        for p in pdf_paths:
            src = fitz.open(p)
            try:
                merged.insert_pdf(src)
            finally:
                src.close()
        os.makedirs(os.path.dirname(os.path.abspath(out_pdf)), exist_ok=True)
        merged.save(out_pdf)
    finally:
        merged.close()
    return out_pdf


def split_or_extract_pdf(pdf_path, out_dir, range_spec=""):
    """PDF를 페이지별로 나누거나 지정 범위(예: 1-3, 5)만 추출합니다."""
    if fitz is None:
        raise RuntimeError("PDF 엔진(PyMuPDF)을 불러올 수 없습니다.")
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(pdf_path))[0]
    src = fitz.open(pdf_path)
    total = len(src)
    out_files = []
    try:
        spec = (range_spec or "").strip()
        if not spec:
            # 전체 1페이지씩 분할
            for i in range(total):
                one = fitz.open()
                one.insert_pdf(src, from_page=i, to_page=i)
                op = os.path.join(out_dir, f"{stem}_p{i+1:03d}.pdf")
                one.save(op)
                one.close()
                out_files.append(op)
        else:
            # 지정 페이지 추출 (예: 1-3, 5, 7-8)
            pages = []
            for part in spec.split(","):
                part = part.strip()
                if not part:
                    continue
                if "-" in part:
                    a, b = part.split("-", 1)
                    s_i = max(1, int(a.strip()))
                    e_i = min(total, int(b.strip()))
                    pages.extend(range(s_i - 1, e_i))
                else:
                    p_i = int(part)
                    if 1 <= p_i <= total:
                        pages.append(p_i - 1)
            if not pages:
                raise ValueError("추출할 올바른 페이지 번호가 없습니다.")
            out_doc = fitz.open()
            for pi in pages:
                out_doc.insert_pdf(src, from_page=pi, to_page=pi)
            op = os.path.join(out_dir, f"{stem}_추출.pdf")
            out_doc.save(op)
            out_doc.close()
            out_files.append(op)
    finally:
        src.close()
    return out_files


def _to_rgb_for_export(img):
    if img.mode in ("RGBA", "LA", "P"):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        bg.paste(img, mask=img.split()[-1] if img.mode in ("RGBA", "LA") else None)
        return bg
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def batch_convert_images(paths, out_dir, fmt="JPEG", max_width=0, quality=82):
    """여러 이미지를 포맷 변환(JPG/PNG/WEBP/PDF 합치기/PDF 각각) · 크기 조절 · 용량 최적화합니다."""
    os.makedirs(out_dir, exist_ok=True)
    ext_map = {"JPEG": ".jpg", "PNG": ".png", "WEBP": ".webp", "PDF_EACH": ".pdf"}
    out_ext = ext_map.get(fmt, ".jpg")
    before_bytes = 0
    after_bytes = 0
    out_files = []

    if fmt == "PDF_MERGE":
        rgb_imgs = []
        for p in paths:
            before_bytes += os.path.getsize(p)
            img = ImageOps.exif_transpose(Image.open(p))
            if max_width > 0 and img.width > max_width:
                nh = max(1, round(img.height * max_width / img.width))
                img = img.resize((max_width, nh), Image.Resampling.LANCZOS)
            rgb_imgs.append(_to_rgb_for_export(img))
        if not rgb_imgs:
            return [], 0, 0
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dst = os.path.join(out_dir, f"이미지합본_{ts}.pdf")
        rgb_imgs[0].save(dst, format="PDF", save_all=True, append_images=rgb_imgs[1:], resolution=150.0)
        after_bytes = os.path.getsize(dst)
        return [dst], before_bytes, after_bytes

    for p in paths:
        before_bytes += os.path.getsize(p)
        img = Image.open(p)
        img = ImageOps.exif_transpose(img)
        if max_width > 0 and img.width > max_width:
            nh = max(1, round(img.height * max_width / img.width))
            img = img.resize((max_width, nh), Image.Resampling.LANCZOS)

        stem = os.path.splitext(os.path.basename(p))[0]
        dst = os.path.join(out_dir, f"{stem}{out_ext}")
        if os.path.abspath(dst) == os.path.abspath(p):
            dst = os.path.join(out_dir, f"{stem}_변환{out_ext}")

        if fmt == "JPEG":
            _to_rgb_for_export(img).save(dst, format="JPEG", quality=int(quality), optimize=True)
        elif fmt == "WEBP":
            img.save(dst, format="WEBP", quality=int(quality), method=4)
        elif fmt == "PDF_EACH":
            _to_rgb_for_export(img).save(dst, format="PDF", resolution=150.0)
        else:
            img.save(dst, format="PNG", optimize=True)

        after_bytes += os.path.getsize(dst)
        out_files.append(dst)

    return out_files, before_bytes, after_bytes


def run_windows_ocr_pil(pil_img):
    """Windows 내장 WinRT OCR 엔진(한국어 우선)으로 이미지에서 텍스트를 추출합니다."""
    async def _ocr_async(png_bytes):
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.globalization import Language
        from winrt.windows.graphics.imaging import BitmapDecoder
        from winrt.windows.storage.streams import InMemoryRandomAccessStream, DataWriter

        stream = InMemoryRandomAccessStream()
        writer = DataWriter(stream)
        writer.write_bytes(png_bytes)
        await writer.store_async()
        await writer.flush_async()
        stream.seek(0)

        decoder = await BitmapDecoder.create_async(stream)
        soft_bmp = await decoder.get_software_bitmap_async()

        engine = None
        for tag in ("ko-KR", "ko", "en-US"):
            try:
                lang = Language(tag)
                if OcrEngine.is_language_supported(lang):
                    engine = OcrEngine.try_create_from_language(lang)
                    if engine is not None:
                        break
            except Exception:
                pass
        if engine is None:
            engine = OcrEngine.try_create_from_user_profile_languages()
        if engine is None:
            raise RuntimeError("Windows OCR 언어팩을 찾을 수 없습니다.")

        res = await engine.recognize_async(soft_bmp)
        lines = [ln.text for ln in res.lines if ln.text]
        return "\r\n".join(lines)

    buf = io.BytesIO()
    pil_img.convert("RGBA").save(buf, format="PNG")
    return asyncio.run(_ocr_async(buf.getvalue()))


# ═══════════════════════════════════════════════════════════════════════════════
# 1-B. YuNet 딥러닝 얼굴 자동 감지 & 모자이크 엔진 (onnxruntime + numpy + Pillow)
# ═══════════════════════════════════════════════════════════════════════════════
_YUNET_SESSION = None
_YUNET_LOCK = threading.Lock()


def _find_yunet_model():
    cands = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            cands.append(os.path.join(sys._MEIPASS, "tools", "face_detection_yunet_2023mar.onnx"))
        cands.append(os.path.join(os.path.dirname(sys.executable), "tools", "face_detection_yunet_2023mar.onnx"))
    cands.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "tools", "face_detection_yunet_2023mar.onnx"))
    for p in cands:
        if os.path.exists(p):
            return p
    return cands[0]


def _get_yunet_session():
    global _YUNET_SESSION
    if _YUNET_SESSION is not None:
        return _YUNET_SESSION
    with _YUNET_LOCK:
        if _YUNET_SESSION is not None:
            return _YUNET_SESSION
        if ort is None or np is None:
            raise RuntimeError("얼굴 감지 엔진(onnxruntime/numpy)을 불러올 수 없습니다.")
        model_path = _find_yunet_model()
        if not os.path.exists(model_path):
            raise FileNotFoundError(f"얼굴 감지 모델 파일이 없습니다: {model_path}")
        _YUNET_SESSION = ort.InferenceSession(model_path, providers=["CPUExecutionProvider"])
        return _YUNET_SESSION


def _nms_boxes(boxes, scores, iou_thresh=0.35):
    if len(boxes) == 0:
        return []
    x1 = boxes[:, 0]
    y1 = boxes[:, 1]
    x2 = boxes[:, 2]
    y2 = boxes[:, 3]
    areas = np.maximum(0.0, x2 - x1) * np.maximum(0.0, y2 - y1)
    order = scores.argsort()[::-1]
    keep = []
    while order.size > 0:
        i = int(order[0])
        keep.append(i)
        if order.size == 1:
            break
        xx1 = np.maximum(x1[i], x1[order[1:]])
        yy1 = np.maximum(y1[i], y1[order[1:]])
        xx2 = np.minimum(x2[i], x2[order[1:]])
        yy2 = np.minimum(y2[i], y2[order[1:]])
        inter = np.maximum(0.0, xx2 - xx1) * np.maximum(0.0, yy2 - yy1)
        iou = inter / (areas[i] + areas[order[1:]] - inter + 1e-6)
        order = order[1:][iou <= iou_thresh]
    return keep


def detect_faces_pil(pil_img, score_thresh=0.50, nms_thresh=0.35, pad_ratio=0.14):
    """YuNet ONNX 모델로 PIL 이미지에서 모든 얼굴을 감지해 [{"box":[x1,y1,x2,y2], "enabled":True, "score":float}] 반환."""
    sess = _get_yunet_session()
    img = ImageOps.exif_transpose(pil_img).convert("RGB")
    orig_w, orig_h = img.size
    inp_size = 640
    scale = min(inp_size / max(1, orig_w), inp_size / max(1, orig_h))
    rw = max(1, int(round(orig_w * scale)))
    rh = max(1, int(round(orig_h * scale)))
    resized = img.resize((rw, rh), Image.LANCZOS)

    canvas = np.zeros((inp_size, inp_size, 3), dtype=np.uint8)
    canvas[:rh, :rw, :] = np.asarray(resized, dtype=np.uint8)
    bgr = canvas[:, :, ::-1].astype(np.float32)
    blob = np.transpose(bgr, (2, 0, 1))[None, :, :, :]

    inp_name = sess.get_inputs()[0].name
    outputs = sess.run(None, {inp_name: blob})
    all_boxes = []
    all_scores = []
    strides = (8, 16, 32)
    for idx, s in enumerate(strides):
        cls_p = outputs[idx][0].reshape(-1)
        obj_p = outputs[idx + 3][0].reshape(-1)
        bbox_p = outputs[idx + 6][0].reshape(-1, 4)
        scores = np.sqrt(np.clip(cls_p, 0.0, 1.0) * np.clip(obj_p, 0.0, 1.0))
        mask = scores >= score_thresh
        if not np.any(mask):
            continue
        cols = inp_size // s
        rows = inp_size // s
        gx, gy = np.meshgrid(np.arange(cols, dtype=np.float32), np.arange(rows, dtype=np.float32))
        gx = gx.reshape(-1)[mask]
        gy = gy.reshape(-1)[mask]
        bb = bbox_p[mask]
        sc = scores[mask]

        cx = (gx + bb[:, 0]) * s
        cy = (gy + bb[:, 1]) * s
        bw = np.exp(np.clip(bb[:, 2], -10.0, 10.0)) * s
        bh = np.exp(np.clip(bb[:, 3], -10.0, 10.0)) * s

        x1 = (cx - bw * 0.5) / scale
        y1 = (cy - bh * 0.5) / scale
        x2 = (cx + bw * 0.5) / scale
        y2 = (cy + bh * 0.5) / scale
        all_boxes.append(np.stack([x1, y1, x2, y2], axis=1))
        all_scores.append(sc)

    if not all_boxes:
        return []
    boxes = np.concatenate(all_boxes, axis=0)
    scores = np.concatenate(all_scores, axis=0)
    keep = _nms_boxes(boxes, scores, iou_thresh=nms_thresh)

    results = []
    for k in keep:
        x1, y1, x2, y2 = boxes[k]
        bw = x2 - x1
        bh = y2 - y1
        px = bw * pad_ratio
        py = bh * pad_ratio
        nx1 = max(0, int(round(x1 - px)))
        ny1 = max(0, int(round(y1 - py)))
        nx2 = min(orig_w, int(round(x2 + px)))
        ny2 = min(orig_h, int(round(y2 + py)))
        if nx2 - nx1 >= 8 and ny2 - ny1 >= 8:
            results.append({"box": [nx1, ny1, nx2, ny2], "enabled": True, "score": float(scores[k]), "manual": False})
    results.sort(key=lambda r: (r["box"][1] // 60, r["box"][0]))
    return results


def apply_face_mosaic(pil_img, regions, style="mosaic", strength="medium"):
    """선택된 얼굴/수동 영역에 모자이크·블러·스마일 스티커를 적용한 새 PIL.Image를 반환합니다."""
    out = ImageOps.exif_transpose(pil_img).convert("RGB")
    ow, oh = out.size
    for reg in regions:
        if not reg.get("enabled", True):
            continue
        x1, y1, x2, y2 = reg["box"]
        x1 = max(0, min(ow - 1, int(x1)))
        y1 = max(0, min(oh - 1, int(y1)))
        x2 = max(x1 + 1, min(ow, int(x2)))
        y2 = max(y1 + 1, min(oh, int(y2)))
        rw, rh = x2 - x1, y2 - y1
        if rw < 4 or rh < 4:
            continue

        crop = out.crop((x1, y1, x2, y2))
        mask = Image.new("L", (rw, rh), 0)
        md = ImageDraw.Draw(mask)
        if reg.get("manual"):
            md.rounded_rectangle([0, 0, rw - 1, rh - 1], radius=max(4, min(rw, rh) // 8), fill=255)
        else:
            md.ellipse([0, 0, rw - 1, rh - 1], fill=255)

        if style == "blur":
            ratio = {"light": 0.08, "medium": 0.14, "strong": 0.22}.get(strength, 0.14)
            rad = max(4, int(round(min(rw, rh) * ratio)))
            eff = crop.filter(ImageFilter.GaussianBlur(radius=rad))
            out.paste(eff, (x1, y1), mask)
        elif style == "sticker":
            eff = crop.copy()
            d = ImageDraw.Draw(eff)
            pad = max(1, min(rw, rh) // 24)
            d.ellipse([pad, pad, rw - pad - 1, rh - pad - 1], fill=(254, 240, 138), outline=(234, 179, 8), width=max(2, min(rw, rh) // 28))
            er = max(2, min(rw, rh) // 13)
            ex1, ex2, ey = int(rw * 0.34), int(rw * 0.66), int(rh * 0.40)
            d.ellipse([ex1 - er, ey - er, ex1 + er, ey + er], fill=(71, 85, 105))
            d.ellipse([ex2 - er, ey - er, ex2 + er, ey + er], fill=(71, 85, 105))
            d.arc([int(rw * 0.26), int(rh * 0.34), int(rw * 0.74), int(rh * 0.76)], start=20, end=160, fill=(71, 85, 105), width=max(2, min(rw, rh) // 24))
            out.paste(eff, (x1, y1), mask)
        else:
            divs = {"light": 12, "medium": 8, "strong": 5}.get(strength, 8)
            sw = max(3, min(rw, divs))
            sh = max(3, min(rh, max(3, int(round(divs * rh / max(1, rw))))))
            small = crop.resize((sw, sh), Image.BILINEAR)
            eff = small.resize((rw, rh), Image.NEAREST)
            out.paste(eff, (x1, y1), mask)
    return out


# ═══════════════════════════════════════════════════════════════════════════════
# 1-C. U2Net-P AI 배경 제거(누끼) & 단색 배경 투명화 엔진 (onnxruntime + numpy)
# ═══════════════════════════════════════════════════════════════════════════════
_U2NET_SESSION = None
_U2NET_LOCK = threading.Lock()


def _find_u2net_model():
    cands = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            cands.append(os.path.join(sys._MEIPASS, "tools", "u2netp.onnx"))
        cands.append(os.path.join(os.path.dirname(sys.executable), "tools", "u2netp.onnx"))
    cands.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "tools", "u2netp.onnx"))
    for p in cands:
        if os.path.exists(p):
            return p
    return cands[0]


def _get_u2net_session():
    global _U2NET_SESSION
    if _U2NET_SESSION is not None:
        return _U2NET_SESSION
    with _U2NET_LOCK:
        if _U2NET_SESSION is not None:
            return _U2NET_SESSION
        if ort is None or np is None:
            raise RuntimeError("AI 배경 제거 엔진(onnxruntime/numpy)을 불러올 수 없습니다.")
        model_path = _find_u2net_model()
        if not os.path.exists(model_path):
            raise FileNotFoundError(f"배경 제거 모델 파일이 없습니다: {model_path}")
        _U2NET_SESSION = ort.InferenceSession(model_path, providers=["CPUExecutionProvider"])
        return _U2NET_SESSION


def remove_bg_ai_pil(pil_img, edge_mode="normal", trim=False):
    """U2Net-P ONNX 모델로 인물·사물·일러스트의 배경을 자동 제거해 투명 RGBA PNG 이미지를 반환합니다."""
    sess = _get_u2net_session()
    orig = ImageOps.exif_transpose(pil_img).convert("RGBA")
    ow, oh = orig.size

    rgb = orig.convert("RGB").resize((320, 320), Image.LANCZOS)
    arr = np.asarray(rgb, dtype=np.float32)
    mx = float(arr.max())
    if mx > 1e-6:
        arr = arr / mx
    mean = np.array([0.485, 0.456, 0.406], dtype=np.float32)
    std = np.array([0.229, 0.224, 0.225], dtype=np.float32)
    arr = (arr - mean) / std
    blob = np.transpose(arr, (2, 0, 1))[None, :, :, :]

    inp_name = sess.get_inputs()[0].name
    pred = sess.run(None, {inp_name: blob})[0][0, 0]
    pmin, pmax = float(pred.min()), float(pred.max())
    norm = (pred - pmin) / (pmax - pmin + 1e-6)

    if edge_mode == "sharp":
        norm = np.clip((norm - 0.35) / 0.30, 0.0, 1.0)
    elif edge_mode == "soft":
        norm = np.clip((norm - 0.10) / 0.80, 0.0, 1.0)
    else:
        norm = np.clip((norm - 0.20) / 0.60, 0.0, 1.0)

    mask_u8 = (norm * 255.0).astype(np.uint8)
    mask_pil = Image.fromarray(mask_u8, mode="L").resize((ow, oh), Image.LANCZOS)
    out = orig.copy()
    out.putalpha(mask_pil)
    if trim:
        bbox = out.getbbox()
        if bbox:
            out = out.crop(bbox)
    return out


def remove_bg_solid_pil(pil_img, mode="white", edge_mode="normal", trim=False):
    """흰 배경 또는 모서리 단색 배경을 깔끔하게 투명화합니다 (도장·서명·로고·클립아트용)."""
    orig = ImageOps.exif_transpose(pil_img).convert("RGBA")
    arr = np.asarray(orig, dtype=np.float32)
    rgb = arr[:, :, :3]
    if mode == "corner":
        h, w = rgb.shape[:2]
        corners = np.array([rgb[0, 0], rgb[0, w - 1], rgb[h - 1, 0], rgb[h - 1, w - 1]], dtype=np.float32)
        bg_col = np.median(corners, axis=0)
    else:
        bg_col = np.array([255.0, 255.0, 255.0], dtype=np.float32)

    dist = np.sqrt(np.sum((rgb - bg_col) ** 2, axis=2))
    tol = {"sharp": 52.0, "normal": 38.0, "soft": 26.0}.get(edge_mode, 38.0)
    feather = 18.0
    alpha = np.clip((dist - tol) / feather, 0.0, 1.0) * 255.0
    orig_a = arr[:, :, 3]
    final_a = np.minimum(orig_a, alpha).astype(np.uint8)

    out = orig.copy()
    out.putalpha(Image.fromarray(final_a, mode="L"))
    if trim:
        bbox = out.getbbox()
        if bbox:
            out = out.crop(bbox)
    return out


def _make_checkerboard(w, h, cell=10):
    """투명 배경 미리보기용 체커보드 RGB 이미지를 생성합니다."""
    if np is not None:
        yy, xx = np.indices((h, w))
        chk = (((xx // cell) + (yy // cell)) % 2).astype(np.uint8)
        arr = np.where(chk[:, :, None] == 0, 238, 206).astype(np.uint8)
        return Image.fromarray(np.repeat(arr, 3, axis=2), mode="RGB")
    return Image.new("RGB", (w, h), (226, 232, 240))


# ═══════════════════════════════════════════════════════════════════════════════
# 2. 전체 화면 드래그 영역 캡처 오버레이 (ScreenSnipForm)
# ═══════════════════════════════════════════════════════════════════════════════
class ScreenSnipForm(WF.Form):
    """듀얼모니터 전체를 덮는 반투명 영역 선택 캡처 창."""

    def __init__(self, on_captured):
        super().__init__()
        self._on_captured = on_captured
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.DoubleBuffered = True
        self.Cursor = WF.Cursors.Cross
        self.BackColor = SD.Color.Black
        self.Opacity = 0.28

        vs = WF.SystemInformation.VirtualScreen
        self.Location = SD.Point(vs.Left, vs.Top)
        self.Size = SD.Size(vs.Width, vs.Height)

        self._dragging = False
        self._p1 = SD.Point(0, 0)
        self._p2 = SD.Point(0, 0)

        self.KeyDown += self._on_key
        self.MouseDown += self._on_down
        self.MouseMove += self._on_move
        self.MouseUp += self._on_up
        self.Paint += self._on_paint

    def _on_key(self, s, e):
        if e.KeyCode == WF.Keys.Escape:
            self.Close()

    def _on_down(self, s, e):
        if e.Button == WF.MouseButtons.Right:
            self.Close()
            return
        if e.Button == WF.MouseButtons.Left:
            self._dragging = True
            self._p1 = e.Location
            self._p2 = e.Location
            self.Invalidate()

    def _on_move(self, s, e):
        if self._dragging:
            self._p2 = e.Location
            self.Invalidate()

    def _on_up(self, s, e):
        if not self._dragging:
            return
        self._dragging = False
        x1 = min(self._p1.X, self._p2.X)
        y1 = min(self._p1.Y, self._p2.Y)
        x2 = max(self._p1.X, self._p2.X)
        y2 = max(self._p1.Y, self._p2.Y)
        vs = WF.SystemInformation.VirtualScreen
        self.Hide()
        self.Close()
        if (x2 - x1) < 10 or (y2 - y1) < 10:
            return
        # 오버레이가 화면에서 완전히 사라진 뒤 캡처
        WF.Application.DoEvents()
        time.sleep(0.12)
        try:
            img = ImageGrab.grab(bbox=(vs.Left + x1, vs.Top + y1, vs.Left + x2, vs.Top + y2), all_screens=True)
            if self._on_captured:
                self._on_captured(img)
        except Exception:
            pass

    def _on_paint(self, s, e):
        g = e.Graphics
        if self._dragging:
            x = min(self._p1.X, self._p2.X)
            y = min(self._p1.Y, self._p2.Y)
            w = abs(self._p2.X - self._p1.X)
            h = abs(self._p2.Y - self._p1.Y)
            br = SD.SolidBrush(SD.Color.FromArgb(120, 56, 189, 248))
            pen = SD.Pen(SD.Color.FromArgb(255, 255, 255, 255), 2.0)
            g.FillRectangle(br, x, y, w, h)
            g.DrawRectangle(pen, x, y, w, h)
            br.Dispose()
            pen.Dispose()


# ═══════════════════════════════════════════════════════════════════════════════
# 3. 쌤 데스크 올인원 변환기 메인 창 (DocToolkitForm)
# ═══════════════════════════════════════════════════════════════════════════════
class DocToolkitForm(WF.Form):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.FormBorderStyle = getattr(WF.FormBorderStyle, "None")
        self.StartPosition = WF.FormStartPosition.Manual
        self.ShowInTaskbar = False
        self.TopMost = True
        self.BackColor = c_hex("#FFFFFF")
        self.DoubleBuffered = True
        self.Size = SD.Size(680, 580)

        wa = WF.Screen.PrimaryScreen.WorkingArea
        self.Location = SD.Point(wa.Right - self.Width - 90, wa.Top + 85)

        self._last_out_dir = ""
        self._last_capture_pil = None
        self._build_ui()

        self.Paint += self._on_form_paint
        self.Shown += lambda s, e: apply_rounded_corners(self.Handle)

    def _build_ui(self):
        # ── 상단 헤더 ──
        self.hdr = WF.Panel()
        self.hdr.Size = SD.Size(self.Width - 2, 44)
        self.hdr.Location = SD.Point(1, 1)
        self.hdr.BackColor = c_hex("#F0F9FF")

        self.lbl_title = WF.Label()
        self.lbl_title.Text = "문서 · OCR · PDF · 이미지 · 얼굴 모자이크 · 배경 제거"
        self.lbl_title.Font = SD.Font("Malgun Gothic", 10.0, SD.FontStyle.Bold)
        self.lbl_title.ForeColor = c_hex("#0C4A6E")
        self.lbl_title.AutoSize = True
        self.lbl_title.Location = SD.Point(14, 11)
        self.hdr.Controls.Add(self.lbl_title)

        self.btn_pin = PinButton(pinned=True, on_toggle=lambda p: setattr(self, "TopMost", p), bg_color=c_hex("#F0F9FF"))
        self.btn_pin.Location = SD.Point(self.hdr.Width - 62, 8)
        self.hdr.Controls.Add(self.btn_pin)

        self.btn_close = make_flat_button("×", "#F0F9FF", "#0369A1", (28, 28), 13.0, False)
        self.btn_close.Location = SD.Point(self.hdr.Width - 32, 8)
        self.btn_close.Click += lambda s, e: self.Hide()
        self.hdr.Controls.Add(self.btn_close)

        attach_magnetic_drag(self, (self.hdr, self.lbl_title))
        self.Controls.Add(self.hdr)

        # ── 6개 탭 바 ──
        self.tab_bar = WF.Panel()
        self.tab_bar.Location = SD.Point(14, 52)
        self.tab_bar.Size = SD.Size(self.Width - 28, 34)
        self.tab_bar.BackColor = c_hex("#F1F5F9")

        self._tab_btns = {}
        self._tab_panels = {}
        specs = [
            ("doc", "문서 변환"),
            ("ocr", "캡처 · OCR"),
            ("pdf", "PDF 도구"),
            ("img", "이미지 도구"),
            ("face", "얼굴 모자이크"),
            ("bg", "배경 제거"),
        ]
        tw = (self.tab_bar.Width - 21) // 6
        for idx, (key, title) in enumerate(specs):
            b = make_flat_button(title, "#0284C7" if idx == 0 else "#F1F5F9",
                                 "#FFFFFF" if idx == 0 else "#475569", (tw, 28), 8.6, idx == 0)
            b.Location = SD.Point(3 + idx * (tw + 3), 3)
            b.Click += (lambda k: (lambda s, e: self._switch_tab(k)))(key)
            self.tab_bar.Controls.Add(b)
            self._tab_btns[key] = b

            pnl = WF.Panel()
            pnl.Location = SD.Point(14, 94)
            pnl.Size = SD.Size(self.Width - 28, self.Height - 144)
            pnl.BackColor = c_hex("#FFFFFF")
            pnl.Visible = (idx == 0)
            self.Controls.Add(pnl)
            self._tab_panels[key] = pnl

        self.Controls.Add(self.tab_bar)

        self._build_doc_tab(self._tab_panels["doc"])
        self._build_ocr_tab(self._tab_panels["ocr"])
        self._build_pdf_tab(self._tab_panels["pdf"])
        self._build_img_tab(self._tab_panels["img"])
        self._build_face_tab(self._tab_panels["face"])
        self._build_bg_tab(self._tab_panels["bg"])

        # ── 하단 상태 바 + 폴더 열기 ──
        self.status_bar = WF.Panel()
        self.status_bar.Location = SD.Point(14, self.Height - 42)
        self.status_bar.Size = SD.Size(self.Width - 28, 32)
        self.status_bar.BackColor = c_hex("#F8FAFC")

        self.lbl_status = WF.Label()
        self.lbl_status.Text = "파일을 드래그 앤 드롭하거나 [+ 파일 추가]를 눌러 시작하세요."
        self.lbl_status.Font = SD.Font("Malgun Gothic", 8.6)
        self.lbl_status.ForeColor = c_hex("#475569")
        self.lbl_status.Location = SD.Point(10, 7)
        self.lbl_status.Size = SD.Size(490, 18)
        self.status_bar.Controls.Add(self.lbl_status)

        self.btn_open_out = make_flat_button("결과 폴더 열기", "#E0F2FE", "#0369A1", (102, 24), 8.2, True, "#7DD3FC")
        self.btn_open_out.Location = SD.Point(self.status_bar.Width - 108, 4)
        self.btn_open_out.Visible = False
        self.btn_open_out.Click += self._open_last_dir
        self.status_bar.Controls.Add(self.btn_open_out)
        self.Controls.Add(self.status_bar)

    def _on_form_paint(self, s, e):
        pen = SD.Pen(c_hex("#BAE6FD"), 1)
        e.Graphics.DrawRectangle(pen, 0, 0, self.Width - 1, self.Height - 1)
        pen.Dispose()

    def _switch_tab(self, key):
        for k, b in self._tab_btns.items():
            act = (k == key)
            b.BackColor = c_hex("#0284C7" if act else "#F1F5F9")
            b.ForeColor = c_hex("#FFFFFF" if act else "#475569")
            b.Font = SD.Font("Malgun Gothic", 9.2, SD.FontStyle.Bold if act else SD.FontStyle.Regular)
            self._tab_panels[k].Visible = act

    def _set_status(self, msg, out_dir=None):
        def _u():
            if self.IsDisposed:
                return
            self.lbl_status.Text = msg
            if out_dir:
                self._last_out_dir = out_dir
                self.btn_open_out.Visible = os.path.isdir(out_dir)
        self.app.dock.ui(_u)

    def _open_last_dir(self, s, e):
        if self._last_out_dir and os.path.isdir(self._last_out_dir):
            try:
                os.startfile(self._last_out_dir)
            except Exception:
                pass

    def _wire_file_drop(self, listbox, allowed_exts):
        listbox.AllowDrop = True

        def on_enter(s, e):
            if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                e.Effect = WF.DragDropEffects.Copy
            else:
                e.Effect = getattr(WF.DragDropEffects, "None")

        def on_drop(s, e):
            if not e.Data.GetDataPresent(WF.DataFormats.FileDrop):
                return
            files = e.Data.GetData(WF.DataFormats.FileDrop)
            for f in files:
                if os.path.isfile(f) and os.path.splitext(f)[1].lower() in allowed_exts:
                    if f not in list(listbox.Items):
                        listbox.Items.Add(f)

        listbox.DragEnter += on_enter
        listbox.DragDrop += on_drop

    # ── TAB 1: 문서 일괄 변환 ────────────────────────────────────────────────
    def _build_doc_tab(self, pnl):
        info = WF.Label()
        info.Text = "한글(.hwp/.hwpx) · 워드(.docx) · 엑셀(.xlsx) · PPT(.pptx) 파일을 PDF 또는 PNG 이미지로 일괄 변환합니다."
        info.Font = SD.Font("Malgun Gothic", 8.6)
        info.ForeColor = c_hex("#475569")
        info.Location = SD.Point(0, 2)
        info.Size = SD.Size(610, 20)
        pnl.Controls.Add(info)

        self.lb_doc = WF.ListBox()
        self.lb_doc.Font = SD.Font("Malgun Gothic", 9.0)
        self.lb_doc.Location = SD.Point(0, 28)
        self.lb_doc.Size = SD.Size(610, 315)
        self._wire_file_drop(self.lb_doc, {".hwp", ".hwpx", ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".pdf"})
        pnl.Controls.Add(self.lb_doc)

        b_add = make_flat_button("+ 파일 추가", "#F1F5F9", "#334155", (92, 32), 8.8, True, "#CBD5E1")
        b_add.Location = SD.Point(0, 354)
        b_add.Click += self._doc_add_files
        pnl.Controls.Add(b_add)

        b_clr = make_flat_button("목록 비우기", "#F1F5F9", "#64748B", (86, 32), 8.6, False, "#CBD5E1")
        b_clr.Location = SD.Point(98, 354)
        b_clr.Click += lambda s, e: self.lb_doc.Items.Clear()
        pnl.Controls.Add(b_clr)

        self.cmb_doc_fmt = WF.ComboBox()
        self.cmb_doc_fmt.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_doc_fmt.Font = SD.Font("Malgun Gothic", 9.0)
        self.cmb_doc_fmt.Location = SD.Point(210, 357)
        self.cmb_doc_fmt.Size = SD.Size(172, 26)
        self.cmb_doc_fmt.Items.Add("PDF로 변환 (.pdf)")
        self.cmb_doc_fmt.Items.Add("PNG 이미지로 변환 (.png)")
        self.cmb_doc_fmt.SelectedIndex = 0
        pnl.Controls.Add(self.cmb_doc_fmt)

        self.btn_doc_go = make_flat_button("변환 시작", "#0284C7", "#FFFFFF", (214, 34), 10.0, True)
        self.btn_doc_go.Location = SD.Point(396, 353)
        self.btn_doc_go.Click += self._doc_run_convert
        pnl.Controls.Add(self.btn_doc_go)

    def _doc_add_files(self, s, e):
        ofd = WF.OpenFileDialog()
        ofd.Multiselect = True
        ofd.Filter = "문서 파일|*.hwp;*.hwpx;*.docx;*.doc;*.xlsx;*.xls;*.pptx;*.ppt;*.pdf|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            for f in ofd.FileNames:
                if f not in list(self.lb_doc.Items):
                    self.lb_doc.Items.Add(f)
        ofd.Dispose()

    def _doc_run_convert(self, s, e):
        files = list(self.lb_doc.Items)
        if not files:
            self._doc_add_files(s, e)
            return
        to_png = (self.cmb_doc_fmt.SelectedIndex == 1)
        self.btn_doc_go.Enabled = False
        self._set_status(f"문서 {len(files)}건 변환 중... (한글/오피스 호출)")

        def _worker():
            ok_cnt = 0
            errs = []
            last_dir = ""
            for idx, fp in enumerate(files, 1):
                self._set_status(f"[{idx}/{len(files)}] {os.path.basename(fp)} 변환 중...")
                try:
                    ext = os.path.splitext(fp)[1].lower()
                    base_dir = os.path.dirname(fp)
                    stem = os.path.splitext(os.path.basename(fp))[0]
                    out_dir = os.path.join(base_dir, "쌤데스크_변환결과")
                    os.makedirs(out_dir, exist_ok=True)
                    last_dir = out_dir

                    if to_png:
                        if ext == ".pdf":
                            pdf_src = fp
                        else:
                            pdf_src = os.path.join(tempfile.gettempdir(), f"sd_conv_{int(time.time())}_{idx}.pdf")
                            convert_office_to_pdf(fp, pdf_src)
                        pdf_to_pngs(pdf_src, os.path.join(out_dir, stem))
                    else:
                        if ext == ".pdf":
                            ok_cnt += 1
                            continue
                        convert_office_to_pdf(fp, os.path.join(out_dir, f"{stem}.pdf"))
                    ok_cnt += 1
                except Exception as ex:
                    errs.append(str(ex))

            def _done():
                self.btn_doc_go.Enabled = True
                if errs:
                    self._set_status(f"완료 {ok_cnt}건 / 실패 {len(errs)}건", last_dir)
                    WF.MessageBox.Show("\n".join(errs[:4]), "일부 변환 실패", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Warning)
                else:
                    self._set_status(f"✓ {ok_cnt}건 변환 완료! (쌤데스크_변환결과 폴더)", last_dir)
            self.app.dock.ui(_done)

        threading.Thread(target=_worker, daemon=True).start()

    # ── TAB 2: 화면 캡처 · OCR ───────────────────────────────────────────────
    def _build_ocr_tab(self, pnl):
        bar = WF.Panel()
        bar.Location = SD.Point(0, 0)
        bar.Size = SD.Size(610, 38)

        b_snip = make_flat_button("화면 영역 캡처 + OCR", "#0284C7", "#FFFFFF", (166, 32), 9.2, True)
        b_snip.Location = SD.Point(0, 2)
        b_snip.Click += self._ocr_start_snip
        bar.Controls.Add(b_snip)

        b_clip = make_flat_button("클립보드 이미지 OCR", "#10B981", "#FFFFFF", (150, 32), 8.8, True)
        b_clip.Location = SD.Point(172, 2)
        b_clip.Click += self._ocr_from_clipboard
        bar.Controls.Add(b_clip)

        b_copy_txt = make_flat_button("글자 복사", "#F1F5F9", "#334155", (76, 32), 8.6, True, "#CBD5E1")
        b_copy_txt.Location = SD.Point(330, 2)
        b_copy_txt.Click += self._ocr_copy_text
        bar.Controls.Add(b_copy_txt)

        b_copy_img = make_flat_button("이미지 복사", "#F1F5F9", "#334155", (86, 32), 8.6, False, "#CBD5E1")
        b_copy_img.Location = SD.Point(412, 2)
        b_copy_img.Click += self._ocr_copy_image
        bar.Controls.Add(b_copy_img)

        b_save_img = make_flat_button("이미지 저장", "#F1F5F9", "#334155", (86, 32), 8.6, False, "#CBD5E1")
        b_save_img.Location = SD.Point(504, 2)
        b_save_img.Click += self._ocr_save_image
        bar.Controls.Add(b_save_img)

        pnl.Controls.Add(bar)

        self.pic_ocr = WF.PictureBox()
        self.pic_ocr.Location = SD.Point(0, 44)
        self.pic_ocr.Size = SD.Size(270, 344)
        self.pic_ocr.BackColor = c_hex("#F8FAFC")
        self.pic_ocr.BorderStyle = WF.BorderStyle.FixedSingle
        self.pic_ocr.SizeMode = WF.PictureBoxSizeMode.Zoom
        pnl.Controls.Add(self.pic_ocr)

        self.tb_ocr = WF.TextBox()
        self.tb_ocr.Multiline = True
        self.tb_ocr.ScrollBars = WF.ScrollBars.Vertical
        self.tb_ocr.Font = SD.Font("Malgun Gothic", 10.0)
        self.tb_ocr.Location = SD.Point(280, 44)
        self.tb_ocr.Size = SD.Size(330, 344)
        self.tb_ocr.Text = "좌측 상단 [화면 영역 캡처 + OCR]을 누르고\r\n원하는 영역을 드래그하면 한글/영어 글자가 즉시 추출됩니다!"
        pnl.Controls.Add(self.tb_ocr)

    def _ocr_start_snip(self, s, e):
        self.Hide()
        WF.Application.DoEvents()
        time.sleep(0.12)

        def on_got(pil_img):
            self.Show()
            self.BringToFront()
            self._process_ocr_pil(pil_img)

        snip = ScreenSnipForm(on_got)
        snip.Show()

    def _ocr_from_clipboard(self, s, e):
        try:
            img = ImageGrab.grabclipboard()
            if isinstance(img, Image.Image):
                self._process_ocr_pil(img)
                return
        except Exception:
            pass
        WF.MessageBox.Show("클립보드에 복사된 이미지가 없습니다.\n(Win+Shift+S 캡처 후 눌러보세요!)", "OCR", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)

    def _process_ocr_pil(self, pil_img):
        self._last_capture_pil = pil_img
        buf = io.BytesIO()
        pil_img.save(buf, format="PNG")
        from System.IO import MemoryStream
        ms = MemoryStream(buf.getvalue())
        bmp = SD.Bitmap(ms)
        old = self.pic_ocr.Image
        self.pic_ocr.Image = SD.Bitmap(bmp)
        bmp.Dispose()
        ms.Dispose()
        if old is not None:
            old.Dispose()

        self.tb_ocr.Text = "글자 인식 중 (Windows OCR)..."
        self._set_status("Windows 내장 OCR로 글자를 추출하고 있습니다...")

        def _worker():
            try:
                txt = run_windows_ocr_pil(pil_img)
                def _ok():
                    self.tb_ocr.Text = txt if txt else "(인식된 글자가 없습니다)"
                    if txt:
                        try:
                            WF.Clipboard.SetText(txt)
                        except Exception:
                            pass
                        self._set_status("✓ 글자 추출 및 클립보드 자동 복사 완료!")
                    else:
                        self._set_status("글자를 찾지 못했습니다.")
                self.app.dock.ui(_ok)
            except Exception as ex:
                msg = str(ex)
                self.app.dock.ui(lambda: (setattr(self.tb_ocr, "Text", f"OCR 오류: {msg}"), self._set_status("OCR 오류")))

        threading.Thread(target=_worker, daemon=True).start()

    def _ocr_copy_text(self, s, e):
        if self.tb_ocr.Text.strip():
            WF.Clipboard.SetText(self.tb_ocr.Text)
            self._set_status("✓ 추출된 글자를 클립보드에 복사했습니다!")

    def _ocr_copy_image(self, s, e):
        if self.pic_ocr.Image is not None:
            WF.Clipboard.SetImage(self.pic_ocr.Image)
            self._set_status("✓ 캡처 이미지를 클립보드에 복사했습니다!")

    def _ocr_save_image(self, s, e):
        if self._last_capture_pil is None:
            return
        sfd = WF.SaveFileDialog()
        sfd.Filter = "PNG 이미지|*.png|JPG 이미지|*.jpg"
        sfd.FileName = f"캡처_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
        if sfd.ShowDialog(self) == WF.DialogResult.OK:
            self._last_capture_pil.save(sfd.FileName)
            self._set_status("✓ 캡처 이미지를 저장했습니다!", os.path.dirname(sfd.FileName))
        sfd.Dispose()

    # ── TAB 3: PDF 도구 ──────────────────────────────────────────────────────
    def _build_pdf_tab(self, pnl):
        info = WF.Label()
        info.Text = "PDF 합치기·분할·PNG 변환뿐 아니라, 이미지(JPG/PNG)를 끌어다 놓아 바로 PDF로 만들 수 있습니다."
        info.Font = SD.Font("Malgun Gothic", 8.6)
        info.ForeColor = c_hex("#475569")
        info.Location = SD.Point(0, 2)
        info.Size = SD.Size(610, 20)
        pnl.Controls.Add(info)

        self.lb_pdf = WF.ListBox()
        self.lb_pdf.Font = SD.Font("Malgun Gothic", 9.0)
        self.lb_pdf.Location = SD.Point(0, 28)
        self.lb_pdf.Size = SD.Size(610, 270)
        self._wire_file_drop(self.lb_pdf, {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"})
        pnl.Controls.Add(self.lb_pdf)

        b_add = make_flat_button("+ PDF·이미지", "#F1F5F9", "#334155", (92, 28), 8.4, True, "#CBD5E1")
        b_add.Location = SD.Point(0, 306)
        b_add.Click += self._pdf_add_files
        pnl.Controls.Add(b_add)

        b_up = make_flat_button("▲ 위로", "#F1F5F9", "#334155", (62, 28), 8.4, False, "#CBD5E1")
        b_up.Location = SD.Point(96, 306)
        b_up.Click += lambda s, e: self._move_listbox(self.lb_pdf, -1)
        pnl.Controls.Add(b_up)

        b_dn = make_flat_button("▼ 아래", "#F1F5F9", "#334155", (62, 28), 8.4, False, "#CBD5E1")
        b_dn.Location = SD.Point(162, 306)
        b_dn.Click += lambda s, e: self._move_listbox(self.lb_pdf, 1)
        pnl.Controls.Add(b_dn)

        b_clr = make_flat_button("비우기", "#F1F5F9", "#64748B", (60, 28), 8.4, False, "#CBD5E1")
        b_clr.Location = SD.Point(228, 306)
        b_clr.Click += lambda s, e: self.lb_pdf.Items.Clear()
        pnl.Controls.Add(b_clr)

        l_rng = WF.Label()
        l_rng.Text = "추출 페이지(선택):"
        l_rng.Font = SD.Font("Malgun Gothic", 8.5)
        l_rng.ForeColor = c_hex("#475569")
        l_rng.Location = SD.Point(322, 311)
        l_rng.AutoSize = True
        pnl.Controls.Add(l_rng)

        self.tb_pdf_range = WF.TextBox()
        self.tb_pdf_range.Font = SD.Font("Segoe UI", 9.0)
        self.tb_pdf_range.Location = SD.Point(432, 308)
        self.tb_pdf_range.Size = SD.Size(178, 24)
        pnl.Controls.Add(self.tb_pdf_range)

        b_merge = make_flat_button("PDF 하나로 합치기", "#0284C7", "#FFFFFF", (146, 38), 9.0, True)
        b_merge.Location = SD.Point(0, 348)
        b_merge.Click += self._pdf_merge
        pnl.Controls.Add(b_merge)

        b_split = make_flat_button("페이지 나누기/추출", "#4F46E5", "#FFFFFF", (146, 38), 9.0, True)
        b_split.Location = SD.Point(154, 348)
        b_split.Click += self._pdf_split
        pnl.Controls.Add(b_split)

        b_png = make_flat_button("PDF → PNG 이미지", "#10B981", "#FFFFFF", (148, 38), 9.0, True)
        b_png.Location = SD.Point(308, 348)
        b_png.Click += self._pdf_to_img
        pnl.Controls.Add(b_png)

        b_i2p = make_flat_button("🖼️ 이미지 → PDF", "#EA580C", "#FFFFFF", (146, 38), 9.2, True)
        b_i2p.Location = SD.Point(464, 348)
        b_i2p.Click += self._pdf_from_images
        pnl.Controls.Add(b_i2p)

    def _move_listbox(self, lb, delta):
        idx = lb.SelectedIndex
        if idx < 0:
            return
        nxt = idx + delta
        if 0 <= nxt < lb.Items.Count:
            item = lb.Items[idx]
            lb.Items.RemoveAt(idx)
            lb.Items.Insert(nxt, item)
            lb.SelectedIndex = nxt

    def _pdf_add_files(self, s, e):
        ofd = WF.OpenFileDialog()
        ofd.Multiselect = True
        ofd.Filter = "PDF 및 이미지|*.pdf;*.png;*.jpg;*.jpeg;*.webp;*.bmp|PDF 파일 (*.pdf)|*.pdf|이미지 파일|*.png;*.jpg;*.jpeg;*.webp;*.bmp"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            for f in ofd.FileNames:
                if f not in list(self.lb_pdf.Items):
                    self.lb_pdf.Items.Add(f)
        ofd.Dispose()

    def _pdf_from_images(self, s, e):
        img_exts = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff")
        files = [f for f in list(self.lb_pdf.Items) if os.path.splitext(f)[1].lower() in img_exts]
        if not files:
            ofd = WF.OpenFileDialog()
            ofd.Title = "PDF로 변환할 이미지 선택 (여러 장 가능)"
            ofd.Multiselect = True
            ofd.Filter = "이미지 파일|*.png;*.jpg;*.jpeg;*.webp;*.bmp;*.gif|모든 파일|*.*"
            if ofd.ShowDialog(self) == WF.DialogResult.OK:
                files = list(ofd.FileNames)
            ofd.Dispose()
        if not files:
            return
        out_dir = os.path.dirname(files[0])
        try:
            outs, _, a_sz = batch_convert_images(files, out_dir, fmt="PDF_MERGE", max_width=0, quality=90)
            self._set_status(f"✓ 이미지 {len(files)}장 → PDF 1개 변환 완료! ({os.path.basename(outs[0])})", out_dir)
        except Exception as ex:
            WF.MessageBox.Show(str(ex), "이미지 → PDF 오류", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Warning)

    def _pdf_merge(self, s, e):
        files = list(self.lb_pdf.Items)
        if len(files) < 2:
            WF.MessageBox.Show("합칠 PDF 파일을 2개 이상 추가해 주세요.", "PDF 합치기", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information)
            return
        out_dir = os.path.dirname(files[0])
        out_p = os.path.join(out_dir, f"합친문서_{datetime.datetime.now().strftime('%m%d_%H%M')}.pdf")
        try:
            merge_pdfs(files, out_p)
            self._set_status(f"✓ PDF {len(files)}개 병합 완료! ({os.path.basename(out_p)})", out_dir)
        except Exception as ex:
            WF.MessageBox.Show(str(ex), "PDF 합치기 오류", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Warning)

    def _pdf_split(self, s, e):
        files = list(self.lb_pdf.Items)
        if not files:
            self._pdf_add_files(s, e)
            return
        target = files[self.lb_pdf.SelectedIndex] if self.lb_pdf.SelectedIndex >= 0 else files[0]
        out_dir = os.path.join(os.path.dirname(target), os.path.splitext(os.path.basename(target))[0] + "_분할")
        try:
            out_files = split_or_extract_pdf(target, out_dir, self.tb_pdf_range.Text)
            self._set_status(f"✓ PDF 분할/추출 완료 ({len(out_files)}개 파일 생성)", out_dir)
        except Exception as ex:
            WF.MessageBox.Show(str(ex), "PDF 분할 오류", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Warning)

    def _pdf_to_img(self, s, e):
        files = list(self.lb_pdf.Items)
        if not files:
            self._pdf_add_files(s, e)
            return
        self._set_status("PDF 페이지를 PNG 이미지로 변환 중...")

        def _worker():
            total_imgs = 0
            last_dir = ""
            try:
                for fp in files:
                    od = os.path.join(os.path.dirname(fp), os.path.splitext(os.path.basename(fp))[0] + "_이미지")
                    outs = pdf_to_pngs(fp, od)
                    total_imgs += len(outs)
                    last_dir = od
                self._set_status(f"✓ 총 {total_imgs}페이지 PNG 변환 완료!", last_dir)
            except Exception as ex:
                self._set_status(f"변환 오류: {ex}")

        threading.Thread(target=_worker, daemon=True).start()

    # ── TAB 4: 이미지 일괄 변환 · 용량 줄이기 ────────────────────────────────
    def _build_img_tab(self, pnl):
        info = WF.Label()
        info.Text = "교실 사진·이미지의 용량을 한 번에 줄이거나(크기 조절), PNG · JPG · WEBP 형식으로 일괄 변환합니다."
        info.Font = SD.Font("Malgun Gothic", 8.6)
        info.ForeColor = c_hex("#475569")
        info.Location = SD.Point(0, 2)
        info.Size = SD.Size(610, 20)
        pnl.Controls.Add(info)

        self.lb_img = WF.ListBox()
        self.lb_img.Font = SD.Font("Malgun Gothic", 9.0)
        self.lb_img.Location = SD.Point(0, 28)
        self.lb_img.Size = SD.Size(610, 270)
        self._wire_file_drop(self.lb_img, {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"})
        pnl.Controls.Add(self.lb_img)

        b_add = make_flat_button("+ 이미지 추가", "#F1F5F9", "#334155", (96, 28), 8.6, True, "#CBD5E1")
        b_add.Location = SD.Point(0, 306)
        b_add.Click += self._img_add_files
        pnl.Controls.Add(b_add)

        b_clr = make_flat_button("비우기", "#F1F5F9", "#64748B", (68, 28), 8.4, False, "#CBD5E1")
        b_clr.Location = SD.Point(102, 306)
        b_clr.Click += lambda s, e: self.lb_img.Items.Clear()
        pnl.Controls.Add(b_clr)

        self.cmb_img_fmt = WF.ComboBox()
        self.cmb_img_fmt.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_img_fmt.Font = SD.Font("Malgun Gothic", 8.6)
        self.cmb_img_fmt.Location = SD.Point(178, 308)
        self.cmb_img_fmt.Size = SD.Size(148, 24)
        for it in ("JPG (용량 절약)", "PNG (무손실)", "WEBP (초경량)", "PDF 하나로 합치기", "PDF 각각 변환"):
            self.cmb_img_fmt.Items.Add(it)
        self.cmb_img_fmt.SelectedIndex = 0
        pnl.Controls.Add(self.cmb_img_fmt)

        self.cmb_img_w = WF.ComboBox()
        self.cmb_img_w.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_img_w.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_img_w.Location = SD.Point(328, 308)
        self.cmb_img_w.Size = SD.Size(136, 24)
        for it in ("크기 원본 유지", "가로 최대 1920px", "가로 최대 1280px", "가로 최대 800px"):
            self.cmb_img_w.Items.Add(it)
        self.cmb_img_w.SelectedIndex = 2
        pnl.Controls.Add(self.cmb_img_w)

        self.cmb_img_q = WF.ComboBox()
        self.cmb_img_q.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_img_q.Font = SD.Font("Malgun Gothic", 8.8)
        self.cmb_img_q.Location = SD.Point(472, 308)
        self.cmb_img_q.Size = SD.Size(138, 24)
        for it in ("화질 높음 (90%)", "화질 보통 (80%)", "초절약 (65%)"):
            self.cmb_img_q.Items.Add(it)
        self.cmb_img_q.SelectedIndex = 1
        pnl.Controls.Add(self.cmb_img_q)

        self.btn_img_go = make_flat_button("이미지 일괄 변환 시작", "#0284C7", "#FFFFFF", (392, 38), 9.8, True)
        self.btn_img_go.Location = SD.Point(0, 348)
        self.btn_img_go.Click += self._img_run_convert
        pnl.Controls.Add(self.btn_img_go)

        self.btn_img_pdf = make_flat_button("📄 바로 PDF로 합치기", "#EA580C", "#FFFFFF", (210, 38), 9.6, True)
        self.btn_img_pdf.Location = SD.Point(400, 348)
        self.btn_img_pdf.Click += self._img_quick_pdf
        pnl.Controls.Add(self.btn_img_pdf)

    def _img_quick_pdf(self, s, e):
        files = list(self.lb_img.Items)
        if not files:
            self._img_add_files(s, e)
            files = list(self.lb_img.Items)
        if not files:
            return
        self.cmb_img_fmt.SelectedIndex = 3  # PDF 하나로 합치기
        self._img_run_convert(s, e)

    def _img_add_files(self, s, e):
        ofd = WF.OpenFileDialog()
        ofd.Multiselect = True
        ofd.Filter = "이미지 파일|*.png;*.jpg;*.jpeg;*.webp;*.bmp;*.gif|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            for f in ofd.FileNames:
                if f not in list(self.lb_img.Items):
                    self.lb_img.Items.Add(f)
        ofd.Dispose()

    def _img_run_convert(self, s, e):
        files = list(self.lb_img.Items)
        if not files:
            self._img_add_files(s, e)
            return
        fmt = ["JPEG", "PNG", "WEBP", "PDF_MERGE", "PDF_EACH"][self.cmb_img_fmt.SelectedIndex]
        max_w = [0, 1920, 1280, 800][self.cmb_img_w.SelectedIndex]
        qual = [90, 80, 65][self.cmb_img_q.SelectedIndex]
        out_dir = os.path.join(os.path.dirname(files[0]), "쌤데스크_이미지변환")

        self.btn_img_go.Enabled = False
        self._set_status(f"이미지 {len(files)}장 변환 중...")

        def _worker():
            try:
                outs, b_sz, a_sz = batch_convert_images(files, out_dir, fmt=fmt, max_width=max_w, quality=qual)
                if fmt == "PDF_MERGE":
                    msg = f"✓ 이미지 {len(files)}장을 PDF 1개로 합쳤습니다! ({a_sz/1024/1024:.2f}MB)"
                elif fmt == "PDF_EACH":
                    msg = f"✓ 이미지 {len(outs)}장을 각각 PDF로 변환했습니다!"
                else:
                    pct = int(round((1.0 - a_sz / b_sz) * 100)) if b_sz > 0 else 0
                    msg = f"✓ {len(outs)}장 변환 완료! ({b_sz/1024/1024:.1f}MB → {a_sz/1024/1024:.1f}MB, {pct}% 절감)"
                self._set_status(msg, out_dir)
            except Exception as ex:
                self._set_status(f"변환 오류: {ex}")
            finally:
                self.app.dock.ui(lambda: setattr(self.btn_img_go, "Enabled", True))

        threading.Thread(target=_worker, daemon=True).start()


    # ── TAB 5: 보고서용 얼굴 자동 감지 & 모자이크 ─────────────────────────────
    def _build_face_tab(self, pnl):
        self._face_files = []
        self._face_regions = {}
        self._face_cur_path = None
        self._face_cur_pil = None
        self._face_view_rect = (0, 0, 1, 1, 1.0)
        self._face_drag_start = None
        self._face_drag_cur = None

        lbl = WF.Label()
        lbl.Text = "사진을 넣으면 얼굴을 자동 감지해 모자이크합니다. (클릭: ON/OFF · 드래그: 수동 추가 · 우클릭: 취소)"
        lbl.Font = SD.Font("Malgun Gothic", 8.4)
        lbl.ForeColor = c_hex("#475569")
        lbl.Location = SD.Point(0, 2)
        lbl.Size = SD.Size(610, 20)
        pnl.Controls.Add(lbl)

        self.lb_face = WF.ListBox()
        self.lb_face.Location = SD.Point(0, 26)
        self.lb_face.Size = SD.Size(182, 270)
        self.lb_face.Font = SD.Font("Malgun Gothic", 8.6)
        self.lb_face.BorderStyle = WF.BorderStyle.FixedSingle
        self.lb_face.HorizontalScrollbar = True
        self.lb_face.AllowDrop = True
        self.lb_face.DragEnter += self._face_on_drag_enter
        self.lb_face.DragDrop += self._face_on_drop
        self.lb_face.SelectedIndexChanged += self._face_on_select
        pnl.Controls.Add(self.lb_face)

        b_add = make_flat_button("+ 사진 추가", "#F8FAFC", "#0F172A", (108, 28), 8.4, True, "#CBD5E1")
        b_add.Location = SD.Point(0, 302)
        b_add.Click += self._face_add_files
        pnl.Controls.Add(b_add)

        b_clr = make_flat_button("비우기", "#F1F5F9", "#64748B", (68, 28), 8.4, False, "#CBD5E1")
        b_clr.Location = SD.Point(114, 302)
        b_clr.Click += self._face_clear
        pnl.Controls.Add(b_clr)

        self.pic_face = WF.PictureBox()
        self.pic_face.Location = SD.Point(192, 26)
        self.pic_face.Size = SD.Size(418, 304)
        self.pic_face.BackColor = c_hex("#0F172A")
        self.pic_face.BorderStyle = WF.BorderStyle.FixedSingle
        self.pic_face.Cursor = WF.Cursors.Cross
        self.pic_face.AllowDrop = True
        self.pic_face.DragEnter += self._face_on_drag_enter
        self.pic_face.DragDrop += self._face_on_drop
        self.pic_face.Paint += self._face_on_paint
        self.pic_face.MouseDown += self._face_on_mouse_down
        self.pic_face.MouseMove += self._face_on_mouse_move
        self.pic_face.MouseUp += self._face_on_mouse_up
        pnl.Controls.Add(self.pic_face)

        self.cmb_face_style = WF.ComboBox()
        self.cmb_face_style.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_face_style.Font = SD.Font("Malgun Gothic", 8.6)
        self.cmb_face_style.Location = SD.Point(0, 338)
        self.cmb_face_style.Size = SD.Size(136, 24)
        for it in ("모자이크 (픽셀)", "블러 (부드럽게)", "스마일 스티커"):
            self.cmb_face_style.Items.Add(it)
        self.cmb_face_style.SelectedIndex = 0
        self.cmb_face_style.SelectedIndexChanged += lambda s, e: self._face_refresh_preview()
        pnl.Controls.Add(self.cmb_face_style)

        self.cmb_face_str = WF.ComboBox()
        self.cmb_face_str.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_face_str.Font = SD.Font("Malgun Gothic", 8.6)
        self.cmb_face_str.Location = SD.Point(144, 338)
        self.cmb_face_str.Size = SD.Size(108, 24)
        for it in ("강도 약함", "강도 보통", "강도 강함"):
            self.cmb_face_str.Items.Add(it)
        self.cmb_face_str.SelectedIndex = 1
        self.cmb_face_str.SelectedIndexChanged += lambda s, e: self._face_refresh_preview()
        pnl.Controls.Add(self.cmb_face_str)

        b_redet = make_flat_button("자동 재감지", "#F8FAFC", "#0F172A", (102, 26), 8.4, True, "#CBD5E1")
        b_redet.Location = SD.Point(262, 337)
        b_redet.Click += self._face_redetect_current
        pnl.Controls.Add(b_redet)

        b_copy = make_flat_button("현재 사진 복사 (Ctrl+V용)", "#E0F2FE", "#0369A1", (238, 26), 8.6, True, "#7DD3FC")
        b_copy.Location = SD.Point(372, 337)
        b_copy.Click += self._face_copy_current
        pnl.Controls.Add(b_copy)

        self.btn_face_go = make_flat_button("전체 사진 일괄 모자이크 저장 (_mosaic)", "#0284C7", "#FFFFFF", (610, 38), 10.0, True)
        self.btn_face_go.Location = SD.Point(0, 372)
        self.btn_face_go.Click += self._face_run_batch_save
        pnl.Controls.Add(self.btn_face_go)

    def _face_style_strength(self):
        st = ["mosaic", "blur", "sticker"][max(0, self.cmb_face_style.SelectedIndex)]
        lv = ["light", "medium", "strong"][max(0, self.cmb_face_str.SelectedIndex)]
        return st, lv

    def _face_add_paths(self, paths):
        exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
        added = 0
        for p in paths:
            if os.path.isfile(p) and os.path.splitext(p)[1].lower() in exts:
                if p not in self._face_files:
                    self._face_files.append(p)
                    self.lb_face.Items.Add(os.path.basename(p))
                    added += 1
        if added > 0 and self.lb_face.SelectedIndex < 0:
            self.lb_face.SelectedIndex = 0

    def _face_on_drag_enter(self, s, e):
        if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
            e.Effect = WF.DragDropEffects.Copy
        else:
            e.Effect = getattr(WF.DragDropEffects, "None")

    def _face_on_drop(self, s, e):
        if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
            self._face_add_paths(list(e.Data.GetData(WF.DataFormats.FileDrop)))

    def _face_add_files(self, s, e):
        ofd = WF.OpenFileDialog()
        ofd.Multiselect = True
        ofd.Filter = "사진 파일|*.jpg;*.jpeg;*.png;*.webp;*.bmp|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            self._face_add_paths(list(ofd.FileNames))
        ofd.Dispose()

    def _face_clear(self, s, e):
        self._face_files.clear()
        self._face_regions.clear()
        self._face_cur_path = None
        self._face_cur_pil = None
        self.lb_face.Items.Clear()
        self.pic_face.Invalidate()
        self._set_status("사진 목록을 비웠습니다.")

    def _face_on_select(self, s, e):
        idx = self.lb_face.SelectedIndex
        if idx < 0 or idx >= len(self._face_files):
            return
        path = self._face_files[idx]
        self._face_cur_path = path
        self._face_load_and_detect(path, force=False)

    def _face_redetect_current(self, s, e):
        if not self._face_cur_path:
            return
        self._face_load_and_detect(self._face_cur_path, force=True)

    def _face_load_and_detect(self, path, force=False):
        self._set_status(f"얼굴 감지 중... ({os.path.basename(path)})")

        def _worker():
            try:
                pil = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
                if force or path not in self._face_regions:
                    regs = detect_faces_pil(pil)
                    self._face_regions[path] = regs
                else:
                    regs = self._face_regions[path]

                def _done():
                    if self._face_cur_path == path:
                        self._face_cur_pil = pil
                        self._face_refresh_preview()
                    on_cnt = sum(1 for r in regs if r.get("enabled", True))
                    self._set_status(f"✓ {os.path.basename(path)}: 얼굴 {len(regs)}명 감지 (모자이크 {on_cnt}곳 적용)")

                self.app.dock.ui(_done)
            except Exception as ex:
                self._set_status(f"얼굴 감지 오류: {ex}")

        threading.Thread(target=_worker, daemon=True).start()

    def _face_refresh_preview(self):
        if self.pic_face is not None and not self.pic_face.IsDisposed:
            self.pic_face.Invalidate()

    def _face_on_paint(self, s, e):
        g = e.Graphics
        pw, ph = self.pic_face.ClientSize.Width, self.pic_face.ClientSize.Height
        if self._face_cur_pil is None or self._face_cur_path is None:
            br = SD.SolidBrush(c_hex("#94A3B8"))
            sf = SD.StringFormat()
            sf.Alignment = SD.StringAlignment.Center
            sf.LineAlignment = SD.StringAlignment.Center
            g.DrawString("사진을 드래그 앤 드롭하거나\n[+ 사진 추가]를 눌러주세요",
                         SD.Font("Malgun Gothic", 9.5), br, SD.RectangleF(0, 0, pw, ph), sf)
            br.Dispose()
            sf.Dispose()
            return

        regs = self._face_regions.get(self._face_cur_path, [])
        st, lv = self._face_style_strength()
        rendered = apply_face_mosaic(self._face_cur_pil, regs, style=st, strength=lv)
        ow, oh = rendered.size
        scale = min((pw - 8) / max(1, ow), (ph - 8) / max(1, oh))
        dw = max(1, int(round(ow * scale)))
        dh = max(1, int(round(oh * scale)))
        ox = (pw - dw) // 2
        oy = (ph - dh) // 2
        self._face_view_rect = (ox, oy, dw, dh, scale)

        thumb = rendered.resize((dw, dh), Image.BILINEAR)
        buf = io.BytesIO()
        thumb.save(buf, format="PNG")
        from System.IO import MemoryStream
        ms = MemoryStream(buf.getvalue())
        net_img = SD.Image.FromStream(ms)
        g.DrawImage(net_img, ox, oy, dw, dh)
        net_img.Dispose()
        ms.Dispose()

        for r in regs:
            x1, y1, x2, y2 = r["box"]
            rx = ox + int(round(x1 * scale))
            ry = oy + int(round(y1 * scale))
            rw = max(4, int(round((x2 - x1) * scale)))
            rh = max(4, int(round((y2 - y1) * scale)))
            pen = SD.Pen(c_hex("#22C55E") if r.get("enabled", True) else c_hex("#94A3B8"), 2.0)
            if not r.get("enabled", True):
                pen.DashStyle = SD2D.DashStyle.Dash
            g.DrawRectangle(pen, rx, ry, rw, rh)
            pen.Dispose()

        if self._face_drag_start and self._face_drag_cur:
            dx1 = min(self._face_drag_start[0], self._face_drag_cur[0])
            dy1 = min(self._face_drag_start[1], self._face_drag_cur[1])
            dx2 = max(self._face_drag_start[0], self._face_drag_cur[0])
            dy2 = max(self._face_drag_start[1], self._face_drag_cur[1])
            pen = SD.Pen(c_hex("#38BDF8"), 2.0)
            g.DrawRectangle(pen, dx1, dy1, dx2 - dx1, dy2 - dy1)
            pen.Dispose()

    def _face_on_mouse_down(self, s, e):
        if self._face_cur_pil is None or self._face_cur_path is None:
            return
        if e.Button == WF.MouseButtons.Right:
            regs = self._face_regions.get(self._face_cur_path, [])
            for i in range(len(regs) - 1, -1, -1):
                if regs[i].get("manual"):
                    regs.pop(i)
                    self._face_refresh_preview()
                    self._set_status("수동 모자이크 영역을 취소했습니다.")
                    return
            return
        if e.Button == WF.MouseButtons.Left:
            self._face_drag_start = (e.X, e.Y)
            self._face_drag_cur = (e.X, e.Y)

    def _face_on_mouse_move(self, s, e):
        if self._face_drag_start is not None:
            self._face_drag_cur = (e.X, e.Y)
            self._face_refresh_preview()

    def _face_on_mouse_up(self, s, e):
        if e.Button != WF.MouseButtons.Left or self._face_drag_start is None:
            return
        sx, sy = self._face_drag_start
        ex, ey = e.X, e.Y
        self._face_drag_start = None
        self._face_drag_cur = None
        if self._face_cur_pil is None or self._face_cur_path is None:
            return
        ox, oy, dw, dh, scale = self._face_view_rect
        regs = self._face_regions.setdefault(self._face_cur_path, [])

        if abs(ex - sx) < 8 and abs(ey - sy) < 8:
            ix = (ex - ox) / max(1e-6, scale)
            iy = (ey - oy) / max(1e-6, scale)
            for r in regs:
                x1, y1, x2, y2 = r["box"]
                if x1 <= ix <= x2 and y1 <= iy <= y2:
                    r["enabled"] = not r.get("enabled", True)
                    on_cnt = sum(1 for x in regs if x.get("enabled", True))
                    self._set_status(f"모자이크 토글됨 (적용 {on_cnt}곳)")
                    self._face_refresh_preview()
                    return
        else:
            ow, oh = self._face_cur_pil.size
            x1 = max(0, min(ow - 1, int(round((min(sx, ex) - ox) / max(1e-6, scale)))))
            y1 = max(0, min(oh - 1, int(round((min(sy, ey) - oy) / max(1e-6, scale)))))
            x2 = max(x1 + 1, min(ow, int(round((max(sx, ex) - ox) / max(1e-6, scale)))))
            y2 = max(y1 + 1, min(oh, int(round((max(sy, ey) - oy) / max(1e-6, scale)))))
            if x2 - x1 >= 8 and y2 - y1 >= 8:
                regs.append({"box": [x1, y1, x2, y2], "enabled": True, "score": 1.0, "manual": True})
                self._set_status(f"수동 모자이크 영역 추가됨 (총 {sum(1 for x in regs if x.get('enabled', True))}곳)")
        self._face_refresh_preview()

    def _face_copy_current(self, s, e):
        if self._face_cur_pil is None or self._face_cur_path is None:
            self._set_status("먼저 사진을 선택해 주세요.")
            return
        regs = self._face_regions.get(self._face_cur_path, [])
        st, lv = self._face_style_strength()
        rendered = apply_face_mosaic(self._face_cur_pil, regs, style=st, strength=lv)
        buf = io.BytesIO()
        rendered.save(buf, format="PNG")
        from System.IO import MemoryStream
        ms = MemoryStream(buf.getvalue())
        img = SD.Image.FromStream(ms)
        WF.Clipboard.SetImage(img)
        img.Dispose()
        ms.Dispose()
        self._set_status("✓ 모자이크된 사진을 클립보드에 복사했습니다! (보고서·한글에서 Ctrl+V)")

    def _face_run_batch_save(self, s, e):
        if not self._face_files:
            self._face_add_files(s, e)
            return
        files = list(self._face_files)
        st, lv = self._face_style_strength()
        out_dir = os.path.join(os.path.dirname(files[0]), "쌤데스크_얼굴모자이크")
        os.makedirs(out_dir, exist_ok=True)
        self.btn_face_go.Enabled = False
        self._set_status(f"사진 {len(files)}장 자동 얼굴 감지 & 모자이크 저장 중...")

        def _worker():
            try:
                total_faces = 0
                for idx, fp in enumerate(files, 1):
                    self._set_status(f"[{idx}/{len(files)}] 처리 중: {os.path.basename(fp)}")
                    pil = ImageOps.exif_transpose(Image.open(fp)).convert("RGB")
                    regs = self._face_regions.get(fp)
                    if regs is None:
                        regs = detect_faces_pil(pil)
                        self._face_regions[fp] = regs
                    total_faces += sum(1 for r in regs if r.get("enabled", True))
                    rendered = apply_face_mosaic(pil, regs, style=st, strength=lv)
                    stem, ext = os.path.splitext(os.path.basename(fp))
                    ext_l = ext.lower()
                    if ext_l in (".jpg", ".jpeg"):
                        out_p = os.path.join(out_dir, f"{stem}_mosaic.jpg")
                        rendered.save(out_p, format="JPEG", quality=92, optimize=True)
                    else:
                        out_p = os.path.join(out_dir, f"{stem}_mosaic.png")
                        rendered.save(out_p, format="PNG")
                self._set_status(f"✓ {len(files)}장 모자이크 저장 완료! (총 {total_faces}명 얼굴 처리)", out_dir)
            except Exception as ex:
                self._set_status(f"일괄 저장 오류: {ex}")
            finally:
                self.app.dock.ui(lambda: setattr(self.btn_face_go, "Enabled", True))

        threading.Thread(target=_worker, daemon=True).start()


    # ── TAB 6: AI 배경 제거 (누끼 · 투명 PNG) ─────────────────────────────────
    def _build_bg_tab(self, pnl):
        self._bg_files = []
        self._bg_cache = {}       # (path, mode, edge, trim) -> RGBA PIL
        self._bg_cur_path = None
        self._bg_cur_rgba = None

        lbl = WF.Label()
        lbl.Text = "사진·일러스트·도장의 배경을 자동으로 제거해 투명 PNG로 만듭니다. (드래그 앤 드롭 지원)"
        lbl.Font = SD.Font("Malgun Gothic", 8.5)
        lbl.ForeColor = c_hex("#475569")
        lbl.Location = SD.Point(0, 2)
        lbl.Size = SD.Size(650, 20)
        pnl.Controls.Add(lbl)

        self.lb_bg = WF.ListBox()
        self.lb_bg.Location = SD.Point(0, 26)
        self.lb_bg.Size = SD.Size(186, 270)
        self.lb_bg.Font = SD.Font("Malgun Gothic", 8.6)
        self.lb_bg.BorderStyle = WF.BorderStyle.FixedSingle
        self.lb_bg.HorizontalScrollbar = True
        self.lb_bg.AllowDrop = True
        self.lb_bg.DragEnter += self._face_on_drag_enter
        self.lb_bg.DragDrop += self._bg_on_drop
        self.lb_bg.SelectedIndexChanged += self._bg_on_select
        pnl.Controls.Add(self.lb_bg)

        b_add = make_flat_button("+ 이미지 추가", "#F8FAFC", "#0F172A", (112, 28), 8.4, True, "#CBD5E1")
        b_add.Location = SD.Point(0, 302)
        b_add.Click += self._bg_add_files
        pnl.Controls.Add(b_add)

        b_clr = make_flat_button("비우기", "#F1F5F9", "#64748B", (68, 28), 8.4, False, "#CBD5E1")
        b_clr.Location = SD.Point(118, 302)
        b_clr.Click += self._bg_clear
        pnl.Controls.Add(b_clr)

        self.pic_bg = WF.PictureBox()
        self.pic_bg.Location = SD.Point(196, 26)
        self.pic_bg.Size = SD.Size(456, 304)
        self.pic_bg.BackColor = c_hex("#E2E8F0")
        self.pic_bg.BorderStyle = WF.BorderStyle.FixedSingle
        self.pic_bg.AllowDrop = True
        self.pic_bg.DragEnter += self._face_on_drag_enter
        self.pic_bg.DragDrop += self._bg_on_drop
        self.pic_bg.Paint += self._bg_on_paint
        pnl.Controls.Add(self.pic_bg)

        self.cmb_bg_mode = WF.ComboBox()
        self.cmb_bg_mode.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_bg_mode.Font = SD.Font("Malgun Gothic", 8.5)
        self.cmb_bg_mode.Location = SD.Point(0, 338)
        self.cmb_bg_mode.Size = SD.Size(186, 24)
        for it in ("AI 자동 누끼 (인물·사물)", "흰 배경 투명하게 (도장·로고)", "모서리 배경색 투명하게"):
            self.cmb_bg_mode.Items.Add(it)
        self.cmb_bg_mode.SelectedIndex = 0
        self.cmb_bg_mode.SelectedIndexChanged += lambda s, e: self._bg_process_current()
        pnl.Controls.Add(self.cmb_bg_mode)

        self.cmb_bg_edge = WF.ComboBox()
        self.cmb_bg_edge.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cmb_bg_edge.Font = SD.Font("Malgun Gothic", 8.5)
        self.cmb_bg_edge.Location = SD.Point(194, 338)
        self.cmb_bg_edge.Size = SD.Size(112, 24)
        for it in ("테두리 보통", "테두리 선명", "테두리 부드럽게"):
            self.cmb_bg_edge.Items.Add(it)
        self.cmb_bg_edge.SelectedIndex = 0
        self.cmb_bg_edge.SelectedIndexChanged += lambda s, e: self._bg_process_current()
        pnl.Controls.Add(self.cmb_bg_edge)

        self.chk_bg_trim = WF.CheckBox()
        self.chk_bg_trim.Text = "여백 자르기"
        self.chk_bg_trim.Font = SD.Font("Malgun Gothic", 8.4)
        self.chk_bg_trim.ForeColor = c_hex("#334155")
        self.chk_bg_trim.AutoSize = True
        self.chk_bg_trim.Location = SD.Point(314, 340)
        self.chk_bg_trim.Checked = False
        self.chk_bg_trim.CheckedChanged += lambda s, e: self._bg_process_current()
        pnl.Controls.Add(self.chk_bg_trim)

        b_copy = make_flat_button("현재 누끼 복사 (투명 PNG)", "#E0F2FE", "#0369A1", (240, 26), 8.6, True, "#7DD3FC")
        b_copy.Location = SD.Point(412, 337)
        b_copy.Click += self._bg_copy_current
        pnl.Controls.Add(b_copy)

        self.btn_bg_go = make_flat_button("전체 이미지 일괄 배경 제거 저장 (_nobg.png)", "#0284C7", "#FFFFFF", (652, 38), 10.0, True)
        self.btn_bg_go.Location = SD.Point(0, 372)
        self.btn_bg_go.Click += self._bg_run_batch_save
        pnl.Controls.Add(self.btn_bg_go)

    def _bg_opts(self):
        mode = ["ai", "white", "corner"][max(0, self.cmb_bg_mode.SelectedIndex)]
        edge = ["normal", "sharp", "soft"][max(0, self.cmb_bg_edge.SelectedIndex)]
        trim = bool(self.chk_bg_trim.Checked)
        return mode, edge, trim

    def _bg_run_one(self, pil_img, mode, edge, trim):
        if mode == "ai":
            return remove_bg_ai_pil(pil_img, edge_mode=edge, trim=trim)
        return remove_bg_solid_pil(pil_img, mode=mode, edge_mode=edge, trim=trim)

    def _bg_add_paths(self, paths):
        exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
        added = 0
        for p in paths:
            if os.path.isfile(p) and os.path.splitext(p)[1].lower() in exts:
                if p not in self._bg_files:
                    self._bg_files.append(p)
                    self.lb_bg.Items.Add(os.path.basename(p))
                    added += 1
        if added > 0 and self.lb_bg.SelectedIndex < 0:
            self.lb_bg.SelectedIndex = 0

    def _bg_on_drop(self, s, e):
        if e.Data.GetDataPresent(WF.DataFormats.FileDrop):
            self._bg_add_paths(list(e.Data.GetData(WF.DataFormats.FileDrop)))

    def _bg_add_files(self, s, e):
        ofd = WF.OpenFileDialog()
        ofd.Multiselect = True
        ofd.Filter = "이미지 파일|*.png;*.jpg;*.jpeg;*.webp;*.bmp|모든 파일|*.*"
        if ofd.ShowDialog(self) == WF.DialogResult.OK:
            self._bg_add_paths(list(ofd.FileNames))
        ofd.Dispose()

    def _bg_clear(self, s, e):
        self._bg_files.clear()
        self._bg_cache.clear()
        self._bg_cur_path = None
        self._bg_cur_rgba = None
        self.lb_bg.Items.Clear()
        self.pic_bg.Invalidate()
        self._set_status("이미지 목록을 비웠습니다.")

    def _bg_on_select(self, s, e):
        idx = self.lb_bg.SelectedIndex
        if idx < 0 or idx >= len(self._bg_files):
            return
        self._bg_cur_path = self._bg_files[idx]
        self._bg_process_current()

    def _bg_process_current(self):
        path = self._bg_cur_path
        if not path:
            return
        mode, edge, trim = self._bg_opts()
        ckey = (path, mode, edge, trim)
        if ckey in self._bg_cache:
            self._bg_cur_rgba = self._bg_cache[ckey]
            self.pic_bg.Invalidate()
            return
        self._set_status(f"배경 제거 처리 중... ({os.path.basename(path)})")

        def _worker():
            try:
                pil = Image.open(path)
                res = self._bg_run_one(pil, mode, edge, trim)
                self._bg_cache[ckey] = res

                def _done():
                    if self._bg_cur_path == path:
                        self._bg_cur_rgba = res
                        self.pic_bg.Invalidate()
                    w, h = res.size
                    self._set_status(f"✓ 배경 제거 완료: {os.path.basename(path)} ({w}×{h} 투명 PNG)")

                self.app.dock.ui(_done)
            except Exception as ex:
                self._set_status(f"배경 제거 오류: {ex}")

        threading.Thread(target=_worker, daemon=True).start()

    def _bg_on_paint(self, s, e):
        g = e.Graphics
        pw, ph = self.pic_bg.ClientSize.Width, self.pic_bg.ClientSize.Height
        if self._bg_cur_rgba is None:
            br = SD.SolidBrush(c_hex("#64748B"))
            sf = SD.StringFormat()
            sf.Alignment = SD.StringAlignment.Center
            sf.LineAlignment = SD.StringAlignment.Center
            g.DrawString("이미지를 드래그 앤 드롭하거나\n[+ 이미지 추가]를 눌러주세요",
                         SD.Font("Malgun Gothic", 9.5), br, SD.RectangleF(0, 0, pw, ph), sf)
            br.Dispose()
            sf.Dispose()
            return

        ow, oh = self._bg_cur_rgba.size
        scale = min((pw - 12) / max(1, ow), (ph - 12) / max(1, oh))
        dw = max(1, int(round(ow * scale)))
        dh = max(1, int(round(oh * scale)))
        ox = (pw - dw) // 2
        oy = (ph - dh) // 2

        chk = _make_checkerboard(dw, dh, cell=10).convert("RGBA")
        fg = self._bg_cur_rgba.resize((dw, dh), Image.LANCZOS)
        comp = Image.alpha_composite(chk, fg).convert("RGB")

        buf = io.BytesIO()
        comp.save(buf, format="PNG")
        from System.IO import MemoryStream
        ms = MemoryStream(buf.getvalue())
        net_img = SD.Image.FromStream(ms)
        g.DrawImage(net_img, ox, oy, dw, dh)
        net_img.Dispose()
        ms.Dispose()

    def _bg_copy_current(self, s, e):
        if self._bg_cur_rgba is None:
            self._set_status("먼저 이미지를 선택해 주세요.")
            return
        buf = io.BytesIO()
        self._bg_cur_rgba.save(buf, format="PNG")
        png_bytes = buf.getvalue()
        from System.IO import MemoryStream
        ms_png = MemoryStream(png_bytes)
        ms_bmp = MemoryStream(png_bytes)
        net_img = SD.Image.FromStream(ms_bmp)
        data = WF.DataObject()
        data.SetData("PNG", False, ms_png)
        data.SetImage(net_img)
        WF.Clipboard.SetDataObject(data, True)
        net_img.Dispose()
        self._set_status("✓ 투명 배경 PNG를 클립보드에 복사했습니다! (PPT·한글·미리캔버스에서 Ctrl+V)")

    def _bg_run_batch_save(self, s, e):
        if not self._bg_files:
            self._bg_add_files(s, e)
            return
        files = list(self._bg_files)
        mode, edge, trim = self._bg_opts()
        out_dir = os.path.join(os.path.dirname(files[0]), "쌤데스크_배경제거")
        os.makedirs(out_dir, exist_ok=True)
        self.btn_bg_go.Enabled = False
        self._set_status(f"이미지 {len(files)}장 배경 제거 중...")

        def _worker():
            try:
                for idx, fp in enumerate(files, 1):
                    self._set_status(f"[{idx}/{len(files)}] 배경 제거 중: {os.path.basename(fp)}")
                    ckey = (fp, mode, edge, trim)
                    res = self._bg_cache.get(ckey)
                    if res is None:
                        res = self._bg_run_one(Image.open(fp), mode, edge, trim)
                        self._bg_cache[ckey] = res
                    stem = os.path.splitext(os.path.basename(fp))[0]
                    out_p = os.path.join(out_dir, f"{stem}_nobg.png")
                    res.save(out_p, format="PNG")
                self._set_status(f"✓ {len(files)}장 투명 배경 PNG 저장 완료!", out_dir)
            except Exception as ex:
                self._set_status(f"일괄 저장 오류: {ex}")
            finally:
                self.app.dock.ui(lambda: setattr(self.btn_bg_go, "Enabled", True))

        threading.Thread(target=_worker, daemon=True).start()


class DocToolkitManager:
    def __init__(self, app):
        self.app = app
        self.form = None

    def toggle(self):
        def _do():
            if self.form is None or self.form.IsDisposed:
                self.form = DocToolkitForm(self.app)
                self.form.VisibleChanged += lambda s, e: self.app.dock.refresh()
            if self.form.Visible:
                self.form.Hide()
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
                self.form.Hide()
                self.app.dock.refresh()
        self.app.dock.ui(_do)

    def close(self):
        def _do():
            if self.form and not self.form.IsDisposed:
                try:
                    self.form.Close()
                except Exception:
                    pass
        if hasattr(self.app, "dock") and self.app.dock:
            self.app.dock.ui(_do)
