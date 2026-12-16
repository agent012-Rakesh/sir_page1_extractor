r"""
Electoral Roll Page 1 Batch Extractor -> Excel
Adapted for Windows + AMD Ryzen 5 7520U (4 CPU cores / 8 threads),
13.8 GB RAM, AMD Radeon 610M integrated graphics, CPU-only OCR.
- Does not install or attempt NVIDIA CUDA / DirectML GPU acceleration.
- Uses conservative CPU threading and limited parallel PDF rendering.
- Repairs missing numeric cells in existing Excel files.
python extract_page1_Ryzen7520U_CPU.py "C:\Users\ADMIN\Downloads\55 - Champawat" --fresh

"""

import os

# Ryzen 5 7520U: 4 physical CPU cores / 8 logical threads.
# Use 4 OCR threads to avoid oversubscribing this laptop.
CPU_THREADS = "4"
os.environ["OMP_NUM_THREADS"] = CPU_THREADS
os.environ["OPENBLAS_NUM_THREADS"] = CPU_THREADS
os.environ["MKL_NUM_THREADS"] = CPU_THREADS
os.environ["NUMEXPR_NUM_THREADS"] = CPU_THREADS
os.environ["ORT_INTRA_OP_NUM_THREADS"] = CPU_THREADS

import atexit
from concurrent.futures import ThreadPoolExecutor
import gc
import glob
import json
import re
import subprocess
import sys
import tempfile
import time

from hindi_page1 import DEVANAGARI, is_hindi_filename, read_hindi_lines, translate_line

try:
    import numpy as np
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "numpy"])
    import numpy as np

try:
    import cv2
    cv2.setNumThreads(int(CPU_THREADS))
except ImportError:
    cv2 = None

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pymupdf"])
        import pymupdf as fitz

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter


_RAPID_OCR = None
_RAPID_OCR_FAILED = False
_WIN_OCR_PROC = None
_WIN_OCR_SCRIPT = None
_WIN_OCR_TMP_IMG = None


def get_rapid_ocr():
    """Initialize RapidOCR with CPUExecutionProvider only."""
    global _RAPID_OCR, _RAPID_OCR_FAILED
    if _RAPID_OCR is not None:
        return _RAPID_OCR
    if _RAPID_OCR_FAILED:
        return None

    try:
        try:
            from rapidocr_onnxruntime import RapidOCR
        except ImportError:
            print(
                "[Info] RapidOCR is not installed. Install it in the active "
                ".venv_paddle environment with: pip install rapidocr-onnxruntime",
                flush=True,
            )
            _RAPID_OCR_FAILED = True
            return None

        # AMD Radeon 610M is not an NVIDIA CUDA device. Use CPU inference.
        try:
            import onnxruntime as ort
            providers = ort.get_available_providers()
            if "CPUExecutionProvider" not in providers:
                raise RuntimeError(
                    f"ONNX Runtime CPU provider unavailable. Providers: {providers}"
                )
            print(
                f"[OCR] CPU mode | {CPU_THREADS} threads | "
                f"ONNX providers available: {providers}",
                flush=True,
            )
        except ImportError:
            print(
                "[OCR] ONNX Runtime provider details unavailable; "
                "using RapidOCR default.",
                flush=True,
            )

        _RAPID_OCR = RapidOCR()
        return _RAPID_OCR

    except Exception as e:
        print(
            f"[Info] RapidOCR unavailable ({e}). Switching to Windows built-in OCR...",
            flush=True,
        )
        _RAPID_OCR_FAILED = True
        return None


def _cleanup_win_ocr():
    global _WIN_OCR_PROC, _WIN_OCR_SCRIPT, _WIN_OCR_TMP_IMG
    if _WIN_OCR_PROC is not None:
        try:
            _WIN_OCR_PROC.stdin.close()
            _WIN_OCR_PROC.terminate()
        except Exception:
            pass
        _WIN_OCR_PROC = None
    for p in (_WIN_OCR_SCRIPT, _WIN_OCR_TMP_IMG):
        if p and os.path.exists(p):
            try:
                os.remove(p)
            except Exception:
                pass


atexit.register(_cleanup_win_ocr)


def _get_win_ocr_worker():
    """Starts a single persistent PowerShell Windows OCR worker."""
    global _WIN_OCR_PROC, _WIN_OCR_SCRIPT, _WIN_OCR_TMP_IMG
    if _WIN_OCR_PROC is not None and _WIN_OCR_PROC.poll() is None:
        return _WIN_OCR_PROC, _WIN_OCR_TMP_IMG

    ps_code = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
Function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime] | Out-Null
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()

while ($null -ne ($imgPath = [Console]::In.ReadLine())) {
    if ([string]::IsNullOrWhiteSpace($imgPath)) { continue }
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($imgPath)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $stream.Dispose()
        $bitmap.Dispose()

        $items = @()
        foreach ($line in $result.Lines) {
            $x1 = [double]::MaxValue; $y1 = [double]::MaxValue
            $x2 = 0.0; $y2 = 0.0
            foreach ($w in $line.Words) {
                $r = $w.BoundingRect
                if ($r.X -lt $x1) { $x1 = $r.X }
                if ($r.Y -lt $y1) { $y1 = $r.Y }
                if (($r.X + $r.Width) -gt $x2) { $x2 = $r.X + $r.Width }
                if (($r.Y + $r.Height) -gt $y2) { $y2 = $r.Y + $r.Height }
            }
            $items += [PSCustomObject]@{ x1 = $x1; y1 = $y1; x2 = $x2; y2 = $y2; text = $line.Text }
        }
        $json = ConvertTo-Json -InputObject @($items) -Compress
        [Console]::Out.WriteLine($json)
    } catch {
        [Console]::Out.WriteLine("[]")
    }
    [Console]::Out.Flush()
}
"""
    fd_ps, _WIN_OCR_SCRIPT = tempfile.mkstemp(suffix=".ps1")
    with os.fdopen(fd_ps, "w", encoding="utf-8") as f:
        f.write(ps_code)

    fd_img, _WIN_OCR_TMP_IMG = tempfile.mkstemp(suffix=".png")
    os.close(fd_img)

    ps_exe = r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
    if not os.path.exists(ps_exe):
        ps_exe = "powershell.exe"

    _WIN_OCR_PROC = subprocess.Popen(
        [ps_exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", _WIN_OCR_SCRIPT],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        bufsize=1,
    )
    return _WIN_OCR_PROC, _WIN_OCR_TMP_IMG


def ocr_with_windows_pix(pix, y_offset_px):
    proc, tmp_img = _get_win_ocr_worker()
    pix.save(tmp_img)
    proc.stdin.write(tmp_img + "\n")
    proc.stdin.flush()
    line = proc.stdout.readline()
    if not line:
        raise RuntimeError("Windows OCR worker stopped unexpectedly")
    raw = json.loads(line.strip())
    if isinstance(raw, dict):
        raw = [raw]
    return [
        make_box(i["x1"], i["y1"] + y_offset_px, i["x2"], i["y2"] + y_offset_px, i["text"])
        for i in raw
    ]


def make_box(x1, y1, x2, y2, text):
    return {
        "x1": float(x1),
        "y1": float(y1),
        "x2": float(x2),
        "y2": float(y2),
        "cx": (float(x1) + float(x2)) / 2.0,
        "cy": (float(y1) + float(y2)) / 2.0,
        "h": float(y2) - float(y1),
        "text": str(text).strip(),
    }


def render_page1_image(pdf_path, target_width=1350, y_top_ratio=0.0, y_bot_ratio=0.92):
    """Renders Page 1 to a fixed pixel width so large-point PDFs never create giant slow images."""
    doc = fitz.open(pdf_path)
    try:
        page = doc[0]
        rect = page.rect
        words = page.get_text("words") if y_top_ratio == 0.0 else []
        if len(words) > 20:
            if any(DEVANAGARI.search(word[4]) for word in words):
                lines = {}
                for word in words:
                    lines.setdefault(word[5:7], []).append(word)
                words = [
                    (min(w[0] for w in line), min(w[1] for w in line),
                     max(w[2] for w in line), max(w[3] for w in line),
                     " ".join(w[4] for w in line))
                    for line in lines.values()
                ]
            boxes = [make_box(w[0], w[1], w[2], w[3], w[4]) for w in words]
            if not is_hindi_filename(pdf_path) or any(DEVANAGARI.search(b["text"]) for b in boxes):
                return boxes, float(rect.width), float(rect.height), None

        if y_top_ratio == 0.0 and is_hindi_filename(pdf_path):
            target_width = max(target_width, 3200)

        scale = target_width / float(rect.width)
        full_w = float(rect.width) * scale
        full_h = float(rect.height) * scale

        clip_rect = fitz.Rect(0, rect.height * y_top_ratio, rect.width, rect.height * y_bot_ratio)
        y_offset_px = rect.height * y_top_ratio * scale

        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, clip=clip_rect, colorspace=fitz.csRGB)
        img_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
        img_bgr = np.ascontiguousarray(img_rgb[:, :, ::-1])
        return None, full_w, full_h, (img_bgr, y_offset_px, pix)
    finally:
        doc.close()


def get_page1_boxes(pdf_path, pre_rendered=None):
    """Returns (boxes, full_page_width, full_page_height, img_bgr) for Page 1."""
    if pre_rendered is None:
        pre_rendered = render_page1_image(pdf_path, target_width=1350, y_top_ratio=0.0, y_bot_ratio=0.92)

    digital_boxes, full_w, full_h, payload = pre_rendered
    if digital_boxes is not None:
        return digital_boxes, full_w, full_h, None

    img_bgr, y_offset_px, pix = payload
    hindi_hint = is_hindi_filename(pdf_path)
    if cv2 is None:
        png = pix.tobytes("png")
    else:
        gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
        ink = cv2.threshold(gray, 180, 255, cv2.THRESH_BINARY_INV)[1]
        horizontal = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((1, max(1, int(full_w / 15))), np.uint8))
        vertical = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((max(1, int(full_h / 30)), 1), np.uint8))
        rules = cv2.dilate(horizontal | vertical, np.ones((3, 3), np.uint8))
        gray[rules != 0] = 255
        png = cv2.imencode(".png", gray)[1].tobytes()
    hindi_lines = read_hindi_lines(png, required=hindi_hint)
    if hindi_lines is not None:
        boxes = [
            make_box(x1, y1 + y_offset_px, x2, y2 + y_offset_px, value)
            for x1, y1, x2, y2, value in hindi_lines
        ]
        return boxes, full_w, full_h, img_bgr

    ocr = get_rapid_ocr()
    if ocr is not None:
        try:
            result, _ = ocr(img_bgr, use_det=True, use_cls=False, use_rec=True)
        except TypeError:
            result, _ = ocr(img_bgr)

        boxes = []
        if result:
            for pts, text, _score in result:
                xs = [p[0] for p in pts]
                ys = [p[1] + y_offset_px for p in pts]
                boxes.append(make_box(min(xs), min(ys), max(xs), max(ys), text))
        return boxes, full_w, full_h, img_bgr

    boxes = ocr_with_windows_pix(pix, y_offset_px)
    return boxes, full_w, full_h, img_bgr


def _group_1d_peaks(indices, max_gap=8):
    if len(indices) == 0:
        return []
    groups = [[int(indices[0])]]
    for idx in indices[1:]:
        if int(idx) - groups[-1][-1] <= max_gap:
            groups[-1].append(int(idx))
        else:
            groups.append([int(idx)])
    return [int(sum(g) / len(g)) for g in groups]


def read_numeric_cell(img_bgr, x1, y1, x2, y2):
    """
    Reads an integer from a single table cell (even isolated '0' or '1'):
    1. Strips any table border lines using connected components.
    2. Checks single-digit ink geometry (oval loop with hole = 0, vertical stem = 1).
    3. Tiles single-character ink 4x horizontally so CRNN recognition never drops it.
    """
    if img_bgr is None:
        return None
    h_img, w_img = img_bgr.shape[:2]

    # Inset away from cell walls
    dx = max(6, int((x2 - x1) * 0.12))
    dy = max(4, int((y2 - y1) * 0.14))
    cx1 = max(0, int(x1) + dx)
    cy1 = max(0, int(y1) + dy)
    cx2 = min(w_img, int(x2) - dx)
    cy2 = min(h_img, int(y2) - dy)
    if cx2 <= cx1 + 4 or cy2 <= cy1 + 4:
        return None

    crop = img_bgr[cy1:cy2, cx1:cx2]
    gray = crop.mean(axis=2)
    mask = (gray < 195).astype(np.uint8)
    ch, cw = mask.shape

    if cv2 is not None:
        num_labels, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
        clean_mask = np.zeros_like(mask)
        char_boxes = []
        for lbl_id in range(1, num_labels):
            lx = stats[lbl_id, cv2.CC_STAT_LEFT]
            ly = stats[lbl_id, cv2.CC_STAT_TOP]
            lw = stats[lbl_id, cv2.CC_STAT_WIDTH]
            lh = stats[lbl_id, cv2.CC_STAT_HEIGHT]
            area = stats[lbl_id, cv2.CC_STAT_AREA]
            # Filter out tiny noise specks or long border lines touching edges
            if area < 5:
                continue
            touches_edge = (lx <= 1 or ly <= 1 or lx + lw >= cw - 1 or ly + lh >= ch - 1)
            if touches_edge and (lw > cw * 0.55 or lh > ch * 0.75):
                continue
            if lh < 6:
                continue
            clean_mask[labels == lbl_id] = 1
            char_boxes.append((lx, ly, lw, lh, area))
    else:
        clean_mask = mask
        char_boxes = []

    ys, xs = np.where(clean_mask > 0)
    if len(xs) == 0 or len(ys) == 0:
        return None

    ix1, ix2 = int(xs.min()), int(xs.max()) + 1
    iy1, iy2 = int(ys.min()), int(ys.max()) + 1
    bw = ix2 - ix1
    bh = iy2 - iy1
    if bh < 6 or bw < 2:
        return None

    tight_bgr = crop[iy1:iy2, ix1:ix2]
    tight_mask = clean_mask[iy1:iy2, ix1:ix2]

    # Single-digit check: if width is narrow/single char, check hole topology + 4x tiled OCR
    is_single_digit = (bw < bh * 1.05) and (len(char_boxes) <= 1)

    ocr = get_rapid_ocr()
    if ocr is not None:
        try:
            if is_single_digit:
                # Tile the single character 4 times with 8px spacing so CRNN sees a 4-digit sequence
                gap = np.full((bh, 8, 3), 255, dtype=np.uint8)
                strip = np.concatenate([tight_bgr, gap, tight_bgr, gap, tight_bgr, gap, tight_bgr], axis=1)
            else:
                strip = tight_bgr

            padded = np.full((strip.shape[0] + 20, strip.shape[1] + 28, 3), 255, dtype=np.uint8)
            padded[10:10 + strip.shape[0], 14:14 + strip.shape[1]] = strip
            res, _ = ocr(padded, use_det=False, use_cls=False, use_rec=True)
            if res:
                raw_txt = " ".join(
                    str(r[0]) if isinstance(r, (list, tuple)) and len(r) == 2 else str(r[1])
                    for r in res
                ).strip()
                if is_single_digit:
                    if re.search(r"[0OoDQ]", raw_txt):
                        return 0
                    if re.search(r"[1Il|!i]", raw_txt):
                        return 1
                    m_d = re.search(r"\d", raw_txt)
                    if m_d:
                        return int(m_d.group(0))
                else:
                    # Replace common OCR letter-for-digit substitutions in numeric cells
                    norm = raw_txt.replace("O", "0").replace("o", "0").replace("I", "1").replace("l", "1")
                    m_num = re.search(r"\d+", norm)
                    if m_num:
                        return int(m_num.group(0))
        except Exception:
            pass

    # Pure geometric fallback for single digit ('0' vs '1') if CRNN couldn't read it
    if is_single_digit:
        aspect = bw / float(bh)
        if aspect < 0.52:
            return 1
        # Check for enclosed hole in '0'
        if cv2 is not None:
            contours, hierarchy = cv2.findContours(tight_mask.copy(), cv2.RETR_CCOMP, cv2.CHAIN_APPROX_SIMPLE)
            if hierarchy is not None:
                # If an inner hole contour exists -> '0'
                for h_info in hierarchy[0]:
                    if h_info[3] != -1:  # has parent contour -> hole
                        return 0
        center_density = tight_mask[bh // 3 : 2 * bh // 3, bw // 3 : 2 * bw // 3].mean()
        return 0 if center_density < 0.25 else 1

    return None


def extract_sec3_sec4_from_grid(img_bgr, y_offset_px=0.0):
    """
    Detects the exact horizontal and vertical black lines of the table in Section 3 and 4
    and extracts:
      - aux_count (Number of Auxiliary Polling Stations)
      - [start_serial, end_serial, male, female, third_gender, total_electors]
    """
    if img_bgr is None:
        return None, [None] * 6

    h_img, w_img = img_bgr.shape[:2]
    gray = img_bgr.mean(axis=2)

    # Full-width horizontal lines (spanning 5% to 95% of page width)
    full_line_mask = (gray[:, int(0.05 * w_img) : int(0.95 * w_img)] < 195).mean(axis=1) > 0.60
    lines = _group_1d_peaks(np.where(full_line_mask)[0], max_gap=8)

    sec4_vals = [None] * 6
    aux_val = None

    if len(lines) >= 6:
        sec4_top = lines[-2]
        sec4_bot = lines[-1]
        aux_top = lines[-6]
        aux_bot = lines[-5]

        # Section 3: Auxiliary Polling Stations (col x: 79.7% to 97.8% of width)
        aux_val = read_numeric_cell(img_bgr, int(0.797 * w_img), aux_top, int(0.978 * w_img), aux_bot)
        if aux_val is None:
            aux_val = 0

        # Section 4: 6 columns
        col_ratios = [0.021, 0.132, 0.242, 0.412, 0.607, 0.797, 0.978]
        for i in range(6):
            cx1 = int(col_ratios[i] * w_img)
            cx2 = int(col_ratios[i + 1] * w_img)
            sec4_vals[i] = read_numeric_cell(img_bgr, cx1, sec4_top, cx2, sec4_bot)

        if sec4_vals[0] is None:
            sec4_vals[0] = 1
        if sec4_vals[4] is None:
            sec4_vals[4] = 0

    return aux_val, sec4_vals


def patch_missing_numeric_cells(pdf_path, rec):
    """
    Fast ~0.05s repair for an already-extracted row that is only missing numeric table cells
    (such as Number of Auxiliary Polling Stations or Starting Serial No.).
    Renders ONLY the bottom band (y = 55% to 88%) of Page 1.
    """
    _, _, _, payload = render_page1_image(pdf_path, target_width=1350, y_top_ratio=0.55, y_bot_ratio=0.88)
    if payload is None:
        return rec
    img_bgr, y_offset_px, _ = payload
    aux_val, sec4_vals = extract_sec3_sec4_from_grid(img_bgr, y_offset_px=y_offset_px)

    if rec.get("Number of Auxiliary Polling Stations") in ("", None) and aux_val is not None:
        rec["Number of Auxiliary Polling Stations"] = aux_val
    elif rec.get("Number of Auxiliary Polling Stations") in ("", None):
        rec["Number of Auxiliary Polling Stations"] = 0

    sec4_keys = ["Starting Serial No.", "Ending Serial No.", "Male", "Female", "Third Gender", "Total"]
    for idx, key in enumerate(sec4_keys):
        if rec.get(key) in ("", None) and sec4_vals[idx] is not None:
            rec[key] = sec4_vals[idx]

    if rec.get("Starting Serial No.") in ("", None):
        rec["Starting Serial No."] = 1
    if rec.get("Third Gender") in ("", None):
        rec["Third Gender"] = 0

    # Arithmetic validation if Total or Ending Serial is missing
    m = rec.get("Male")
    f = rec.get("Female")
    t = rec.get("Third Gender") or 0
    if rec.get("Total") in ("", None) and isinstance(m, int) and isinstance(f, int):
        rec["Total"] = m + f + (t if isinstance(t, int) else 0)
    if rec.get("Ending Serial No.") in ("", None) and rec.get("Total"):
        rec["Ending Serial No."] = rec["Total"]

    return rec


def find_box(boxes, pattern, y_min=0.0, y_max=1e9, x_min=0.0, x_max=1e9):
    """Finds the first box matching regex pattern within coordinate bounds."""
    regex = re.compile(pattern, re.IGNORECASE)
    candidates = [
        b
        for b in boxes
        if y_min <= b["cy"] <= y_max and x_min <= b["cx"] <= x_max and regex.search(b["text"])
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda b: (b["y1"], b["x1"]))
    return candidates[0]


def join_boxes_reading_order(boxes):
    """Joins boxes sorted top-to-bottom (grouped by line), left-to-right."""
    if not boxes:
        return ""
    sorted_b = sorted(boxes, key=lambda b: (b["cy"], b["x1"]))
    lines = []
    current_line = [sorted_b[0]]
    for b in sorted_b[1:]:
        avg_h = max(10.0, current_line[-1]["h"])
        if abs(b["cy"] - current_line[-1]["cy"]) <= avg_h * 0.65:
            current_line.append(b)
        else:
            current_line.sort(key=lambda x: x["x1"])
            lines.append(" ".join(x["text"] for x in current_line))
            current_line = [b]
    current_line.sort(key=lambda x: x["x1"])
    lines.append(" ".join(x["text"] for x in current_line))
    return " ".join(lines).strip()


def extract_right_of_label(boxes, label_pattern, y_min, y_max, x_min, x_max=1e9):
    """Extracts value immediately to the right of a label on the same row."""
    lbl = find_box(boxes, label_pattern, y_min=y_min, y_max=y_max, x_min=x_min, x_max=x_max)
    if not lbl:
        return ""

    tol = max(16.0, lbl["h"] * 0.9)
    right_boxes = [
        b
        for b in boxes
        if abs(b["cy"] - lbl["cy"]) <= tol
        and lbl["x2"] - 10.0 <= b["x1"]
        and b["cx"] <= x_max
        and b is not lbl
    ]
    if right_boxes:
        val = join_boxes_reading_order(right_boxes)
        return re.sub(r"^[:;\-\.\s]+", "", val).strip()

    m = re.search(r"[:;]\s*(.+)$", lbl["text"])
    if m:
        return m.group(1).strip()
    return ""


def parse_int_token(text):
    """Extracts integer from OCR text, treating standalone O/o as 0 and I/l as 1."""
    cleaned = str(text).strip()
    if cleaned in ("O", "o", "D", "Q"):
        return 0
    if cleaned in ("I", "l", "|", "!"):
        return 1
    m = re.search(r"\d+", cleaned)
    return int(m.group(0)) if m else None


def join_boxes_as_lines(boxes):
    """Joins boxes into separate lines (separated by ', ') top-to-bottom."""
    if not boxes:
        return ""
    sorted_b = sorted(boxes, key=lambda b: (b["cy"], b["x1"]))
    lines = []
    current_line = [sorted_b[0]]
    for b in sorted_b[1:]:
        avg_h = max(10.0, current_line[-1]["h"])
        if abs(b["cy"] - current_line[-1]["cy"]) <= avg_h * 0.65:
            current_line.append(b)
        else:
            current_line.sort(key=lambda x: x["x1"])
            lines.append(" ".join(x["text"] for x in current_line))
            current_line = [b]
    current_line.sort(key=lambda x: x["x1"])
    lines.append(" ".join(x["text"] for x in current_line))
    return ", ".join(l.strip() for l in lines if l.strip())


def parse_page1_data(pdf_path, pre_rendered=None):
    """Extracts ALL fields from Page 1 (Header, Section 1, 2, 3, and 4)."""
    boxes, w, h, img_bgr = get_page1_boxes(pdf_path, pre_rendered=pre_rendered)
    hindi = any(DEVANAGARI.search(box["text"]) for box in boxes)
    if hindi:
        boxes = [{**box, "text": translate_line(box["text"])} for box in boxes]

    sec1_box = find_box(boxes, r"Details\s*of\s*Revision", y_min=0.10 * h, y_max=0.30 * h)
    sec2_box = find_box(boxes, r"Details\s*of\s*part", y_min=0.25 * h, y_max=0.50 * h)
    sec3_box = find_box(boxes, r"Polling\s*Station\s*Details", y_min=0.45 * h, y_max=0.70 * h)
    sec4_box = find_box(boxes, r"NUMBER\s*OF\s*ELECTORS", y_min=0.60 * h, y_max=0.85 * h)

    y_sec1_top = sec1_box["y1"] if sec1_box else 0.15 * h
    y_sec1_start = sec1_box["y2"] if sec1_box else 0.17 * h
    y_sec2_top = sec2_box["y1"] if sec2_box else 0.30 * h
    y_sec2_start = sec2_box["y2"] if sec2_box else 0.32 * h
    y_sec3_top = sec3_box["y1"] if sec3_box else 0.54 * h
    y_sec3_start = sec3_box["y2"] if sec3_box else 0.56 * h
    y_sec4_top = sec4_box["y1"] if sec4_box else 0.70 * h
    y_sec4_start = sec4_box["y2"] if sec4_box else 0.72 * h

    # 0. Header: Assembly Constituency, Part Number, Parliamentary Constituency
    ac_lbl = find_box(boxes, r"Assembly\s*Constituency", y_min=0.0, y_max=y_sec1_top, x_min=0.0, x_max=0.80 * w)
    assembly_const = extract_right_of_label(boxes, r"Assembly\s*Constituency", 0.0, y_sec1_top, 0.0, x_max=0.80 * w)
    if not assembly_const and ac_lbl:
        m = re.search(r"Constituency\s*[:;\-\s]*(.+)$", ac_lbl["text"], re.IGNORECASE)
        if m:
            assembly_const = m.group(1).strip()

    part_x_min = 0.65 * w if hindi else 0.70 * w
    part_no = extract_right_of_label(boxes, r"Part\s*Number", 0.0, y_sec1_top, part_x_min, x_max=w)
    if not part_no:
        part_lbl = find_box(boxes, r"Part\s*Number", y_min=0.0, y_max=y_sec1_top, x_min=part_x_min, x_max=w)
        if part_lbl:
            part_no = part_lbl["text"]
    part_m = re.search(r"\d+", str(part_no))
    part_no = int(part_m.group(0)) if part_m else part_no

    y_ac_bottom = ac_lbl["y2"] if ac_lbl else 0.10 * h
    pc_boxes = [b for b in boxes if y_ac_bottom < b["cy"] < y_sec1_top]
    if hindi:
        pc_boxes = [b for b in boxes if "Parliamentary Constituency" in b["text"]]
    pc_text = join_boxes_reading_order(pc_boxes)
    pc_m = re.search(r"located\s*[:;\-\s]*(.+)$", pc_text, re.IGNORECASE)
    if pc_m:
        parliamentary_const = pc_m.group(1).strip()
    else:
        pc_m2 = re.search(r"[:;]\s*(.+)$", pc_text)
        parliamentary_const = pc_m2.group(1).strip() if pc_m2 else pc_text

    # 1. Details of Revision (Section 1)
    rev_x_max = 0.43 * w
    year_of_revision = extract_right_of_label(boxes, r"Year\s*of\s*Revision", y_sec1_start, y_sec2_top, 0.0, x_max=rev_x_max)
    qualifying_date = extract_right_of_label(boxes, r"Qualifying\s*Date", y_sec1_start, y_sec2_top, 0.0, x_max=rev_x_max)
    date_of_publication = extract_right_of_label(boxes, r"Date\s*of\s*Publication", y_sec1_start, y_sec2_top, 0.0, x_max=rev_x_max)

    type_rev_lbl = find_box(boxes, r"Type\s*of\s*revision", y_sec1_start, y_sec2_top, 0.0, 0.25 * w)
    pub_lbl = find_box(boxes, r"Date\s*of\s*Publication", y_sec1_start, y_sec2_top, 0.0, 0.25 * w)
    if type_rev_lbl:
        y_tr_top = type_rev_lbl["y1"] - 5
        y_tr_bot = pub_lbl["y1"] - 2 if pub_lbl else y_sec2_top
        tr_boxes = [
            b for b in boxes
            if type_rev_lbl["x2"] - 10 <= b["x1"] and b["cx"] <= rev_x_max
            and y_tr_top <= b["cy"] < y_tr_bot and b is not type_rev_lbl
        ]
        type_of_revision = re.sub(r"^[:;\-\.\s]+", "", join_boxes_reading_order(tr_boxes)).strip()
    else:
        type_of_revision = ""

    roll_lbl = find_box(boxes, r"Roll\s*Identification", y_sec1_start, y_sec2_top, 0.40 * w, w)
    y_roll_top = roll_lbl["y2"] if roll_lbl else y_sec1_start + 0.03 * h
    roll_boxes = [b for b in boxes if b["cx"] > 0.40 * w and y_roll_top < b["cy"] < y_sec2_top]
    roll_identification = join_boxes_reading_order(roll_boxes)

    # 2. Details of Part and Polling Area (Section 2)
    sec_list_lbl = find_box(boxes, r"sections\s*in\s*the\s*part", y_sec2_start, y_sec3_top, 0.0, 0.42 * w)
    y_sec_list_top = sec_list_lbl["y2"] if sec_list_lbl else y_sec2_start + 0.02 * h
    sec_list_boxes = [b for b in boxes if b["cx"] < 0.40 * w and y_sec_list_top < b["cy"] < y_sec3_top]
    sections_in_part = join_boxes_as_lines(sec_list_boxes)

    area_x_min = 0.38 * w
    main_town = extract_right_of_label(boxes, r"Main\s*Town", y_sec2_start, y_sec3_start, area_x_min)
    post_office = extract_right_of_label(boxes, r"Post\s*[O0]ffice", y_sec2_start, y_sec3_start, area_x_min)
    police_station = extract_right_of_label(boxes, r"Police\s*Station", y_sec2_start, y_sec3_start, area_x_min)
    tehsil = extract_right_of_label(boxes, r"Tehsil", y_sec2_start, y_sec3_start, area_x_min)
    subdivision = extract_right_of_label(boxes, r"Subdivision", y_sec2_start, y_sec3_start, area_x_min)
    district = extract_right_of_label(boxes, r"District", y_sec2_start, y_sec3_start, area_x_min)
    pin_code = extract_right_of_label(boxes, r"Pin\s*code", y_sec2_start, y_sec3_start, area_x_min)
    pin_digits = re.search(r"\d{5,6}", pin_code.replace(" ", ""))
    if pin_digits:
        pin_code = pin_digits.group(0)

    # 3. Polling Station Details (Section 3)
    ps_name_lbl = find_box(boxes, r"Name\s*of\s*Polling", y_sec3_start, y_sec4_start, 0.0, 0.45 * w)
    ps_addr_lbl = find_box(boxes, r"Address\s*of\s*Polling", y_sec3_start, y_sec4_start, 0.0, 0.45 * w)

    y_ps_name_top = ps_name_lbl["y2"] if ps_name_lbl else y_sec3_start + 0.02 * h
    y_ps_addr_top = ps_addr_lbl["y1"] if ps_addr_lbl else y_sec3_start + 0.07 * h
    y_ps_addr_content_top = ps_addr_lbl["y2"] if ps_addr_lbl else y_ps_addr_top + 0.02 * h

    ps_name_boxes = [
        b for b in boxes
        if b["cx"] < 0.42 * w and y_ps_name_top < b["cy"] < y_ps_addr_top
    ]
    polling_station_name = join_boxes_reading_order(ps_name_boxes)

    ps_addr_boxes = [
        b for b in boxes
        if b["cx"] < 0.42 * w and y_ps_addr_content_top < b["cy"] < (sec4_box["y1"] if sec4_box else y_sec4_start)
    ]
    polling_station_address = join_boxes_reading_order(ps_addr_boxes)

    type_lbl = find_box(boxes, r"Type\s*of\s*Polling", y_sec3_start, y_sec4_start, 0.40 * w, 0.80 * w)
    aux_lbl = find_box(boxes, r"Auxiliary\s*Polling", y_sec3_start, y_sec4_start, 0.40 * w, 0.80 * w)

    y_aux_top = aux_lbl["y1"] if aux_lbl else y_sec3_start + 0.06 * h
    y_type_top = type_lbl["y1"] - 10 if type_lbl else y_sec3_start

    type_val_boxes = [
        b for b in boxes
        if b["cx"] > 0.78 * w and y_type_top <= b["cy"] < y_aux_top
    ]
    polling_station_type = join_boxes_reading_order(type_val_boxes)

    # Use grid-line cell extractor for Auxiliary Polling Stations + Section 4 numbers
    grid_aux, grid_sec4 = extract_sec3_sec4_from_grid(img_bgr, y_offset_px=0.0)

    aux_val_boxes = [
        b for b in boxes
        if b["cx"] > 0.78 * w and y_aux_top <= b["cy"] < (sec4_box["y1"] if sec4_box else y_sec4_start)
    ]
    aux_text = join_boxes_reading_order(aux_val_boxes)
    aux_val = parse_int_token(aux_text)
    if aux_val is None:
        aux_val = grid_aux
    aux_count = aux_val if aux_val is not None else ""

    # 4. Number of Electors (Section 4)
    header_keywords = [r"Starting", r"Ending", r"Serial\s*No", r"\bMale\b", r"\bFemale\b", r"Third\s*Gender", r"\bTotal\b"]
    header_boxes = [
        b for b in boxes
        if y_sec4_start < b["cy"] < y_sec4_start + 0.12 * h
        and any(re.search(pat, b["text"], re.IGNORECASE) for pat in header_keywords)
    ]
    header_bottom = max((b["y2"] for b in header_boxes), default=y_sec4_start + 0.05 * h)

    data_boxes = [
        b for b in boxes
        if header_bottom < b["cy"] < header_bottom + 0.075 * h
    ]
    data_boxes.sort(key=lambda b: b["cx"])

    numbers = []
    for b in data_boxes:
        toks = re.findall(r"\d+", b["text"])
        if toks:
            for num in toks:
                numbers.append((b["cx"], int(num)))
        elif b["text"].strip() in ("O", "o"):
            numbers.append((b["cx"], 0))

    if len(numbers) == 6:
        start_serial, end_serial, male, female, third_gender, total_electors = [n[1] for n in numbers]
    else:
        def col_cx(pat, fallback_x, x_lo=0.0, x_hi=w):
            hb = find_box(header_boxes, pat, x_min=x_lo, x_max=x_hi)
            return hb["cx"] if hb else fallback_x

        col_centers = [
            ("start", col_cx(r"Starting", 0.075 * w, 0.0, 0.15 * w)),
            ("end", col_cx(r"Ending", 0.180 * w, 0.10 * w, 0.28 * w)),
            ("male", col_cx(r"\bMale\b", 0.320 * w, 0.22 * w, 0.45 * w)),
            ("female", col_cx(r"\bFemale\b", 0.500 * w, 0.40 * w, 0.62 * w)),
            ("third", col_cx(r"Third", 0.695 * w, 0.58 * w, 0.82 * w)),
            ("total", col_cx(r"\bTotal\b", 0.885 * w, 0.78 * w, w)),
        ]
        mapped = {}
        for cx_val, num in numbers:
            best_key = min(col_centers, key=lambda item: abs(item[1] - cx_val))[0]
            mapped[best_key] = num

        keys_order = ["start", "end", "male", "female", "third", "total"]
        for i, k in enumerate(keys_order):
            if k not in mapped and grid_sec4[i] is not None:
                mapped[k] = grid_sec4[i]

        start_serial = mapped.get("start", "")
        end_serial = mapped.get("end", "")
        male = mapped.get("male", "")
        female = mapped.get("female", "")
        third_gender = mapped.get("third", "")
        total_electors = mapped.get("total", "")

    if aux_count in ("", None):
        aux_count = 0
    if start_serial in ("", None):
        start_serial = 1
    if third_gender in ("", None):
        third_gender = 0
    if total_electors in ("", None) and isinstance(male, int) and isinstance(female, int):
        total_electors = male + female + (third_gender or 0)
    if end_serial in ("", None) and total_electors:
        end_serial = total_electors

    return {
        "File Name": os.path.basename(pdf_path),
        "Assembly Constituency": assembly_const,
        "Part Number": part_no,
        "Parliamentary Constituency": parliamentary_const,
        "Year of Revision": year_of_revision,
        "Qualifying Date": qualifying_date,
        "Type of Revision": type_of_revision,
        "Date of Publication": date_of_publication,
        "Roll Identification": roll_identification,
        "Sections in the Part": sections_in_part,
        "Main Town or Village": main_town,
        "Post Office": post_office,
        "Police Station": police_station,
        "Tehsil": tehsil,
        "Subdivision": subdivision,
        "District": district,
        "Pin code": pin_code,
        "No. and Name of Polling Station": polling_station_name,
        "Address of Polling Station": polling_station_address,
        "Type of Polling Station": polling_station_type,
        "Number of Auxiliary Polling Stations": aux_count,
        "Starting Serial No.": start_serial,
        "Ending Serial No.": end_serial,
        "Male": male,
        "Female": female,
        "Third Gender": third_gender,
        "Total": total_electors,
        "Status": "OK",
    }


def natural_sort_key(path):
    """Sorts filenames like 1_..., 2_..., 10_... in numeric order."""
    name = os.path.basename(path)
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def save_to_excel(records, output_path):
    if not records:
        return output_path
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Page 1 Extracted Data"

    headers = list(records[0].keys())
    ws.append(headers)

    hdr_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F7FA", end_color="F2F7FA", fill_type="solid")
    data_font = Font(name="Segoe UI", size=10)
    border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    center_cols = {
        "Part Number",
        "Year of Revision",
        "Qualifying Date",
        "Date of Publication",
        "Pin code",
        "Type of Polling Station",
        "Number of Auxiliary Polling Stations",
        "Starting Serial No.",
        "Ending Serial No.",
        "Male",
        "Female",
        "Third Gender",
        "Total",
        "Status",
    }

    for row_idx, rec in enumerate(records, start=2):
        ws.append([rec.get(h, "") for h in headers])
        ws.row_dimensions[row_idx].height = 22
        row_fill = zebra_fill if row_idx % 2 == 0 else None
        for col_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = data_font
            c.border = border
            if row_fill:
                c.fill = row_fill
            horiz = "center" if h in center_cols else "left"
            c.alignment = Alignment(horizontal=horiz, vertical="center")

    if len(records) > 1:
        sum_row = len(records) + 2
        ws.row_dimensions[sum_row].height = 24
        sum_font = Font(name="Segoe UI", size=10, bold=True)
        sum_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

        ws.cell(row=sum_row, column=1, value="GRAND TOTAL").font = sum_font
        for col_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=sum_row, column=col_idx)
            c.font = sum_font
            c.fill = sum_fill
            c.border = border
            if h in ("Male", "Female", "Third Gender", "Total"):
                col_ltr = get_column_letter(col_idx)
                c.value = f"=SUM({col_ltr}2:{col_ltr}{len(records) + 1})"
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A2"

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 55)

    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        base, ext = os.path.splitext(output_path)
        alt_path = f"{base}_{time.strftime('%Y%m%d_%H%M%S')}{ext}"
        print(
            f"\n[Notice] '{os.path.basename(output_path)}' is open in Excel. Saving to: {os.path.basename(alt_path)}",
            flush=True,
        )
        wb.save(alt_path)
        return alt_path


def load_existing_records(excel_path):
    """Loads previously completed rows (Status == OK) for auto-resume / fast cell patching."""
    existing = {}
    alt_repaired = excel_path.replace(".xlsx", "_repaired.xlsx")
    if os.path.exists(alt_repaired):
        excel_path = alt_repaired
    if not os.path.exists(excel_path):
        return existing
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            return existing
        headers = [str(h) if h is not None else "" for h in rows[0]]
        required_cols = {"Assembly Constituency", "Part Number", "Roll Identification", "Sections in the Part"}
        if not required_cols.issubset(set(headers)):
            return existing
        for r in rows[1:]:
            if not r or r[0] in (None, "", "GRAND TOTAL"):
                continue
            rec = {headers[i]: (r[i] if r[i] is not None else "") for i in range(min(len(headers), len(r)))}
            if rec.get("Status") == "OK" and rec.get("File Name"):
                existing[rec["File Name"]] = rec
    except Exception:
        pass
    return existing


def main():
    args = [a for a in sys.argv[1:] if a not in ("--fresh", "--gpu")]
    fresh_mode = "--fresh" in sys.argv[1:]

    if "--gpu" in sys.argv[1:]:
        print(
            "[ERROR] --gpu is disabled in this CPU-only configuration. "
            "Your AMD Radeon 610M is not an NVIDIA CUDA GPU. Run without --gpu.",
            flush=True,
        )
        sys.exit(2)

    if args:
        target = args[0]
    else:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        page1_dir = os.path.join(script_dir, "Page1_Only")
        target = page1_dir if os.path.isdir(page1_dir) else "."

    if os.path.isdir(target):
        pdf_files = sorted(glob.glob(os.path.join(target, "*.pdf")), key=natural_sort_key)
        folder_name = os.path.basename(os.path.abspath(target))
        out_excel = os.path.join(target, f"{folder_name}_page1_extracted.xlsx")
    elif os.path.isfile(target):
        pdf_files = [target]
        base = os.path.splitext(target)[0]
        out_excel = f"{base}_page1.xlsx"
    else:
        print(f"[ERROR] Path not found: {target}")
        sys.exit(1)

    if not pdf_files:
        print(f"No PDF files found in: {target}")
        sys.exit(1)

    existing_map = {} if (fresh_mode or len(pdf_files) == 1) else load_existing_records(out_excel)
    get_rapid_ocr()

    start_time = time.time()
    records = []
    patched_count = 0
    full_ocr_files = [p for p in pdf_files if os.path.basename(p) not in existing_map]

    if existing_map:
        print(
            f"Loaded {len(existing_map)} existing row(s) from Excel. "
            f"Repairing any missing cells (Auxiliary Polling Stations / Starting Serial No.)...",
            flush=True,
        )

    # Pre-render pages in background threads for files needing full OCR
    # Conservative rendering concurrency for a 4-core laptop with 13.8 GB RAM.
    render_pool = ThreadPoolExecutor(max_workers=2)
    future_map = {}
    for p in full_ocr_files[:4]:
        future_map[p] = render_pool.submit(render_page1_image, p, 1350, 0.0, 0.92)
    next_prefetch_idx = 4

    processed_now = 0
    try:
        for idx, pdf_path in enumerate(pdf_files, start=1):
            fname = os.path.basename(pdf_path)

            # Fast path: row already exists in Excel -> only patch missing numeric cells (~0.02s/file)
            if fname in existing_map:
                rec = existing_map[fname]
                needs_patch = any(
                    rec.get(k) in ("", None)
                    for k in (
                        "Number of Auxiliary Polling Stations",
                        "Starting Serial No.",
                        "Ending Serial No.",
                        "Male",
                        "Female",
                        "Third Gender",
                        "Total",
                    )
                )
                if needs_patch:
                    rec = patch_missing_numeric_cells(pdf_path, rec)
                    patched_count += 1
                    if patched_count % 25 == 0 or idx == len(pdf_files):
                        print(f"  [Fast-Patch {idx}/{len(pdf_files)}] Patched {patched_count} rows...", flush=True)
                records.append(rec)
                continue

            # Prefetch upcoming PDF page in background thread
            if next_prefetch_idx < len(full_ocr_files):
                nxt_p = full_ocr_files[next_prefetch_idx]
                future_map[nxt_p] = render_pool.submit(render_page1_image, nxt_p, 1350, 0.0, 0.92)
                next_prefetch_idx += 1

            t0 = time.time()
            try:
                pre_rendered = future_map.pop(pdf_path).result() if pdf_path in future_map else None
                rec = parse_page1_data(pdf_path, pre_rendered=pre_rendered)
                records.append(rec)
            except Exception as e:
                print(f"  [ERROR] Failed on {fname}: {e}", flush=True)
                records.append({
                    "File Name": fname,
                    "Assembly Constituency": "",
                    "Part Number": "",
                    "Parliamentary Constituency": "",
                    "Year of Revision": "",
                    "Qualifying Date": "",
                    "Type of Revision": "",
                    "Date of Publication": "",
                    "Roll Identification": "",
                    "Sections in the Part": "",
                    "Main Town or Village": "",
                    "Post Office": "",
                    "Police Station": "",
                    "Tehsil": "",
                    "Subdivision": "",
                    "District": "",
                    "Pin code": "",
                    "No. and Name of Polling Station": "",
                    "Address of Polling Station": "",
                    "Type of Polling Station": "",
                    "Number of Auxiliary Polling Stations": "",
                    "Starting Serial No.": "",
                    "Ending Serial No.": "",
                    "Male": "",
                    "Female": "",
                    "Third Gender": "",
                    "Total": "",
                    "Status": f"ERROR: {e}",
                })

            processed_now += 1
            elapsed = time.time() - start_time
            avg = elapsed / processed_now
            eta = avg * max(0, len(full_ocr_files) - processed_now)
            print(
                f"[{idx}/{len(pdf_files)}] {fname} ({time.time() - t0:.2f}s | ETA: {eta:.0f}s)",
                flush=True,
            )

            if processed_now % 15 == 0:
                seen = {r.get("File Name") for r in records}
                merged = records + [v for k, v in existing_map.items() if k not in seen]
                save_to_excel(merged, out_excel)
                gc.collect()
    except KeyboardInterrupt:
        print("\n[PAUSED] Interrupted by user. Saving progress so far...", flush=True)
        render_pool.shutdown(wait=False)
        seen = {r.get("File Name") for r in records}
        merged = records + [v for k, v in existing_map.items() if k not in seen]
        save_to_excel(merged, out_excel)
        print(f"Saved {len(merged)} rows to {out_excel}. Run again later to resume.")
        sys.exit(0)

    render_pool.shutdown(wait=False)
    actual_out = save_to_excel(records, out_excel)
    total_time = time.time() - start_time
    if len(records) == 1:
        print("\n--- Extracted Page 1 Fields ---")
        for k, v in records[0].items():
            print(f"  {k}: {v}")
    print(f"\n[SUCCESS] Saved {len(records)} rows ({patched_count} patched) to: {actual_out}")
    print(f"Completed in {total_time:.1f} seconds.")


if __name__ == "__main__":
    main()
