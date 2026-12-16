#!/usr/bin/env python
"""
Improved Tesseract extractor for scanned ECI electoral-roll PDFs.

Changes from the earlier fixed-grid script:
- Detects actual voter-card borders (instead of splitting the whole page into 3x10).
- Removes page heading/footer from card crops automatically.
- Runs OCR on an enlarged/preprocessed card crop.
- Reads EPIC from a dedicated top-right crop with an alphanumeric whitelist.
- Reads serial number from a dedicated top-left crop.
- Parses labels line-by-line so the page heading "Assembly Constituency ... Name"
  cannot be mistaken for a voter's name.
- Preserves raw OCR text and flags uncertain/missing fields for review.
- Saves after each PDF and can resume.

Install:
  pip install pymupdf pytesseract pillow opencv-python numpy openpyxl

Example:
  python eci_tesseract_extractor_v2.py "D:\\eci_downloaded_pdfs\\Anakapalli\\26 - Chodavaram" --max-pdfs 1

Tesseract executable default:
  C:\\Program Files\\Tesseract-OCR\\tesseract.exe

  D:\\ACPC\\champawat\\55 - Champawat
"""

import argparse
import os
from concurrent.futures import ThreadPoolExecutor
import re
import sys
import time
from pathlib import Path

import cv2
import numpy as np
import pymupdf
import pytesseract
from PIL import Image
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

DEFAULT_TESSERACT = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
EPIC_RE = re.compile(r"(?<![A-Z0-9])[A-Z]{3}\s*\d{7}(?!\d)", re.I)
LABEL_RE = re.compile(
    r"^\s*(Name|Father'?s Name|Mother'?s Name|Husband'?s Name|"
    r"Relation(?:'s)? Name|Other'?s Name|House Number|Age|Gender|Photo)\s*[:：]?\s*(.*?)\s*$",
    re.I,
)
AGE_RE = re.compile(r"\bAge\s*[:：]?\s*(\d{1,3})\b", re.I)


def norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip(" \t:;|.-")


def render_page(page, dpi):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72), alpha=False)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def detect_cards(img):
    """Find card rectangles using their printed borders; return row-major boxes."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    # Suppress fine text while keeping the card frames.
    bw = cv2.threshold(gray, 190, 255, cv2.THRESH_BINARY_INV)[1]
    bw = cv2.morphologyEx(
        bw, cv2.MORPH_CLOSE,
        cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)), iterations=2
    )
    contours, _ = cv2.findContours(bw, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    H, W = gray.shape
    boxes = []
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w < W * 0.17 or h < H * 0.045:
            continue
        if w > W * 0.48 or h > H * 0.20:
            continue
        ratio = w / max(h, 1)
        if not 1.15 <= ratio <= 4.2:
            continue
        if w * h < W * H * 0.002:
            continue
        boxes.append((x, y, w, h))

    # Remove nested duplicates.
    boxes.sort(key=lambda b: b[2] * b[3], reverse=True)
    kept = []
    for box in boxes:
        x, y, w, h = box
        duplicate = False
        for kx, ky, kw, kh in kept:
            ix1, iy1 = max(x, kx), max(y, ky)
            ix2, iy2 = min(x + w, kx + kw), min(y + h, ky + kh)
            inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
            union = w * h + kw * kh - inter
            if union and inter / union > 0.45:
                duplicate = True
                break
        if not duplicate:
            kept.append(box)

    # Cluster by vertical center into rows, then left-to-right.
    kept.sort(key=lambda b: (b[1] + b[3] / 2, b[0]))
    rows = []
    for box in kept:
        cy = box[1] + box[3] / 2
        placed = False
        for row in rows:
            row_cy = np.mean([b[1] + b[3] / 2 for b in row])
            if abs(cy - row_cy) < H * 0.025:
                row.append(box)
                placed = True
                break
        if not placed:
            rows.append([box])
    result = []
    for row in rows:
        row.sort(key=lambda b: b[0])
        result.extend(row)
    return result


def pil_upscale(gray, factor=2):
    h, w = gray.shape
    return cv2.resize(gray, (w * factor, h * factor), interpolation=cv2.INTER_CUBIC)


def preprocess_card(crop):
    gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    gray = cv2.copyMakeBorder(gray, 12, 12, 12, 12, cv2.BORDER_CONSTANT, value=255)
    enlarged = pil_upscale(gray, 2)
    # Mild contrast enhancement; keep anti-aliased character strokes.
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    return clahe.apply(enlarged)


def ocr_text(img, lang, psm, extra=""):
    config = f"--oem 1 --psm {psm} {extra}".strip()
    return pytesseract.image_to_string(Image.fromarray(img), lang=lang, config=config)


def ocr_epic(card, lang):
    """EPIC is printed in the upper-right area of the voter card."""
    h, w = card.shape[:2]
    roi = card[0:int(h * 0.27), int(w * 0.66):w]
    gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
    gray = cv2.copyMakeBorder(gray, 8, 8, 8, 8, cv2.BORDER_CONSTANT, value=255)
    gray = cv2.resize(gray, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC)
    variants = [
        cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1],
        cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                             cv2.THRESH_BINARY, 31, 11),
    ]
    for variant in variants:
        raw = ocr_text(variant, lang, 7, "-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789")
        match = EPIC_RE.search(raw.upper().replace(" ", ""))
        if match:
            return match.group()
    return ""


def ocr_serial(card, lang):
    h, w = card.shape[:2]
    roi = card[0:int(h * 0.25), 0:int(w * 0.30)]
    gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
    gray = cv2.copyMakeBorder(gray, 8, 8, 8, 8, cv2.BORDER_CONSTANT, value=255)
    gray = cv2.resize(gray, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    bw = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
    raw = ocr_text(bw, lang, 7, "-c tessedit_char_whitelist=0123456789")
    m = re.search(r"\b(\d{1,4})\b", raw)
    return int(m.group(1)) if m else None


def parse_fields(raw):
    lines = [norm(x) for x in raw.replace("\x0c", "\n").splitlines()]
    lines = [x for x in lines if x]
    data = {"name": "", "relation_type": "", "relation_person": "",
            "age": "", "gender": ""}
    # Match explicit label at the start of a line only. Join wrapped values until next label.
    current = None
    values = {}
    for line in lines:
        m = LABEL_RE.match(line)
        if m:
            label = re.sub(r"\s+", " ", m.group(1).lower())
            value = norm(m.group(2))
            if label.startswith("name") and not label.startswith(("father", "mother", "husband", "other")):
                current = "name"
            elif label.startswith("father"):
                current = "father"
            elif label.startswith("mother"):
                current = "mother"
            elif label.startswith("husband"):
                current = "husband"
            elif label.startswith(("relation", "other")):
                current = "other"
            elif label == "age":
                current = "age"
            elif label == "gender":
                current = "gender"
            else:
                current = None
            if current:
                values[current] = value
        elif current and not re.match(r"^(Photo|Available)\b", line, re.I):
            values[current] = norm(values.get(current, "") + " " + line)

    data["name"] = values.get("name", "")
    for typ in ("father", "mother", "husband", "other"):
        if values.get(typ):
            data["relation_type"] = typ.title() if typ != "other" else "Other"
            data["relation_person"] = values[typ]
            break
    age = re.search(r"\d{1,3}", values.get("age", ""))
    if age and 15 <= int(age.group()) <= 110:
        data["age"] = age.group()
    g = values.get("gender", "").lower()
    if g.startswith("m"):
        data["gender"] = "Male"
    elif g.startswith("f"):
        data["gender"] = "Female"
    elif g.startswith(("o", "t")):
        data["gender"] = "Other"
    return data


def workbook(path, fresh=False):
    if path.exists() and not fresh:
        wb = load_workbook(path)
        ws = wb["Voters"]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Voters"
        ws.append(["PDF Path", "PDF Name", "PDF Page", "Card Position",
                   "Detected Serial", "Name", "Relation Type", "Relation Person",
                   "Age", "Gender", "EPIC", "Review Status", "Raw OCR Text"])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="244062")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    done = {str(r[0]).lower() for r in ws.iter_rows(
        min_row=2, min_col=1, max_col=1, values_only=True) if r[0]}
    return wb, ws, done


def read_card(img, box, lang):
    x, y, w, h = box
    px, py = max(2, int(w * 0.008)), max(2, int(h * 0.012))
    card = img[y+py:y+h-py, x+px:x+w-px]
    raw = ocr_text(preprocess_card(card), lang, 6)
    return raw, ocr_epic(card, lang), ocr_serial(card, lang)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input_folder")
    ap.add_argument("--output", default=r"D:\OCR_OUTPUT\Tesseract_Voters_v2.xlsx")
    ap.add_argument("--tesseract", default=DEFAULT_TESSERACT)
    ap.add_argument("--dpi", type=int, default=240)
    ap.add_argument("--lang", default="eng")
    ap.add_argument("--workers", type=int, default=min(3, os.cpu_count() or 1))
    ap.add_argument("--max-pdfs", type=int, default=0)
    ap.add_argument("--fresh", action="store_true")
    args = ap.parse_args()
    if args.workers < 1:
        ap.error("--workers must be positive")
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")

    root, out = Path(args.input_folder), Path(args.output)
    if not root.exists():
        sys.exit(f"Input folder not found: {root}")
    pytesseract.pytesseract.tesseract_cmd = args.tesseract
    try:
        print("Tesseract:", pytesseract.get_tesseract_version())
    except Exception as e:
        sys.exit(f"Cannot find Tesseract at {args.tesseract}: {e}")

    out.parent.mkdir(parents=True, exist_ok=True)
    if args.fresh and out.exists():
        out.unlink()
    wb, ws, done = workbook(out)

    pdfs = [p for p in sorted(root.rglob("*.pdf")) if str(p).lower() not in done]
    if args.max_pdfs:
        pdfs = pdfs[:args.max_pdfs]
    print(f"PDFs: {len(pdfs)} | DPI: {args.dpi} | card-border detection enabled")

    started = time.time()
    print("Voter cards start on PDF page 3. For cover pages use extract_page1_Ryzen7520U_CPU.py.")
    if any("-HIN-" in p.name.upper() for p in pdfs):
        print("WARNING: Hindi PDFs detected. The voter field parser expects English labels.", flush=True)
    for i, pdf in enumerate(pdfs, 1):
        print(f"\n[{i}/{len(pdfs)}] {pdf.name}", flush=True)
        t0 = time.time()
        try:
            doc = pymupdf.open(pdf)
            added = 0
            for page_index in range(2, max(2, len(doc) - 1)):
                page = doc.load_page(page_index)
                img = render_page(page, args.dpi)
                boxes = detect_cards(img)
                if not boxes:
                    print(f"  Page {page_index+1}: no card borders detected; skipped", flush=True)
                    continue
                if len(boxes) not in (30,):
                    print(f"  WARNING page {page_index+1}: detected {len(boxes)} card borders (expected 30)", flush=True)

                print(f"  Page {page_index+1}/{len(doc)}: reading {len(boxes)} cards with {args.workers} workers", flush=True)
                with ThreadPoolExecutor(max_workers=args.workers) as pool:
                    jobs = [pool.submit(read_card, img, box, args.lang) for box in boxes]
                    results = []
                    for job in jobs:
                        results.append(job.result())
                        if len(results) % 5 == 0:
                            print(f"    {len(results)}/{len(boxes)} cards", flush=True)
                for card_idx, (raw, epic, serial) in enumerate(results, 1):
                    fields = parse_fields(raw)

                    missing = [k for k, v in [
                        ("Serial", serial), ("Name", fields["name"]), ("Age", fields["age"]),
                        ("Gender", fields["gender"]), ("EPIC", epic)
                    ] if not v]
                    status = "OK" if not missing else "CHECK: " + ", ".join(missing)
                    pos = f"Card{card_idx:02d}"
                    ws.append([str(pdf), pdf.name, page_index+1, pos, serial or "",
                               fields["name"], fields["relation_type"], fields["relation_person"],
                               fields["age"], fields["gender"], epic, status, norm(raw)])
                    added += 1

                print(f"  Page {page_index+1}/{len(doc)}: {len(boxes)} cards | rows {added}", flush=True)
            doc.close()
            wb.save(out)
            print(f"  Saved {added} card rows in {(time.time()-t0)/60:.2f} min", flush=True)
        except Exception as e:
            wb.save(out)
            print(f"  PDF ERROR: {type(e).__name__}: {e}", flush=True)

    wb.save(out)
    print(f"\nFinished. Elapsed: {(time.time()-started)/60:.2f} min")
    print(f"Excel: {out}")


if __name__ == "__main__":
    main()
