#!/usr/bin/env python
"""
Offline OCR extractor for scanned ECI electoral-roll PDFs.
Extracts one row per voter card into Excel. It does NOT contact ECI or upload files.

Requirements:
    pip install pymupdf opencv-python numpy pandas openpyxl rapidocr-onnxruntime

Example:
    python extract_voter_details.py "<PDF_OR_FOLDER_PATH>"
    python extract_voter_details.py "<PDF_PATH>"

By default, the first 2 PDF pages and the final PDF page are skipped.
Only pages between them are checked for voter-card rectangles.
Each detected voter card becomes one Excel row, including serial number, name,
relation type/person, age, gender and EPIC voter ID.

Review the Excel output: OCR is not guaranteed to read every value correctly.
"""

from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path
from typing import Any

import cv2
import fitz
import numpy as np
import pandas as pd
from rapidocr_onnxruntime import RapidOCR

cv2.setNumThreads(2)

EPIC_RE = re.compile(r"\b[A-Z]{3}\s*\d{7}\b", re.I)


def normalise_text(value: str) -> str:
    value = (value or "").replace("\r", "\n")
    value = re.sub(r"[ \t]+", " ", value)
    value = re.sub(r"\n+", "\n", value)
    return value.strip()


def render_page(page: fitz.Page, dpi: int) -> np.ndarray:
    pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def detect_voter_cards(img: np.ndarray) -> list[tuple[int, int, int, int]]:
    """Find card rectangles by their printed borders."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    # Remove text noise and retain the heavier card border lines.
    bw = cv2.threshold(gray, 185, 255, cv2.THRESH_BINARY_INV)[1]
    bw = cv2.morphologyEx(
        bw, cv2.MORPH_CLOSE,
        cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)), iterations=2
    )
    contours, _ = cv2.findContours(bw, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    h, w = gray.shape
    found = []
    for contour in contours:
        x, y, cw, ch = cv2.boundingRect(contour)
        if cw < int(w * 0.12) or ch < int(h * 0.045):
            continue
        if cw > int(w * 0.48) or ch > int(h * 0.25):
            continue
        if cw * ch < int(w * h * 0.002):
            continue
        ratio = cw / max(ch, 1)
        if not 1.0 <= ratio <= 4.5:
            continue
        found.append((x, y, cw, ch))

    # Suppress nested/overlapping detections, keeping the larger card boundary.
    found.sort(key=lambda b: b[2] * b[3], reverse=True)
    kept: list[tuple[int, int, int, int]] = []
    for box in found:
        x, y, cw, ch = box
        duplicate = False
        for kx, ky, kw, kh in kept:
            ix1, iy1 = max(x, kx), max(y, ky)
            ix2, iy2 = min(x + cw, kx + kw), min(y + ch, ky + kh)
            inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
            union = cw * ch + kw * kh - inter
            if union and inter / union > 0.45:
                duplicate = True
                break
        if not duplicate:
            kept.append(box)

    # Reading order: top-to-bottom rows, then left-to-right.
    kept.sort(key=lambda b: (round(b[1] / max(1, int(h * 0.035))), b[0]))
    return kept


def rapid_lines(engine: RapidOCR, crop: np.ndarray) -> list[dict[str, Any]]:
    result, _ = engine(crop)
    lines = []
    if not result:
        return lines
    for item in result:
        # RapidOCR: [quad, text, confidence]
        if len(item) < 3:
            continue
        quad, text, confidence = item[0], str(item[1]), float(item[2])
        pts = np.asarray(quad, dtype=float)
        lines.append({
            "text": text.strip(),
            "confidence": confidence,
            "x": float(pts[:, 0].min()),
            "y": float(pts[:, 1].min()),
            "height": float(pts[:, 1].max() - pts[:, 1].min()),
        })
    return sorted(lines, key=lambda v: (v["y"], v["x"]))


def clean_value(text: str) -> str | None:
    text = re.sub(r"\s+", " ", text or "").strip(" :;|.-")
    return text or None



def ocr_crop_text(engine: RapidOCR, crop: np.ndarray, scale: float = 2.0) -> str:
    """OCR a focused region after enlargement and light contrast enhancement."""
    if crop.size == 0:
        return ""
    enlarged = cv2.resize(crop, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    gray = cv2.cvtColor(enlarged, cv2.COLOR_BGR2GRAY) if len(enlarged.shape) == 3 else enlarged
    # Keep thin printed characters visible; avoid aggressive thresholding.
    gray = cv2.convertScaleAbs(gray, alpha=1.25, beta=8)
    result, _ = engine(cv2.cvtColor(gray, cv2.COLOR_GRAY2BGR))
    if not result:
        return ""
    return " ".join(str(item[1]).strip() for item in result if len(item) >= 2).strip()


def extract_serial_from_roi(engine: RapidOCR, card: np.ndarray, full_lines: list[dict[str, Any]]) -> int | None:
    """
    Serial number is printed in the small bordered box at the card's upper-left.
    OCR that area separately; use full-card OCR as a fallback.
    """
    h, w = card.shape[:2]
    roi = card[int(h * 0.025):int(h * 0.30), int(w * 0.015):int(w * 0.43)]
    roi_text = ocr_crop_text(engine, roi, 2.5)
    candidates = re.findall(r"(?<!\d)(\d{1,4})(?!\d)", roi_text)
    if candidates:
        # The serial is usually the only short number in this dedicated box.
        values = [int(v) for v in candidates if 1 <= int(v) <= 9999]
        if values:
            return values[0]

    for line in full_lines:
        if line["y"] <= h * 0.32:
            m = re.fullmatch(r"\s*(\d{1,4})\s*", line["text"])
            if m:
                return int(m.group(1))
    return None


def extract_epic_from_roi(engine: RapidOCR, card: np.ndarray, full_text: str) -> str | None:
    """Read the EPIC number from the top-right header area separately."""
    h, w = card.shape[:2]
    roi = card[int(h * 0.015):int(h * 0.27), int(w * 0.48):int(w * 0.995)]
    roi_text = ocr_crop_text(engine, roi, 2.5).upper()
    for candidate in EPIC_RE.findall(roi_text):
        candidate = re.sub(r"\s+", "", candidate)
        if len(candidate) == 10:
            return candidate
    for candidate in EPIC_RE.findall(full_text.upper()):
        candidate = re.sub(r"\s+", "", candidate)
        if len(candidate) == 10:
            return candidate
    return None


def parse_card(
    lines: list[dict[str, Any]], card_h: int,
    serial_override: int | None = None, epic_override: str | None = None
) -> dict[str, Any]:
    text = normalise_text("\n".join(x["text"] for x in lines))
    upper = text.upper()

    # EPIC ID is normally printed at the top-right of each voter card.
    epic_matches = EPIC_RE.findall(upper)
    epic = epic_override or (re.sub(r"\s+", "", epic_matches[0]) if epic_matches else None)

    # Prefer a dedicated top-left serial-box OCR pass.
    serial = serial_override
    if serial is None:
        for line in lines:
            if line["y"] > card_h * 0.32:
                continue
            candidate = re.fullmatch(r"\s*(\d{1,4})\s*", line["text"])
            if candidate:
                serial = int(candidate.group(1))
                break

    # Label-based parsing. Keep text after a label only until the next label.
    labels = r"(?:Name|Father'?s Name|Mother'?s Name|Husband'?s Name|Age|Gender|House Number|Photo)"
    name = None
    m = re.search(r"(?im)^\s*Name\s*[:：]?\s*(.+?)\s*$", text)
    if m:
        name = clean_value(re.split(labels, m.group(1), flags=re.I)[0])

    relative_type, relative_name = None, None
    m = re.search(
        r"(?im)^\s*(Father'?s|Mother'?s|Husband'?s)\s*Name\s*[:：]?\s*(.+?)\s*$",
        text
    )
    if m:
        rel_label = m.group(1).lower()
        relative_type = "Father" if rel_label.startswith("father") else (
            "Mother" if rel_label.startswith("mother") else "Husband"
        )
        relative_name = clean_value(re.split(labels, m.group(2), flags=re.I)[0])

    age = None
    m = re.search(r"\bAge\b\s*[:：]?\s*(\d{1,3})", text, re.I)
    if m:
        n = int(m.group(1))
        if 15 <= n <= 110:
            age = n

    gender = None
    # Prefer the token immediately following the Gender label.
    m = re.search(r"\bGender\b\s*[:：]?\s*([A-Za-z]+)", text, re.I)
    token = m.group(1).lower() if m else ""
    if token.startswith("f"):
        gender = "Female"
    elif token.startswith("m"):
        gender = "Male"
    elif token.startswith(("o", "t")):
        gender = "Other"
    elif re.search(r"\bFemale\b", text, re.I):
        gender = "Female"
    elif re.search(r"\bMale\b", text, re.I):
        gender = "Male"
    elif re.search(r"\bOther\b|Third\s+Gender", text, re.I):
        gender = "Other"

    # Flag records that need a human check rather than silently inventing values.
    missing = []
    for field, value in [
        ("Serial", serial), ("Name", name), ("Age", age),
        ("Gender", gender), ("EPIC", epic), ("Relation person", relative_name)
    ]:
        if value is None:
            missing.append(field)

    return {
        "Serial No.": serial,
        "Name": name,
        "Relation Type": relative_type,
        "Relation Person": relative_name,
        "Age": age,
        "Gender": gender,
        "Voter ID (EPIC)": epic,
        "OCR Check": "REVIEW: " + ", ".join(missing) if missing else "OK",
        "Raw OCR Text": text,
    }


def process_pdf(
    pdf_path: Path, engine: RapidOCR, dpi: int, max_pages: int,
    skip_first_pages: int = 2, skip_last_pages: int = 1
) -> list[dict[str, Any]]:
    rows = []
    doc = fitz.open(pdf_path)
    # User requested: ignore the first two pages and the final page.
    first_page = min(len(doc), max(0, skip_first_pages))
    last_page_exclusive = max(first_page, len(doc) - max(0, skip_last_pages))
    eligible_indices = list(range(first_page, last_page_exclusive))
    if max_pages:
        eligible_indices = eligible_indices[:max_pages]

    total_pages = len(eligible_indices)
    for page_number, page_index in enumerate(eligible_indices, start=1):
        page = doc[page_index]
        img = render_page(page, dpi)
        boxes = detect_voter_cards(img)

        # Only consider pages that actually contain voter cards.
        if len(boxes) < 3:
            continue

        for card_index, (x, y, w, h) in enumerate(boxes, start=1):
            pad_x = max(2, int(w * 0.012))
            pad_y = max(2, int(h * 0.012))
            crop = img[max(0, y + pad_y):min(img.shape[0], y + h - pad_y),
                       max(0, x + pad_x):min(img.shape[1], x + w - pad_x)]
            # Upscale the whole voter card for better small-text recognition.
            enlarged = cv2.resize(crop, None, fx=1.6, fy=1.6, interpolation=cv2.INTER_CUBIC)
            lines = rapid_lines(engine, enlarged)
            # Serial and EPIC are in fixed header regions; OCR them independently.
            serial_value = extract_serial_from_roi(engine, crop, lines)
            card_text = normalise_text("\n".join(x["text"] for x in lines))
            epic_value = extract_epic_from_roi(engine, crop, card_text)
            parsed = parse_card(
                lines, enlarged.shape[0],
                serial_override=serial_value,
                epic_override=epic_value
            )
            parsed.update({
                "PDF File": pdf_path.name,
                "PDF Page": page_index + 1,
                "Card Index on Page": card_index,
            })
            rows.append(parsed)
        print(f"  PDF page {page_index + 1}/{len(doc)}: {len(boxes)} cards", flush=True)
    doc.close()
    return rows


def main() -> int:
    ap = argparse.ArgumentParser(description="Extract voter-card details from scanned electoral-roll PDFs.")
    ap.add_argument("input", help="PDF file or folder containing PDFs")
    ap.add_argument("--output", default="", help="Excel output path (default: beside input)")
    ap.add_argument("--dpi", type=int, default=220, help="PDF render DPI (default: 220)")
    ap.add_argument("--max-pages", type=int, default=0, help="Test limit on eligible voter pages; 0 means all eligible pages")
    ap.add_argument("--skip-first-pages", type=int, default=2, help="Skip this many pages at the start of every PDF (default: 2)")
    ap.add_argument("--skip-last-pages", type=int, default=1, help="Skip this many pages at the end of every PDF (default: 1)")
    ap.add_argument("--fresh", action="store_true", help="Start a new workbook instead of resuming")
    args = ap.parse_args()

    source = Path(args.input)
    if source.is_file() and source.suffix.lower() == ".pdf":
        pdfs = [source]
        default_out = source.with_name(source.stem + "_voter_details.xlsx")
    elif source.is_dir():
        pdfs = sorted(source.glob("*.pdf"))
        default_out = source / (source.name.replace(" ", "_") + "_voter_details.xlsx")
    else:
        print(f"Input PDF/folder not found: {source}", file=sys.stderr)
        return 2

    if not pdfs:
        print(f"No PDF files found in: {source}", file=sys.stderr)
        return 2

    out_path = Path(args.output) if args.output else default_out
    out_path.parent.mkdir(parents=True, exist_ok=True)

    existing: dict[tuple[str, int, int], dict[str, Any]] = {}
    if out_path.exists() and not args.fresh:
        try:
            old = pd.read_excel(out_path, sheet_name="Voters")
            for _, row in old.iterrows():
                key = (str(row.get("PDF File", "")), int(row.get("PDF Page", 0)), int(row.get("Card Index on Page", 0)))
                existing[key] = row.to_dict()
            print(f"Resume: loaded {len(existing)} existing voter-card rows.")
        except Exception as exc:
            print(f"Could not resume workbook ({exc}); starting a new one.")

    print(
        f"Input PDFs: {len(pdfs)} | DPI: {args.dpi} | "
        f"Skipping first {args.skip_first_pages} page(s) and last {args.skip_last_pages} page(s)"
    )
    print("Loading RapidOCR ONNX engine (CPU)...")
    engine = RapidOCR()
    started = time.time()

    for pdf_no, pdf in enumerate(pdfs, start=1):
        print(f"\n[{pdf_no}/{len(pdfs)}] {pdf.name}")
        try:
            rows = process_pdf(
                pdf, engine, args.dpi, args.max_pages,
                args.skip_first_pages, args.skip_last_pages
            )
            for row in rows:
                key = (row["PDF File"], row["PDF Page"], row["Card Index on Page"])
                existing[key] = row
            frame = pd.DataFrame(existing.values())
            if not frame.empty:
                frame = frame.sort_values(
                    ["PDF File", "PDF Page", "Card Index on Page"],
                    kind="stable"
                )
            with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
                frame.to_excel(writer, index=False, sheet_name="Voters")
                summary = pd.DataFrame([{
                    "PDFs found": len(pdfs),
                    "PDFs processed through": pdf_no,
                    "Voter cards extracted": len(frame),
                    "Rows needing review": int(frame["OCR Check"].astype(str).str.startswith("REVIEW").sum()) if not frame.empty else 0,
                    "Elapsed seconds": round(time.time() - started, 1),
                }])
                summary.to_excel(writer, index=False, sheet_name="Summary")
            print(f"  Saved {len(frame)} voter rows -> {out_path}")
        except Exception as exc:
            print(f"  ERROR processing {pdf.name}: {type(exc).__name__}: {exc}", file=sys.stderr)
            # Preserve successful PDFs already processed.
            continue

    print(f"\nFinished in {time.time() - started:.1f} seconds.")
    print(f"Excel: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
