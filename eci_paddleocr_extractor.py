"""
PaddleOCR 3.x test extractor for scanned ECI electoral-roll PDFs.

Designed for the user's Windows/Python 3.12 CPU setup.
- Loads PaddleOCR once and reuses it for all cards.
- Skips the first two pages and final page.
- Assumes 3 columns x 10 rows (30 cards/page).
- Writes one row per card, including raw OCR text and review status.
- Saves after each PDF and skips already completed PDFs on restart.

IMPORTANT: This is a layout-specific TEST. Verify card boundaries and extracted
fields on a few pages before running a large folder.
"""

import argparse
import re
import sys
import time
from pathlib import Path

import fitz
import numpy as np
from paddleocr import PaddleOCR
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

EPIC_RE = re.compile(r"\b[A-Z]{3}\d{7}\b", re.I)
AGE_RE = re.compile(r"\bAge\s*[:\-]?\s*(\d{1,3})\b", re.I)
GENDER_RE = re.compile(r"\b(Male|Female|Other)\b", re.I)


def clean(value):
    return re.sub(r"\s+", " ", value or "").strip(" :-\t")


def extract_field(text, labels):
    labels_re = "|".join(labels)
    pattern = re.compile(
        rf"(?:{labels_re})\s*[:\-]?\s*(.*?)"
        r"(?=\s*(?:Father'?s Name|Mother'?s Name|Husband'?s Name|"
        r"Relation'?s Name|Name|House Number|Age|Gender|EPIC|$))",
        re.I | re.S,
    )
    match = pattern.search(text)
    return clean(match.group(1)) if match else ""


def parse_card(text, expected_serial):
    text = re.sub(r"[ \t]+", " ", (text or "").replace("\x0c", "\n"))
    epics = EPIC_RE.findall(text.upper())
    age = AGE_RE.search(text)
    gender = GENDER_RE.search(text)
    name = extract_field(text, [r"Name"])

    relation_type, relation_person = "", ""
    for kind, labels in [
        ("Father", [r"Father'?s Name", r"Fathers Name"]),
        ("Mother", [r"Mother'?s Name", r"Mothers Name"]),
        ("Husband", [r"Husband'?s Name", r"Husbands Name"]),
        ("Other", [r"Relation'?s Name", r"Other'?s Name"]),
    ]:
        value = extract_field(text, labels)
        if value:
            relation_type, relation_person = kind, value
            break

    if not relation_type:
        match = re.search(
            r"Relation\s*Type\s*[:\-]?\s*(Father|Mother|Husband|Other)",
            text, re.I
        )
        if match:
            relation_type = match.group(1).title()
            relation_person = extract_field(
                text, [r"Relation'?s Name", r"Relation Name"]
            )

    # Do not trust the expected position as a detected serial number.
    # Keep it as a reference only; the actual serial is left blank unless OCR
    # sees a standalone leading serial.
    serial = ""
    first_lines = [clean(x) for x in text.splitlines() if clean(x)]
    if first_lines and re.fullmatch(r"\d{1,4}", first_lines[0]):
        serial = first_lines[0]

    status = "OK" if name and epics and age and gender and serial else "CHECK"
    return {
        "serial": serial,
        "expected_serial": str(expected_serial),
        "name": name,
        "relation_type": relation_type,
        "relation_person": relation_person,
        "age": age.group(1) if age else "",
        "gender": gender.group(1).title() if gender else "",
        "epic": epics[-1] if epics else "",
        "status": status,
        "raw": clean(text),
    }


def result_to_text(prediction):
    """Extract recognized text from PaddleOCR 3.x prediction result."""
    if prediction is None:
        return ""

    # PaddleOCR 3.x result objects expose a JSON property.
    data = getattr(prediction, "json", None)
    if callable(data):
        data = data()
    if data is None and isinstance(prediction, dict):
        data = prediction

    if isinstance(data, dict):
        payload = data.get("res", data)
        texts = payload.get("rec_texts", [])
        return "\n".join(str(t) for t in texts if t)

    # Fallback for result objects that can be converted to dictionaries.
    try:
        data = prediction.to_dict()
        payload = data.get("res", data)
        return "\n".join(str(t) for t in payload.get("rec_texts", []) if t)
    except Exception:
        return str(prediction)


def make_workbook(path):
    if path.exists():
        wb = load_workbook(path)
        ws = wb["Voters"]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Voters"
        ws.append([
            "PDF Path", "PDF Name", "PDF Page", "Card Position",
            "Expected Serial (position only)", "Detected Serial",
            "Name", "Relation Type", "Relation Person", "Age",
            "Gender", "EPIC", "Review Status", "Raw OCR Text",
        ])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="244062")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    completed = {
        str(row[0]).lower()
        for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True)
        if row[0]
    }
    return wb, ws, completed


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input_folder")
    parser.add_argument("--output", default=r"D:\OCR_OUTPUT\PaddleOCR_Voters.xlsx")
    parser.add_argument("--dpi", type=int, default=220)
    parser.add_argument("--max-pdfs", type=int, default=1)
    parser.add_argument("--fresh", action="store_true")
    parser.add_argument("--device", default="cpu", choices=["cpu", "gpu:0"])
    args = parser.parse_args()

    root = Path(args.input_folder)
    output = Path(args.output)
    if not root.exists():
        sys.exit(f"Input folder not found: {root}")

    if args.fresh and output.exists():
        output.unlink()
    output.parent.mkdir(parents=True, exist_ok=True)

    print("Loading PaddleOCR model once. First startup may take a little while...")
    started_load = time.time()
    try:
        ocr = PaddleOCR(
            lang="en",
            device=args.device,
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
        )
    except Exception as exc:
        sys.exit(
            "Could not initialize PaddleOCR 3.x.\n"
            "Check that this environment has PaddlePaddle and PaddleOCR 3.x installed.\n"
            f"Details: {exc}"
        )
    print(f"Model ready in {time.time() - started_load:.1f} seconds.")

    wb, ws, completed = make_workbook(output)
    pdfs = [
        p for p in sorted(root.rglob("*.pdf"))
        if str(p).lower() not in completed
    ]
    if args.max_pdfs > 0:
        pdfs = pdfs[:args.max_pdfs]

    print(f"PDFs in this run: {len(pdfs)}")
    print("Skipping first 2 pages and final page.")
    print("Assumed layout: 3 columns x 10 rows.")
    run_started = time.time()
    total_cards = 0

    for pdf_num, pdf_path in enumerate(pdfs, 1):
        print(f"\n[{pdf_num}/{len(pdfs)}] {pdf_path}", flush=True)
        pdf_started = time.time()
        doc = None
        try:
            doc = fitz.open(pdf_path)
            page_count = len(doc)
            pdf_cards = 0

            for page_index in range(2, max(2, page_count - 1)):
                page = doc.load_page(page_index)
                pix = page.get_pixmap(dpi=args.dpi, alpha=False)
                page_image = np.frombuffer(
                    pix.samples, dtype=np.uint8
                ).reshape(pix.height, pix.width, 3)

                height, width = page_image.shape[:2]
                for row in range(10):
                    for col in range(3):
                        x0, x1 = int(col * width / 3), int((col + 1) * width / 3)
                        y0, y1 = int(row * height / 10), int((row + 1) * height / 10)
                        pad_x = max(2, int((x1 - x0) * 0.012))
                        pad_y = max(2, int((y1 - y0) * 0.012))
                        crop = page_image[
                            y0 + pad_y:y1 - pad_y,
                            x0 + pad_x:x1 - pad_x,
                        ]

                        position = f"R{row + 1}C{col + 1}"
                        expected = row * 3 + col + 1
                        try:
                            predictions = ocr.predict(crop)
                            pieces = []
                            if predictions:
                                for prediction in predictions:
                                    recognized = result_to_text(prediction)
                                    if recognized:
                                        pieces.append(recognized)
                            raw_text = "\n".join(pieces)
                            parsed = parse_card(raw_text, expected)
                        except Exception as exc:
                            parsed = {
                                "serial": "", "expected_serial": str(expected),
                                "name": "", "relation_type": "", "relation_person": "",
                                "age": "", "gender": "", "epic": "",
                                "status": "ERROR", "raw": str(exc),
                            }

                        ws.append([
                            str(pdf_path), pdf_path.name, page_index + 1, position,
                            parsed["expected_serial"], parsed["serial"],
                            parsed["name"], parsed["relation_type"],
                            parsed["relation_person"], parsed["age"],
                            parsed["gender"], parsed["epic"], parsed["status"],
                            parsed["raw"],
                        ])
                        pdf_cards += 1

                print(
                    f"  Page {page_index + 1}/{page_count}: "
                    f"{pdf_cards} cards processed",
                    flush=True,
                )

            total_cards += pdf_cards
            wb.save(output)
            print(
                f"  Saved {pdf_cards} cards in "
                f"{(time.time() - pdf_started) / 60:.2f} minutes.",
                flush=True,
            )
        except Exception as exc:
            wb.save(output)
            print(f"  PDF ERROR: {exc}", flush=True)
        finally:
            if doc is not None:
                doc.close()

    wb.save(output)
    print("\nFinished.")
    print(f"New card rows: {total_cards}")
    print(f"Total elapsed: {(time.time() - run_started) / 60:.2f} minutes")
    print(f"Excel output: {output}")
    print("CHECK rows require manual verification; serial detection is not guaranteed.")


if __name__ == "__main__":
    main()
