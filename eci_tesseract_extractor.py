import argparse
import re
import sys
import time
from pathlib import Path

import fitz
import pytesseract
from PIL import Image
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

DEFAULT_TESSERACT = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
EPIC_RE = re.compile(r"\b[A-Z]{3}\d{7}\b", re.I)
AGE_RE = re.compile(r"\bAge\s*[:\-]?\s*(\d{1,3})\b", re.I)
GENDER_RE = re.compile(r"\b(Male|Female|Other)\b", re.I)

def clean(s):
    return re.sub(r"\s+", " ", s or "").strip(" :-\t")

def field(text, labels):
    labels_re = "|".join(labels)
    pat = re.compile(
        rf"(?:{labels_re})\s*[:\-]?\s*(.*?)"
        r"(?=\s*(?:Father'?s Name|Mother'?s Name|Husband'?s Name|"
        r"Relation'?s Name|Name|House Number|Age|Gender|EPIC|$))",
        re.I | re.S
    )
    m = pat.search(text)
    return clean(m.group(1)) if m else ""

def parse_card(text, expected_serial):
    text = re.sub(r"[ \t]+", " ", (text or "").replace("\x0c", "\n"))
    epics = EPIC_RE.findall(text.upper())
    age = AGE_RE.search(text)
    gender = GENDER_RE.search(text)
    name = field(text, [r"Name"])
    rel_type, rel_person = "", ""
    for typ, labels in [
        ("Father", [r"Father'?s Name", r"Fathers Name"]),
        ("Mother", [r"Mother'?s Name", r"Mothers Name"]),
        ("Husband", [r"Husband'?s Name", r"Husbands Name"]),
        ("Other", [r"Relation'?s Name", r"Other'?s Name"]),
    ]:
        value = field(text, labels)
        if value:
            rel_type, rel_person = typ, value
            break
    if not rel_type:
        m = re.search(r"Relation\s*Type\s*[:\-]?\s*(Father|Mother|Husband|Other)", text, re.I)
        if m:
            rel_type = m.group(1).title()
            rel_person = field(text, [r"Relation'?s Name", r"Relation Name"])
    status = "OK" if name and epics and age and gender else "CHECK"
    return {
        "serial": str(expected_serial),
        "name": name,
        "relation_type": rel_type,
        "relation_person": rel_person,
        "age": age.group(1) if age else "",
        "gender": gender.group(1).title() if gender else "",
        "epic": epics[-1] if epics else "",
        "status": status,
        "raw": clean(text),
    }

def workbook(path):
    if path.exists():
        wb = load_workbook(path)
        ws = wb["Voters"]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Voters"
        ws.append(["PDF Path", "PDF Name", "PDF Page", "Card Position",
                   "Serial No", "Name", "Relation Type", "Relation Person",
                   "Age", "Gender", "EPIC", "Review Status", "Raw OCR Text"])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="244062")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    done = {str(r[0]).lower() for r in ws.iter_rows(
        min_row=2, min_col=1, max_col=1, values_only=True) if r[0]}
    return wb, ws, done

def main():
    ap = argparse.ArgumentParser(description="Tesseract OCR for scanned ECI electoral-roll PDFs")
    ap.add_argument("input_folder")
    ap.add_argument("--output", default=r"D:\OCR_OUTPUT\Tesseract_Voters.xlsx")
    ap.add_argument("--tesseract", default=DEFAULT_TESSERACT)
    ap.add_argument("--dpi", type=int, default=220)
    ap.add_argument("--lang", default="eng")
    ap.add_argument("--psm", type=int, default=6)
    ap.add_argument("--max-pdfs", type=int, default=0, help="0 = all PDFs")
    ap.add_argument("--fresh", action="store_true")
    args = ap.parse_args()

    root, out = Path(args.input_folder), Path(args.output)
    if not root.exists():
        sys.exit(f"Input folder not found: {root}")
    pytesseract.pytesseract.tesseract_cmd = args.tesseract
    try:
        print("Tesseract version:", pytesseract.get_tesseract_version())
    except Exception as e:
        sys.exit(f"Tesseract not found at {args.tesseract}\n{e}")

    if args.fresh and out.exists():
        out.unlink()
    out.parent.mkdir(parents=True, exist_ok=True)
    wb, ws, done = workbook(out)

    files = [p for p in sorted(root.rglob("*.pdf")) if str(p).lower() not in done]
    if args.max_pdfs:
        files = files[:args.max_pdfs]
    print(f"PDFs in this run: {len(files)}")
    print("Skipping first 2 pages and final page. Assumes 3 columns x 10 rows.")

    total, started = 0, time.time()
    for n, pdf in enumerate(files, 1):
        print(f"\n[{n}/{len(files)}] {pdf}", flush=True)
        pdf_started = time.time()
        try:
            doc = fitz.open(pdf)
            pdf_rows = 0
            for pi in range(2, max(2, len(doc) - 1)):
                page = doc.load_page(pi)
                pix = page.get_pixmap(dpi=args.dpi, alpha=False)
                image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                w, h = image.size
                for r in range(10):
                    for c in range(3):
                        x0, x1 = int(c*w/3), int((c+1)*w/3)
                        y0, y1 = int(r*h/10), int((r+1)*h/10)
                        padx, pady = max(2, int((x1-x0)*.012)), max(2, int((y1-y0)*.012))
                        crop = image.crop((x0+padx, y0+pady, x1-padx, y1-pady))
                        pos = f"R{r+1}C{c+1}"
                        expected = r*3+c+1
                        try:
                            raw = pytesseract.image_to_string(
                                crop, lang=args.lang, config=f"--oem 1 --psm {args.psm}"
                            )
                            data = parse_card(raw, expected)
                        except Exception as e:
                            data = dict(serial=str(expected), name="", relation_type="",
                                        relation_person="", age="", gender="", epic="",
                                        status="ERROR", raw=str(e))
                        ws.append([str(pdf), pdf.name, pi+1, pos, data["serial"],
                                   data["name"], data["relation_type"], data["relation_person"],
                                   data["age"], data["gender"], data["epic"], data["status"],
                                   data["raw"]])
                        pdf_rows += 1
                print(f"  Page {pi+1}/{len(doc)} complete ({pdf_rows} cards)", flush=True)
            doc.close()
            wb.save(out)  # save after each PDF for resumability
            total += pdf_rows
            print(f"  Saved {pdf_rows} cards in {(time.time()-pdf_started)/60:.1f} min", flush=True)
        except Exception as e:
            wb.save(out)
            print(f"  PDF ERROR: {e}", flush=True)
    wb.save(out)
    print(f"\nDone. New card rows: {total}")
    print(f"Elapsed: {(time.time()-started)/60:.1f} minutes")
    print(f"Excel: {out}")

if __name__ == "__main__":
    main()
