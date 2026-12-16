"""Convert Hindi SIR voter rolls to the companion extractor's Excel format."""

import argparse
from concurrent.futures import ProcessPoolExecutor, as_completed
from collections import defaultdict
import os
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile

from hindi_page1 import DIGITS, translate_line

import cv2
import numpy as np
import pymupdf
import pytesseract
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment

from extract_page1_Ryzen7520U_CPU import parse_page1_data


PROJECT = Path(r"D:\ACPC\sir voter data extractor")
sys.path.insert(0, str(PROJECT))
from form20 import voter_roll


LABELS = re.compile(
    r"(?<!\S)(?:(?:(पिता|पति|माता|पत्नी|अभिभावक|अन्य)\s*(?:का|की|के)?\s*)?"
    r"(नाम)|((?:मकान\s*(?:संख्या|नंबर|नम्बर))|आयु|उम्र|लिंग))"
    r"(?=\s|[:;।.]|$)\s*[:;।.]?\s*"
)
RELATIONS = dict(zip("पिता पति माता पत्नी अभिभावक अन्य".split(),
                     ("Father", "Husband", "Mother", "Wife", "Guardian", "Other")))


def translate_card_line(line):
    def label(match):
        if match[1]:
            return RELATIONS[match[1]] + " Name:"
        word = match[2] or match[3]
        if word.startswith("मकान"):
            return "House Number:"
        return {"नाम": "Name:", "आयु": "Age:", "उम्र": "Age:", "लिंग": "Gender:"}[word]

    line = re.sub(r"फोटो\s*(?:उपलब्ध)?", "", line)
    line = LABELS.sub(lambda m: label(m) + " ", line)
    line = re.sub(r"(?<=Gender: )अन्य", "Other", line)
    return translate_line(line)


def ocr_cards(image, boxes):
    stride = voter_roll.STRIDE
    canvas = np.full((stride * len(boxes) + 10, 490), 255, dtype=np.uint8)
    for index, (x, y, width, height) in enumerate(boxes):
        card = image[y:y + height, x:x + width]
        top = index * stride + 10
        canvas[top:top + 36, 15:196] = card[9:45, 20:201]
        header = card[9:45, 445:width - 6]
        canvas[top:top + 36, 240:240 + header.shape[1]] = header
        body = card[53:height - 6, 9:461]
        canvas[top + 44:top + 44 + len(body), 15:467] = body
    data = pytesseract.image_to_data(canvas, lang="eng+hin", config="--psm 6", output_type=pytesseract.Output.DICT, timeout=120)
    values = [([], [], defaultdict(list), []) for _ in boxes]
    for i, word in enumerate(data["text"]):
        word = word.strip()
        if not word:
            continue
        index, local_y = divmod(data["top"][i] - 10 + data["height"][i] // 2, stride)
        if not 0 <= index < len(boxes):
            continue
        serial, epic, lines, confidence = values[index]
        if local_y < 40:
            (serial if data["left"][i] < 220 else epic).append(word.translate(DIGITS))
        else:
            key = data["block_num"][i], data["par_num"][i], data["line_num"][i]
            lines[key].append(word)
        confidence.append(float(data["conf"][i]))
    return values


def reread_epics(image, boxes, cards):
    """Read unclear voter IDs with the English alphanumeric model."""
    indices = [
        i for i, (_, epic, _, _) in enumerate(cards)
        if not voter_roll.EPIC.fullmatch("".join(epic).upper())
    ]
    if not indices:
        return {}
    pitch = 55
    strip = np.full((pitch * len(indices), 255), 255, dtype=np.uint8)
    for slot, i in enumerate(indices):
        x, y, width, _ = boxes[i]
        header = image[y + 10:y + 44, x + width - 230:x + width - 7]
        top = slot * pitch + 10
        strip[top:top + header.shape[0], 10:10 + header.shape[1]] = header
    data = pytesseract.image_to_data(
        strip, lang="eng", config="--psm 6 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789",
        output_type=pytesseract.Output.DICT, timeout=60,
    )
    ids = defaultdict(list)
    for word, top, height in zip(data["text"], data["top"], data["height"]):
        slot = (top + height // 2) // pitch
        if word.strip() and 0 <= slot < len(indices):
            ids[indices[slot]].append(word.strip())
    return {i: words for i, words in ids.items() if voter_roll.EPIC.fullmatch("".join(words))}


def convert(pdf, destination, voter_cache=None):
    pytesseract.pytesseract.tesseract_cmd = voter_roll.find_tesseract() or "tesseract"
    cv2.setNumThreads(1)
    details = parse_page1_data(pdf)
    total = details.get("Total") or None
    headers = (
        "Serial No.", "Voter ID (EPIC)", "Voter Name", "Relation Type", "Relative Name",
        "House Number", "Age", "Gender", "PDF Page", "Section", "OCR Review", "Raw OCR",
    )
    count = review = 0
    book = None
    if voter_cache and voter_cache.is_file():
        try:
            book = load_workbook(voter_cache)
        except PermissionError:
            print(f"{pdf.name}: cached workbook locked; extracting voter cards", flush=True)
    if book is not None:
        voters = book["Voters"]
        if tuple(cell.value for cell in voters[1]) != headers:
            raise ValueError("Existing Voters sheet has unexpected headers")
        count = voters.max_row - 1
        review = sum(bool(value) for (value,) in voters.iter_rows(
            min_row=2, min_col=11, max_col=11, values_only=True
        )) if count else 0
        del book["First Page"]
    else:
        book = Workbook()
        book.remove(book.active)
        voters = book.create_sheet("Voters")
        voters.append(headers)
    cover = book.create_sheet("First Page", 0)
    cover.append(("Field", "English details", None, "Extraction check", "Value"))
    for label, value in details.items():
        if label != "Status":
            voter_roll._append_text_safe(cover, (label, value))
            cover.cell(cover.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(value, str) and len(value) > 90:
                cover.row_dimensions[cover.max_row].height = 30 * (1 + len(value) // 180)
    voter_roll._format_sheet(cover, (40, 95, 4, 33, 26))
    voter_roll._format_sheet(voters, (12, 19, 30, 15, 32, 18, 9, 14, 12, 34, 40, 68))
    if not count:
        count, review = extract_voters(pdf, voters)
    if not count:
        raise ValueError("No voter cards detected")
    voters.auto_filter.ref = voters.dimensions
    cover["D2"], cover["E2"] = "Cover elector total", total
    cover["D3"], cover["E3"] = "Voter cards extracted", count
    cover["D4"], cover["E4"] = "Rows flagged for OCR review", review
    cover["D5"], cover["E5"] = "Count status", (
        "Cover total unreadable" if total is None else "Matches" if total == count else "Check count"
    )
    with NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as temporary:
        staged = Path(temporary.name)
    try:
        book.save(staged)
        staged.replace(destination)
    finally:
        staged.unlink(missing_ok=True)
    return count, review, total


def extract_voters(pdf, voters):
    count = review = 0
    with pymupdf.open(pdf) as document:
        for page_number, page in enumerate(document, 1):
            if page_number == 1:
                continue
            gray = voter_roll._gray_page(page)
            boxes = voter_roll._card_boxes(gray)
            if not boxes:
                continue
            raw_section = pytesseract.image_to_string(gray[48:95, 40:1600], lang="eng+hin", config="--psm 7")
            section = translate_line(re.sub(r"अनुभाग\s*संख्या\s*व\s*नाम", "Section", raw_section).strip())
            cards = ocr_cards(gray, boxes)
            corrected_ids = reread_epics(gray, boxes, cards)
            serials = [re.fullmatch(r"[\[|.]*(\d{1,5})[\]|.]*", "".join(card[0])) for card in cards]
            uncertain = [i for i, serial in enumerate(serials) if serial is None or int(serial[1]) != count + i + 1]
            reread = dict(zip(uncertain, voter_roll._ocr_serials(gray, [boxes[i] for i in uncertain]))) if uncertain else {}
            for i, ocr in enumerate(cards):
                count += 1
                serial_words, epic_words, lines, confidence = ocr
                serial_text = "".join(serial_words)
                serial_match = serials[i]
                clean_serial = [serial_match[1]] if serial_match else serial_words
                raw_body = [" ".join(words) for words in lines.values()]
                translated = {i: [translate_card_line(line)] for i, line in enumerate(raw_body)}
                row = voter_roll._voter_row((clean_serial, corrected_ids.get(i, epic_words), translated, confidence), page_number, section, count, reread.get(i))
                raw = " ".join([serial_text, "".join(epic_words), *raw_body]).strip()
                voter_roll._append_text_safe(voters, (*row[:-1], raw))
                review += bool(row[10])
    return count, review


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--workers", type=int, default=3)
    parser.add_argument("--refresh", action="store_true", help="Replace existing workbooks after a successful conversion.")
    parser.add_argument("--reuse-voters", action="store_true", help="Keep existing voter data while re-extracting the cover.")
    parser.add_argument("--voter-cache", type=Path, help="Read existing voter sheets from this folder.")
    args = parser.parse_args()
    pdfs = sorted(args.source.glob("*.pdf")) if args.source.is_dir() else [args.source]
    if not pdfs or any(not pdf.is_file() for pdf in pdfs):
        parser.error(f"No PDFs found at {args.source}")
    if args.workers < 1:
        parser.error("--workers must be positive")
    os.environ["TESSDATA_PREFIX"] = str(Path(__file__).resolve().parent / ".venv" / "tessdata")
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")
    args.output.mkdir(parents=True, exist_ok=True)
    pending = [(pdf, args.output / (pdf.stem + ".xlsx")) for pdf in pdfs]
    pending = [(pdf, out) for pdf, out in pending if args.refresh or args.reuse_voters or not out.exists()]
    cache = args.voter_cache or (args.output if args.reuse_voters else None)
    if cache:
        pending.sort(key=lambda item: not (cache / item[1].name).exists())
    print(f"Converting {len(pending)} of {len(pdfs)} PDFs", flush=True)
    failures = 0
    with ProcessPoolExecutor(max_workers=args.workers) as pool:
        jobs = {pool.submit(convert, pdf, out, cache / out.name if cache else None): pdf for pdf, out in pending}
        for index, future in enumerate(as_completed(jobs), 1):
            try:
                count, review, total = future.result()
                print(f"[{index}/{len(jobs)}] {jobs[future].name}: {count} cards, {review} for review, cover {total}", flush=True)
            except Exception as error:
                print(f"[{index}/{len(jobs)}] {jobs[future].name}: ERROR {ascii(error)}", flush=True)
                failures += 1
    return bool(failures)


if __name__ == "__main__":
    raise SystemExit(main())
