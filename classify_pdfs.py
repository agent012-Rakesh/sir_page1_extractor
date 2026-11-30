
"""
Standalone Form 20 PDF Classification Tool

Supports:
  - Single AC folder
  - Entire PC folder (all ACs)
  - Recursive PDF scanning
  - DIGITAL / SCANNED / MIXED classification
  - Page-wise classification
  - AC-wise summary
  - CSV and Excel reports

Original PDFs are never modified.
"""

from __future__ import annotations

import argparse
import csv
import time
from collections import defaultdict
from pathlib import Path

import pymupdf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


DEFAULT_INPUT = Path(r"D:\eci_downloaded_pdfs")
DEFAULT_MIN_CHARS = 40


def get_page_type(page, min_chars=DEFAULT_MIN_CHARS):
    """Classify one PDF page using extractable text."""

    text = page.get_text("text", sort=True)
    meaningful_chars = sum(1 for c in text if c.isalnum())

    try:
        image_count = len(page.get_images(full=True))
    except Exception:
        image_count = 0

    if meaningful_chars >= min_chars:
        page_type = "DIGITAL"
    elif meaningful_chars > 0:
        page_type = "MIXED"
    else:
        page_type = "SCANNED"

    return {
        "Page_Type": page_type,
        "Text_Characters": meaningful_chars,
        "Image_Count": image_count,
    }


def classify_pdf(pdf_path, min_chars=DEFAULT_MIN_CHARS):
    """Classify a complete PDF and return document and page details."""

    page_records = []
    counts = {
        "DIGITAL": 0,
        "SCANNED": 0,
        "MIXED": 0,
    }

    with pymupdf.open(pdf_path) as doc:
        total_pages = len(doc)

        for page_number, page in enumerate(doc, start=1):
            result = get_page_type(page, min_chars)

            counts[result["Page_Type"]] += 1

            page_records.append({
                "Page_Number": page_number,
                **result,
            })

    if counts["DIGITAL"] > 0 and counts["SCANNED"] > 0:
        doc_type = "MIXED"
    elif counts["MIXED"] > 0:
        doc_type = "MIXED"
    elif counts["DIGITAL"] > 0:
        doc_type = "DIGITAL"
    else:
        doc_type = "SCANNED"

    return {
        "PDF_Type": doc_type,
        "Total_Pages": total_pages,
        "Digital_Pages": counts["DIGITAL"],
        "Scanned_Pages": counts["SCANNED"],
        "Mixed_Pages": counts["MIXED"],
        "Page_Details": page_records,
    }


def collect_pdfs(input_folder):
    """Recursively find PDFs inside the selected folder."""

    return sorted(
        p for p in input_folder.rglob("*")
        if p.is_file() and p.suffix.lower() == ".pdf"
    )


def get_pc_ac(input_folder, pdf_path):
    """Determine PC and AC based on the folder hierarchy."""

    relative = pdf_path.relative_to(input_folder)

    if input_folder.parent.name == "eci_downloaded_pdfs":
        # Input is a single AC folder
        pc_name = input_folder.parent.name if False else input_folder.parent.name
        ac_name = input_folder.name

        # Actual PC is the parent of the AC folder
        pc_name = input_folder.parent.name
    else:
        # Input is normally a PC folder
        pc_name = input_folder.name
        ac_name = relative.parts[0] if len(relative.parts) > 1 else input_folder.name

    return pc_name, ac_name


def format_sheet(ws):
    """Apply basic Excel formatting."""

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="244062",
            end_color="244062",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    for column in ws.columns:
        max_length = 0
        col_letter = get_column_letter(column[0].column)

        for cell in column:
            value = str(cell.value or "")
            max_length = max(max_length, len(value))

        ws.column_dimensions[col_letter].width = min(max_length + 3, 65)


def save_reports(records, page_records, output_dir, source_name, export_format):
    """Save classification data in CSV and Excel formats."""

    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp = time.strftime("%Y%m%d_%H%M%S")
    base_name = f"{source_name}_classification_{timestamp}"

    fields = [
        "PC_Name",
        "AC_Name",
        "Filename",
        "PDF_Type",
        "Total_Pages",
        "Digital_Pages",
        "Scanned_Pages",
        "Mixed_Pages",
        "Detection_Status",
        "File_Path",
    ]

    if export_format in ("both", "csv"):
        csv_path = output_dir / f"{base_name}.csv"

        with open(csv_path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(file, fieldnames=fields)
            writer.writeheader()

            for record in records:
                writer.writerow({k: record.get(k, "") for k in fields})

        print(f"\nCSV saved: {csv_path}")

    if export_format in ("both", "excel"):
        xlsx_path = output_dir / f"{base_name}.xlsx"

        wb = openpyxl.Workbook()

        # Sheet 1: PDF Classification
        ws = wb.active
        ws.title = "PDF_Classification"
        ws.append(fields)

        for record in records:
            ws.append([record.get(k, "") for k in fields])

        format_sheet(ws)

        # Sheet 2: AC Summary
        ws2 = wb.create_sheet("AC_Summary")
        summary_fields = [
            "PC_Name",
            "AC_Name",
            "Total_PDFs",
            "Digital_PDFs",
            "Scanned_PDFs",
            "Mixed_PDFs",
            "Errors",
            "Total_Pages",
        ]
        ws2.append(summary_fields)

        summaries = defaultdict(lambda: {
            "Total_PDFs": 0,
            "Digital_PDFs": 0,
            "Scanned_PDFs": 0,
            "Mixed_PDFs": 0,
            "Errors": 0,
            "Total_Pages": 0,
        })

        for r in records:
            key = (r["PC_Name"], r["AC_Name"])
            s = summaries[key]

            s["Total_PDFs"] += 1
            s["Total_Pages"] += r["Total_Pages"]

            if r["Detection_Status"] == "SUCCESS":
                s[r["PDF_Type"].title() + "_PDFs"] += 1
            else:
                s["Errors"] += 1

        for (pc, ac), s in sorted(summaries.items()):
            ws2.append([
                pc, ac,
                s["Total_PDFs"],
                s["Digital_PDFs"],
                s["Scanned_PDFs"],
                s["Mixed_PDFs"],
                s["Errors"],
                s["Total_Pages"],
            ])

        format_sheet(ws2)

        # Sheet 3: Page-wise Classification
        ws3 = wb.create_sheet("Page_Details")

        page_fields = [
            "PC_Name",
            "AC_Name",
            "Filename",
            "Page_Number",
            "Page_Type",
            "Text_Characters",
            "Image_Count",
        ]

        ws3.append(page_fields)

        for record in page_records:
            ws3.append([record.get(k, "") for k in page_fields])

        format_sheet(ws3)

        # Sheet 4: Overall Summary
        ws4 = wb.create_sheet("Overall_Summary")
        ws4.append(["Metric", "Count"])

        ws4.append(["Total PDFs", len(records)])

        for category in ("DIGITAL", "SCANNED", "MIXED"):
            count = sum(
                1 for r in records
                if r["Detection_Status"] == "SUCCESS"
                and r["PDF_Type"] == category
            )
            ws4.append([category + " PDFs", count])

        ws4.append([
            "Errors",
            sum(1 for r in records if r["Detection_Status"] != "SUCCESS")
        ])

        ws4.append([
            "Total Pages",
            sum(r["Total_Pages"] for r in records)
        ])

        format_sheet(ws4)

        wb.save(xlsx_path)
        print(f"Excel saved: {xlsx_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Classify Form 20 PDFs in one AC or an entire PC."
    )

    parser.add_argument(
        "folder",
        type=Path,
        help="Path to AC or PC folder."
    )

    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Optional report output directory."
    )

    parser.add_argument(
        "--min-chars",
        type=int,
        default=DEFAULT_MIN_CHARS,
        help="Minimum meaningful text characters to classify a page as DIGITAL."
    )

    parser.add_argument(
        "--format",
        choices=["both", "csv", "excel"],
        default="both"
    )

    args = parser.parse_args()

    input_folder = args.folder.resolve()

    if not input_folder.exists() or not input_folder.is_dir():
        print(f"ERROR: Folder not found: {input_folder}")
        return 1

    if args.min_chars < 1:
        print("ERROR: --min-chars must be at least 1.")
        return 1

    pdf_files = collect_pdfs(input_folder)

    if not pdf_files:
        print(f"No PDFs found inside: {input_folder}")
        return 1

    output_dir = (
        args.output_dir
        if args.output_dir
        else input_folder / "_classification_reports"
    )

    print("\n" + "=" * 75)
    print("FORM 20 PDF CLASSIFICATION")
    print("=" * 75)
    print(f"Input folder : {input_folder}")
    print(f"PDFs found   : {len(pdf_files)}")
    print(f"Min chars    : {args.min_chars}")
    print("=" * 75)

    records = []
    page_records = []

    counts = {
        "DIGITAL": 0,
        "SCANNED": 0,
        "MIXED": 0,
        "ERROR": 0,
    }

    start_time = time.time()

    for index, pdf_path in enumerate(pdf_files, start=1):

        percent = index / len(pdf_files) * 100

        print(
            f"[{index}/{len(pdf_files)}] "
            f"{percent:5.1f}% | {pdf_path.name}",
            flush=True
        )

        pc_name, ac_name = get_pc_ac(input_folder, pdf_path)

        try:
            result = classify_pdf(pdf_path, args.min_chars)
            doc_type = result["PDF_Type"]

            counts[doc_type] += 1

            records.append({
                "PC_Name": pc_name,
                "AC_Name": ac_name,
                "Filename": pdf_path.name,
                "PDF_Type": doc_type,
                "Total_Pages": result["Total_Pages"],
                "Digital_Pages": result["Digital_Pages"],
                "Scanned_Pages": result["Scanned_Pages"],
                "Mixed_Pages": result["Mixed_Pages"],
                "Detection_Status": "SUCCESS",
                "File_Path": str(pdf_path),
            })

            for page in result["Page_Details"]:
                page_records.append({
                    "PC_Name": pc_name,
                    "AC_Name": ac_name,
                    "Filename": pdf_path.name,
                    **page,
                })

        except Exception as exc:
            counts["ERROR"] += 1

            records.append({
                "PC_Name": pc_name,
                "AC_Name": ac_name,
                "Filename": pdf_path.name,
                "PDF_Type": "UNKNOWN",
                "Total_Pages": 0,
                "Digital_Pages": 0,
                "Scanned_Pages": 0,
                "Mixed_Pages": 0,
                "Detection_Status": f"ERROR: {exc}",
                "File_Path": str(pdf_path),
            })

    elapsed = time.time() - start_time

    print("\n" + "=" * 75)
    print("CLASSIFICATION COMPLETED")
    print("=" * 75)
    print(f"Total PDFs : {len(pdf_files)}")
    print(f"Digital    : {counts['DIGITAL']}")
    print(f"Scanned    : {counts['SCANNED']}")
    print(f"Mixed      : {counts['MIXED']}")
    print(f"Errors     : {counts['ERROR']}")
    print(f"Runtime    : {elapsed:.1f} seconds")
    print("=" * 75)

    source_name = input_folder.name.replace(" ", "_")

    save_reports(
        records,
        page_records,
        output_dir,
        source_name,
        args.format
    )

    print("\nALL REPORTS GENERATED SUCCESSFULLY.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
