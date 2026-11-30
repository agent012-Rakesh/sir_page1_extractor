"""
Edge PDF text-capture test for ECI electoral rolls.

This uses Microsoft Edge's built-in text recognition and clipboard copy.
It does NOT run RapidOCR/PaddleOCR.

Test mode: captures PDF pages 3 and 4 only.
You calibrate the visible PDF page rectangle once; the script drags across
that rectangle, copies the recognised text, and saves one .txt per page.

Before running:
    pip install pyautogui pyperclip
"""

import os
import re
import time
import pyautogui
import pyperclip

PDF_LABEL = "1_M.K._PATNAM.pdf"
OUTPUT_DIR = "D:\\OCR_OUTPUT\\Edge_Text_Test"
START_PAGE = 3
END_PAGE = 4
COPY_WAIT_SECONDS = 1.5

os.makedirs(OUTPUT_DIR, exist_ok=True)

def wait_for_point(prompt):
    input(prompt + "\nMove your mouse to the requested point, then press ENTER here...")
    time.sleep(0.2)
    point = pyautogui.position()
    print(f"Captured screen position: {point}")
    return point

def clean_clipboard_text(value):
    value = value.replace("\x00", "")
    value = re.sub(r"\r\n?", "\n", value)
    return value.strip()

print("=" * 65)
print("ECI PDF — MICROSOFT EDGE TEXT CAPTURE TEST")
print("=" * 65)
print("1. Open the PDF manually in Microsoft Edge.")
print("2. Maximise Edge.")
print("3. Set PDF zoom to 'Fit to page' so the full page is visible.")
print("4. Make sure the page is not covered by menus or side panels.")
print("5. Keep the PDF on page 3.")
input("\nWhen ready, press ENTER here...")

print("\nCALIBRATION")
print("Choose points just INSIDE the PDF page:")
print("- First point: near the TOP-LEFT corner of the page, inside the page.")
print("- Second point: near the BOTTOM-RIGHT corner of the page, inside the page.")
top_left = wait_for_point("Move mouse to TOP-LEFT INSIDE the PDF page.")
bottom_right = wait_for_point("Move mouse to BOTTOM-RIGHT INSIDE the PDF page.")

x1, y1 = top_left
x2, y2 = bottom_right
if x2 <= x1 or y2 <= y1:
    raise SystemExit("Calibration invalid: bottom-right must be below and right of top-left.")

print("\nThe script will now capture pages 3 and 4.")
print("Do not move the mouse or use the keyboard while capture is running.")
print("If a page capture is wrong, stop with Ctrl+C and recalibrate.")
input("Press ENTER to start...")

# Ensure the Edge PDF tab is focused.
pyautogui.click((x1 + x2) // 2, (y1 + y2) // 2)
time.sleep(0.3)

for page_num in range(START_PAGE, END_PAGE + 1):
    # Drag-select the text across the visible PDF page.
    pyperclip.copy("")
    pyautogui.moveTo(x1, y1, duration=0.15)
    pyautogui.dragTo(x2, y2, duration=0.8, button="left")
    time.sleep(0.4)
    pyautogui.hotkey("ctrl", "c")
    time.sleep(COPY_WAIT_SECONDS)

    copied = clean_clipboard_text(pyperclip.paste())
    out_path = os.path.join(OUTPUT_DIR, f"page_{page_num}.txt")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(copied)

    epic_ids = re.findall(r"\b[A-Z]{3}\d{7}\b", copied, flags=re.I)
    serials = re.findall(r"(?m)^\s*(\d{1,4})\s*$", copied)

    print(f"\nPage {page_num}: {len(copied)} characters | "
          f"{len(epic_ids)} EPIC-like IDs | "
          f"{len(serials)} standalone serial lines")
    print(f"Saved: {out_path}")
    print("Preview:", repr(copied[:180]))

    if page_num < END_PAGE:
        # Move to next PDF page. Fit-to-page makes PageDown advance predictably.
        pyautogui.press("pagedown")
        time.sleep(1.2)

print("\nTEST COMPLETE")
print("Open this folder and upload both text files:")
print(OUTPUT_DIR)
