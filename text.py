
import time
import pyperclip
from playwright.sync_api import sync_playwright

PDF_PATH = r"D:\eci_downloaded_pdfs\Anakapalli\26 - Chodavaram\1_M.K._PATNAM.pdf"

with sync_playwright() as p:
    browser = p.chromium.launch(
        channel="msedge",
        headless=False,
        args=["--allow-file-access-from-files"]
    )

    page = browser.new_page()
    page.goto("file:///" + PDF_PATH.replace("\\", "/"))

    print("Opening PDF in Microsoft Edge...")
    print("Wait until the PDF is fully loaded.")

    input("Press ENTER after the PDF is visible...")

    # Go to PDF page 3
    page.keyboard.press("Control+g")
    time.sleep(1)
    page.keyboard.type("3")
    page.keyboard.press("Enter")
    time.sleep(3)

    # Copy the page text
    pyperclip.copy("")
    page.keyboard.press("Control+a")
    page.keyboard.press("Control+c")
    time.sleep(2)

    copied_text = pyperclip.paste()

    print("\nCharacters copied:", len(copied_text))
    print("\nFIRST 3000 CHARACTERS:\n")
    print(copied_text[:3000])

    with open("edge_page3_test.txt", "w", encoding="utf-8") as f:
        f.write(copied_text)

    print("\nSaved as edge_page3_test.txt")

    browser.close()
