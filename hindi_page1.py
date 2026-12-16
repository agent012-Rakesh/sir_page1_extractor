"""Read and translate Hindi electoral-roll cover pages locally."""

import csv
import io
import os
from pathlib import Path
import re
import shutil
import subprocess
import unicodedata


DEVANAGARI = re.compile(r"[\u0900-\u097f]+")
DIGITS = str.maketrans("०१२३४५६७८९", "0123456789")
TERMS = {
    r"विधान\s*सभा निर्वाचन क्षेत्र[^:]*": "Assembly Constituency",
    r"लोक\s*सभा निर्वाचन क्षेत्र[^:]*": "Parliamentary Constituency located",
    r"भाग सं?ख्या": "Part Number",
    r"पुनरीक्षण का विवरण": "Details of Revision",
    r"पुनरीक्षण का वर्ष": "Year of Revision",
    r"अर्हता की तिथि": "Qualifying Date",
    r"पुनरीक्षण का (?:स्वरूप|प्रकार)": "Type of Revision",
    r"प्रकाशन की तिथि": "Date of Publication",
    r"निर्वाचक नामावली की पहचान": "Roll Identification",
    r"भाग व मतदान क्षेत्र का विवरण": "Details of Part and Polling Area",
    r"भाग में आने वाले अनुभागों की संख्या व नाम": "Sections in the Part",
    r"(?:मुख्य|सिखा) (?:नगर|गाँव|गांव)(?: या गाँव)?": "Main Town or Village",
    r"पोस्ट ऑफिस|डाकघर|पो\.\s*ओ": "Post Office",
    r"पुलिस थाना": "Police Station",
    r"तहसील": "Tehsil",
    r"उप\s*खंड": "Subdivision",
    r"जनपद|जिला": "District",
    r"पिन कोड": "Pin code",
    r"मतदान स्थल का विवरण": "Polling Station Details",
    r"मतदान स्थल की संख्या व नाम": "No. and Name of Polling Station",
    r"मतदान स्थल का भवन व पता": "Address of Polling Station",
    r"मतदान (?:स्थल|केंद्र|केन्द्र) का प्रकार": "Type of Polling Station",
    r"(?:इस भाग में )?सहायक(?: \([^)]*\))?(?: मतदान स्थल की संख्या)?": "Auxiliary Polling Stations",
    r"मतदाताओं की संख्या": "Number of Electors",
    r"आरं[भम]िक क्रम(?: संख्या)?|प्रारंभिक क्रम(?: संख्या)?": "Starting Serial No.",
    r"अंतिम क्रम(?: संख्या)?": "Ending Serial No.",
    r"कुल(?: मतदाता)?": "Total",
    r"तृतीय लिंग|अन्य लिंग": "Third Gender",
    r"महिला|स्त्री": "Female",
    r"पुरुष": "Male",
    r"विशेष गहन पुनरीक्षण": "Special Intensive Revision",
    r"मूल नामावली": "Mother Roll",
    r"तथा प्रथम अनुपूरक सूची": "and First Supplement",
    r"निर्वाचक नामावली": "Electoral Roll",
    r"राजकीय (?:इ[ंन]्टर|इंटर|Sex) क[ाॉ]लेज": "Government Inter College",
    r"प्राथमिक विद्यालय": "Primary School",
    r"राजकीय": "Government",
    r"सामान्य": "General",
    r"अ\.\s*जा\.": "SC",
    r"शहरी": "Urban",
    r"ग्रामीण": "Rural",
    r"च[ंम्]+पावत": "Champawat",
    r"अल्मोड़ा": "Almora",
    r"उत्तराख[ंण्]+ड": "Uttarakhand",
}

CONSONANTS = dict(zip(
    "कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसहळ",
    "k kh g gh ng ch chh j jh ny t th d dh n t th d dh n p ph b bh m y r l v sh sh s h l".split(),
))
VOWELS = dict(zip("अआइईउऊऋएऐओऔऑ", "a aa i ee u oo ri e ai o au o".split()))
MARKS = dict(zip("ािीुूृेैोौॉ्ंँः", ("a", "i", "i", "u", "u", "ri", "e", "ai", "o", "au", "o", "", "n", "n", "h")))


def transliterate(match):
    word = unicodedata.normalize("NFC", match.group())
    parts = []
    for index, char in enumerate(word):
        following = word[index + 1:index + 2]
        if char in CONSONANTS:
            parts.append(CONSONANTS[char])
            if following and following not in MARKS:
                parts.append("a")
        else:
            parts.append(VOWELS.get(char, MARKS.get(char, "")))
    return "".join(parts).capitalize()


def translate_line(text):
    text = unicodedata.normalize("NFC", text).translate(DIGITS)
    for pattern, english in TERMS.items():
        text = re.sub(pattern, english, text)
    return DEVANAGARI.sub(transliterate, text)


def is_hindi_filename(pdf_path):
    return bool(re.search(r"(?:^|[-_ ])(?:hin|hindi|hi)(?=[-_ .]|$)", Path(pdf_path).name, re.I))


def read_hindi_lines(png, required):
    """Return OCR lines with pixel bounds, or None for an English scan."""
    executable = shutil.which("tesseract")
    if executable is None:
        executable = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe"
        if not executable.is_file():
            if required:
                raise RuntimeError("Install Tesseract OCR with Hindi (hin) language data.")
            return None
    local_data = Path(__file__).resolve().parent / ".venv" / "tessdata"
    command = [str(executable), "stdin", "stdout", "-l", "eng+hin", "--psm", "11"]
    if (local_data / "hin.traineddata").is_file():
        command.extend(["--tessdata-dir", str(local_data)])
    command.extend(["-c", "tessedit_create_tsv=1", "-c", "tessedit_create_txt=0"])
    ocr = subprocess.run(command, input=png, capture_output=True, timeout=90)
    if ocr.returncode:
        if required:
            error = ocr.stderr.decode("utf-8", errors="replace").strip()
            raise RuntimeError(f"Hindi OCR failed. Check Tesseract's hin and eng language data. {error}")
        return None

    lines = {}
    rows = csv.DictReader(io.StringIO(ocr.stdout.decode("utf-8")), delimiter="\t", quoting=csv.QUOTE_NONE)
    for row in rows:
        if row["level"] == "5" and row["text"].strip():
            key = tuple(row[column] for column in ("block_num", "par_num", "line_num"))
            x, y, width, height = (int(row[column]) for column in ("left", "top", "width", "height"))
            lines.setdefault(key, []).append((x, y, x + width, y + height, row["text"]))
    result = []
    for words in lines.values():
        result.append((
            min(word[0] for word in words),
            min(word[1] for word in words),
            max(word[2] for word in words),
            max(word[3] for word in words),
            " ".join(word[4] for word in words),
        ))
    if not any(len(DEVANAGARI.findall(line[4])) >= 2 for line in result):
        if required:
            raise RuntimeError("Hindi OCR did not recognize Hindi text on page 1.")
        return None
    return result
