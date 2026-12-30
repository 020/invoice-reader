"""
Invoice Reader (demo)
Drop invoices into the 'invoices_in' folder, run this, get an Excel file.
Handles PDF, scanned PDF, photos (JPG/PNG/TIFF), Word and text files.

Every invoice gets a confidence rating (High / Medium / Low). Only High confidence
invoices go on the 'Extracted' sheet. Everything else goes to 'Needs review' with the reason.
"""

import os
import re
import shutil
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps, ImageSequence

# ------------------------------------------------------------ settings
INPUT_FOLDER = Path("invoices_in")
OUTPUT_FILE = Path("Invoice Results.xlsx")
OPEN_DELAY_SECONDS = 3       # pause before Excel opens, so the console output can be read
EXCEL_WINDOW = (150, 80, 1000, 650)  # Excel window (left, top, width, height) in points; None = default
HIGH_CONFIDENCE = 85         # score needed to go on the 'Extracted' sheet
MEDIUM_CONFIDENCE = 60       # below this is rated Low
ALWAYS_REVIEW_OCR = False    # True sends every photo or scan to 'Needs review', however clear

IMAGE_TYPES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"}
SUPPORTED = {".pdf", ".docx", ".txt"} | IMAGE_TYPES
HEADERS = ["File", "Supplier", "Invoice No", "Date", "Total", "Read by", "Confidence", "Notes"]

# Patterns used to find each field. Adjust these to suit a client's invoices.
INVOICE_NO = r"Invoice\s*(?:No\.?|Number|#)\s*[:\-]?\s*([A-Z0-9][A-Z0-9\-/]{2,})"
DATE = r"Date\s*[:\-]?\s*(\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})"
TOTAL = r"(?<![A-Za-z])Total\s*(?:Due|Amount)?\s*\(?(?:inc\.?\s*GST|incl\.?\s*GST)?\)?\s*[:\-]?\s*\$\s*([\d,]+\.\d{2})"
SUBTOTAL = r"^\s*Sub\s*-?total\b[^\n$]*?\$\s*([\d,]+\.\d{2})"
GST = r"^\s*GST\b[^\n$]*?\$\s*([\d,]+\.\d{2})"
DATE_FORMATS = ["%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d.%m.%Y", "%d %B %Y", "%d %b %Y"]


# ------------------------------------------------------------ reading files
def ocr(img):
    """Tidy up a photo or scan and read it. Returns (text, list of word confidences 0-100)."""
    import pytesseract
    from pytesseract import Output
    # Find Tesseract: on PATH, or in the usual Windows install folders
    if not shutil.which("tesseract"):
        local = os.environ.get("LOCALAPPDATA", "")
        for exe in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                    os.path.join(local, "Programs", "Tesseract-OCR", "tesseract.exe"),
                    os.path.join(local, "Tesseract-OCR", "tesseract.exe")):
            if os.path.exists(exe):
                pytesseract.pytesseract.tesseract_cmd = exe
                break
    img = ImageOps.autocontrast(ImageOps.exif_transpose(img).convert("L"))
    if img.width < 1500:
        img = img.resize((1500, int(img.height * 1500 / img.width)))
    data = pytesseract.image_to_data(img, output_type=Output.DICT)
    words = [(t, float(c)) for t, c in zip(data["text"], data["conf"]) if t.strip() and float(c) >= 0]
    return pytesseract.image_to_string(img), [c for _, c in words]


def read_text(path):
    """Return (text, how_it_was_read, average OCR confidence or None)."""
    ext = path.suffix.lower()

    if ext == ".pdf":
        with pdfplumber.open(path) as pdf:
            text = "\n".join(page.extract_text() or "" for page in pdf.pages)
            if len(text.strip()) > 30:
                return text, "text", None
            return ocr_pages([p.to_image(resolution=300).original for p in pdf.pages])

    if ext in IMAGE_TYPES:
        return ocr_pages([f.copy() for f in ImageSequence.Iterator(Image.open(path))])

    if ext == ".docx":
        from docx import Document
        doc = Document(path)
        lines = [p.text for p in doc.paragraphs]
        lines += ["  ".join(c.text for c in row.cells) for t in doc.tables for row in t.rows]
        return "\n".join(lines), "Word", None

    return path.read_text(errors="replace"), "text", None


def ocr_pages(images):
    texts, confs = [], []
    for img in images:
        text, c = ocr(img)
        texts.append(text)
        confs += c
    return "\n".join(texts), "OCR", (sum(confs) / len(confs) if confs else 0)


# ------------------------------------------------------------ finding fields
def find(pattern, text):
    m = re.search(pattern, text, re.IGNORECASE)
    return m.group(1).strip() if m else None


def to_date(raw):
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(raw, fmt).date()
        except (ValueError, TypeError):
            pass
    return None


def read_invoice(path):
    text, method, ocr_conf = read_text(path)
    lines = [l.strip() for l in text.splitlines()
             if l.strip() and not re.fullmatch(r"(tax\s+)?invoice", l.strip(), re.I)]
    raw_date, raw_total = find(DATE, text), find(TOTAL, text)
    raw_sub = re.search(SUBTOTAL, text, re.IGNORECASE | re.MULTILINE)
    raw_gst = re.search(GST, text, re.IGNORECASE | re.MULTILINE)
    all_totals = {float(t.replace(",", "")) for t in re.findall(TOTAL, text, re.IGNORECASE)}
    return {
        "file": path.name,
        "supplier": lines[0][:60] if lines else None,
        "invoice_no": find(INVOICE_NO, text),
        "date": to_date(raw_date),
        "total": float(raw_total.replace(",", "")) if raw_total else None,
        "subtotal": float(raw_sub.group(1).replace(",", "")) if raw_sub else None,
        "gst": float(raw_gst.group(1).replace(",", "")) if raw_gst else None,
        "method": method,
        "ocr_conf": ocr_conf,
        "total_conflict": len(all_totals) > 1,
    }


# ------------------------------------------------------------ confidence
def clean_name(name):
    """Make supplier names comparable: 'Westside Concrete Pty Ltd' and 'WESTSIDE CONCRETE' match."""
    name = re.sub(r"\b(pty|ltd|limited|inc|co|the)\b", " ", (name or "").lower())
    return re.sub(r"[^a-z0-9]+", " ", name).strip()


def assess(inv, seen):
    """Score the invoice out of 100 and list the reasons. Returns (score, level, notes, needs_review)."""
    score, notes, hard_problem = 100, [], False

    for label, key in (("supplier", "supplier"), ("invoice number", "invoice_no"),
                       ("date", "date"), ("total", "total")):
        if inv[key] is None:
            score -= 40
            notes.append(f"missing {label}")
            hard_problem = True

    # Arithmetic check: subtotal + GST should equal the total (a misread digit breaks this)
    verified = False
    if None not in (inv["subtotal"], inv["gst"], inv["total"]):
        expected = round(inv["subtotal"] + inv["gst"], 2)
        if abs(expected - inv["total"]) <= 0.02:
            verified = True
        else:
            score -= 35
            hard_problem = True
            notes.append(f"maths does not add up: subtotal ${inv['subtotal']:,.2f} + GST "
                         f"${inv['gst']:,.2f} = ${expected:,.2f}, but total reads ${inv['total']:,.2f}")

    if inv["method"] == "OCR":
        c = inv["ocr_conf"] or 0
        score -= 10 + (0 if c >= 90 else 25 if c >= 80 else 45)
        if verified:
            score = min(score + 15, 100)  # the arithmetic confirms the OCR read the money correctly
            notes.append(f"read from a photo or scan (OCR word confidence {c:.0f}%)")
        else:
            notes.append(f"read from a photo or scan (OCR word confidence {c:.0f}%), verify the figures")
        if ALWAYS_REVIEW_OCR:
            hard_problem = True

    if inv["total_conflict"]:
        score -= 30
        notes.append("more than one different total found")

    if inv["date"] and not (date.today() - timedelta(days=3650) <= inv["date"] <= date.today()):
        score -= 25
        notes.append("date looks unusual (future, or over 10 years old)")

    s = inv["supplier"] or ""
    if s and (len(s) > 50 or sum(ch.isalpha() for ch in s) < 0.5 * len(s)):
        score -= 15
        notes.append("supplier name looks odd")

    if inv["invoice_no"]:
        number = inv["invoice_no"].upper()
        by_supplier = ("supplier", clean_name(inv["supplier"]), number)
        by_amount = ("amount", number, None if inv["total"] is None else round(inv["total"], 2))
        if by_supplier in seen:
            first_file, first_total = seen[by_supplier]
            same_total = (inv["total"] is not None and first_total is not None
                          and abs(inv["total"] - first_total) <= 0.01)
            if same_total:
                score = min(score, 40)
                notes.append(f"duplicate of {first_file}")
            else:
                score = min(score, 55)
                notes.append(f"same supplier and invoice number as {first_file} but the total differs "
                             "or could not be read, check for an amended or misread invoice")
            hard_problem = True
        elif inv["total"] is not None and by_amount in seen:
            score = min(score, 55)
            hard_problem = True
            notes.append(f"same invoice number and total as {seen[by_amount]} but the supplier name differs, "
                         "possible duplicate")
        else:
            seen[by_supplier] = (inv["file"], inv["total"])
            if inv["total"] is not None:
                seen[by_amount] = inv["file"]

    score = max(score, 0)
    level = "High" if score >= HIGH_CONFIDENCE else "Medium" if score >= MEDIUM_CONFIDENCE else "Low"
    needs_review = hard_problem or level != "High"
    if not notes:
        notes.append("all checks passed" + (", including subtotal + GST = total" if verified else ""))
    elif verified:
        notes.append("subtotal + GST equals total")
    return score, level, notes, needs_review


# ------------------------------------------------------------ excel output
FILLS = {"High": "C6EFCE", "Medium": "FFEB9C", "Low": "FFC7CE"}


def style_sheet(ws, summary=False):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
    ws.freeze_panes = "A2"
    for i in range(1, ws.max_column + 1):
        letter = get_column_letter(i)
        ws.column_dimensions[letter].width = min(
            max(len(str(c.value or "")) for c in ws[letter]) + 3, 70)
    if not summary:
        for cell in ws["E"][1:]:
            cell.number_format = '"$"#,##0.00'
        for cell in ws["D"][1:]:
            cell.number_format = "dd/mm/yyyy"
        for cell in ws["G"][1:]:
            level = str(cell.value or "").split(" ")[0]
            if level in FILLS:
                cell.fill = PatternFill("solid", fgColor=FILLS[level])


def save_excel(good, review):
    everything = good + review
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Measure", "Value"])
    ws.append(["Invoices read", len(everything)])
    ws.append(["Ready to use (High confidence)", len(good)])
    ws.append(["Need a human to check", len(review)])
    ws.append(["Total value of ready invoices", sum(i["total"] for i in good)])
    ws["B5"].number_format = '"$"#,##0.00'
    ws.append([])
    ws.append(["Confidence", "Invoices"])
    for level in ("High", "Medium", "Low"):
        ws.append([level, sum(1 for i in everything if i["level"] == level)])
    style_sheet(ws, summary=True)
    for cell in ws[7]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
    for row, level in zip((8, 9, 10), ("High", "Medium", "Low")):
        ws[f"A{row}"].fill = PatternFill("solid", fgColor=FILLS[level])

    for name, items in (("Extracted", good), ("Needs review", review)):
        ws = wb.create_sheet(name)
        ws.append(HEADERS)
        for i in items:
            ws.append([i["file"], i["supplier"], i["invoice_no"], i["date"], i["total"],
                       i["method"], f'{i["level"]} ({i["score"]})', "; ".join(i["notes"])])
        style_sheet(ws)

    path = OUTPUT_FILE
    try:
        wb.save(path)
    except PermissionError:  # the old file is open in Excel
        path = OUTPUT_FILE.with_name(f"Invoice Results {datetime.now():%H%M%S}.xlsx")
        wb.save(path)
    return path


# ------------------------------------------------------------ opening the results
def open_results(path):
    """Open the Excel file in a normal sized window. Falls back to a plain open if that fails."""
    if EXCEL_WINDOW:
        try:
            import win32com.client  # needs: pip install pywin32
            excel = win32com.client.DispatchEx("Excel.Application")  # a separate Excel window
            excel.Visible = True
            workbook = excel.Workbooks.Open(str(Path(path).resolve()))
            excel.WindowState = -4143  # xlNormal (not maximised)
            excel.Left, excel.Top, excel.Width, excel.Height = EXCEL_WINDOW
            workbook.Activate()
            return
        except Exception as exc:
            print(f"(Could not set the Excel window size: {exc}. Opening normally.)")
    os.startfile(path)


# ------------------------------------------------------------ main
def main():
    if not INPUT_FOLDER.exists():
        INPUT_FOLDER.mkdir()
        print(f"Created '{INPUT_FOLDER}'. Put some invoices in it and run again.")
        return

    files = sorted(p for p in INPUT_FOLDER.iterdir() if p.suffix.lower() in SUPPORTED)
    if not files:
        print(f"No invoices found in '{INPUT_FOLDER}'.")
        return

    print(f"\nReading {len(files)} invoices...\n")
    good, review, seen = [], [], {}
    for f in files:
        try:
            inv = read_invoice(f)
            inv["score"], inv["level"], inv["notes"], needs_review = assess(inv, seen)
        except Exception as exc:
            if "tesseract" in str(exc).lower():
                exc = "Tesseract OCR is not installed, see the setup steps"
            inv = {"file": f.name, "supplier": None, "invoice_no": None, "date": None,
                   "total": None, "method": "error", "score": 0, "level": "Low",
                   "notes": [f"could not read file ({exc})"]}
            needs_review = True
        (review if needs_review else good).append(inv)

        status = "CHECK" if needs_review else "OK   "
        detail = inv["notes"][0] if needs_review else f"{inv['invoice_no']}  ${inv['total']:,.2f}"
        print(f"  {status}  {f.name:<24} {inv['level']:<6} {inv['score']:>3}   {detail}")

    path = save_excel(good, review)
    print(f"\nDone: {len(good)} ready, {len(review)} need checking.")
    print(f"Saved to: {path}\n")
    if sys.platform == "win32":
        time.sleep(OPEN_DELAY_SECONDS)
        open_results(path)


if __name__ == "__main__":
    main()