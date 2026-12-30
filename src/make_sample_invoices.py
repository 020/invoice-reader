"""Creates fake invoices in 'invoices_in' for demos. All data is invented.
Prints progress as it goes, so if something fails you can see exactly where."""
import random
import sys
import traceback
from pathlib import Path

OUT = Path("invoices_in")

INVOICES = [
    ("Westside Concrete Supplies", "INV-1001", "18/03/2024", "2,340.00"),
    ("Perth Plant Hire", "PH-2207", "02/04/2024", "1,150.50"),
    ("Swan Valley Fuel Co", "SVF-889", "15/04/2024", "612.75"),
    ("Westside Concrete Supplies", "INV-1001", "18/03/2024", "2,340.00"),  # duplicate
    ("Coastal Waste Services", "CW-4410", "29/04/2024", None),             # missing total
    ("Joondalup Tyres", "JT-0042", "06/05/2024", "480.00"),                # becomes a scan
]


def step(message):
    print(message, flush=True)


def make_pdf(path, supplier, inv, date, total, sub=None, gst=None):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Helvetica-Bold", 18)
    c.drawString(50, 780, supplier)
    c.setFont("Helvetica", 12)
    c.drawString(50, 750, "Tax Invoice")
    c.drawString(50, 720, f"Invoice No: {inv}")
    c.drawString(50, 700, f"Date: {date}")
    c.drawString(50, 640, "Goods and services as per order")
    if total:
        t = float(total.replace(",", ""))
        s = sub if sub is not None else round(t / 1.1, 2)
        gs = gst if gst is not None else round(t - s, 2)
        c.drawString(50, 620, f"Subtotal: ${s:,.2f}")
        c.drawString(50, 600, f"GST (10%): ${gs:,.2f}")
        c.drawString(50, 580, f"Total (inc GST): ${total}")
    c.save()


def render_page(pdf_path, resolution):
    """Render page 1 of a PDF to an image, and close the PDF straight away (Windows-safe)."""
    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        return pdf.pages[0].to_image(resolution=resolution).original.copy()


def main():
    step("Checking packages...")
    import pdfplumber  # noqa: F401
    import reportlab  # noqa: F401
    from docx import Document

    OUT.mkdir(exist_ok=True)
    step(f"Writing invoices to: {OUT.resolve()}")

    for i, (supplier, inv, date, total) in enumerate(INVOICES, 1):
        path = OUT / f"invoice_{i:02d}.pdf"
        make_pdf(path, supplier, inv, date, total)
        if i == len(INVOICES):  # turn the last one into a scan (image only PDF)
            scan = render_page(path, 200).convert("L")
            scan.save(path, "PDF", resolution=200)
        step(f"  made {path.name}")

    # A rotated, noisy "phone photo"
    tmp = OUT / "_tmp_photo.pdf"
    make_pdf(tmp, "Eastern Electrical Wholesale", "EEW-7782", "21/05/2024", "1,875.30")
    photo = render_page(tmp, 150).convert("RGB")
    try:
        tmp.unlink()
    except OSError:
        pass  # not important if Windows keeps the temp file for a moment
    photo = photo.rotate(2, expand=True, fillcolor="white")
    px = photo.load()
    random.seed(1)
    for _ in range(15000):
        px[random.randrange(photo.width), random.randrange(photo.height)] = (random.randint(0, 120),) * 3
    photo.save(OUT / "photo_invoice_07.jpg", quality=70)
    step("  made photo_invoice_07.jpg")

    # A Word invoice with the total inside a table
    doc = Document()
    for line in ("Hilltop Roofing Supplies", "Tax Invoice", "Invoice No: HRS-3321", "Date: 30/05/2024",
                 "Subtotal: $3,550.18", "GST (10%): $355.02"):
        doc.add_paragraph(line)
    t = doc.add_table(rows=1, cols=2)
    t.rows[0].cells[0].text = "Total (inc GST):"
    t.rows[0].cells[1].text = "$3,905.20"
    doc.save(OUT / "word_invoice_08.docx")
    step("  made word_invoice_08.docx")

    # A supplier whose own maths is wrong: 1,000.00 + 100.00 GST does not equal 1,010.00
    make_pdf(OUT / "invoice_09.pdf", "Darlington Hardware", "DH-5530", "22/05/2024", "1,010.00",
             sub=1000.00, gst=100.00)
    step("  made invoice_09.pdf")

    step(f"\nCreated 9 sample invoices in '{OUT.resolve()}'")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        print("\nSomething went wrong:\n", flush=True)
        traceback.print_exc()
        sys.exit(1)