# Invoice Reader

Stop typing invoices into Excel. Put a folder of invoices in, get one spreadsheet back, with anything doubtful set aside for a person to check.

![Demo: invoices being turned into a spreadsheet](docs/demo.gif)

Built with Python, pdfplumber, Tesseract OCR and openpyxl. All sample invoices are made up.

## What it does

- Reads PDFs, scans, photos, Word and text files.
- Pulls out the supplier, invoice number, date and total.
- Checks that subtotal + GST equals the total, and looks for duplicates, missing fields and odd dates.
- Scores each invoice. Clean ones go to the **Extracted** sheet, the rest go to **Needs review** with the reason.
- Adds a **Summary** sheet with counts and the total value of ready invoices.

## Setup

1. Install Python 3.
2. Install [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) (needed for scans and photos). Windows installers are linked from its [wiki](https://github.com/UB-Mannheim/tesseract/wiki).
3. Install the packages:

```bash
pip install -r requirements.txt
```

## Run the demo

From the project folder:

```bash
python src/invoice_reader.py
```

On Windows you can also double-click `run_demo.bat` (Python needs to be on your PATH). Results are saved to `Invoice Results.xlsx`.

The 9 sample invoices include deliberate problems: a duplicate, a missing total, a supplier whose maths is wrong and a noisy phone photo. To recreate them, run `python src/make_sample_invoices.py`.

## Using your own invoices

Add them to `invoices_in/`. Git ignores anything there apart from the samples. The patterns that find each field are at the top of `src/invoice_reader.py` and assume Australian style invoices (day first dates, GST), so they may need adjusting for your layouts.

## Limits

- The supplier is taken from the first line of the invoice.
- OCR can misread poor photos, so check anything in **Needs review**.
- Line items are not extracted.

## Project layout

```
src/            the invoice reader and the sample invoice generator
invoices_in/    made-up sample invoices
docs/           demo recording
```

## Need this for your business?

Contact: contact@020analytics.com

## Licence

MIT
