import fitz
from app.main import lines_from_pdf, parse_invoice
from pathlib import Path

pdf = Path("wordpress-pdf-invoice-plugin-sample.pdf")
lines = lines_from_pdf(pdf.read_bytes())
print(parse_invoice(lines))
