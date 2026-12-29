import base64
import os
import re
from datetime import datetime
from typing import Dict, List

import fitz
from fastapi import FastAPI, Header, HTTPException
from fastapi.responses import PlainTextResponse
from pydantic import BaseModel, Field

app = FastAPI(title="Invoice Extractor API", version="1.0.0")

API_KEY = os.getenv("API_KEY", "")
MAX_PDF_BYTES = int(os.getenv("MAX_PDF_BYTES", "3000000"))

class ExtractRequest(BaseModel):
    filename: str = "invoice.pdf"
    file_base64: str = Field(..., description="Base64-encoded PDF bytes")

def clean(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip()

def lines_from_pdf(pdf_bytes: bytes) -> List[str]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        text = "\n".join(page.get_text("text") for page in doc)
    finally:
        doc.close()
    return [clean(x) for x in text.splitlines() if clean(x)]

def after_label(lines: List[str], label: str) -> str:
    for i, line in enumerate(lines):
        if line.lower().rstrip(":") == label.lower().rstrip(":"):
            if i + 1 < len(lines):
                return lines[i + 1]
        # Also supports "Label: value" on one line.
        m = re.match(rf"^{re.escape(label)}\s*:?\s+(.+)$", line, re.I)
        if m:
            return clean(m.group(1))
    return ""

def block_after(lines: List[str], heading: str, stop_labels: List[str], limit: int = 8) -> List[str]:
    start = next((i for i, x in enumerate(lines) if x.lower() == heading.lower()), None)
    if start is None:
        return []
    out = []
    for x in lines[start + 1:]:
        if any(x.lower().rstrip(":") == s.lower().rstrip(":") for s in stop_labels):
            break
        if x.lower() in {"invoice", "paid"} or x.lower().startswith("page "):
            continue
        out.append(x)
        if len(out) >= limit:
            break
    return out

def money_values(s: str) -> List[float]:
    vals=[]
    for m in re.findall(r"(?<!\w)\$?\s*(-?\d[\d,]*\.\d{2})", s):
        try: vals.append(float(m.replace(",", "")))
        except ValueError: pass
    return vals

def parse_invoice(lines: List[str]) -> Dict[str, str]:
    inv = after_label(lines, "Invoice Number")
    order = after_label(lines, "Order Number")
    inv_date = after_label(lines, "Invoice Date")
    due_date = after_label(lines, "Due Date")
    total_due = after_label(lines, "Total Due")

    from_block = block_after(lines, "From:", ["Invoice Number", "Order Number", "Invoice Date", "Due Date", "Total Due"], 8)
    to_block = block_after(lines, "To:", ["Hrs/Qty", "Service", "Rate/Price"], 8)

    # Supplier/customer block parsing: keep all address lines together.
    supplier_name = from_block[0] if from_block else ""
    supplier_email = next((x for x in from_block if re.search(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", x)), "")
    supplier_address = " | ".join(x for x in from_block[1:] if x != supplier_email)
    customer_name = to_block[0] if to_block else ""
    customer_email = next((x for x in to_block if re.search(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", x)), "")
    customer_address = " | ".join(x for x in to_block[1:] if x != customer_email)

    subtotal = ""
    tax = ""
    total = total_due
    for i, line in enumerate(lines):
        low=line.lower()
        if low == "sub total" and i+1 < len(lines):
            subtotal = lines[i+1]
        elif low == "tax" and i+1 < len(lines):
            tax = lines[i+1]
        elif low == "total" and i+1 < len(lines):
            total = lines[i+1]

    # Best-effort extraction of first line item from a common invoice table.
    qty = description = rate = adjustment = ""
    if "Hrs/Qty" in lines:
        idx = lines.index("Hrs/Qty")
        tail = lines[idx+1:]
        qty = next((x for x in tail[:8] if re.fullmatch(r"\d+(?:\.\d+)?", x)), "")
        desc_idx = next((j for j,x in enumerate(tail[:12]) if x and not x.startswith("$") and "%" not in x and not re.fullmatch(r"\d+(?:\.\d+)?", x) and x.lower() not in {"service","rate/price","adjust","sub total"}), None)
        if desc_idx is not None:
            description = tail[desc_idx]
        # The first currency after the item header is normally the line rate.
        first_currency = next((x for x in tail[:15] if re.search(r"\$\s*\d", x)), "")
        rate = first_currency
        adjustment = next((x for x in tail[:15] if re.fullmatch(r"\d+(?:\.\d+)?%", x)), "0%")

    bank_idx = next((i for i,x in enumerate(lines) if "Bank" in x), None)
    bank_info = " | ".join(lines[bank_idx:bank_idx+3]) if bank_idx is not None else ""
    notes = next((x for x in lines if "Payment is due" in x), "")

    cells = {
        "B8": inv, "B9": order, "B10": inv_date, "B11": due_date,
        "B12": total_due or total,
        "F8": supplier_name, "F9": supplier_address, "F10": supplier_email,
        "F11": customer_name, "F12": customer_address,
        "A16": qty, "B16": description, "C16": rate, "D16": adjustment,
        "E28": subtotal, "E29": tax, "B33": bank_info, "B34": notes,
    }
    return {k:v for k,v in cells.items() if v}

def plain_cell_response(cells: Dict[str,str]) -> str:
    # Tab-separated address/value pairs; values are flattened to keep the Excel VBA client simple.
    rows=[]
    for address, value in cells.items():
        value = str(value).replace("\t", " ").replace("\r", " ").replace("\n", " | ")
        rows.append(f"{address}\t{value}")
    return "\n".join(rows)

@app.get("/health")
def health():
    return {"status":"ok"}

@app.post("/extract", response_class=PlainTextResponse)
def extract(req: ExtractRequest, authorization: str = Header(default="")):
    if not API_KEY:
        raise HTTPException(status_code=503, detail="Server API_KEY is not configured.")
    if authorization != f"Bearer {API_KEY}":
        raise HTTPException(status_code=401, detail="Invalid API key.")
    try:
        pdf_bytes = base64.b64decode(req.file_base64, validate=True)
    except Exception:
        raise HTTPException(status_code=400, detail="file_base64 is not valid base64.")
    if len(pdf_bytes) > MAX_PDF_BYTES:
        raise HTTPException(status_code=413, detail="PDF is larger than the configured upload limit.")
    if not pdf_bytes.startswith(b"%PDF"):
        raise HTTPException(status_code=400, detail="The uploaded file does not look like a PDF.")
    try:
        lines = lines_from_pdf(pdf_bytes)
        if not lines:
            raise HTTPException(status_code=422, detail="No selectable text found. This PDF may need OCR.")
        cells = parse_invoice(lines)
        if not cells:
            raise HTTPException(status_code=422, detail="Text was found, but no invoice fields could be mapped.")
        return plain_cell_response(cells)
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Could not process PDF: {type(exc).__name__}: {exc}")
