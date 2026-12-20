"""PDF -> structured order-acknowledgment records.

One small deterministic parser per vendor template. Each parser returns an Ack:
header fields (PO, doc date, vendor ref, doc type) + a list of AckLines.
Scanned PDFs (no text layer) are OCR'd with Tesseract first.

If no parser recognises a document, it is NOT guessed at: it is reported
as "needs manual review" so Lisa sees it rather than it disappearing.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

import pymupdf

PO_RE = re.compile(r"PO-\d{10}")


@dataclass
class AckLine:
    line_no: int | None          # vendor's line/position number (may be None)
    vendor_pn: str | None        # PN exactly as printed (may be vendor's own PN)
    description: str | None
    qty: float | None
    unit_price: float | None     # in `currency`
    currency: str | None         # "USD", "EUR" or None if no price printed
    promise_date: date | None    # date used for comparison (latest day if a range)
    promise_text: str | None     # date exactly as printed (e.g. "KW 20-22 / 2026")
    process_code: str | None = None


@dataclass
class Ack:
    file: str
    vendor_id: str | None
    parser: str
    po_number: str | None
    doc_date: date | None
    vendor_ref: str | None
    doc_type: str = "acknowledgment"   # acknowledgment | revision | invoice | acknowledgment_no_schedule
    part: str | None = None            # e.g. "1 of 2" for split confirmations
    ocr: bool = False
    lines: list[AckLine] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    error: str | None = None


# ---------------------------------------------------------------- helpers
def num(s: str | None) -> float | None:
    if s is None:
        return None
    s = s.replace("$", "").replace("€", "").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def us_date(s: str | None) -> date | None:
    try:
        return datetime.strptime(s.strip(), "%m/%d/%Y").date() if s else None
    except ValueError:
        return None


def de_date(s: str) -> tuple[date | None, str]:
    """German dates: '13.06.2026' or calendar-week ranges 'KW 20-22 / 2026'.
    For a week range we compare against the LAST day of the last week
    (conservative: that is the latest the vendor has committed to)."""
    s = s.strip()
    m = re.match(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", s)
    if m:
        d, mo, y = map(int, m.groups())
        return date(y, mo, d), s
    m = re.match(r"KW\s*(\d{1,2})(?:\s*-\s*(\d{1,2}))?\s*/\s*(\d{4})", s)
    if m:
        last_wk = int(m.group(2) or m.group(1))
        y = int(m.group(3))
        return date.fromisocalendar(y, last_wk, 7), s
    return None, s


def pdf_text(path: Path) -> tuple[str, bool]:
    """Return (text, used_ocr). Falls back to OCR when there is no text layer."""
    doc = pymupdf.open(path)
    text = "\n".join(p.get_text() for p in doc)
    if text.strip():
        return text, False
    import pytesseract
    from PIL import Image
    pages = []
    for p in doc:
        pix = p.get_pixmap(dpi=300)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        pages.append(pytesseract.image_to_string(img, config="--psm 6"))
    return "\n".join(pages), True


def tokens(text: str) -> list[str]:
    return [t.strip() for t in text.splitlines() if t.strip()]


def grab(pattern: str, text: str, flags=0) -> str | None:
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else None


def table_rows(toks: list[str], last_header: str, width: int) -> list[list[str]]:
    """Template tables come out of the PDF one cell per text line.
    Start after the last header cell and read fixed-width rows while the
    first cell is a line number."""
    try:
        i = toks.index(last_header) + 1
    except ValueError:
        return []
    rows = []
    while i + width <= len(toks) and toks[i].isdigit():
        rows.append(toks[i:i + width])
        i += width
    return rows


# ---------------------------------------------------------------- parsers
def parse_apex(text, toks, ack):
    ack.po_number = grab(r"Customer PO:\s*(PO-\d+)", text)
    ack.doc_date = us_date(grab(r"Acknowledgment Date:\s*([\d/]+)", text))
    ack.vendor_ref = grab(r"Apex Order #:\s*(\S+)", text)
    for ln, pn, desc, qty, price, prom in table_rows(toks, "Promise Date", 6):
        ack.lines.append(AckLine(int(ln), pn, desc, num(qty), num(price), "USD",
                                 us_date(prom), prom))


def parse_heritage(text, toks, ack):
    ack.po_number = grab(r"Your reference:\s*(PO-\d+)", text)
    ack.doc_date = us_date(grab(r"Issued:\s*([\d/]+)", text))
    ack.vendor_ref = grab(r"SO #\s*(\S+)", text)
    for ln, pn, desc, qty, price, prom in table_rows(toks, "Promise", 6):
        ack.lines.append(AckLine(int(ln), pn, None, num(qty), num(price), "USD",
                                 us_date(prom), prom))
    ack.notes.append("Heritage prints its own part numbers")


def parse_ostmark(text, toks, ack):
    ack.po_number = grab(r"Your PO:\s*(PO-\d+)", text)
    ack.doc_date, _ = de_date(grab(r"Date:\s*([\d.]+)", text) or "")
    ack.vendor_ref = grab(r"Auftrag-Nr\.:\s*(\S+)", text)
    for ln, pn, desc, qty, price, prom in table_rows(toks, "Liefertermin", 6):
        d, raw = de_date(prom)
        ack.lines.append(AckLine(int(ln), pn, None, num(qty), num(price), "EUR", d, raw))
    ack.notes.append("Prices in EUR; Ostmark prints its own part numbers for some items")


def parse_liberty(text, toks, ack):
    ack.po_number = grab(r"PO Reference:\s*(PO-\d+)", text)
    ack.part = grab(r"PO Reference:\s*PO-\d+\s*\(part\s+([^)]+)\)", text)
    ack.doc_date = us_date(grab(r"\nDate:\s*([\d/]+)", text))
    ack.vendor_ref = grab(r"Process Order #:\s*(\S+)", text)
    # rows: description, quantity, process code, promise date (no line numbers, no prices)
    if "Promise Date" in toks:
        i = toks.index("Promise Date") + 1
        while i + 4 <= len(toks) and num(toks[i + 1]) is not None and us_date(toks[i + 3]):
            desc, qty, proc, prom = toks[i:i + 4]
            ack.lines.append(AckLine(None, None, desc, num(qty), None, None,
                                     us_date(prom), prom, process_code=proc))
            i += 4
    if not ack.lines:
        ack.doc_type = "acknowledgment_no_schedule"
        ack.notes.append("Receipt acknowledged but no quantity/date committed")
    ack.notes.append("Liberty does not print prices")


def parse_continental(text, toks, ack):
    # usually a scan: OCR text, so patterns are deliberately loose
    ack.po_number = grab(r"Customer PO:\s*(PO-\s?\d{10})", text)
    if ack.po_number:
        ack.po_number = ack.po_number.replace(" ", "")
    ack.doc_date = us_date(grab(r"\bDate:\s*([\d/]{8,10})", text))
    ack.vendor_ref = grab(r"Continental WO:\s*(\S+)", text)
    desc = grab(r"Description:\s*(.+)", text)
    if desc:
        desc = re.sub(r"\bper [Il1]b\b", "per lb", desc)  # OCR reads 'lb' as 'Ib'
    qty = num(grab(r"Quantity:\s*([\d,]+)", text))
    prom_raw = grab(r"Promise:\s*([\d/]{8,10})", text)
    if qty is not None or prom_raw:
        ack.lines.append(AckLine(1, None, desc, qty, None, None, us_date(prom_raw), prom_raw))
    ack.notes.append("Continental does not print prices")


def parse_quickship(text, toks, ack):
    subj = grab(r"Subject:\s*(.+)", text) or ""
    ack.po_number = grab(r"(PO-\d{10})", subj) or grab(r"(PO-\d{10})", text)
    ack.doc_date = us_date(grab(r"\nDate:\s*([\d/]+)", text))
    s = subj.lower()
    if "invoice" in s:
        ack.doc_type = "invoice"
        ack.notes.append("Vendor sent an INVOICE, not an acknowledgment")
    elif "revised" in s or "disregard" in text.lower():
        ack.doc_type = "revision"
        ack.notes.append("Revised confirmation: supersedes earlier ones for this PO")
    for i, m in enumerate(re.finditer(
            r"^(\S+)\s+qty\s+([\d,]+)\s*@\s*\$([\d.,]+)\s*ea\s+ship\s+([\d/]+)", text, re.M), 1):
        pn, qty, price, prom = m.groups()
        ack.lines.append(AckLine(None, pn, None, num(qty), num(price), "USD", us_date(prom), prom))


# vendor_id -> (signature regex, parser). Detected from document content, not filename.
TEMPLATES = [
    ("V001", r"APEX BAR & TUBE", parse_apex),
    ("V002", r"Heritage\s+Cold\s+Heading", parse_heritage),
    ("V003", r"Liberty\s+Surface\s+Finishing", parse_liberty),
    ("V004", r"CONTINENTAL QUALITY HEAT TREAT", parse_continental),
    ("V005", r"Ostmark\s+Werkzeug", parse_ostmark),
    ("V006", r"quickship-ind\.com|QuickShip Industrial", parse_quickship),
]


def extract(path: Path) -> Ack:
    try:
        text, ocr = pdf_text(path)
    except Exception as e:  # unreadable/corrupt PDF
        return Ack(path.name, None, "none", None, None, None, error=f"Could not read PDF: {e}")
    toks = tokens(text)
    for vid, sig, fn in TEMPLATES:
        if re.search(sig, text, re.I):
            ack = Ack(path.name, vid, fn.__name__.removeprefix("parse_"), None, None, None, ocr=ocr)
            try:
                fn(text, toks, ack)
            except Exception as e:
                ack.error = f"Parser error: {e}"
            if not ack.po_number:
                ack.error = ack.error or "No PO number found"
            elif not ack.lines and ack.doc_type != "acknowledgment_no_schedule":
                ack.error = ack.error or "No line items found"
            return ack
    po = PO_RE.search(text)
    return Ack(path.name, None, "none", po.group(0) if po else None, None, None, ocr=ocr,
               error="Unrecognised vendor template - needs manual review")
