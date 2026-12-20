"""Excel output. Kept separate so the reconciliation logic stays readable."""
from __future__ import annotations

from collections import Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FILL = {
    "High": "F8CBAD", "Medium": "FFE699", "Low": "DDEBF7",
    "DROPPED": "F8CBAD", "NO ACKNOWLEDGMENT": "F8CBAD", "NO COMMITMENT": "F8CBAD",
    "DISCREPANCY": "FFE699", "CONFIRMED - CHECK": "DDEBF7", "CONFIRMED": "C6EFCE",
    "DOCUMENT ISSUE": "F8CBAD",
}
PRIORITY = {1: "High", 2: "Medium", 3: "Low", 4: ""}
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="305496")


def _sheet(wb, title, cols, rows, fill_col=None, wrap=()):
    """cols: list of (header, key, width, number_format)"""
    ws = wb.create_sheet(title)
    ws.append([c[0] for c in cols])
    for c in ws[1]:
        c.font, c.fill = HEAD, HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        ws.append([r.get(c[1]) for c in cols])
    for i, (_, key, width, fmt) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
        for cell in ws[get_column_letter(i)][1:]:
            if fmt:
                cell.number_format = fmt
            cell.alignment = Alignment(wrap_text=key in wrap, vertical="top")
    if fill_col:
        idx = [c[1] for c in cols].index(fill_col) + 1
        for row in ws.iter_rows(min_row=2):
            color = FILL.get(row[idx - 1].value)
            if color:
                row[idx - 1].fill = PatternFill("solid", fgColor=color)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def write_workbook(path, rows, res, vendors, xwalk_rows):
    wb = Workbook()
    wb.remove(wb.active)
    email = {k: v.get("ap_email", "") for k, v in vendors.items()}
    D, M, Q, P = "mm/dd/yyyy", '"$"#,##0.00', "#,##0", '"$"#,##0.0000'

    # ---------------- 1. Action list: everything Lisa needs to touch today
    act = []
    for r in rows:
        if r["severity"] <= 3:
            act.append({**r, "priority": PRIORITY[r["severity"]], "email": email.get(r["vendor_id"], ""),
                        "what": r["issues"] or r["checks"],
                        "notes": " ".join(x for x in (r["checks"] if r["issues"] else "", r.get("info", "")) if x)})
    for d in res.doc_issues:
        vid = next((k for k, v in vendors.items() if v["vendor_name"] == d["vendor"]), "")
        act.append(dict(priority="High", severity=0, status="DOCUMENT ISSUE", vendor=d["vendor"],
                        email=email.get(vid, ""), po=d["po"], what=d["issue"], action=d["action"], source=d["file"]))
    act.sort(key=lambda r: (r["severity"], r.get("required") or datetime.max.date(), r.get("po") or ""))
    _sheet(wb, "Action List", [
        ("Priority", "priority", 9, None), ("Status", "status", 18, None), ("Vendor", "vendor", 24, None),
        ("Vendor email", "email", 26, None), ("PO", "po", 15, None), ("Line", "line", 6, None),
        ("Our PN", "our_pn", 15, None), ("What's wrong", "what", 60, None), ("Also note", "notes", 40, None),
        ("Suggested action", "action", 50, None), ("Required", "required", 11, D), ("Promise", "promise", 11, D),
        ("Qty ordered", "qty_ordered", 11, Q), ("Qty confirmed", "qty_conf", 11, Q),
        ("Price impact $", "price_impact", 13, M), ("Line value $", "line_value", 13, M),
        ("Source PDF", "source", 22, None), ("Done?", "done", 8, None), ("Lisa's notes", "lisa", 30, None),
    ], act, fill_col="priority", wrap=("what", "notes", "action"))

    # ---------------- 2. Every open PO line, side by side with the ack
    _sheet(wb, "All PO Lines", [
        ("Status", "status", 18, None), ("Vendor", "vendor", 24, None), ("PO", "po", 15, None),
        ("Line", "line", 6, None), ("Our PN", "our_pn", 15, None), ("Vendor PN on acknowledgment", "vendor_pn", 15, None),
        ("Matched by", "matched_by", 22, None), ("Description", "description", 34, None),
        ("Qty ordered", "qty_ordered", 11, Q), ("Qty confirmed", "qty_conf", 11, Q), ("Qty diff", "qty_diff", 9, Q),
        ("PO price", "po_price", 11, P), ("Acknowledged price (USD)", "price_conf_usd", 12, P),
        ("Acknowledged price as printed", "price_conf_orig", 13, None), ("Price diff %", "price_diff_pct", 10, "0.0%"),
        ("Price impact $", "price_impact", 12, M), ("Required", "required", 11, D), ("Promise", "promise", 11, D),
        ("Promise as printed", "promise_text", 18, None), ("Days late", "days_late", 8, "0"),
        ("Issues", "issues", 50, None), ("Check", "checks", 40, None), ("FYI", "info", 50, None), ("Acknowledgment date", "ack_date", 11, D),
        ("Vendor ref", "vendor_ref", 14, None), ("Source PDF", "source", 22, None),
        ("Line value $", "line_value", 12, M),
    ], rows, fill_col="status", wrap=("issues", "checks", "info"))

    # ---------------- 3. What was read from each PDF (audit trail)
    used = {a.file for docs in res.effective.values() for a in docs}
    sup = {old.file: new.file for old, new in res.superseded}
    bad = {d["file"]: d["issue"] for d in res.doc_issues}
    docrows = []
    for a in res.acks:
        use = ("Superseded by " + sup[a.file]) if a.file in sup else \
              ("Not used: " + bad[a.file]) if a.file in bad else "Used" if a.file in used else "Not used"
        base = dict(file=a.file, vendor_id=a.vendor_id, template=a.parser, ocr="Yes" if a.ocr else "",
                    po=a.po_number, doc_date=a.doc_date, vendor_ref=a.vendor_ref, doc_type=a.doc_type,
                    part=a.part, use=use, notes="; ".join(a.notes))
        if not a.lines:
            docrows.append(base)
        for l in a.lines:
            docrows.append({**base, "ln": l.line_no, "pn": l.vendor_pn or l.process_code, "desc": l.description,
                            "qty": l.qty, "price": l.unit_price, "cur": l.currency,
                            "promise": l.promise_date, "promise_text": l.promise_text})
    _sheet(wb, "Acknowledgment Documents", [
        ("Source PDF", "file", 20, None), ("Used?", "use", 30, None), ("Vendor", "vendor_id", 8, None),
        ("Template", "template", 11, None), ("OCR", "ocr", 5, None), ("Doc type", "doc_type", 15, None),
        ("Part", "part", 7, None), ("PO", "po", 15, None), ("Doc date", "doc_date", 11, D),
        ("Vendor ref", "vendor_ref", 13, None), ("Acknowledgment line", "ln", 7, None), ("PN / code as printed", "pn", 17, None),
        ("Description as printed", "desc", 32, None), ("Qty", "qty", 10, Q), ("Unit price", "price", 11, "#,##0.0000"),
        ("Cur", "cur", 5, None), ("Promise", "promise", 11, D), ("Promise as printed", "promise_text", 17, None),
        ("Notes", "notes", 50, None),
    ], docrows, wrap=("notes",))

    # ---------------- 4. Part-number crosswalk (the seed of a real cleanup)
    xw = [dict(r) for r in xwalk_rows] + res.new_xwalk
    _sheet(wb, "PN Crosswalk", [
        ("Vendor", "vendor_id", 8, None), ("Vendor PN", "vendor_pn", 16, None), ("Our PN", "our_pn", 15, None),
        ("Status", "status", 34, None), ("Note", "note", 70, None),
    ], xw, wrap=("note",))

    # ---------------- 5. Summary + how to read
    ws = wb.create_sheet("Summary", 0)
    ws["A1"] = "Vendor acknowledgment reconciliation"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Run {datetime.now():%m/%d/%Y %H:%M} · {len(res.acks)} PDFs read · {len(rows)} open PO lines · " \
               f"EUR converted at {res.eur_usd} USD/EUR"
    statuses = ["DROPPED", "NO ACKNOWLEDGMENT", "NO COMMITMENT", "DISCREPANCY", "CONFIRMED - CHECK", "CONFIRMED"]
    ws.append([])
    ws.append(["Vendor"] + statuses + ["Total lines", "Price impact $"])
    for c in ws[4]:
        c.font, c.fill = HEAD, HEAD_FILL
        c.alignment = Alignment(wrap_text=True)
    by_v = {}
    for r in rows:
        by_v.setdefault(r["vendor"], []).append(r)
    for v, rs in by_v.items():
        cnt = Counter(r["status"] for r in rs)
        ws.append([v] + [cnt[s] or None for s in statuses] + [len(rs), sum(r["price_impact"] or 0 for r in rs) or None])
    cnt = Counter(r["status"] for r in rows)
    ws.append(["TOTAL"] + [cnt[s] for s in statuses] + [len(rows), sum(r["price_impact"] or 0 for r in rows)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.cell(ws.max_row, len(statuses) + 3).number_format = M
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
        row[-1].number_format = M
    ws.append([])
    ws.append([f"Document issues (unknown PO, unreadable, unmatched lines): {len(res.doc_issues)}"])
    ws.append([f"Vendor part numbers inferred this run (see PN Crosswalk): {len(res.new_xwalk)}"])
    ws.append([])
    guide = [
        "HOW TO USE",
        "Action List - start here. Every line that needs a decision or an email, worst first. 'Done?' and notes columns are yours.",
        "All PO Lines - every open PO line next to what the vendor confirmed. Filter by Status.",
        "Acknowledgment Documents - exactly what was read from each PDF, and whether it was used. Use it to check the tool.",
        "PN Crosswalk - vendor part numbers mapped to ours. Confirm 'inferred' rows; add rows to config/pn_crosswalk.csv.",
        "",
        "STATUS MEANINGS",
        "DROPPED - the vendor acknowledged the PO but left this line off. Highest risk: shows up later as a surprise short.",
        "NO ACKNOWLEDGMENT - no acknowledgment at all for this PO in this batch.",
        "NO COMMITMENT - vendor said 'received' but gave no quantity or date.",
        "DISCREPANCY - quantity, price or promise date differs from the PO. 'High' if qty short or late; 'Medium' if price only.",
        "CONFIRMED - CHECK - matches the PO, but something deserves a glance (missing price, promise date already past, invoice instead of acknowledgment, inferred part number).",
        "CONFIRMED - matches the PO on quantity, price and date.",
        "",
        "RULES THE TOOL APPLIES",
        "Price tolerance 0.1% (1% for EUR after conversion). Promise later than required date = late. "
        "German week ranges (KW 20-22) are compared using the last day of the range.",
        "Split acknowledgments ('part 1 of 2') are added together. Otherwise, the latest acknowledgment for a PO "
        "supersedes earlier ones (e.g. QuickShip 'revised'). An invoice is used only when no acknowledgment exists.",
        "Vendors that don't print a price (Liberty, Continental) are flagged as missing information; the PO price is assumed until they confirm.",
    ]
    for g in guide:
        ws.append([g])
        if g.isupper():
            ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 32
    for i in range(2, len(statuses) + 4):
        ws.column_dimensions[get_column_letter(i)].width = 14
    wb.active = 0
    wb.save(path)
