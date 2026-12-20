#!/usr/bin/env python3
"""Reconcile vendor order acknowledgments (PDFs) against Beacon's open PO list.

Usage:
    python reconcile.py --confirmations /data/confirmations \
                        --open-pos /data/open_pos.csv \
                        --vendors /data/vendor_master.csv \
                        --out po_acknowledgment_reconciliation.xlsx

Output: one Excel workbook. Lisa starts on the "Action List" tab.
"""
from __future__ import annotations

import argparse
import csv
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from extract import Ack, AckLine, extract
from workbook import write_workbook

HERE = Path(__file__).resolve().parent
EUR_USD = 1.087          # rate Beacon's EUR POs appear to be priced at; override with --eur-usd
PRICE_TOL = 0.001        # 0.1% for USD prices
PRICE_TOL_FX = 0.01      # 1% when we had to convert currency


# ---------------------------------------------------------------- inputs
@dataclass
class POLine:
    po_number: str
    po_date: date
    vendor_id: str
    vendor_name: str
    line_number: int
    our_pn: str
    description: str
    qty_ordered: float
    unit_price: float
    required_date: date
    # filled by reconciliation
    matches: list[tuple[Ack, AckLine, str]] = field(default_factory=list)  # (ack, line, how matched)


def load_open_pos(path: Path) -> list[POLine]:
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [POLine(r["po_number"].strip(), date.fromisoformat(r["po_date"]), r["vendor_id"].strip(),
                       r["vendor_name"], int(r["line_number"]), r["our_pn"].strip(), r["our_description"],
                       float(r["qty_ordered"]), float(r["unit_price"]), date.fromisoformat(r["required_date"]))
                for r in csv.DictReader(f)]


def load_csv(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def norm(s: str | None) -> str:
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


# ---------------------------------------------------------------- reconciliation
@dataclass
class Result:
    po_lines: list[POLine]
    acks: list[Ack]
    effective: dict[str, list[Ack]]          # po -> acks actually used
    superseded: list[tuple[Ack, Ack]]        # (old, replaced_by)
    doc_issues: list[dict]                   # document-level problems (unknown PO, unreadable...)
    new_xwalk: list[dict]                    # vendor PNs we had to infer this run
    eur_usd: float


def choose_effective(acks: list[Ack]) -> tuple[list[Ack], list[tuple[Ack, Ack]]]:
    """Several docs for one PO:
       - split confirmations ('part 1 of 2') are all kept and summed;
       - otherwise the latest-dated acknowledgment/revision wins, older ones are superseded;
       - an invoice is only used if there is no acknowledgment at all."""
    real = [a for a in acks if a.doc_type != "invoice"] or acks
    if len(real) <= 1 or all(a.part for a in real):
        return real, []
    real = sorted(real, key=lambda a: (a.doc_date or date.min, a.doc_type == "revision"))
    latest = real[-1]
    return [latest], [(a, latest) for a in real[:-1]]


def to_usd(price: float | None, cur: str | None, eur_usd: float) -> float | None:
    if price is None:
        return None
    return price * eur_usd if cur == "EUR" else price


def reconcile(conf_dir: Path, open_pos: Path, vendors: Path, xwalk_path: Path, eur_usd: float) -> Result:
    po_lines = load_open_pos(open_pos)
    vendor_master = {r["vendor_id"]: r for r in load_csv(vendors)}
    xwalk = {(r["vendor_id"], r["vendor_pn"].strip()): r["our_pn"].strip() for r in load_csv(xwalk_path)}

    pdfs = sorted(p for p in conf_dir.rglob("*") if p.suffix.lower() == ".pdf")
    acks = [extract(p) for p in pdfs]

    by_po: dict[str, list[POLine]] = defaultdict(list)
    for pl in po_lines:
        by_po[pl.po_number].append(pl)

    doc_issues, new_xwalk = [], []
    acks_by_po: dict[str, list[Ack]] = defaultdict(list)
    for a in acks:
        vname = vendor_master.get(a.vendor_id or "", {}).get("vendor_name", "?")
        if a.error:
            doc_issues.append(dict(file=a.file, vendor=vname, po=a.po_number, issue=a.error,
                                   action="Open the PDF and reconcile by hand; tell us so we can add the template."))
            continue
        if a.po_number not in by_po:
            doc_issues.append(dict(file=a.file, vendor=vname, po=a.po_number,
                                   issue=f"Vendor acknowledged {a.po_number}, which is not on the open PO list.",
                                   action="Check for a typo'd/closed/cancelled PO or someone else's order before anything ships."))
            continue
        po_vendor = by_po[a.po_number][0].vendor_id
        if a.vendor_id != po_vendor:
            doc_issues.append(dict(file=a.file, vendor=vname, po=a.po_number,
                                   issue=f"Document looks like {vname} but the PO is with {by_po[a.po_number][0].vendor_name}.",
                                   action="Check which vendor actually holds this PO."))
            continue
        acks_by_po[a.po_number].append(a)

    effective, superseded = {}, []
    for po, docs in acks_by_po.items():
        eff, sup = choose_effective(docs)
        effective[po] = eff
        superseded += sup

    # ---- match ack lines to PO lines
    for po, docs in effective.items():
        lines = by_po[po]
        vid = lines[0].vendor_id
        pending: list[tuple[Ack, AckLine]] = [(a, l) for a in docs for l in a.lines]
        unmatched = []
        for a, l in pending:
            target, how = None, None
            keys = [k for k in (l.vendor_pn, l.process_code) if k]
            for k in keys:
                our = k if any(pl.our_pn == k for pl in lines) else xwalk.get((vid, k))
                if our:
                    cands = [pl for pl in lines if pl.our_pn == our]
                    target = next((pl for pl in cands if pl.line_number == l.line_no), cands[0] if cands else None)
                    how = "part number" if our == k else f"crosswalk {k} -> {our}"
                    if target:
                        break
            if not target and l.description:
                cands = [pl for pl in lines if norm(pl.description) == norm(l.description)]
                if cands:
                    target, how = cands[0], "description"
            if target:
                target.matches.append((a, l, how))
            else:
                unmatched.append((a, l))

        # ---- fallback for unknown vendor PNs: price (FX-adjusted), then line position, then "only one left"
        for a, l in unmatched:
            free = [pl for pl in lines if not pl.matches]
            p_usd = to_usd(l.unit_price, l.currency, eur_usd)
            tol = PRICE_TOL_FX if l.currency == "EUR" else PRICE_TOL
            target, how = None, None
            by_price = [pl for pl in free if p_usd and abs(p_usd - pl.unit_price) <= tol * pl.unit_price]
            if len(by_price) == 1:
                target, how = by_price[0], "INFERRED from price"
            elif l.line_no and any(pl.line_number == l.line_no for pl in free):
                target, how = next(pl for pl in free if pl.line_number == l.line_no), "INFERRED from line position"
            elif len(free) == 1:
                target, how = free[0], "INFERRED (only open line on PO)"
            if target:
                target.matches.append((a, l, how))
                if l.vendor_pn:
                    new_xwalk.append(dict(vendor_id=vid, vendor_pn=l.vendor_pn, our_pn=target.our_pn,
                                          status="NEW - inferred this run, please confirm",
                                          note=f"{how}; {a.file}"))
            else:
                doc_issues.append(dict(file=a.file, vendor=lines[0].vendor_name, po=po,
                                       issue=f"Acknowledgment line {l.vendor_pn or l.description} ({l.qty:,.0f} @ {l.unit_price}) "
                                             "could not be matched to any line on the PO.",
                                       action="Vendor may have added/substituted an item. Check and add to pn_crosswalk.csv."))

    # de-duplicate new crosswalk suggestions
    seen, uniq = set(), []
    for r in new_xwalk:
        if (r["vendor_id"], r["vendor_pn"]) not in seen:
            seen.add((r["vendor_id"], r["vendor_pn"]))
            uniq.append(r)

    return Result(po_lines, acks, effective, superseded, doc_issues, uniq, eur_usd)


# ---------------------------------------------------------------- line evaluation
def evaluate(pl: POLine, res: Result) -> dict:
    """Compare one PO line with what the vendor confirmed. Returns a flat row for Excel."""
    docs = res.effective.get(pl.po_number, [])
    row = dict(po=pl.po_number, line=pl.line_number, vendor_id=pl.vendor_id, vendor=pl.vendor_name,
               our_pn=pl.our_pn, description=pl.description, qty_ordered=pl.qty_ordered,
               po_price=pl.unit_price, required=pl.required_date, line_value=pl.qty_ordered * pl.unit_price,
               qty_conf=None, price_conf_usd=None, price_conf_orig=None, promise=None, promise_text=None,
               qty_diff=None, price_diff_pct=None, price_impact=None, days_late=None,
               vendor_pn=None, matched_by=None, source=None, vendor_ref=None, ack_date=None)
    todo = []
    issues, checks, info = [], [], []   # issues: discrepancy; checks: worth a look; info: FYI only

    if not docs:
        row.update(status="NO ACKNOWLEDGMENT", severity=1, issues="No acknowledgment received for this PO.",
                   checks="", action="Chase vendor for an acknowledgment.")
        return row
    if all(a.doc_type == "acknowledgment_no_schedule" for a in docs):
        row.update(status="NO COMMITMENT", severity=1, source=", ".join(a.file for a in docs),
                   vendor_ref=", ".join(a.vendor_ref or "" for a in docs), ack_date=max(a.doc_date for a in docs),
                   issues="Vendor acknowledged receipt but committed no quantity or date.", checks="",
                   action=f"Ask vendor for a promise date and quantity (needed by {pl.required_date:%m/%d/%Y}).")
        return row
    if not pl.matches:
        row.update(status="DROPPED", severity=1, source=", ".join(a.file for a in docs),
                   vendor_ref=", ".join(a.vendor_ref or "" for a in docs), ack_date=max(a.doc_date for a in docs),
                   issues=f"Line {pl.line_number} is on the PO but missing from the vendor's acknowledgment.",
                   checks="", action=f"Ask vendor to confirm line {pl.line_number} ({pl.our_pn}, "
                                     f"{pl.qty_ordered:,.0f} @ ${pl.unit_price:,.4f} by {pl.required_date:%m/%d/%Y}).")
        return row

    m_acks = {a.file: a for a, _, _ in pl.matches}
    lines = [l for _, l, _ in pl.matches]
    qty = sum(l.qty or 0 for l in lines)
    dates = [l.promise_date for l in lines if l.promise_date]
    promise = max(dates) if dates else None
    prices = {(l.unit_price, l.currency) for l in lines if l.unit_price is not None}
    price_orig, cur = (next(iter(prices)) if len(prices) == 1 else (None, None))
    price_usd = to_usd(price_orig, cur, res.eur_usd)

    row.update(qty_conf=qty, promise=promise,
               promise_text=" + ".join(l.promise_text or "" for l in lines),
               vendor_pn=", ".join(sorted({l.vendor_pn or l.process_code or "" for l in lines})),
               matched_by=", ".join(sorted({h for _, _, h in pl.matches})),
               source=", ".join(m_acks), vendor_ref=", ".join(a.vendor_ref or "" for a in m_acks.values()),
               ack_date=max(a.doc_date for a in m_acks.values() if a.doc_date))

    # quantity
    if qty != pl.qty_ordered:
        row["qty_diff"] = qty - pl.qty_ordered
        issues.append(f"Qty {'short' if qty < pl.qty_ordered else 'over'} by {abs(qty - pl.qty_ordered):,.0f} "
                      f"(confirmed {qty:,.0f} of {pl.qty_ordered:,.0f}).")
        todo.append(f"Ask for the other {pl.qty_ordered - qty:,.0f} (or a date for them), or amend the PO qty."
                    if qty < pl.qty_ordered else "Confirm the over-quantity is intended or have the vendor correct it.")
    if len(lines) > 1:
        info.append("Split delivery: " + "; ".join(f"{l.qty:,.0f} by {l.promise_text}" for l in lines) + ".")

    # price
    if len(prices) > 1:
        issues.append("Different prices on split confirmations.")
    elif price_orig is None:
        checks.append("Missing information: the confirmation states no price (PO price assumed).")
        todo.append(f"Ask vendor to confirm the PO price ${pl.unit_price:,.4f}.")
    else:
        row["price_conf_usd"] = round(price_usd, 4)
        row["price_conf_orig"] = f"{'€' if cur == 'EUR' else '$'}{price_orig:,.4f}"
        tol = PRICE_TOL_FX if cur == "EUR" else PRICE_TOL
        diff = (price_usd - pl.unit_price) / pl.unit_price
        if abs(diff) > tol:
            row["price_diff_pct"] = diff
            row["price_impact"] = (price_usd - pl.unit_price) * (qty or pl.qty_ordered)
            issues.append(f"Price {'up' if diff > 0 else 'down'} {abs(diff):.1%}: ${price_usd:,.4f} vs PO "
                          f"${pl.unit_price:,.4f} (${row['price_impact']:+,.2f} on this line).")
            todo.append(f"Ask vendor to honour the PO price ${pl.unit_price:,.4f}, or amend the PO before the invoice "
                        "arrives so AP isn't surprised.")
        if cur == "EUR":
            info.append(f"Priced in EUR ({price_orig:,.4f}); converted at {res.eur_usd} USD/EUR.")

    # date
    if promise is None:
        issues.append("No promise date given.")
    else:
        late = (promise - pl.required_date).days
        if late > 0:
            row["days_late"] = late
            issues.append(f"Promise {promise:%m/%d/%Y} is {late} day(s) after required {pl.required_date:%m/%d/%Y}.")
            if any("KW" in (l.promise_text or "") for l in lines):
                todo.append(f"Ask for a firm date inside {lines[0].promise_text} that meets {pl.required_date:%m/%d/%Y}.")
            else:
                todo.append(f"Ask vendor to pull in to {pl.required_date:%m/%d/%Y} (or ship a partial); "
                            "if not, warn planning.")
        if any("KW" in (l.promise_text or "") for l in lines):
            info.append(f"Vendor gave a week range ({lines[0].promise_text}); compared using its last day.")
        ack_dt = row["ack_date"]
        if ack_dt and promise < ack_dt:
            checks.append(f"Promise date {promise:%m/%d/%Y} was already past when the acknowledgment was sent "
                          f"({ack_dt:%m/%d/%Y}).")
            todo.append("Ask vendor whether it has actually shipped and get a real date.")

    # document-level soft flags
    for a in m_acks.values():
        if a.doc_type == "invoice":
            checks.append(f"{a.file} is an INVOICE ('goods shipped'), not an acknowledgment - no acknowledgment on file.")
            todo.append("Check receiving for this shipment; pass invoice to AP only once received.")
        if a.doc_type == "revision":
            info.append(f"Uses revised confirmation {a.file}; earlier one superseded.")
        if a.ocr:
            info.append(f"{a.file} was a scan read by OCR.")
    if any(h.startswith("INFERRED") for _, _, h in pl.matches):
        checks.append("Vendor part number matched by inference.")
        todo.append("Confirm the part-number mapping on the PN Crosswalk tab.")

    if issues:
        row.update(status="DISCREPANCY", severity=1 if (row["qty_diff"] or row["days_late"]) else 2,
                   action=" ".join(dict.fromkeys(todo)))
    elif checks:
        row.update(status="CONFIRMED - CHECK", severity=3, action=" ".join(dict.fromkeys(todo)))
    else:
        row.update(status="CONFIRMED", severity=4, action="")
    row["issues"] = " ".join(issues)
    row["checks"] = " ".join(checks)
    row["info"] = " ".join(info)
    return row


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--confirmations", default="/data/confirmations", type=Path)
    ap.add_argument("--open-pos", default="/data/open_pos.csv", type=Path)
    ap.add_argument("--vendors", default="/data/vendor_master.csv", type=Path)
    ap.add_argument("--crosswalk", default=HERE / "config" / "pn_crosswalk.csv", type=Path)
    ap.add_argument("--eur-usd", default=EUR_USD, type=float)
    ap.add_argument("--out", default="po_acknowledgment_reconciliation.xlsx", type=Path)
    args = ap.parse_args()

    res = reconcile(args.confirmations, args.open_pos, args.vendors, args.crosswalk, args.eur_usd)
    rows = [evaluate(pl, res) for pl in res.po_lines]
    vendors = {r["vendor_id"]: r for r in load_csv(args.vendors)}
    write_workbook(args.out, rows, res, vendors, load_csv(args.crosswalk))

    counts = defaultdict(int)
    for r in rows:
        counts[r["status"]] += 1
    print(f"Read {len(res.acks)} PDFs, {len(rows)} open PO lines -> {args.out}")
    for k in ["DROPPED", "NO ACKNOWLEDGMENT", "NO COMMITMENT", "DISCREPANCY", "CONFIRMED - CHECK", "CONFIRMED"]:
        print(f"  {k:<18} {counts[k]}")
    print(f"  document issues    {len(res.doc_issues)}")
    print(f"  new PN mappings    {len(res.new_xwalk)}")


if __name__ == "__main__":
    main()
