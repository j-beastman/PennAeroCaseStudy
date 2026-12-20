"""Streamlit app for Lisa: vendor acknowledgments vs. open POs, with the vendor's PDF beside every PO.

    streamlit run app.py

Loads ./data (PDFs + open_pos.csv + vendor_master.csv) automatically. Issues are shown first;
each PO shows our PO lines next to what the vendor confirmed, how the two were matched,
and the vendor's own PDF with the matched values highlighted so Lisa can check by eye.
"""
from __future__ import annotations

import tempfile
from collections import defaultdict
from pathlib import Path

import pandas as pd
import pymupdf
import streamlit as st

from reconcile import EUR_USD, HERE, evaluate, load_csv, reconcile
from workbook import write_workbook

DEFAULT_DATA = HERE / "data"
SEV_ICON = {0: "🔴", 1: "🔴", 2: "🟠", 3: "🟡", 4: "🟢"}
RED, YELLOW = (1, 0.55, 0.55), (1, 0.93, 0.3)
PDF_WIDTH = 850   # px; PDF page shown under the PO table

st.set_page_config(page_title="PO Confirmation Check", layout="wide")


# ---------------------------------------------------------------- data
@st.cache_resource(show_spinner="Reading vendor confirmations (scans are OCR'd)...")
def run(folder: str, rate: float, _stamp: float):
    d = Path(folder)
    conf = d / "confirmations" if (d / "confirmations").is_dir() else d
    xw = HERE / "config" / "pn_crosswalk.csv"
    res = reconcile(conf, d / "open_pos.csv", d / "vendor_master.csv", xw, rate)
    rows = [evaluate(pl, res) for pl in res.po_lines]
    vendors = {r["vendor_id"]: r for r in load_csv(d / "vendor_master.csv")}
    out = Path(tempfile.mkdtemp()) / "po_acknowledgment_reconciliation.xlsx"
    write_workbook(out, rows, res, vendors, load_csv(xw))
    pdf_paths = {p.name: p for p in conf.rglob("*") if p.suffix.lower() == ".pdf"}
    return res, rows, vendors, out.read_bytes(), pdf_paths


def folder_stamp(folder: Path) -> float:
    return max((p.stat().st_mtime for p in folder.rglob("*") if p.is_file()), default=0)


# ---------------------------------------------------------------- PDF with highlights
@st.cache_data(show_spinner=False)
def render(path: str, terms: tuple[tuple[str, bool], ...]) -> list[bytes]:
    """PNG of each page with every term highlighted (red if it's part of an issue)."""
    doc = pymupdf.open(path)
    pages = []
    for page in doc:
        for text, bad in terms:
            if not text or len(text) < 3:
                continue
            for rect in page.search_for(text):
                a = page.add_highlight_annot(rect)
                a.set_colors(stroke=RED if bad else YELLOW)
                a.update()
        pages.append(page.get_pixmap(dpi=110).tobytes("png"))
    return pages


def how_text(how: str) -> str:
    if how == "part number":
        return "Same part number on PO and confirmation"
    if how.startswith("crosswalk"):
        k, o = how.removeprefix("crosswalk ").split(" -> ")
        return f"Vendor's code {k} = our {o} (part-number crosswalk)"
    if how == "description":
        return "Description on confirmation matches PO description"
    return f"⚠ Best guess ({how.removeprefix('INFERRED ').strip('()')}) - please verify"


def fmt_qty(x):
    return "" if x is None or pd.isna(x) else f"{x:,.0f}"


def fmt_price(x):
    return "" if x is None or pd.isna(x) else f"${x:,.4f}"


def fmt_date(x):
    return "" if x is None or pd.isna(x) else f"{x:%m/%d/%Y}"



# ---------------------------------------------------------------- the checks we run (shown on the page)
CHECKS = [
    ("🔴", "Unknown PO", "Vendor confirmed a PO number that isn't on the open PO list (typo, closed PO, someone else's order)."),
    ("🔴", "Wrong vendor", "The document comes from a different vendor than the one the PO was placed with."),
    ("🔴", "Unreadable document", "PDF couldn't be read or isn't a known vendor layout. Needs a manual check."),
    ("🔴", "No acknowledgment", "No confirmation at all has been received for this PO."),
    ("🔴", "Extra line on confirmation", "The vendor confirmed an item we can't match to any line on the PO."),
    ("🔴", "Dropped line", "The vendor confirmed the PO but left this line off. It shows up later as a surprise short."),
    ("🔴", "No commitment", "Vendor said 'received' but gave no quantity or promise date."),
    ("🔴", "Quantity short / over", "Confirmed quantity differs from the ordered quantity (exact match required)."),
    ("🔴", "Late promise date", "Promise date is after our required date. Week ranges (KW 20-22) use the last day."),
    ("🟠", "Price change", "Confirmed unit price differs from the PO by more than 0.1% (1% for EUR after conversion)."),
    ("🟡", "Promise already passed", "The promise date was already in the past when the vendor sent the confirmation."),
    ("🟡", "Invoice, not an acknowledgment", "Vendor sent an invoice / 'shipped' notice instead of confirming. Check receiving."),
    ("🟡", "Missing price", "The vendor's confirmation states no price, so we can't check it. The PO price is assumed until they confirm."),
    ("🟡", "Part number guessed", "The vendor's part number isn't in the crosswalk, so the line was matched by price or position."),
]
NOT_FLAGGED = ("Shown as FYI, not flagged: split deliveries ('part 1 of 2', quantities added up), a revised confirmation replacing an earlier one, "
               "EUR prices converted to USD, and scanned PDFs read by OCR.")


def issues_for(r: dict) -> list[tuple[str, str, str]]:
    """Every issue on one PO line, named as in CHECKS."""
    out = []
    if r["status"] == "NO ACKNOWLEDGMENT":
        out.append(("🔴", "No acknowledgment", "nothing received from the vendor for this PO."))
    if r["status"] == "DROPPED":
        out.append(("🔴", "Dropped line", f"ordered {fmt_qty(r['qty_ordered'])} @ {fmt_price(r['po_price'])}, "
                                          f"needed {fmt_date(r['required'])}; not on the vendor's confirmation."))
    if r["status"] == "NO COMMITMENT":
        out.append(("🔴", "No commitment", "vendor acknowledged receipt but gave no quantity or date."))
    if r["qty_diff"]:
        out.append(("🔴", "Quantity short" if r["qty_diff"] < 0 else "Quantity over",
                    f"confirmed {fmt_qty(r['qty_conf'])} of {fmt_qty(r['qty_ordered'])} "
                    f"({r['qty_diff']:+,.0f})."))
    if r["days_late"]:
        out.append(("🔴", "Late promise date", f"promised {r['promise_text']} vs required {fmt_date(r['required'])} "
                                               f"({r['days_late']:.0f} days late)."))
    if r["price_diff_pct"]:
        out.append(("🟠", "Price change", f"confirmed {r['price_conf_orig']} vs PO {fmt_price(r['po_price'])} "
                                          f"({r['price_diff_pct']:+.1%}, ${r['price_impact']:+,.2f} on the line)."))
    chk = r.get("checks") or ""
    if "already past" in chk:
        out.append(("🟡", "Promise already passed", f"promised {fmt_date(r['promise'])}, but the confirmation "
                                                    f"is dated {fmt_date(r['ack_date'])}."))
    if "Missing information" in chk:
        out.append(("🟡", "Missing price", f"the confirmation states no price; PO price {fmt_price(r['po_price'])} "
                                           "assumed."))
    if "INVOICE" in chk:
        out.append(("🟡", "Invoice, not an acknowledgment", "vendor says the goods shipped; no confirmation on file."))
    if "inference" in chk:
        out.append(("🟡", "Part number guessed", f"vendor's {r['vendor_pn']} matched to our {r['our_pn']} by "
                                                 "price/position."))
    return out

# ---------------------------------------------------------------- sidebar
with st.sidebar:
    st.header("Data")
    folder = st.text_input("Folder with PDFs + open_pos.csv + vendor_master.csv", str(DEFAULT_DATA))
    rate = st.number_input("EUR -> USD rate", value=EUR_USD, step=0.001, format="%.3f")
    show_ok = st.checkbox("Show confirmed POs too", value=True)
    open_issues = st.checkbox("Open all details", value=False)

fp = Path(folder).expanduser()
if not (fp / "open_pos.csv").exists() or not (fp / "vendor_master.csv").exists():
    st.error(f"Couldn't find open_pos.csv and vendor_master.csv in {fp}")
    st.stop()

res, rows, vendors, xlsx, pdf_paths = run(str(fp), rate, folder_stamp(fp))
row_by_line = {(r["po"], r["line"]): r for r in rows}
pl_by_po = defaultdict(list)
for pl in res.po_lines:
    pl_by_po[pl.po_number].append(pl)
docs_by_po = defaultdict(list)
for a in res.acks:
    if a.po_number:
        docs_by_po[a.po_number].append(a)
sup = {old.file: new.file for old, new in res.superseded}

# ---------------------------------------------------------------- header
st.title("PO confirmation check")
df = pd.DataFrame(rows)
po_sev = df.groupby("po").severity.min()
n_issue_po = int((po_sev <= 2).sum()) + len(res.doc_issues)
c = st.columns([1, 1, 1, 1, 2])
c[0].metric("Open POs", df.po.nunique())
c[1].metric("Need action", n_issue_po)
c[2].metric("Worth a look", int((po_sev == 3).sum()))
c[3].metric("Confirmed clean", int((po_sev == 4).sum()))
c[4].download_button("⬇ Excel workbook", xlsx, "po_acknowledgment_reconciliation.xlsx", width="stretch",
                     mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.caption(f"{len(res.acks)} vendor PDFs read from {fp} · 🔴 action needed · 🟠 price only · "
           "🟡 worth a look · 🟢 matches the PO. Highlights on each PDF show the values we matched "
           "(red = the value that's wrong).")
with st.expander(f"What we check for ({len(CHECKS)} kinds of issue)"):
    st.dataframe(pd.DataFrame(CHECKS, columns=["", "Issue", "What it means"]), hide_index=True, width="stretch")
    st.caption(NOT_FLAGGED)


# ---------------------------------------------------------------- one PO
def po_block(po: str, ctx: str = ""):
    lines = pl_by_po[po]
    v = lines[0]
    r0 = [row_by_line[(po, pl.line_number)] for pl in lines]
    used = res.effective.get(po, [])

    # --- issues found, one bullet per issue, named after the catalogue at the top of the page
    found = [(r, icon, name, detail) for r in r0 for icon, name, detail in issues_for(r)]
    if found:
        st.markdown(f"**Issues found ({len(found)})**")
        st.markdown("\n".join(f"- {icon} **{name}** · line {r['line']} ({r['our_pn']}): {detail}"
                               for r, icon, name, detail in found))
        actions = [f"Line {r['line']}: {r['action']}" for r in r0 if r.get("action")]
        if actions:
            st.markdown("**What to do:**  \n" + "  \n".join(actions))
    else:
        st.success("No issues: every line matches the PO on quantity, price and date.")
    fyi = [f"Line {r['line']}: {r['info']}" for r in r0 if r.get("info")]
    if fyi:
        st.caption("FYI (not flagged): " + " · ".join(fyi))

    left, right = st.container(), st.container()   # stacked: PO table on top, vendor PDF below
    with left:
        tbl, bad_cells = [], []
        for i, (pl, r) in enumerate(zip(lines, r0)):
            hows = sorted({h for _, _, h in pl.matches})
            tbl.append({
                "Line": pl.line_number, "Our PN": pl.our_pn, "Description": pl.description,
                "Qty ordered": fmt_qty(pl.qty_ordered), "Qty confirmed": fmt_qty(r["qty_conf"]),
                "PO price": fmt_price(pl.unit_price),
                "Confirmed price": (r["price_conf_orig"] + (f" (= {fmt_price(r['price_conf_usd'])})"
                                    if r["price_conf_orig"].startswith("€") else ""))
                if r["price_conf_orig"] else ("not on PDF" if pl.matches else ""),
                "Required": fmt_date(pl.required_date),
                "Promised": (r["promise_text"] or "") if pl.matches else "",
                "Vendor's PN / code": r["vendor_pn"] or "",
                "How matched": "; ".join(how_text(h) for h in hows) if hows else "❌ Not on the vendor's confirmation",
                "Result": f"{SEV_ICON[r['severity']]} {r['status']}",
            })
            if r["qty_diff"]:
                bad_cells.append((i, "Qty confirmed"))
            if r["price_diff_pct"]:
                bad_cells.append((i, "Confirmed price"))
            if r["days_late"]:
                bad_cells.append((i, "Promised"))
            if not pl.matches:
                bad_cells.append((i, "How matched"))
            if pl.matches and not r["price_conf_orig"]:
                bad_cells.append((i, "Confirmed price"))
        t = pd.DataFrame(tbl)

        def style(_):
            s = pd.DataFrame("", index=t.index, columns=t.columns)
            for i, col in bad_cells:
                s.loc[i, col] = "background-color: #f8cbad; font-weight: bold"
            return s

        st.dataframe(t.style.apply(style, axis=None), hide_index=True, width="stretch")
        email = vendors.get(v.vendor_id, {}).get("ap_email", "")
        if used:
            st.caption(f"Matched to this PO because the vendor's document quotes **{po}** as the customer PO "
                       f"({', '.join(a.file for a in used)}). Vendor email: {email}")
        else:
            st.caption(f"No confirmation received for {po}. Vendor email: {email}")

    with right:
        docs = docs_by_po.get(po, [])
        if not docs:
            st.info("No vendor PDF received for this PO.")
            return
        labels = []
        for a in docs:
            tag = ("superseded by " + sup[a.file]) if a.file in sup else \
                  "used" if a in used else "not used"
            if a.doc_type == "invoice":
                tag = "invoice, " + tag
            labels.append(f"{a.file} ({tag})")
        tabs = st.tabs(labels) if len(docs) > 1 else [st.container()]
        for a, tab in zip(docs, tabs):
            with tab:
                terms = {(po, False)}
                for pl in lines:
                    r = row_by_line[(po, pl.line_number)]
                    for ack, l, _ in pl.matches:
                        if ack is not a:
                            continue
                        for txt in (l.vendor_pn, l.process_code):
                            terms.add((txt, False))
                        terms.add((fmt_qty(l.qty), bool(r["qty_diff"])))
                        if l.unit_price is not None:
                            terms.add((f"{l.unit_price:.4f}", bool(r["price_diff_pct"])))
                        terms.add((l.promise_text, bool(r["days_late"])))
                if a.ocr:
                    st.caption("Scanned document: values were read by OCR, so nothing is highlighted. Compare by eye.")
                for png in render(str(pdf_paths[a.file]), tuple(sorted(t for t in terms if t[0]))):
                    st.image(png, width=PDF_WIDTH)
                st.download_button("Open original PDF", pdf_paths[a.file].read_bytes(), a.file,
                                   mime="application/pdf", key=f"dl-{ctx}-{po}-{a.file}")


# ---------------------------------------------------------------- vendor-facing wording (for the email draft)
def ask(name: str, r: dict) -> str | None:
    q, p, req = fmt_qty(r["qty_ordered"]), fmt_price(r["po_price"]), fmt_date(r["required"])
    return {
        "No acknowledgment": f"We haven't received an order acknowledgment. Please send one.",
        "Dropped line": f"This line is missing from your acknowledgment. Please confirm {q} @ {p} by {req}.",
        "No commitment": f"You acknowledged the PO but gave no quantity or ship date. "
                         f"Please confirm {q} by {req}.",
        "Quantity short": f"You confirmed {fmt_qty(r['qty_conf'])} of {q}. Please confirm the remaining "
                          f"{-r['qty_diff']:,.0f} and when they will ship." if r["qty_diff"] else None,
        "Quantity over": f"You confirmed {fmt_qty(r['qty_conf'])} but we ordered {q}. Please correct.",
        "Late promise date": f"Your promise date ({r['promise_text']}) is after our required date {req}. "
                             "Can you meet that date or ship a partial?",
        "Price change": f"Your confirmed price {r['price_conf_orig']} differs from our PO price {p}. "
                        "Please honour the PO price or send a revised quote.",
        "Missing price": f"No price was stated. Please confirm our PO price of {p}.",
        "Promise already passed": f"The promise date {fmt_date(r['promise'])} had already passed when you "
                                  "confirmed. Has it shipped? Please send tracking or a new date.",
        "Invoice, not an acknowledgment": f"We received an invoice but no acknowledgment. Please confirm "
                                          "what shipped and when.",
    }.get(name)


def email_lines(its: list[dict]) -> list[str]:
    """One numbered item per PO line, combining every ask for that line."""
    by_line = defaultdict(list)
    for x in its:
        if x["ask"]:
            by_line[(x["po"], x["line"])].append(x)
    out = []
    for (po, line), xs in sorted(by_line.items(), key=lambda kv: (kv[0][0], kv[0][1] or 0)):
        r = row_by_line.get((po, line))
        if r is None:
            out.append(f"{po}: " + " ".join(x["ask"] for x in xs))
            continue
        vpn = r.get("vendor_pn")
        pn = r["our_pn"] + (f", your ref {vpn}" if vpn and vpn != r["our_pn"] else "")
        out.append(f"{po} line {line} ({pn}): " + " ".join(dict.fromkeys(x["ask"] for x in xs)))
    return out


def doc_issue_name(d: dict) -> str:
    i = d["issue"]
    if "not on the open PO list" in i:
        return "Unknown PO"
    if i.startswith("Document looks like"):
        return "Wrong vendor"
    if "could not be matched" in i:
        return "Extra line on confirmation"
    return "Unreadable document"


# ---------------------------------------------------------------- collect every issue as (vendor, po, line, name)
ICON = {n: i for i, n, _ in CHECKS}
ICON.update({"Quantity short": "🔴", "Quantity over": "🔴"})
items = []   # dicts: vendor, po, line, icon, name, detail, ask
for r in rows:
    for icon, name, detail in issues_for(r):
        items.append(dict(vendor=r["vendor"], vendor_id=r["vendor_id"], po=r["po"], line=r["line"], icon=icon,
                          name=name, detail=detail, ask=ask(name, r), sev=r["severity"]))
for d in res.doc_issues:
    name = doc_issue_name(d)
    vid = next((k for k, v in vendors.items() if v["vendor_name"] == d["vendor"]), "")
    items.append(dict(vendor=d["vendor"], vendor_id=vid, po=d["po"] or d["file"], line=None, icon=ICON.get(name, "🔴"),
                      name=name, detail=d["issue"], sev=0, doc=d,
                      ask=f"We received an acknowledgment for this PO number but can't find it as an open "
                          "order. Please check the PO number." if name == "Unknown PO" else None))
SEV_ORDER = {"🔴": 0, "🟠": 1, "🟡": 2}


def card(po: str, its: list[dict], ctx: str = ""):
    """Collapsed PO card: icon + PO, vendor, issues on their own lines; details + PDF inside."""
    worst = min(its, key=lambda x: SEV_ORDER[x["icon"]])["icon"] if its else "🟢"
    vendor = its[0]["vendor"] if its else pl_by_po[po][0].vendor_name
    names = list(dict.fromkeys(f"{x['name']}" + (f" (line {x['line']})" if x["line"] and len(pl_by_po.get(po, [])) > 1
                                                else "") for x in its))
    with st.container(border=True):
        st.markdown(f"{worst} **{po}**  \nVendor: {vendor}  \n"
                    + (f"Issue{'s' if len(names) > 1 else ''}: {'; '.join(names)}" if names else "Issue: none"))
        with st.expander("Details and vendor PDF", expanded=open_issues):
            doc = next((x["doc"] for x in its if x.get("doc")), None)
            if doc:
                st.error(f"{doc['issue']}  \n→ {doc['action']}")
                if doc["file"] in pdf_paths:
                    terms = tuple(sorted({(doc["po"], True)} if doc["po"] else set()))
                    for png in render(str(pdf_paths[doc["file"]]), terms):
                        st.image(png, width=PDF_WIDTH)
            else:
                po_block(po, ctx)


def by_po(its: list[dict]) -> dict[str, list[dict]]:
    g = defaultdict(list)
    for x in sorted(its, key=lambda x: (SEV_ORDER[x["icon"]], x["po"])):
        g[x["po"]].append(x)
    return g


# ---------------------------------------------------------------- page body
st.divider()
group = st.radio("Group issues by", ["Vendor", "Issue type", "PO (worst first)"], horizontal=True)
st.header(f"Needs your attention: {len(items)} issue(s) on {len({x['po'] for x in items})} PO(s)")

if group == "Vendor":
    vend = defaultdict(list)
    for x in items:
        vend[x["vendor"]].append(x)
    for vname, its in sorted(vend.items(), key=lambda kv: (min(SEV_ORDER[x["icon"]] for x in kv[1]), kv[0])):
        worst = min(its, key=lambda x: SEV_ORDER[x["icon"]])["icon"]
        email = vendors.get(its[0]["vendor_id"], {}).get("ap_email", "")
        st.subheader(f"{worst} {vname}")
        st.caption(f"{len(its)} issue(s) on {len({x['po'] for x in its})} PO(s) · {email}")
        asks = email_lines(its)
        if asks:
            with st.expander(f"✉ Draft email to {vname} ({len(asks)} item(s))"):
                body = (f"To: {email}\nSubject: Beacon Fasteners - open items on your order acknowledgments\n\n"
                        f"Hello,\n\nWe reviewed your recent order acknowledgments and need your help with the "
                        f"following:\n\n" + "\n".join(f"{i}. {a}" for i, a in enumerate(asks, 1))
                        + "\n\nThank you,\nLisa\nBeacon Fasteners Purchasing")
                st.code(body, language=None, wrap_lines=True)
                st.caption("Copy with the button at the top right of the box. Internal-only items "
                           "(e.g. part number guessed) are left out.")
        for po, pits in by_po(its).items():
            card(po, pits)
elif group == "Issue type":
    kinds = defaultdict(list)
    for x in items:
        kinds[x["name"]].append(x)
    order = [n for _, n, _ in CHECKS] + ["Quantity short", "Quantity over"]
    for name in sorted(kinds, key=lambda n: (SEV_ORDER[kinds[n][0]["icon"]], order.index(n) if n in order else 99)):
        its = kinds[name]
        st.subheader(f"{its[0]['icon']} {name} ({len(its)})")
        for po, pits in by_po(its).items():
            card(po, pits, ctx=name)
else:
    for po, pits in by_po(items).items():
        card(po, pits)

if show_ok:
    clean = sorted(p for p in pl_by_po if p not in {x["po"] for x in items})
    st.header(f"Confirmed: matches the PO ({len(clean)})")
    for p in clean:
        card(p, [])
