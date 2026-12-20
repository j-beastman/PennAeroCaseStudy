# Beacon PO confirmation check

Reconciles vendor order-acknowledgment PDFs against the open PO list. The Streamlit app shows every issue (dropped lines, short quantities, price changes, late or missing promise dates, missing prices, unknown POs and more) grouped by vendor, with the vendor's own PDF highlighted beside our PO lines so the result can be checked by eye, a ready-to-copy draft email per vendor, and an Excel workbook export.

## Run

```
pip install -r requirements.txt
streamlit run app.py
```

Tesseract is needed for scanned PDFs (`brew install tesseract` on macOS; `packages.txt` installs it on Streamlit Community Cloud).

The sample data in `data/` (vendor PDFs, `open_pos.csv`, `vendor_master.csv`) loads automatically.

## Command line

```
python reconcile.py --confirmations data --open-pos data/open_pos.csv --vendors data/vendor_master.csv
```
