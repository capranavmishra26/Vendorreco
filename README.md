# Vendor Reco

Chrome app that reconciles a vendor's ledger statement with the vendor's ledger in our books (SAP, Tally, Busy or other) and produces the
Add / Less reconciliation statement plus an Excel file in the usual layout.

## Open online

**https://capranavmishra26.github.io/Vendorreco/** (opens the app). In Chrome, click **Install app** at the
top right of the page to add it to the Start menu; it then also works offline. Files you drop in are
read inside Chrome and are never uploaded.

## Chrome app (load from a folder)

The folder **Vendor Reco Chrome App** is a ready-to-load Chrome app. It needs no Python and no internet.

1. Open `chrome://extensions` in Chrome and switch on **Developer mode** (top right).
2. Click **Load unpacked** and choose the folder `Vendor Reco Chrome App`.
3. Pin **Vendor Reco** from the puzzle-piece menu. Clicking its icon opens the app in a tab.

After changing anything in `app/`, run `python build_chrome_app.py`, then click the reload arrow on
the Vendor Reco card in `chrome://extensions`.

## Alternative: installable web app

1. Double-click **Start Vendor Reco.bat**. It opens the app at http://localhost:8765 in Chrome.
2. In Chrome click **Install app** (top right of the page), or use the install icon in the address bar
   (or the three-dot menu → Cast, save and share → Install page as app).
3. From then on, open **Vendor Reco** from the Start menu or desktop. It works offline. You need the .bat
   again only to pick up a new version of the app files.

Needs Python 3 (already installed) and Chrome. All files are read inside Chrome; nothing is uploaded.

## Using it

1. **Our books**: drop the vendor's ledger from our books: SAP line items (FBL1N), a Tally or Busy
   ledger, any other Dr / Cr ledger, or a list of invoices and payments, in Excel, CSV or PDF.
   The layout is detected; "Read as", "Swap Dr / Cr" and "Choose columns" are there if it guesses wrong. If the party is also a
   customer, add the customer account too (tick the sheet). Transfers between the two cancel out.
2. **Vendor's statement**: drop the vendor's PDF ledger(s) (Tally/Busy style) or Excel. Add all plants.
   Each file shows whether the lines read add up to the closing balance printed on the statement.
   An Excel of invoices and payments received (no running balance) is also read: the vendor's closing
   is then the balancing figure (opening + invoices − payments). Each Excel file has a "Read as" switch.
   Picture PDFs (scans, or an image printed with "Microsoft Print to PDF") are read by text recognition on this
   computer, a few seconds a page. Check the figures against the PDF; if a poor scan is not read, use
   "Enter or paste the vendor's lines by hand".
3. **Reconcile** → review the Statement (with Days old), Our books, Vendor lines, Letter and Checks tabs →
   **Download Excel** (Summary, Ledger, Vendor Ledger, Checks, Ageing, Confirmation Letter).

Mis-read vendor lines can be corrected on the Vendor lines tab (date, amounts, "Read as"), then click
Reconcile again. Remarks can be edited by clicking them; edited remarks go into the Excel file.

**Memory**: remarks you edit and "Read as" choices are remembered per vendor (SAP vendor code) on this
computer and carried into the next reco; items still open from the last reco are marked "b/f". The
Checks tab has a link to forget them.

**Letter tab**: a balance confirmation letter to the vendor listing the reconciling items, to copy into
an email or open in the mail program.

**Bulk reco** (button at the top): drop one FBL1N with many vendor accounts (or Tally ledgers, one per file or sheet) and all the vendors'
statements. Each statement is paired with an account by the account number in its file name, the vendor
name, or common amounts (other plants of the same vendor follow). Reconcile all gives one line per vendor;
Open loads a vendor into the main screen; Download all gives a Bulk Summary, All Open Items with ageing,
and one Summary sheet per vendor.

## Before matching

- Entries after the as-on date are left out.
- SAP clearing entries (nil lines, and clearing documents whose lines cancel out) are left out and
  listed on the Checks tab.

## Matching order

1. Opening balances (plus a line that exactly explains the opening difference)
2. Transfers between our own accounts (vendor ↔ customer)
3. Invoice / note number (normalised: `SP/002/26-27` = `SP/2/26-27`)
4. Same invoice serial once prefix / financial year are dropped (`26-27/UP/072` = `UP072`), amounts agreeing
5. Reversals: an entry and its exact reversal on the same side (same reference, or marked reversal /
   cancelled) net off
6. PO number (44xxxxxxxx / 45xxxxxxxx) or UTR / cheque / transaction number found on both sides
7. Amount on the nearest date: exact, rounding (setting), or net of SAP withholding tax
8. Difference equal to a standard rate on one side: TDS (0.1%, 1%, 2%, 5%, 10%), TCS charged by the
   vendor (0.1% / 0.075%), or GST on one side only (5%, 12%, 18%, 28%)
9. One SAP document split over several lines vs one vendor entry, and vice versa
10. Combined payments (2 to 4 entries adding up) within the payment window
11. Unique amount on both sides, booked late (up to 200 days apart)
12. Amount difference fully explained by one vendor credit / debit note
13. Vendor TDS journals tied to TDS deducted by us (remark only)

Everything left becomes a reconciling item. Unmatched entries that repeat the same reference and amount
are flagged as possible duplicates; our entries dated after the vendor statement's last date are shown
separately; each item shows how many days old it is. Sign rule: balance per vendor (their Dr = we owe them)
\+ Add − Less = balance per our books, so the statement always closes to zero; the real check is that the
vendor lines read agree with the vendor's printed closing balance.

## Files

- `app/engine.js` parsing and matching (no dependencies)
- `app/app.js` screen, editing, Excel export
- `app/index.html`, `app/sw.js`, `app/manifest.webmanifest` the installable Chrome app
- `app/lib/` pdf.js 3.11.174, SheetJS 0.18.5, ExcelJS 4.4.0 (kept locally for offline use)
- `app/lib/ocr/` Tesseract.js 7.0.0 with English data (Apache-2.0), for picture PDFs
- `serve.py`, `Start Vendor Reco.bat` local server on 127.0.0.1:8765
