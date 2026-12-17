# Vendor Reco

Chrome app that reconciles a vendor's ledger statement with the SAP vendor ledger (FBL1N) and produces the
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

1. **Our books**: drop the SAP vendor line-items export (.xlsx/.xls/.csv). If the party is also a
   customer, add the customer account too (tick the sheet). Transfers between the two cancel out.
2. **Vendor's statement**: drop the vendor's PDF ledger(s) (Tally/Busy style) or Excel. Add all plants.
   Each file shows whether the lines read add up to the closing balance printed on the statement.
   Scanned PDF: use "Enter or paste the vendor's lines by hand".
3. **Reconcile** → review the Statement, Our books and Vendor lines tabs → **Download Excel**.

Mis-read vendor lines can be corrected on the Vendor lines tab (date, amounts, "Read as"), then click
Reconcile again. Remarks can be edited by clicking them; edited remarks go into the Excel file.

## Matching order

1. Opening balances (plus a line that exactly explains the opening difference)
2. Transfers between our own accounts (vendor ↔ customer)
3. Invoice / note number (normalised: `SP/002/26-27` = `SP/2/26-27`)
4. Amount on the nearest date: exact, rounding (setting), or net of SAP withholding tax
5. Difference equal to a standard TDS rate (0.1%, 1%, 2%, 5%, 10%) on the vendor's amount
6. One SAP document split over several lines vs one vendor entry, and vice versa
7. Combined payments (2 to 4 entries adding up) within the payment window
8. Unique amount on both sides, booked late (up to 200 days apart)
9. Amount difference fully explained by one vendor credit / debit note
10. Vendor TDS journals tied to TDS deducted by us (remark only)

Everything left becomes a reconciling item. Sign rule: balance per vendor (their Dr = we owe them)
\+ Add − Less = balance per SAP, so the statement always closes to zero; the real check is that the
vendor lines read agree with the vendor's printed closing balance.

## Files

- `app/engine.js` parsing and matching (no dependencies)
- `app/app.js` screen, editing, Excel export
- `app/index.html`, `app/sw.js`, `app/manifest.webmanifest` the installable Chrome app
- `app/lib/` pdf.js 3.11.174, SheetJS 0.18.5, ExcelJS 4.4.0 (kept locally for offline use)
- `serve.py`, `Start Vendor Reco.bat` local server on 127.0.0.1:8765
