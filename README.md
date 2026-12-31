# Customer Reco

Chrome app that reconciles a customer's ledger of our account (PDF or Excel) with the SAP customer ledger and
produces the Add / Less reconciliation statement, both ledgers' summary, annexures and an Excel file.
It uses the same matching logic as Vendor Reco, turned round for a customer: our invoice is a credit in the
customer's books, their payment / debit note / TDS a debit.

## Open it

**Installable web app (recommended)**

1. Double-click **Start Customer Reco.bat**. It opens the app at http://localhost:8771 in Chrome.
2. In Chrome click **Install app** (top right of the page), or the install icon in the address bar
   (or the three-dot menu → Cast, save and share → Install page as app).
3. From then on open **Customer Reco** from the Start menu or desktop. It works offline. You need the .bat
   again only to pick up a new version of the app files.

**Chrome extension (load from a folder)**

1. Run `python build_chrome_app.py` (creates the folder **Customer Reco Chrome App**).
2. Open `chrome://extensions`, switch on **Developer mode**, click **Load unpacked**, choose that folder.
3. Pin **Customer Reco** from the puzzle-piece menu; its icon opens the app in a tab.

**Online (GitHub Pages)**: run `python build_github_site.py` and upload everything in **GitHub upload** to the
top of a GitHub Pages repository; the page then offers **Install app** like the local one.

Needs Python 3 (for the local server) and Chrome. All files are read inside Chrome; nothing is uploaded.

## Using it

1. **Our books**: drop the SAP customer ledger (Customer / Doc Type / Posting Date / Particulars / Doc No /
   Doc Date / Debit / Credit layout, or an FBL5N export with Amount in Local Currency). If the party is also a
   vendor, add the vendor account too: transfers between the two cancel out.
2. **Customer's statement**: drop their ledger of our account: Tally / Busy PDF or Excel, SAP or SAP B1 export,
   hotel AP report, or a list of invoices and payments made (the closing is then the balancing figure).
   Several outlets or several years? Add them all.
3. **Reconcile** → Statement (with ledger summary), Our books, Customer lines, Letter and Checks tabs →
   **Download Excel** (Summary, Annexures, Ledger, Customer Ledger, Checks, Ageing, Confirmation Letter).

**Two downloads** after Reconcile: **Download Excel (Standard)** gives the Add / Less statement above.
**Download Excel (Walmart format)** is document-wise and follows the Walmart sample in `Wallmaet rec`: Summary (each ledger's opening, invoices, payments,
CN & DN and closing; the difference split into opening / invoice / payment / CN & DN; the items that explain it),
Annexure1 invoices (incl. the invoice-wise difference with TDS %), Annexure2 payment matching, Annexure3 CN & DN,
Annexure4 opening, then Our Ledger and Customer Ledger with remarks. The totals are SUMIFS on the two ledger sheets
and every block carries a Tallied / Check cell. A match that spans two annexures (e.g. our CN the customer set off in
the invoice value) is carried across with a pair of transfer lines, so each annexure ties to its own difference.

Mis-read customer lines can be corrected on the Customer lines tab (date, amounts, "Read as"), then Reconcile
again. Remarks ("Invoice Matched", "Invoice Matched With Diff", "Invoice Not Matched" ...) can be edited by
clicking them. Remarks, "Read as" choices and open items are remembered per customer code for the next reco.

**Bulk reco**: drop one SAP export with many customers and all their statements. Each statement is paired by
the customer code in its file name, our invoice numbers on it, the customer name, or common amounts.

## Reading the customer's statement

- Sign: Credit in their books (our invoice) = they owe us; Debit = payment, debit note / deduction, TDS.
- Dates without a year ("Nov 4") take the year from the printed period, else from our ledger's dates.
- Rows a PDF-to-Excel conversion packed into one cell (lines separated by line feeds) are split again.
- Dates written with text after them ("28-Jan-23  By") are read.
- No opening line but a running balance: the opening is worked out from it.
- A running balance that jumps without an entry (e.g. an unprinted year-end entry) becomes an item of its own,
  "Balance jump in Customer ledger without a printed entry", so the lines agree with the printed closing.
- Statements of consecutive years: a later year's opening (= the earlier closing) is counted once.
- Overlapping statements: a line repeated in a later file is counted once.
- A paid-invoice register (invoice no. + payment amount) is read as each invoice and its payment; payments listed
  invoice by invoice are added up per payment reference (UTR / payment id), else per payment date.
- When our ledger starts with an opening balance, customer entries dated before our first entry go into the
  opening (their ledger often goes back further than our extract).

## Matching order

1. Opening balances
2. Transfers between our own accounts (customer ↔ vendor)
3. Our document number (invoice 90… / 93…, credit note 97…) quoted anywhere on the customer's line
   ("Bill No. 9001950512", "CP9000768055", "Ref. 2")
4. Invoice / note reference, then the same serial once prefix / financial year are dropped
5. Reversals on one side (same reference, marked reversal / cancelled, or opposite journals of the same date)
6. PO number or UTR / cheque / transaction number found on both sides
7. Amount on the nearest date: exact, rounding (setting), or net of withholding tax
8. Difference equal to a standard rate: TDS deducted by the customer (0.1%, 1%, 2%, 5%, 10%, or 0.1% / 1% / 2% of the
   value before GST, as 194Q is worked out on the taxable value), TCS charged by us
   (0.1% / 0.075%, when TCS appears in the ledgers), or GST on one side only (5%, 12%, 18%, 28%)
9. One document over several lines vs one entry, and one payment split by the customer invoice by invoice
   (same UTR / cheque no., or same date)
10. Combined payments (2 to 4 entries) and TDS booked by us quarterly vs the customer's TDS per payment (up to 6)
11. Unique amount on both sides, booked late (up to 200 days apart)
12. Amount difference fully explained by one customer debit / credit note, or by one of our credit notes that the
    customer deducted from the invoice value instead of raising a debit note (net of TDS if any)

Everything left becomes a reconciling item. Sign rule: balance per customer (Cr in their books = they owe us)
\+ Add − Less = balance per SAP (Dr = receivable), so the statement always closes; the real check is that the
customer lines read agree with the customer's printed closing balance (Checks tab).

## Files

- `app/engine.js` parsing and matching (no dependencies)
- `app/app.js` screen, editing, Excel export
- `app/index.html`, `app/sw.js`, `app/manifest.webmanifest` the installable Chrome app
- `app/lib/` pdf.js 3.11.174, SheetJS 0.18.5, ExcelJS 4.4.0 (kept locally for offline use)
- `serve.py`, `Start Customer Reco.bat` local server on 127.0.0.1:8771
- `build_chrome_app.py`, `build_github_site.py` build the extension folder and the GitHub Pages folder
