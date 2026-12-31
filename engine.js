/* Customer Reco engine: parsing + matching. Pure JS, no dependencies.
   Same matching logic as Vendor Reco, turned round for a customer account.
   Sign conventions
   - SAP (our books, customer ledger FBL5N / customer line items): A = Debit - Credit.
     Our invoice > 0, receipt from customer < 0, our credit note < 0.
   - Customer's ledger (their books, our account as their supplier): V = Debit - Credit.
     Our invoice (their purchase) < 0, their payment to us > 0, their debit note / deduction > 0, TDS > 0.
   - A matched pair has residual r = A + V (0 when it agrees).
   - Reconciling item effect e = +(unmatched A | unmatched V | pair residual).
     Balance per customer in our terms (-sum V, + = receivable) + sum e = balance per our books (sum A).
     e > 0 is shown under "Add", e < 0 under "Less". */
(function (root) {
  'use strict';

  /* ---------- dates ---------- */
  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11 };
  const pad = n => (n < 10 ? '0' : '') + n;
  const dayNum = (y, m, d) => Math.round(Date.UTC(y, m, d) / 864e5);
  function dayParts(n) { const d = new Date(n * 864e5); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() }; }
  function fmtDay(n) { if (n == null) return ''; const t = dayParts(n); return pad(t.d) + '.' + pad(t.m + 1) + '.' + t.y; }
  function okYmd(y, m, d) { return y > 1990 && y < 2100 && m >= 0 && m < 12 && d >= 1 && d <= 31; }
  function fullYear(y) { y = +y; return y < 100 ? y + 2000 : y; }

  function parseDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) {
      if (isNaN(v)) return null;
      const t = new Date(v.getTime() + 6 * 3600e3); // absorb spreadsheet timezone drift
      return dayNum(t.getFullYear(), t.getMonth(), t.getDate());
    }
    if (typeof v === 'number') return v > 20000 && v < 80000 ? Math.floor(v) - 25569 : null;
    const s = String(v).trim();
    let m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) { const y = +m[1], mo = +m[2] - 1, d = +m[3]; return okYmd(y, mo, d) ? dayNum(y, mo, d) : null; }
    if ((m = s.match(/^(\d{1,2})[-\/. ]+([A-Za-z]{3,9})[-\/. ,']*(\d{2,4})$/))) {
      const mo = MON[m[2].slice(0, 4).toLowerCase()] ?? MON[m[2].slice(0, 3).toLowerCase()];
      const y = fullYear(m[3]), d = +m[1];
      return mo != null && okYmd(y, mo, d) ? dayNum(y, mo, d) : null;
    }
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/))) { const y = fullYear(m[3]), mo = +m[2] - 1, d = +m[1]; return okYmd(y, mo, d) ? dayNum(y, mo, d) : null; }
    if ((m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/))) {
      const mo = MON[m[1].slice(0, 3).toLowerCase()], y = +m[3], d = +m[2];
      return mo != null && okYmd(y, mo, d) ? dayNum(y, mo, d) : null;
    }
    return null;
  }
  // "Nov  4" / "4 Nov" (no year, as some accounting packages print it): month and day only
  function parseMonthDay(v) {
    if (v == null || typeof v !== 'string') return null;
    const s = v.trim();
    let m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2})$/);
    if (m) { const mo = MON[m[1].slice(0, 3).toLowerCase()]; return mo != null && +m[2] >= 1 && +m[2] <= 31 ? { m: mo, d: +m[2] } : null; }
    m = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3,9})$/);
    if (m) { const mo = MON[m[2].slice(0, 3).toLowerCase()]; return mo != null && +m[1] >= 1 && +m[1] <= 31 ? { m: mo, d: +m[1] } : null; }
    return null;
  }
  // give lines read without a year their year: from the statement period if printed, else the year that
  // puts most of them inside our books' date range; the year moves on when the month goes back (Dec -> Jan)
  function fillYears(res, range) {
    const L = res.lines.filter(l => l.md);
    if (!L.length) return res;
    const seq = y0 => { let y = y0, pm = null; return L.map(l => { if (pm != null && l.md.m < pm - 1) y++; pm = l.md.m; return dayNum(y, l.md.m, l.md.d); }); };
    let y0 = null;
    if (res.periodStart != null) y0 = dayParts(res.periodStart).y + (L[0].md.m < dayParts(res.periodStart).m ? 1 : 0);
    else if (range && range.min != null) {
      const y1 = dayParts(range.min).y - 1, y2 = dayParts(range.max).y;
      let best = -1;
      for (let y = y1; y <= y2; y++) { const sc = seq(y).filter(d => d >= range.min - 31 && d <= range.max + 31).length; if (sc > best) { best = sc; y0 = y; } }
    }
    if (y0 == null) { const t = new Date(); y0 = t.getFullYear() - (L[0].md.m > t.getMonth() ? 1 : 0); }
    seq(y0).forEach((d, i) => { L[i].date = d; });
    return res;
  }

  /* ---------- amounts ---------- */
  const AMT_RE = /^\(?-?(?:\d{1,3}(?:,\d{2,3})+|\d+)\.\d{1,2}\)?(?:\s*(?:Dr|Cr)\.?)?$|^\(?-?\d{1,3}(?:,\d{2,3})+\)?(?:\s*(?:Dr|Cr)\.?)?$/i;
  function parseAmount(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim().replace(/[₹\s]|Rs\.?|INR/gi, '');
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/(Dr|Cr)\.?$/i, '');
    if (s.startsWith('-') || s.startsWith('−')) { neg = !neg; s = s.slice(1); }
    if (/^\(.*\)$/.test(s)) { neg = !neg; s = s.slice(1, -1); }
    s = s.replace(/,/g, '');
    if (!/^\d+(\.\d+)?$/.test(s)) return null;
    const n = parseFloat(s);
    return neg ? -n : n;
  }
  const drcr = s => { const m = String(s || '').match(/\b(Dr|Cr)\.?\s*$/i); return m ? m[1].toLowerCase() : null; };
  // a balance printed with Dr / Cr: Dr = +, Cr = -
  const balAmt = v => { const a = parseAmount(v); if (a == null) return null; const s = drcr(v); return s === 'cr' ? -Math.abs(a) : s === 'dr' ? Math.abs(a) : a; };
  const r2 = n => Math.round(n * 100) / 100;

  /* ---------- reference keys ---------- */
  function refKey(s) {
    if (s == null) return '';
    const groups = String(s).toUpperCase().match(/[A-Z0-9]+/g);
    if (!groups) return '';
    const k = groups.map(g => (/^\d+$/.test(g) ? String(+g) : g)).join('|');
    return /\d/.test(k) && k.replace(/\|/g, '').length >= 3 ? k : '';
  }
  // last serial number in a reference, ignoring the financial year: "26-27/UP/072" and "UP072" both give "72"
  function tailNum(s) {
    if (s == null) return '';
    const t = String(s).toUpperCase().replace(/\b(19|20)?\d{2}\s*[-\/]\s*(19|20)?\d{2}\b/g, ' ');
    const runs = t.match(/\d+/g);
    if (!runs) return '';
    const n = String(+runs[runs.length - 1]);
    return n.length >= 2 && n.length <= 8 ? n : '';
  }
  // our SAP document numbers (invoice 90xxxxxxxx / 93xxxxxxxx, credit note 97xxxxxxxx ...) quoted anywhere in a text,
  // also glued to a prefix ("CP9000768055", "GRN#9001...")
  function docKeys(s) {
    const out = new Set();
    if (s == null) return out;
    for (const run of String(s).match(/\d{7,12}/g) || []) {
      const x = run.replace(/^0+/, '');
      if (x.length < 7 || /^(19|20)\d{6}$/.test(x)) continue; // a date written as yyyymmdd
      out.add(x);
    }
    return out;
  }
  // numbers that tie two entries together whatever else differs: PO numbers, UTR / cheque / transaction numbers
  function idTokens(s) {
    const out = new Set();
    if (s == null) return out;
    const t = String(s).toUpperCase();
    let m;
    const po = /(?:P\.?O\.?[\s_\-:.#\/]*(?:NO\.?)?[\s_\-:.#\/]*)?\b(4[45]\d{8})\b/g;
    while ((m = po.exec(t))) out.add('PO:' + m[1]);
    for (const w of t.match(/[A-Z0-9]{6,}/g) || []) {
      if (/^4[45]\d{8}$/.test(w)) continue;
      const x = w.replace(/^0+/, '');
      if ((x.match(/\d/g) || []).length >= 6 && !/^(19|20)\d{6}$/.test(x)) out.add('ID:' + x);
    }
    return out;
  }

  /* ---------- SAP customer line items (FBL5N export, or the Customer / Doc Type / Debit / Credit layout) ---------- */
  const SAP_COLS = [
    ['account', /^account$|^customer$|^customer (code|no\.?|number)$|^cust\.? ?(code|no)/],
    ['name', /^name( 1)?$|^customer name|^name of|^account name/],
    ['docNo', /document ?(number|no)|^doc\.? ?no/],
    ['docType', /document ?type|^doc\.? ?type|^type$/],
    ['docDate', /document ?date|^doc\.? ?date/],
    ['postDate', /posting ?date|^pstng/],
    ['sgl', /special ?g\/?l/],
    ['amt', /amount in (local|lc)|amt in (local|lc)|^amount$/],
    ['debit', /^debit( amount)?$|^dr\.?( amount)?$|^debit \(lc\)$/],
    ['credit', /^credit( amount)?$|^cr\.?( amount)?$|^credit \(lc\)$/],
    ['wht', /withholding|^wht|tds amount/],
    ['clearing', /clearing ?doc/],
    ['text', /^text$|^item text|^particulars?$|^narration/],
    ['ref', /^reference$|^ref\.?$|reference ?key/],
    ['assign', /^assignment|^assinment/]
  ];
  const PAY_TYPES = new Set(['DZ', 'ZR', 'ZC', 'ZD', 'DY', 'ZB', 'KZ', 'ZP', 'ZV', 'AZ', 'ZA']);
  const PAY_HINT = /payment|paid|receiv|receipt|advance|neft|rtgs|imps|cheque|chq|\bupi\b|bank|\bft\b|\btpt\b|transfer from/i;
  const TDS_HINT = /\btds\b|26 ?as|tax deducted|194[a-z]?\b|withholding/i;

  function findSapHeader(rows) {
    for (let i = 0; i < Math.min(rows.length, 40); i++) {
      const cells = (rows[i] || []).map(c => String(c ?? '').trim().toLowerCase());
      const amt = cells.some(c => /amount in (local|lc)|^amount$/.test(c)) || (cells.some(c => /^debit/.test(c)) && cells.some(c => /^credit/.test(c)));
      if (amt && cells.some(c => /document|^doc\.? ?(no|type)/.test(c) || /posting/.test(c))) return i;
    }
    return -1;
  }

  function parseSapRows(rows, fileName) {
    const out = { file: fileName || '', entries: [], warnings: [], account: '' };
    const h = findSapHeader(rows);
    if (h < 0) { out.warnings.push('No SAP header row found (needs "Doc No" / "Document Number" and "Debit" + "Credit" or "Amount in Local Currency").'); return out; }
    const col = {};
    (rows[h] || []).forEach((c, j) => {
      const t = String(c ?? '').trim().toLowerCase();
      for (const [k, re] of SAP_COLS) if (col[k] == null && re.test(t)) { col[k] = j; break; }
    });
    if (col.account == null && col.name != null && col.name > 0) col.account = col.name - 1; // unnamed first column holds the customer code
    if (col.amt == null && (col.debit == null || col.credit == null)) { out.warnings.push('Amount column not found.'); return out; }
    const g = (r, k) => (col[k] == null ? null : r[col[k]]);
    let n = 0;
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      let amt;
      if (col.amt != null) amt = parseAmount(g(r, 'amt'));
      else {
        const d = parseAmount(g(r, 'debit')), c = parseAmount(g(r, 'credit'));
        amt = d == null && c == null ? null : Math.abs(d || 0) - Math.abs(c || 0);
      }
      if (amt == null) continue;
      const docNo = String(g(r, 'docNo') ?? '').trim();
      const docType = String(g(r, 'docType') ?? '').trim().toUpperCase();
      const ref = String(g(r, 'ref') ?? '').trim();
      const text = String(g(r, 'text') ?? '').trim();
      const docDate = parseDate(g(r, 'docDate')), postDate = parseDate(g(r, 'postDate'));
      if (/^(total|grand total)/i.test(String(r[0] ?? '').trim()) || /^total$/i.test(docType)) continue;
      const isOpening = docType === 'OB' || /opening/i.test(docNo + ' ' + ref + ' ' + text + ' ' + String(g(r, 'clearing') ?? '') + ' ' + String(g(r, 'docDate') ?? ''));
      if (!isOpening && !docNo && !ref && !text && docDate == null && postDate == null) continue; // total row (also an FBL5N subtotal per document type)
      if (!isOpening && !docNo && Math.abs(amt) < 0.005) continue; // helper rows with nil amount
      if (!isOpening && docType && !/^[A-Z0-9]{2}$/.test(docType)) continue; // a second table pasted below (headings, notes)
      const acct = String(g(r, 'account') ?? '').trim().replace(/^0+(?=\d)/, '');
      if (acct && /^\d+$/.test(acct) && !out.account) out.account = acct;
      const wht = Math.abs(parseAmount(g(r, 'wht')) || 0);
      const sgl = String(g(r, 'sgl') ?? '').trim().toUpperCase();
      const e = {
        id: 'S' + (++n), src: 'sap', row: i + 1, account: /^\d+$/.test(acct) ? acct : '', name: String(g(r, 'name') ?? '').trim(), docNo, docType, docDate, postDate, sgl,
        amt: r2(amt), wht: r2(wht), clearing: String(g(r, 'clearing') ?? '').trim(), text, ref, assign: String(g(r, 'assign') ?? '').trim()
      };
      e.date = e.docDate ?? e.postDate;
      if (isOpening) e.kind = 'opening';
      else e.kind = sapKind(e);
      out.entries.push(e);
    }
    if (!out.entries.length) out.warnings.push('No line items read below the header row.');
    return out;
  }

  // invoice / dn (raise the receivable), payment (= receipt) / cn / tds (lower it), payrev (receipt reversed / refund), JVs
  function sapKind(e) {
    const t = e.text + ' ' + e.ref, dt = e.docType, amt = e.amt;
    if (amt < 0 && TDS_HINT.test(t)) return 'tds';
    const pay = PAY_TYPES.has(dt) || (e.sgl && /^[AFM]$/.test(e.sgl)) || (/^(SA|AB|ZJ|ZG|DA|ZT)$/.test(dt) && PAY_HINT.test(t));
    if (amt < 0) {
      if (pay) return 'payment';
      if (dt === 'DG' || /^97\d{8}$/.test(e.docNo) || /credit ?note|\bc\.? ?n\b|claim|discount|rate diff|support|scheme|crate|leak|shortage|return/i.test(t)) return 'cn';
      if (/^(RV|DR|DD)$/.test(dt)) return 'cn';
      return 'jvcr';
    }
    if (pay) return 'payrev';
    if (/^(SA|AB|ZJ|ZG|DA|ZT)$/.test(dt)) return /debit ?note|\bd\.? ?n\b|rate diff|crate/i.test(t) ? 'dn' : 'jvdr';
    if (dt === 'DR' && !/^9[03]\d{8}$/.test(e.docNo) && /debit ?note|\bd\.? ?n\b|rate diff|crate|deduct/i.test(t)) return 'dn';
    return 'invoice';
  }

  /* ---------- customer ledger: classification (their books, our account) ---------- */
  function classifyCustomer(l) {
    const t = (l.part + ' ' + l.vtype + ' ' + l.vch).toLowerCase();
    const vt = (l.vtype || '').toLowerCase();
    if (l.kind === 'opening') return 'opening';
    if (/\btds\b|tax deducted|194[a-z]?\b|withholding/.test(t)) return 'tds';
    // the voucher type, when present, is the most reliable signal
    if (/debit ?note|dr\.? ?note|\bd\/n\b|credit ?memo|purchase return|\bprtn?\b/.test(vt)) return l.v > 0 ? 'dn' : 'cn';
    if (/credit ?note|cr\.? ?note|\bc\/n\b/.test(vt)) return l.v < 0 ? 'cn' : 'dn';
    if (/^(sale|sales)\b/.test(vt) && l.v > 0) return 'ourSale';
    if (/^(purchase|pur\b|pur\.|pur jour|bill|invoice|gst invoice|ap invoice|grn|grr|mannual purchase|manual purchase)/.test(vt)) return l.v < 0 ? 'invoice' : 'dn';
    if (/receipt|\brcpt\b|payment|\bpymt\b|bank|contra|outgoing|cash/.test(vt)) return l.v > 0 ? 'payment' : 'refund';
    if (/debit ?note|dr\.? ?note|d\/n|\bdn\b|deduction|shortage|short supply|rate diff|claim|crate|discount|\bcd\b|penalty|damage|leakage|expiry|return|credit memo/.test(t)) return l.v > 0 ? 'dn' : 'cn';
    // a journal in the customer's books debiting us (JE / JV) is a deduction unless it names a bank
    if (/^(je|jv|journal|jour)\b/.test(vt) && !/bank|neft|rtgs|imps|cheque|chq|upi|utr/.test(t)) return l.v > 0 ? 'dn' : 'invoice';
    if (/credit ?note|cr\.? ?note|c\/n|\bcn\b/.test(t)) return l.v < 0 ? 'cn' : 'dn';
    if (/cheque|\bchq\b|neft|rtgs|imps|\bupi\b|bank|payment|paid|\butr\b|\bcash\b|outgoing/.test(t)) return l.v > 0 ? 'payment' : 'refund';
    if (/bill|invoice|\binv\b|purchase|grn|grr/.test(t)) return l.v < 0 ? 'invoice' : 'dn';
    if (l.v > 0) return /journal|\bjv\b|\bjour/.test(t) ? 'dn' : 'payment';
    return 'invoice';
  }

  function finishVendor(res) {
    let n = 0;
    for (const l of res.lines) {
      l.v = r2((l.dr || 0) - (l.cr || 0));
      l.id = 'V' + (++n);
      l.src = 'ven';
      l.file = res.file;
      l.kind = l.kindSet || classifyCustomer(l);
    }
    const computed = r2(res.lines.reduce((s, l) => s + l.v, 0));
    res.computedClosing = computed;
    if (res.statedClosing != null) res.check = Math.abs(computed - res.statedClosing) < 1 ? 'ok' : 'diff';
    else res.check = 'none';
    return res;
  }

  /* ---------- customer ledger: PDF (positioned text) ---------- */
  // pages: [{ items: [{ s, x, y, w }] }], y measured from top of page
  function groupRows(items) {
    const its = items.filter(i => i.s && i.s.trim()).map(i => ({ s: i.s.trim(), x: i.x, y: i.y, x1: i.x + i.w }));
    its.sort((a, b) => a.y - b.y || a.x - b.x);
    const rows = [];
    let cur = [], ly = -1e9;
    for (const it of its) {
      if (cur.length && Math.abs(it.y - ly) > 3) { rows.push(cur); cur = []; }
      cur.push(it); ly = cur.length === 1 ? it.y : ly;
    }
    if (cur.length) rows.push(cur);
    return rows.map(r => r.sort((a, b) => a.x - b.x));
  }

  function mergePhrases(row) {
    const out = [];
    for (const t of row) {
      const p = out[out.length - 1];
      if (p && t.x - p.x1 < 7) { p.s += ' ' + t.s; p.x1 = t.x1; } else out.push({ ...t });
    }
    return out;
  }

  function headerCols(row) {
    const toks = mergePhrases(row);
    const has = re => toks.some(t => re.test(t.s));
    if (!(has(/^debit/i) && has(/^credit/i))) return null;
    const cols = [];
    for (const t of toks) {
      const s = t.s.toLowerCase();
      let k = null;
      if (/^date/.test(s)) k = 'date';
      else if (/^debit/.test(s)) k = 'debit';
      else if (/^credit/.test(s)) k = 'credit';
      else if (/balance/.test(s)) k = 'balance';
      else if (/vch\.? ?type|voucher ?type|^type$|^vch type/.test(s)) k = 'vtype';
      else if (/vch|voucher|bill|ref|inv/.test(s)) k = 'vch';
      else if (/particular|account|narration|description|details/.test(s)) k = 'part';
      else continue;
      cols.push({ k, x: t.x, x1: t.x1, cx: (t.x + t.x1) / 2 });
    }
    if (!cols.some(c => c.k === 'part')) {
      const d = cols.find(c => c.k === 'date');
      if (d) cols.push({ k: 'part', x: d.x1 + 20, x1: d.x1 + 60, cx: d.x1 + 40 });
    }
    cols.sort((a, b) => a.cx - b.cx);
    return cols;
  }

  function textCol(cols, cx) {
    for (let i = 0; i < cols.length; i++) {
      const lo = i ? (cols[i - 1].cx + cols[i].cx) / 2 : -1e9;
      const hi = i < cols.length - 1 ? (cols[i].cx + cols[i + 1].cx) / 2 : 1e9;
      if (cx >= lo && cx < hi) return cols[i].k;
    }
    return 'part';
  }

  function numCol(cols, t) {
    let best = null, bd = 1e9;
    for (const c of cols) if (c.k === 'debit' || c.k === 'credit' || c.k === 'balance') {
      const d = Math.abs(t.x1 - c.x1);
      if (d < bd) { bd = d; best = c.k; }
    }
    return best;
  }

  const SKIP_ROW = /brought forward|carried (over|forward)|continued|^page \d|^total\b|grand total/i;
  const LEAD = /^(to|by|dr|cr)\.?\s+/i;

  function parseVendorPdf(pages, fileName) {
    const res = { file: fileName || '', lines: [], warnings: [], statedClosing: null, title: '', period: '' };
    let cols = null, last = null, lastDate = null, headerSeen = false, openingFromText = null;
    pages.forEach((pg, pi) => {
      const rows = groupRows(pg.items || []);
      let inTable = pi > 0 && !!cols && !rows.some(r => headerCols(r));
      for (const row of rows) {
        const hc = headerCols(row);
        if (hc) { cols = hc; inTable = true; headerSeen = true; continue; }
        const rowText = row.map(t => t.s).join(' ');
        if (!inTable) {
          let m;
          if (!res.period && (m = rowText.match(/(\d{1,2}[-\/. ][A-Za-z0-9]{1,9}[-\/. ]\d{2,4})\s+to\s+(\d{1,2}[-\/. ][A-Za-z0-9]{1,9}[-\/. ]\d{2,4})/i))) res.period = m[1] + ' to ' + m[2];
          if ((m = rowText.match(/opening bal[a-z.]*\s*[=:]?\s*(?:rs\.?)?\s*([\d,]+\.\d{2})\s*(dr|cr)?/i))) {
            const a = parseAmount(m[1]);
            openingFromText = (m[2] || 'dr').toLowerCase() === 'cr' ? -a : a;
          }
          if (pi === 0 && !res.title && rowText.length > 3 && !/^\[?\d|plot|road|gst|cin|pan|tan|tin|e-?mail|phone|ph\.|area|distt|pin|ledger account/i.test(rowText)) res.title = rowText.slice(0, 80);
          continue;
        }
        let m = rowText.match(/closing bal[a-z.]*\s*[=:]?\s*(?:rs\.?)?\s*([\d,]+\.\d{2})\s*(dr|cr)\b/i);
        if (m) { const a = parseAmount(m[1]); res.statedClosing = m[2].toLowerCase() === 'cr' ? -a : a; continue; }
        const cell = { date: [], part: [], vtype: [], vch: [] };
        let dr = null, cr = null, bal = null;
        for (const t of row) {
          if (AMT_RE.test(t.s)) {
            const k = numCol(cols, t);
            const a = Math.abs(parseAmount(t.s));
            if (k === 'debit') dr = (dr || 0) + a; else if (k === 'credit') cr = (cr || 0) + a; else if (k === 'balance') bal = t.s;
            continue;
          }
          const partCol = cols.find(c => c.k === 'part');
          if (!cell.date.length && partCol && t.x < partCol.cx) {
            const w = t.s.split(/\s+/);
            const d0 = parseDate(w[0]);
            if (d0 != null && w.length > 1) { cell.date.push(d0); cell.part.push(w.slice(1).join(' ')); continue; }
          }
          const k = textCol(cols, (t.x + t.x1) / 2);
          if (k === 'debit' || k === 'credit' || k === 'balance') { if (/^(dr|cr)\.?$/i.test(t.s)) continue; cell.part.push(t.s); continue; }
          if (k === 'date') {
            const d = parseDate(t.s) ?? parseDate(t.s.split(/\s+/)[0]);
            if (d != null) { cell.date.push(d); const rest = t.s.split(/\s+/).slice(1).join(' '); if (rest && parseDate(t.s) == null) cell.part.push(rest); continue; }
            cell.part.push(t.s); continue;
          }
          cell[k].push(t.s);
        }
        const part = cell.part.join(' ').replace(LEAD, '').trim();
        const text = (part + ' ' + rowText).toLowerCase();
        if (/closing bal/.test(text)) {
          const a = dr != null ? dr : cr;
          if (a != null) {
            const lab = drcr(rowText) || (/(^|\s)(dr|cr)\s+closing/i.test(rowText) ? rowText.match(/(^|\s)(dr|cr)\s+closing/i)[2].toLowerCase() : null);
            // Tally prints the closing figure in the opposite column: in Debit => credit balance
            const sideByCol = dr != null ? 'cr' : 'dr';
            const side = lab || sideByCol;
            res.statedClosing = side === 'cr' ? -a : a;
          }
          continue;
        }
        if (SKIP_ROW.test(part) || SKIP_ROW.test(rowText.trim())) continue;
        if (dr == null && cr == null) {
          if (!cell.date.length && !part && !cell.vch.length && bal) continue;
          if (cell.date.length) lastDate = cell.date[0];
          if (!cell.date.length && last && (part || cell.vch.length)) {
            if (part) last.part = (last.part + ' ' + part).trim();
            if (cell.vch.length && !last.vch) last.vch = cell.vch.join(' ');
            else if (cell.vch.length) last.vch += cell.vch.join('');
            if (cell.vtype.length) last.vtype = (last.vtype + ' ' + cell.vtype.join(' ')).trim();
          }
          continue;
        }
        if (!cell.date.length && !part && !cell.vch.length && !cell.vtype.length) continue; // column totals
        const date = cell.date.length ? cell.date[0] : lastDate;
        lastDate = date;
        const isOpen = /opening bal/i.test(part);
        last = { date, part: isOpen ? 'Opening Balance' : part, vtype: cell.vtype.join(' '), vch: cell.vch.join(' '), dr: dr || 0, cr: cr || 0, kind: isOpen ? 'opening' : '', bal: bal || '', raw: rowText };
        res.lines.push(last);
      }
    });
    if (openingFromText && !res.lines.some(l => l.kind === 'opening')) {
      res.lines.unshift({ date: res.lines[0] ? res.lines[0].date : null, part: 'Opening Balance', vtype: '', vch: '', dr: openingFromText > 0 ? openingFromText : 0, cr: openingFromText < 0 ? -openingFromText : 0, kind: 'opening' });
    }
    if (res.statedClosing == null) {
      const lb = [...res.lines].reverse().find(l => l.bal && drcr(l.bal));
      if (lb) res.statedClosing = balAmt(lb.bal);
    }
    if (!headerSeen) res.warnings.push('No Debit/Credit header found. If this is a scanned PDF, enter the lines by hand or paste them from Excel.');
    res.lines.forEach(l => delete l.bal);
    return finishVendor(res);
  }

  /* ---------- customer ledger: spreadsheet (Tally / Busy / SAP B1 / SAP FBL1N / hotel AP exports) ---------- */
  function parseVendorRows(rows, fileName) {
    const res = { file: fileName || '', lines: [], warnings: [], statedClosing: null, title: '', period: '' };
    let h = -1, col = null;
    for (let i = 0; i < Math.min(rows.length, 60) && h < 0; i++) {
      const c = {};
      (rows[i] || []).forEach((v, j) => {
        const s = String(v ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
        if (!s) return;
        if (c.date == null && /^(txn |transaction |voucher |vch |posting |doc\.? |document |invoice |bill |entry )?date$|^ap_date_trn$/.test(s)) c.date = j;
        else if (/cumulative|running|closing bal/.test(s) && c.balRun == null) c.balRun = j;
        else if (c.bal == null && /balance/.test(s) && !/due|remaining/.test(s)) c.bal = j;
        else if (c.dr == null && (/^debit|\(dr\)|^dr\.?$|^charged|debit amount|withdrawal|^ws_debit$/.test(s))) c.dr = j;
        else if (c.cr == null && (/^credit|\(cr\)|^cr\.?$|^paid|^received|credit amount|deposit|^ws_credit$/.test(s))) c.cr = j;
        else if (c.amt == null && /^amount|^amt|^ap_amount$/.test(s)) c.amt = j;
        else if (c.vtype == null && /type|^origin$/.test(s)) c.vtype = j;
        else if (c.vch == null && /vch|voucher|invoice|bill|^ref|doc|^origin no/.test(s)) c.vch = j;
        else if (c.part == null && /particular|narration|description|details|remark|^text$|^ap_particulars$/.test(s)) c.part = j;
      });
      if (c.balRun != null) c.bal = c.balRun;
      if (c.date != null && ((c.dr != null && c.cr != null) || c.amt != null)) { h = i; col = c; }
    }
    if (h < 0) { res.warnings.push('No header row with Date and Debit/Credit columns found.'); return finishVendor(res); }
    // statement period printed above the table ("01-04-2026 - 23-09-2026", "1-Apr-21 to 2-Sep-26")
    for (let i = 0; i < h; i++) {
      const t = (rows[i] || []).map(x => String(x ?? '')).join(' ');
      const m = t.match(/(\d{1,2}[-\/. ][A-Za-z0-9]{1,9}[-\/. ]\d{2,4})\s*(?:to|-|–)\s*(\d{1,2}[-\/. ][A-Za-z0-9]{1,9}[-\/. ]\d{2,4})/i);
      if (m && parseDate(m[1]) != null) { res.period = m[1] + ' to ' + m[2]; res.periodStart = parseDate(m[1]); break; }
      if (!res.title && t.trim().length > 3 && !/\d{4,}/.test(t)) res.title = t.trim().replace(/\s+/g, ' ').slice(0, 80);
    }
    const g = (r, k) => (col[k] == null ? null : r[col[k]]);
    // a PDF converted to Excel can pack several ledger lines into one row, the cells broken by line feeds: split them again
    const body = [];
    let split = 0;
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const parts = c => (typeof c === 'string' && /\n/.test(c) ? c.split(/\r?\n/).map(x => x.trim()).filter(Boolean) : null);
      const pp = parts(g(r, 'part'));
      if (!pp || pp.length < 2) { body.push(r); continue; }
      const drs = parts(g(r, 'dr')) || (g(r, 'dr') != null ? [g(r, 'dr')] : []);
      const crs = parts(g(r, 'cr')) || (g(r, 'cr') != null ? [g(r, 'cr')] : []);
      const dates = parts(g(r, 'date')) || (g(r, 'date') != null ? [g(r, 'date')] : []);
      // each line goes to the side its text says: a payment / debit note is a debit in the customer's books, our bill a credit
      const side = t => (/cheque|chq|neft|rtgs|imps|upi|bank|payment|paid|d\/n|debit note|tds|receipt/i.test(t) ? 'dr' : /bill|invoice|inv\b|purchase|c\/n|credit note/i.test(t) ? 'cr' : null);
      const sides = pp.map(side);
      if (sides.some(x => !x) || sides.filter(x => x === 'dr').length !== drs.length || sides.filter(x => x === 'cr').length !== crs.length) { body.push(r); continue; }
      let di = 0, ci = 0, k = 0, curDate = dates[0] ?? null;
      pp.forEach((t, j) => {
        const emb = t.match(/\bdt\.?\s*(\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4})/i);
        if (emb && parseDate(emb[1]) != null) curDate = emb[1];
        else if (j > 0 && dates.length > 1 && k + 1 < dates.length && sides[j] === sides[0] && sides[j - 1] !== sides[j]) curDate = dates[++k];
        const nr = r.slice();
        nr[col.part] = t; nr[col.date] = curDate;
        nr[col.dr] = sides[j] === 'dr' ? drs[di++] : null; nr[col.cr] = sides[j] === 'cr' ? crs[ci++] : null;
        if (col.bal != null) nr[col.bal] = null; // which split line a packed balance belongs to cannot be told
        body.push(nr);
      });
      split++;
    }
    if (split) res.warnings.push(split + ' row(s) holding several ledger lines (PDF converted to Excel) were split into separate lines. Check the Customer lines tab.');
    let lastDate = null, lastMd = null;
    for (let i = 0; i < body.length; i++) {
      const r = body[i] || [];
      const part = String(g(r, 'part') ?? '').trim();
      const vch = String(g(r, 'vch') ?? '').trim();
      const vtype = String(g(r, 'vtype') ?? '').trim();
      let dr = parseAmount(g(r, 'dr')), cr = parseAmount(g(r, 'cr'));
      if (dr != null && dr < 0 && !cr) { cr = -dr; dr = null; }
      if (cr != null && cr < 0 && !dr) { dr = -cr; cr = null; }
      if (col.amt != null && !dr && !cr) { const a = parseAmount(g(r, 'amt')); if (a != null) { if (a >= 0) { dr = a; cr = null; } else { cr = -a; dr = null; } } }
      const cellsTxt = r.map(x => (x instanceof Date ? '' : String(x ?? '')));
      const all = (part + ' ' + vtype + ' ' + cellsTxt.join(' ')).toLowerCase();
      if (/closing bal/.test(all)) continue; // sign convention of a closing row varies by exporter; the running balance is used instead
      const bal = balAmt(g(r, 'bal'));
      const isOpen = /opening/.test(all) || /^ob$/i.test(vtype);
      if (!dr && !cr && !(isOpen && bal != null)) continue;
      if (/^(total|grand total|carried|brought)/i.test(part) || /^(total|grand total)$/i.test(String(r[0] ?? '').trim())) continue;
      const rawDate = g(r, 'date');
      let d = parseDate(rawDate), md = null;
      // a date followed by other text in the same cell ("28-Jan-23  By", "05/06/2026 Purchase")
      if (d == null && typeof rawDate === 'string') d = parseDate(rawDate.trim().split(/\s+/)[0]);
      if (d == null) md = parseMonthDay(rawDate);
      if (d == null && !md && !isOpen && !part && !vch) continue;
      if (md) lastMd = md; else if (d != null) lastMd = null;
      const date = d ?? (md || lastMd ? null : lastDate);
      if (d != null) lastDate = d;
      res.lines.push({ date, md: d == null ? (md || lastMd) : null, part: isOpen ? 'Opening Balance' : part, vtype, vch: vch === '—' || vch === '-' ? '' : vch, dr: dr || 0, cr: cr || 0, kind: isOpen ? 'opening' : '', bal, balDrCr: !!drcr(g(r, 'bal')), openOnlyBal: isOpen && !dr && !cr, raw: cellsTxt.filter(Boolean).join(' ') });
    }
    // Running balance column: learn its sign (customer's Dr = + or -) from consecutive rows,
    // then take an opening shown only as a balance, and the last balance as the stated closing.
    const L = res.lines;
    let k = L.some(l => l.balDrCr) ? 1 : 0; // balances printed with Dr / Cr
    for (let i = 1; i < L.length && !k; i++) {
      if (L[i].bal == null || L[i - 1].bal == null || L[i].openOnlyBal) continue;
      const v = L[i].dr - L[i].cr, step = L[i].bal - L[i - 1].bal;
      if (Math.abs(v) < 0.005) continue;
      if (Math.abs(step - v) < 1) k = 1; else if (Math.abs(step + v) < 1) k = -1;
    }
    if (k) {
      for (const l of L) if (l.openOnlyBal) { const x = k * l.bal; l.dr = x > 0 ? x : 0; l.cr = x < 0 ? -x : 0; }
      const lb = [...L].reverse().find(l => l.bal != null);
      if (lb) res.statedClosing = r2(k * lb.bal);
      // the running balance jumping by more than the entries between (an entry the customer did not print, e.g. at year end)
      let prev = null, acc = 0;
      const jumps = [];
      for (let i = 0; i < L.length; i++) {
        const l = L[i];
        acc += l.dr - l.cr;
        if (l.bal == null || l.openOnlyBal) continue;
        if (prev != null) {
          const jump = r2(k * l.bal - (prev + acc));
          if (Math.abs(jump) >= 1) jumps.push({ i, jump, l });
        }
        prev = k * l.bal; acc = 0;
      }
      const where = l => (l.date != null ? fmtDay(l.date) : l.md ? l.md.d + '/' + (l.md.m + 1) : 'one line');
      if (jumps.length && jumps.length <= 3) {
        // each jump becomes a line of its own, so the lines add up to the printed closing and the gap shows on the reco
        for (const j of jumps.reverse()) {
          L.splice(j.i, 0, { date: j.l.date, md: j.l.md, part: 'Balance jump in customer ledger without a printed entry', vtype: 'Jump', vch: '', dr: j.jump > 0 ? j.jump : 0, cr: j.jump < 0 ? -j.jump : 0, kind: '', kindSet: 'jump' });
          res.warnings.push('Running balance jumps by ' + inr(Math.abs(j.jump)) + (j.jump < 0 ? ' Cr' : ' Dr') + ' around ' + where(j.l) + ' without an entry for it: shown as a separate item. Ask the customer what this entry is.');
        }
      } else if (jumps.length) res.warnings.push('Running balance does not follow the entries at ' + jumps.length + ' places (first around ' + where(jumps[0].l) + '): check the Customer lines tab.');
      // no opening line, but the running balance after the first entry shows one: opening = balance - that entry
      const f = L.find(l => l.bal != null);
      if (!L.some(l => l.kind === 'opening') && f) {
        const upto = L.slice(0, L.indexOf(f) + 1).reduce((a, l) => a + l.dr - l.cr, 0);
        const x = r2(k * f.bal - upto);
        if (Math.abs(x) >= 0.01) L.unshift({ date: L[0].date, md: L[0].md, part: 'Opening Balance (worked out from the running balance)', vtype: '', vch: '', dr: x > 0 ? x : 0, cr: x < 0 ? -x : 0, kind: 'opening' });
      }
    } else if (L.some(l => l.openOnlyBal)) res.warnings.push('Opening balance is shown only as a balance and its Dr/Cr side could not be worked out: enter it on the Customer lines tab.');
    L.forEach(l => { delete l.bal; delete l.openOnlyBal; delete l.balDrCr; if (!l.md) delete l.md; });
    if (L.some(l => l.md)) res.warnings.push('Dates on this statement have no year: the year was worked out from ' + (res.periodStart != null ? 'the period printed on it' : 'our books') + '. Check the Customer lines tab.');
    return finishVendor(res);
  }

  /* ---------- customer statement: list of invoices + list of payments made (no running balance) ----------
     A customer's sheet of our invoices and their payments (hotel / retail AP reports): invoice table(s) and payment
     table(s), stacked, side by side, on separate sheets, or one row per invoice with an invoice amount and a paid amount.
     The customer's closing is the balancing figure: opening + invoices - payments - deductions. */
  const IP_DATE = /date|\bdt\b\.?|\bdated\b/;
  const IP_REF = /inv(oice)?\.? ?(no|num|#|id)|bill ?(no|num|#)|vch|voucher|ref|utr|cheque|chq|\bdoc|txn|transaction|instrument|payment id|\bno\.?$|number/;
  const IP_SERIAL = /^s\.? ?no\.?$|^sr\.? ?no\.?$|^sl\.? ?no\.?$|^#$/;
  const IP_PART = /particular|narration|description|remark|details|mode|bank|customer|party|item/;
  const IP_AMT = /amount|amt|value|total|receiv|paid|payment|receipt|rs\.?|inr|₹|tds|withholding/;
  const IP_SKIP = /taxable|basic|cgst|sgst|igst|utgst|\bgst\b|\bvat\b|\btax\b|cess|qty|quantity|rate|price|freight|weight|discount|hsn|due|balance|outstanding|pending|short|excess|basis|base /;
  const IP_STRONG = /grand|gross|invoice (value|amount|amt)|bill (value|amount|amt)|inv\.? ?(value|amount|amt)|incl|net (amount|payable|value)|total (amount|value|invoice)|^total$/;
  const IP_PAYW = /receiv|paid|payment|pymt|receipt|collection|deposit|utr|cheque|chq|neft|rtgs|imps|\bupi\b|bank/;
  const IP_INVW = /invoice|\binv\b|bill|sale|supply|dispatch|despatch|purchase|grn/;
  const IP_TOTAL = /^(sub ?)?total\b|^grand total|^closing|^net (balance|outstanding|receivable|payable|due|amount)|^balance\b|^bal\.?\b|^outstanding|^amount due|^due amount|^total outstanding/i;
  const ipLabel = (r, js) => { for (const j of js) { const c = r[j]; if (c == null || c instanceof Date || typeof c === 'number') continue; const s = String(c).trim(); if (s && parseAmount(s) == null && parseDate(s) == null && !/^\d+\.?$/.test(s)) return s; } return ''; };

  function ipHeader(cells) {
    const low = cells.map(c => (c instanceof Date || typeof c === 'number' ? '' : String(c ?? '').trim().toLowerCase().replace(/\s+/g, ' ')));
    if (low.some(s => parseDate(s) != null || AMT_RE.test(s))) return null; // a data row
    const has = re => low.some(s => re.test(s));
    if (has(/^(debit|dr\.?)( amount)?$/) && has(/^(credit|cr\.?)( amount)?$/)) return { ledger: true };
    if (has(/^(running )?balance$|^bal\.?$|closing balance/) && has(/^(debit|credit|dr|cr)\b/)) return { ledger: true };
    const cols = low.map((s, j) => {
      if (!s) return null;
      if (IP_DATE.test(s) && !/due|update/.test(s)) return { j, k: 'date', s };
      if (IP_SERIAL.test(s)) return { j, k: 'serial', s };
      if (/currency|status|method|class|location|unit|vendor id|vendor name|supplier/.test(s)) return { j, k: 'other', s };
      if (IP_REF.test(s) && !/amount|amt|value/.test(s)) return { j, k: 'ref', s };
      if (IP_PART.test(s) && !/amount|amt|value/.test(s)) return { j, k: 'part', s };
      if (IP_AMT.test(s) && !/>>>/.test(s)) return { j, k: 'amt', s };
      return { j, k: 'other', s };
    });
    const dates = cols.filter(c => c && c.k === 'date').length, amts = cols.filter(c => c && c.k === 'amt').length;
    if (!dates || !amts || cols.filter(Boolean).length < 2) return null;
    return { cols, low };
  }

  function ipSide(s, ctx) {
    if (/tds|tax deducted|194|withholding/.test(s)) return 'tds';
    if (/debit note|deduction|claim|\bdn\b/.test(s)) return 'dn';
    if (IP_PAYW.test(s)) return 'pay';
    if (IP_INVW.test(s)) return 'inv';
    if (ctx.pay && !ctx.inv) return 'pay';
    if (ctx.inv && !ctx.pay) return 'inv';
    return null;
  }

  function ipSpecs(h, contextText, sheetName) {
    const groups = [];
    let cur = null;
    h.cols.forEach(c => {
      if (!c) { cur = null; return; }
      if (!cur || (c.k === 'date' && cur.some(x => x.k === 'date') && cur.some(x => x.k === 'amt'))) {
        const next = [];
        if (cur) while (cur.length && cur[cur.length - 1].k === 'ref' && /utr|chq|cheque|txn|transaction|instrument|neft|rtgs|receipt|payment/.test(cur[cur.length - 1].s)) next.unshift(cur.pop());
        cur = next; groups.push(cur);
      }
      cur.push(c);
    });
    const ctxAll = (contextText + ' ' + sheetName).toLowerCase();
    const specs = [];
    groups.forEach((g, gi) => {
      const gText = g.map(c => c.s).join(' ');
      const ctx = { pay: IP_PAYW.test(gText), inv: IP_INVW.test(gText) };
      if (!ctx.pay && !ctx.inv) { ctx.pay = IP_PAYW.test(ctxAll); ctx.inv = IP_INVW.test(ctxAll); }
      let amts = g.filter(c => c.k === 'amt').map(c => ({ c, side: ipSide(c.s, ctx) }));
      amts = amts.filter(a => !IP_SKIP.test(a.c.s) || IP_STRONG.test(a.c.s) && !/total (gst|tax)|tax total|base gross/.test(a.c.s) || a.side === 'tds');
      const invs = amts.filter(a => a.side !== 'pay' && a.side !== 'tds' && a.side !== 'dn');
      if (invs.length > 1) {
        const strong = invs.find(a => IP_STRONG.test(a.c.s)) || invs[invs.length - 1];
        amts = amts.filter(a => !invs.includes(a) || a === strong);
      }
      const pays = amts.filter(a => a.side === 'pay');
      if (pays.length > 1) { const keep = pays.find(a => /amount|amt|receiv|paid/.test(a.c.s)) || pays[0]; amts = amts.filter(a => a.side !== 'pay' || a === keep); }
      const tdss = amts.filter(a => a.side === 'tds');
      if (tdss.length > 1) { const keep = tdss.find(a => /amount|amt/.test(a.c.s)) || tdss[0]; amts = amts.filter(a => a.side !== 'tds' || a === keep); }
      for (const a of amts) {
        const left = g.filter(c => c.k === 'date' && c.j < a.c.j);
        const date = (left.length ? left[left.length - 1] : g.find(c => c.k === 'date')) || h.cols.filter(c => c && c.k === 'date').sort((x, y) => Math.abs(x.j - a.c.j) - Math.abs(y.j - a.c.j))[0];
        const refs = g.filter(c => c.k === 'ref');
        const side = a.side || 'inv';
        const pref = side === 'inv' || side === 'tds' ? refs.find(c => /inv|bill|vch|voucher|doc|no/.test(c.s) && !/utr|chq|cheque|txn|payment/.test(c.s)) : refs.find(c => /utr|chq|cheque|txn|transaction|instrument|payment|ref/.test(c.s));
        // the payment's own date ("Payment Date") rather than the invoice date, when the table has both
        const payDate = side === 'pay' ? g.find(c => c.k === 'date' && /pay|paid|receipt|clear|value/.test(c.s)) : null;
        const invDate = g.find(c => c.k === 'date' && /inv|bill|doc/.test(c.s));
        specs.push({ amt: a.c.j, side, guessed: !a.side, date: payDate ? payDate.j : date ? date.j : null, invDate: invDate ? invDate.j : null, ref: (pref || (side === 'pay' ? null : refs[0]) || {}).j, payRef: side === 'pay' && !!pref, invRef: (refs.find(c => /inv|bill/.test(c.s)) || {}).j, part: (g.find(c => c.k === 'part') || {}).j, cols: g.map(c => c.j), head: a.c.s, gi });
      }
    });
    return specs;
  }

  // sheets: [{ name, rows }]
  function parseVendorInvPay(sheets, fileName) {
    const res = { file: fileName || '', lines: [], warnings: [], statedClosing: null, title: '', period: '', format: 'invpay', ledgerLike: false, tables: [] };
    let guessed = 0;
    for (const sh of sheets) {
      const rows = sh.rows || [];
      let specs = null, above = [];
      const lastDate = {};
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i] || [];
        const cellsTxt = r.map(c => (c instanceof Date ? '' : String(c ?? '').trim()));
        const rowText = cellsTxt.filter(Boolean).join(' ');
        if (!rowText) continue;
        const h = ipHeader(r);
        if (h && h.ledger) { res.ledgerLike = true; specs = null; continue; }
        if (h) {
          specs = ipSpecs(h, above.slice(-3).join(' '), sh.name);
          specs.forEach(s => { if (s.guessed) guessed++; });
          // a register of paid invoices (invoice no. + payment amount, no invoice amount): each row is our invoice and its payment
          if (specs.some(s => s.side === 'pay' && s.invRef != null) && !specs.some(s => s.side === 'inv')) {
            const p = specs.find(s => s.side === 'pay');
            specs.unshift({ ...p, side: 'inv', date: p.invDate ?? p.date, ref: p.invRef, payRef: false, head: p.head + ' (invoice paid)', register: true });
            res.register = true;
          }
          res.tables.push({ sheet: sh.name, row: i + 1, cols: specs.map(s => s.side + ': ' + s.head) });
          above = [];
          continue;
        }
        if (/opening/i.test(rowText) && !res.lines.some(l => l.kind === 'opening')) {
          let a = null;
          if (specs) for (const s of specs) { const v = parseAmount(r[s.amt]); if (v != null && v !== 0) { a = v; break; } }
          if (a == null) { const j = cellsTxt.findIndex(t => /opening/i.test(t)); for (let k = j + 1; k < r.length && a == null; k++) { const v = parseAmount(r[k]); if (v != null && !(r[k] instanceof Date)) a = v; } if (a == null) { const m = rowText.match(/opening[^0-9-]*(-?[\d,]+(?:\.\d+)?)\s*(dr|cr)?/i); if (m) a = parseAmount(m[1]) * (m[2] && m[2].toLowerCase() === 'dr' ? -1 : 1); } }
          if (a != null && a !== 0) {
            // an opening on a customer's sheet is the amount they owe us: a credit in their books
            const x = -a;
            res.lines.push({ date: null, part: 'Opening Balance', vtype: '', vch: '', dr: x > 0 ? x : 0, cr: x < 0 ? -x : 0, kind: 'opening' });
            continue;
          }
        }
        if (specs && !r.some(c => c instanceof Date || typeof c === 'number' || parseAmount(c) != null)) { above.push(rowText); continue; }
        if (!specs) { above.push(rowText); if (!res.title && sh === sheets[0] && rowText.length > 3 && rowText.length < 90 && !/\d{4,}/.test(rowText)) res.title = rowText; continue; }
        const rowLabel = ipLabel(r, r.map((_, j) => j));
        if (IP_TOTAL.test(rowLabel) && !specs.some(s => s.date != null && parseDate(r[s.date]) != null)) {
          if (/closing|balance|\bbal\b|outstanding|due|payable/i.test(rowLabel)) {
            const nums = r.map(c => (c instanceof Date ? null : parseAmount(c))).filter(v => v != null && v !== 0);
            if (nums.length) res.statedClosing = r2(-nums[nums.length - 1] * (/\bdr\.?\b/i.test(rowText) ? -1 : 1));
          }
          continue;
        }
        for (const s of specs) {
          const a = parseAmount(r[s.amt]);
          if (a == null || Math.abs(a) < 0.005) continue;
          if (IP_TOTAL.test(ipLabel(r, s.cols)) && (s.date == null || parseDate(r[s.date]) == null)) continue;
          const d = s.date == null ? null : parseDate(r[s.date]);
          const ref = s.ref == null ? '' : String(r[s.ref] ?? '').trim();
          const part = s.part == null ? '' : String(r[s.part] ?? '').trim();
          const invRef = s.invRef == null ? '' : String(r[s.invRef] ?? '').trim();
          if (d == null && !ref && !part) continue;
          const key = sh.name + '|' + s.gi + '|' + s.amt;
          const date = d ?? lastDate[key] ?? null;
          if (d != null) lastDate[key] = d;
          // customer's books: our invoice is a credit (-), their payment / deduction / TDS a debit (+)
          const x = s.side === 'inv' ? -a : a;
          const vtype = s.side === 'inv' ? (a < 0 ? 'Debit Note' : 'Purchase') : s.side === 'tds' ? 'TDS' : s.side === 'dn' ? 'Debit Note' : 'Payment';
          res.lines.push({ date, part: part || (s.side === 'inv' ? 'Invoice' : s.side === 'tds' ? 'TDS' : s.side === 'dn' ? 'Deduction' : 'Payment made'), vtype, vch: ref, invRef: s.side !== 'inv' ? invRef : '', payKey: s.side === 'pay' ? (s.payRef && ref ? 'R:' + ref.toUpperCase() : date != null ? 'D:' + date : '') : '', dr: x > 0 ? r2(x) : 0, cr: x < 0 ? r2(-x) : 0, kind: '', raw: s.side === 'inv' ? rowText : '' });
        }
      }
    }
    // payments listed invoice by invoice: one line per payment reference (UTR / payment id), else per payment date, as the bank shows it
    const byRef = new Map(), out = [];
    for (const l of res.lines) {
      const k = l.payKey;
      delete l.payKey;
      if (l.vtype === 'Payment' && k) {
        if (k.startsWith('D:')) l.vch = '';
        if (byRef.has(k)) { const p = byRef.get(k); p.dr = r2(p.dr + l.dr); p.cr = r2(p.cr + l.cr); p.n++; if (l.date != null && (p.date == null || l.date > p.date)) p.date = l.date; if (l.invRef) p.invRefs.push(l.invRef); continue; }
        const p = { ...l, n: 1, invRefs: l.invRef ? [l.invRef] : [] };
        byRef.set(k, p); out.push(p); continue;
      }
      out.push(l);
    }
    out.forEach(l => { if (l.n > 1) l.part = 'Payment against ' + l.n + ' invoices'; delete l.n; delete l.invRefs; delete l.invRef; });
    res.lines = out;
    if (guessed) res.warnings.push('Could not tell from the headings whether ' + guessed + ' amount column(s) were invoices or payments; read them as invoices. Check the Customer lines tab.');
    res.lines.sort((a, b) => (a.kind === 'opening' ? -1 : 0) - (b.kind === 'opening' ? -1 : 0) || (a.date ?? 0) - (b.date ?? 0));
    finishVendor(res);
    if (res.statedClosing != null && Math.abs(Math.abs(res.statedClosing) - Math.abs(res.computedClosing)) < 1 && Math.abs(res.statedClosing - res.computedClosing) >= 1) { res.statedClosing = -res.statedClosing; res.check = 'ok'; }
    return res;
  }

  // totals behind the balancing figure of an invoice + payment statement (receivable sense)
  function invPayTotals(lines) {
    const t = { open: 0, inv: 0, pay: 0 };
    for (const l of lines) {
      if (l.kind === 'opening') t.open -= l.v;
      else if (l.v < 0) t.inv -= l.v;
      else t.pay += l.v;
    }
    t.open = r2(t.open); t.inv = r2(t.inv); t.pay = r2(t.pay); t.closing = r2(t.open + t.inv - t.pay);
    return t;
  }

  /* ---------- matching ---------- */
  // nature: 'inv' raises the receivable, 'pay' lowers it
  const NATURE = { invoice: 'inv', dn: 'inv', jvdr: 'inv', payrev: 'inv', payment: 'pay', cn: 'pay', jvcr: 'pay', tds: 'tds', opening: 'open' };
  const VNATURE = { invoice: 'inv', cn: 'inv', refund: 'inv', payment: 'pay', dn: 'pay', ourSale: 'pay', tds: 'tds', opening: 'open' };
  const VCAT = { invoice: 'V_INV', refund: 'V_REFUND', dn: 'V_DN', payment: 'V_PAY', cn: 'V_CN', ourSale: 'V_OURSALE', tds: 'TDS' };
  const SCAT = { invoice: 'S_INV', payment: 'S_PAY', dn: 'S_DN', cn: 'S_CN', payrev: 'S_PAYREV', jvdr: 'S_JVDR', jvcr: 'S_JVCR', tds: 'TDS' };

  // Several "our books" exports (e.g. customer + vendor account of the same party) become one list
  function mergeSap(list) {
    const out = { file: list.map(s => s.file).join(', '), entries: [], warnings: [], account: list.map(s => s.account).filter(Boolean).join(', ') };
    let n = 0;
    for (const s of list) {
      out.warnings.push(...s.warnings.map(w => s.file + ': ' + w));
      for (const e of s.entries) out.entries.push({ ...e, id: 'S' + (++n), file: s.file });
    }
    return out;
  }

  function reconcile(sapRes, venList, opt) {
    opt = Object.assign({ tol: 1, windowDays: 45, payWindow: 10, asOn: null }, opt || {});
    const tol = opt.tol;
    const asOn = opt.asOn;
    const excluded = { sap: 0, ven: 0 };
    const S0 = sapRes.entries.filter(e => { if (asOn != null && e.kind !== 'opening' && (e.postDate ?? e.date) > asOn) { excluded.sap++; return false; } return true; });
    // SAP clearing entries have no customer counterpart and are left out: nil lines, and documents whose lines cancel out
    const clearing = new Set();
    {
      const byDoc = new Map();
      for (const e of S0) {
        if (e.kind === 'opening') continue;
        if (Math.abs(e.amt) < 0.005) { clearing.add(e); continue; }
        if (!e.docNo) continue;
        const k = e.docNo + '|' + (e.file || '');
        if (!byDoc.has(k)) byDoc.set(k, []);
        byDoc.get(k).push(e);
      }
      for (const [, es] of byDoc) {
        if (es.length < 2) continue;
        if (Math.abs(es.reduce((a, e) => a + e.amt, 0)) < 0.005) { es.forEach(e => clearing.add(e)); continue; }
        for (const a of es) {
          if (clearing.has(a) || a.amt <= 0) continue;
          const b = es.find(x => !clearing.has(x) && x !== a && Math.abs(x.amt + a.amt) < 0.005);
          if (b) { clearing.add(a); clearing.add(b); }
        }
      }
    }
    excluded.clearing = [...clearing];
    const S = S0.filter(e => !clearing.has(e)).map(e => ({ ...e, m: null }));
    // statements of consecutive years / periods: a later file's opening is the earlier file's closing, so it is not counted again
    const chained = new Set();
    {
      const closeOf = vr => r2(vr.lines.reduce((a, l) => a + l.v, 0));
      const firstDay = vr => vr.lines.reduce((mn, l) => (l.kind !== 'opening' && l.date != null && (mn == null || l.date < mn) ? l.date : mn), null);
      const lastDay = vr => vr.lines.reduce((mx, l) => (l.kind !== 'opening' && l.date != null && (mx == null || l.date > mx) ? l.date : mx), null);
      for (const b of venList) {
        const ob = b.lines.filter(l => l.kind === 'opening');
        const o = r2(ob.reduce((a, l) => a + l.v, 0));
        if (!ob.length || Math.abs(o) < 0.005) continue;
        const a = venList.find(x => x !== b && Math.abs(closeOf(x) - o) <= 1 && (lastDay(x) == null || firstDay(b) == null || lastDay(x) <= firstDay(b)));
        if (a) { ob.forEach(l => chained.add(l)); b.chainedFrom = a.file; }
      }
    }
    excluded.chained = chained.size;
    // overlapping statements (the same period sent twice, or a later file repeating the last months): a line already
    // in an earlier file - same date, amount and text - is counted once
    const overlap = new Set();
    if (venList.length > 1) {
      const seen = new Map();
      venList.forEach((vr, fi) => {
        const here = new Map();
        for (const l of vr.lines) {
          if (l.kind === 'opening') continue;
          const k = l.date + '|' + l.v + '|' + String(l.part || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
          const used = here.get(k) || 0;
          here.set(k, used + 1);
          const earlier = seen.get(k) || [];
          if (earlier.length > used && earlier[used] !== fi) overlap.add(l);
        }
        for (const [k, n] of here) { const a = seen.get(k) || []; while (a.length < n) a.push(fi); seen.set(k, a); }
      });
      // an overlapping later file's opening is the balance before the repeated lines: the earlier file already has them
      venList.forEach(vr => { if (vr.lines.some(l => overlap.has(l))) vr.lines.filter(l => l.kind === 'opening').forEach(l => overlap.add(l)); });
    }
    excluded.overlap = [...overlap].filter(l => l.kind !== 'opening').length;
    const V = [];
    venList.forEach(vr => vr.lines.forEach(l => {
      if (chained.has(l) || overlap.has(l)) return;
      if (asOn != null && l.kind !== 'opening' && l.date != null && l.date > asOn) { excluded.ven++; return; }
      V.push({ ...l, m: null });
    }));
    // balance jumps (an entry the customer did not print) are never matched: they stay as items of their own
    V.filter(l => l.kind === 'jump').forEach(l => { l.m = { id: 'J', s: [], v: [l], res: l.v, type: 'jump', how: 'jump' }; });
    const matches = [];
    const addMatch = (ss, vv, how) => {
      const id = 'M' + (matches.length + 1);
      const res = r2(ss.reduce((a, e) => a + e.amt, 0) + vv.reduce((a, l) => a + l.v, 0));
      const wht = r2(ss.reduce((a, e) => a + e.wht, 0));
      let type;
      if (how === 'opening') type = 'opening';
      else if (Math.abs(res) <= tol) type = Math.abs(res) < 0.005 ? 'exact' : 'round';
      else if (wht > 0 && Math.abs(Math.abs(res) - wht) <= tol) type = 'tds';
      else type = 'amtdiff';
      const mm = { id, s: ss, v: vv, res, wht, type, how };
      ss.forEach(e => (e.m = mm)); vv.forEach(l => (l.m = mm));
      matches.push(mm);
      return mm;
    };
    const free = a => a.filter(x => !x.m);
    const dd = (e, l) => {
      if (l.date == null) return 999;
      const a = e.docDate != null ? Math.abs(e.docDate - l.date) : 999;
      const b = e.postDate != null ? Math.abs(e.postDate - l.date) : 999;
      return Math.min(a, b);
    };
    const fits = (res, wht) => Math.abs(res) <= tol ? (Math.abs(res) < 0.005 ? 0 : 1) : (wht > 0 && Math.abs(Math.abs(res) - wht) <= tol ? 2 : -1);
    // difference equal to a standard TDS rate on the gross figure (194Q 0.1%, 194C 1%/2%, 194J 2%/10% ...)
    const TDS_RATES = [0.001, 0.01, 0.02, 0.05, 0.1];
    // or on the value before GST (194Q / 194C are worked out on the taxable value: 0.1% of invoice / 1.05 etc.)
    const GST_RATES = [0.05, 0.12, 0.18, 0.28];
    const rateFit = (res, gross) => Math.abs(res) >= 1 && (TDS_RATES.some(p => Math.abs(Math.abs(res) - p * Math.abs(gross)) <= 1.01) ||
      [0.001, 0.01, 0.02].some(p => GST_RATES.some(g => Math.abs(Math.abs(res) - p * Math.abs(gross) / (1 + g)) <= 1.01)));
    // difference = GST on one side only (base value vs value incl. GST): |res| = rate x the smaller figure
    const gstRate = (res, a, b) => { if (Math.abs(res) < 1) return 0; const sm = Math.min(Math.abs(a), Math.abs(b)); return GST_RATES.find(p => Math.abs(Math.abs(res) - p * sm) <= 1.01) || 0; };
    // TCS u/s 206C charged by us on the invoice (0.1%, earlier 0.075%) and not booked by the customer
    const tcsHintAll = S.some(e => /\btcs\b|206\s*c/i.test(e.text + ' ' + e.ref)) || V.some(l => /\btcs\b|206\s*c/i.test(l.part + ' ' + l.vtype + ' ' + l.vch));
    const tcsFit = (e, l) => {
      const res = e.amt + l.v;
      if (e.wht > 0 || res < 1 || l.v >= 0 || NATURE[e.kind] !== 'inv') return false;
      if (![0.001, 0.00075].some(p => Math.abs(res - p * Math.abs(l.v)) <= 1.01)) return false;
      return tcsHintAll;
    };
    const anyFit = (e, l) => { const res = e.amt + l.v; return fits(res, e.wht) >= 0 || tcsFit(e, l) || rateFit(res, e.amt) || gstRate(res, e.amt, l.v) > 0; };
    const setType = (m) => {
      if (m.type !== 'amtdiff' || m.s.length !== 1 || m.v.length !== 1) return m;
      const e = m.s[0], l = m.v[0];
      if (tcsFit(e, l)) m.type = 'tcs';
      else if (gstRate(m.res, e.amt, l.v)) { m.type = 'gst'; m.gst = gstRate(m.res, e.amt, l.v); }
      else if (rateFit(m.res, e.amt) && NATURE[e.kind] === VNATURE[l.kind] && m.res > 0) m.type = 'tds';
      return m;
    };

    // 0. opening balances. When our export starts with an opening balance, customer entries dated before our first
    //    entry belong to that opening too (their ledger goes back further than our extract)
    const so = S.filter(e => e.kind === 'opening'), vo = V.filter(l => l.kind === 'opening');
    let fromDay = opt.fromDay ?? null;
    if (fromDay == null && so.length) fromDay = S.reduce((mn, e) => { const d = e.kind === 'opening' ? null : (e.postDate ?? e.date); return d != null && (mn == null || d < mn) ? d : mn; }, null);
    if (fromDay != null) V.forEach(l => { if (l.kind !== 'opening' && l.date != null && l.date < fromDay) { l.rolled = true; vo.push(l); } });
    excluded.rolled = V.filter(l => l.rolled).length;
    excluded.fromDay = fromDay;
    if (so.length || vo.length) addMatch(so, vo, 'opening');

    // 0b. transfers between two of our own accounts (customer <-> vendor of the same party) cancel out
    if (new Set(S.map(e => e.file)).size > 1) {
      for (const a of free(S)) {
        if (a.kind === 'opening' || a.m) continue;
        const b = free(S).find(x => x !== a && x.file !== a.file && x.kind !== 'opening' && Math.abs(x.amt + a.amt) <= 0.005 && Math.abs((x.postDate ?? x.date) - (a.postDate ?? a.date)) <= 3);
        if (b) addMatch([a, b], [], 'internal');
      }
    }

    // 1. our document number (invoice / credit note no.) quoted on the customer's line
    {
      const sByDoc = new Map();
      for (const e of free(S)) {
        if (e.kind === 'opening') continue;
        for (const k of docKeys(e.docNo + ' ' + e.ref + ' ' + e.assign)) { if (!sByDoc.has(k)) sByDoc.set(k, []); sByDoc.get(k).push(e); }
      }
      const cand = [];
      for (const l of free(V)) {
        if (l.kind === 'opening') continue;
        const keys = docKeys(l.vch + ' ' + l.part + ' ' + (l.raw || ''));
        for (const k of keys) for (const e of sByDoc.get(k) || []) {
          if (Math.sign(l.v) === Math.sign(e.amt)) continue;
          const res = e.amt + l.v, f = fits(res, e.wht), af = anyFit(e, l);
          if (f < 0 && !af && Math.abs(res) > 0.5 * Math.abs(e.amt)) continue; // a reused number, not the same document
          cand.push([f >= 0 ? 0 : af ? 1 : 2, keys.size > 1 ? 1 : 0, dd(e, l), e, l, k]);
        }
      }
      cand.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
      for (const [, , , e, l, k] of cand) if (!e.m && !l.m) { const m = addMatch([e], [l], 'docno'); m.token = k; }
    }

    // 1a. reference (invoice / note numbers)
    const vByKey = new Map();
    for (const l of free(V)) {
      if (l.kind === 'payment' || l.kind === 'tds') continue;
      for (const k of [refKey(l.vch), refKey(l.part)]) if (k) { if (!vByKey.has(k)) vByKey.set(k, []); vByKey.get(k).push(l); }
    }
    for (const e of free(S)) {
      if (e.kind === 'payment' || e.kind === 'opening') continue;
      const keys = [refKey(e.ref), refKey(e.assign), refKey(e.docNo)].filter(Boolean);
      let best = null, bs = 1e18;
      for (const k of keys) for (const l of vByKey.get(k) || []) {
        if (l.m || Math.sign(l.v) === Math.sign(e.amt)) continue;
        const res = e.amt + l.v, f = fits(res, e.wht);
        const sc = (f >= 0 ? f : 10 + Math.abs(res) / 1e6) * 1000 + dd(e, l);
        if (sc < bs) { bs = sc; best = l; }
      }
      if (best) {
        const res = e.amt + best.v;
        if (fits(res, e.wht) >= 0 || Math.abs(res) <= 0.5 * Math.abs(e.amt)) addMatch([e], [best], 'reference');
      }
    }

    // 1b. same serial number once prefixes / financial year are dropped ("26-27/UP/072" = "UP072"), if the amounts agree
    {
      const cand = [];
      for (const e of free(S)) {
        if (e.kind === 'payment' || e.kind === 'opening') continue;
        const ts = new Set([tailNum(e.ref), tailNum(e.assign)].filter(Boolean));
        if (!ts.size) continue;
        for (const l of free(V)) {
          if (l.kind === 'payment' || l.kind === 'tds' || l.kind === 'opening' || Math.sign(l.v) === Math.sign(e.amt)) continue;
          const tl = tailNum(l.vch) || tailNum(l.part);
          if (!tl || !ts.has(tl) || !anyFit(e, l)) continue;
          const d = dd(e, l);
          if (d <= 200) cand.push([fits(e.amt + l.v, e.wht) >= 0 ? 0 : 1, d, e, l]);
        }
      }
      cand.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      for (const [, , e, l] of cand) if (!e.m && !l.m) addMatch([e], [l], 'ref-number');
    }

    // 1c. reversals: an entry and its exact reversal on the same side cancel out (same reference, or marked reversal / cancelled)
    {
      const REV = /revers|cancel|\brev\b|\bwrong(ly)?\b|rectif/i;
      for (const a of free(S)) {
        if (a.m || a.kind === 'opening') continue;
        const ka = refKey(a.ref);
        const b = free(S).find(x => x !== a && !x.m && x.kind !== 'opening' && (x.file || '') === (a.file || '') && Math.abs(x.amt + a.amt) < 0.005 &&
          ((ka && refKey(x.ref) === ka && x.docType === a.docType && a.kind !== 'payment' && x.kind !== 'payment') || REV.test(a.text + ' ' + x.text) ||
            (/^jv/.test(a.kind) && /^jv/.test(x.kind) && x.docType === a.docType && (x.postDate ?? x.date) === (a.postDate ?? a.date))));
        if (b) addMatch([a, b], [], 'reversal');
      }
      for (const a of free(V)) {
        if (a.m || a.kind === 'opening') continue;
        const ka = refKey(a.vch);
        const b = free(V).find(x => x !== a && !x.m && x.kind !== 'opening' && Math.abs(x.v + a.v) < 0.005 &&
          ((ka && refKey(x.vch) === ka && a.kind !== 'payment' && x.kind !== 'payment') || REV.test(a.part + ' ' + a.vtype + ' ' + x.part + ' ' + x.vtype)) && Math.abs((a.date ?? 0) - (x.date ?? 0)) <= 120);
        if (b) addMatch([], [a, b], 'reversal');
      }
    }

    // 1d. a PO / UTR / cheque / transaction number found on both sides ties the entries, whatever the date gap
    {
      const vTok = new Map();
      for (const l of free(V)) {
        if (l.kind === 'opening') continue;
        for (const t of idTokens(l.part + ' ' + l.vch)) { if (!vTok.has(t)) vTok.set(t, []); vTok.get(t).push(l); }
      }
      const cand = [];
      for (const e of free(S)) {
        if (e.kind === 'opening') continue;
        for (const t of idTokens(e.ref + ' ' + e.text + ' ' + e.assign)) {
          const ls = vTok.get(t) || [];
          if (ls.length > 12) continue; // a number on every line (customer code etc.) ties nothing
          for (const l of ls) {
            if (Math.sign(l.v) === Math.sign(e.amt) || !anyFit(e, l)) continue;
            const d = dd(e, l);
            if (d <= 200) cand.push([t.startsWith('ID:') ? 0 : 1, fits(e.amt + l.v, e.wht) >= 0 ? 0 : 1, d, e, l, t]);
          }
        }
      }
      cand.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
      for (const [, , , e, l, t] of cand) if (!e.m && !l.m) { const m = addMatch([e], [l], t.startsWith('PO:') ? 'po' : 'utr'); m.token = t.slice(3); }
    }

    // 2. one-to-one by amount (exact / rounding / net of TDS), nearest date, same nature first
    const pairs = [];
    const fs = free(S).filter(e => e.kind !== 'opening'), fv = free(V).filter(l => l.kind !== 'opening');
    for (const e of fs) for (const l of fv) {
      if (Math.sign(l.v) === Math.sign(e.amt)) continue;
      const f = fits(e.amt + l.v, e.wht);
      if (f < 0) continue;
      const d = dd(e, l);
      const same = NATURE[e.kind] === VNATURE[l.kind];
      if (d > (same ? opt.windowDays : Math.min(opt.windowDays, 15))) continue;
      pairs.push([same ? 0 : 1, f, d, e, l]);
    }
    pairs.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
    for (const [, , , e, l] of pairs) if (!e.m && !l.m) addMatch([e], [l], 'amount');

    // 2b. same-nature pair whose gap is a standard TDS rate, TCS, or GST on one side
    {
      const rp = [];
      for (const e of free(S)) for (const l of free(V)) {
        if (e.kind === 'opening' || l.kind === 'opening' || l.kind === 'tds' || e.kind === 'tds') continue;
        if (Math.sign(l.v) === Math.sign(e.amt) || NATURE[e.kind] !== VNATURE[l.kind]) continue;
        const d = dd(e, l);
        if (d > opt.windowDays) continue;
        const res = e.amt + l.v;
        const kind = tcsFit(e, l) ? 'tcs' : rateFit(res, e.amt) && res > 0 ? 'tds' : gstRate(res, e.amt, l.v) ? 'gst' : null;
        if (kind) rp.push([kind === 'gst' ? 1 : 0, d, e, l, kind]);
      }
      rp.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      for (const [, , e, l, kind] of rp) if (!e.m && !l.m) {
        const m = addMatch([e], [l], kind + '-rate');
        m.type = kind;
        if (kind === 'gst') m.gst = gstRate(m.res, e.amt, l.v);
      }
    }

    // 3. grouped: one SAP document / receipt vs several customer lines, and vice versa
    const groupBy = (arr, keyFn) => { const m = new Map(); for (const x of arr) { const k = keyFn(x); if (k == null) continue; if (!m.has(k)) m.set(k, []); m.get(k).push(x); } return m; };
    const tryGroupS = (groups) => {
      for (const [, g] of groups) {
        const gs = g.filter(e => !e.m);
        if (gs.length < 2) continue;
        const sum = gs.reduce((a, e) => a + e.amt, 0), wht = gs.reduce((a, e) => a + e.wht, 0);
        let best = null, bd = 1e9;
        for (const l of free(V)) {
          if (l.kind === 'opening' || Math.sign(l.v) === Math.sign(sum)) continue;
          if (fits(sum + l.v, wht) < 0) continue;
          const d = Math.min(...gs.map(e => dd(e, l)));
          if (d <= opt.windowDays && d < bd) { bd = d; best = l; }
        }
        if (best) addMatch(gs, [best], 'group');
      }
    };
    tryGroupS(groupBy(free(S).filter(e => e.kind !== 'opening' && e.docNo), e => e.docNo + '|' + Math.sign(e.amt)));
    tryGroupS(groupBy(free(S).filter(e => e.kind === 'payment'), e => (e.postDate ?? e.date) + '|pay'));
    const tryGroupV = (groups) => {
      for (const [, g] of groups) {
        const gv = g.filter(l => !l.m);
        if (gv.length < 2) continue;
        const sum = gv.reduce((a, l) => a + l.v, 0);
        let best = null, bd = 1e9;
        for (const e of free(S)) {
          if (e.kind === 'opening' || Math.sign(e.amt) === Math.sign(sum)) continue;
          if (fits(e.amt + sum, e.wht) < 0) continue;
          const d = Math.min(...gv.map(l => dd(e, l)));
          if (d <= opt.windowDays && d < bd) { bd = d; best = e; }
        }
        if (best) addMatch([best], gv, 'group');
      }
    };
    // one payment split by the customer invoice by invoice: same UTR / cheque no., or same date
    tryGroupV(groupBy(free(V).filter(l => l.kind === 'payment'), l => { const t = [...idTokens(l.part + ' ' + l.vch)][0]; return t ? t + '|' + l.kind : null; }));
    tryGroupV(groupBy(free(V).filter(l => l.kind !== 'opening'), l => l.date + '|' + l.kind));

    // 4. small subset sums for payments (combined receipts / split payments) and TDS (quarterly booking vs per-payment TDS)
    const subsetMatch = (targets, pool, tAmt, pAmt, tDate, pDate, make, win, kmax) => {
      for (const t of targets) {
        if (t.m) continue;
        const want = -tAmt(t);
        const cand = pool.filter(p => !p.m && Math.sign(pAmt(p)) === Math.sign(want) && Math.abs(pDate(p) - tDate(t)) <= win && Math.abs(pAmt(p)) <= Math.abs(want) + tol)
          .sort((a, b) => Math.abs(pDate(a) - tDate(t)) - Math.abs(pDate(b) - tDate(t))).slice(0, 14);
        let found = null;
        const rec = (start, k, acc, sum) => {
          if (found) return;
          if (acc.length >= 2 && Math.abs(sum - want) <= tol) { found = acc.slice(); return; }
          if (acc.length === k) return;
          for (let i = start; i < cand.length && !found; i++) { acc.push(cand[i]); rec(i + 1, k, acc, sum + pAmt(cand[i])); acc.pop(); }
        };
        for (let k = 2; k <= kmax && !found; k++) rec(0, k, [], 0);
        if (found) make(t, found);
      }
    };
    const dS = e => e.postDate ?? e.date ?? 0, dV = l => l.date ?? 0;
    subsetMatch(free(V).filter(l => l.kind === 'payment'), free(S).filter(e => e.kind === 'payment'), l => l.v, e => e.amt, dV, dS, (l, ss) => addMatch(ss, [l], 'combined'), opt.payWindow, 4);
    subsetMatch(free(S).filter(e => e.kind === 'payment'), free(V).filter(l => l.kind === 'payment'), e => e.amt, l => l.v, dS, dV, (e, vv) => addMatch([e], vv, 'combined'), opt.payWindow, 4);
    subsetMatch(free(S).filter(e => e.kind === 'tds'), free(V).filter(l => l.kind === 'tds'), e => e.amt, l => l.v, dS, dV, (e, vv) => addMatch([e], vv, 'combined'), 200, 6);

    // 4b. same-nature amount that is unique on both sides: match whatever the date gap (late booking)
    {
      const fs2 = free(S).filter(e => e.kind !== 'opening'), fv2 = free(V).filter(l => l.kind !== 'opening');
      const cands = new Map();
      for (const e of fs2) for (const l of fv2) {
        if (Math.sign(l.v) === Math.sign(e.amt) || NATURE[e.kind] !== VNATURE[l.kind]) continue;
        if (fits(e.amt + l.v, e.wht) < 0 || dd(e, l) > 200) continue;
        if (!cands.has(e)) cands.set(e, []);
        cands.get(e).push(l);
      }
      const vCount = new Map();
      for (const [, ls] of cands) for (const l of ls) vCount.set(l, (vCount.get(l) || 0) + 1);
      for (const [e, ls] of cands) if (ls.length === 1 && vCount.get(ls[0]) === 1 && !e.m && !ls[0].m) addMatch([e], ls, 'amount-late');
    }

    // 4c. an unmatched line that exactly explains the opening difference
    {
      const om = matches.find(m => m.how === 'opening');
      if (om && Math.abs(om.res) > tol) {
        const hitS = free(S).find(e => Math.abs(om.res + e.amt) <= tol);
        const hitV = !hitS && free(V).find(l => Math.abs(om.res + l.v) <= tol);
        if (hitS) { hitS.m = om; om.s.push(hitS); om.res = r2(om.res + hitS.amt); om.offset = hitS; }
        else if (hitV) { hitV.m = om; om.v.push(hitV); om.res = r2(om.res + hitV.v); om.offset = hitV; }
      }
    }

    // 4d. an amount difference fully explained by one unmatched customer debit / credit note of the same size
    for (const m of matches.filter(m => m.type === 'amtdiff')) {
      const gap = m.res;
      const note = free(V).find(l => (l.kind === 'cn' || l.kind === 'dn') && Math.abs(gap + l.v) <= tol && dd(m.s[0] || {}, l) <= opt.windowDays);
      if (!note) continue;
      note.m = m; m.v.push(note); m.note = note;
      m.res = r2(m.res + note.v);
      m.type = Math.abs(m.res) <= tol ? (Math.abs(m.res) < 0.005 ? 'exact' : 'round') : (m.wht > 0 && Math.abs(Math.abs(m.res) - m.wht) <= tol ? 'tds' : 'amtdiff');
    }
    // 4e. a remaining amount difference that is exactly TCS, GST or a TDS rate is named as such
    matches.filter(m => m.type === 'amtdiff').forEach(setType);
    // 4f. the customer booked our invoice net of our credit note (shortage / rate difference) instead of a debit note:
    //     invoice - our CN = customer's amount, exactly or net of TDS
    for (const m of matches.filter(m => m.type === 'amtdiff' && m.s.length === 1 && m.v.length === 1 && m.s[0].kind === 'invoice' && m.res > 0)) {
      const e = m.s[0];
      const c = free(S).filter(x => x.kind === 'cn' && x.amt < 0 && -x.amt < m.res + tol && dd(x, m.v[0]) <= opt.windowDays)
        .map(x => ({ x, res: r2(m.res + x.amt) }))
        .filter(o => Math.abs(o.res) <= tol || (o.res > 0 && rateFit(o.res, e.amt + o.x.amt)))
        .sort((a, b) => Math.abs(a.res) - Math.abs(b.res))[0];
      if (!c) continue;
      c.x.m = m; m.s.push(c.x); m.ourNote = c.x; m.res = c.res;
      m.type = Math.abs(m.res) <= tol ? (Math.abs(m.res) < 0.005 ? 'exact' : 'round') : 'tds';
    }

    /* ---------- reconciling items ---------- */
    const items = [];
    const push = (cat, e, extra) => items.push(Object.assign({ cat, effect: r2(e) }, extra));
    for (const m of matches) {
      if (m.type === 'opening') { if (Math.abs(m.res) > 0.005) push('OPEN', m.res, { date: null, ref: 'Opening', text: 'Opening balance as per our books vs Customer' }); continue; }
      const s0 = m.s[0] || {}, v0 = m.v[0] || {};
      if (m.type === 'tds') push('TDS', m.res, { date: v0.date ?? s0.date, ref: s0.docNo || v0.vch, text: s0.text, link: m });
      else if (m.type === 'round') push('ROUND', m.res, { date: s0.date, ref: s0.docNo || v0.vch, link: m });
      else if (m.type === 'tcs') push('TCS', m.res, { date: s0.date ?? v0.date, ref: s0.docNo || v0.vch, link: m });
      else if (m.type === 'gst') push('GST', m.res, { date: s0.date ?? v0.date, ref: s0.docNo || v0.vch, text: 'GST @' + Math.round(m.gst * 100) + '% - ours ' + inr(sumA(m.s)) + ' vs Customer ' + inr(-sumV(m.v)), link: m });
      else if (m.type === 'amtdiff') {
        const t = m.wht > 0 && m.res > m.wht ? m.wht : 0;
        if (t) push('TDS', t, { date: s0.date, ref: s0.docNo, link: m });
        push('AMT', m.res - t, { date: s0.date ?? v0.date, ref: s0.docNo || v0.vch, text: 'ours ' + inr(sumA(m.s)) + ' vs Customer ' + inr(-sumV(m.v)), link: m });
      }
    }
    // the last date the customer's statement covers (its printed period end, else its last entry)
    let venEnd = null;
    venList.forEach(vr => {
      const pe = vr.period ? parseDate(String(vr.period).split(/\s+to\s+/i)[1] || '') : null;
      const last = vr.lines.reduce((mx, l) => (l.kind !== 'opening' && l.date != null && (mx == null || l.date > mx) ? l.date : mx), null);
      const end = pe != null && (last == null || pe >= last) ? pe : last;
      if (end != null && (venEnd == null || end > venEnd)) venEnd = end;
    });
    // duplicates: the same reference and amount booked twice on one side, one copy left unmatched
    const dk = s => { const k = String(s ?? '').toUpperCase().replace(/[^A-Z0-9]/g, ''); return k.length >= 2 && /\d/.test(k) ? k : ''; };
    for (const e of S) if (!e.m && e.kind !== 'opening' && e.kind !== 'payment') {
      const k = dk(e.docNo) || dk(e.ref);
      const o = k && S.find(x => x !== e && x.kind === e.kind && (dk(x.docNo) || dk(x.ref)) === k && Math.abs(x.amt - e.amt) < 0.005);
      if (o) e.dupOf = o;
    }
    for (const l of V) if (!l.m && l.kind !== 'opening' && l.kind !== 'payment' && l.kind !== 'tds') {
      const k = [...docKeys(l.vch + ' ' + l.part)][0] || dk(l.vch);
      const o = k && V.find(x => x !== l && x.kind === l.kind && ([...docKeys(x.vch + ' ' + x.part)][0] || dk(x.vch)) === k && Math.abs(x.v - l.v) < 0.005);
      if (o) l.dupOf = o;
    }
    const AFTER = { payment: 'S_PAY_AFTER', invoice: 'S_INV_AFTER', cn: 'S_CN_AFTER' };
    for (const e of S) if (!e.m) {
      let cat = SCAT[e.kind] || (e.amt > 0 ? 'S_INV' : 'S_CN');
      const d = e.postDate ?? e.date;
      if (e.dupOf) cat = 'S_DUP';
      else if (venEnd != null && d != null && d > venEnd && e.kind !== 'opening') { cat = AFTER[e.kind] || 'S_OTHER_AFTER'; e.after = true; }
      push(cat, e.amt, { date: e.date, ref: e.docNo || e.ref, text: e.text, docNo: e.docNo, line: e });
    }
    for (const l of V) if (!l.m) push(l.dupOf ? 'V_DUP' : VCAT[l.kind] || (l.v < 0 ? 'V_INV' : 'V_DN'), l.v, { date: l.date, ref: l.vch, text: l.part, line: l });
    for (const l of V) if (l.kind === 'jump') push('V_JUMP', l.v, { date: l.date, ref: '', text: l.part, line: l });
    // ageing of each reconciling item against the reco date
    let refDay = asOn ?? venEnd;
    if (refDay == null) S.forEach(e => { const d = e.postDate ?? e.date; if (d != null && (refDay == null || d > refDay)) refDay = d; });
    items.forEach(it => { it.age = refDay != null && it.date != null ? Math.max(0, refDay - it.date) : null; });

    const ourBal = r2(S.reduce((a, e) => a + e.amt, 0));          // + = receivable (Dr)
    const custBal = r2(-V.reduce((a, l) => a + l.v, 0));          // customer's balance in our terms: + = they owe us (Cr in their books)
    const totalEffect = r2(items.reduce((a, i) => a + i.effect, 0));
    const stats = {
      sapLines: S.length, venLines: V.length,
      sapMatched: S.filter(e => e.m && e.kind !== 'opening').length, venMatched: V.filter(l => l.m && l.kind !== 'opening' && l.kind !== 'jump').length,
      sapOpen: S.filter(e => !e.m).length, venOpen: V.filter(l => !l.m || l.kind === 'jump').length,
      matches: matches.length, excluded
    };
    stats.dupS = S.filter(e => e.dupOf).length; stats.dupV = V.filter(l => l.dupOf).length;
    stats.after = S.filter(e => e.after).length;
    stats.reversals = matches.filter(m => m.how === 'reversal').length;
    return { S, V, matches, items, custBal, ourBal, totalEffect, unexplained: r2(custBal + totalEffect - ourBal), stats, opt, venEnd, refDay };
  }
  function sumA(a) { return a.reduce((x, e) => x + e.amt, 0); }
  function sumV(a) { return a.reduce((x, l) => x + l.v, 0); }

  // movement of each ledger by nature, for the two-block summary (receivable sense, all positive figures)
  function movements(result) {
    const o = { open: 0, inv: 0, pay: 0, cn: 0, dn: 0, tds: 0, other: 0 };
    const c = { open: 0, inv: 0, pay: 0, dn: 0, cn: 0, tds: 0, other: 0 };
    for (const e of result.S) {
      const a = e.amt;
      if (e.kind === 'opening') o.open += a;
      else if (e.kind === 'invoice') o.inv += a;
      else if (e.kind === 'payment' || e.kind === 'payrev') o.pay -= a;
      else if (e.kind === 'cn') o.cn -= a;
      else if (e.kind === 'dn') o.dn += a;
      else if (e.kind === 'tds') o.tds -= a;
      else o.other += a;
    }
    for (const l of result.V) {
      const a = -l.v; // + raises what they owe us
      if (l.kind === 'opening') c.open += a;
      else if (l.kind === 'invoice') c.inv += a;
      else if (l.kind === 'payment' || l.kind === 'refund') c.pay -= a;
      else if (l.kind === 'dn') c.dn -= a;
      else if (l.kind === 'cn') c.cn += a;
      else if (l.kind === 'tds') c.tds -= a;
      else c.other += a;
    }
    for (const x of [o, c]) for (const k in x) x[k] = r2(x[k]);
    return { ours: o, cust: c };
  }

  /* ---------- labels & remarks ---------- */
  const CATS = {
    OPEN: 'Opening balance difference',
    S_INV: 'Invoice raised by us but not booked by Customer',
    S_DN: 'Debit Note raised by us but not booked by Customer',
    S_PAY: 'Receipt in our books not shown by Customer',
    S_CN: 'Credit Note issued by us but not booked by Customer',
    S_PAYREV: 'Receipt reversal / refund in our books not in Customer ledger',
    S_JVDR: 'Debit entry (JV) in our books not in Customer ledger',
    S_JVCR: 'Credit entry (JV) in our books not in Customer ledger',
    S_INV_AFTER: 'Invoice raised by us after the date of Customer statement',
    S_PAY_AFTER: 'Receipt in our books after the date of Customer statement',
    S_CN_AFTER: 'Credit Note issued by us after the date of Customer statement',
    S_OTHER_AFTER: 'Entry in our books after the date of Customer statement',
    S_DUP: 'Possible duplicate booking in our books (same document and amount)',
    V_DUP: 'Possible duplicate entry in Customer ledger (same reference and amount)',
    V_INV: 'Invoice booked by Customer but not in our books',
    V_CN: 'Credit Note given by Customer but not booked by us',
    V_REFUND: 'Payment from us shown by Customer but not in our books',
    V_PAY: 'Payment made by Customer but not received / booked by us',
    V_DN: 'Debit Note / deduction by Customer not booked by us',
    V_OURSALE: 'Sale by Customer to us not in this ledger (check vendor account)',
    V_JUMP: 'Balance jump in Customer ledger without a printed entry (ask the Customer)',
    TDS: 'TDS deducted by Customer but not booked by us',
    TCS: 'TCS charged by us but not booked by Customer',
    GST: 'GST difference (amount with GST on one side, without on the other)',
    ROUND: 'Rounding differences',
    AMT: 'Difference in amount'
  };
  // categories summed into one line on the statement
  const AGG = new Set(['TDS', 'TCS', 'ROUND', 'OPEN']);
  const HOW_TXT = { docno: 'doc no. ', 'ref-number': 'invoice no. ', po: 'PO ', utr: 'UTR / ref ' };
  const howNote = m => (HOW_TXT[m.how] && m.token ? ' [' + HOW_TXT[m.how] + m.token + ']' : m.how === 'ref-number' ? ' [same invoice no.]' : '');
  const SWORD = { invoice: 'Invoice', payment: 'Payment', cn: 'CN', dn: 'DN', tds: 'TDS', payrev: 'Refund', jvdr: 'JV', jvcr: 'JV' };
  const VWORD = { invoice: 'Invoice', payment: 'Payment', cn: 'CN', dn: 'DN', tds: 'TDS', refund: 'Refund', ourSale: 'Sale' };

  function inr(n) {
    if (n == null || isNaN(n)) return '';
    const neg = n < 0; n = Math.abs(n);
    let [i, f] = n.toFixed(2).split('.');
    const last3 = i.slice(-3), rest = i.slice(0, -3);
    i = (rest ? rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' : '') + last3;
    return (neg ? '-' : '') + i + '.' + f;
  }

  function sapRemark(e) {
    const m = e.m, w = SWORD[e.kind] || 'Entry';
    if (!m) {
      if (e.dupOf) return 'Possible duplicate - same document and amount as ' + (e.dupOf.docNo || '');
      if (e.after) return CATS[{ payment: 'S_PAY_AFTER', invoice: 'S_INV_AFTER', cn: 'S_CN_AFTER' }[e.kind] || 'S_OTHER_AFTER'];
      return w + ' Not Matched - ' + (CATS[SCAT[e.kind]] || 'not in Customer ledger');
    }
    if (m.type === 'opening') {
      if (m.offset === e) return 'Settles opening balance - Customer shows opening net of this';
      return Math.abs(m.res) > 0.005 ? 'Opening Diff' : m.offset ? 'Opening Diff - offset by ' + (m.offset.docNo || m.offset.vch || 'entry') : 'Opening matching';
    }
    if (m.how === 'internal') return 'Transfer between our accounts - nets off';
    if (m.how === 'reversal') { const o = m.s.find(x => x !== e); return 'Reversed - nets off with doc ' + (o ? o.docNo : ''); }
    if (m.ourNote === e) return 'CN Matched - Customer reduced invoice ' + (m.s[0].docNo || '') + ' by this CN instead of a debit note';
    const multi = (m.note ? ' (Customer amount less their note ' + (m.note.vch || '') + ' ' + inr(m.note.v) + ')'
      : m.ourNote ? ' (Customer booked it net of our CN ' + (m.ourNote.docNo || '') + ' ' + inr(-m.ourNote.amt) + ')'
      : m.s.length > 1 ? ' (part of ' + m.s.length + ' lines vs 1 customer entry)' : m.v.length > 1 ? ' (customer shows ' + m.v.length + ' entries)' : '') + howNote(m);
    if (m.type === 'exact') return w + ' Matched' + multi;
    if (m.type === 'round') return w + ' Matched - rounding diff ' + inr(m.res) + multi;
    if (m.type === 'tds') return w + ' Matched With Diff - TDS deducted by Customer ' + inr(Math.abs(m.res)) + multi;
    if (m.type === 'tcs') return w + ' Matched With Diff - TCS ' + inr(m.res) + ' not booked by Customer' + multi;
    if (m.type === 'gst') return w + ' Matched With Diff - GST @' + Math.round(m.gst * 100) + '% - Customer ' + inr(-sumV(m.v)) + ' vs ours ' + inr(sumA(m.s)) + multi;
    return w + ' Matched With Diff - Customer ' + inr(-sumV(m.v)) + ' vs ours ' + inr(sumA(m.s)) + multi;
  }
  function venRemark(l) {
    const m = l.m, w = VWORD[l.kind] || 'Entry';
    if (!m) {
      if (l.dupOf) return 'Possible duplicate - same reference and amount entered twice by Customer';
      return w + ' Not Matched - ' + (CATS[VCAT[l.kind]] || 'not in our books');
    }
    if (m.how === 'jump') return 'Balance jump - the customer\'s running balance changes here without a printed entry';
    if (m.note === l) return 'Note adjusted against ' + ((m.s[0] || {}).docNo || 'invoice') + ' in our books';
    if (m.how === 'reversal') return 'Cancelled / reversed by Customer - nets off';
    if (m.type === 'opening') return m.offset === l ? 'Offsets opening difference' : l.rolled ? 'Before the start of our ledger - taken into opening' : 'Opening';
    if (m.type === 'tcs') return w + ' Matched With Diff - TCS ' + inr(m.res) + ' not booked by Customer' + howNote(m);
    if (m.type === 'gst') return w + ' Matched With Diff - GST @' + Math.round(m.gst * 100) + '% - ours ' + inr(sumA(m.s)) + ' vs Customer ' + inr(-sumV(m.v)) + howNote(m);
    if (m.type === 'tds') return w + ' Matched With Diff - net of TDS ' + inr(Math.abs(m.res)) + (m.ourNote ? ' and our CN ' + (m.ourNote.docNo || '') : '') + howNote(m);
    if (m.type === 'amtdiff') return w + ' Matched With Diff - ours ' + inr(sumA(m.s)) + ' vs Customer ' + inr(-sumV(m.v)) + howNote(m);
    return w + ' Matched' + (m.s.length > 1 ? ' (' + m.s.length + ' lines in our books)' : '') + howNote(m);
  }

  // Statement lines: per-item for documents, aggregated for TDS / rounding / opening
  function statement(result) {
    const add = [], less = [];
    const agg = {};
    for (const it of result.items) {
      if (AGG.has(it.cat)) { agg[it.cat] = r2((agg[it.cat] || 0) + it.effect); continue; }
      const row = { cat: it.cat, label: CATS[it.cat] + (it.cat === 'AMT' || it.cat === 'GST' ? ' - ' + (it.text || '') : ''), ref: it.ref || '', date: it.date, age: it.age, amount: Math.abs(it.effect), effect: it.effect };
      (it.effect > 0 ? add : less).push(row);
    }
    for (const k of ['OPEN', 'TDS', 'TCS', 'ROUND']) {
      const e = agg[k];
      if (!e || Math.abs(e) < 0.005) continue;
      let label = CATS[k];
      if (k === 'TDS' && e < 0) label = 'TDS booked by us in excess of TDS shown by Customer';
      if (k === 'TCS' && e < 0) label = 'TCS booked by Customer but not in our books';
      (e > 0 ? add : less).push({ cat: k, label, ref: '', date: null, amount: Math.abs(e), effect: e });
    }
    const order = Object.keys(CATS);
    const srt = (a, b) => order.indexOf(a.cat) - order.indexOf(b.cat) || (a.date ?? 0) - (b.date ?? 0);
    add.sort(srt); less.sort(srt);
    return { add, less };
  }

  const api = { mergeSap, parseDate, parseAmount, fmtDay, dayNum, dayParts, inr, refKey, docKeys, parseSapRows, parseVendorPdf, parseVendorRows, parseVendorInvPay, invPayTotals, fillYears, tailNum, idTokens, reconcile, statement, movements, sapRemark, venRemark, CATS, classifyCustomer, finishVendor };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.RecoEngine = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
