/* Vendor Reco engine: parsing + matching. Pure JS, no dependencies.
   Sign conventions
   - SAP (our books, FBL1N): A = Amount in Local Currency. Credit (invoice) < 0, debit (payment) > 0.
   - Vendor ledger (their books, our account): V = Debit - Credit. Their invoice > 0, our payment < 0.
   - A matched pair has residual r = A + V (0 when it agrees; = TDS when we deducted TDS).
   - Reconciling item effect e = -(unmatched A | unmatched V | pair residual).
     Balance per vendor (sum V) + sum e = balance per our books in vendor terms (-sum A).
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
    if ((m = s.match(/^(\d{1,2})[-\/. ]([A-Za-z]{3,9})[-\/. ,']*(\d{2,4})$/))) {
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

  /* ---------- amounts ---------- */
  const AMT_RE = /^\(?-?(?:\d{1,3}(?:,\d{2,3})+|\d+)\.\d{1,2}\)?(?:\s*(?:Dr|Cr)\.?)?$|^\(?-?\d{1,3}(?:,\d{2,3})+\)?(?:\s*(?:Dr|Cr)\.?)?$/i;
  function parseAmount(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim().replace(/[₹\s]|Rs\.?|INR/gi, '');
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/^[\d,]+\.\d{2}-$/.test(s)) { neg = true; s = s.slice(0, -1); } // SAP text export: 1,234.00-
    s = s.replace(/(Dr|Cr)\.?$/i, '');
    if (s.startsWith('-') || s.startsWith('−')) { neg = !neg; s = s.slice(1); }
    s = s.replace(/,/g, '');
    if (!/^\d+(\.\d+)?$/.test(s)) return null;
    const n = parseFloat(s);
    return neg ? -n : n;
  }
  const drcr = s => { const m = String(s || '').match(/\b(Dr|Cr)\.?\s*$/i); return m ? m[1].toLowerCase() : null; };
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

  /* ---------- SAP vendor line items (FBL1N export) ---------- */
  const SAP_COLS = [
    ['account', /^account$|^vendor$|^supplier$|^vendor (code|no\.?|number)$/],
    ['name', /^name( 1)?$|^vendor name|^supplier name|^name of|^account name/],
    ['docNo', /document ?(number|no)|^doc\.? ?no|^journal entry( no\.?| number)?$/],
    ['docType', /document ?type|^doc\.? ?type|^type$|^journal entry type/],
    ['docDate', /document ?date|^doc\.? ?date|^journal entry date/],
    ['postDate', /posting ?date|^pstng/],
    ['sgl', /special ?g\/?l/],
    ['amt', /(amount|amt) in (local|lc|company|co\.? ?code)|^amount$/],
    ['dc', /^(dr\.? ?\/ ?cr\.?|d\/c|debit ?\/ ?credit)( ind.*)?$/],
    ['wht', /withholding|^wht|tds amount/],
    ['clearing', /clearing ?doc/],
    ['text', /^text$|^item text/],
    ['ref', /^reference$|^ref\.?$|reference ?key/],
    ['assign', /^assignment/]
  ];
  const PAY_TYPES = new Set(['KZ', 'ZP', 'ZV', 'AZ', 'ZA', 'KP', 'ZB']);
  const PAY_HINT = /payment|paid|advance|neft|rtgs|imps|cheque|chq|\bupi\b|bank|wallet|recharge|vendor below/i;

  function findSapHeader(rows) {
    for (let i = 0; i < Math.min(rows.length, 40); i++) {
      const cells = (rows[i] || []).map(c => String(c ?? '').trim().toLowerCase());
      if (cells.some(c => /^debit(?! ?\/)|^dr\.?$/.test(c)) && cells.some(c => /^credit|^cr\.?$/.test(c))) continue; // a Dr / Cr ledger
      if (cells.some(c => /(amount|amt) in (local|lc|company|co\.? ?code)|^amount$/.test(c)) && cells.some(c => /document|posting|journal entry/.test(c))) return i;
    }
    return -1;
  }

  function parseSapRows(rows, fileName) {
    const out = { file: fileName || '', entries: [], warnings: [], account: '' };
    const h = findSapHeader(rows);
    if (h < 0) { out.warnings.push('No SAP header row found (needs "Amount in Local Currency" and "Document Number" columns).'); return out; }
    const col = {};
    (rows[h] || []).forEach((c, j) => {
      const t = String(c ?? '').trim().toLowerCase();
      for (const [k, re] of SAP_COLS) if (col[k] == null && re.test(t)) { col[k] = j; break; }
    });
    if (col.amt == null) { out.warnings.push('Amount column not found.'); return out; }
    // a bare "Amount" without document types is not clearly SAP: parseBooks then also tries it as a ledger
    out.sure = col.docType != null || !/^amount$/i.test(String(rows[h][col.amt]).trim());
    const g = (r, k) => (col[k] == null ? null : r[col[k]]);
    // unsigned amounts with a Dr / Cr (S / H) column
    const useDc = col.dc != null && !rows.slice(h + 1).some(r => (parseAmount((r || [])[col.amt]) || 0) < 0);
    let n = 0;
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      let amt = parseAmount(g(r, 'amt'));
      if (amt == null) continue;
      if (useDc && /^(c|h|cr\.?|credit)$/i.test(String(g(r, 'dc') ?? '').trim())) amt = -amt;
      const docNo = String(g(r, 'docNo') ?? '').trim();
      const docType = String(g(r, 'docType') ?? '').trim().toUpperCase();
      const ref = String(g(r, 'ref') ?? '').trim();
      const text = String(g(r, 'text') ?? '').trim();
      const docDate = parseDate(g(r, 'docDate')), postDate = parseDate(g(r, 'postDate'));
      const isOpening = /opening/i.test(docNo + ' ' + ref + ' ' + text + ' ' + String(g(r, 'clearing') ?? '') + ' ' + String(g(r, 'docDate') ?? ''));
      if (!isOpening && !docNo && !docType && !ref && !text && docDate == null && postDate == null) continue; // total row
      if (!isOpening && !docNo && Math.abs(amt) < 0.005) continue; // helper rows with nil amount
      const acct = String(g(r, 'account') ?? '').trim();
      if (acct && !out.account) out.account = acct;
      const wht = Math.abs(parseAmount(g(r, 'wht')) || 0);
      const sgl = String(g(r, 'sgl') ?? '').trim().toUpperCase();
      const e = {
        id: 'S' + (++n), src: 'sap', row: i + 1, account: acct, name: String(g(r, 'name') ?? '').trim(), docNo, docType, docDate, postDate, sgl,
        amt: r2(amt), wht: r2(wht), clearing: String(g(r, 'clearing') ?? '').trim(), text, ref, assign: String(g(r, 'assign') ?? '').trim()
      };
      e.date = e.docDate ?? e.postDate;
      if (isOpening) e.kind = 'opening';
      else {
        const pay = PAY_TYPES.has(docType) || (sgl && /^[AFM]$/.test(sgl)) || (/^(SA|AB|ZJ|ZG|KA)$/.test(docType) && PAY_HINT.test(text + ' ' + ref));
        const jv = /^(SA|AB|ZJ|ZG|KA|ZT)$/.test(docType) && !pay;
        if (amt < 0) e.kind = pay ? 'payrev' : jv ? 'jvcr' : 'invoice';
        else e.kind = pay ? 'payment' : jv ? 'jvdr' : 'dn';
      }
      out.entries.push(e);
    }
    if (!out.entries.length) out.warnings.push('No line items read below the header row.');
    return out;
  }

  /* ---------- vendor ledger: classification ---------- */
  function classifyVendor(l) {
    const t = (l.part + ' ' + l.vtype + ' ' + l.vch).toLowerCase();
    const vt = (l.vtype || '').toLowerCase();
    if (l.kind === 'opening') return 'opening';
    if (/\btds\b|tax deducted|194[a-z]?\b|withholding/.test(t)) return 'tds';
    // the voucher type, when present, is the most reliable signal
    if (/credit ?note|cr\.? ?note|\bslrt\b|return/.test(vt)) return l.v > 0 ? 'dn' : 'cn';
    if (/debit ?note|dr\.? ?note/.test(vt)) return l.v > 0 ? 'dn' : 'cn';
    if (/^purchase/.test(vt) && l.v < 0) return 'ourSale';
    if (/^(sale|sales|tax invoice|invoice|gst invoice|bill|purchase|mannual sales|manual sales)\b/.test(vt)) return l.v > 0 ? 'invoice' : 'cn';
    if (/receipt|\brcpt\b|payment|\bpymt\b|bank|contra/.test(vt)) return l.v < 0 ? 'payment' : 'refund';
    if (/credit ?note|cr\.? ?note|c\/note|\bslrt\b|sales return|rate diff|\bcn\b|\/cn\//.test(t)) return l.v > 0 ? 'dn' : 'cn';
    if (/debit ?note|dr\.? ?note|\bdn\b/.test(t)) return l.v > 0 ? 'dn' : 'cn';
    if (/receipt|\brcpt\b|bank|neft|rtgs|imps|cheque|\bchq\b|\bupi\b|payment|branch|\bcash\b/.test(t)) return l.v < 0 ? 'payment' : 'refund';
    return l.v > 0 ? 'invoice' : 'cn';
  }

  function finishVendor(res) {
    let n = 0;
    for (const l of res.lines) {
      l.v = r2((l.dr || 0) - (l.cr || 0));
      l.id = 'V' + (++n);
      l.src = 'ven';
      l.file = res.file;
      l.kind = l.kindSet || classifyVendor(l);
    }
    const computed = r2(res.lines.reduce((s, l) => s + l.v, 0));
    res.computedClosing = computed;
    if (res.statedClosing != null) res.check = Math.abs(computed - res.statedClosing) < 1 ? 'ok' : 'diff';
    else res.check = 'none';
    return res;
  }

  /* ---------- vendor ledger: PDF (positioned text) ---------- */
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

  // One print covering several years: "Closing Balance" on 31 March, then "Opening Balance" of the same amount on
  // 1 April. That opening only repeats what the lines above already add up to, so it is not an entry.
  const carriesOn = (lines, dr, cr) => lines.length > 0 && Math.abs(lines.reduce((a, l) => a + (l.dr || 0) - (l.cr || 0), 0) - ((dr || 0) - (cr || 0))) < 1;

  const SKIP_ROW = /brought forward|carried (over|forward)|continued|^page \d|^total\b|grand total/i;
  const LEAD = /^(to|by|dr|cr)\.?\s+/i;

  function parseVendorPdf(pages, fileName) {
    const res = { file: fileName || '', lines: [], warnings: [], statedClosing: null, title: '', period: '' };
    let cols = null, last = null, lastDate = null, headerSeen = false, openingFromText = null, nilTotal = false;
    pages.forEach((pg, pi) => {
      const rows = groupRows(pg.items || []);
      // a page without its own header row continues the previous page's table
      let inTable = pi > 0 && !!cols && !rows.some(r => headerCols(r));
      for (const row of rows) {
        const hc = headerCols(row);
        if (hc) { cols = hc; inTable = true; headerSeen = true; continue; }
        const rowText = row.map(t => t.s).join(' ');
        if (!inTable) {
          let m;
          if (!res.period && (m = rowText.match(/(\d{1,2}[-\/.][A-Za-z0-9]{1,9}[-\/.]\d{2,4})\s+to\s+(\d{1,2}[-\/.][A-Za-z0-9]{1,9}[-\/.]\d{2,4})/i))) res.period = m[1] + ' to ' + m[2];
          if ((m = rowText.match(/opening bal[a-z.]*\s*[=:]?\s*(?:rs\.?)?\s*([\d,]+\.\d{2})\s*(dr|cr)?/i))) {
            const a = parseAmount(m[1]);
            openingFromText = (m[2] || 'dr').toLowerCase() === 'cr' ? -a : a;
          }
          if (pi === 0 && !res.title && rowText.length > 3 && !/^\[?\d|plot|road|gst|cin|pan|tan|tin|e-?mail|phone|ph\.|area|distt|pin/i.test(rowText)) res.title = rowText.slice(0, 80);
          continue;
        }
        // closing line in free text (e.g. "Closing Bal. = Rs. 36,52,230.00 Dr")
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
          // a run that starts with a date in the left margin ("2-May-26 Dr Delhi Office") carries the date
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
        if (!cell.date.length && !part && !cell.vch.length && !cell.vtype.length) { nilTotal = dr != null && cr != null && Math.abs(dr - cr) < 0.005; continue; } // column totals
        const date = cell.date.length ? cell.date[0] : lastDate;
        lastDate = date;
        const isOpen = /opening bal/i.test(part);
        nilTotal = false;
        if (isOpen && carriesOn(res.lines, dr, cr)) { res.statedClosing = null; last = null; continue; }
        last = { date, part: isOpen ? 'Opening Balance' : part, vtype: cell.vtype.join(' '), vch: cell.vch.join(' '), dr: dr || 0, cr: cr || 0, kind: isOpen ? 'opening' : '', bal: bal || '' };
        res.lines.push(last);
      }
    });
    if (openingFromText && !res.lines.some(l => l.kind === 'opening')) {
      res.lines.unshift({ date: res.lines[0] ? res.lines[0].date : null, part: 'Opening Balance', vtype: '', vch: '', dr: openingFromText > 0 ? openingFromText : 0, cr: openingFromText < 0 ? -openingFromText : 0, kind: 'opening' });
    }
    if (res.statedClosing == null) {
      const lb = [...res.lines].reverse().find(l => l.bal && drcr(l.bal));
      if (lb) { const a = Math.abs(parseAmount(lb.bal)); res.statedClosing = drcr(lb.bal) === 'cr' ? -a : a; }
    }
    // equal column totals and no closing line below the last entry: the account closes at nil
    if (res.statedClosing == null && nilTotal && res.lines.length) res.statedClosing = 0;
    if (!headerSeen) res.warnings.push('No Debit/Credit header found. If this is a scanned PDF, enter the lines by hand or paste them from Excel.');
    res.lines.forEach(l => delete l.bal);
    return finishVendor(res);
  }

  /* ---------- recognised text (Tesseract blocks, k = pixels per PDF unit) -> the same positioned pieces a text PDF gives ---------- */
  function ocrItems(blocks, k) {
    const out = [];
    const fix = s => {
      s = s.replace(/^[|\[\]_]+|[|\[\]_]+$/g, '');
      // Indian amounts whose separators were misread: "7.50,000.00", "7,50,000,00"
      const m = s.match(/^(\(?-?)(\d{1,3}(?:[.,]\d{2,3})+)[.,](\d{2})(\)?)$/);
      return m && /[.,]\d{3}$/.test(m[2]) ? m[1] + m[2].replace(/\./g, ',') + '.' + m[3] + m[4] : s;
    };
    for (const b of blocks || []) for (const p of b.paragraphs || []) for (const ln of p.lines || []) {
      const ws = (ln.words || []).map(w => ({ s: fix(String(w.text || '').trim()), x: w.bbox.x0 / k, x1: w.bbox.x1 / k, y0: w.bbox.y0 / k, y1: w.bbox.y1 / k })).filter(w => /[A-Za-z0-9&]/.test(w.s));
      let cur = null;
      for (const w of ws) {
        // words of one phrase stand close together; amounts and dates stay on their own
        const solo = AMT_RE.test(w.s) || parseDate(w.s) != null;
        if (cur && !solo && !cur.solo && w.x - cur.x1 < 6) { cur.s += ' ' + w.s; cur.x1 = w.x1; continue; }
        cur = { s: w.s, x: w.x, x1: w.x1, y: (w.y0 + w.y1) / 2, solo };
        out.push(cur);
      }
    }
    return out.map(t => ({ s: t.s, x: t.x, y: t.y, w: t.x1 - t.x }));
  }

  /* ---------- a report printed to PDF (SAP line items, a ledger with one signed amount column ...) -> rows ----------
     The header (often wrapped over 2-4 lines) sits right above the first line with a date and an amount.
     Columns come from the header words; the borders between columns are the blank gutters in the data below. */
  function pdfTableRows(pages) {
    const rows = [];
    let layout = null;
    const amtLike = s => /^\(?-?\d[\d,]*(\.\d+)?\)?$/.test(s) && (/[,.]/.test(s) || /^-/.test(s));
    const fixLabel = ps => ps.reduce((a, p) => (a && /^[a-z]{1,3}\.?$/.test(p) && /[a-z]$/i.test(a) ? a + p : a ? a + ' ' + p : p), '');
    pages.forEach(pg => {
      // "0.00 INR" printed as one piece: split the number from the currency code
      const items = [];
      for (const i of pg.items || []) {
        const s = String(i.s || '').trim();
        if (!s) continue;
        const m = s.match(/^(\S+)\s+([A-Z]{3})$/);
        if (m && amtLike(m[1]) || m && /^\d+(\.\d+)?$/.test(m[1])) {
          const w1 = i.w * m[1].length / s.length;
          items.push({ s: m[1], x: i.x, y: i.y, w: w1 }, { s: m[2], x: i.x + i.w - i.w * m[2].length / s.length, y: i.y, w: i.w * m[2].length / s.length });
        } else items.push({ s, x: i.x, y: i.y, w: i.w });
      }
      const lines = groupRows(items);
      const top = l => Math.min(...l.map(t => t.y)), bot = l => Math.max(...l.map(t => t.y));
      const fd = lines.findIndex(l => l.some(t => parseDate(t.s) != null) && l.some(t => amtLike(t.s)));
      let start = 0;
      if (fd > 0) {
        const hdr = [];
        let edge = top(lines[fd]);
        for (let k = fd - 1; k >= 0; k--) {
          const gap = edge - bot(lines[k]);
          if (gap > (hdr.length ? 4 : 8)) break;
          hdr.unshift(...lines[k]); edge = top(lines[k]);
        }
        const words = hdr.map(t => t.s).join(' ').toLowerCase();
        if (hdr.length >= 3 && /amount|debit|credit|\bamt\b/.test(words) && !hdr.some(t => amtLike(t.s))) {
          // header columns: header pieces that overlap horizontally belong to one column
          const cl = [];
          for (const t of [...hdr].sort((a, b) => a.x - b.x)) {
            const c = cl[cl.length - 1];
            if (c && t.x <= c.x1 + 0.5) { c.p.push(t); c.x1 = Math.max(c.x1, t.x1); } else cl.push({ x: t.x, x1: t.x1, p: [t] });
          }
          const cols = cl.map(c => ({ label: fixLabel(c.p.sort((a, b) => a.y - b.y || a.x - b.x).map(t => t.s)), c: (c.x + c.x1) / 2, x: c.x, x1: c.x1 }));
          // borders: the least-covered x between two header centres in the data lines of this page
          const data = lines.slice(fd).filter(l => l.length >= 3);
          const maxX = Math.max(...items.map(t => t.x + t.w), ...cols.map(c => c.c)) + 2;
          const cov = new Array(Math.ceil(maxX * 2) + 2).fill(0);
          for (const l of data) for (const t of l) for (let x = Math.floor(t.x * 2); x <= Math.ceil(t.x1 * 2); x++) if (x >= 0 && x < cov.length) cov[x]++;
          const valley = (a, b) => {
            let min = Infinity;
            for (let x = a; x <= b; x++) min = Math.min(min, cov[x] ?? 0);
            let best = null, run = null;
            for (let x = a; x <= b + 1; x++) {
              if (x <= b && (cov[x] ?? 0) === min) { if (run == null) run = x; }
              else if (run != null) { if (!best || x - run > best[1] - best[0]) best = [run, x]; run = null; }
            }
            return best ? { min, at: (best[0] + best[1]) / 4 } : null;
          };
          for (let i = 0; i < cols.length - 1; i++) {
            // first look between the two header labels, so a border never cuts through a header
            const e = cols[i].x1 < cols[i + 1].x ? valley(Math.ceil(cols[i].x1 * 2), Math.floor(cols[i + 1].x * 2)) : null;
            const w = valley(Math.ceil(cols[i].c * 2), Math.floor(cols[i + 1].c * 2));
            const v = e && (e.min <= Math.max(1, data.length * 0.05) || !w || w.min >= e.min) ? e : w;
            cols[i].hi = v ? v.at : (cols[i].c + cols[i + 1].c) / 2;
          }
          layout = cols;
          rows.push(cols.map(c => c.label));
          start = fd;
        }
      }
      if (!layout) { lines.forEach(l => rows.push([l.map(t => t.s).join(' ')])); return; }
      for (const l of lines.slice(start)) {
        const cells = layout.map(() => null);
        const colOf = cx => { const j = layout.findIndex(c => c.hi == null || cx < c.hi); return j < 0 ? layout.length - 1 : j; };
        const put = (j, s) => { cells[j] = cells[j] == null ? s : cells[j] + ' ' + s; };
        for (const t of l) {
          // a piece holding several words that crosses a column border ("30-05-2026 A"): place word by word
          const ws = t.s.split(/\s+/);
          if (ws.length > 1 && colOf(t.x + 0.5) !== colOf(t.x1 - 0.5)) {
            const per = (t.x1 - t.x) / t.s.length;
            let pos = 0;
            for (const w of ws) { const i0 = t.s.indexOf(w, pos); pos = i0 + w.length; put(colOf(t.x + per * (i0 + w.length / 2)), w); }
            continue;
          }
          put(colOf((t.x + t.x1) / 2), t.s);
        }
        rows.push(cells);
      }
    });
    return rows;
  }

  /* ---------- vendor ledger: spreadsheet ---------- */
  function parseVendorRows(rows, fileName, fix) {
    const res = { file: fileName || '', lines: [], warnings: [], statedClosing: null, title: '', period: '' };
    // fix = { h, col }: header row and columns chosen by the user
    let h = fix ? fix.h : -1, col = fix ? fix.col : null;
    for (let i = 0; i < Math.min(rows.length, 60) && h < 0; i++) {
      const c = {};
      (rows[i] || []).forEach((v, j) => {
        const s = String(v ?? '').trim().toLowerCase();
        if (!s) return;
        if (c.date == null && /^((txn|tran|trans|transaction|voucher|vch|posting|doc|document|invoice|inv|bill|entry|gl|accounting|value)\.? ?)?(date|dt\.?)$/.test(s)) c.date = j;
        else if (c.bal == null && /balance/.test(s)) c.bal = j;
        else if (c.side == null && /^(dr\.? ?\/ ?cr\.?|cr\.? ?\/ ?dr\.?|d\/c|debit ?\/ ?credit)( ind.*)?$/.test(s)) c.side = j;
        else if (c.tds == null && /^tds|tax deducted|withholding/.test(s)) c.tds = j;
        else if (c.dr == null && (/^debit|\(dr\.?\)|^dr\.?$|^dr\.? ?\(?(amount|amt|rs|inr|₹)|(amount|amt)\.? ?dr\.?$|^charged|debit amount|withdrawal/.test(s))) c.dr = j;
        else if (c.cr == null && (/^credit(?! ?(note|period|days|limit))|\(cr\.?\)|^cr\.?$|^cr\.? ?\(?(amount|amt|rs|inr|₹)|(amount|amt)\.? ?cr\.?$|^paid|^received|credit amount|deposit/.test(s))) c.cr = j;
        else if (c.amt == null && /^amount|^amt/.test(s)) c.amt = j;
        else if (c.vtype == null && /type/.test(s)) c.vtype = j;
        else if (c.vch == null && /vch|voucher|invoice|bill|ref|doc/.test(s) && !/date|\bdt\b/.test(s)) c.vch = j;
        else if (c.part == null && /particular|narration|description|account|details|remark/.test(s)) c.part = j;
      });
      if (c.date != null && ((c.dr != null && c.cr != null) || c.amt != null)) {
        // SAP-style customer statements: "Concept"/"Text" describes the entry better than an account code column,
        // and the invoice reference (vendor's bill no.) beats their internal document number, which stays as a fallback
        const low = (rows[i] || []).map(v => String(v ?? '').trim().toLowerCase());
        const pj = low.findIndex(s => /^(particulars?|narration|concept|description|details|text)$/.test(s));
        if (pj >= 0 && (c.part == null || /account/.test(low[c.part]))) c.part = pj;
        const ij = low.findIndex(s => /^(invoice|inv\.?|bill) ?(ref(erence)?|no\.?|number)$/.test(s));
        if (ij >= 0 && c.vch != null && ij !== c.vch && /^doc(ument)?\.? ?(no\.?|number)$/.test(low[c.vch])) { c.vch2 = c.vch; c.vch = ij; }
        // our own books: the vendor's bill number stands in its own column next to our voucher number
        const sj = low.findIndex((s, j) => j !== c.vch && j !== c.vch2 && !/date|type|amount|amt|value/.test(s) && /(supplier|vendor|party).*(inv|bill|ref)|^(inv|invoice|bill|ref|reference)\b\.? ?(no|num|ref|$)/.test(s));
        if (sj >= 0) c.sref = sj;
        h = i; col = c;
      }
    }
    if (h < 0) { res.warnings.push('No header row with Date and Debit/Credit columns found.'); return finishVendor(res); }
    const g = (r, k) => (col[k] == null ? null : r[col[k]]);
    let lastDate = null, tallyClose = null, ended = false;
    const mapped = new Set(Object.values(col));
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      let part = String(g(r, 'part') ?? '').trim();
      // Tally's Excel puts "To" / "By" (or Dr / Cr) under Particulars and the account name in the next, untitled column
      if (/^(to|by|dr|cr)\.?$/i.test(part)) {
        const nm = [];
        for (let j = col.part + 1; j < r.length && !mapped.has(j); j++) if (typeof r[j] === 'string' && r[j].trim()) nm.push(r[j].trim());
        if (nm.length) part = nm.join(' ');
      }
      const vch = String(g(r, 'vch') ?? '').trim() || String(g(r, 'vch2') ?? '').trim();
      const vtype = String(g(r, 'vtype') ?? '').trim();
      let dr = parseAmount(g(r, 'dr')), cr = parseAmount(g(r, 'cr'));
      if (col.amt != null && dr == null && cr == null) { const a = parseAmount(g(r, 'amt')); if (a != null) { const sd = String(g(r, 'side') ?? '').trim().toLowerCase(), cs = /^(d|s|dr\.?|debit)$/.test(sd) ? 'dr' : /^(c|h|cr\.?|credit)$/.test(sd) ? 'cr' : drcr(g(r, 'amt')); const x = cs === 'cr' ? -a : a; if (x >= 0) dr = x; else cr = -x; } }
      const all = (part + ' ' + vtype + ' ' + r.map(x => String(x ?? '')).join(' ')).toLowerCase();
      if (/closing bal/.test(all)) {
        // sign convention of a closing row varies by exporter; only a closing that names its side is taken
        const side = r.some(x => /^(debit|dr\.?)$/i.test(String(x ?? '').trim())) ? 1 : r.some(x => /^(credit|cr\.?)$/i.test(String(x ?? '').trim())) ? -1 : 0;
        const nums = r.map(x => (x instanceof Date ? null : parseAmount(x))).filter(x => x != null);
        if (side && nums.length) res.statedClosing = r2(side * Math.abs(nums[nums.length - 1]));
        else if (!!dr !== !!cr) tallyClose = Math.abs(dr || cr);
        ended = true;
        continue;
      }
      const bal = parseAmount(g(r, 'bal'));
      const isOpen = /opening/.test(all);
      if (dr == null && cr == null && !(isOpen && bal != null)) {
        // narration / bill-wise detail printed under an entry
        const lastL = res.lines[res.lines.length - 1];
        if (lastL && !ended && parseDate(g(r, 'date')) == null) { const t = r.filter(x => typeof x === 'string' && x.trim()).join(' ').trim(); if (t) lastL.note = ((lastL.note || '') + ' ' + t).trim(); }
        continue;
      }
      if (/^(total|grand total|carried|brought)/i.test(part) || /^(total|grand total)$/i.test(String(r[0] ?? '').trim())) continue;
      const d = parseDate(g(r, 'date'));
      if (d == null && !isOpen && !part && !vch) continue;
      const date = d ?? lastDate;
      lastDate = date;
      if (isOpen && ended && (dr != null || cr != null) && carriesOn(res.lines, dr, cr)) { res.statedClosing = null; tallyClose = null; ended = false; continue; }
      // the vendor's own document number, and the text of the other columns (e.g. a credit note naming the invoice it cancels)
      const doc = col.vch2 != null ? String(g(r, 'vch2') ?? '').trim() : '';
      const used = new Set(Object.values(col));
      const xref = r.filter((x, j) => !used.has(j) && typeof x === 'string').join(' ');
      res.lines.push({ date, part: isOpen ? 'Opening Balance' : part, vtype, vch: vch === '—' || vch === '-' ? '' : vch, dr: dr || 0, cr: cr || 0, kind: isOpen ? 'opening' : '', bal, openOnlyBal: isOpen && dr == null && cr == null, doc, xref, sref: String(g(r, 'sref') ?? '').trim(), tds: Math.abs(parseAmount(g(r, 'tds')) || 0) });
    }
    // Running balance column: learn its sign (vendor's Dr = + or -) from consecutive rows,
    // then take an opening shown only as a balance, and the last balance as the stated closing.
    const L = res.lines;
    let k = 0;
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
    } else if (L.some(l => l.openOnlyBal)) res.warnings.push('Opening balance is shown only as a balance and its Dr/Cr side could not be worked out: enter it on the Vendor lines tab.');
    // a balancing "Closing Balance" row stands on the opposite side to the balance, so only its size is compared
    if (res.statedClosing == null && tallyClose != null) {
      const c = r2(L.reduce((a, l) => a + l.dr - l.cr, 0));
      res.statedClosing = c < 0 ? -tallyClose : tallyClose;
    }
    L.forEach(l => { delete l.bal; delete l.openOnlyBal; });
    return finishVendor(res);
  }

  /* ---------- vendor statement: list of invoices + list of payments received (no running balance) ----------
     A hand-kept vendor sheet: invoice table(s) and payment table(s), on one sheet (stacked or side by side),
     on separate sheets, or as one table with an invoice amount column and a payment received column.
     The vendor's closing is the balancing figure: opening + invoices - payments received. */
  const IP_DATE = /date|\bdt\b\.?|\bdated\b/;
  const IP_REF = /inv(oice)?\.? ?(no|num|#)|bill ?(no|num|#)|vch|voucher|ref|utr|cheque|chq|\bdoc|txn|transaction|instrument|\bno\.?$|number/;
  const IP_SERIAL = /^s\.? ?no\.?$|^sr\.? ?no\.?$|^sl\.? ?no\.?$|^#$/;
  const IP_PART = /particular|narration|description|remark|details|mode|bank|customer|party|item/;
  const IP_AMT = /amount|amt|value|total|receiv|paid|payment|receipt|rs\.?|inr|₹|tds/;
  const IP_SKIP = /taxable|basic|cgst|sgst|igst|utgst|\bgst\b|\btax\b|cess|qty|quantity|rate|price|freight|weight|discount|hsn|due|balance|outstanding|pending|short|excess/;
  const IP_STRONG = /grand|gross|invoice (value|amount|amt)|bill (value|amount|amt)|inv\.? ?(value|amount|amt)|incl|net (amount|payable|value)|total (amount|value|invoice)|^total$/;
  const IP_PAYW = /receiv|paid|payment|pymt|receipt|collection|deposit|utr|cheque|chq|neft|rtgs|imps|\bupi\b|bank/;
  const IP_INVW = /invoice|\binv\b|bill|sale|supply|dispatch|despatch/;
  const IP_TOTAL = /^(sub ?)?total\b|^grand total|^closing|^net (balance|outstanding|receivable|due|amount)|^balance\b|^bal\.?\b|^outstanding|^amount due|^due amount|^total outstanding/i;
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
      if (IP_REF.test(s) && !/amount|amt|value/.test(s)) return { j, k: 'ref', s };
      if (IP_PART.test(s) && !/amount|amt|value/.test(s)) return { j, k: 'part', s };
      if (IP_AMT.test(s)) return { j, k: 'amt', s };
      return { j, k: 'other', s };
    });
    const dates = cols.filter(c => c && c.k === 'date').length, amts = cols.filter(c => c && c.k === 'amt').length;
    if (!dates || !amts || cols.filter(Boolean).length < 2) return null;
    return { cols, low };
  }

  function ipSide(s, ctx) {
    if (/tds|tax deducted|194/.test(s)) return 'tds';
    if (IP_PAYW.test(s)) return 'pay';
    if (IP_INVW.test(s)) return 'inv';
    if (ctx.pay && !ctx.inv) return 'pay';
    if (ctx.inv && !ctx.pay) return 'inv';
    return null;
  }

  // the column groups of one header row: runs of filled cells, split again at each further date column
  function ipSpecs(h, contextText, sheetName) {
    const groups = [];
    let cur = null;
    h.cols.forEach(c => {
      if (!c) { cur = null; return; }
      if (!cur || (c.k === 'date' && cur.some(x => x.k === 'date') && cur.some(x => x.k === 'amt'))) {
        const next = [];
        // "Inv No | Inv Date | Inv Amt | UTR | Pay Date | Pay Amt": the UTR belongs to the payment
        if (cur) while (cur.length && cur[cur.length - 1].k === 'ref' && /utr|chq|cheque|txn|transaction|instrument|neft|rtgs|receipt/.test(cur[cur.length - 1].s)) next.unshift(cur.pop());
        cur = next; groups.push(cur);
      }
      cur.push(c);
    });
    const ctxAll = (contextText + ' ' + sheetName).toLowerCase();
    const specs = [];
    groups.forEach((g, gi) => {
      const gText = g.map(c => c.s).join(' ');
      // context for an ambiguous "Amount" column: this group's own headers, then a title above it, then the sheet name
      const ctx = { pay: IP_PAYW.test(gText), inv: IP_INVW.test(gText) };
      if (!ctx.pay && !ctx.inv) { ctx.pay = IP_PAYW.test(ctxAll); ctx.inv = IP_INVW.test(ctxAll); }
      let amts = g.filter(c => c.k === 'amt').map(c => ({ c, side: ipSide(c.s, ctx) }));
      amts = amts.filter(a => !IP_SKIP.test(a.c.s) || IP_STRONG.test(a.c.s) && !/total (gst|tax)|tax total/.test(a.c.s) || a.side === 'tds');
      // several invoice-side columns (taxable, GST, total): keep the invoice total only
      const invs = amts.filter(a => a.side !== 'pay' && a.side !== 'tds');
      if (invs.length > 1) {
        const strong = invs.find(a => IP_STRONG.test(a.c.s)) || invs[invs.length - 1];
        amts = amts.filter(a => !invs.includes(a) || a === strong);
      }
      const pays = amts.filter(a => a.side === 'pay');
      if (pays.length > 1) { const keep = pays.find(a => /amount|amt|receiv|paid/.test(a.c.s)) || pays[0]; amts = amts.filter(a => a.side !== 'pay' || a === keep); }
      for (const a of amts) {
        const left = g.filter(c => c.k === 'date' && c.j < a.c.j);
        const date = (left.length ? left[left.length - 1] : g.find(c => c.k === 'date')) || h.cols.filter(c => c && c.k === 'date').sort((x, y) => Math.abs(x.j - a.c.j) - Math.abs(y.j - a.c.j))[0];
        const refs = g.filter(c => c.k === 'ref');
        const side = a.side || 'inv';
        const pref = side === 'inv' ? refs.find(c => /inv|bill|vch|voucher|doc|no/.test(c.s) && !/utr|chq|cheque|txn/.test(c.s)) : refs.find(c => /utr|chq|cheque|txn|transaction|instrument|ref/.test(c.s));
        specs.push({ amt: a.c.j, side, guessed: !a.side, date: date ? date.j : null, ref: (pref || refs[0] || {}).j, part: (g.find(c => c.k === 'part') || {}).j, cols: g.map(c => c.j), head: a.c.s, gi });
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
          res.tables.push({ sheet: sh.name, row: i + 1, cols: specs.map(s => s.side + ': ' + s.head) });
          above = [];
          continue;
        }
        // opening balance given as a line ("Opening Balance  1,25,000.00")
        if (/opening/i.test(rowText) && !res.lines.some(l => l.kind === 'opening')) {
          let a = null, side = 'inv';
          if (specs) for (const s of specs) { const v = parseAmount(r[s.amt]); if (v != null && v !== 0) { a = v; side = s.side === 'inv' ? 'inv' : 'pay'; break; } }
          if (a == null) { const j = cellsTxt.findIndex(t => /opening/i.test(t)); for (let k = j + 1; k < r.length && a == null; k++) { const v = parseAmount(r[k]); if (v != null && !(r[k] instanceof Date)) a = v; } if (a == null) { const m = rowText.match(/opening[^0-9-]*(-?[\d,]+(?:\.\d+)?)\s*(dr|cr)?/i); if (m) a = parseAmount(m[1]) * (m[2] && m[2].toLowerCase() === 'cr' ? -1 : 1); } else if (/\bcr\.?\b/i.test(rowText)) a = -Math.abs(a); }
          if (a != null && a !== 0) {
            const x = side === 'inv' ? a : -a;
            res.lines.push({ date: null, part: 'Opening Balance', vtype: '', vch: '', dr: x > 0 ? x : 0, cr: x < 0 ? -x : 0, kind: 'opening' });
            continue;
          }
        }
        // a text-only line (e.g. "Payments Received") titles the next table below it
        if (specs && !r.some(c => c instanceof Date || typeof c === 'number' || parseAmount(c) != null)) { above.push(rowText); continue; }
        if (!specs) { above.push(rowText); if (!res.title && sh === sheets[0] && rowText.length > 3 && rowText.length < 90 && !/\d{4,}/.test(rowText)) res.title = rowText; continue; }
        const rowLabel = ipLabel(r, r.map((_, j) => j));
        if (IP_TOTAL.test(rowLabel) && !specs.some(s => s.date != null && parseDate(r[s.date]) != null)) {
          // a printed balance / outstanding line: keep it as the vendor's stated closing; plain totals are ignored
          if (/closing|balance|\bbal\b|outstanding|due|receivable/i.test(rowLabel)) {
            const nums = r.map(c => (c instanceof Date ? null : parseAmount(c))).filter(v => v != null && v !== 0);
            if (nums.length) res.statedClosing = r2(nums[nums.length - 1] * (/\bcr\.?\b/i.test(rowText) ? -1 : 1));
          }
          continue;
        }
        for (const s of specs) {
          const a = parseAmount(r[s.amt]);
          if (a == null || Math.abs(a) < 0.005) continue;
          if (IP_TOTAL.test(ipLabel(r, s.cols)) && (s.date == null || parseDate(r[s.date]) == null)) continue; // side-by-side table total
          const d = s.date == null ? null : parseDate(r[s.date]);
          const ref = s.ref == null ? '' : String(r[s.ref] ?? '').trim();
          const part = s.part == null ? '' : String(r[s.part] ?? '').trim();
          if (d == null && !ref && !part) continue; // stray figure (column total without a label)
          const key = sh.name + '|' + s.gi + '|' + s.amt;
          const date = d ?? lastDate[key] ?? null;
          if (d != null) lastDate[key] = d;
          const x = s.side === 'inv' ? a : -a;
          const vtype = s.side === 'inv' ? (a < 0 ? 'Credit Note' : 'Invoice') : s.side === 'tds' ? 'TDS' : 'Payment Received';
          res.lines.push({ date, part: part || (s.side === 'inv' ? 'Invoice' : s.side === 'tds' ? 'TDS' : 'Payment received'), vtype, vch: ref, dr: x > 0 ? r2(x) : 0, cr: x < 0 ? r2(-x) : 0, kind: '' });
        }
      }
    }
    if (guessed) res.warnings.push('Could not tell from the headings whether ' + guessed + ' amount column(s) were invoices or payments; read them as invoices. Check the Vendor lines tab.');
    res.lines.sort((a, b) => (a.kind === 'opening' ? -1 : 0) - (b.kind === 'opening' ? -1 : 0) || (a.date ?? 0) - (b.date ?? 0));
    finishVendor(res);
    // the vendor's own balance line may be printed either way round
    if (res.statedClosing != null && Math.abs(Math.abs(res.statedClosing) - Math.abs(res.computedClosing)) < 1 && Math.abs(res.statedClosing - res.computedClosing) >= 1) { res.statedClosing = -res.statedClosing; res.check = 'ok'; }
    return res;
  }

  // totals behind the balancing figure of an invoice + payment statement
  function invPayTotals(lines) {
    const t = { open: 0, inv: 0, pay: 0 };
    for (const l of lines) {
      if (l.kind === 'opening') t.open += l.v;
      else if (l.v > 0) t.inv += l.v;
      else t.pay -= l.v;
    }
    t.open = r2(t.open); t.inv = r2(t.inv); t.pay = r2(t.pay); t.closing = r2(t.open + t.inv - t.pay);
    return t;
  }

  /* ---------- our books in any layout: SAP line items, a Dr / Cr ledger (Tally, Busy, other ERP), or invoices + payments ---------- */
  // kind of an entry in our own ledger of the vendor; amt = Debit - Credit (invoice < 0, payment > 0)
  function classifyBooks(l, amt) {
    if (l.kind === 'opening') return 'opening';
    const vt = String(l.vtype || '').trim().toLowerCase();
    const t = (l.part + ' ' + (l.note || '')).toLowerCase();
    const tds = /\btds\b|tax deducted|\b194 ?[a-z]\b|withholding/;
    if (tds.test(vt)) return 'tds';
    if (/debit ?note|dr\.? ?note|\bdrnt\b|d\/note|purc\w* ?ret|return/.test(vt)) return amt > 0 ? 'dn' : 'jvcr';
    if (/credit ?note|cr\.? ?note|\bcrnt\b|c\/note/.test(vt)) return amt < 0 ? 'jvcr' : 'dn';
    if (/^purc|purchase|^(inv|bill|expense)|invoice|^(re|kr)$/.test(vt)) return amt < 0 ? 'invoice' : 'dn';
    if (/^sale/.test(vt)) return amt > 0 ? 'jvdr' : 'jvcr';
    if (/payment|\bpymt\b|\bpmt\b|receipt|\brcpt\b|bank|contra|cash/.test(vt) || PAY_TYPES.has(vt.toUpperCase())) return amt > 0 ? 'payment' : 'payrev';
    // journals, and ledgers without a voucher type: go by the text
    if (tds.test(t)) return 'tds';
    if (/debit ?note|purchase return/.test(t)) return amt > 0 ? 'dn' : 'jvcr';
    if (PAY_HINT.test(t) && !/bank charge/.test(t)) return amt > 0 ? 'payment' : 'payrev';
    if (amt < 0) return !vt || l.sref || /purchase|invoice|\bbill\b/.test(t) ? 'invoice' : 'jvcr';
    return 'jvdr';
  }
  // bill numbers named in a narration or in Tally's bill-wise details ("New Ref SP/12", "Inv No. 123")
  function billRefs(s) {
    const out = [], re = /(?:new ref|agst\.? ?ref|\binv(?:oice)?\b\.?|\bbill\b)[\s.:#\-]*(?:(?:no|num|number)\b)?[\s.:#\-]*([a-z0-9][a-z0-9\/\-]*)/gi;
    let m;
    while ((m = re.exec(String(s || '')))) if (/\d/.test(m[1]) && parseDate(m[1]) == null) out.push(m[1]);
    return out;
  }

  // a ledger as read by parseVendorPdf / parseVendorRows / parseVendorInvPay -> entries of our books
  function booksFromLedger(p, opt) {
    opt = opt || {};
    const out = { file: p.file, entries: [], warnings: p.warnings.slice(), account: '', format: opt.format || 'ledger' };
    // our invoice + payment lists are read with invoices as Dr: turn them round
    let sg = opt.format === 'invpay' ? -1 : 1;
    let right = 0, wrong = 0;
    for (const l of p.lines) {
      const t = ((l.vtype || '') + ' ' + (l.vtype ? '' : l.part)).toLowerCase(), v = sg * ((l.dr || 0) - (l.cr || 0));
      const s = /debit|credit|return|note|sale/.test(t) ? 0 : /purc|invoice|\bbill/.test(t) ? -1 : /payment|pymt|\bpaid\b/.test(t) ? 1 : 0;
      if (s && v && l.kind !== 'opening') { if (Math.sign(v) === s) right++; else wrong++; }
    }
    if (wrong > right && wrong >= 2) {
      if (opt.signed) { sg = -sg; out.flipped = true; out.warnings.push('Invoices carry a plus sign in this file, so they were read as payable to the vendor.'); }
      else if (!opt.swap) out.warnings.push('Purchases are on the Debit side and payments on the Credit side in this file. If it shows the account from the vendor\'s side, tick "Swap Dr / Cr" next to the file.');
    }
    if (opt.swap) sg = -sg;
    p.lines.forEach((l, i) => {
      const amt = r2(sg * ((l.dr || 0) - (l.cr || 0)));
      const kind = classifyBooks(l, amt);
      const vch = String(l.vch || '').trim(), text = (l.part + (l.note ? ' ' + l.note : '')).trim();
      const pay = kind === 'payment' || kind === 'payrev' || kind === 'opening';
      const named = pay ? [] : billRefs(text + ' ' + (l.xref || ''));
      const sref = String(l.sref || '').trim();
      const keys = [...new Set([sref, ...named, ...(sref || named.length ? [] : vch.split(/\s+/).filter(w => /\d/.test(w)))].filter(Boolean))];
      const e = {
        id: 'S' + (i + 1), src: 'sap', ledger: true, row: i + 1, account: '', name: '', docNo: vch, docType: l.vtype || '', docDate: l.date, postDate: l.date, date: l.date, sgl: '',
        amt, wht: r2(l.tds || 0), clearing: '', text, ref: kind === 'opening' ? 'Opening' : sref || named[0] || vch, assign: '', keys, kind
      };
      // a plain running voucher number of ours is no proof on its own: it ties to a vendor bill only if the amounts agree
      if (!sref && !named.length && /^\d+$/.test(vch)) e.weakRef = true;
      out.entries.push(e);
    });
    out.computedClosing = r2(out.entries.reduce((a, e) => a + e.amt, 0));
    if (p.statedClosing != null) out.statedClosing = r2(sg * p.statedClosing);
    out.check = out.statedClosing == null ? 'none' : Math.abs(out.computedClosing - out.statedClosing) < 1 ? 'ok' : 'diff';
    return out;
  }

  // name of the party whose ledger it is, from the lines printed above the table
  function booksParty(texts) {
    for (let i = 0; i < Math.min(texts.length, 25); i++) {
      const t = String(texts[i] || '').trim();
      let m;
      if ((m = t.match(/^(?:ledger|account|party|vendor|supplier)(?: name)?\s*[:\-]\s*(.{3,80})$/i))) return m[1].replace(/\s+from\s+\d.*$/i, '').trim();
      if (/^ledger( account)?$/i.test(t) && i) return String(texts[i - 1]).trim();
    }
    return '';
  }

  // src: { rows, pages, sheets }; opt: { mode: 'auto' | 'sap' | 'ledger' | 'invpay', swap, fix }
  function parseBooks(src, fileName, opt) {
    opt = opt || {};
    const mode = opt.mode || 'auto', rows = src.rows || [];
    const texts = src.pages && src.pages[0] ? groupRows(src.pages[0].items || []).map(r => r.map(t => t.s).join(' ')) : rows.slice(0, 25).map(r => (r || []).filter(x => typeof x === 'string' && x.trim()).join(' ').trim());
    const done = r => { r.party = booksParty(texts.filter(Boolean)); return r; };
    const asLedger = (p, r) => {
      const signed = !p.lines.some(l => l.cr) || !p.lines.some(l => l.dr) || r;
      return done(booksFromLedger(p, { swap: opt.swap, signed }));
    };
    const singleAmt = f => { // only one signed Amount column, no Debit / Credit columns
      if (f) return f.col.dr == null && f.col.cr == null && f.col.side == null;
      const hr = rows.slice(0, 60).find(r => { const c = (r || []).map(x => String(x ?? '').trim().toLowerCase()); return c.some(s => /date$/.test(s)) && c.some(s => /^(amount|amt|debit|dr\b)|\(dr/.test(s)); });
      return !!hr && !hr.some(x => /debit|credit|\bdr\b|\bcr\b/i.test(String(x ?? '')));
    };
    if (opt.fix) return asLedger(parseVendorRows(rows, fileName, opt.fix), singleAmt(opt.fix));
    const sap = mode === 'auto' || mode === 'sap' ? parseSapRows(rows, fileName) : null;
    if (sap) { sap.format = 'sap'; if (opt.swap) sap.entries.forEach(e => { e.amt = -e.amt; }); }
    if (mode === 'sap' || (sap && sap.entries.length && sap.sure)) return done(sap);
    const cand = [];
    if (mode !== 'invpay') {
      if (src.pages) { const p = parseVendorPdf(src.pages, fileName); if (p.lines.length) cand.push(asLedger(p, false)); }
      if (!cand.length || cand[0].entries.length < 2) { const p = parseVendorRows(rows, fileName); if (p.lines.length) cand.push(asLedger(p, singleAmt())); }
    }
    cand.sort((a, b) => b.entries.length - a.entries.length);
    let best = cand[0];
    if (mode === 'invpay' || mode === 'auto') {
      const ip = parseVendorInvPay(src.sheets || [{ name: '', rows }], fileName);
      if (ip.lines.length && (mode === 'invpay' || (!ip.ledgerLike && (!best || ip.lines.length > best.entries.length)))) best = done(booksFromLedger(ip, { swap: opt.swap, format: 'invpay' }));
    }
    if (sap && sap.entries.length && (!best || sap.entries.length > best.entries.length)) best = done(sap);
    return best || done({ file: fileName || '', entries: [], account: '', format: mode === 'auto' ? 'ledger' : mode, warnings: ['The columns could not be recognised.'], check: 'none' });
  }

  /* ---------- matching ---------- */
  const NATURE = { invoice: 'inv', dn: 'pay', payment: 'pay', payrev: 'inv', jvdr: 'pay', jvcr: 'inv', tds: 'tds', opening: 'open' };
  const VNATURE = { invoice: 'inv', refund: 'inv', dn: 'inv', payment: 'pay', cn: 'pay', ourSale: 'pay', tds: 'tds', opening: 'open' };
  const VCAT = { invoice: 'V_INV', refund: 'V_REFUND', dn: 'V_DN', payment: 'V_PAY', cn: 'V_CN', ourSale: 'V_OURSALE', tds: 'TDS' };
  const SCAT = { invoice: 'S_INV', payment: 'S_PAY', dn: 'S_DN', payrev: 'S_PAYREV', jvdr: 'S_JVDR', jvcr: 'S_JVCR', tds: 'TDS' };

  // Several "our books" exports (e.g. vendor + customer account of the same party) become one list
  function mergeSap(list) {
    // Ledgers of our books for successive years: the later one's opening already carries the earlier one
    const late = [];
    const span = s => { const d = s.entries.filter(e => e.kind !== 'opening' && e.date != null).map(e => e.date), o = s.entries.filter(e => e.kind === 'opening'); return { s, from: d.length ? Math.min(...d) : null, to: d.length ? Math.max(...d) : null, open: o.length ? r2(sumA(o)) : null, close: r2(sumA(s.entries)) }; };
    const sp = list.filter(s => s.format === 'ledger').map(span);
    for (const a of sp) {
      const next = sp.filter(b => b !== a && a.to != null && b.from != null && a.to < b.from && (b.open != null || Math.abs(a.close) < 1)).sort((x, y) => x.from - y.from)[0];
      if (next) late.push({ s: a.s, w: a.s.file + ' is an earlier year of our ledger: left out, as ' + next.s.file + ' carries it forward in its opening balance ' + inr(next.open || 0) + '.' + (Math.abs(a.close - (next.open || 0)) >= 1 ? ' Note: the earlier ledger closes at ' + inr(a.close) + ', which differs from that opening.' : '') });
    }
    list = list.filter(s => !late.some(x => x.s === s));
    const out = { file: list.map(s => s.file).join(', '), entries: [], warnings: [], account: list.map(s => s.account).filter(Boolean).join(', ') };
    out.warnings.push(...late.map(x => x.w));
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
    // SAP clearing entries have no vendor counterpart and are left out of the reco: nil lines, and documents
    // (e.g. advance clearing: special G/L A -> normal) whose lines cancel out, as a whole or in +X / -X pairs
    const clearing = new Set();
    {
      const byDoc = new Map();
      for (const e of S0) {
        if (e.kind === 'opening') continue;
        if (Math.abs(e.amt) < 0.005) { clearing.add(e); continue; }
        if (!e.docNo || e.ledger) continue; // Tally numbers each voucher type separately: same number is not same document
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
    // Statements of the same ledger for different years (e.g. FY 2025-26 and FY 2026-27): the latest one's
    // opening balance already carries the earlier years forward, so an earlier statement that ends before a
    // later one starts is left out and only the latest statement's opening is used.
    const spanOf = vr => {
      const pp = vr.period ? String(vr.period).split(/\s+to\s+/i) : [];
      const ps = pp.length === 2 ? parseDate(pp[0]) : null, pe = pp.length === 2 ? parseDate(pp[1]) : null;
      const op = vr.lines.find(l => l.kind === 'opening');
      const ds = vr.lines.filter(l => l.kind !== 'opening' && l.date != null).map(l => l.date);
      const first = ds.length ? Math.min(...ds) : null, last = ds.length ? Math.max(...ds) : null;
      const start = ps != null && (first == null || ps <= first) ? ps : op && op.date != null && (first == null || op.date <= first) ? op.date : first;
      const end = pe != null && (last == null || pe >= last) ? pe : last;
      const closing = r2(vr.lines.reduce((a, l) => a + (l.v ?? ((l.dr || 0) - (l.cr || 0))), 0));
      return { vr, start, end, opening: op ? r2(op.v ?? ((op.dr || 0) - (op.cr || 0))) : null, openDay: op ? start : null, closing };
    };
    const spans = venList.map(spanOf);
    const superseded = [];
    for (const a of spans) {
      if (a.end == null) continue;
      // the latest later statement that carries this one forward
      const later = spans.filter(b => b !== a && b.start != null && a.end < b.start && (b.opening != null || Math.abs(a.closing) < 1));
      if (!later.length) continue;
      const next = later.reduce((x, b) => (b.start < x.start ? b : x));
      superseded.push({ file: a.vr.file, period: a.vr.period || '', closing: a.closing, next: next.vr.file, nextOpening: next.opening || 0 });
    }
    const venUsed = venList.filter(vr => !superseded.some(x => x.file === vr.file));
    excluded.superseded = superseded;
    // the vendor's opening is as at the start of its statement: our entries before that day make up our opening
    // (a later statement printed without an opening, after one that closed at nil, opens at nil)
    spans.forEach(sp => { if (sp.openDay == null && superseded.some(x => x.next === sp.vr.file)) sp.openDay = sp.start; });
    const openDay = spans.filter(sp => venUsed.includes(sp.vr) && sp.openDay != null).reduce((mx, sp) => (mx == null || sp.openDay > mx ? sp.openDay : mx), null);
    const V = [];
    venUsed.forEach(vr => vr.lines.forEach(l => {
      if (asOn != null && l.kind !== 'opening' && l.date != null && l.date > asOn) { excluded.ven++; return; }
      V.push({ ...l, m: null });
    }));
    const matches = [];
    const addMatch = (ss, vv, how) => {
      const id = 'M' + (matches.length + 1);
      const res = r2(ss.reduce((a, e) => a + e.amt, 0) + vv.reduce((a, l) => a + l.v, 0));
      const wht = r2(ss.reduce((a, e) => a + e.wht, 0));
      let type;
      if (how === 'opening') type = 'opening';
      else if (Math.abs(res) <= tol) type = Math.abs(res) < 0.005 ? 'exact' : 'round';
      else if (wht > 0 && Math.abs(res - wht) <= tol) type = 'tds';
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
    const fits = (res, wht) => Math.abs(res) <= tol ? (Math.abs(res) < 0.005 ? 0 : 1) : (wht > 0 && Math.abs(res - wht) <= tol ? 2 : -1);
    // difference equal to a standard TDS rate on the vendor's gross figure (194Q 0.1%, 194C 1%/2%, 194J 2%/10% ...)
    const TDS_RATES = [0.001, 0.01, 0.02, 0.05, 0.1];
    const rateFit = (res, gross) => Math.abs(res) >= 1 && TDS_RATES.some(p => Math.abs(Math.abs(res) - p * Math.abs(gross)) <= 1.01);
    // difference = GST on one side only (base value vs value incl. GST): |res| = rate x the smaller figure
    const GST_RATES = [0.05, 0.12, 0.18, 0.28];
    const gstRate = (res, a, b) => { if (Math.abs(res) < 1) return 0; const sm = Math.min(Math.abs(a), Math.abs(b)); return GST_RATES.find(p => Math.abs(Math.abs(res) - p * sm) <= 1.01) || 0; };
    // TCS u/s 206C charged by the vendor on top of the invoice (0.1%, earlier 0.075%) and not booked by us
    const tcsHintAll = V.some(l => /\btcs\b|206\s*c/i.test(l.part + ' ' + l.vtype + ' ' + l.vch));
    const tcsFit = (e, l) => {
      const res = e.amt + l.v;
      if (e.wht > 0 || res < 1 || l.v <= 0 || NATURE[e.kind] !== 'inv') return false;
      if (![0.001, 0.00075].some(p => Math.abs(res - p * Math.abs(e.amt)) <= 1.01)) return false;
      return tcsHintAll || /\btcs\b|206\s*c/i.test(l.part + ' ' + l.vtype);
    };
    const anyFit = (e, l) => { const res = e.amt + l.v; return fits(res, e.wht) >= 0 || tcsFit(e, l) || rateFit(res, l.v) || gstRate(res, e.amt, l.v) > 0; };
    const setType = (m) => {
      if (m.type !== 'amtdiff' || m.s.length !== 1 || m.v.length !== 1) return m;
      const e = m.s[0], l = m.v[0];
      if (tcsFit(e, l)) m.type = 'tcs';
      else if (gstRate(m.res, e.amt, l.v)) { m.type = 'gst'; m.gst = gstRate(m.res, e.amt, l.v); }
      else if ((rateFit(m.res, l.v) || baseRateFit(m.res, e.amt, l.v)) && NATURE[e.kind] === VNATURE[l.kind] && m.res > 0) m.type = 'tds';
      return m;
    };
    // TDS worked out on our gross figure, or on the value before GST (194Q 0.1%, 194C/194J 1%/2%/10% on the taxable value)
    const baseRateFit = (res, a, b) => Math.abs(res) >= 1 && [a, b].some(x => [1, 1.05, 1.12, 1.18, 1.28].some(g => TDS_RATES.some(p => Math.abs(Math.abs(res) - p * Math.abs(x) / g) <= 1.01)));

    // 0. opening balances
    const so = S.filter(e => e.kind === 'opening' || (openDay != null && (e.docDate ?? e.postDate ?? e.date) != null && (e.docDate ?? e.postDate ?? e.date) < openDay));
    const vo = V.filter(l => l.kind === 'opening');
    excluded.intoOpening = so.filter(e => e.kind !== 'opening').length;
    if (so.length || vo.length) addMatch(so, vo, 'opening');

    // 0b. transfers between two of our own accounts (vendor <-> customer of the same party) cancel out
    if (new Set(S.map(e => e.file)).size > 1) {
      for (const a of free(S)) {
        if (a.kind === 'opening' || a.m) continue;
        const b = free(S).find(x => x !== a && x.file !== a.file && x.kind !== 'opening' && !(a.ledger && (a.kind === 'invoice' || x.kind === 'invoice')) && Math.abs(x.amt + a.amt) <= 0.005 && Math.abs((x.postDate ?? x.date) - (a.postDate ?? a.date)) <= 3);
        if (b) addMatch([a, b], [], 'internal');
      }
    }

    // 1. reference (invoice / note numbers)
    const vByKey = new Map();
    for (const l of free(V)) {
      if (l.kind === 'payment' || l.kind === 'tds') continue;
      for (const k of [refKey(l.vch), refKey(l.part)]) if (k) { if (!vByKey.has(k)) vByKey.set(k, []); vByKey.get(k).push(l); }
    }
    const refCand = [];
    for (const e of free(S)) {
      if (e.kind === 'payment') continue;
      const keys = [...new Set([e.ref, e.assign, ...(e.keys || [])].map(refKey).filter(Boolean))];
      for (const k of keys) for (const l of vByKey.get(k) || []) {
        if (Math.sign(l.v) === Math.sign(e.amt)) continue;
        const res = e.amt + l.v, f = fits(res, e.wht);
        // a reference hit with a wildly different amount is more likely a reused number: require amounts within 50%
        if (f < 0 && (e.weakRef || Math.abs(res) > 0.5 * Math.abs(e.amt))) continue;
        refCand.push([(f >= 0 ? f : 10 + Math.abs(res) / 1e6) * 1000 + dd(e, l), e, l]);
      }
    }
    // best pairs first, so an entry with the same reference but another amount does not take the vendor's line
    refCand.sort((a, b) => a[0] - b[0]);
    for (const [, e, l] of refCand) if (!e.m && !l.m) addMatch([e], [l], 'reference');

    // 1b. same serial number once prefixes / financial year are dropped ("26-27/UP/072" = "UP072"), if the amounts agree
    {
      const cand = [];
      for (const e of free(S)) {
        if (e.kind === 'payment' || e.kind === 'opening') continue;
        const ts = new Set([e.ref, e.assign, ...(e.keys || [])].map(tailNum).filter(Boolean));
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
        const PAYN = k => k === 'payment' || k === 'payrev';
        const b = free(S).find(x => x !== a && !x.m && x.kind !== 'opening' && (x.file || '') === (a.file || '') && Math.abs(x.amt + a.amt) < 0.005 &&
          ((ka && refKey(x.ref) === ka && x.docType === a.docType && a.kind !== 'payment' && x.kind !== 'payment') || REV.test(a.text + ' ' + x.text) ||
            // a payment and its reversal posted the same day and cleared together
            (a.clearing && a.clearing === x.clearing && !/opening/i.test(a.clearing) && PAYN(a.kind) && PAYN(x.kind) && (a.postDate ?? a.date) === (x.postDate ?? x.date))));
        if (b) addMatch([a, b], [], 'reversal');
      }
      // the vendor's credit note names the invoice it cancels in another column (their document no. or bill no.)
      const names = (x, a) => [a.doc, a.vch].some(k => k && String(k).length >= 6 && (' ' + (x.xref || '') + ' ').toUpperCase().includes(String(k).toUpperCase()));
      for (const a of free(V)) {
        if (a.m || a.kind === 'opening') continue;
        const ka = refKey(a.vch);
        const b = free(V).find(x => x !== a && !x.m && x.kind !== 'opening' && Math.abs(x.v + a.v) < 0.005 &&
          ((ka && refKey(x.vch) === ka && a.kind !== 'payment' && x.kind !== 'payment') || REV.test(a.part + ' ' + a.vtype + ' ' + x.part + ' ' + x.vtype) ||
            (a.kind !== 'payment' && x.kind !== 'payment' && (names(x, a) || names(a, x)))) && Math.abs((a.date ?? 0) - (x.date ?? 0)) <= 120);
        if (b) addMatch([], [a, b], 'reversal');
      }
      // one vendor credit note cancelling two or three of their invoices, at least one of which it names
      for (const c of free(V)) {
        if (c.m || c.kind !== 'cn') continue;
        const named = free(V).filter(a => a.kind === 'invoice' && names(c, a));
        if (!named.length) continue;
        const pool = free(V).filter(a => a.kind === 'invoice' && (a.file || '') === (c.file || '') && a.v <= -c.v + 0.005 && Math.abs((a.date ?? 0) - (c.date ?? 0)) <= 120);
        let hit = null;
        for (const a of named) {
          for (const b of pool) if (!hit && b !== a && Math.abs(a.v + b.v + c.v) < 0.005) hit = [a, b];
          for (let i = 0; i < pool.length && !hit; i++) for (let j = i + 1; j < pool.length && !hit; j++) {
            const b = pool[i], d = pool[j];
            if (b !== a && d !== a && Math.abs(a.v + b.v + d.v + c.v) < 0.005) hit = [a, b, d];
          }
          if (hit) break;
        }
        if (hit) addMatch([], [c, ...hit], 'reversal');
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
          if (ls.length > 12) continue; // a number on every line (vendor code etc.) ties nothing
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

    // 2b. same-nature pair whose gap is a standard TDS rate on the vendor amount (e.g. debit note net of 194Q)
    {
      const rp = [];
      for (const e of free(S)) for (const l of free(V)) {
        if (e.kind === 'opening' || l.kind === 'opening' || l.kind === 'tds') continue;
        if (Math.sign(l.v) === Math.sign(e.amt) || NATURE[e.kind] !== VNATURE[l.kind]) continue;
        const d = dd(e, l);
        if (d > opt.windowDays) continue;
        const res = e.amt + l.v;
        const kind = tcsFit(e, l) ? 'tcs' : rateFit(res, l.v) ? 'tds' : gstRate(res, e.amt, l.v) ? 'gst' : null;
        if (kind) rp.push([kind === 'gst' ? 1 : 0, d, e, l, kind]);
      }
      rp.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      for (const [, , e, l, kind] of rp) if (!e.m && !l.m) {
        const m = addMatch([e], [l], kind + '-rate');
        m.type = kind;
        if (kind === 'gst') m.gst = gstRate(m.res, e.amt, l.v);
      }
    }

    // 3. grouped: one SAP document with several lines vs one vendor line, and vice versa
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
    tryGroupS(groupBy(free(S).filter(e => e.kind !== 'opening' && e.docNo), e => e.docNo + '|' + (e.ledger ? e.docType + '|' + e.date + '|' : '') + Math.sign(e.amt)));
    tryGroupS(groupBy(free(S).filter(e => e.kind === 'payment'), e => (e.postDate ?? e.date) + '|pay'));
    const vGroups = groupBy(free(V).filter(l => l.kind !== 'opening'), l => l.date + '|' + l.kind);
    for (const [, g] of vGroups) {
      const gv = g.filter(l => !l.m);
      if (gv.length < 2) continue;
      const sum = gv.reduce((a, l) => a + l.v, 0);
      let best = null, bd = 1e9;
      for (const e of free(S)) {
        if (e.kind === 'opening' || Math.sign(e.amt) === Math.sign(sum)) continue;
        if (fits(e.amt + sum, e.wht) < 0) continue;
        const d = dd(e, gv[0]);
        if (d <= opt.windowDays && d < bd) { bd = d; best = e; }
      }
      if (best) addMatch([best], gv, 'group');
    }

    // 4. small subset sums for payments (combined receipts / split payments)
    const subsetMatch = (targets, pool, tAmt, pAmt, tDate, pDate, make) => {
      for (const t of targets) {
        if (t.m) continue;
        const want = -tAmt(t);
        const cand = pool.filter(p => !p.m && Math.sign(pAmt(p)) === Math.sign(want) && Math.abs(pDate(p) - tDate(t)) <= opt.payWindow && Math.abs(pAmt(p)) <= Math.abs(want) + tol)
          .sort((a, b) => Math.abs(pDate(a) - tDate(t)) - Math.abs(pDate(b) - tDate(t))).slice(0, 14);
        let found = null;
        const rec = (start, k, acc, sum) => {
          if (found) return;
          if (acc.length >= 2 && Math.abs(sum - want) <= tol) { found = acc.slice(); return; }
          if (acc.length === k) return;
          for (let i = start; i < cand.length && !found; i++) { acc.push(cand[i]); rec(i + 1, k, acc, sum + pAmt(cand[i])); acc.pop(); }
        };
        for (let k = 2; k <= 4 && !found; k++) rec(0, k, [], 0);
        if (found) make(t, found);
      }
    };
    const dS = e => e.postDate ?? e.date ?? 0, dV = l => l.date ?? 0;
    subsetMatch(free(V).filter(l => l.kind === 'payment'), free(S).filter(e => e.kind === 'payment'), l => l.v, e => e.amt, dV, dS, (l, ss) => addMatch(ss, [l], 'combined'));
    subsetMatch(free(S).filter(e => e.kind === 'payment'), free(V).filter(l => l.kind === 'payment'), e => e.amt, l => l.v, dS, dV, (e, vv) => addMatch([e], vv, 'combined'));

    // 4b. same-nature amount that is unique on both sides: match whatever the date gap (late booking)
    {
      const fs2 = free(S).filter(e => e.kind !== 'opening'), fv2 = free(V).filter(l => l.kind !== 'opening' && l.kind !== 'tds');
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

    // 4b2. payments a few days apart whose amounts differ by up to 2% (TDS at invoice level, bank charges, short
    //      payment): one of ours (or several of ours on one day) against one vendor receipt, closest first
    {
      const near = (a, b) => Math.abs(a + b) <= 0.02 * Math.max(Math.abs(a), Math.abs(b));
      const units = [];
      const sp = free(S).filter(e => e.kind === 'payment'), vp = free(V).filter(l => l.kind === 'payment');
      for (const e of sp) units.push([e]);
      for (const [, g] of groupBy(sp, e => dS(e))) if (g.length >= 2 && g.length <= 6) units.push(g);
      const cand = [];
      for (const ss of units) {
        const sum = ss.reduce((a, e) => a + e.amt, 0), d0 = dS(ss[0]);
        for (const l of vp) {
          if (Math.sign(l.v) === Math.sign(sum) || !near(sum, l.v)) continue;
          const d = Math.abs(dV(l) - d0);
          if (d > opt.payWindow) continue;
          cand.push([ss.length > 1 ? 1 : 0, Math.abs(sum + l.v) / Math.abs(l.v), d, ss, l]);
        }
      }
      cand.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
      for (const [, , , ss, l] of cand) if (!l.m && ss.every(e => !e.m)) addMatch(ss, [l], 'amount-near');
    }

    // 4c. an unmatched line that exactly explains the opening difference (e.g. vendor shows nil opening
    //     because our opening payable was already settled by a payment they recorded earlier)
    {
      const om = matches.find(m => m.how === 'opening');
      if (om && Math.abs(om.res) > tol) {
        const hitS = free(S).find(e => Math.abs(om.res + e.amt) <= tol);
        const hitV = !hitS && free(V).find(l => Math.abs(om.res + l.v) <= tol);
        if (hitS) { hitS.m = om; om.s.push(hitS); om.res = r2(om.res + hitS.amt); om.offset = hitS; }
        else if (hitV) { hitV.m = om; om.v.push(hitV); om.res = r2(om.res + hitV.v); om.offset = hitV; }
      }
    }

    // 4d. an amount difference fully explained by one unmatched vendor credit/debit note of the same size
    for (const m of matches.filter(m => m.type === 'amtdiff')) {
      const gap = m.res - (m.wht > 0 && m.res > m.wht ? m.wht : 0);
      const note = free(V).find(l => (l.kind === 'cn' || l.kind === 'dn') && Math.abs(gap + l.v) <= tol && dd(m.s[0], l) <= opt.windowDays);
      if (!note) continue;
      note.m = m; m.v.push(note); m.note = note;
      m.res = r2(m.res + note.v);
      m.type = Math.abs(m.res) <= tol ? (Math.abs(m.res) < 0.005 ? 'exact' : 'round') : (m.wht > 0 && Math.abs(m.res - m.wht) <= tol ? 'tds' : 'amtdiff');
    }
    // 4e. a remaining amount difference that is exactly TCS, GST or a TDS rate is named as such
    matches.filter(m => m.type === 'amtdiff').forEach(setType);

    // 4f. TDS we took off an invoice, while the vendor's receipt for it shows the gross amount: the invoice gap
    //     and the payment gap cancel, so neither is a reconciling item
    {
      const dI = m => Math.min(...m.s.map(e => e.date ?? dS(e)));
      const invM = matches.filter(m => (m.type === 'tds' || m.type === 'amtdiff') && m.res > 0 && m.s.length && m.s.every(e => NATURE[e.kind] === 'inv'));
      const payM = matches.filter(m => m.type === 'amtdiff' && m.res < 0 && m.s.length && m.s.every(e => e.kind === 'payment'));
      const search = (p, cand, maxK, tl) => {
        let found = null;
        const rec = (start, acc, sum) => {
          if (found) return;
          if (acc.length && Math.abs(sum + p.res) <= tl) { found = acc.slice(); return; }
          if (acc.length === maxK) return;
          for (let i = start; i < cand.length && !found; i++) { acc.push(cand[i]); rec(i + 1, acc, sum + cand[i].res); acc.pop(); }
        };
        rec(0, [], 0);
        return found;
      };
      // first the invoices our books show as cleared by that payment, then (strictly) any nearby invoice gaps
      const pass = (clearedOnly) => {
        for (const p of payM) {
          if (p.netWith) continue;
          const pd = Math.min(...p.s.map(dS));
          const ids = new Set(p.s.flatMap(e => [e.docNo, e.clearing]).filter(Boolean));
          const cand = invM.filter(m => !m.netWith && m.res <= -p.res + tol && pd - dI(m) >= -60 && pd - dI(m) <= 150 && (!clearedOnly || m.s.some(e => ids.has(e.clearing))))
            .sort((a, b) => Math.abs(pd - dI(a)) - Math.abs(pd - dI(b))).slice(0, 12);
          const found = clearedOnly ? search(p, cand, 6, tol) : search(p, cand, 3, 0.01);
          if (found) net(p, found);
        }
      };
      const net = (p, found) => {
        p.type = 'netted'; p.netWith = found; p.leftover = r2(p.res + found.reduce((a, m) => a + m.res, 0));
        found.forEach(m => { m.type = 'netted'; m.netWith = [p]; });
      };
      pass(true); pass(false);
    }

    // 5. vendor TDS credits: tie each to a TDS residual of the same amount (remark only; totals unaffected)
    const tdsPairs = matches.filter(m => m.type === 'tds');
    for (const l of V.filter(l => !l.m && l.kind === 'tds')) {
      const amt = -l.v;
      let best = null, bd = 1e9;
      for (const m of tdsPairs) {
        if (m.tdsLink) continue;
        if (Math.abs(m.res - amt) > tol) continue;
        const d = Math.min(...m.s.map(e => dd(e, l)));
        if (d < bd) { bd = d; best = m; }
      }
      if (best) { best.tdsLink = l; l.tdsOf = best; }
    }

    /* ---------- reconciling items ---------- */
    const items = [];
    const push = (cat, e, extra) => items.push(Object.assign({ cat, effect: r2(e) }, extra));
    for (const m of matches) {
      if (m.type === 'opening') { if (Math.abs(m.res) > 0.005) push('OPEN', -m.res, { date: null, ref: 'Opening', text: 'Opening balance as per our books vs Vendor' }); continue; }
      if (m.type === 'netted') { if (Math.abs(m.leftover || 0) > 0.005) push('ROUND', -m.leftover, { date: m.s[0].date, ref: m.s[0].ref, link: m }); continue; }
      if (m.type === 'tds') push('TDS', -m.res, { date: m.s[0].date, ref: m.s[0].ref, text: m.s[0].text, link: m });
      else if (m.type === 'round') push('ROUND', -m.res, { date: m.s[0].date, ref: m.s[0].ref || m.v[0].vch, link: m });
      else if (m.type === 'tcs') push('TCS', -m.res, { date: m.v[0].date ?? m.s[0].date, ref: m.v[0].vch || m.s[0].ref, link: m });
      else if (m.type === 'gst') push('GST', -m.res, { date: m.v[0].date ?? m.s[0].date, ref: m.v[0].vch || m.s[0].ref, text: 'GST @' + Math.round(m.gst * 100) + '% - ours ' + inr(-sumA(m.s)) + ' vs Vendor ' + inr(sumV(m.v)), link: m });
      else if (m.type === 'amtdiff') {
        // part of the gap is TDS we deducted; the rest is a genuine amount difference
        const t = m.wht > 0 && Math.sign(m.res) === 1 && m.res > m.wht ? m.wht : 0;
        if (t) push('TDS', -t, { date: m.s[0].date, ref: m.s[0].ref, link: m });
        push('AMT', -(m.res - t), { date: m.v[0].date ?? m.s[0].date, ref: m.v[0].vch || m.s[0].ref, text: 'ours ' + inr(-sumA(m.s) + t) + ' gross vs Vendor ' + inr(sumV(m.v)), link: m });
      }
    }
    // the last date the vendor's statement covers (its printed period end, else its last entry)
    let venEnd = null;
    venUsed.forEach(vr => {
      const pe = vr.period ? parseDate(String(vr.period).split(/\s+to\s+/i)[1] || '') : null;
      const last = vr.lines.reduce((mx, l) => (l.kind !== 'opening' && l.date != null && (mx == null || l.date > mx) ? l.date : mx), null);
      const end = pe != null && (last == null || pe >= last) ? pe : last;
      if (end != null && (venEnd == null || end > venEnd)) venEnd = end;
    });
    // duplicates: the same reference and amount booked twice on one side, one copy left unmatched
    const dk = s => { const k = String(s ?? '').toUpperCase().replace(/[^A-Z0-9]/g, ''); return k.length >= 2 && /\d/.test(k) ? k : ''; };
    for (const e of S) if (!e.m && e.kind !== 'opening' && e.kind !== 'payment') {
      const k = dk(e.ref);
      const o = k && S.find(x => x !== e && x.kind === e.kind && dk(x.ref) === k && Math.abs(x.amt - e.amt) < 0.005);
      if (o) e.dupOf = o;
    }
    for (const l of V) if (!l.m && l.kind !== 'opening' && l.kind !== 'payment' && l.kind !== 'tds') {
      const k = dk(l.vch);
      const o = k && V.find(x => x !== l && x.kind === l.kind && dk(x.vch) === k && Math.abs(x.v - l.v) < 0.005);
      if (o) l.dupOf = o;
    }
    const AFTER = { payment: 'S_PAY_AFTER', invoice: 'S_INV_AFTER', dn: 'S_DN_AFTER' };
    for (const e of S) if (!e.m) {
      let cat = SCAT[e.kind] || (e.amt < 0 ? 'S_INV' : 'S_DN');
      const d = e.postDate ?? e.date;
      if (e.dupOf) cat = 'S_DUP';
      else if (venEnd != null && d != null && d > venEnd && e.kind !== 'opening' && e.kind !== 'tds') { cat = AFTER[e.kind] || 'S_OTHER_AFTER'; e.after = true; }
      push(cat, -e.amt, { date: e.date, ref: e.ref, text: e.text, docNo: e.docNo, line: e });
    }
    for (const l of V) if (!l.m) push(l.dupOf ? 'V_DUP' : VCAT[l.kind] || (l.v > 0 ? 'V_INV' : 'V_CN'), -l.v, { date: l.date, ref: l.vch, text: l.part, line: l });
    // ageing of each reconciling item against the reco date
    let refDay = asOn ?? venEnd;
    if (refDay == null) S.forEach(e => { const d = e.postDate ?? e.date; if (d != null && (refDay == null || d > refDay)) refDay = d; });
    items.forEach(it => { it.age = refDay != null && it.date != null ? Math.max(0, refDay - it.date) : null; });

    const ourBal = r2(S.reduce((a, e) => a + e.amt, 0));
    const vendorBal = r2(V.reduce((a, l) => a + l.v, 0));
    const ourBalVendorSense = r2(-ourBal);
    const totalEffect = r2(items.reduce((a, i) => a + i.effect, 0));
    const stats = {
      sapLines: S.length, venLines: V.length,
      sapMatched: S.filter(e => e.m && e.kind !== 'opening').length, venMatched: V.filter(l => l.m && l.kind !== 'opening').length,
      sapOpen: S.filter(e => !e.m).length, venOpen: V.filter(l => !l.m && !l.tdsOf).length,
      matches: matches.length, excluded
    };
    stats.dupS = S.filter(e => e.dupOf).length; stats.dupV = V.filter(l => l.dupOf).length;
    stats.after = S.filter(e => e.after).length;
    stats.reversals = matches.filter(m => m.how === 'reversal').length;
    return { S, V, matches, items, vendorBal, ourBal, ourBalVendorSense, totalEffect, unexplained: r2(vendorBal + totalEffect - ourBalVendorSense), stats, opt, venEnd, refDay };
  }
  function sumA(a) { return a.reduce((x, e) => x + e.amt, 0); }
  function sumV(a) { return a.reduce((x, l) => x + l.v, 0); }

  /* ---------- labels & remarks ---------- */
  const CATS = {
    OPEN: 'Opening balance difference',
    S_INV: 'Invoice booked by us but not recorded by Vendor',
    S_PAY: 'Payment made by us but not recorded by Vendor',
    S_DN: 'Debit Note raised by us but not credited by Vendor',
    S_PAYREV: 'Payment reversal in our books not in Vendor ledger',
    S_JVDR: 'Debit entry (JV) in our books not in Vendor ledger',
    S_JVCR: 'Credit entry (JV) in our books not in Vendor ledger',
    S_PAY_AFTER: 'Payment made by us after the date of Vendor statement',
    S_INV_AFTER: 'Invoice booked by us after the date of Vendor statement',
    S_DN_AFTER: 'Debit Note raised by us after the date of Vendor statement',
    S_OTHER_AFTER: 'Entry in our books after the date of Vendor statement',
    S_DUP: 'Possible duplicate booking in our books (same reference and amount)',
    V_DUP: 'Possible duplicate entry in Vendor ledger (same reference and amount)',
    V_INV: 'Invoice raised by Vendor but not booked by us',
    V_DN: 'Debit Note raised by Vendor but not booked by us',
    V_REFUND: 'Payment / refund by Vendor not recorded by us',
    V_PAY: 'Payment recorded by Vendor but not in our books',
    V_CN: 'Credit Note issued by Vendor but not recorded by us',
    V_OURSALE: 'Purchase by Vendor from us not in this ledger (check customer account)',
    TDS: 'TDS deducted by us but not credited by Vendor',
    TCS: 'TCS charged by Vendor but not booked by us',
    GST: 'GST difference (amount with GST on one side, without on the other)',
    ROUND: 'Rounding differences',
    AMT: 'Difference in amount'
  };
  // categories summed into one line on the statement
  const AGG = new Set(['TDS', 'TCS', 'ROUND', 'OPEN']);
  const HOW_TXT = { 'ref-number': 'invoice no. ', po: 'PO ', utr: 'UTR / ref ' };
  const howNote = m => (HOW_TXT[m.how] && m.token ? ' [' + HOW_TXT[m.how] + m.token + ']' : m.how === 'ref-number' ? ' [same invoice no.]' : '');

  function inr(n) {
    if (n == null || isNaN(n)) return '';
    const neg = n < 0; n = Math.abs(n);
    let [i, f] = n.toFixed(2).split('.');
    const last3 = i.slice(-3), rest = i.slice(0, -3);
    i = (rest ? rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' : '') + last3;
    return (neg ? '-' : '') + i + '.' + f;
  }

  function nettedNote(m, isPay) {
    const refs = m.netWith.map(o => o.s.map(e => (e.kind === 'payment' ? e.docNo : e.ref || e.docNo)).join('+') || (o.v[0] && o.v[0].vch) || '').filter(Boolean).join(', ');
    return isPay
      ? 'Vendor receipt ' + inr(sumV(m.v)) + ' vs our payment ' + inr(-sumA(m.s)) + ': includes TDS deducted by us on ' + refs + ' - nets off'
      : 'TDS deducted by us ' + inr(m.res) + ' on invoice; Vendor shows it in its receipt (' + refs + ') - nets off';
  }
  function sapRemark(e) {
    const m = e.m;
    if (!m) {
      if (e.dupOf) return 'Possible duplicate - same reference and amount as doc ' + (e.dupOf.docNo || '');
      if (e.after) return CATS[{ payment: 'S_PAY_AFTER', invoice: 'S_INV_AFTER', dn: 'S_DN_AFTER' }[e.kind] || 'S_OTHER_AFTER'];
      return CATS[SCAT[e.kind]] || 'Not in Vendor ledger';
    }
    if (m.type === 'opening') {
      if (m.offset === e) return 'Settles opening balance - Vendor shows opening net of this';
      if (e.kind !== 'opening') return 'Before vendor statement period - part of opening' + (Math.abs(m.res) > 0.005 ? ' (Opening Diff)' : ' (matching)');
      return Math.abs(m.res) > 0.005 ? 'Opening Diff' : m.offset ? 'Opening Diff - offset by ' + (m.offset.docNo || m.offset.vch || 'entry') : 'Opening matching';
    }
    if (m.how === 'internal') return 'Transfer between our accounts - nets off';
    if (m.how === 'reversal') { const o = m.s.find(x => x !== e); return 'Reversed - nets off with doc ' + (o ? o.docNo : ''); }
    const multi = (m.note ? ' (Vendor invoice less their note ' + (m.note.vch || '') + ' ' + inr(-m.note.v) + ')'
      : m.s.length > 1 ? ' (part of ' + m.s.length + ' lines vs 1 vendor entry)' : m.v.length > 1 ? ' (vendor shows ' + m.v.length + ' entries)' : '') + howNote(m);
    if (m.type === 'netted') return nettedNote(m, e.kind === 'payment');
    if (m.type === 'exact') return 'OK & Matching' + multi;
    if (m.type === 'round') return 'Matching - rounding diff ' + inr(m.res) + multi;
    if (m.type === 'tds') return 'TDS deducted by us ' + inr(Math.abs(m.res)) + (m.how === 'tds-rate' ? ' (difference = standard TDS rate)' : '') +(m.tdsLink ? ' - credited by Vendor' : ' - not credited by Vendor') + multi;
    if (m.type === 'tcs') return 'TCS ' + inr(m.res) + ' charged by Vendor - not booked by us' + multi;
    if (m.type === 'gst') return 'GST difference @' + Math.round(m.gst * 100) + '% - Vendor ' + inr(sumV(m.v)) + ' vs ours ' + inr(-sumA(m.s)) + multi;
    return 'Amount differs - Vendor ' + inr(sumV(m.v)) + ' vs ours ' + inr(-sumA(m.s)) + (m.wht ? ' + TDS ' + inr(m.wht) : '') + multi;
  }
  function venRemark(l) {
    if (l.tdsOf) return 'TDS credited by Vendor';
    const m = l.m;
    if (!m) {
      if (l.dupOf) return 'Possible duplicate - same voucher no. and amount entered twice by Vendor';
      return l.kind === 'tds' ? 'TDS credited by Vendor (set off in TDS line)' : CATS[VCAT[l.kind]] || 'Not in our books';
    }
    if (m.note === l) return 'Note adjusted against ' + (m.s[0].ref || 'invoice') + ' in our books';
    if (m.type === 'netted') return nettedNote(m, l.kind === 'payment');
    if (m.how === 'reversal') return 'Cancelled / reversed by Vendor - nets off';
    if (m.type === 'tcs') return 'Includes TCS ' + inr(m.res) + ' not booked by us' + howNote(m);
    if (m.type === 'gst') return 'GST difference @' + Math.round(m.gst * 100) + '% - ours ' + inr(-sumA(m.s)) + ' vs Vendor ' + inr(sumV(m.v)) + howNote(m);
    return m.type === 'opening' ? (m.offset === l ? 'Offsets opening difference' : 'Opening') : m.type === 'amtdiff' ? 'Amount differs - ours ' + inr(-sumA(m.s)) + ' vs Vendor ' + inr(sumV(m.v)) + howNote(m) : 'Matched' + (m.type === 'tds' ? ' (net of TDS)' : '') + (m.s.length > 1 ? ' (' + m.s.length + ' lines in our books)' : '') + howNote(m);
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
      if (k === 'TDS' && e > 0) label = 'TDS credited by Vendor in excess of TDS deducted by us';
      if (k === 'TCS' && e > 0) label = 'TCS booked by us but not charged by Vendor';
      (e > 0 ? add : less).push({ cat: k, label, ref: '', date: null, amount: Math.abs(e), effect: e });
    }
    const order = Object.keys(CATS);
    const srt = (a, b) => order.indexOf(a.cat) - order.indexOf(b.cat) || (a.date ?? 0) - (b.date ?? 0);
    add.sort(srt); less.sort(srt);
    return { add, less };
  }

  const api = { ocrItems, mergeSap, parseBooks, parseDate, parseAmount, fmtDay, dayNum, dayParts, inr, refKey, parseSapRows, parseVendorPdf, parseVendorRows, pdfTableRows, parseVendorInvPay, invPayTotals, tailNum, idTokens, reconcile, statement, sapRemark, venRemark, CATS, classifyVendor, finishVendor };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.RecoEngine = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
