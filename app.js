/* Customer Reco - UI, file reading and Excel export. Matching lives in engine.js. */
{
  const E = window.RecoEngine;
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const inr = E.inr, fd = E.fmtDay, r2 = n => Math.round(n * 100) / 100;
  if (window.pdfjsLib) pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
  // phone layout: label each table cell with its column header
  new MutationObserver(() => {
    for (const c of document.querySelectorAll('.stack td:not([data-l])')) {
      let i = 0, p = c;
      while ((p = p.previousElementSibling)) i += p.colSpan;
      c.dataset.l = c.closest('table').tHead?.rows[0]?.cells[i]?.textContent || '';
    }
  }).observe(document, { childList: true, subtree: true });

  // how a customer's line can be read (their books, our account)
  const KINDS = { invoice: 'Our invoice (their purchase)', payment: 'Payment to us', dn: 'Debit note / deduction', cn: 'Credit note to us', tds: 'TDS', refund: 'Paid by us', ourSale: 'Their sale to us', jump: 'Balance jump (no entry)', opening: 'Opening' };
  const st = { sap: [], ven: [], result: null, rem: {}, uid: 0, tab: 'stmt' };

  /* ---------- settings ---------- */
  const SKEY = 'creco.settings';
  function loadSettings() {
    let s = {};
    try { s = JSON.parse(localStorage.getItem(SKEY) || '{}'); } catch (e) { }
    $('cName').value = s.company || 'CP Milk & Food Products Pvt Ltd';
    $('tol').value = s.tol ?? 1;
    $('win').value = s.win ?? 45;
  }
  function saveSettings() {
    try { localStorage.setItem(SKEY, JSON.stringify({ company: $('cName').value, tol: +$('tol').value, win: +$('win').value })); } catch (e) { }
  }
  const busy = t => { $('busy').textContent = t || ''; };

  /* ---------- reading files ---------- */
  async function readSheets(file) {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    return wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true }) }));
  }
  async function readPdf(file) {
    const doc = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false }).promise;
    const pages = [];
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const vp = page.getViewport({ scale: 1 });
      const tc = await page.getTextContent();
      pages.push({
        items: tc.items.filter(i => i.str && i.str.trim()).map(i => {
          const [x, y] = vp.convertToViewportPoint(i.transform[4], i.transform[5]);
          return { s: i.str, x, y, w: i.width };
        })
      });
    }
    return pages;
  }
  const isPdf = f => /\.pdf$/i.test(f.name) || f.type === 'application/pdf';

  async function addSap(files) {
    for (const f of files) {
      busy('Reading ' + f.name + ' ...');
      try {
        const sheets = await readSheets(f);
        sheets.forEach(s => { s.n = E.parseSapRows(s.rows, f.name).entries.length; });
        const best = [...sheets].sort((a, b) => b.n - a.n)[0];
        if (!best || !best.n) { flash('No SAP line items found in ' + f.name + '. The sheet needs a header row with "Doc No" and "Debit" / "Credit" (or "Amount in Local Currency").'); continue; }
        const src = { name: f.name, sheets, on: new Set([best.name]) };
        parseSap(src);
        st.sap.push(src);
      } catch (e) { flash('Could not read ' + f.name + ': ' + e.message); }
    }
    busy(''); renderLists(); dirty();
  }
  function parseSap(src) {
    src.parsed = src.sheets.filter(s => src.on.has(s.name)).map(s => E.parseSapRows(s.rows, src.name + (src.sheets.filter(x => x.n).length > 1 ? ' [' + s.name + ']' : '')));
  }
  // date range of our books: gives the year to customer statements printed without one ("Nov 4")
  function sapRange() {
    let min = null, max = null;
    st.sap.forEach(s => s.parsed.forEach(p => p.entries.forEach(e => { const d = e.postDate ?? e.date; if (d == null) return; if (min == null || d < min) min = d; if (max == null || d > max) max = d; })));
    return min == null ? null : { min, max };
  }

  function tagLines(res) { res.lines.forEach(l => { if (!l.uid) l.uid = 'L' + (++st.uid); }); return res; }

  // one customer statement file -> source (PDF ledger, Excel ledger, or Excel of invoices + payments made)
  async function readVenFile(f) {
    if (isPdf(f)) {
      const pages = await readPdf(f);
      return { name: f.name, type: 'pdf', parsed: tagLines(E.parseVendorPdf(pages, f.name)) };
    }
    const sheets = await readSheets(f);
    const tries = sheets.map(s => ({ s, p: E.parseVendorRows(s.rows, f.name) })).sort((a, b) => b.p.lines.length - a.p.lines.length);
    const src = { name: f.name, type: 'sheet', sheets, sheet: tries[0].s.name };
    const ip = E.parseVendorInvPay(sheets, f.name);
    const ledgerN = tries[0].p.lines.length;
    src.mode = ip.lines.length && !ip.ledgerLike && (!ledgerN || ip.lines.length > ledgerN) ? 'invpay' : 'ledger';
    src.parsed = tagLines(src.mode === 'invpay' ? ip : tries[0].p);
    return src;
  }

  async function addVen(files) {
    for (const f of files) {
      busy('Reading ' + f.name + ' ...');
      try {
        const src = await readVenFile(f);
        st.ven.push(src);
        if (!$('vName').value && src.parsed.title) $('vName').value = cleanTitle(src.parsed.title);
      } catch (e) { flash('Could not read ' + f.name + ': ' + e.message); }
    }
    if (!$('vName').value) { const nm = st.sap.flatMap(s => s.parsed).flatMap(p => p.entries).map(e => e.name).find(Boolean); $('vName').value = nm || (st.ven[0] ? st.ven[0].name.replace(/\.[^.]+$/, '') : ''); }
    busy(''); renderLists(); dirty();
  }
  const cleanTitle = t => t.replace(/^(unit|m\/s\.?)\s*:?\s*/i, '').replace(/\s*-?\s*\(\s*\d{4}\s*-\s*\d{2,4}\s*\)\s*$/, '').replace(/\s+/g, ' ').trim();

  function manualSource() {
    let src = st.ven.find(v => v.type === 'manual');
    if (!src) {
      src = { name: 'Entered by hand', type: 'manual', parsed: { file: 'Entered by hand', lines: [], warnings: [], statedClosing: null, title: '' } };
      st.ven.push(src);
    }
    return src;
  }

  /* ---------- file lists ---------- */
  // customer's closing in their books (V = Dr - Cr): Cr = they owe us
  const cSideTxt = v => (v <= 0 ? 'Cr' : 'Dr');
  function renderLists() {
    $('sapList').innerHTML = st.sap.map((s, i) => {
      const usable = s.sheets.filter(x => x.n);
      const n = s.parsed.reduce((a, p) => a + p.entries.length, 0);
      const bal = s.parsed.reduce((a, p) => a + p.entries.reduce((b, e) => b + e.amt, 0), 0);
      const sheetsUi = usable.length > 1 ? usable.map(x => `<label><input type="checkbox" data-sap-sheet="${i}" value="${esc(x.name)}" ${s.on.has(x.name) ? 'checked' : ''}> ${esc(x.name)} (${x.n})</label>`).join('') : `<span>Sheet ${esc(usable[0]?.name)}</span>`;
      return `<li><span class="nm">${esc(s.name)}</span><button class="x" type="button" data-del-sap="${i}" aria-label="Remove ${esc(s.name)}">×</button>
        <span class="meta"><span class="ok">${n} lines</span><span>Balance ${inr(Math.abs(bal))} ${bal >= 0 ? 'Dr' : 'Cr'}</span>${sheetsUi}</span></li>`;
    }).join('');
    const rg = sapRange();
    $('venList').innerHTML = st.ven.map((v, i) => {
      const p = v.parsed;
      E.fillYears(p, rg);
      E.finishVendor(p);
      const n = p.lines.length;
      let chk;
      if (v.type === 'manual') chk = `<label>Customer closing <input type="number" step="0.01" data-man-close value="${p.statedClosing == null ? '' : Math.abs(p.statedClosing)}" style="width:9em"></label>
          <select data-man-side><option value="cr" ${p.statedClosing != null && p.statedClosing > 0 ? '' : 'selected'}>Cr (they owe us)</option><option value="dr" ${p.statedClosing != null && p.statedClosing > 0 ? 'selected' : ''}>Dr (advance)</option></select>`;
      else if (!n) chk = '<span class="bad">No lines read. Scanned? Enter them by hand.</span>';
      else if (p.format === 'invpay') {
        const t = E.invPayTotals(p.lines);
        chk = `<span class="ok">Balancing figure ${inr(Math.abs(t.closing))} ${t.closing >= 0 ? 'Cr' : 'Dr'}</span><span>= ${t.open ? 'opening ' + inr(t.open) + ' + ' : ''}invoices ${inr(t.inv)} − payments / deductions ${inr(t.pay)}</span>` +
          (p.check === 'diff' ? `<span class="bad">customer's sheet shows ${inr(Math.abs(p.statedClosing))}</span>` : p.check === 'ok' ? '<span class="ok">agrees with customer\'s balance</span>' : '');
      }
      else if (p.check === 'ok') chk = `<span class="ok">Closing ${inr(Math.abs(p.computedClosing))} ${cSideTxt(p.computedClosing)} agrees with statement</span>`;
      else if (p.check === 'diff') chk = `<span class="bad">Read ${inr(Math.abs(p.computedClosing))} ${cSideTxt(p.computedClosing)} vs statement ${inr(Math.abs(p.statedClosing))} ${cSideTxt(p.statedClosing)}: check Customer lines</span>`;
      else chk = `<span class="warn">Closing ${inr(Math.abs(p.computedClosing))} ${cSideTxt(p.computedClosing)} (no printed total to check)</span>`;
      const modeUi = v.type === 'sheet' ? `<select data-ven-mode="${i}" aria-label="Read as"><option value="ledger" ${v.mode !== 'invpay' ? 'selected' : ''}>Ledger (Dr / Cr)</option><option value="invpay" ${v.mode === 'invpay' ? 'selected' : ''}>Invoices &amp; payments made</option></select>` : '';
      const sheetUi = modeUi + (v.type === 'sheet' && v.mode !== 'invpay' && v.sheets.length > 1 ? `<select data-ven-sheet="${i}" aria-label="Sheet">${v.sheets.map(s => `<option ${s.name === v.sheet ? 'selected' : ''}>${esc(s.name)}</option>`).join('')}</select>` : '');
      return `<li><span class="nm">${esc(v.name)}</span><button class="x" type="button" data-del-ven="${i}" aria-label="Remove ${esc(v.name)}">×</button>
        <span class="meta"><span>${n} lines</span>${sheetUi}${chk}</span></li>`;
    }).join('');
    $('runBtn').disabled = !(st.sap.length && st.ven.length);
  }

  $('sapList').addEventListener('click', e => {
    const d = e.target.closest('[data-del-sap]');
    if (d) { st.sap.splice(+d.dataset.delSap, 1); renderLists(); dirty(); }
  });
  $('sapList').addEventListener('change', e => {
    const c = e.target.closest('[data-sap-sheet]');
    if (!c) return;
    const s = st.sap[+c.dataset.sapSheet];
    if (c.checked) s.on.add(c.value); else s.on.delete(c.value);
    if (!s.on.size) { s.on.add(c.value); c.checked = true; }
    parseSap(s); renderLists(); dirty();
  });
  $('venList').addEventListener('click', e => {
    const d = e.target.closest('[data-del-ven]');
    if (d) { st.ven.splice(+d.dataset.delVen, 1); renderLists(); dirty(); if (st.result) renderVen(); }
  });
  $('venList').addEventListener('change', e => {
    const md = e.target.closest('[data-ven-mode]');
    if (md) {
      const v = st.ven[+md.dataset.venMode];
      v.mode = md.value;
      v.parsed = tagLines(v.mode === 'invpay' ? E.parseVendorInvPay(v.sheets, v.name) : E.parseVendorRows(v.sheets.find(x => x.name === v.sheet).rows, v.name));
      renderLists(); dirty(); if (st.result) renderVen(); return;
    }
    const s = e.target.closest('[data-ven-sheet]');
    if (s) {
      const v = st.ven[+s.dataset.venSheet];
      v.sheet = s.value;
      v.parsed = tagLines(E.parseVendorRows(v.sheets.find(x => x.name === v.sheet).rows, v.name));
      renderLists(); dirty(); return;
    }
    if (e.target.matches('[data-man-close],[data-man-side]')) {
      const li = e.target.closest('li'), p = manualSource().parsed;
      const a = parseFloat(li.querySelector('[data-man-close]').value);
      p.statedClosing = isNaN(a) ? null : (li.querySelector('[data-man-side]').value === 'cr' ? -a : a);
      renderLists(); dirty();
    }
  });

  /* ---------- drag & drop ---------- */
  function dropzone(zone, input, handler) {
    input.addEventListener('change', () => { handler([...input.files]); input.value = ''; });
    zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('over'));
    zone.addEventListener('drop', e => { e.preventDefault(); zone.classList.remove('over'); handler([...e.dataTransfer.files]); });
  }
  dropzone($('sapDrop'), $('sapFile'), addSap);
  dropzone($('venDrop'), $('venFile'), addVen);

  /* ---------- run ---------- */
  function dirty() { if (st.result) $('runBtn').classList.add('dirty'); }
  /* ---------- memory: each customer's remarks, "read as" choices and open items, kept for the next reco ---------- */
  const MKEY = 'creco.mem.';
  function memKey() {
    const acct = st.sap.flatMap(s => s.parsed).map(p => p.account).find(Boolean);
    return MKEY + (acct ? 'acct:' + String(acct).split(',')[0].trim() : 'name:' + custName().toLowerCase());
  }
  function loadMem() { try { return JSON.parse(localStorage.getItem(memKey()) || '{}'); } catch (e) { return {}; } }
  function saveMem(m) { try { localStorage.setItem(memKey(), JSON.stringify(m)); } catch (e) { } }
  const stableS = e => 'S|' + e.docNo + '|' + e.amt;
  const stableV = l => 'V|' + (l.vch || '') + '|' + fd(l.date) + '|' + r2((l.dr || 0) - (l.cr || 0));
  const itemKey = x => x.cat + '|' + (x.ref || '') + '|' + x.amount;
  function memEdit(fn) { const m = loadMem(); fn(m); saveMem(m); }

  function run() {
    saveSettings();
    busy('Matching ...');
    const mem = loadMem();
    let carried = 0;
    const rg = sapRange();
    st.ven.forEach(v => E.fillYears(v.parsed, rg));
    st.ven.forEach(v => v.parsed.lines.forEach(l => { const k = mem.kind && mem.kind[stableV(l)]; if (k && !l.kindSet) { l.kindSet = k; carried++; } }));
    const sapRes = E.mergeSap(st.sap.flatMap(s => s.parsed));
    const vens = st.ven.map(v => E.finishVendor(v.parsed));
    let n = 0;
    vens.forEach(v => v.lines.forEach(l => { l.id = 'V' + (++n); }));
    const asOn = $('asOn').value ? E.parseDate($('asOn').value) : null;
    st.result = E.reconcile(sapRes, vens, { tol: Math.max(0, +$('tol').value || 0), windowDays: Math.max(1, +$('win').value || 45), asOn });
    st.sapRes = sapRes; st.vens = vens;
    const r = st.result;
    if (mem.rem) {
      r.S.forEach(e => { const t = mem.rem[stableS(e)]; if (t && !(sKey(e) in st.rem)) { st.rem[sKey(e)] = t; carried++; } });
      r.V.forEach(l => { const t = mem.rem[stableV(l)]; if (t && !(('V|' + l.uid) in st.rem)) { st.rem['V|' + l.uid] = t; carried++; } });
    }
    const s0 = E.statement(r), items = {}, today = r.refDay;
    st.since = {};
    let bf = 0;
    for (const x of s0.add.concat(s0.less)) {
      const k = itemKey(x), first = mem.items && mem.items[k] != null ? mem.items[k] : today;
      items[k] = first; st.since[k] = first;
      if (today != null && first < today) bf++;
    }
    st.memInfo = { last: mem.last || null, carried, bf };
    mem.items = items;
    mem.last = { asOn: today, customer: custName(), at: Date.now() };
    saveMem(mem);
    $('runBtn').classList.remove('dirty');
    busy('');
    $('empty').hidden = true; $('out').hidden = false;
    render();
    $('out').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
  }
  $('runBtn').addEventListener('click', run);
  ['vName', 'cName'].forEach(id => $(id).addEventListener('input', () => { if (st.result) renderStmt(); }));
  ['asOn', 'tol', 'win'].forEach(id => $(id).addEventListener('change', dirty));

  /* ---------- helpers on results ---------- */
  const custName = () => $('vName').value.trim() || 'Customer';
  const derivedNote = () => (st.vens && st.vens.some(v => v.format === 'invpay') ? ' (balancing figure: invoices less payments made)' : '');
  const companyName = () => $('cName').value.trim() || 'our books';
  function asOnDay() {
    if ($('asOn').value) return E.parseDate($('asOn').value);
    if (st.result.refDay != null) return st.result.refDay;
    const r = st.result; let mx = null;
    r.V.forEach(l => { if (l.date != null && (mx == null || l.date > mx)) mx = l.date; });
    if (mx == null) r.S.forEach(e => { const d = e.postDate ?? e.date; if (d != null && (mx == null || d > mx)) mx = d; });
    return mx;
  }
  const cSide = b => (b >= 0 ? 'Cr' : 'Dr');   // customer's balance in our terms: + = Cr in their books = they owe us
  const oSide = a => (a >= 0 ? 'Dr' : 'Cr');   // SAP sum: + = debit = receivable
  function status(m) {
    if (!m) return ['Open', 't-open'];
    if (m.how === 'reversal') return ['Reversed', 't-mid'];
    return { exact: ['Matched', 't-ok'], round: ['Rounding', 't-ok'], tds: ['TDS', 't-tds'], tcs: ['TCS', 't-tds'], gst: ['GST diff', 't-mid'], amtdiff: ['Differs', 't-mid'], opening: ['Opening', 't-mid'], jump: ['Jump', 't-open'] }[m.type] || ['Matched', 't-ok'];
  }
  // "As per Customer" for each SAP line, in our sign (+ = Dr)
  function allocations(r) {
    const asPer = new Map();
    for (const m of r.matches) {
      if (!m.s.length) continue;
      const cust = -m.v.reduce((a, l) => a + l.v, 0);
      if (m.how === 'internal' || m.how === 'reversal') { m.s.forEach(e => asPer.set(e.id, 0)); continue; }
      if (m.how === 'opening') { m.s.forEach((e, i) => asPer.set(e.id, i === 0 ? r2(cust) : 0)); continue; }
      let rem = cust;
      if (m.ourNote) { asPer.set(m.ourNote.id, m.ourNote.amt); asPer.set(m.s[0].id, r2(cust - m.ourNote.amt)); continue; }
      m.s.forEach((e, i) => { if (i < m.s.length - 1) { asPer.set(e.id, e.amt); rem -= e.amt; } else asPer.set(e.id, r2(rem)); });
    }
    return asPer;
  }
  const sKey = e => 'S|' + e.file + '|' + e.row;
  const remS = e => st.rem[sKey(e)] ?? E.sapRemark(e);
  const remV = l => st.rem['V|' + l.uid] ?? E.venRemark(l);
  const custOnly = r => r.V.filter(l => !l.m || (!l.m.s.length && l.m.how !== 'reversal'));

  /* ---------- render ---------- */
  function render() {
    const r = st.result;
    const s = E.statement(r);
    const n = s.add.length + s.less.length;
    const diff = r2(r.ourBal - r.custBal);
    $('headline').textContent = Math.abs(diff) < 0.01 && !n ? 'Balances agree, nothing to reconcile'
      : Math.abs(diff) < 0.01 ? 'Balances agree after ' + n + ' offsetting item' + (n > 1 ? 's' : '')
        : 'Difference of ₹' + inr(Math.abs(diff)) + ' explained by ' + n + ' item' + (n === 1 ? '' : 's');
    $('subline').textContent = custName() + ' · as on ' + fd(asOnDay()) + ' · ' + r.stats.sapMatched + ' of ' + r.stats.sapLines + ' SAP lines matched';
    const notes = [];
    st.vens.forEach(v => {
      if (v.check === 'diff') notes.push(['err', v.file + ': lines read add up to ' + inr(Math.abs(v.computedClosing)) + ' ' + cSideTxt(v.computedClosing) + ' but the statement shows ' + inr(Math.abs(v.statedClosing)) + ' ' + cSideTxt(v.statedClosing) + '. Correct the lines on the Customer lines tab before relying on this.']);
      v.warnings.forEach(w => notes.push(['', v.file + ': ' + w]));
    });
    st.sapRes.warnings.forEach(w => notes.push(['', w]));
    const mi = st.memInfo;
    if (mi && mi.last && (mi.carried || mi.bf)) notes.push(['', 'Last reco of this customer was as on ' + fd(mi.last.asOn) + '. ' + (mi.carried ? mi.carried + ' remark(s) / setting(s) carried forward (in yellow). ' : '') + (mi.bf ? mi.bf + ' item(s) still open from then, marked "b/f".' : '')]);
    if (r.stats.dupS || r.stats.dupV) notes.push(['err', 'Possible duplicate entries: ' + r.stats.dupS + ' in our books, ' + r.stats.dupV + ' in the customer ledger (same reference and amount). See the Statement.']);
    if (r.stats.after) notes.push(['', r.stats.after + ' entr' + (r.stats.after === 1 ? 'y' : 'ies') + ' in our books are dated after the customer statement ends (' + fd(r.venEnd) + '): shown separately on the Statement.']);
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) notes.push(['', clr.length + ' SAP clearing entr' + (clr.length === 1 ? 'y' : 'ies') + ' (net nil) left out of the reco: listed on the Checks tab.']);
    const ex = r.stats.excluded;
    if (ex.chained) notes.push(['', 'Statements of consecutive periods: the opening of ' + st.vens.filter(v => v.chainedFrom).map(v => v.file).join(', ') + ' is the closing of the earlier statement and is counted once.']);
    if (ex.overlap) notes.push(['', ex.overlap + ' customer line(s) appear in more than one statement (overlapping periods) and are counted once.']);
    if (ex.rolled) notes.push(['', ex.rolled + ' customer line(s) dated before our ledger starts (' + fd(ex.fromDay) + ') are taken into the opening balance.']);
    if (r.stats.excluded.sap || r.stats.excluded.ven) notes.push(['', 'Left out after the as-on date: ' + r.stats.excluded.sap + ' SAP and ' + r.stats.excluded.ven + ' customer lines.']);
    $('notices').innerHTML = notes.map(([c, t]) => `<div class="notice ${c}">${esc(t)}</div>`).join('');
    const cb = r.custBal, ob = r.ourBal;
    $('figs').innerHTML = [
      ['Balance per ' + custName(), inr(Math.abs(cb)) + ' ' + cSide(cb), cb >= 0 ? 'they show they owe us' : 'they show an advance with us'],
      ['Balance per our books (SAP)', inr(Math.abs(ob)) + ' ' + oSide(ob), ob >= 0 ? 'receivable from customer' : 'advance from customer'],
      ['Difference', inr(Math.abs(diff)), n + ' reconciling item' + (n === 1 ? '' : 's'), true],
      ['Open lines', (r.stats.sapOpen) + ' ours · ' + r.stats.venOpen + ' theirs', r.matches.length + ' matches made']
    ].map(([a, b, c, hl]) => `<div class="fig${hl ? ' hl' : ''}"><span>${esc(a)}</span><b>${esc(b)}</b><small>${esc(c)}</small></div>`).join('');
    renderStmt(); renderOurs(); renderVen(); renderChecks();
    showTab(st.tab);
  }

  function renderStmt() {
    const r = st.result, s = E.statement(r);
    const cb = r.custBal, addT = r2(s.add.reduce((a, x) => a + x.amount, 0)), lessT = r2(s.less.reduce((a, x) => a + x.amount, 0));
    const ours = r2(cb + addT - lessT);
    const line = x => `<tr><td>${esc(x.label)}${bfTag(x)}</td><td>${esc(x.ref)}</td><td>${fd(x.date)}</td><td class="n">${x.age == null ? '' : x.age}</td><td class="n">${inr(x.amount)}</td><td></td></tr>`;
    $('stmtTbl').innerHTML = `<thead><tr><th>Particulars</th><th>Reference</th><th>Date</th><th class="n">Days</th><th class="n">Amount ₹</th><th class="n">Total ₹</th></tr></thead><tbody>
      <tr class="big"><td>Closing balance as per ${esc(custName())}${derivedNote() ? `<br><small style="font-weight:400;font-size:13px;color:var(--mute)">${esc(derivedNote().trim())}</small>` : ''}</td><td>${cSide(cb)} in their books</td><td></td><td></td><td></td><td class="n">${inr(cb)}</td></tr>
      <tr class="sec"><td colspan="6">Add</td></tr>${s.add.map(line).join('') || '<tr><td colspan="6">Nil</td></tr>'}
      <tr class="tot"><td>Total additions</td><td></td><td></td><td></td><td></td><td class="n">${inr(addT)}</td></tr>
      <tr class="sec less"><td colspan="6">Less</td></tr>${s.less.map(line).join('') || '<tr><td colspan="6">Nil</td></tr>'}
      <tr class="tot"><td>Total deductions</td><td></td><td></td><td></td><td></td><td class="n">${inr(lessT)}</td></tr>
      <tr class="big"><td>Closing balance as per ${esc(companyName())}</td><td>${ours >= 0 ? 'Dr in our books' : 'Cr in our books'}</td><td></td><td></td><td></td><td class="n">${inr(ours)}</td></tr>
      <tr><td>Balance in SAP (customer ledger)</td><td>${oSide(r.ourBal)}</td><td></td><td></td><td></td><td class="n">${inr(r.ourBal)}</td></tr>
      <tr class="tot"><td>Differences</td><td></td><td></td><td></td><td></td><td class="n">${inr(r2(ours - r.ourBal))}</td></tr></tbody>`;
    renderMoves();
    renderLetter();
  }

  // the two ledgers side by side, as in the usual customer reco report
  function moveRows() {
    const mv = E.movements(st.result), o = mv.ours, c = mv.cust;
    const cust = [['Opening balance as per ' + custName(), c.open, ''], ['Add: Invoices booked by ' + custName(), c.inv, '+'], ['Add: Credit notes given by ' + custName(), c.cn, '+'], ['Less: Payments made by ' + custName(), c.pay, '-'], ['Less: Debit notes / deductions by ' + custName(), c.dn, '-'], ['Less: TDS deducted by ' + custName(), c.tds, '-'], ['Other entries (net)', c.other, '+']];
    const ours = [['Opening balance as per ' + companyName(), o.open, ''], ['Add: Sales invoices as per our books', o.inv, '+'], ['Add: Debit notes raised by us', o.dn, '+'], ['Less: Receipts as per our books', o.pay, '-'], ['Less: Credit notes issued by us', o.cn, '-'], ['Less: TDS booked by us', o.tds, '-'], ['Other entries (net)', o.other, '+']];
    const close = rows => r2(rows.reduce((a, [, v, sg]) => a + (sg === '-' ? -v : v), 0));
    return { cust: cust.filter((x, i) => i === 0 || Math.abs(x[1]) >= 0.005), ours: ours.filter((x, i) => i === 0 || Math.abs(x[1]) >= 0.005), custClose: close(cust), ourClose: close(ours) };
  }
  function renderMoves() {
    const m = moveRows();
    const blk = (rows, close, title) => rows.map(([t, v]) => `<tr><td>${esc(t)}</td><td class="n">${inr(v)}</td></tr>`).join('') + `<tr class="tot"><td>${esc(title)}</td><td class="n">${inr(close)}</td></tr>`;
    $('movesTbl').innerHTML = `<thead><tr><th>Ledger summary</th><th class="n">₹</th></tr></thead><tbody>${blk(m.cust, m.custClose, 'Closing balance as per ' + custName())}<tr><td colspan="2"></td></tr>${blk(m.ours, m.ourClose, 'Closing balance as per ' + companyName())}<tr class="big"><td>Difference</td><td class="n">${inr(r2(m.ourClose - m.custClose))}</td></tr></tbody>`;
  }

  function bfTag(x) {
    const k = st.since && st.since[itemKey(x)], now = st.result && st.result.refDay;
    return k != null && now != null && k < now ? ` <span class="tag t-mid" title="Open since the reco as on ${fd(k)}">b/f ${fd(k)}</span>` : '';
  }
  const bucket = age => (age == null ? '-' : age <= 30 ? '0-30 days' : age <= 60 ? '31-60 days' : age <= 90 ? '61-90 days' : 'Over 90 days');
  const BUCKETS = ['0-30 days', '31-60 days', '61-90 days', 'Over 90 days', '-'];

  /* ---------- balance confirmation letter ---------- */
  function letterText() {
    const r = st.result, s = E.statement(r);
    const cb = r.custBal, ours = r.ourBal, asOn = fd(asOnDay());
    const rows = s.add.concat(s.less);
    const sideOurs = b => (b >= 0 ? 'Dr in our books (receivable from you)' : 'Cr in our books (advance received from you)');
    const sideCust = b => (b >= 0 ? 'Cr in your books (payable by you to us)' : 'Dr in your books (advance paid to us)');
    const pick = cats => rows.filter(x => cats.includes(x.cat));
    const list = xs => xs.map((x, i) => `   ${i + 1}. ${x.date != null ? fd(x.date) + '  ' : ''}${x.ref ? x.ref + '  ' : ''}Rs. ${inr(x.amount)}`).join('\n');
    const sec = [];
    const add = (title, xs, ask) => { if (xs.length) sec.push(`${String.fromCharCode(65 + sec.length)}. ${title}  (total Rs. ${inr(r2(xs.reduce((a, x) => a + x.amount, 0)))})\n${list(xs)}${ask ? '\n   ' + ask : ''}`); };
    add('Invoices raised by us but not booked in your ledger', pick(['S_INV', 'S_INV_AFTER', 'S_DN']), 'Please book these invoices; copies with proof of delivery can be shared on request.');
    add('Credit notes issued by us but not booked by you', pick(['S_CN', 'S_CN_AFTER']), 'Please account for these credit notes.');
    add('Payments shown by you that have not been received by us', pick(['V_PAY']), 'Please share the payment details (date, UTR, bank) so that we can trace them.');
    add('Debit notes / deductions made by you not accepted / not booked by us', pick(['V_DN']), 'Please send copies of these debit notes with the reason and supporting documents.');
    add('TDS deducted by you', pick(['TDS']), 'Please confirm the TDS has been deposited and reflects in our Form 26AS, and send the TDS certificates (Form 16A).');
    add('Receipts in our books not shown in your ledger', pick(['S_PAY', 'S_PAY_AFTER']), 'Please check and confirm.');
    add('Invoices in your ledger not found in our books', pick(['V_INV', 'V_CN']), 'Please send copies of these documents.');
    add('TCS / GST / amount differences', pick(['TCS', 'GST', 'AMT']), 'Please check the amounts and confirm.');
    add('Possible duplicate entries', pick(['S_DUP', 'V_DUP']), 'Please check whether these have been entered twice.');
    const used = new Set(['S_INV', 'S_INV_AFTER', 'S_DN', 'S_CN', 'S_CN_AFTER', 'V_PAY', 'V_DN', 'TDS', 'S_PAY', 'S_PAY_AFTER', 'V_INV', 'V_CN', 'TCS', 'GST', 'AMT', 'S_DUP', 'V_DUP', 'ROUND']);
    add('Other differences', rows.filter(x => !used.has(x.cat)), '');
    return `To,
${custName()}

Subject: Confirmation of balance as on ${asOn}

Dear Sir / Madam,

As per our books of account, the balance of your account as on ${asOn} is Rs. ${inr(Math.abs(ours))} ${sideOurs(ours)}.
As per the statement received from you, the balance is Rs. ${inr(Math.abs(cb))} ${sideCust(cb)}.
${Math.abs(r2(cb - ours)) < 0.01 ? 'The balances agree.' : 'The difference of Rs. ' + inr(Math.abs(r2(cb - ours))) + ' is explained by the items below. Please check them and account for them at your end.'}

${sec.join('\n\n') || 'There are no reconciling items.'}

Kindly confirm the balance as per our books, or send your reconciliation, within 7 days of receipt of this letter. If we do not hear from you, the balance as per our books will be treated as confirmed.

Regards,
For ${companyName()}
Accounts Department`;
  }
  function renderLetter() { if ($('letterTxt')) $('letterTxt').value = letterText(); }
  $('copyLetter').addEventListener('click', async () => {
    try { await navigator.clipboard.writeText($('letterTxt').value); busy('Letter copied. Paste it into your email.'); }
    catch (e) { $('letterTxt').select(); document.execCommand('copy'); busy('Letter copied.'); }
  });
  $('mailLetter').addEventListener('click', () => {
    const body = $('letterTxt').value, subj = 'Confirmation of balance as on ' + fd(asOnDay()) + ' - ' + companyName();
    location.href = 'mailto:?subject=' + encodeURIComponent(subj) + '&body=' + encodeURIComponent(body.length > 1800 ? body.slice(0, 1800) + '\n...' : body);
  });

  function renderOurs() {
    const r = st.result, asPer = allocations(r);
    const q = $('qOurs').value.trim().toLowerCase(), openOnly = $('openOurs').checked;
    const rows = r.S.filter(e => (!openOnly || !e.m) && (!q || [e.docNo, e.docType, e.ref, e.text, remS(e)].join(' ').toLowerCase().includes(q)));
    $('oursTbl').innerHTML = `<thead><tr><th>Document</th><th>Type</th><th>Doc date</th><th>Reference</th><th>Particulars</th><th class="n">Amount (Dr +)</th><th class="n">As per Customer</th><th class="n">Diff.</th><th>Status</th><th>Remarks</th><th>Customer entry</th></tr></thead><tbody>` +
      rows.map(e => {
        const av = asPer.has(e.id) ? asPer.get(e.id) : 0;
        const [t, c] = status(e.m);
        const k = sKey(e), vv = e.m ? e.m.v.map(l => (l.vch || l.part.slice(0, 18)) + ' ' + fd(l.date)).join(', ') : '';
        return `<tr><td>${esc(e.docNo)}</td><td>${esc(e.docType)}</td><td>${fd(e.date)}</td><td>${esc(e.ref)}</td><td>${esc(e.text)}</td>
          <td class="n">${inr(e.amt)}</td><td class="n">${inr(av)}</td><td class="n">${inr(r2(e.amt - av))}</td>
          <td><span class="tag ${c}">${t}</span></td><td><span class="rem${k in st.rem ? ' edited' : ''}" contenteditable="plaintext-only" data-rem="${esc(k)}">${esc(remS(e))}</span></td><td>${esc(vv)}</td></tr>`;
      }).join('') + `</tbody>`;
  }

  function renderVen() {
    const r = st.result;
    const byUid = new Map(r ? r.V.map(l => [l.uid, l]) : []);
    const q = $('qVen').value.trim().toLowerCase(), openOnly = $('openVen').checked;
    const rows = [];
    st.ven.forEach((v, si) => v.parsed.lines.forEach(l => {
      const rl = byUid.get(l.uid);
      if (openOnly && rl && rl.m) return;
      if (q && ![l.vch, l.part, l.vtype].join(' ').toLowerCase().includes(q)) return;
      rows.push([v, si, l, rl]);
    }));
    const kindOpts = sel => `<option value="">Auto</option>` + Object.entries(KINDS).filter(([k]) => k !== 'opening').map(([k, t]) => `<option value="${k}" ${sel === k ? 'selected' : ''}>${t}</option>`).join('');
    $('venTbl').innerHTML = `<thead><tr><th>Statement</th><th>Date</th><th>Particulars</th><th>Vch type</th><th>Vch / ref no.</th><th class="n">Debit</th><th class="n">Credit</th><th>Read as</th><th>Status</th><th>Remarks</th><th>Our document</th><th></th></tr></thead><tbody>` +
      rows.map(([v, si, l, rl]) => {
        const [t, c] = rl ? status(rl.m) : ['Not run', 't-mid'];
        const docs = rl && rl.m ? rl.m.s.map(e => e.docNo).join(', ') : '';
        return `<tr data-uid="${l.uid}"><td>${esc(v.name.length > 22 ? v.name.slice(0, 20) + '…' : v.name)}</td>
          <td><input class="w-d" data-f="date" value="${fd(l.date)}" aria-label="Date"></td>
          <td><input data-f="part" value="${esc(l.part)}" aria-label="Particulars"></td>
          <td><input data-f="vtype" value="${esc(l.vtype)}" aria-label="Voucher type"></td>
          <td><input data-f="vch" value="${esc(l.vch)}" aria-label="Voucher number"></td>
          <td><input class="n w-n" data-f="dr" value="${l.dr ? l.dr.toFixed(2) : ''}" inputmode="decimal" aria-label="Debit"></td>
          <td><input class="n w-n" data-f="cr" value="${l.cr ? l.cr.toFixed(2) : ''}" inputmode="decimal" aria-label="Credit"></td>
          <td>${l.kind === 'opening' ? 'Opening' : `<select data-f="kindSet" aria-label="Read as">${kindOpts(l.kindSet)}</select>`}</td>
          <td><span class="tag ${c}">${t}</span></td>
          <td>${rl ? `<span class="rem${('V|' + l.uid) in st.rem ? ' edited' : ''}" contenteditable="plaintext-only" data-rem="V|${l.uid}">${esc(remV(rl))}</span>` : ''}</td>
          <td>${esc(docs)}</td><td><button class="x" type="button" data-del-line="${l.uid}" aria-label="Delete line">×</button></td></tr>`;
      }).join('') + `</tbody>`;
  }

  function renderChecks() {
    const r = st.result;
    const rowsV = st.vens.map(v => `<tr><td>${esc(v.file)}</td><td class="n">${v.lines.length}</td><td class="n">${inr(-v.lines.filter(l => l.kind === 'opening').reduce((a, l) => a + l.v, 0))}</td>
      <td class="n">${inr(-v.computedClosing)}</td><td class="n">${v.statedClosing == null ? '-' : inr(-v.statedClosing)}</td>
      <td>${v.check === 'ok' ? '<span class="ok">Agrees</span>' : v.check === 'diff' ? '<span class="bad">Does not agree</span>' : '<span class="warn">No printed closing</span>'}</td></tr>`).join('');
    const rowsS = st.sap.flatMap(s => s.parsed).map(p => `<tr><td>${esc(p.file)}</td><td class="n">${p.entries.length}</td><td class="n">${inr(p.entries.reduce((a, e) => a + e.amt, 0))}</td><td>${esc(p.account)}</td></tr>`).join('');
    const kinds = {};
    r.matches.forEach(m => { kinds[m.how] = (kinds[m.how] || 0) + 1; });
    const HOW = { opening: 'Opening balances', internal: 'Transfers between our accounts', docno: 'By our document no. quoted by the customer', reference: 'By invoice / note number', 'ref-number': 'By invoice serial no. (prefix / year dropped)', reversal: 'Reversal / cancelled pairs (net nil)', po: 'By PO number', utr: 'By UTR / cheque / transaction no.', amount: 'By amount and date', 'tds-rate': 'Difference = standard TDS rate', 'tcs-rate': 'Difference = TCS charged by us', 'gst-rate': 'Difference = GST on one side', group: 'Several lines vs one entry', combined: 'Combined payments / TDS (sum of several)', 'amount-late': 'Unique amount, booked late' };
    $('checks').innerHTML = `<h3>Customer statements read</h3><div class="scroll"><table><thead><tr><th>File</th><th class="n">Lines</th><th class="n">Opening (Cr +)</th><th class="n">Closing read (Cr +)</th><th class="n">Closing printed</th><th>Check</th></tr></thead><tbody>${rowsV}</tbody></table></div>
      <h3 style="margin-top:22px">SAP lines read</h3><div class="scroll"><table><thead><tr><th>Source</th><th class="n">Lines</th><th class="n">Balance (Dr +)</th><th>Customer code</th></tr></thead><tbody>${rowsS}</tbody></table></div>
      ${(r.stats.excluded.clearing || []).length ? `<h3 style="margin-top:22px">SAP clearing entries left out (net nil)</h3><div class="scroll"><table><thead><tr><th>Document</th><th>Type</th><th>Posting date</th><th>Sp. G/L</th><th class="n">Amount</th><th>Particulars</th></tr></thead><tbody>${r.stats.excluded.clearing.map(e => `<tr><td>${esc(e.docNo)}</td><td>${esc(e.docType)}</td><td>${fd(e.postDate ?? e.date)}</td><td>${esc(e.sgl)}</td><td class="n">${inr(e.amt)}</td><td>${esc(e.text)}</td></tr>`).join('')}</tbody></table></div>` : ''}
      <h3 style="margin-top:22px">How matches were made</h3><div class="scroll"><table><tbody>${Object.entries(kinds).map(([k, n]) => `<tr><td>${esc(HOW[k] || k)}</td><td class="n">${n}</td></tr>`).join('')}</tbody></table></div>
      <h3 style="margin-top:22px">Open items by age (as on ${fd(asOnDay())})</h3><div class="scroll"><table><thead><tr><th>Age</th><th class="n">Items</th><th class="n">Add ₹</th><th class="n">Less ₹</th></tr></thead><tbody>${ageRows(E.statement(r)).map(b => `<tr><td>${b.name}</td><td class="n">${b.n}</td><td class="n">${inr(b.add)}</td><td class="n">${inr(b.less)}</td></tr>`).join('')}</tbody></table></div>
      <p class="help">Proof: balance per customer + additions - deductions = balance per SAP; unexplained ${inr(r.unexplained)}.</p>
      <p class="help">Remarks, "Read as" choices and open items of this customer are remembered on this computer for the next reco. <button class="link" type="button" id="forgetMem">Forget them for this customer</button></p>`;
    $('forgetMem').addEventListener('click', () => { try { localStorage.removeItem(memKey()); } catch (e) { } st.since = {}; st.memInfo = null; busy('Saved remarks and history for this customer cleared.'); });
  }
  function ageRows(s) {
    const out = BUCKETS.map(name => ({ name, n: 0, add: 0, less: 0 }));
    for (const x of s.add.concat(s.less)) { const b = out[BUCKETS.indexOf(bucket(x.age))]; b.n++; if (x.effect > 0) b.add = r2(b.add + x.amount); else b.less = r2(b.less + x.amount); }
    return out.filter(b => b.n);
  }

  /* ---------- tabs & filters ---------- */
  function showTab(t) {
    st.tab = t;
    document.querySelectorAll('.tabs [role=tab]').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === t)));
    ['stmt', 'ours', 'ven', 'ltr', 'chk'].forEach(k => { $('pane-' + k).hidden = k !== t; });
  }
  document.querySelector('.tabs').addEventListener('click', e => { const b = e.target.closest('[data-tab]'); if (b) showTab(b.dataset.tab); });
  $('qOurs').addEventListener('input', renderOurs); $('openOurs').addEventListener('change', renderOurs);
  $('qVen').addEventListener('input', renderVen); $('openVen').addEventListener('change', renderVen);

  /* ---------- editing ---------- */
  document.addEventListener('focusout', e => {
    const el = e.target.closest && e.target.closest('[data-rem]');
    if (!el) return;
    const k = el.dataset.rem, txt = el.textContent.trim();
    const auto = k.startsWith('S|') ? E.sapRemark(st.result.S.find(x => sKey(x) === k)) : E.venRemark(st.result.V.find(x => x.uid === k.slice(2)) || {});
    if (txt && txt !== auto) { st.rem[k] = txt; el.classList.add('edited'); } else { delete st.rem[k]; el.classList.remove('edited'); el.textContent = auto; }
    const line = k.startsWith('S|') ? st.result.S.find(x => sKey(x) === k) : st.result.V.find(x => x.uid === k.slice(2));
    if (line) { const sk = k.startsWith('S|') ? stableS(line) : stableV(line); memEdit(m => { m.rem = m.rem || {}; if (k in st.rem) m.rem[sk] = st.rem[k]; else delete m.rem[sk]; }); }
  });
  const findLine = uid => { for (const v of st.ven) { const i = v.parsed.lines.findIndex(l => l.uid === uid); if (i >= 0) return [v, i]; } return [null, -1]; };
  $('venTbl').addEventListener('change', e => {
    const f = e.target.dataset.f; if (!f) return;
    const [v, i] = findLine(e.target.closest('tr').dataset.uid); if (!v) return;
    const l = v.parsed.lines[i], val = e.target.value;
    if (f === 'date') { const d = E.parseDate(val); if (d != null) { l.date = d; delete l.md; } else e.target.value = fd(l.date); }
    else if (f === 'dr' || f === 'cr') l[f] = Math.abs(E.parseAmount(val) || 0);
    else if (f === 'kindSet') { l.kindSet = val || undefined; memEdit(m => { m.kind = m.kind || {}; if (val) m.kind[stableV(l)] = val; else delete m.kind[stableV(l)]; }); }
    else l[f] = val;
    renderLists(); dirty();
  });
  $('venTbl').addEventListener('click', e => {
    const d = e.target.closest('[data-del-line]'); if (!d) return;
    const [v, i] = findLine(d.dataset.delLine); if (!v) return;
    v.parsed.lines.splice(i, 1); renderLists(); renderVen(); dirty();
  });
  $('addLine').addEventListener('click', () => {
    const p = manualSource().parsed;
    p.lines.push({ uid: 'L' + (++st.uid), date: asOnToday(), part: '', vtype: '', vch: '', dr: 0, cr: 0, kind: '' });
    renderLists(); renderVen(); dirty();
    const last = $('venTbl').querySelector('tbody tr:last-child input[data-f=part]'); if (last) last.focus();
  });

  /* manual entry & paste */
  $('manualBtn').addEventListener('click', () => { manualSource(); renderLists(); $('pasteDlg').showModal(); });
  $('pasteBtn').addEventListener('click', () => $('pasteDlg').showModal());
  $('pasteCancel').addEventListener('click', () => $('pasteDlg').close());
  $('pasteOk').addEventListener('click', () => {
    const p = manualSource().parsed;
    let n = 0;
    for (const raw of $('pasteTxt').value.split(/\r?\n/)) {
      if (!raw.trim()) continue;
      const c = raw.split('\t');
      const date = E.parseDate((c[0] || '').trim());
      const dr = Math.abs(E.parseAmount(c[3]) || 0), cr = Math.abs(E.parseAmount(c[4]) || 0);
      if (!dr && !cr) continue;
      const part = (c[1] || '').trim();
      p.lines.push({ uid: 'L' + (++st.uid), date, part: /opening/i.test(part) ? 'Opening Balance' : part, vch: (c[2] || '').trim(), vtype: (c[5] || '').trim(), dr, cr, kind: /opening/i.test(part) ? 'opening' : '' });
      n++;
    }
    $('pasteTxt').value = '';
    $('pasteDlg').close();
    busy(n ? n + ' lines added. Reconcile to see the result.' : 'No lines with a Debit or Credit amount found.');
    renderLists(); if (st.result) renderVen(); dirty();
  });

  $('newBtn').addEventListener('click', () => {
    st.sap = []; st.ven = []; st.result = null; st.rem = {};
    $('vName').value = ''; $('asOn').value = '';
    $('out').hidden = true; $('empty').hidden = false; $('runBtn').classList.remove('dirty');
    renderLists(); busy(''); window.scrollTo(0, 0);
  });
  function flash(t) { busy(t); }

  /* ---------- Excel ---------- */
  const NUM = '#,##0.00;[Red]-#,##0.00', DATE = 'dd.mm.yyyy';
  const dt = n => (n == null ? null : new Date(n * 864e5));
  const bold = { bold: true };
  const sheetName = (t, used) => { let b = String(t).replace(/[\[\]:*?\/\\]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 28) || 'Sheet', n = b, i = 2; while (used.has(n.toLowerCase())) n = b.slice(0, 25) + ' ' + i++; used.add(n.toLowerCase()); return n; };

  // the Summary sheet: Add / Less statement from the customer's balance to ours, then the two ledgers' movement
  // ctx = { r, cuName, cName, asOn, account, derived, since }
  function addSummarySheet(wb, name, ctx) {
    const r = ctx.r, s = E.statement(r), cuName = ctx.cuName, cName = ctx.cName, asOn = ctx.asOn;
    const ws = wb.addWorksheet(name, { views: [{ showGridLines: false }] });
    ws.columns = [{ width: 3 }, { width: 12 }, { width: 62 }, { width: 22 }, { width: 18 }, { width: 18 }, { width: 9 }];
    ws.getCell('B2').value = 'Customer Ledger Reconciliation As on ' + asOn; ws.getCell('B2').font = { bold: true, size: 14 };
    const acct = ctx.account ? ' (Customer code ' + ctx.account + ')' : '';
    ws.getCell('B3').value = cuName + acct + '  vs  ' + cName;
    let row = 5;
    ws.getCell('G' + (row - 1)).value = 'Days'; ws.getCell('G' + (row - 1)).font = { bold: true, color: { argb: 'FF666666' } };
    ws.getCell('C' + row).value = 'Closing Balance As per ' + cuName + (ctx.derived ? ' (balancing figure: invoices less payments made)' : ''); ws.getCell('D' + row).value = cSide(r.custBal) + ' in their books'; ws.getCell('F' + row).value = r.custBal;
    ws.getRow(row).font = bold;
    const startRow = row;
    const block = (title, items) => {
      row += 2; ws.getCell('C' + row).value = title; ws.getCell('C' + row).font = bold;
      const first = row + 1;
      for (const it of items) {
        row++; ws.getCell('B' + row).value = dt(it.date); ws.getCell('D' + row).value = it.ref || null; ws.getCell('E' + row).value = it.amount;
        const since = ctx.since && ctx.since[itemKey(it)];
        ws.getCell('C' + row).value = it.label + (since != null && r.refDay != null && since < r.refDay ? ' (b/f from reco as on ' + fd(since) + ')' : '');
        if (it.age != null) ws.getCell('G' + row).value = it.age;
      }
      if (!items.length) { row++; ws.getCell('C' + row).value = 'Nil'; }
      row++;
      const tot = row;
      ws.getCell('E' + tot).value = items.length ? { formula: `SUM(E${first}:E${tot - 1})`, result: r2(items.reduce((a, x) => a + x.amount, 0)) } : 0;
      ws.getCell('F' + tot).value = { formula: 'E' + tot, result: r2(items.reduce((a, x) => a + x.amount, 0)) };
      ws.getCell('E' + tot).border = { top: { style: 'thin' } }; ws.getRow(tot).font = bold;
      return tot;
    };
    const addTot = block('Add:-', s.add), lessTot = block('Less:-', s.less);
    row += 2;
    const ours = r2(r.custBal + s.add.reduce((a, x) => a + x.amount, 0) - s.less.reduce((a, x) => a + x.amount, 0));
    const ourRow = row;
    ws.getCell('C' + row).value = 'Closing Balance As per ' + cName; ws.getCell('D' + row).value = ours >= 0 ? 'Dr' : 'Cr';
    ws.getCell('F' + row).value = { formula: `F${startRow}+F${addTot}-F${lessTot}`, result: ours }; ws.getRow(row).font = bold;
    row++;
    ws.getCell('C' + row).value = 'Balance as per SAP customer ledger (Dr = receivable)'; ws.getCell('D' + row).value = oSide(r.ourBal); ws.getCell('F' + row).value = r.ourBal;
    row += 2;
    ws.getCell('C' + row).value = 'Differences'; ws.getCell('F' + row).value = { formula: `F${ourRow}-F${row - 2}`, result: r2(ours - r.ourBal) }; ws.getRow(row).font = bold;
    // the two ledgers' movement, as in the usual customer reco report
    if (ctx.moves) {
      const m = ctx.moves;
      const mblock = (title, rows, close) => {
        row += 2; ws.getCell('C' + row).value = title; ws.getCell('C' + row).font = bold;
        const first = row + 1;
        rows.forEach(([t, v, sg]) => { row++; ws.getCell('C' + row).value = t; ws.getCell('E' + row).value = sg === '-' ? -v : v; });
        row++;
        ws.getCell('C' + row).value = 'Closing balance'; ws.getCell('F' + row).value = { formula: `SUM(E${first}:E${row - 1})`, result: close }; ws.getRow(row).font = bold;
        return row;
      };
      row += 1;
      const c1 = mblock('Ledger summary as per ' + cuName + ' (Cr = payable to us)', m.cust, m.custClose);
      const c2 = mblock('Ledger summary as per ' + cName + ' (Dr = receivable)', m.ours, m.ourClose);
      row += 2;
      ws.getCell('C' + row).value = 'Difference between the two ledgers'; ws.getCell('F' + row).value = { formula: `F${c2}-F${c1}`, result: r2(m.ourClose - m.custClose) }; ws.getRow(row).font = bold;
    }
    ws.getColumn(2).numFmt = DATE; ws.getColumn(5).numFmt = NUM; ws.getColumn(6).numFmt = NUM;
    row += 2;
    ws.getCell('C' + row).value = 'Signs: customer balance Cr (+) = amount the customer owes us as per their books. "Add" raises and "Less" lowers it to arrive at our books.';
    ws.getCell('C' + row).font = { italic: true, color: { argb: 'FF666666' } };
    return ws;
  }

  function addAgeingSheet(wb, name, list) {
    const wa = wb.addWorksheet(name);
    wa.columns = [{ width: 30 }, { width: 62 }, { width: 22 }, { width: 12 }, { width: 16 }, { width: 8 }, { width: 9 }, { width: 14 }, { width: 14 }];
    wa.addRow(['Age', 'Items', 'Add ₹', 'Less ₹']).font = bold;
    const b = BUCKETS.map(n => ({ n, c: 0, add: 0, less: 0 }));
    list.forEach(x => { const o = b[BUCKETS.indexOf(bucket(x.age))]; o.c++; if (x.effect > 0) o.add = r2(o.add + x.amount); else o.less = r2(o.less + x.amount); });
    b.filter(o => o.c).forEach(o => { const rw = wa.addRow([o.n, o.c, o.add, o.less]); rw.getCell(3).numFmt = NUM; rw.getCell(4).numFmt = NUM; });
    wa.addRow([]);
    wa.addRow(['Customer', 'Particulars', 'Reference', 'Date', 'Amount', 'Add/Less', 'Days', 'Age', 'Open since']).font = bold;
    list.forEach(x => { const rw = wa.addRow([x.customer || null, x.label, x.ref || null, dt(x.date), x.amount, x.effect > 0 ? 'Add' : 'Less', x.age, bucket(x.age), x.since != null ? dt(x.since) : null]); rw.getCell(4).numFmt = DATE; rw.getCell(5).numFmt = NUM; rw.getCell(9).numFmt = DATE; });
    return wa;
  }

  // annexures: every reconciling item listed under its heading, one block per heading, as in the usual report
  function addAnnexureSheet(wb, name, s) {
    const wn = wb.addWorksheet(name);
    wn.columns = [{ width: 8 }, { width: 14 }, { width: 24 }, { width: 50 }, { width: 16 }, { width: 8 }];
    const groups = new Map();
    s.add.concat(s.less).forEach(x => { const k = (x.effect > 0 ? 'Add: ' : 'Less: ') + E.CATS[x.cat]; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(x); });
    let n = 0;
    for (const [title, xs] of groups) {
      n++;
      wn.addRow(['Annexure ' + n, title]).font = bold;
      wn.addRow([null, 'Date', 'Reference', 'Particulars', 'Amount', 'Days']).font = { bold: true, color: { argb: 'FF666666' } };
      const first = wn.rowCount + 1;
      xs.forEach(x => { const rw = wn.addRow([null, dt(x.date), x.ref || null, x.label, x.amount, x.age]); rw.getCell(2).numFmt = DATE; rw.getCell(5).numFmt = NUM; });
      const t = wn.addRow([null, null, null, 'Total', { formula: `SUM(E${first}:E${wn.rowCount})`, result: r2(xs.reduce((a, x) => a + x.amount, 0)) }]);
      t.font = bold; t.getCell(5).numFmt = NUM; t.getCell(5).border = { top: { style: 'thin' } };
      wn.addRow([]);
    }
    if (!n) wn.addRow(['No reconciling items.']);
    return wn;
  }

  async function saveWorkbook(wb, fileName) {
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = fileName.replace(/[\\/:*?"<>|]+/g, ' ').trim() + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }

  async function exportExcel() {
    const r = st.result, s = E.statement(r), asPer = allocations(r);
    const cuName = custName(), cName = companyName(), asOn = fd(asOnDay());
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Customer Reco';
    addSummarySheet(wb, 'Summary', { r, cuName, cName, asOn, account: st.sapRes.account, derived: !!derivedNote(), since: st.since, moves: moveRows() });
    addAnnexureSheet(wb, 'Annexures', s);

    // Our ledger with "As per Customer", difference and remarks
    const wl = wb.addWorksheet(asOn ? 'Ledger As on ' + asOn : 'Ledger', { views: [{ state: 'frozen', ySplit: 1 }] });
    const H = ['Customer', 'Doc No', 'Doc Type', 'Doc Date', 'Posting Date', 'Special G/L Ind.', 'Amount (Dr +)', 'Withholding Tax Amt', 'Clearing Document', 'Particulars', 'Reference', 'As Per Customer', 'Diff.', 'Remarks', 'Customer Date', 'Customer Vch / Ref', 'Source'];
    wl.addRow(H).font = bold;
    [11, 13, 8, 12, 12, 7, 16, 12, 13, 34, 20, 16, 14, 52, 12, 20, 24].forEach((w, i) => { wl.getColumn(i + 1).width = w; });
    let rn = 1;
    for (const e of r.S) {
      rn++;
      const av = asPer.get(e.id) ?? 0, vl = e.m ? e.m.v : [];
      wl.addRow([e.account || null, e.docNo || (e.kind === 'opening' ? 'Opening' : null), e.docType || null, dt(e.docDate), dt(e.postDate), e.sgl || null, e.amt, e.wht || 0, e.clearing || null, e.text || null, e.ref || (e.kind === 'opening' ? 'Opening' : null),
        av, { formula: `G${rn}-L${rn}`, result: r2(e.amt - av) }, remS(e), dt(vl[0]?.date), vl.map(l => l.vch).filter(Boolean).join(', ') || null, e.file]);
    }
    for (const l of custOnly(r)) {
      rn++;
      wl.addRow([null, null, null, null, null, null, null, null, null, l.part || null, l.vch || (l.kind === 'tds' ? 'TDS' : null), -l.v, { formula: `G${rn}-L${rn}`, result: l.v }, remV(l), dt(l.date), l.vch || null, l.file]);
    }
    rn++;
    const tr = wl.addRow(['', 'Total', null, null, null, null, { formula: `SUM(G2:G${rn - 1})` }, { formula: `SUM(H2:H${rn - 1})` }, null, null, null, { formula: `SUM(L2:L${rn - 1})` }, { formula: `SUM(M2:M${rn - 1})` }]);
    tr.font = bold;
    ['D', 'E', 'O'].forEach(c => { wl.getColumn(c).numFmt = DATE; });
    ['G', 'H', 'L', 'M'].forEach(c => { wl.getColumn(c).numFmt = NUM; });
    wl.autoFilter = { from: 'A1', to: 'Q1' };
    r.S.forEach((e, i) => { if (!e.m) wl.getRow(i + 2).getCell(14).font = { color: { argb: 'FFC0392B' } }; });

    // Customer ledger as read, with remarks
    const wv = wb.addWorksheet('Customer Ledger', { views: [{ state: 'frozen', ySplit: 1 }] });
    wv.addRow(['Statement', 'Date', 'Particulars', 'Vch Type', 'Vch / Ref No.', 'Debit', 'Credit', 'Read as', 'Status', 'Remarks', 'Our Document(s)']).font = bold;
    [24, 12, 40, 14, 20, 15, 15, 22, 10, 52, 24].forEach((w, i) => { wv.getColumn(i + 1).width = w; });
    for (const l of r.V) wv.addRow([l.file, dt(l.date), l.part, l.vtype || null, l.vch || null, l.dr || null, l.cr || null, KINDS[l.kind] || l.kind, status(l.m)[0], remV(l), l.m ? l.m.s.map(e => e.docNo).join(', ') : null]);
    wv.getColumn(2).numFmt = DATE; wv.getColumn(6).numFmt = NUM; wv.getColumn(7).numFmt = NUM;
    wv.autoFilter = { from: 'A1', to: 'K1' };
    r.V.forEach((l, i) => { if (!l.m) wv.getRow(i + 2).getCell(10).font = { color: { argb: 'FFC0392B' } }; });

    // Checks
    const wc = wb.addWorksheet('Checks');
    wc.columns = [{ width: 44 }, { width: 18 }, { width: 18 }, { width: 18 }];
    wc.addRow(['Customer statement', 'Lines', 'Closing read (Cr +)', 'Closing printed (Cr +)']).font = bold;
    st.vens.forEach(v => wc.addRow([v.file, v.lines.length, -v.computedClosing, v.statedClosing == null ? null : -v.statedClosing]));
    st.vens.filter(v => v.format === 'invpay').forEach(v => {
      const t = E.invPayTotals(v.lines);
      wc.addRow([]);
      wc.addRow(['Balancing figure - ' + v.file]).font = bold;
      wc.addRow(['Opening balance', null, t.open]);
      wc.addRow(['Add: Invoices booked by customer', null, t.inv]);
      wc.addRow(['Less: Payments / deductions by customer', null, t.pay]);
      const n = wc.rowCount;
      wc.addRow(['Closing balance as per customer (derived)', null, { formula: `C${n - 2}+C${n - 1}-C${n}`, result: t.closing }]).font = bold;
    });
    wc.addRow([]);
    wc.addRow(['SAP source', 'Lines', 'Balance (Dr +)']).font = bold;
    st.sap.flatMap(x => x.parsed).forEach(p => wc.addRow([p.file, p.entries.length, r2(p.entries.reduce((a, e) => a + e.amt, 0))]));
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) {
      wc.addRow([]);
      wc.addRow(['SAP clearing entries left out of the reco (net nil)', 'Document', 'Amount', 'Posting date']).font = bold;
      clr.forEach(e => { const x = wc.addRow([(e.docType ? e.docType + ' ' : '') + (e.sgl ? '[' + e.sgl + '] ' : '') + (e.text || ''), e.docNo, e.amt, dt(e.postDate ?? e.date)]); x.getCell(4).numFmt = DATE; });
    }
    wc.getColumn(3).numFmt = NUM; wc.eachRow(x => { if (!(x.getCell(4).value instanceof Date)) x.getCell(4).numFmt = NUM; });

    addAgeingSheet(wb, 'Ageing', s.add.concat(s.less).map(x => ({ ...x, since: st.since && st.since[itemKey(x)] })));
    const wt = wb.addWorksheet('Confirmation Letter', { views: [{ showGridLines: false }] });
    wt.getColumn(1).width = 120;
    ($('letterTxt').value || letterText()).split('\n').forEach(t => { wt.addRow([t]); });

    await saveWorkbook(wb, cuName + ' Reco As on ' + asOn);
  }
  /* ---------- Excel: document-wise format (as the Walmart reco sample) ----------
     Both ledgers summed by nature (opening / invoices / payments / CN & DN), the difference split the same way, the
     items that explain it, then Annexure1 invoices, 2 payments, 3 CN & DN, 4 opening, and both ledgers with remarks.
     Every annexure's explained lines add up to its own difference: a match that spans two natures (e.g. our CN that
     the customer set off in the invoice value) is carried across with a pair of transfer lines. */
  const dmy = n => (n == null ? '' : fd(n).replace(/\./g, '-'));
  const GRP = { open: 'Opening', inv: 'Invoice', pay: 'Payment', note: 'CN & DN' };
  const ANX_OF = { inv: 1, pay: 2, note: 3, open: 4 };
  const grpS = e => (e.kind === 'opening' ? 'open' : e.kind === 'invoice' ? 'inv' : /^(payment|payrev|tds)$/.test(e.kind) ? 'pay' : 'note');
  const grpV = l => (l.kind === 'opening' || l.rolled ? 'open' : l.kind === 'invoice' ? 'inv' : /^(payment|refund|tds)$/.test(l.kind) ? 'pay' : 'note');
  const OWORD = { invoice: 'Invoice', payment: 'Receipt', cn: 'CN', dn: 'DN', tds: 'TDS', payrev: 'Refund', jvdr: 'JV', jvcr: 'JV', opening: 'Opening' };
  // our document a customer line refers to: the matched SAP document, else an invoice / CN number quoted on the line
  const ourRefOf = l => (l.m && l.m.s.length ? l.m.s.map(e => e.docNo).filter(Boolean).join(', ') : [...E.docKeys((l.part || '') + ' ' + (l.vch || '') + ' ' + (l.raw || ''))].find(x => /^9\d{9}$/.test(x)) || '');
  const matchAnx = m => (m.type === 'opening' ? 4 : ANX_OF[m.s.length ? grpS(m.s[0]) : grpV(m.v[0])]);

  function docExplain(r, cuName) {
    const nm = t => String(t || '').replace(/\bCustomer\b/g, cuName);
    const vword = l => cuName + ' ' + ({ invoice: 'invoice', payment: 'payment', dn: 'DN', cn: 'CN', tds: 'TDS', refund: 'refund', ourSale: 'sale', opening: 'opening' }[l.kind] || 'entry');
    const sName = e => (OWORD[e.kind] || 'Entry') + ' ' + (e.docNo || '') + (e.date != null ? ' dt ' + dmy(e.date) : '');
    const vName = l => vword(l) + ' ' + (l.vch || '') + (l.date != null ? ' dt ' + dmy(l.date) : '');
    const out = { 1: [], 2: [], 3: [], 4: [] }, sum = { 1: [], 2: [], 3: [], 4: [] }, agg = new Map();
    for (const it of r.items) {
      if (Math.abs(it.effect) < 0.005) continue;
      const a = it.cat === 'OPEN' ? 4 : it.link ? matchAnx(it.link) : it.line ? ANX_OF[it.line.src === 'sap' ? grpS(it.line) : grpV(it.line)] : 3;
      if (['TDS', 'TCS', 'ROUND', 'OPEN'].includes(it.cat)) {
        const k = it.cat + '|' + a, o = agg.get(k) || { a, cat: it.cat, effect: 0, n: 0 };
        o.effect = r2(o.effect + it.effect); o.n++; agg.set(k, o); continue;
      }
      const label = nm(E.CATS[it.cat]) + (it.ref ? ' - ' + it.ref : '') + (it.date != null ? ' dt ' + dmy(it.date) : '') + (it.cat === 'AMT' || it.cat === 'GST' ? ' (' + nm(it.text) + ')' : '');
      out[a].push({ label, effect: it.effect }); sum[a].push({ label, effect: it.effect, a });
    }
    for (const o of agg.values()) {
      if (Math.abs(o.effect) < 0.005) continue;
      let label = o.cat === 'TDS' ? (o.effect > 0 ? 'TDS deducted by ' + cuName + ' - to be booked by us' : 'TDS booked by us in excess of TDS shown by ' + cuName)
        : o.cat === 'TCS' ? (o.effect > 0 ? 'TCS charged by us - not booked by ' + cuName : 'TCS booked by ' + cuName + ' - not in our books')
          : o.cat === 'ROUND' ? 'Rounding differences' : 'Opening balance difference';
      if (o.n > 1) label += ' (' + o.n + ' items)';
      out[o.a].push({ label, effect: o.effect }); sum[o.a].push({ label, effect: o.effect, a: o.a });
    }
    // transfers: the part of a match that sits in another annexure than its main line
    for (const m of r.matches) {
      const a = matchAnx(m), c = {}, ls = {};
      m.s.forEach(e => { const g = ANX_OF[grpS(e)]; c[g] = (c[g] || 0) + e.amt; (ls[g] = ls[g] || []).push(sName(e)); });
      m.v.forEach(l => { const g = ANX_OF[grpV(l)]; c[g] = (c[g] || 0) + l.v; (ls[g] = ls[g] || []).push(vName(l)); });
      for (const g in c) {
        const t = r2(c[g]);
        if (+g === a || Math.abs(t) < 0.005) continue;
        const main = (ls[a] || []).join(', ');
        out[g].push({ label: ls[g].join(', ') + ' - set off against ' + main + ' (Annexure' + a + ')', effect: t, transfer: true });
        out[a].push({ label: ls[g].join(', ') + ' (Annexure' + g + ') - adjusted in ' + main, effect: -t, transfer: true });
      }
    }
    return { out, sum };
  }

  async function exportDocFormat() {
    const r = st.result, asPer = allocations(r);
    const cuName = custName(), cName = companyName(), toDay = asOnDay();
    const acct = st.sapRes.account || '';
    // period: from the start of the financial year (1 April) of our first entry, or our opening date
    let first = r.stats.excluded.fromDay;
    if (first == null) r.S.forEach(e => { const d = e.postDate ?? e.date; if (e.kind !== 'opening' && d != null && (first == null || d < first)) first = d; });
    let fromDay = null;
    if (first != null) { const p = E.dayParts(first); fromDay = E.dayNum(p.m >= 3 ? p.y : p.y - 1, 3, 1); if (r.stats.excluded.fromDay != null) fromDay = r.stats.excluded.fromDay; }
    const title = 'Reconciliation of ' + cuName + (acct ? ' (' + acct + ')' : '') + '  Period ' + dmy(fromDay) + ' to ' + dmy(toDay);
    const { out, sum } = docExplain(r, cuName);

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Customer Reco';
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('Summary', { views: [{ showGridLines: false }] });
    const wa = [1, 2, 3, 4].map(n => wb.addWorksheet('Annexure' + n, { views: [{ showGridLines: false }] }));
    const wo = wb.addWorksheet('Our Ledger', { views: [{ state: 'frozen', ySplit: 1 }] });
    const wv = wb.addWorksheet('Customer Ledger', { views: [{ state: 'frozen', ySplit: 1 }] });
    const HEAD = { bold: true, color: { argb: 'FFFFFFFF' } }, HFILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    const SFILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } };
    const set = (w, addr, v, o) => { const c = w.getCell(addr); c.value = v; if (o) Object.assign(c, o); return c; };
    const f = (formula, result) => ({ formula, result });
    const hdr = (w, row, names) => { names.forEach((t, i) => { const c = w.getRow(row).getCell(i + 1); c.value = t; c.font = HEAD; c.fill = HFILL; c.alignment = { wrapText: true, vertical: 'middle' }; }); };
    const band = (w, row, text, cols) => { w.mergeCells(row, 1, row, cols || 9); const c = w.getCell(row, 1); c.value = text; c.font = bold; c.fill = SFILL; };
    const tally = (a, b) => f(`IF(ROUND(${a}-${b},2)=0,"Tallied","Check")`);

    /* ledgers, with the nature (Group) each line is summed under */
    const S = [...r.S].sort((a, b) => (a.kind === 'opening' ? -1 : 0) - (b.kind === 'opening' ? -1 : 0) || ((a.postDate ?? a.date ?? 0) - (b.postDate ?? b.date ?? 0)));
    hdr(wo, 1, ['Customer', 'Customer Name', 'Doc Type', 'Posting Date', 'Particulars', 'Doc No', 'Doc Date', 'Debit', 'Credit', 'Amount', 'Dr/Cr', 'Group', 'Remark', 'Reference', 'As per Customer']);
    [12, 30, 8, 12, 44, 13, 12, 15, 15, 15, 6, 10, 60, 16, 15].forEach((w, i) => { wo.getColumn(i + 1).width = w; });
    S.forEach((e, i) => {
      const n = i + 2;
      wo.getRow(n).values = [e.account || acct || null, e.name || cuName, e.kind === 'opening' ? 'OB' : e.docType || null, dt(e.postDate), e.text || (e.kind === 'opening' ? 'Opening balance' : null), e.docNo || null, dt(e.docDate),
        e.amt > 0 ? e.amt : 0, e.amt < 0 ? e.amt : 0, f(`H${n}+I${n}`, e.amt), e.amt >= 0 ? 'S' : 'H', GRP[grpS(e)], remS(e), e.ref || null, asPer.get(e.id) ?? 0];
      if (!e.m) wo.getRow(n).getCell(13).font = { color: { argb: 'FFC0392B' } };
    });
    const oN = S.length + 1;
    const ot = wo.getRow(oN + 1); ot.values = [null, 'Total', null, null, null, null, null, f(`SUM(H2:H${oN})`), f(`SUM(I2:I${oN})`), f(`SUM(J2:J${oN})`, r.ourBal)]; ot.font = bold;
    ['D', 'G'].forEach(c => { wo.getColumn(c).numFmt = DATE; }); ['H', 'I', 'J', 'O'].forEach(c => { wo.getColumn(c).numFmt = NUM; });
    wo.autoFilter = { from: 'A1', to: 'O1' };

    hdr(wv, 1, ['Date', 'Doc Type', 'Doc No / Vch', 'Our Document', 'Particulars', 'Debit', 'Credit', 'Amount', 'Group', 'Read as', 'Remark', 'Statement']);
    [12, 10, 16, 16, 40, 15, 15, 15, 10, 24, 60, 26].forEach((w, i) => { wv.getColumn(i + 1).width = w; });
    r.V.forEach((l, i) => {
      const n = i + 2;
      wv.getRow(n).values = [dt(l.date), l.kind === 'opening' ? 'Opening' : l.vtype || null, l.vch || null, ourRefOf(l) || null, l.part || null, l.v > 0 ? l.v : 0, l.v < 0 ? l.v : 0, f(`F${n}+G${n}`, l.v), GRP[grpV(l)], KINDS[l.kind] || l.kind, remV(l), l.file];
      if (!l.m) wv.getRow(n).getCell(11).font = { color: { argb: 'FFC0392B' } };
    });
    const vN = r.V.length + 1;
    const vt = wv.getRow(vN + 1); vt.values = [null, 'Total', null, null, 'Debit (+) = payment / deduction, Credit (-) = our invoice, in their books', f(`SUM(F2:F${vN})`), f(`SUM(G2:G${vN})`), f(`SUM(H2:H${vN})`, r2(-r.custBal))]; vt.font = bold;
    wv.getColumn(1).numFmt = DATE; ['F', 'G', 'H'].forEach(c => { wv.getColumn(c).numFmt = NUM; });
    wv.autoFilter = { from: 'A1', to: 'L1' };

    const sumO = g => `SUMIFS('Our Ledger'!$J$2:$J$${oN},'Our Ledger'!$L$2:$L$${oN},"${GRP[g]}")`;
    const sumV = g => `SUMIFS('Customer Ledger'!$H$2:$H$${vN},'Customer Ledger'!$I$2:$I$${vN},"${GRP[g]}")`;
    const oT = g => r2(r.S.filter(e => grpS(e) === g).reduce((a, e) => a + e.amt, 0));
    const vT = g => r2(r.V.filter(l => grpV(l) === g).reduce((a, l) => a + l.v, 0));

    /* annexures: rows 3 / 5 / 7 = customer / ours / difference, then the explanation and the detail */
    const tdsInv = r2(out[1].filter(x => /^TDS deducted/.test(x.label)).reduce((a, x) => a + x.effect, 0));
    const spec = {
      1: { g: 'inv', c: ['Add', 'Invoices accounted by ' + cuName, f('-' + sumV('inv'), -vT('inv'))], o: ['Add', 'Sales invoices as per ' + cName, f(sumO('inv'), oT('inv'))], d: ['Invoice Difference', 'I5-I3'] },
      2: { g: 'pay', c: ['Less', 'Payments made by ' + cuName + (r.V.some(l => l.kind === 'tds') ? ' (incl. TDS)' : ''), f(sumV('pay'), vT('pay'))], o: ['Less', 'Receipts as per ' + cName + (r.S.some(e => e.kind === 'tds') ? ' (incl. TDS booked)' : ''), f('-' + sumO('pay'), -oT('pay'))], d: ['Payment Difference', 'I3-I5'] },
      3: { g: 'note', c: ['Less', 'Debit notes issued by ' + cuName + (r.V.some(l => grpV(l) === 'note' && l.kind !== 'dn') ? ' (net of their CN / other entries)' : ''), f(sumV('note'), vT('note'))], o: ['Less', 'Credit notes issued by ' + cName + (r.S.some(e => grpS(e) === 'note' && e.kind !== 'cn') ? ' (net of DN / JV)' : ''), f('-' + sumO('note'), -oT('note'))], d: ['CN & DN Difference', 'I3-I5'] },
      4: { g: 'open', c: [null, 'Opening balance as per ' + cuName + ' as on ' + dmy(fromDay), f('-' + sumV('open'), -vT('open'))], o: [null, 'Opening balance as per ' + cName + ' as on ' + dmy(fromDay), f(sumO('open'), oT('open'))], d: ['Opening Balance Difference', 'I5-I3'] }
    };
    const dVal = { 1: r2(oT('inv') + vT('inv')), 2: r2(oT('pay') + vT('pay')), 3: r2(oT('note') + vT('note')), 4: r2(oT('open') + vT('open')) };
    [1, 2, 3, 4].forEach(n => {
      const w = wa[n - 1], sp = spec[n];
      w.columns = [{ width: 14 }, { width: 14 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 18 }, { width: 14 }, { width: 50 }];
      w.mergeCells('A1:J2'); set(w, 'A1', title, { font: { bold: true, size: 13 }, alignment: { vertical: 'middle' } });
      w.mergeCells('B3:F3'); w.mergeCells('B5:F5'); w.mergeCells('B7:F7');
      set(w, 'A3', sp.c[0]); set(w, 'B3', sp.c[1]); set(w, 'I3', sp.c[2]);
      if (n === 1 && Math.abs(tdsInv) >= 0.005) { w.mergeCells('B4:F4'); set(w, 'B4', 'TDS deducted by ' + cuName + ' on these invoices'); set(w, 'G4', tdsInv); }
      set(w, 'A5', sp.o[0]); set(w, 'B5', sp.o[1]); set(w, 'I5', sp.o[2]);
      set(w, 'B7', sp.d[0], { font: bold }); set(w, 'I7', f(sp.d[1], dVal[n]), { font: bold });
      band(w, 9, sp.d[0] + ' explained', 10);
      let row = 10;
      const first = row;
      for (const x of out[n]) {
        w.mergeCells(row, 2, row, 8);
        set(w, 'A' + row, x.effect > 0 ? 'Add' : 'Less'); set(w, 'B' + row, x.label); set(w, 'I' + row, x.effect);
        if (x.transfer) w.getCell('B' + row).font = { italic: true, color: { argb: 'FF555555' } };
        row++;
      }
      if (!out[n].length) { set(w, 'B' + row, 'Nil - no difference'); row++; }
      w.mergeCells(row, 2, row, 8);
      set(w, 'B' + row, 'TOTAL (should equal ' + sp.d[0] + ')', { font: bold });
      set(w, 'I' + row, f(out[n].length ? `SUM(I${first}:I${row - 1})` : '0', r2(out[n].reduce((a, x) => a + x.effect, 0))), { font: bold, border: { top: { style: 'thin' } } });
      set(w, 'J' + row, tally('I' + row, 'I7'), { font: bold });
      w.addDetail = row + 3;
    });

    // Annexure1 detail: invoices not accounted on either side, then the invoice-wise difference
    {
      const w = wa[0]; let row = w.addDetail;
      const sNot = r.S.filter(e => !e.m && grpS(e) === 'inv'), vNot = r.V.filter(l => !l.m && grpV(l) === 'inv');
      if (sNot.length) {
        band(w, row, 'Invoices raised by ' + cName + ' not accounted by ' + cuName, 11); row++;
        hdr(w, row, ['Doc Type', 'Posting Date', 'Doc No', 'Doc Date', 'Amount', 'Remark']); row++;
        const a = row;
        sNot.forEach(e => { w.getRow(row).values = [e.docType || null, dt(e.postDate), e.docNo || null, dt(e.docDate), e.amt, remS(e)]; row++; });
        set(w, 'D' + row, 'TOTAL', { font: bold }); set(w, 'E' + row, f(`SUM(E${a}:E${row - 1})`), { font: bold }); row += 3;
      }
      if (vNot.length) {
        band(w, row, 'Invoices booked by ' + cuName + ' not in the books of ' + cName, 11); row++;
        hdr(w, row, ['Date', 'Doc Type', 'Doc No', 'Our Invoice', 'Amount', 'Remark']); row++;
        const a = row;
        vNot.forEach(l => { w.getRow(row).values = [dt(l.date), l.vtype || null, l.vch || null, ourRefOf(l) || null, -l.v, remV(l)]; row++; });
        set(w, 'D' + row, 'TOTAL', { font: bold }); set(w, 'E' + row, f(`SUM(E${a}:E${row - 1})`), { font: bold }); row += 3;
      }
      const mDay = m => { const e = m.s[0] || {}, l = m.v[0] || {}; return e.docDate ?? e.date ?? l.date ?? 0; };
      const ms = r.matches.filter(m => m.type !== 'opening' && matchAnx(m) === 1 && Math.abs(m.res) >= 0.005).sort((a, b) => mDay(a) - mDay(b));
      if (ms.length) {
        band(w, row, 'INVOICE MATCHED WITH DIFF - invoice-wise difference (' + cName + ' vs ' + cuName + ')', 11); row++;
        hdr(w, row, ['Doc No', 'Doc Date', 'Amount as per ' + cName, 'Amount as per ' + cuName, cuName + ' Doc No', 'Our CN / DN adjusted in invoice', 'Difference', 'TDS / rounding / other', '% of invoice', null, 'Remark']);
        w.getRow(row).height = 45; row++;
        const a = row;
        for (const m of ms) {
          const si = m.s.filter(e => grpS(e) === 'inv'), vi = m.v.filter(l => grpV(l) === 'inv');
          const ours = r2(si.reduce((x, e) => x + e.amt, 0)), cust = r2(-vi.reduce((x, l) => x + l.v, 0));
          const adj = r2(-(m.s.filter(e => grpS(e) !== 'inv').reduce((x, e) => x + e.amt, 0) + m.v.filter(l => grpV(l) !== 'inv').reduce((x, l) => x + l.v, 0)));
          const s0 = si[0] || m.s[0] || {};
          w.getRow(row).values = [si.map(e => e.docNo).join(', ') || null, dt(s0.docDate ?? s0.date), ours, cust, vi.map(l => l.vch).filter(Boolean).join(', ') || null, adj,
            f(`C${row}-D${row}`, r2(ours - cust)), f(`G${row}-F${row}`, r2(ours - cust - adj)), f(`IF(C${row}=0,0,H${row}/C${row})`), null, s0.id ? remS(s0) : remV(m.v[0])];
          w.getRow(row).getCell(9).numFmt = '0.000%';
          row++;
        }
        set(w, 'B' + row, 'TOTAL', { font: bold });
        ['C', 'D', 'F', 'G', 'H'].forEach(c => set(w, c + row, f(`SUM(${c}${a}:${c}${row - 1})`), { font: bold }));
      }
      // dates and amounts share columns across the three tables: format cell by cell
      w.eachRow((rw, i) => {
        if (i < w.addDetail) return;
        rw.eachCell(cl => {
          if (cl.value instanceof Date) cl.numFmt = DATE;
          else if (cl.numFmt !== '0.000%' && (typeof cl.value === 'number' || (cl.value && cl.value.formula))) cl.numFmt = NUM;
        });
      });
    }
    // Annexure2 detail: payments matched one by one, and those on one side only
    {
      const w = wa[1]; let row = w.addDetail;
      band(w, row, 'Payment matching - receipts as per ' + cName + ' vs payments as per ' + cuName, 11); row++;
      hdr(w, row, ['Our Doc No', 'Our Date', 'Amount as per ' + cName, cuName + ' Doc No', cuName + ' Date', 'Amount as per ' + cuName, 'Difference', null, null, null, 'Remark']); w.getRow(row).height = 30; row++;
      const a = row;
      const put = (ss, vv, rem) => {
        const ours = r2(-ss.reduce((x, e) => x + e.amt, 0)), cust = r2(vv.reduce((x, l) => x + l.v, 0));
        w.getRow(row).values = [ss.map(e => e.docNo).filter(Boolean).join(', ') || null, dt(ss[0] ? ss[0].postDate ?? ss[0].date : null), ss.length ? ours : null, vv.map(l => l.vch).filter(Boolean).join(', ') || null, dt(vv[0] ? vv[0].date : null), vv.length ? cust : null, f(`N(C${row})-N(F${row})`, r2(ours - cust)), null, null, null, rem];
        row++;
      };
      const seen = new Set();
      for (const m of r.matches) {
        if (m.type === 'opening' || matchAnx(m) !== 2) continue;
        const ss = m.s.filter(e => grpS(e) === 'pay'), vv = m.v.filter(l => grpV(l) === 'pay');
        ss.forEach(e => seen.add(e)); vv.forEach(l => seen.add(l));
        put(ss, vv, ss[0] ? remS(ss[0]) : remV(vv[0]));
      }
      r.S.filter(e => grpS(e) === 'pay' && !seen.has(e) && !e.m).forEach(e => put([e], [], remS(e)));
      r.V.filter(l => grpV(l) === 'pay' && !seen.has(l) && !l.m).forEach(l => put([], [l], remV(l)));
      set(w, 'B' + row, 'TOTAL', { font: bold });
      ['C', 'F', 'G'].forEach(c => set(w, c + row, f(`SUM(${c}${a}:${c}${row - 1})`), { font: bold }));
      ['B', 'E'].forEach(c => { for (let i = a; i < row; i++) w.getCell(c + i).numFmt = DATE; });
      ['C', 'F', 'G'].forEach(c => { for (let i = a; i <= row; i++) w.getCell(c + i).numFmt = NUM; });
    }
    // Annexure3 detail: notes in each ledger with remarks
    {
      const w = wa[2]; let row = w.addDetail;
      const sN = r.S.filter(e => grpS(e) === 'note'), vN2 = r.V.filter(l => grpV(l) === 'note');
      band(w, row, 'Credit / debit notes issued by ' + cName, 11); row++;
      hdr(w, row, ['Doc Type', 'Posting Date', 'Doc No', 'Doc Date', 'Amount', 'Particulars', null, null, null, null, 'Remark']); row++;
      let a = row;
      sN.forEach(e => { w.getRow(row).values = [e.docType || null, dt(e.postDate), e.docNo || null, dt(e.docDate), e.amt, e.text || null, null, null, null, null, remS(e)]; row++; });
      if (!sN.length) { set(w, 'A' + row, 'Nil'); row++; }
      set(w, 'D' + row, 'TOTAL', { font: bold }); set(w, 'E' + row, f(sN.length ? `SUM(E${a}:E${row - 1})` : '0'), { font: bold });
      for (let i = a; i <= row; i++) { w.getCell('B' + i).numFmt = DATE; w.getCell('D' + i).numFmt = DATE; w.getCell('E' + i).numFmt = NUM; }
      row += 3;
      band(w, row, 'Debit / credit notes issued by ' + cuName, 11); row++;
      hdr(w, row, ['Date', 'Doc Type', 'Doc No', 'Our Document', 'Amount', 'Particulars', null, null, null, null, 'Remark']); row++;
      a = row;
      vN2.forEach(l => { w.getRow(row).values = [dt(l.date), l.vtype || null, l.vch || null, ourRefOf(l) || null, l.v, l.part || null, null, null, null, null, remV(l)]; row++; });
      if (!vN2.length) { set(w, 'A' + row, 'Nil'); row++; }
      set(w, 'D' + row, 'TOTAL', { font: bold }); set(w, 'E' + row, f(vN2.length ? `SUM(E${a}:E${row - 1})` : '0'), { font: bold });
      for (let i = a; i <= row; i++) { w.getCell('A' + i).numFmt = DATE; w.getCell('E' + i).numFmt = NUM; }
    }
    // Annexure4 note
    {
      const w = wa[3]; let row = w.addDetail;
      const notes = ['Opening balance as per ' + cName + ': the opening line(s) of the SAP customer ledger' + (oT('open') ? '' : ' (none in the export: add an "OB" line if the period does not start from nil)') + '.',
        'Opening balance as per ' + cuName + ': the opening line of their statement' + (r.V.some(l => l.rolled) ? ', with their entries dated before our ledger starts' : '') + '.'];
      notes.forEach(t => { w.mergeCells(row, 1, row, 10); set(w, 'A' + row, t, { alignment: { wrapText: true } }); w.getRow(row).height = 30; row++; });
    }
    wa.forEach(w => { ['G', 'I'].forEach(c => { for (let i = 3; i <= (w.addDetail || 3); i++) { const cl = w.getCell(c + i); if (typeof cl.value === 'number' || (cl.value && cl.value.formula && !/IF\(ROUND/.test(cl.value.formula))) cl.numFmt = NUM; } }); });

    /* Summary */
    ws.columns = [{ width: 8 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 16 }, { width: 6 }, { width: 18 }, { width: 13 }];
    ws.mergeCells('A1:J2'); set(ws, 'A1', title, { font: { bold: true, size: 13 }, alignment: { vertical: 'middle' } });
    const line = (row, a, b, formula, result, o) => {
      ws.mergeCells(row, a ? 2 : 1, row, 6);
      if (a) set(ws, 'A' + row, a);
      set(ws, (a ? 'B' : 'A') + row, b);
      set(ws, 'I' + row, f(formula, result), { numFmt: NUM });
      if (o && o.bold) { ws.getRow(row).font = bold; }
    };
    const cOpen = r2(-vT('open')), cInv = r2(-vT('inv')), cPay = vT('pay'), cNote = vT('note'), cClose = r2(-r.V.reduce((a, l) => a + l.v, 0));
    line(3, null, 'Opening Balance as per ' + cuName + ' as on ' + dmy(fromDay), 'Annexure4!I3', cOpen);
    line(4, 'Add', 'Invoices accounted by ' + cuName, 'Annexure1!I3', cInv);
    if (Math.abs(tdsInv) >= 0.005) { set(ws, 'G5', f('Annexure1!G4', tdsInv), { numFmt: NUM }); set(ws, 'B5', 'TDS deducted by ' + cuName + ' (the invoices above are net of it)',{ font: { italic: true, color: { argb: 'FF666666' } } }); }
    line(6, 'Less', 'Payment made by ' + cuName, 'Annexure2!I3', cPay);
    line(7, 'Less', 'Debit note issued by ' + cuName, 'Annexure3!I3', cNote);
    line(8, null, 'Closing Balance as per ' + cuName + ' as on ' + dmy(toDay), 'I3+I4-I6-I7', cClose, { bold: true });
    line(10, null, 'Opening Balance as per ' + cName + ' as on ' + dmy(fromDay), 'Annexure4!I5', oT('open'));
    line(11, 'Add', 'Sales invoices as per ' + cName, 'Annexure1!I5', oT('inv'));
    line(12, 'Less', 'Receipts as per ' + cName, 'Annexure2!I5', r2(-oT('pay')));
    line(13, 'Less', 'Credit notes issued by ' + cName, 'Annexure3!I5', r2(-oT('note')));
    line(14, null, 'Closing Balance as per ' + cName + ' as on ' + dmy(toDay), 'I10+I11-I12-I13', r.ourBal, { bold: true });
    ws.mergeCells('B15:F15'); set(ws, 'B15', 'Balance as per SAP customer ledger (Dr = receivable)'); set(ws, 'I15', r.ourBal, { numFmt: NUM }); set(ws, 'J15', tally('I14', 'I15'));
    let row = 16;
    const stated = st.vens.length && st.vens.every(v => v.statedClosing != null) ? r2(-st.vens.reduce((a, v) => a + v.statedClosing, 0)) : null;
    if (stated != null) { ws.mergeCells(row, 2, row, 6); set(ws, 'B' + row, 'Closing balance printed on ' + cuName + ' statement'); set(ws, 'I' + row, stated, { numFmt: NUM }); set(ws, 'J' + row, tally('I8', 'I' + row)); row++; }
    const dRow = row;
    ws.mergeCells(row, 2, row, 6); set(ws, 'B' + row, 'Difference (' + cName + ' - ' + cuName + ')', { font: bold }); set(ws, 'I' + row, f('I14-I8', r2(r.ourBal - cClose)), { numFmt: NUM, font: bold });
    row += 2; band(ws, row, 'Adjustment', 9); row++;
    const aFirst = row;
    [['Opening Balance Difference', 4], ['Invoice Difference', 1], ['Payment Difference', 2], ['CN & DN Difference', 3]].forEach(([t, n]) => {
      ws.mergeCells(row, 2, row, 6); set(ws, 'B' + row, t); set(ws, 'I' + row, f('Annexure' + n + '!I7', dVal[n]), { numFmt: NUM }); set(ws, 'J' + row, 'Annexure' + n); row++;
    });
    ws.mergeCells(row, 2, row, 6); set(ws, 'B' + row, 'TOTAL', { font: bold }); set(ws, 'I' + row, f(`SUM(I${aFirst}:I${row - 1})`), { numFmt: NUM, font: bold }); set(ws, 'J' + row, tally('I' + row, 'I' + dRow), { font: bold });
    row += 2; band(ws, row, 'Net Difference Explained', 9); row++;
    const nFirst = row;
    const items = [1, 2, 3, 4].flatMap(n => sum[n]);
    for (const x of items) {
      ws.mergeCells(row, 2, row, 7); set(ws, 'A' + row, x.effect > 0 ? 'Add' : 'Less'); set(ws, 'B' + row, x.label); set(ws, 'I' + row, x.effect, { numFmt: NUM }); set(ws, 'J' + row, 'Annexure' + x.a); row++;
    }
    ws.mergeCells(row, 2, row, 7); set(ws, 'B' + row, 'Rounding off / unexplained'); set(ws, 'I' + row, f(items.length ? `I${dRow}-SUM(I${nFirst}:I${row - 1})` : 'I' + dRow, r2(r.ourBal - cClose - items.reduce((a, x) => a + x.effect, 0))), { numFmt: NUM }); row++;
    ws.mergeCells(row, 2, row, 7); set(ws, 'B' + row, 'TOTAL (= Difference)', { font: bold }); set(ws, 'I' + row, f(`SUM(I${nFirst}:I${row - 1})`), { numFmt: NUM, font: bold }); set(ws, 'J' + row, tally('I' + row, 'I' + dRow), { font: bold });
    row += 2;
    ws.mergeCells(row, 1, row, 10);
    set(ws, 'A' + row, 'Add raises and Less lowers the balance as per ' + cuName + ' to arrive at the balance as per ' + cName + '. Each line is detailed in the annexure named next to it.', { font: { italic: true, color: { argb: 'FF666666' } }, alignment: { wrapText: true } });
    ws.getRow(row).height = 30;

    await saveWorkbook(wb, cuName + ' Reco (document-wise) As on ' + dmy(toDay));
  }

  // two downloads: the standard Add / Less report and the document-wise (Walmart) report
  [['xlsBtn', () => exportExcel()], ['xlsDocBtn', () => exportDocFormat()]].forEach(([id, fn]) => {
    $(id).addEventListener('click', async () => {
      $(id).disabled = true;
      try { await fn(); } catch (e) { busy('Excel export failed: ' + e.message); }
      $(id).disabled = false;
    });
  });

  /* ---------- bulk reco: one SAP export with many customers + many statements ---------- */
  const bk = { sap: [], accts: new Map(), ven: [], results: [] };
  const bbusy = t => { $('bulkBusy').textContent = t || ''; };
  $('bulkBtn').addEventListener('click', () => {
    const show = $('bulk').hidden;
    $('bulk').hidden = !show; $('bulkBtn').setAttribute('aria-expanded', String(show));
    if (show) $('bulk').scrollIntoView({ block: 'start' });
  });

  function splitAccounts() {
    bk.accts = new Map();
    const all = bk.sap.flatMap(p => p.entries.map(e => ({ ...e, file: p.file })));
    for (let i = 0; i < all.length; i++) {
      let a = all[i].account;
      if (!a) { const nx = all.slice(i + 1).find(x => x.account); const pv = all.slice(0, i).reverse().find(x => x.account); a = (nx || pv || {}).account || '(no account)'; }
      if (!bk.accts.has(a)) bk.accts.set(a, { account: a, name: '', entries: [] });
      const g = bk.accts.get(a);
      g.entries.push(all[i]);
      if (!g.name && all[i].name) g.name = all[i].name;
    }
  }
  const STOP = new Set(['pvt', 'private', 'ltd', 'limited', 'the', 'and', 'co', 'company', 'india', 'llp', 'm/s', 'ms', 'enterprises', 'industries', 'traders', 'ledger', 'account', 'statement', 'cp', 'milk', 'food', 'foods', 'products', 'as', 'on', 'of', 'pdf', 'xlsx', 'xls', 'reco', 'final', 'hotel', 'hotels']);
  const words = t => new Set(String(t || '').toLowerCase().replace(/\.[a-z]{3,4}$/, '').split(/[^a-z0-9]+/).filter(w => w.length > 2 && !STOP.has(w) && !/^\d+$/.test(w)));
  function guessAccount(src) {
    const accts = [...bk.accts.values()];
    const hay = src.name + ' ' + (src.parsed.title || '');
    const byNo = accts.find(a => a.account.length >= 4 && hay.includes(a.account));
    if (byNo) return [byNo.account, 'customer code in file name'];
    // our invoice numbers quoted on the statement
    const docs = new Set(); src.parsed.lines.forEach(l => E.docKeys(l.vch + ' ' + l.part + ' ' + (l.raw || '')).forEach(k => docs.add(k)));
    if (docs.size) {
      const sc = accts.map(a => [a, a.entries.reduce((n, e) => n + (docs.has(String(e.docNo).replace(/^0+/, '')) ? 1 : 0), 0)]).sort((x, y) => y[1] - x[1]);
      if (sc[0] && sc[0][1] >= 2 && (!sc[1] || sc[0][1] > 2 * sc[1][1])) return [sc[0][0].account, sc[0][1] + ' of our invoice nos. on it'];
    }
    const w = words(hay);
    let best = null, bs = 0;
    for (const a of accts) { if (!a.name) continue; const aw = words(a.name); let hit = 0; aw.forEach(x => { if (w.has(x)) hit++; }); const sc = aw.size ? hit / aw.size : 0; if (sc > bs) { bs = sc; best = a; } }
    if (best && bs >= 0.5) return [best.account, 'customer name'];
    const vAmts = new Set(src.parsed.lines.filter(l => l.kind !== 'opening').map(l => Math.round(Math.abs((l.dr || 0) - (l.cr || 0)))).filter(x => x > 0));
    const sc = accts.map(a => [a, a.entries.reduce((n, e) => n + (vAmts.has(Math.round(Math.abs(e.amt))) ? 1 : 0), 0)]).sort((x, y) => y[1] - x[1]);
    if (sc[0] && sc[0][1] >= 2 && (!sc[1] || sc[0][1] > sc[1][1])) return [sc[0][0].account, sc[0][1] + ' amounts in common'];
    return ['', 'not found'];
  }
  function pairTwins() {
    const t = v => cleanTitle(v.src.parsed.title || '').toLowerCase();
    for (const v of bk.ven) {
      if (v.acct || !t(v)) continue;
      const twin = bk.ven.find(x => x !== v && x.acct && t(x) === t(v));
      if (twin) { v.acct = twin.acct; v.how = 'same customer as ' + twin.src.name; }
    }
  }
  function bulkCustName(src, acct) {
    const a = bk.accts.get(acct);
    return (a && a.name) || (src.parsed.title && cleanTitle(src.parsed.title)) || src.name.replace(/\.[^.]+$/, '');
  }
  function renderBulkMap() {
    $('bulkSapList').innerHTML = bk.sap.map(p => `<li><span class="nm">${esc(p.file)}</span><span class="meta"><span class="ok">${p.entries.length} lines</span></span></li>`).join('') +
      (bk.accts.size ? `<li><span class="nm">${bk.accts.size} customer accounts found</span></li>` : '');
    const opts = sel => `<option value="">- not paired -</option>` + [...bk.accts.values()].map(a => `<option value="${esc(a.account)}" ${a.account === sel ? 'selected' : ''}>${esc(a.account)}${a.name ? ' ' + esc(a.name) : ''} (${a.entries.length})</option>`).join('');
    $('bulkMap').innerHTML = bk.ven.length ? `<thead><tr><th>Statement</th><th>Lines</th><th>Customer name</th><th>SAP account</th><th>Paired by</th><th></th></tr></thead><tbody>` +
      bk.ven.map((v, i) => `<tr><td>${esc(v.src.name)}</td><td class="n">${v.src.parsed.lines.length}</td><td><input data-bk-name="${i}" value="${esc(v.cuName)}" aria-label="Customer name"></td>
        <td><select data-bk-acct="${i}" aria-label="SAP account">${opts(v.acct)}</select></td><td>${esc(v.how)}</td><td><button class="x" type="button" data-bk-del="${i}" aria-label="Remove">×</button></td></tr>`).join('') + '</tbody>' : '';
    $('bulkRun').disabled = !(bk.accts.size && bk.ven.some(v => v.acct));
  }
  async function bulkAddSap(files) {
    for (const f of files) {
      bbusy('Reading ' + f.name + ' ...');
      try {
        const sheets = await readSheets(f);
        const best = sheets.map(s => E.parseSapRows(s.rows, f.name)).sort((a, b) => b.entries.length - a.entries.length)[0];
        if (!best || !best.entries.length) { bbusy('No SAP line items in ' + f.name); continue; }
        bk.sap.push(best);
      } catch (e) { bbusy('Could not read ' + f.name + ': ' + e.message); }
    }
    splitAccounts();
    bk.ven.forEach(v => { if (!v.manual) { const [a, h] = guessAccount(v.src); v.acct = a; v.how = h; if (!v.nameEdited) v.cuName = bulkCustName(v.src, a); } });
    pairTwins();
    bbusy(''); renderBulkMap();
  }
  async function bulkAddVen(files) {
    for (const f of files) {
      bbusy('Reading ' + f.name + ' ...');
      try {
        const src = await readVenFile(f);
        const [a, h] = bk.accts.size ? guessAccount(src) : ['', 'add the SAP file'];
        bk.ven.push({ src, acct: a, how: h, cuName: bulkCustName(src, a) });
      } catch (e) { bbusy('Could not read ' + f.name + ': ' + e.message); }
    }
    pairTwins();
    bbusy(''); renderBulkMap();
  }
  dropzone($('bulkSapDrop'), $('bulkSapFile'), bulkAddSap);
  dropzone($('bulkVenDrop'), $('bulkVenFile'), bulkAddVen);
  $('bulkMap').addEventListener('change', e => {
    const a = e.target.closest('[data-bk-acct]'), n = e.target.closest('[data-bk-name]');
    if (a) { const v = bk.ven[+a.dataset.bkAcct]; v.acct = a.value; v.how = 'chosen by you'; v.manual = true; if (!v.nameEdited) v.cuName = bulkCustName(v.src, v.acct); renderBulkMap(); }
    if (n) { const v = bk.ven[+n.dataset.bkName]; v.cuName = n.value; v.nameEdited = true; }
  });
  $('bulkMap').addEventListener('click', e => { const d = e.target.closest('[data-bk-del]'); if (d) { bk.ven.splice(+d.dataset.bkDel, 1); renderBulkMap(); } });

  function bulkGroups() {
    const g = new Map();
    for (const v of bk.ven) { if (!v.acct) continue; if (!g.has(v.acct)) g.set(v.acct, []); g.get(v.acct).push(v); }
    return g;
  }
  $('bulkRun').addEventListener('click', () => {
    saveSettings();
    const asOn = $('asOn').value ? E.parseDate($('asOn').value) : null;
    const opt = { tol: Math.max(0, +$('tol').value || 0), windowDays: Math.max(1, +$('win').value || 45), asOn };
    bk.results = [];
    for (const [acct, vs] of bulkGroups()) {
      const a = bk.accts.get(acct);
      const sapPart = { file: 'Account ' + acct, entries: a.entries, warnings: [], account: acct };
      const rg = (() => { let min = null, max = null; a.entries.forEach(e => { const d = e.postDate ?? e.date; if (d == null) return; if (min == null || d < min) min = d; if (max == null || d > max) max = d; }); return min == null ? null : { min, max }; })();
      const vens = vs.map(v => E.finishVendor(E.fillYears(v.src.parsed, rg)));
      try {
        const r = E.reconcile(E.mergeSap([sapPart]), vens, opt);
        bk.results.push({ acct, name: vs[0].cuName, vs, sapPart, r, derived: vens.some(x => x.format === 'invpay') });
      } catch (e) { bk.results.push({ acct, name: vs[0].cuName, vs, error: e.message }); }
    }
    const paired = new Set(bk.results.map(x => x.acct));
    const unpaired = [...bk.accts.keys()].filter(k => !paired.has(k)).length;
    $('bulkRes').innerHTML = `<thead><tr><th>Customer</th><th>Account</th><th class="n">Balance per customer</th><th class="n">Balance per SAP</th><th class="n">Difference</th><th class="n">Items</th><th class="n">Over 90 days</th><th></th></tr></thead><tbody>` +
      bk.results.map((x, i) => {
        if (x.error) return `<tr><td>${esc(x.name)}</td><td>${esc(x.acct)}</td><td colspan="6" class="bad">${esc(x.error)}</td></tr>`;
        const s = E.statement(x.r), items = s.add.concat(s.less), diff = r2(x.r.ourBal - x.r.custBal);
        return `<tr><td>${esc(x.name)}</td><td>${esc(x.acct)}</td><td class="n">${inr(x.r.custBal)}</td><td class="n">${inr(x.r.ourBal)}</td>
          <td class="n ${Math.abs(diff) < 0.01 ? 'ok' : ''}">${inr(diff)}</td><td class="n">${items.length}</td><td class="n">${items.filter(t => t.age != null && t.age > 90).length}</td>
          <td><button class="btn small" type="button" data-bk-open="${i}">Open</button></td></tr>`;
      }).join('') + `</tbody>`;
    bbusy(bk.results.length + ' customer(s) reconciled.' + (unpaired ? ' ' + unpaired + ' SAP account(s) have no statement.' : ''));
    $('bulkXls').disabled = !bk.results.length;
  });
  $('bulkRes').addEventListener('click', e => {
    const b = e.target.closest('[data-bk-open]'); if (!b) return;
    const x = bk.results[+b.dataset.bkOpen];
    st.sap = [{ name: 'Account ' + x.acct + ' (bulk)', sheets: [{ name: 'bulk', n: x.sapPart.entries.length, rows: [] }], on: new Set(['bulk']), parsed: [x.sapPart] }];
    st.ven = x.vs.map(v => v.src);
    st.rem = {};
    $('vName').value = x.name;
    renderLists(); run();
  });
  $('bulkXls').addEventListener('click', async () => {
    $('bulkXls').disabled = true;
    try {
      const wb = new ExcelJS.Workbook(); wb.creator = 'Customer Reco';
      const used = new Set(['bulk summary', 'all open items']);
      const wsum = wb.addWorksheet('Bulk Summary', { views: [{ state: 'frozen', ySplit: 1 }] });
      wsum.columns = [{ width: 40 }, { width: 14 }, { width: 18 }, { width: 18 }, { width: 16 }, { width: 8 }, { width: 10 }, { width: 30 }];
      wsum.addRow(['Customer', 'Account', 'Balance per customer', 'Balance per SAP', 'Difference', 'Items', 'Over 90 days', 'Sheet']).font = bold;
      const ok = bk.results.filter(x => !x.error).map(x => { const s = E.statement(x.r); return { x, items: s.add.concat(s.less), sheet: sheetName(x.name, used) }; });
      for (const { x, items, sheet } of ok) wsum.addRow([x.name, x.acct, x.r.custBal, x.r.ourBal, r2(x.r.ourBal - x.r.custBal), items.length, items.filter(t => t.age != null && t.age > 90).length, sheet]);
      [3, 4, 5].forEach(c => { wsum.getColumn(c).numFmt = NUM; });
      addAgeingSheet(wb, 'All Open Items', ok.flatMap(({ x, items }) => items.map(t => ({ ...t, customer: x.name }))));
      for (const { x, sheet } of ok) addSummarySheet(wb, sheet, { r: x.r, cuName: x.name, cName: companyName(), asOn: fd($('asOn').value ? E.parseDate($('asOn').value) : x.r.refDay), account: x.acct, derived: x.derived });
      const lastDay = ok.reduce((mx, { x }) => (x.r.refDay != null && (mx == null || x.r.refDay > mx) ? x.r.refDay : mx), null);
      await saveWorkbook(wb, 'Bulk Customer Reco As on ' + fd(($('asOn').value && E.parseDate($('asOn').value)) || lastDay || asOnToday()));
    } catch (e) { bbusy('Excel export failed: ' + e.message); }
    $('bulkXls').disabled = false;
  });
  function asOnToday() { const t = new Date(); return E.dayNum(t.getFullYear(), t.getMonth(), t.getDate()); }

  /* ---------- install as Chrome app ---------- */
  let deferred = null, installed = false;
  const ib = $('installBtn');
  const standalone = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
  const setInstalled = () => { installed = true; deferred = null; ib.textContent = 'Installed ✓'; ib.classList.remove('primary'); };
  if (standalone() || location.protocol === 'chrome-extension:') ib.hidden = true;
  addEventListener('beforeinstallprompt', e => { e.preventDefault(); deferred = e; installed = false; ib.textContent = 'Install app'; ib.classList.add('primary'); });
  addEventListener('appinstalled', setInstalled);
  if (navigator.getInstalledRelatedApps) navigator.getInstalledRelatedApps().then(a => { if (a.length) setInstalled(); }).catch(() => { });
  function installHelp(title, html) { $('installTitle').textContent = title; $('installBody').innerHTML = html; $('installDlg').showModal(); }
  $('installClose').addEventListener('click', () => $('installDlg').close());
  ib.addEventListener('click', async () => {
    if (deferred) {
      deferred.prompt();
      const choice = await deferred.userChoice;
      deferred = null;
      if (choice.outcome === 'accepted') setInstalled();
      return;
    }
    if (installed) {
      installHelp('Customer Reco is installed', '<p>Open it from the <b>Start menu</b> or desktop (search "Customer Reco"), or click <b>Open in app</b> in Chrome\'s address bar.</p><p>To remove it: open the app, click the three dots at its top right, then <b>Uninstall Customer Reco</b>.</p>');
      return;
    }
    installHelp('Install Customer Reco', '<p>In Chrome, click the <b>install icon</b> at the right end of the address bar, or open the three-dot menu → <b>Cast, save and share</b> → <b>Install page as app</b>.</p><p>If you see <b>Open in app</b> in the address bar, it is already installed on this computer.</p>');
  });
  if ('serviceWorker' in navigator && /^https?:/.test(location.protocol)) navigator.serviceWorker.register('sw.js').catch(() => { });

  loadSettings();
  renderLists();
  if (!window.XLSX || !window.pdfjsLib || !window.ExcelJS) busy('A library in the lib folder did not load: reinstall the app files.');
}
