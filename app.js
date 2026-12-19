/* Vendor Reco - UI, file reading and Excel export. Matching lives in engine.js. */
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

  const KINDS = { invoice: 'Invoice', payment: 'Payment', cn: 'Credit note', dn: 'Debit note', tds: 'TDS', refund: 'Paid to us', ourSale: 'Their purchase', opening: 'Opening' };
  const st = { sap: [], ven: [], result: null, rem: {}, uid: 0, tab: 'stmt' };

  /* ---------- settings ---------- */
  const SKEY = 'vreco.settings';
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
        if (!best || !best.n) { flash('No SAP line items found in ' + f.name + '. The sheet needs a header row with "Document Number" and "Amount in Local Currency".'); continue; }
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

  function tagLines(res) { res.lines.forEach(l => { if (!l.uid) l.uid = 'L' + (++st.uid); }); return res; }

  async function addVen(files) {
    for (const f of files) {
      busy('Reading ' + f.name + ' ...');
      try {
        let src;
        if (isPdf(f)) {
          const pages = await readPdf(f);
          src = { name: f.name, type: 'pdf', parsed: tagLines(E.parseVendorPdf(pages, f.name)) };
        } else {
          const sheets = await readSheets(f);
          const tries = sheets.map(s => ({ s, p: E.parseVendorRows(s.rows, f.name) })).sort((a, b) => b.p.lines.length - a.p.lines.length);
          src = { name: f.name, type: 'sheet', sheets, sheet: tries[0].s.name };
          // a hand-kept sheet of invoices and payments received (no running balance) is read as such
          const ip = E.parseVendorInvPay(sheets, f.name);
          const ledgerN = tries[0].p.lines.length;
          src.mode = ip.lines.length && !ip.ledgerLike && (!ledgerN || ip.lines.length > ledgerN) ? 'invpay' : 'ledger';
          src.parsed = tagLines(src.mode === 'invpay' ? ip : tries[0].p);
        }
        st.ven.push(src);
        if (!$('vName').value && src.parsed.title) $('vName').value = cleanTitle(src.parsed.title);
      } catch (e) { flash('Could not read ' + f.name + ': ' + e.message); }
    }
    if (!$('vName').value && st.ven[0]) $('vName').value = st.ven[0].name.replace(/\.[^.]+$/, '');
    busy(''); renderLists(); dirty();
  }
  const cleanTitle = t => t.replace(/\s*-?\s*\(\s*\d{4}\s*-\s*\d{2,4}\s*\)\s*$/, '').replace(/\s+/g, ' ').trim();

  function manualSource() {
    let src = st.ven.find(v => v.type === 'manual');
    if (!src) {
      src = { name: 'Entered by hand', type: 'manual', parsed: { file: 'Entered by hand', lines: [], warnings: [], statedClosing: null, title: '' } };
      st.ven.push(src);
    }
    return src;
  }

  /* ---------- file lists ---------- */
  function renderLists() {
    $('sapList').innerHTML = st.sap.map((s, i) => {
      const usable = s.sheets.filter(x => x.n);
      const n = s.parsed.reduce((a, p) => a + p.entries.length, 0);
      const sheetsUi = usable.length > 1 ? usable.map(x => `<label><input type="checkbox" data-sap-sheet="${i}" value="${esc(x.name)}" ${s.on.has(x.name) ? 'checked' : ''}> ${esc(x.name)} (${x.n})</label>`).join('') : `<span>Sheet ${esc(usable[0]?.name)}</span>`;
      return `<li><span class="nm">${esc(s.name)}</span><button class="x" type="button" data-del-sap="${i}" aria-label="Remove ${esc(s.name)}">×</button>
        <span class="meta"><span class="ok">${n} lines</span>${sheetsUi}</span></li>`;
    }).join('');
    $('venList').innerHTML = st.ven.map((v, i) => {
      const p = v.parsed;
      E.finishVendor(p);
      const n = p.lines.length;
      let chk;
      if (v.type === 'manual') chk = `<label>Vendor closing <input type="number" step="0.01" data-man-close value="${p.statedClosing == null ? '' : Math.abs(p.statedClosing)}" style="width:9em"></label>
          <select data-man-side><option value="dr" ${p.statedClosing != null && p.statedClosing < 0 ? '' : 'selected'}>Dr</option><option value="cr" ${p.statedClosing != null && p.statedClosing < 0 ? 'selected' : ''}>Cr</option></select>`;
      else if (!n) chk = '<span class="bad">No lines read. Scanned? Enter them by hand.</span>';
      else if (p.format === 'invpay') {
        const t = E.invPayTotals(p.lines);
        chk = `<span class="ok">Balancing figure ${inr(Math.abs(t.closing))} ${t.closing >= 0 ? 'Dr' : 'Cr'}</span><span>= ${t.open ? 'opening ' + inr(t.open) + ' + ' : ''}invoices ${inr(t.inv)} − payments received ${inr(t.pay)}</span>` +
          (p.check === 'diff' ? `<span class="bad">vendor's sheet shows ${inr(p.statedClosing)}</span>` : p.check === 'ok' ? '<span class="ok">agrees with vendor\'s balance</span>' : '');
      }
      else if (p.check === 'ok') chk = `<span class="ok">Closing ${inr(Math.abs(p.computedClosing))} ${p.computedClosing >= 0 ? 'Dr' : 'Cr'} agrees with statement</span>`;
      else if (p.check === 'diff') chk = `<span class="bad">Read ${inr(p.computedClosing)} vs statement ${inr(p.statedClosing)}: check Vendor lines</span>`;
      else chk = `<span class="warn">Closing ${inr(Math.abs(p.computedClosing))} ${p.computedClosing >= 0 ? 'Dr' : 'Cr'} (no printed total to check)</span>`;
      const modeUi = v.type === 'sheet' ? `<select data-ven-mode="${i}" aria-label="Read as"><option value="ledger" ${v.mode !== 'invpay' ? 'selected' : ''}>Ledger (Dr / Cr)</option><option value="invpay" ${v.mode === 'invpay' ? 'selected' : ''}>Invoices &amp; payments received</option></select>` : '';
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
  function run() {
    saveSettings();
    busy('Matching ...');
    const sapRes = E.mergeSap(st.sap.flatMap(s => s.parsed));
    const vens = st.ven.map(v => E.finishVendor(v.parsed));
    let n = 0;
    vens.forEach(v => v.lines.forEach(l => { l.id = 'V' + (++n); }));
    const asOn = $('asOn').value ? E.parseDate($('asOn').value) : null;
    st.result = E.reconcile(sapRes, vens, { tol: Math.max(0, +$('tol').value || 0), windowDays: Math.max(1, +$('win').value || 45), asOn });
    st.sapRes = sapRes; st.vens = vens;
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
  const vendorName = () => $('vName').value.trim() || 'Vendor';
  // a vendor statement kept as invoices + payments received has no balance of its own: ours is the balancing figure
  const derivedNote = () => (st.vens && st.vens.some(v => v.format === 'invpay') ? ' (balancing figure: invoices less payments received)' : '');
  const companyName = () => $('cName').value.trim() || 'our books';
  function asOnDay() {
    if ($('asOn').value) return E.parseDate($('asOn').value);
    const r = st.result; let mx = null;
    r.V.forEach(l => { if (l.date != null && (mx == null || l.date > mx)) mx = l.date; });
    if (mx == null) r.S.forEach(e => { const d = e.postDate ?? e.date; if (d != null && (mx == null || d > mx)) mx = d; });
    return mx;
  }
  const vSide = b => (b >= 0 ? 'Dr' : 'Cr');   // vendor-sense balance: + = vendor's Dr = payable by us
  const oSide = a => (a <= 0 ? 'Cr' : 'Dr');   // SAP sum: - = credit = payable
  function status(m, isVen, l) {
    if (isVen && l && l.tdsOf) return ['TDS', 't-tds'];
    if (!m) return ['Open', 't-open'];
    return { exact: ['Matched', 't-ok'], round: ['Rounding', 't-ok'], tds: ['TDS', 't-tds'], amtdiff: ['Differs', 't-mid'], opening: ['Opening', 't-mid'] }[m.type] || ['Matched', 't-ok'];
  }
  function allocations(r) {
    const asPer = new Map();
    for (const m of r.matches) {
      if (!m.s.length) continue;
      const sumV = m.v.reduce((a, l) => a + l.v, 0);
      if (m.how === 'internal') { m.s.forEach(e => asPer.set(e.id, 0)); continue; }
      if (m.how === 'opening') { m.s.forEach((e, i) => asPer.set(e.id, i === 0 ? r2(sumV) : 0)); continue; }
      let rem = sumV;
      m.s.forEach((e, i) => { if (i < m.s.length - 1) { asPer.set(e.id, -e.amt); rem += e.amt; } else asPer.set(e.id, r2(rem)); });
    }
    return asPer;
  }
  const sKey = e => 'S|' + e.file + '|' + e.row;
  const remS = e => st.rem[sKey(e)] ?? E.sapRemark(e);
  const remV = l => st.rem['V|' + l.uid] ?? E.venRemark(l);
  const vendorOnly = r => r.V.filter(l => !l.m || !l.m.s.length);

  /* ---------- render ---------- */
  function render() {
    const r = st.result;
    const s = E.statement(r);
    const n = s.add.length + s.less.length;
    const diff = r2(r.vendorBal - r.ourBalVendorSense);
    $('headline').textContent = Math.abs(diff) < 0.01 && !n ? 'Balances agree, nothing to reconcile'
      : Math.abs(diff) < 0.01 ? 'Balances agree after ' + n + ' offsetting item' + (n > 1 ? 's' : '')
        : 'Difference of ₹' + inr(Math.abs(diff)) + ' explained by ' + n + ' item' + (n === 1 ? '' : 's');
    $('subline').textContent = vendorName() + ' · as on ' + fd(asOnDay()) + ' · ' + r.stats.sapMatched + ' of ' + r.stats.sapLines + ' SAP lines matched';
    const notes = [];
    st.vens.forEach(v => {
      if (v.check === 'diff') notes.push(['err', v.file + ': lines read add up to ' + inr(v.computedClosing) + ' but the statement shows ' + inr(v.statedClosing) + '. Correct the lines on the Vendor lines tab before relying on this.']);
      v.warnings.forEach(w => notes.push(['', v.file + ': ' + w]));
    });
    st.sapRes.warnings.forEach(w => notes.push(['', w]));
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) notes.push(['', clr.length + ' SAP clearing entr' + (clr.length === 1 ? 'y' : 'ies') + ' (net nil) left out of the reco: listed on the Checks tab.']);
    if (r.stats.excluded.sap || r.stats.excluded.ven) notes.push(['', 'Left out after the as-on date: ' + r.stats.excluded.sap + ' SAP and ' + r.stats.excluded.ven + ' vendor lines.']);
    $('notices').innerHTML = notes.map(([c, t]) => `<div class="notice ${c}">${esc(t)}</div>`).join('');
    const vb = r.vendorBal, ob = r.ourBal;
    $('figs').innerHTML = [
      ['Balance per ' + vendorName(), inr(Math.abs(vb)) + ' ' + vSide(vb), vb >= 0 ? 'they show we owe them' : 'they show an advance from us'],
      ['Balance per our books (SAP)', inr(Math.abs(ob)) + ' ' + oSide(ob), ob <= 0 ? 'payable to vendor' : 'advance / debit balance'],
      ['Difference', inr(Math.abs(diff)), n + ' reconciling item' + (n === 1 ? '' : 's'), true],
      ['Open lines', (r.stats.sapOpen) + ' ours · ' + r.stats.venOpen + ' theirs', r.matches.length + ' matches made']
    ].map(([a, b, c, hl]) => `<div class="fig${hl ? ' hl' : ''}"><span>${esc(a)}</span><b>${esc(b)}</b><small>${esc(c)}</small></div>`).join('');
    renderStmt(); renderOurs(); renderVen(); renderChecks();
    showTab(st.tab);
  }

  function renderStmt() {
    const r = st.result, s = E.statement(r);
    const vb = r.vendorBal, addT = r2(s.add.reduce((a, x) => a + x.amount, 0)), lessT = r2(s.less.reduce((a, x) => a + x.amount, 0));
    const ours = r2(vb + addT - lessT);
    const line = x => `<tr><td>${esc(x.label)}</td><td>${esc(x.ref)}</td><td>${fd(x.date)}</td><td class="n">${inr(x.amount)}</td><td></td></tr>`;
    $('stmtTbl').innerHTML = `<thead><tr><th>Particulars</th><th>Reference</th><th>Date</th><th class="n">Amount ₹</th><th class="n">Total ₹</th></tr></thead><tbody>
      <tr class="big"><td>Closing balance as per ${esc(vendorName())}${derivedNote() ? `<br><small style="font-weight:400;font-size:13px;color:var(--mute)">${esc(derivedNote().trim())}</small>` : ''}</td><td>${vSide(vb)}</td><td></td><td></td><td class="n">${inr(vb)}</td></tr>
      <tr class="sec"><td colspan="5">Add</td></tr>${s.add.map(line).join('') || '<tr><td colspan="5">Nil</td></tr>'}
      <tr class="tot"><td>Total additions</td><td></td><td></td><td></td><td class="n">${inr(addT)}</td></tr>
      <tr class="sec less"><td colspan="5">Less</td></tr>${s.less.map(line).join('') || '<tr><td colspan="5">Nil</td></tr>'}
      <tr class="tot"><td>Total deductions</td><td></td><td></td><td></td><td class="n">${inr(lessT)}</td></tr>
      <tr class="big"><td>Closing balance as per ${esc(companyName())}</td><td>${ours >= 0 ? 'Cr in our books' : 'Dr in our books'}</td><td></td><td></td><td class="n">${inr(ours)}</td></tr>
      <tr><td>Balance in SAP (vendor ledger)</td><td>${oSide(r.ourBal)}</td><td></td><td></td><td class="n">${inr(r.ourBalVendorSense)}</td></tr>
      <tr class="tot"><td>Differences</td><td></td><td></td><td></td><td class="n">${inr(r2(ours - r.ourBalVendorSense))}</td></tr></tbody>`;
  }

  function renderOurs() {
    const r = st.result, asPer = allocations(r);
    const q = $('qOurs').value.trim().toLowerCase(), openOnly = $('openOurs').checked;
    const rows = r.S.filter(e => (!openOnly || !e.m) && (!q || [e.docNo, e.docType, e.ref, e.text, remS(e)].join(' ').toLowerCase().includes(q)));
    $('oursTbl').innerHTML = `<thead><tr><th>Document</th><th>Type</th><th>Doc date</th><th>Reference</th><th>Text</th><th class="n">Amount</th><th class="n">TDS</th><th class="n">As per Vendor</th><th class="n">Diff.</th><th>Status</th><th>Remarks</th><th>Vendor entry</th></tr></thead><tbody>` +
      rows.map(e => {
        const av = asPer.has(e.id) ? asPer.get(e.id) : 0;
        const [t, c] = status(e.m, false);
        const k = sKey(e), vv = e.m ? e.m.v.map(l => (l.vch || l.part.slice(0, 18)) + ' ' + fd(l.date)).join(', ') : '';
        return `<tr><td>${esc(e.docNo)}</td><td>${esc(e.docType)}</td><td>${fd(e.date)}</td><td>${esc(e.ref)}</td><td>${esc(e.text)}</td>
          <td class="n">${inr(e.amt)}</td><td class="n">${e.wht ? inr(e.wht) : ''}</td><td class="n">${inr(av)}</td><td class="n">${inr(r2(e.amt + av))}</td>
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
    const kindOpts = sel => `<option value="">Auto</option>` + Object.entries(KINDS).map(([k, t]) => `<option value="${k}" ${sel === k ? 'selected' : ''}>${t}</option>`).join('');
    $('venTbl').innerHTML = `<thead><tr><th>Statement</th><th>Date</th><th>Particulars</th><th>Vch type</th><th>Vch no.</th><th class="n">Debit</th><th class="n">Credit</th><th>Read as</th><th>Status</th><th>Remarks</th><th>Our document</th><th></th></tr></thead><tbody>` +
      rows.map(([v, si, l, rl]) => {
        const [t, c] = rl ? status(rl.m, true, rl) : ['Not run', 't-mid'];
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
    const rowsV = st.vens.map(v => `<tr><td>${esc(v.file)}</td><td class="n">${v.lines.length}</td><td class="n">${inr(v.lines.filter(l => l.kind === 'opening').reduce((a, l) => a + l.v, 0))}</td>
      <td class="n">${inr(v.computedClosing)}</td><td class="n">${v.statedClosing == null ? '-' : inr(v.statedClosing)}</td>
      <td>${v.check === 'ok' ? '<span class="ok">Agrees</span>' : v.check === 'diff' ? '<span class="bad">Does not agree</span>' : '<span class="warn">No printed closing</span>'}</td></tr>`).join('');
    const rowsS = st.sap.flatMap(s => s.parsed).map(p => `<tr><td>${esc(p.file)}</td><td class="n">${p.entries.length}</td><td class="n">${inr(p.entries.reduce((a, e) => a + e.amt, 0))}</td><td>${esc(p.account)}</td></tr>`).join('');
    const kinds = {};
    r.matches.forEach(m => { kinds[m.how] = (kinds[m.how] || 0) + 1; });
    const HOW = { opening: 'Opening balances', internal: 'Transfers between our accounts', reference: 'By invoice / note number', amount: 'By amount and date', 'tds-rate': 'Difference = standard TDS rate', group: 'Several lines vs one entry', combined: 'Combined payments (sum of 2-4)', 'amount-late': 'Unique amount, booked late' };
    $('checks').innerHTML = `<h3>Vendor statements read</h3><div class="scroll"><table><thead><tr><th>File</th><th class="n">Lines</th><th class="n">Opening (Dr +)</th><th class="n">Closing read</th><th class="n">Closing printed</th><th>Check</th></tr></thead><tbody>${rowsV}</tbody></table></div>
      <h3 style="margin-top:22px">SAP lines read</h3><div class="scroll"><table><thead><tr><th>Source</th><th class="n">Lines</th><th class="n">Balance (Cr -)</th><th>Account</th></tr></thead><tbody>${rowsS}</tbody></table></div>
      ${(r.stats.excluded.clearing || []).length ? `<h3 style="margin-top:22px">SAP clearing entries left out (net nil)</h3><div class="scroll"><table><thead><tr><th>Document</th><th>Type</th><th>Posting date</th><th>Sp. G/L</th><th class="n">Amount</th><th>Text</th></tr></thead><tbody>${r.stats.excluded.clearing.map(e => `<tr><td>${esc(e.docNo)}</td><td>${esc(e.docType)}</td><td>${fd(e.postDate ?? e.date)}</td><td>${esc(e.sgl)}</td><td class="n">${inr(e.amt)}</td><td>${esc(e.text)}</td></tr>`).join('')}</tbody></table></div>` : ''}
      <h3 style="margin-top:22px">How matches were made</h3><div class="scroll"><table><tbody>${Object.entries(kinds).map(([k, n]) => `<tr><td>${esc(HOW[k] || k)}</td><td class="n">${n}</td></tr>`).join('')}</tbody></table></div>
      <p class="help">Proof: balance per vendor + additions - deductions = balance per SAP; unexplained ${inr(r.unexplained)}.</p>`;
  }

  /* ---------- tabs & filters ---------- */
  function showTab(t) {
    st.tab = t;
    document.querySelectorAll('.tabs [role=tab]').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === t)));
    ['stmt', 'ours', 'ven', 'chk'].forEach(k => { $('pane-' + k).hidden = k !== t; });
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
  });
  const findLine = uid => { for (const v of st.ven) { const i = v.parsed.lines.findIndex(l => l.uid === uid); if (i >= 0) return [v, i]; } return [null, -1]; };
  $('venTbl').addEventListener('change', e => {
    const f = e.target.dataset.f; if (!f) return;
    const [v, i] = findLine(e.target.closest('tr').dataset.uid); if (!v) return;
    const l = v.parsed.lines[i], val = e.target.value;
    if (f === 'date') { const d = E.parseDate(val); if (d != null) l.date = d; else e.target.value = fd(l.date); }
    else if (f === 'dr' || f === 'cr') l[f] = Math.abs(E.parseAmount(val) || 0);
    else if (f === 'kindSet') l.kindSet = val || undefined;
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
    p.lines.push({ uid: 'L' + (++st.uid), date: asOnDayOrToday(), part: '', vtype: '', vch: '', dr: 0, cr: 0, kind: '' });
    renderLists(); renderVen(); dirty();
    const last = $('venTbl').querySelector('tbody tr:last-child input[data-f=part]'); if (last) last.focus();
  });
  function asOnDayOrToday() { const t = new Date(); return E.dayNum(t.getFullYear(), t.getMonth(), t.getDate()); }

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
  async function exportExcel() {
    const r = st.result, s = E.statement(r), asPer = allocations(r);
    const vName = vendorName(), cName = companyName(), asOn = fd(asOnDay());
    const NUM = '#,##0.00;[Red]-#,##0.00', DATE = 'dd.mm.yyyy';
    const dt = n => (n == null ? null : new Date(n * 864e5));
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Vendor Reco';
    const bold = { bold: true };

    // Summary
    const ws = wb.addWorksheet('Summary', { views: [{ showGridLines: false }] });
    ws.columns = [{ width: 3 }, { width: 12 }, { width: 62 }, { width: 22 }, { width: 18 }, { width: 18 }];
    ws.getCell('B2').value = 'Vendor Ledger Reconciliation As on ' + asOn; ws.getCell('B2').font = { bold: true, size: 14 };
    const acct = st.sapRes.account ? ' (Vendor code ' + st.sapRes.account + ')' : '';
    ws.getCell('B3').value = vName + acct + '  vs  ' + cName;
    let row = 5;
    ws.getCell('C' + row).value = 'Closing Balance As per ' + vName + derivedNote(); ws.getCell('D' + row).value = vSide(r.vendorBal); ws.getCell('F' + row).value = r.vendorBal;
    ws.getRow(row).font = bold;
    const startRow = row;
    const block = (title, items) => {
      row += 2; ws.getCell('C' + row).value = title; ws.getCell('C' + row).font = bold;
      const first = row + 1;
      for (const it of items) { row++; ws.getCell('B' + row).value = dt(it.date); ws.getCell('C' + row).value = it.label; ws.getCell('D' + row).value = it.ref || null; ws.getCell('E' + row).value = it.amount; }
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
    const ours = r2(r.vendorBal + s.add.reduce((a, x) => a + x.amount, 0) - s.less.reduce((a, x) => a + x.amount, 0));
    const ourRow = row;
    ws.getCell('C' + row).value = 'Closing Balance As per ' + cName; ws.getCell('D' + row).value = ours >= 0 ? 'Cr' : 'Dr';
    ws.getCell('F' + row).value = { formula: `F${startRow}+F${addTot}-F${lessTot}`, result: ours }; ws.getRow(row).font = bold;
    row++;
    ws.getCell('C' + row).value = 'Balance as per SAP vendor ledger (Cr = payable)'; ws.getCell('D' + row).value = oSide(r.ourBal); ws.getCell('F' + row).value = r.ourBalVendorSense;
    row += 2;
    ws.getCell('C' + row).value = 'Differences'; ws.getCell('F' + row).value = { formula: `F${ourRow}-F${row - 2}`, result: r2(ours - r.ourBalVendorSense) }; ws.getRow(row).font = bold;
    ws.getColumn(2).numFmt = DATE; ws.getColumn(5).numFmt = NUM; ws.getColumn(6).numFmt = NUM;
    row += 2;
    ws.getCell('C' + row).value = 'Signs: vendor balance Dr (+) = amount we owe as per the vendor. "Add" raises and "Less" lowers it to arrive at our books.';
    ws.getCell('C' + row).font = { italic: true, color: { argb: 'FF666666' } };

    // Ledger
    const wl = wb.addWorksheet(asOn ? 'Ledger As on ' + asOn : 'Ledger',{ views: [{ state: 'frozen', ySplit: 1 }] });
    const H = ['Account', 'Document Number', 'Document type', 'Document Date', 'Posting Date', 'Special G/L Ind.', 'Amount in Local Currency', 'Withholding Tax Amt', 'Clearing Document', 'Text', 'Reference', 'As Per Vendor', 'Diff.', 'Remarks', 'Vendor Date', 'Vendor Vch No.', 'Source'];
    wl.addRow(H).font = bold;
    [11, 13, 8, 12, 12, 7, 16, 12, 13, 34, 20, 16, 14, 52, 12, 20, 24].forEach((w, i) => { wl.getColumn(i + 1).width = w; });
    let rn = 1;
    for (const e of r.S) {
      rn++;
      const av = asPer.get(e.id) ?? 0, vl = e.m ? e.m.v : [];
      wl.addRow([e.account || null, e.docNo || (e.kind === 'opening' ? 'Opening' : null), e.docType || null, dt(e.docDate), dt(e.postDate), e.sgl || null, e.amt, e.wht || 0, e.clearing || null, e.text || null, e.ref || (e.kind === 'opening' ? 'Opening' : null),
        av, { formula: `G${rn}+L${rn}`, result: r2(e.amt + av) }, remS(e), dt(vl[0]?.date), vl.map(l => l.vch).filter(Boolean).join(', ') || null, e.file]);
    }
    for (const l of vendorOnly(r)) {
      rn++;
      wl.addRow([null, null, null, null, null, null, null, null, null, l.part || null, l.vch || (l.kind === 'tds' ? 'TDS' : null), l.v, { formula: `G${rn}+L${rn}`, result: l.v }, remV(l), dt(l.date), l.vch || null, l.file]);
    }
    rn++;
    const tr = wl.addRow(['', 'Total', null, null, null, null, { formula: `SUM(G2:G${rn - 1})` }, { formula: `SUM(H2:H${rn - 1})` }, null, null, null, { formula: `SUM(L2:L${rn - 1})` }, { formula: `SUM(M2:M${rn - 1})` }]);
    tr.font = bold;
    ['D', 'E', 'O'].forEach(c => { wl.getColumn(c).numFmt = DATE; });
    ['G', 'H', 'L', 'M'].forEach(c => { wl.getColumn(c).numFmt = NUM; });
    wl.autoFilter = { from: 'A1', to: 'Q1' };
    r.S.forEach((e, i) => { if (!e.m) wl.getRow(i + 2).getCell(14).font = { color: { argb: 'FFC0392B' } }; });

    // Vendor ledger as read
    const wv = wb.addWorksheet('Vendor Ledger', { views: [{ state: 'frozen', ySplit: 1 }] });
    wv.addRow(['Statement', 'Date', 'Particulars', 'Vch Type', 'Vch No.', 'Debit', 'Credit', 'Read as', 'Status', 'Remarks', 'Our Document(s)']).font = bold;
    [24, 12, 40, 14, 20, 15, 15, 13, 10, 48, 24].forEach((w, i) => { wv.getColumn(i + 1).width = w; });
    for (const l of r.V) wv.addRow([l.file, dt(l.date), l.part, l.vtype || null, l.vch || null, l.dr || null, l.cr || null, KINDS[l.kind] || l.kind, status(l.m, true, l)[0], remV(l), l.m ? l.m.s.map(e => e.docNo).join(', ') : null]);
    wv.getColumn(2).numFmt = DATE; wv.getColumn(6).numFmt = NUM; wv.getColumn(7).numFmt = NUM;
    wv.autoFilter = { from: 'A1', to: 'K1' };

    // Checks
    const wc = wb.addWorksheet('Checks');
    wc.columns = [{ width: 44 }, { width: 18 }, { width: 18 }, { width: 18 }];
    wc.addRow(['Vendor statement', 'Lines', 'Closing read', 'Closing printed']).font = bold;
    st.vens.forEach(v => wc.addRow([v.file, v.lines.length, v.computedClosing, v.statedClosing]));
    st.vens.filter(v => v.format === 'invpay').forEach(v => {
      const t = E.invPayTotals(v.lines);
      wc.addRow([]);
      wc.addRow(['Balancing figure - ' + v.file]).font = bold;
      wc.addRow(['Opening balance', null, t.open]);
      wc.addRow(['Add: Invoices raised by vendor', null, t.inv]);
      wc.addRow(['Less: Payments received by vendor', null, t.pay]);
      const n = wc.rowCount;
      wc.addRow(['Closing balance as per vendor (derived)', null, { formula: `C${n - 2}+C${n - 1}-C${n}`, result: t.closing }]).font = bold;
    });
    wc.addRow([]);
    wc.addRow(['SAP source', 'Lines', 'Balance']).font = bold;
    st.sap.flatMap(x => x.parsed).forEach(p => wc.addRow([p.file, p.entries.length, r2(p.entries.reduce((a, e) => a + e.amt, 0))]));
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) {
      wc.addRow([]);
      wc.addRow(['SAP clearing entries left out of the reco (net nil)', 'Document', 'Amount', 'Posting date']).font = bold;
      clr.forEach(e => { const x = wc.addRow([(e.docType ? e.docType + ' ' : '') + (e.sgl ? '[' + e.sgl + '] ' : '') + (e.text || ''), e.docNo, e.amt, dt(e.postDate ?? e.date)]); x.getCell(4).numFmt = DATE; });
    }
    wc.getColumn(3).numFmt = NUM; wc.eachRow(x => { if (!(x.getCell(4).value instanceof Date)) x.getCell(4).numFmt = NUM; });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (vName + ' As on ' + asOn).replace(/[\\/:*?"<>|]+/g, ' ').trim() + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
  $('xlsBtn').addEventListener('click', async () => {
    $('xlsBtn').disabled = true;
    try { await exportExcel(); } catch (e) { busy('Excel export failed: ' + e.message); }
    $('xlsBtn').disabled = false;
  });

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
      installHelp('Vendor Reco is installed', '<p>Open it from the <b>Start menu</b> or desktop (search "Vendor Reco"), or click <b>Open in app</b> in Chrome\'s address bar.</p><p>To remove it: open the app, click the three dots at its top right, then <b>Uninstall Vendor Reco</b>.</p>');
      return;
    }
    installHelp('Install Vendor Reco', '<p>In Chrome, click the <b>install icon</b> at the right end of the address bar, or open the three-dot menu → <b>Cast, save and share</b> → <b>Install page as app</b>.</p><p>If you see <b>Open in app</b> in the address bar, it is already installed on this computer.</p>');
  });
  if ('serviceWorker' in navigator && /^https?:/.test(location.protocol)) navigator.serviceWorker.register('sw.js').catch(() => { });

  loadSettings();
  renderLists();
  if (!window.XLSX || !window.pdfjsLib || !window.ExcelJS) busy('A library in the lib folder did not load: reinstall the app files.');
}
