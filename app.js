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
    const buf = await file.arrayBuffer(), b = new Uint8Array(buf.slice(0, 5));
    // CSV / text exports: keep cells as text, else 05-06-2026 would be taken as 6 May
    const excel = (b[0] === 0x50 && b[1] === 0x4B) || (b[0] === 0xD0 && b[1] === 0xCF) || String.fromCharCode(...b) === '<?xml';
    const wb = XLSX.read(buf, { type: 'array', cellDates: true, raw: !excel });
    return wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true }) }));
  }
  /* text recognition for pages that are only a picture (scans, "Microsoft Print to PDF" of an image); runs on this computer */
  let ocrWorker = null;
  function getOcr() {
    if (!window.Tesseract) throw new Error('the text recognition files (lib/ocr) did not load');
    const u = p => new URL('lib/ocr/' + p, location.href).href;
    if (!ocrWorker) {
      ocrWorker = Tesseract.createWorker('eng', 1, { workerPath: u('worker.min.js'), corePath: u('tesseract-core-simd-lstm.wasm.js'), langPath: u('').replace(/\/$/, ''), workerBlobURL: false, cacheMethod: 'none' })
        .then(async w => { await w.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' }); return w; });
      ocrWorker.catch(() => { ocrWorker = null; });
    }
    return ocrWorker;
  }
  async function ocrPage(page) {
    const base = page.getViewport({ scale: 1 }), k = Math.min(300 / 72, 5000 / Math.max(base.width, base.height));
    const vp = page.getViewport({ scale: k }), cv = document.createElement('canvas');
    cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height);
    await page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
    const { data } = await (await getOcr()).recognize(cv, {}, { blocks: true });
    cv.width = cv.height = 0;
    return E.ocrItems(data.blocks, k);
  }
  async function readPdf(file) {
    const doc = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false }).promise;
    const pages = [];
    pages.ocr = 0;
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
      if (!pages[p - 1].items.length) {
        busy('Reading ' + file.name + ' (a picture, so its text is being recognised: page ' + p + ' of ' + doc.numPages + ') ...');
        pages[p - 1].items = await ocrPage(page);
        if (pages[p - 1].items.length) pages.ocr++;
      }
    }
    return pages;
  }
  const isPdf = f => /\.pdf$/i.test(f.name) || f.type === 'application/pdf';

  async function addSap(files) {
    let msg = '';
    for (const f of files) {
      busy('Reading ' + f.name + ' ...');
      try {
        const src = await readBook(f);
        if (!src.sheets.some(s => s.rows.some(r => r && r.length))) { msg = f.name + ' has no readable text (scanned?). Export the ledger from Tally / SAP to Excel or PDF instead.'; continue; }
        if (!src.parsed.some(p => p.entries.length)) msg = 'The columns of ' + f.name + ' were not recognised: click "Choose columns" next to it.';
        st.sap.push(src);
      } catch (e) { msg = 'Could not read ' + f.name + ': ' + e.message; }
    }
    busy(msg); renderLists(); dirty();
  }
  // one file of our books: SAP line items, a Tally / Busy / other ledger, or invoices + payments; Excel, CSV or PDF
  async function readBook(f) {
    let sheets, ocr = 0;
    if (isPdf(f)) { const pages = await readPdf(f); ocr = pages.ocr; sheets = [{ name: 'PDF', pages, rows: E.pdfTableRows(pages) }]; } else sheets = await readSheets(f);
    const src = { name: f.name, sheets, ocr, on: new Set(), mode: 'auto', swap: false };
    pickSheets(src);
    return src;
  }
  const FMT = { sap: 'SAP line items', ledger: 'Ledger (Tally, Busy, any Dr / Cr)', invpay: 'Invoices & payments made' };
  const parseSheet = (src, s, name) => E.parseBooks({ rows: s.rows, pages: s.pages, sheets: [{ name: s.name, rows: s.rows }] }, name || src.name, { mode: src.mode, swap: src.swap, fix: s.fix });
  function pickSheets(src) {
    src.sheets.forEach(s => { const p = parseSheet(src, s); s.n = p.entries.length; s.fmt = p.format; });
    // SAP line items first, then a ledger, then lists of invoices / payments (often on separate sheets)
    const rank = { sap: 0, ledger: 1, invpay: 2 };
    const best = src.sheets.filter(s => s.n).sort((a, b) => (b.n > 1) - (a.n > 1) || rank[a.fmt] - rank[b.fmt] || b.n - a.n)[0] || src.sheets[0];
    src.sheets.forEach(s => { if (s.n && s.fmt !== best.fmt && !s.fix) s.n = 0; });
    src.on = new Set(best.fmt === 'invpay' ? src.sheets.filter(s => s.n).map(s => s.name) : [best.name]);
    parseSap(src);
  }
  function parseSap(src) {
    src.parsed = src.sheets.filter(s => src.on.has(s.name)).map(s => parseSheet(src, s, src.name + (src.sheets.filter(x => x.n).length > 1 ? ' [' + s.name + ']' : '')));
  }
  // how our books are named on screen and in Excel
  const booksSap = ps => ps.every(p => !p.format || p.format === 'sap');
  const isSap = () => booksSap(st.sap.flatMap(s => s.parsed));

  function tagLines(res) { res.lines.forEach(l => { if (!l.uid) l.uid = 'L' + (++st.uid); }); return res; }

  // one vendor statement file -> source (PDF ledger, Excel ledger, or Excel of invoices + payments received)
  async function readVenFile(f) {
    if (isPdf(f)) {
      const pages = await readPdf(f);
      let parsed = E.parseVendorPdf(pages, f.name);
      // no Debit / Credit columns (e.g. the vendor's SAP customer statement with one signed Amount column): read it as a table
      if (parsed.lines.length < 2) {
        const alt = E.parseVendorRows(E.pdfTableRows(pages), f.name);
        if (alt.lines.length > parsed.lines.length) parsed = alt;
      }
      return { name: f.name, type: 'pdf', ocr: pages.ocr, parsed: tagLines(parsed) };
    }
    const sheets = await readSheets(f);
    const tries = sheets.map(s => ({ s, p: E.parseVendorRows(s.rows, f.name) })).sort((a, b) => b.p.lines.length - a.p.lines.length);
    const src = { name: f.name, type: 'sheet', sheets, sheet: tries[0].s.name };
    // a hand-kept sheet of invoices and payments received (no running balance) is read as such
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
  const ocrNote = s => (s.ocr ? '<span class="warn">Picture PDF: text recognised by the app. Check dates, bill numbers and amounts against the PDF.</span>' : '');
  function renderLists() {
    $('sapList').innerHTML = st.sap.map((s, i) => {
      const usable = s.sheets.filter(x => x.n);
      const n = s.parsed.reduce((a, p) => a + p.entries.length, 0);
      const sheetsUi = s.sheets.length < 2 ? '' : usable.length > 1 ? usable.map(x => `<label><input type="checkbox" data-sap-sheet="${i}" value="${esc(x.name)}" ${s.on.has(x.name) ? 'checked' : ''}> ${esc(x.name)} (${x.n})</label>`).join('') : `<span>Sheet ${esc([...s.on][0])}</span>`;
      const fmt = s.parsed[0]?.format || 'sap';
      const modeUi = s.locked ? '' : `<select data-sap-mode="${i}" aria-label="Read as"><option value="auto" ${s.mode === 'auto' ? 'selected' : ''}>Auto: ${esc(n ? FMT[fmt] : 'not recognised')}</option>${Object.entries(FMT).map(([k, t]) => `<option value="${k}" ${s.mode === k ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select>` +
        `<label><input type="checkbox" data-sap-swap="${i}" ${s.swap ? 'checked' : ''}> Swap Dr / Cr</label><button class="link" type="button" data-sap-cols="${i}">Choose columns</button>`;
      const bal = r2(s.parsed.reduce((a, p) => a + p.entries.reduce((x, e) => x + e.amt, 0), 0));
      const bad = s.parsed.find(p => p.check === 'diff'), okc = s.parsed.length && s.parsed.every(p => p.check === 'ok');
      const chk = !n ? '<span class="bad">No lines read</span>' : bad ? `<span class="bad">Read ${inr(bad.computedClosing)} vs closing ${inr(bad.statedClosing)} on the ledger</span>`
        : `<span class="${okc ? 'ok' : ''}">Balance ${inr(Math.abs(bal))} ${oSide(bal)}${okc ? ' agrees with the ledger' : ''}</span>`;
      const warn = s.parsed.flatMap(p => p.warnings).map(w => `<span class="warn">${esc(w)}</span>`).join('');
      return `<li><span class="nm">${esc(s.name)}</span><button class="x" type="button" data-del-sap="${i}" aria-label="Remove ${esc(s.name)}">×</button>
        <span class="meta"><span class="ok">${n} lines</span>${chk}${sheetsUi}${modeUi}${ocrNote(s)}${warn}</span></li>`;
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
        <span class="meta"><span>${n} lines</span>${sheetUi}${chk}${ocrNote(v)}</span></li>`;
    }).join('');
    $('runBtn').disabled = !(st.sap.some(s => s.parsed.some(p => p.entries.length)) && st.ven.length);
  }

  $('sapList').addEventListener('click', e => {
    const d = e.target.closest('[data-del-sap]');
    if (d) { st.sap.splice(+d.dataset.delSap, 1); renderLists(); dirty(); return; }
    const cb = e.target.closest('[data-sap-cols]');
    if (cb) openCols(st.sap[+cb.dataset.sapCols]);
  });
  $('sapList').addEventListener('change', e => {
    const md = e.target.closest('[data-sap-mode]'), sw = e.target.closest('[data-sap-swap]');
    if (md) { const s = st.sap[+md.dataset.sapMode]; s.mode = md.value; s.sheets.forEach(x => { delete x.fix; }); pickSheets(s); renderLists(); dirty(); return; }
    if (sw) { const s = st.sap[+sw.dataset.sapSwap]; s.swap = sw.checked; parseSap(s); renderLists(); dirty(); return; }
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

  /* ---------- choose columns by hand, for a layout that is not recognised ---------- */
  const COLS = { date: 'Date', part: 'Particulars / text', vch: 'Our voucher no.', sref: 'Vendor bill no. / reference', vtype: 'Voucher type', dr: 'Debit', cr: 'Credit', amt: 'Amount (one column)', side: 'Dr / Cr mark', tds: 'TDS', bal: 'Balance' };
  let cd = null;
  function openCols(src) {
    const sh = src.sheets.find(s => src.on.has(s.name)) || src.sheets[0];
    const width = Math.min(40, Math.max(1, ...sh.rows.slice(0, 200).map(r => (r || []).length)));
    // header guess: the last row with 3+ texts and no number above the first row holding a date
    const isD = c => (c instanceof Date || typeof c === 'string') && E.parseDate(c) != null;
    const fd0 = sh.rows.findIndex(r => (r || []).some(isD) && r.filter(c => c != null && c !== '').length >= 3);
    let h = sh.fix ? sh.fix.h : -1;
    if (h < 0) for (let i = (fd0 < 0 ? Math.min(sh.rows.length, 30) : fd0) - 1; i >= 0 && h < 0; i--) if ((sh.rows[i] || []).filter(c => typeof c === 'string' && c.trim()).length >= 3) h = i;
    cd = { src, sh, h: Math.max(0, h), width, col: sh.fix ? { ...sh.fix.col } : {} };
    $('colErr').textContent = '';
    renderCols(); $('colDlg').showModal();
  }
  function renderCols() {
    const from = Math.max(0, cd.h - 3), show = cd.sh.rows.slice(from, cd.h + 12), js = [...Array(cd.width).keys()];
    const cell = c => (c instanceof Date ? fd(E.parseDate(c)) : String(c ?? '').slice(0, 40));
    $('colHead').value = cd.h + 1;
    $('colTbl').innerHTML = `<thead><tr><th>Row</th>${js.map(j => `<th><select data-col="${j}" aria-label="Column ${j + 1} is"><option value="">-</option>${Object.entries(COLS).map(([k, t]) => `<option value="${k}" ${cd.col[k] === j ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select></th>`).join('')}</tr></thead><tbody>` +
      show.map((r, i) => `<tr${from + i === cd.h ? ' class="tot"' : ''}><td>${from + i + 1}</td>${js.map(j => `<td>${esc(cell((r || [])[j]))}</td>`).join('')}</tr>`).join('') + '</tbody>';
  }
  $('colHead').addEventListener('change', () => { cd.h = Math.min(cd.sh.rows.length - 1, Math.max(0, (parseInt($('colHead').value, 10) || 1) - 1)); renderCols(); });
  $('colTbl').addEventListener('change', e => {
    const s = e.target.closest('[data-col]'); if (!s) return;
    const j = +s.dataset.col;
    for (const k of Object.keys(cd.col)) if (cd.col[k] === j) delete cd.col[k];
    if (s.value) cd.col[s.value] = j;
    renderCols();
  });
  $('colCancel').addEventListener('click', () => $('colDlg').close());
  $('colOk').addEventListener('click', () => {
    const c = cd.col;
    if (c.date == null || (c.amt == null && (c.dr == null || c.cr == null))) { $('colErr').textContent = 'Choose the Date column, and either Debit and Credit or one Amount column.'; return; }
    cd.sh.fix = { h: cd.h, col: { ...c } };
    const p = parseSheet(cd.src, cd.sh);
    if (!p.entries.length) { delete cd.sh.fix; $('colErr').textContent = 'No lines could be read with these columns. Check the header row number.'; return; }
    cd.sh.n = p.entries.length;
    cd.src.on = new Set([cd.sh.name]);
    parseSap(cd.src); $('colDlg').close(); busy(''); renderLists(); dirty();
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
  /* ---------- memory: each vendor's remarks, "read as" choices and open items, kept for the next reco ---------- */
  const MKEY = 'vreco.mem.';
  function memKey() {
    const acct = st.sap.flatMap(s => s.parsed).map(p => p.account).find(Boolean);
    return MKEY + (acct ? 'acct:' + String(acct).split(',')[0].trim() : 'name:' + vendorName().toLowerCase());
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
    // "read as" choices made for this vendor last time
    st.ven.forEach(v => v.parsed.lines.forEach(l => { const k = mem.kind && mem.kind[stableV(l)]; if (k && !l.kindSet) { l.kindSet = k; carried++; } }));
    const sapRes = E.mergeSap(st.sap.flatMap(s => s.parsed));
    const vens = st.ven.map(v => E.finishVendor(v.parsed));
    let n = 0;
    vens.forEach(v => v.lines.forEach(l => { l.id = 'V' + (++n); }));
    const asOn = $('asOn').value ? E.parseDate($('asOn').value) : null;
    st.result = E.reconcile(sapRes, vens, { tol: Math.max(0, +$('tol').value || 0), windowDays: Math.max(1, +$('win').value || 45), asOn });
    st.sapRes = sapRes; st.vens = vens;
    // remarks written for this vendor last time
    const r = st.result;
    if (mem.rem) {
      r.S.forEach(e => { const t = mem.rem[stableS(e)]; if (t && !(sKey(e) in st.rem)) { st.rem[sKey(e)] = t; carried++; } });
      r.V.forEach(l => { const t = mem.rem[stableV(l)]; if (t && !(('V|' + l.uid) in st.rem)) { st.rem['V|' + l.uid] = t; carried++; } });
    }
    // open items: remember since when each one has been open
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
    mem.last = { asOn: today, vendor: vendorName(), at: Date.now() };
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
  const vendorName = () => $('vName').value.trim() || 'Vendor';
  // a vendor statement kept as invoices + payments received has no balance of its own: ours is the balancing figure
  const derivedNote = () => (st.vens && st.vens.some(v => v.format === 'invpay') ? ' (balancing figure: invoices less payments received)' : '');
  const companyName = () => $('cName').value.trim() || 'our books';
  function asOnDay() {
    if ($('asOn').value) return E.parseDate($('asOn').value);
    if (st.result.refDay != null) return st.result.refDay;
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
    if (m.how === 'reversal') return ['Reversed', 't-mid'];
    return { exact: ['Matched', 't-ok'], round: ['Rounding', 't-ok'], tds: ['TDS', 't-tds'], tcs: ['TCS', 't-tds'], gst: ['GST diff', 't-mid'], amtdiff: ['Differs', 't-mid'], netted: ['Nets off', 't-ok'], opening: ['Opening', 't-mid'] }[m.type] || ['Matched', 't-ok'];
  }
  function allocations(r) {
    const asPer = new Map();
    for (const m of r.matches) {
      if (!m.s.length) continue;
      const sumV = m.v.reduce((a, l) => a + l.v, 0);
      if (m.how === 'internal' || m.how === 'reversal') { m.s.forEach(e => asPer.set(e.id, 0)); continue; }
      if (m.how === 'opening') { m.s.forEach((e, i) => asPer.set(e.id, i === 0 ? r2(sumV) : 0)); continue; }
      let rem = sumV;
      m.s.forEach((e, i) => { if (i < m.s.length - 1) { asPer.set(e.id, -e.amt); rem += e.amt; } else asPer.set(e.id, r2(rem)); });
    }
    return asPer;
  }
  const sKey = e => 'S|' + e.file + '|' + e.row;
  const remS = e => st.rem[sKey(e)] ?? E.sapRemark(e);
  const remV = l => st.rem['V|' + l.uid] ?? E.venRemark(l);
  const vendorOnly = r => r.V.filter(l => !l.m || (!l.m.s.length && l.m.how !== 'reversal'));

  /* ---------- render ---------- */
  function render() {
    const r = st.result;
    const s = E.statement(r);
    const n = s.add.length + s.less.length;
    const diff = r2(r.vendorBal - r.ourBalVendorSense);
    $('headline').textContent = Math.abs(diff) < 0.01 && !n ? 'Balances agree, nothing to reconcile'
      : Math.abs(diff) < 0.01 ? 'Balances agree after ' + n + ' offsetting item' + (n > 1 ? 's' : '')
        : 'Difference of ₹' + inr(Math.abs(diff)) + ' explained by ' + n + ' item' + (n === 1 ? '' : 's');
    $('subline').textContent = vendorName() + ' · as on ' + fd(asOnDay()) + ' · ' + r.stats.sapMatched + ' of ' + r.stats.sapLines + ' lines in our books matched';
    const notes = [];
    st.vens.forEach(v => {
      if (v.check === 'diff') notes.push(['err', v.file + ': lines read add up to ' + inr(v.computedClosing) + ' but the statement shows ' + inr(v.statedClosing) + '. Correct the lines on the Vendor lines tab before relying on this.']);
      v.warnings.forEach(w => notes.push(['', v.file + ': ' + w]));
    });
    st.sapRes.warnings.forEach(w => notes.push(['', w]));
    st.sap.flatMap(s => s.parsed).forEach(p => { if (p.check === 'diff') notes.push(['err', p.file + ' (our books): lines read add up to ' + inr(p.computedClosing) + ' but the ledger shows ' + inr(p.statedClosing) + '. Check the file before relying on this.']); });
    const mi = st.memInfo;
    if (mi && mi.last && (mi.carried || mi.bf)) notes.push(['', 'Last reco of this vendor was as on ' + fd(mi.last.asOn) + '. ' + (mi.carried ? mi.carried + ' remark(s) / setting(s) carried forward (in yellow). ' : '') + (mi.bf ? mi.bf + ' item(s) still open from then, marked "b/f".' : '')]);
    if (r.stats.dupS || r.stats.dupV) notes.push(['err', 'Possible duplicate entries: ' + r.stats.dupS + ' in our books, ' + r.stats.dupV + ' in the vendor ledger (same reference and amount). See the Statement.']);
    if (r.stats.after) notes.push(['', r.stats.after + ' entr' + (r.stats.after === 1 ? 'y' : 'ies') + ' in our books are dated after the vendor statement ends (' + fd(r.venEnd) + '): shown separately on the Statement.']);
    (r.stats.excluded.superseded || []).forEach(x => notes.push([Math.abs(x.closing - x.nextOpening) >= 1 ? 'err' : '',
      x.file + (x.period ? ' (' + x.period + ')' : '') + ' is an earlier year of the same ledger: left out, as ' + x.next + ' carries it forward in its opening balance ' + inr(x.nextOpening) + '.' +
      (Math.abs(x.closing - x.nextOpening) >= 1 ? ' Note: the earlier statement closes at ' + inr(x.closing) + ', which differs from that opening.' : '')]));
    if (r.stats.excluded.intoOpening) notes.push(['', r.stats.excluded.intoOpening + (isSap() ? ' SAP entr' : ' of our entr') + (r.stats.excluded.intoOpening === 1 ? 'y' : 'ies') + ' dated before the vendor statement starts are taken as part of our opening balance and compared with the vendor\'s opening.']);
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) notes.push(['', clr.length + (isSap() ? ' SAP clearing entr' : ' nil / clearing entr') + (clr.length === 1 ? 'y' : 'ies') + ' (net nil) left out of the reco: listed on the Checks tab.']);
    if (r.stats.excluded.sap || r.stats.excluded.ven) notes.push(['', 'Left out after the as-on date: ' + r.stats.excluded.sap + ' of our lines and ' + r.stats.excluded.ven + ' vendor lines.']);
    $('notices').innerHTML = notes.map(([c, t]) => `<div class="notice ${c}">${esc(t)}</div>`).join('');
    const vb = r.vendorBal, ob = r.ourBal;
    $('figs').innerHTML = [
      ['Balance per ' + vendorName(), inr(Math.abs(vb)) + ' ' + vSide(vb), vb >= 0 ? 'they show we owe them' : 'they show an advance from us'],
      ['Balance per our books' + (isSap() ? ' (SAP)' : ''), inr(Math.abs(ob)) + ' ' + oSide(ob), ob <= 0 ? 'payable to vendor' : 'advance / debit balance'],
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
    const line = x => `<tr><td>${esc(x.label)}${bfTag(x)}</td><td>${esc(x.ref)}</td><td>${fd(x.date)}</td><td class="n">${x.age == null ? '' : x.age}</td><td class="n">${inr(x.amount)}</td><td></td></tr>`;
    $('stmtTbl').innerHTML = `<thead><tr><th>Particulars</th><th>Reference</th><th>Date</th><th class="n">Days</th><th class="n">Amount ₹</th><th class="n">Total ₹</th></tr></thead><tbody>
      <tr class="big"><td>Closing balance as per ${esc(vendorName())}${derivedNote() ? `<br><small style="font-weight:400;font-size:13px;color:var(--mute)">${esc(derivedNote().trim())}</small>` : ''}</td><td>${vSide(vb)}</td><td></td><td></td><td></td><td class="n">${inr(vb)}</td></tr>
      <tr class="sec"><td colspan="6">Add</td></tr>${s.add.map(line).join('') || '<tr><td colspan="6">Nil</td></tr>'}
      <tr class="tot"><td>Total additions</td><td></td><td></td><td></td><td></td><td class="n">${inr(addT)}</td></tr>
      <tr class="sec less"><td colspan="6">Less</td></tr>${s.less.map(line).join('') || '<tr><td colspan="6">Nil</td></tr>'}
      <tr class="tot"><td>Total deductions</td><td></td><td></td><td></td><td></td><td class="n">${inr(lessT)}</td></tr>
      <tr class="big"><td>Closing balance as per ${esc(companyName())}</td><td>${ours >= 0 ? 'Cr in our books' : 'Dr in our books'}</td><td></td><td></td><td></td><td class="n">${inr(ours)}</td></tr>
      <tr><td>${isSap() ? 'Balance in SAP (vendor ledger)' : 'Balance in our books (vendor ledger)'}</td><td>${oSide(r.ourBal)}</td><td></td><td></td><td></td><td class="n">${inr(r.ourBalVendorSense)}</td></tr>
      <tr class="tot"><td>Differences</td><td></td><td></td><td></td><td></td><td class="n">${inr(r2(ours - r.ourBalVendorSense))}</td></tr></tbody>`;
    renderLetter();
  }

  // open since an earlier reco of this vendor
  function bfTag(x) {
    const k = st.since && st.since[itemKey(x)], now = st.result && st.result.refDay;
    return k != null && now != null && k < now ? ` <span class="tag t-mid" title="Open since the reco as on ${fd(k)}">b/f ${fd(k)}</span>` : '';
  }
  const bucket = age => (age == null ? '-' : age <= 30 ? '0-30 days' : age <= 60 ? '31-60 days' : age <= 90 ? '61-90 days' : 'Over 90 days');
  const BUCKETS = ['0-30 days', '31-60 days', '61-90 days', 'Over 90 days', '-'];

  /* ---------- balance confirmation letter ---------- */
  function letterText() {
    const r = st.result, s = E.statement(r);
    const vb = r.vendorBal, ours = r.ourBalVendorSense, asOn = fd(asOnDay());
    const rows = s.add.concat(s.less);
    const sideOurs = b => (b >= 0 ? 'Cr in our books (payable by us to you)' : 'Dr in our books (advance recoverable from you)');
    const sideVen = b => (b >= 0 ? 'Dr in your books (payable by us)' : 'Cr in your books (advance received from us)');
    const pick = cats => rows.filter(x => cats.includes(x.cat));
    const list = xs => xs.map((x, i) => `   ${i + 1}. ${x.date != null ? fd(x.date) + '  ' : ''}${x.ref ? x.ref + '  ' : ''}Rs. ${inr(x.amount)}`).join('\n');
    const sec = [];
    const add = (title, xs, ask) => { if (xs.length) sec.push(`${String.fromCharCode(65 + sec.length)}. ${title}  (total Rs. ${inr(r2(xs.reduce((a, x) => a + x.amount, 0)))})\n${list(xs)}${ask ? '\n   ' + ask : ''}`); };
    add('Payments made by us but not recorded in your books', pick(['S_PAY', 'S_PAY_AFTER']), 'Please account for these payments; UTR details can be shared on request.');
    add('TDS deducted by us but not credited in your books', pick(['TDS']), 'Please account for the TDS as per Form 26AS / our TDS certificates (Form 16A).');
    add('Debit notes raised by us but not credited by you', pick(['S_DN', 'S_DN_AFTER']), 'Please issue the credit notes / account for these debit notes.');
    add('Invoices in your ledger not received / not booked by us', pick(['V_INV', 'V_DN']), 'Please send copies of these invoices with proof of delivery.');
    add('Credit notes issued by you not received by us', pick(['V_CN']), 'Please send copies of these credit notes.');
    add('Payments shown by you that are not in our books', pick(['V_PAY', 'V_REFUND']), 'Please share the payment details (date, UTR).');
    add('Invoices booked by us but not shown in your ledger', pick(['S_INV', 'S_INV_AFTER']), 'Please check and confirm.');
    add('TCS / GST / amount differences', pick(['TCS', 'GST', 'AMT']), 'Please check the amounts and confirm.');
    add('Possible duplicate entries', pick(['S_DUP', 'V_DUP']), 'Please check whether these have been entered twice.');
    const used = new Set(['S_PAY', 'S_PAY_AFTER', 'TDS', 'S_DN', 'S_DN_AFTER', 'V_INV', 'V_DN', 'V_CN', 'V_PAY', 'V_REFUND', 'S_INV', 'S_INV_AFTER', 'TCS', 'GST', 'AMT', 'S_DUP', 'V_DUP', 'ROUND']);
    add('Other differences', rows.filter(x => !used.has(x.cat)), '');
    return `To,
${vendorName()}

Subject: Confirmation of balance as on ${asOn}

Dear Sir / Madam,

As per our books of account, the balance of your account as on ${asOn} is Rs. ${inr(Math.abs(ours))} ${sideOurs(ours)}.
As per the statement received from you, the balance is Rs. ${inr(Math.abs(vb))} ${sideVen(vb)}.
${Math.abs(r2(vb - ours)) < 0.01 ? 'The balances agree.' : 'The difference of Rs. ' + inr(Math.abs(r2(vb - ours))) + ' is explained by the items below. Please check them and account for them at your end.'}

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
    const rowsS = st.sap.flatMap(s => s.parsed).map(p => `<tr><td>${esc(p.file)}</td><td class="n">${p.entries.length}</td><td class="n">${inr(p.entries.reduce((a, e) => a + e.amt, 0))}</td><td class="n">${p.statedClosing == null ? '-' : inr(p.statedClosing)}</td><td>${esc(p.account || p.party || '')}</td></tr>`).join('');
    const kinds = {};
    r.matches.forEach(m => { kinds[m.how] = (kinds[m.how] || 0) + 1; });
    const HOW = { opening: 'Opening balances', internal: 'Transfers between our accounts', reference: 'By invoice / note number', 'ref-number': 'By invoice serial no. (prefix / year dropped)', reversal: 'Reversal / cancelled pairs (net nil)', po: 'By PO number', utr: 'By UTR / cheque / transaction no.', amount: 'By amount and date', 'tds-rate': 'Difference = standard TDS rate', 'tcs-rate': 'Difference = TCS charged by vendor', 'gst-rate': 'Difference = GST on one side', group: 'Several lines vs one entry', combined: 'Combined payments (sum of 2-4)', 'amount-late': 'Unique amount, booked late' };
    $('checks').innerHTML = `<h3>Vendor statements read</h3><div class="scroll"><table><thead><tr><th>File</th><th class="n">Lines</th><th class="n">Opening (Dr +)</th><th class="n">Closing read</th><th class="n">Closing printed</th><th>Check</th></tr></thead><tbody>${rowsV}</tbody></table></div>
      <h3 style="margin-top:22px">Our books: lines read</h3><div class="scroll"><table><thead><tr><th>Source</th><th class="n">Lines</th><th class="n">Balance (Cr -)</th><th class="n">Closing printed</th><th>Account</th></tr></thead><tbody>${rowsS}</tbody></table></div>
      ${(r.stats.excluded.clearing || []).length ? `<h3 style="margin-top:22px">Clearing entries left out (net nil)</h3><div class="scroll"><table><thead><tr><th>Document</th><th>Type</th><th>Posting date</th><th>Sp. G/L</th><th class="n">Amount</th><th>Text</th></tr></thead><tbody>${r.stats.excluded.clearing.map(e => `<tr><td>${esc(e.docNo)}</td><td>${esc(e.docType)}</td><td>${fd(e.postDate ?? e.date)}</td><td>${esc(e.sgl)}</td><td class="n">${inr(e.amt)}</td><td>${esc(e.text)}</td></tr>`).join('')}</tbody></table></div>` : ''}
      <h3 style="margin-top:22px">How matches were made</h3><div class="scroll"><table><tbody>${Object.entries(kinds).map(([k, n]) => `<tr><td>${esc(HOW[k] || k)}</td><td class="n">${n}</td></tr>`).join('')}</tbody></table></div>
      <h3 style="margin-top:22px">Open items by age (as on ${fd(asOnDay())})</h3><div class="scroll"><table><thead><tr><th>Age</th><th class="n">Items</th><th class="n">Add ₹</th><th class="n">Less ₹</th></tr></thead><tbody>${ageRows(E.statement(r)).map(b => `<tr><td>${b.name}</td><td class="n">${b.n}</td><td class="n">${inr(b.add)}</td><td class="n">${inr(b.less)}</td></tr>`).join('')}</tbody></table></div>
      <p class="help">Proof: balance per vendor + additions - deductions = balance per our books; unexplained ${inr(r.unexplained)}.</p>
      <p class="help">Remarks, "Read as" choices and open items of this vendor are remembered on this computer for the next reco. <button class="link" type="button" id="forgetMem">Forget them for this vendor</button></p>`;
    $('forgetMem').addEventListener('click', () => { try { localStorage.removeItem(memKey()); } catch (e) { } st.since = {}; st.memInfo = null; busy('Saved remarks and history for this vendor cleared.'); });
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
    // remember it for this vendor's next reco
    const line = k.startsWith('S|') ? st.result.S.find(x => sKey(x) === k) : st.result.V.find(x => x.uid === k.slice(2));
    if (line) { const sk = k.startsWith('S|') ? stableS(line) : stableV(line); memEdit(m => { m.rem = m.rem || {}; if (k in st.rem) m.rem[sk] = st.rem[k]; else delete m.rem[sk]; }); }
  });
  const findLine = uid => { for (const v of st.ven) { const i = v.parsed.lines.findIndex(l => l.uid === uid); if (i >= 0) return [v, i]; } return [null, -1]; };
  $('venTbl').addEventListener('change', e => {
    const f = e.target.dataset.f; if (!f) return;
    const [v, i] = findLine(e.target.closest('tr').dataset.uid); if (!v) return;
    const l = v.parsed.lines[i], val = e.target.value;
    if (f === 'date') { const d = E.parseDate(val); if (d != null) l.date = d; else e.target.value = fd(l.date); }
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
  const NUM = '#,##0.00;[Red]-#,##0.00', DATE = 'dd.mm.yyyy';
  const dt = n => (n == null ? null : new Date(n * 864e5));
  const bold = { bold: true };
  const sheetName = (t, used) => { let b = String(t).replace(/[\[\]:*?\/\\]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 28) || 'Sheet', n = b, i = 2; while (used.has(n.toLowerCase())) n = b.slice(0, 25) + ' ' + i++; used.add(n.toLowerCase()); return n; };

  // the Summary sheet in the user's own layout; ctx = { r, vName, cName, asOn, account, derived, since }
  function addSummarySheet(wb, name, ctx) {
    const r = ctx.r, s = E.statement(r), vName = ctx.vName, cName = ctx.cName, asOn = ctx.asOn;
    const ws = wb.addWorksheet(name, { views: [{ showGridLines: false }] });
    ws.columns = [{ width: 3 }, { width: 12 }, { width: 62 }, { width: 22 }, { width: 18 }, { width: 18 }, { width: 9 }];
    ws.getCell('B2').value = 'Vendor Ledger Reconciliation As on ' + asOn; ws.getCell('B2').font = { bold: true, size: 14 };
    const acct = ctx.account ? ' (' + (/^\d+(, \d+)*$/.test(ctx.account) ? 'Vendor code ' : 'Ledger ') + ctx.account + ')' : '';
    ws.getCell('B3').value = vName + acct + '  vs  ' + cName;
    let row = 5;
    ws.getCell('G' + (row - 1)).value = 'Days'; ws.getCell('G' + (row - 1)).font = { bold: true, color: { argb: 'FF666666' } };
    ws.getCell('C' + row).value = 'Closing Balance As per ' + vName + (ctx.derived ? ' (balancing figure: invoices less payments received)' : ''); ws.getCell('D' + row).value = vSide(r.vendorBal); ws.getCell('F' + row).value = r.vendorBal;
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
    const ours = r2(r.vendorBal + s.add.reduce((a, x) => a + x.amount, 0) - s.less.reduce((a, x) => a + x.amount, 0));
    const ourRow = row;
    ws.getCell('C' + row).value = 'Closing Balance As per ' + cName; ws.getCell('D' + row).value = ours >= 0 ? 'Cr' : 'Dr';
    ws.getCell('F' + row).value = { formula: `F${startRow}+F${addTot}-F${lessTot}`, result: ours }; ws.getRow(row).font = bold;
    row++;
    ws.getCell('C' + row).value = (ctx.sap === false ? 'Balance as per vendor ledger in our books (Cr = payable)' : 'Balance as per SAP vendor ledger (Cr = payable)'); ws.getCell('D' + row).value = oSide(r.ourBal); ws.getCell('F' + row).value = r.ourBalVendorSense;
    row += 2;
    ws.getCell('C' + row).value = 'Differences'; ws.getCell('F' + row).value = { formula: `F${ourRow}-F${row - 2}`, result: r2(ours - r.ourBalVendorSense) }; ws.getRow(row).font = bold;
    ws.getColumn(2).numFmt = DATE; ws.getColumn(5).numFmt = NUM; ws.getColumn(6).numFmt = NUM;
    row += 2;
    ws.getCell('C' + row).value = 'Signs: vendor balance Dr (+) = amount we owe as per the vendor. "Add" raises and "Less" lowers it to arrive at our books.';
    ws.getCell('C' + row).font = { italic: true, color: { argb: 'FF666666' } };
    return ws;
  }

  // open items by age: bucket totals, then every item
  function addAgeingSheet(wb, name, list) {
    const wa = wb.addWorksheet(name);
    wa.columns = [{ width: 30 }, { width: 62 }, { width: 22 }, { width: 12 }, { width: 16 }, { width: 8 }, { width: 9 }, { width: 14 }, { width: 14 }];
    wa.addRow(['Age', 'Items', 'Add ₹', 'Less ₹']).font = bold;
    const b = BUCKETS.map(n => ({ n, c: 0, add: 0, less: 0 }));
    list.forEach(x => { const o = b[BUCKETS.indexOf(bucket(x.age))]; o.c++; if (x.effect > 0) o.add = r2(o.add + x.amount); else o.less = r2(o.less + x.amount); });
    b.filter(o => o.c).forEach(o => { const rw = wa.addRow([o.n, o.c, o.add, o.less]); rw.getCell(3).numFmt = NUM; rw.getCell(4).numFmt = NUM; });
    wa.addRow([]);
    wa.addRow(['Vendor', 'Particulars', 'Reference', 'Date', 'Amount', 'Add/Less', 'Days', 'Age', 'Open since']).font = bold;
    list.forEach(x => { const rw = wa.addRow([x.vendor || null, x.label, x.ref || null, dt(x.date), x.amount, x.effect > 0 ? 'Add' : 'Less', x.age, bucket(x.age), x.since != null ? dt(x.since) : null]); rw.getCell(4).numFmt = DATE; rw.getCell(5).numFmt = NUM; rw.getCell(9).numFmt = DATE; });
    return wa;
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
    const vName = vendorName(), cName = companyName(), asOn = fd(asOnDay());
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Vendor Reco';
    addSummarySheet(wb, 'Summary', { r, vName, cName, asOn, account: st.sapRes.account, derived: !!derivedNote(), since: st.since, sap: isSap() });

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
    wc.addRow(['Our books', 'Lines', 'Balance', 'Closing printed']).font = bold;
    st.sap.flatMap(x => x.parsed).forEach(p => wc.addRow([p.file, p.entries.length, r2(p.entries.reduce((a, e) => a + e.amt, 0)), p.statedClosing ?? null]));
    const clr = r.stats.excluded.clearing || [];
    if (clr.length) {
      wc.addRow([]);
      wc.addRow(['Clearing entries left out of the reco (net nil)', 'Document', 'Amount', 'Posting date']).font = bold;
      clr.forEach(e => { const x = wc.addRow([(e.docType ? e.docType + ' ' : '') + (e.sgl ? '[' + e.sgl + '] ' : '') + (e.text || ''), e.docNo, e.amt, dt(e.postDate ?? e.date)]); x.getCell(4).numFmt = DATE; });
    }
    wc.getColumn(3).numFmt = NUM; wc.eachRow(x => { if (!(x.getCell(4).value instanceof Date)) x.getCell(4).numFmt = NUM; });

    // Ageing of open items, and the confirmation letter
    addAgeingSheet(wb, 'Ageing', s.add.concat(s.less).map(x => ({ ...x, since: st.since && st.since[itemKey(x)] })));
    const wt = wb.addWorksheet('Confirmation Letter', { views: [{ showGridLines: false }] });
    wt.getColumn(1).width = 120;
    ($('letterTxt').value || letterText()).split('\n').forEach(t => { wt.addRow([t]); });

    await saveWorkbook(wb, vName + ' As on ' + asOn);
  }
  $('xlsBtn').addEventListener('click', async () => {
    $('xlsBtn').disabled = true;
    try { await exportExcel(); } catch (e) { busy('Excel export failed: ' + e.message); }
    $('xlsBtn').disabled = false;
  });

  /* ---------- bulk reco: one FBL1N with many vendors + many statements ---------- */
  const bk = { sap: [], accts: new Map(), ven: [], results: [] };
  const bbusy = t => { $('bulkBusy').textContent = t || ''; };
  $('bulkBtn').addEventListener('click', () => {
    const show = $('bulk').hidden;
    $('bulk').hidden = !show; $('bulkBtn').setAttribute('aria-expanded', String(show));
    if (show) $('bulk').scrollIntoView({ block: 'start' });
  });

  // split all SAP lines by vendor account; a line without an account (e.g. an opening row) joins the next account below it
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
  const STOP = new Set(['pvt', 'private', 'ltd', 'limited', 'the', 'and', 'co', 'company', 'india', 'llp', 'm/s', 'ms', 'enterprises', 'industries', 'traders', 'ledger', 'account', 'statement', 'cp', 'milk', 'food', 'foods', 'products', 'as', 'on', 'of', 'pdf', 'xlsx', 'xls']);
  const words = t => new Set(String(t || '').toLowerCase().replace(/\.[a-z]{3,4}$/, '').split(/[^a-z0-9]+/).filter(w => w.length > 2 && !STOP.has(w) && !/^\d+$/.test(w)));
  function guessAccount(src) {
    const accts = [...bk.accts.values()];
    const hay = src.name + ' ' + (src.parsed.title || '');
    const byNo = accts.find(a => a.account.length >= 4 && hay.includes(a.account));
    if (byNo) return [byNo.account, 'account no. in file name'];
    const w = words(hay);
    let best = null, bs = 0;
    for (const a of accts) { if (!a.name) continue; const aw = words(a.name); let hit = 0; aw.forEach(x => { if (w.has(x)) hit++; }); const sc = aw.size ? hit / aw.size : 0; if (sc > bs) { bs = sc; best = a; } }
    if (best && bs >= 0.5) return [best.account, 'vendor name'];
    // common amounts between the statement and each account's lines
    const vAmts = new Set(src.parsed.lines.filter(l => l.kind !== 'opening').map(l => Math.round(Math.abs((l.dr || 0) - (l.cr || 0)))).filter(x => x > 0));
    const sc = accts.map(a => [a, a.entries.reduce((n, e) => n + (vAmts.has(Math.round(Math.abs(e.amt))) ? 1 : 0), 0)]).sort((x, y) => y[1] - x[1]);
    if (sc[0] && sc[0][1] >= 2 && (!sc[1] || sc[0][1] > sc[1][1])) return [sc[0][0].account, sc[0][1] + ' amounts in common'];
    return ['', 'not found'];
  }
  // another statement of the same vendor (other plant) goes to the account its twin was paired with
  function pairTwins() {
    const t = v => cleanTitle(v.src.parsed.title || '').toLowerCase();
    for (const v of bk.ven) {
      if (v.acct || !t(v)) continue;
      const twin = bk.ven.find(x => x !== v && x.acct && t(x) === t(v));
      if (twin) { v.acct = twin.acct; v.how = 'same vendor as ' + twin.src.name; }
    }
  }
  function bulkVendorName(src, acct) {
    const a = bk.accts.get(acct);
    return (src.parsed.title && cleanTitle(src.parsed.title)) || (a && a.name) || src.name.replace(/\.[^.]+$/, '');
  }
  function renderBulkMap() {
    $('bulkSapList').innerHTML = bk.sap.map(p => `<li><span class="nm">${esc(p.file)}</span><span class="meta"><span class="ok">${p.entries.length} lines</span></span></li>`).join('') +
      (bk.accts.size ? `<li><span class="nm">${bk.accts.size} vendor accounts found</span></li>` : '');
    const opts = sel => `<option value="">- not paired -</option>` + [...bk.accts.values()].map(a => `<option value="${esc(a.account)}" ${a.account === sel ? 'selected' : ''}>${esc(a.account)}${a.name ? ' ' + esc(a.name) : ''} (${a.entries.length})</option>`).join('');
    $('bulkMap').innerHTML = bk.ven.length ? `<thead><tr><th>Statement</th><th>Lines</th><th>Vendor name</th><th>Account in our books</th><th>Paired by</th><th></th></tr></thead><tbody>` +
      bk.ven.map((v, i) => `<tr><td>${esc(v.src.name)}</td><td class="n">${v.src.parsed.lines.length}</td><td><input data-bk-name="${i}" value="${esc(v.vName)}" aria-label="Vendor name"></td>
        <td><select data-bk-acct="${i}" aria-label="Account in our books">${opts(v.acct)}</select></td><td>${esc(v.how)}</td><td><button class="x" type="button" data-bk-del="${i}" aria-label="Remove">×</button></td></tr>`).join('') + '</tbody>' : '';
    $('bulkRun').disabled = !(bk.accts.size && bk.ven.some(v => v.acct));
  }
  async function bulkAddSap(files) {
    let msg = '';
    for (const f of files) {
      bbusy('Reading ' + f.name + ' ...');
      try {
        const src = await readBook(f);
        let ps = src.parsed;
        if (ps[0] && ps[0].format === 'ledger') ps = src.sheets.filter(s => s.n).map(s => { const p = parseSheet(src, s); p.sheet = s.name; return p; }); // Tally: one ledger per sheet or per file
        ps = ps.filter(p => p.entries.length);
        if (!ps.length) { msg = 'No entries recognised in ' + f.name; continue; }
        // a ledger has no vendor code: its party name (else sheet or file name) stands for the account
        ps.forEach(p => { if (p.format !== 'sap') { const nm = p.party || (ps.length > 1 && p.sheet) || f.name.replace(/\.[^.]+$/, ''); p.entries.forEach(e => { e.account = nm; e.name = nm; }); } });
        bk.sap.push(...ps);
      } catch (e) { msg = 'Could not read ' + f.name + ': ' + e.message; }
    }
    splitAccounts();
    bk.ven.forEach(v => { if (!v.manual) { const [a, h] = guessAccount(v.src); v.acct = a; v.how = h; if (!v.nameEdited) v.vName = bulkVendorName(v.src, a); } });
    pairTwins();
    bbusy(msg); renderBulkMap();
  }
  async function bulkAddVen(files) {
    for (const f of files) {
      bbusy('Reading ' + f.name + ' ...');
      try {
        const src = await readVenFile(f);
        const [a, h] = bk.accts.size ? guessAccount(src) : ['', 'add our books first'];
        bk.ven.push({ src, acct: a, how: h, vName: bulkVendorName(src, a) });
      } catch (e) { bbusy('Could not read ' + f.name + ': ' + e.message); }
    }
    pairTwins();
    bbusy(''); renderBulkMap();
  }
  dropzone($('bulkSapDrop'), $('bulkSapFile'), bulkAddSap);
  dropzone($('bulkVenDrop'), $('bulkVenFile'), bulkAddVen);
  $('bulkMap').addEventListener('change', e => {
    const a = e.target.closest('[data-bk-acct]'), n = e.target.closest('[data-bk-name]');
    if (a) { const v = bk.ven[+a.dataset.bkAcct]; v.acct = a.value; v.how = 'chosen by you'; v.manual = true; if (!v.nameEdited) v.vName = bulkVendorName(v.src, v.acct); renderBulkMap(); }
    if (n) { const v = bk.ven[+n.dataset.bkName]; v.vName = n.value; v.nameEdited = true; }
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
      const sapPart = { file: 'Account ' + acct, entries: a.entries, warnings: [], account: acct, format: a.entries.some(e => e.ledger) ? 'books' : 'sap' };
      const vens = vs.map(v => E.finishVendor(v.src.parsed));
      try {
        const r = E.reconcile(E.mergeSap([sapPart]), vens, opt);
        bk.results.push({ acct, name: vs[0].vName, vs, sapPart, r, derived: vens.some(x => x.format === 'invpay') });
      } catch (e) { bk.results.push({ acct, name: vs[0].vName, vs, error: e.message }); }
    }
    const paired = new Set(bk.results.map(x => x.acct));
    const unpaired = [...bk.accts.keys()].filter(k => !paired.has(k)).length;
    $('bulkRes').innerHTML = `<thead><tr><th>Vendor</th><th>Account</th><th class="n">Balance per vendor</th><th class="n">Balance per our books</th><th class="n">Difference</th><th class="n">Items</th><th class="n">Over 90 days</th><th></th></tr></thead><tbody>` +
      bk.results.map((x, i) => {
        if (x.error) return `<tr><td>${esc(x.name)}</td><td>${esc(x.acct)}</td><td colspan="6" class="bad">${esc(x.error)}</td></tr>`;
        const s = E.statement(x.r), items = s.add.concat(s.less), diff = r2(x.r.vendorBal - x.r.ourBalVendorSense);
        return `<tr><td>${esc(x.name)}</td><td>${esc(x.acct)}</td><td class="n">${inr(x.r.vendorBal)}</td><td class="n">${inr(x.r.ourBalVendorSense)}</td>
          <td class="n ${Math.abs(diff) < 0.01 ? 'ok' : ''}">${inr(diff)}</td><td class="n">${items.length}</td><td class="n">${items.filter(t => t.age != null && t.age > 90).length}</td>
          <td><button class="btn small" type="button" data-bk-open="${i}">Open</button></td></tr>`;
      }).join('') + `</tbody>`;
    bbusy(bk.results.length + ' vendor(s) reconciled.' + (unpaired ? ' ' + unpaired + ' account(s) in our books have no statement.' : ''));
    $('bulkXls').disabled = !bk.results.length;
  });
  // open one vendor of the bulk run in the main screen, with all its tabs
  $('bulkRes').addEventListener('click', e => {
    const b = e.target.closest('[data-bk-open]'); if (!b) return;
    const x = bk.results[+b.dataset.bkOpen];
    st.sap = [{ name: 'Account ' + x.acct + ' (bulk)', sheets: [{ name: 'bulk', n: x.sapPart.entries.length, rows: [] }], on: new Set(['bulk']), locked: true, parsed: [x.sapPart] }];
    st.ven = x.vs.map(v => v.src);
    st.rem = {};
    $('vName').value = x.name;
    renderLists(); run();
  });
  $('bulkXls').addEventListener('click', async () => {
    $('bulkXls').disabled = true;
    try {
      const wb = new ExcelJS.Workbook(); wb.creator = 'Vendor Reco';
      const used = new Set(['bulk summary', 'all open items']);
      const wsum = wb.addWorksheet('Bulk Summary', { views: [{ state: 'frozen', ySplit: 1 }] });
      wsum.columns = [{ width: 40 }, { width: 14 }, { width: 18 }, { width: 18 }, { width: 16 }, { width: 8 }, { width: 10 }, { width: 30 }];
      wsum.addRow(['Vendor', 'Account', 'Balance per vendor', 'Balance per our books', 'Difference', 'Items', 'Over 90 days', 'Sheet']).font = bold;
      const ok = bk.results.filter(x => !x.error).map(x => { const s = E.statement(x.r); return { x, items: s.add.concat(s.less), sheet: sheetName(x.name, used) }; });
      for (const { x, items, sheet } of ok) wsum.addRow([x.name, x.acct, x.r.vendorBal, x.r.ourBalVendorSense, r2(x.r.vendorBal - x.r.ourBalVendorSense), items.length, items.filter(t => t.age != null && t.age > 90).length, sheet]);
      [3, 4, 5].forEach(c => { wsum.getColumn(c).numFmt = NUM; });
      addAgeingSheet(wb, 'All Open Items', ok.flatMap(({ x, items }) => items.map(t => ({ ...t, vendor: x.name }))));
      for (const { x, sheet } of ok) addSummarySheet(wb, sheet, { r: x.r, vName: x.name, cName: companyName(), asOn: fd($('asOn').value ? E.parseDate($('asOn').value) : x.r.refDay), account: x.acct, derived: x.derived, sap: booksSap([x.sapPart]) });
      const lastDay = ok.reduce((mx, { x }) => (x.r.refDay != null && (mx == null || x.r.refDay > mx) ? x.r.refDay : mx), null);
      await saveWorkbook(wb, 'Bulk Vendor Reco As on ' + fd(($('asOn').value && E.parseDate($('asOn').value)) || lastDay || asOnToday()));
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
