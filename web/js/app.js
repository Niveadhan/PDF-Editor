/* Dastavez PDF Studio — main app */
{
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const uid = () => Math.random().toString(36).slice(2, 9);
  const kb = n => n > 1048576 ? (n / 1048576).toFixed(2) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
  const baseName = n => (n || 'document').replace(/\.[^.]+$/, '');
  const store = { get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } }, set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { } } };

  const LANG = store.get('dz-lang', /^hi/i.test(navigator.language || '') ? 'hi' : 'en');
  const T = (en, hi) => LANG === 'hi' ? hi : en;
  window.T = T; window.DZ_LANG = LANG;
  document.documentElement.lang = LANG;
  if (LANG === 'hi') document.querySelectorAll('[data-hi]').forEach(el => { if (el.tagName === 'INPUT') el.placeholder = el.dataset.hi; else el.textContent = el.dataset.hi; });
  document.querySelectorAll('[data-lang]').forEach(b => b.addEventListener('click', () => { store.set('dz-lang', LANG === 'hi' ? 'en' : 'hi'); location.reload(); }));

  pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
  const { PDFDocument, degrees, rgb, PDFName } = PDFLib;

  /* ---------------- lazy libraries ---------------- */
  const LIB = { mammoth: 'lib/mammoth.browser.min.js', xlsx: 'lib/xlsx.full.min.js', jszip: 'lib/jszip.min.js', h2c: 'lib/html2canvas.min.js', tess: 'lib/tess/tesseract.min.js' };
  const loaded = {};
  const loadScript = src => loaded[src] || (loaded[src] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => { delete loaded[src]; rej(new Error('Could not load a component (' + src.split('/').pop() + ')')); }; document.head.appendChild(s); }));
  const need = (...k) => Promise.all(k.map(x => loadScript(LIB[x])));

  /* ---------------- UI helpers ---------------- */
  let toastT;
  function toast(m, ms = 2800) { const t = $('#toast'); t.textContent = m; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => t.hidden = true, ms); }
  function busy(m) { $('#busy').hidden = false; $('#busyMsg').textContent = m || T('Working…', 'काम चल रहा है…'); $('#busyBar').style.width = '0'; }
  function progress(f) { $('#busyBar').style.width = Math.round(clamp(f, 0, 1) * 100) + '%'; }
  function done() { $('#busy').hidden = true; }
  function err(e) { done(); if (e && e.message === 'cancelled') return; console.error(e); toast('⚠ ' + (e && e.message ? e.message : T('Something went wrong', 'कुछ गड़बड़ हो गई')), 4500); }
  const tick = () => new Promise(r => setTimeout(r, 0));

  let sheetGen = 0;
  function openSheet(title, body, actions = [], onClose) {
    $('#toast').hidden = true; const sh = $('#sheet'); const gen = ++sheetGen;
    sh.innerHTML = `<div class="sh-head"><h3>${esc(title)}</h3><button class="ib" data-x aria-label="Close"><svg><use href="#i-x"/></svg></button></div><div class="sh-body">${body}</div>${actions.length ? '<div class="sh-foot"></div>' : ''}`;
    const foot = $('.sh-foot', sh);
    actions.forEach(a => {
      const b = document.createElement('button'); b.className = 'btn' + (a.primary ? ' primary' : ''); b.textContent = a.label; if (a.id) b.id = a.id;
      b.onclick = async () => { try { const r = a.on ? await a.on(sh) : undefined; if (r !== false && gen === sheetGen) closeSheet(); } catch (e) { err(e); } };
      foot.appendChild(b);
    });
    $('[data-x]', sh).onclick = closeSheet;
    sh._onClose = onClose;
    sh.hidden = false; $('#scrim').hidden = false;
    return sh;
  }
  function closeSheet() { const sh = $('#sheet'); if (sh.hidden) return; sh.hidden = true; $('#scrim').hidden = true; const f = sh._onClose; sh._onClose = null; sh.innerHTML = ''; if (f) f(); }
  $('#scrim').onclick = closeSheet;
  function ask(title, body, okLabel = 'OK') { return new Promise(res => { let v = null; openSheet(title, body, [{ label: T('Cancel', 'रद्द करें') }, { label: okLabel, primary: true, on: sh => { v = sh; } }], () => res(v)); }); }
  function pickFiles(accept, multiple) {
    return new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.accept = accept; i.multiple = !!multiple; i.onchange = () => res([...i.files]); i.click(); });
  }

  /* ---------------- save & share ---------------- */
  let dlNS;
  const dlReady = (async () => { try { dlNS = window.claude && window.claude.use ? await window.claude.use('downloads') : null; } catch { dlNS = null; } })();
  const MIME = { pdf: 'application/pdf', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', ods: 'application/vnd.oasis.opendocument.spreadsheet', csv: 'text/csv', txt: 'text/plain', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', zip: 'application/zip' };
  const mimeOf = n => MIME[(n.split('.').pop() || '').toLowerCase()] || 'application/octet-stream';
  const inFrame = (() => { try { return window.top !== window; } catch { return true; } })();
  async function pushChunks(A, id, blob) {
    const buf = new Uint8Array(await blob.arrayBuffer()); const CH = 393216;
    for (let o = 0; o < buf.length; o += CH) {
      const part = buf.subarray(o, o + CH); let bin = '';
      for (let k = 0; k < part.length; k += 32768) bin += String.fromCharCode.apply(null, part.subarray(k, k + 32768));
      if (!A.chunk(id, btoa(bin))) return false;
    }
    return true;
  }
  async function saveOneWeb(name, blob) {
    await Promise.race([dlReady, new Promise(r => setTimeout(r, 1500))]);
    if (!dlNS) {
      try { const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 60000); toast(T('Saved: ', 'सहेजा गया: ') + name); }
      catch { toast(T('Saving files is not available in this view. Open the app in a browser.', 'यहाँ फ़ाइल सहेजना संभव नहीं। ऐप को ब्राउज़र में खोलें।'), 5000); }
      return;
    }
    try { const r = await dlNS.save({ filename: name, data: blob }); if (r && r.status === 'saved') toast(T('Saved ', 'सहेजा गया: ') + name); }
    catch (e) {
      const c = e && e.code;
      const m = { declined: T('Save cancelled', 'सहेजना रद्द'), rate_limited: T('Another save is waiting — try again in a moment', 'एक और फ़ाइल सहेजी जा रही है — थोड़ी देर बाद प्रयास करें'), host_unavailable: T('This app can’t save files here. Open the page in a browser or on a computer to save.', 'यहाँ फ़ाइल नहीं सहेजी जा सकती। ब्राउज़र या कंप्यूटर में खोलें।'), too_large: T('File too large to save here', 'फ़ाइल बहुत बड़ी है') }[c];
      toast(m || ('Could not save: ' + (e && e.message || c || 'unknown')), 5000);
    }
  }
  async function saveNow(files) {
    const A = window.DzAndroid;
    if (A) {
      const where = [];
      for (const f of files) {
        const id = A.begin(f.name, mimeOf(f.name)); if (id < 0) { toast(T('Could not save — allow storage access and try again', 'सहेजा नहीं जा सका — स्टोरेज अनुमति दें और फिर प्रयास करें'), 5000); return; }
        const ok = await pushChunks(A, id, f.blob); const w = A.end(id); if (!ok) { toast(T('Saving failed', 'सहेजना विफल रहा'), 4000); return; } where.push(w);
      }
      const folder = where[0] ? where[0].replace(/\/[^/]*$/, '') : 'Download/PDF Editor';
      openSheet(T('Saved', 'सहेजा गया'), `<p>${files.length > 1 ? `${files.length} ${T('files saved to', 'फ़ाइलें यहाँ सहेजी गईं:')}` : T('Saved to', 'यहाँ सहेजा गया:')} <b>${esc(files.length > 1 ? folder : where[0])}</b></p>`,
        [{ label: T('Share', 'शेयर करें'), on: () => { shareNow(files); return false; } }].concat(files.length === 1 ? [{ label: T('Open', 'खोलें'), primary: true, on: () => A.openLast() }] : [{ label: T('Done', 'हो गया'), primary: true }]));
      return;
    }
    if (files.length === 1) return saveOneWeb(files[0].name, files[0].blob);
    await need('jszip'); const z = new JSZip(); files.forEach(f => z.file(f.name, f.blob));
    return saveOneWeb((files[0].zipName || baseName(files[0].name)) + '.zip', await z.generateAsync({ type: 'blob' }));
  }
  function canShare(files) {
    if (window.DzAndroid && window.DzAndroid.shareBegin) return true;
    if (inFrame || !navigator.canShare) return false;
    try { return navigator.canShare({ files: files.map(f => new File([f.blob], f.name, { type: mimeOf(f.name) })) }); } catch { return false; }
  }
  async function shareNow(files, text) {
    const A = window.DzAndroid;
    try {
      if (A && A.shareBegin) {
        busy(T('Preparing to share…', 'शेयर की तैयारी…'));
        const ids = [];
        for (const f of files) { const id = A.shareBegin(f.name); if (id < 0 || !(await pushChunks(A, id, f.blob))) throw new Error(T('Could not prepare the file', 'फ़ाइल तैयार नहीं हो सकी')); A.end(id); ids.push(id); }
        done(); A.shareLaunch(ids.join(','), files.every(f => mimeOf(f.name).startsWith('image/')) ? 'image/*' : files.length === 1 ? mimeOf(files[0].name) : '*/*', text || '');
        return;
      }
      await navigator.share({ files: files.map(f => new File([f.blob], f.name, { type: mimeOf(f.name) })), title: files[0].name, text: text || undefined });
    } catch (e) { done(); if (e && e.name === 'AbortError') return; toast(T('Sharing is not available here — save the file, then attach it in WhatsApp or email.', 'यहाँ शेयर संभव नहीं — फ़ाइल सहेजें, फिर WhatsApp या ईमेल में जोड़ें।'), 5000); }
  }
  // Every output goes through here: a small "file ready" sheet with Share and Save.
  function deliver(files, opts = {}) {
    files = files.map(f => ({ name: f.name, blob: f.blob instanceof Blob ? f.blob : new Blob([f.blob || f.data], { type: mimeOf(f.name) }), zipName: opts.zipName }));
    const total = files.reduce((n, f) => n + f.blob.size, 0);
    const share = canShare(files);
    const acts = [];
    if (opts.openPdf && files.length === 1 && /\.pdf$/i.test(files[0].name)) acts.push({ label: T('Open in editor', 'एडिटर में खोलें'), on: async () => openPdf(new Uint8Array(await files[0].blob.arrayBuffer()), files[0].name) });
    if (share) acts.push({ label: T('Share', 'शेयर करें'), on: () => { shareNow(files, opts.text); return false; } });
    acts.push({ label: window.DzAndroid ? T('Save to phone', 'फ़ोन में सहेजें') : files.length > 1 && !window.DzAndroid ? T('Save (.zip)', 'सहेजें (.zip)') : T('Save', 'सहेजें'), primary: true, on: () => saveNow(files) });
    openSheet(T('File ready', 'फ़ाइल तैयार है'), `<div class="flist">${files.slice(0, 8).map(f => `<div class="fitem"><span>${esc(f.name)}</span><small class="hint">${kb(f.blob.size)}</small></div>`).join('')}${files.length > 8 ? `<p class="hint">+ ${files.length - 8} ${T('more', 'और')}</p>` : ''}</div>
      <p class="hint">${files.length > 1 ? `${files.length} ${T('files', 'फ़ाइलें')} · ${kb(total)} · ` : ''}${share ? T('Share sends it straight to WhatsApp, Gmail, Drive and other apps.', 'शेयर से सीधे WhatsApp, Gmail, Drive आदि में भेजें।') : T('Save it, then attach it from your Downloads in WhatsApp or email.', 'सहेजें, फिर Downloads से WhatsApp या ईमेल में जोड़ें।')}</p>`, acts);
  }
  const saveFile = (name, data, opts) => deliver([{ name, blob: data }], opts);

  /* ---------------- state ---------------- */
  const S = { name: '', bytes: null, pdf: null, pages: [], annots: [], imgs: {}, zoom: 1, sc: 1, tool: 'select', sel: null, undo: [], redo: [], texts: {}, hits: [], hit: -1, night: false, meta: null, formVals: null, krutiMode: 'auto', cur: 0 };
  const P = Object.assign({ color: '#161412', width: 3, size: 16, font: 'Noto Sans Devanagari', bold: false, op: 1, hl: '#ffd400', hlMode: 'free', shape: 'rect', fill: false }, store.get('dz-props', {}));
  const saveProps = () => store.set('dz-props', P);
  const FONTS = ['Noto Sans Devanagari', 'Noto Serif Devanagari', 'Hind', 'Mukta', 'Tiro Devanagari Hindi', 'Kalam', 'Arimo', 'Tinos', 'Schibsted Grotesk', 'Caveat', 'Dancing Script'];
  let krutiFontLoaded = false;
  const fontList = () => FONTS.concat(krutiFontLoaded ? ['KrutiUser'] : []);
  const fontLabel = f => f === 'KrutiUser' ? 'Kruti Dev (your font)' : f;
  const COLORS = ['#161412', '#1d3b8f', '#c8371e', '#1f7a3a', '#7a3fb0', '#ffffff'];

  function show(v) { $$('.view').forEach(el => el.hidden = el.id !== v); if (v === 'editor') requestAnimationFrame(layout); }

  /* ---------------- opening files ---------------- */
  const isImg = f => /^image\//.test(f.type) || /\.(png|jpe?g|webp|gif|bmp)$/i.test(f.name);
  const isPdf = f => f.type === 'application/pdf' || /\.pdf$/i.test(f.name);
  function openFiles(list) {
    list = [...list]; if (!list.length) return;
    if (list.length === 1) return openFile(list[0]);
    if (list.every(isImg)) return Scanner.open({ files: list });
    if (list.every(f => isPdf(f) || isImg(f))) return mergeSheet(list);
    toast(T('Opening the first file — several Word/Excel files open one at a time', 'पहली फ़ाइल खुल रही है — Word/Excel फ़ाइलें एक-एक करके खुलती हैं'), 4000);
    return openFile(list[0]);
  }
  async function openFile(file) {
    if (!file) return;
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    try {
      if (ext === 'pdf' || file.type === 'application/pdf') { await openPdf(new Uint8Array(await file.arrayBuffer()), file.name); }
      else if (/^image\//.test(file.type) || /^(png|jpe?g|webp|gif|bmp)$/.test(ext)) { Scanner.open({ files: [file] }); }
      else { await Office.open(file); }
    } catch (e) { err(e); }
  }

  function askPassword(wrong) {
    return new Promise(res => {
      let v = null;
      openSheet(wrong ? T('Wrong password — try again', 'गलत पासवर्ड — फिर से प्रयास करें') : T('This PDF is password protected', 'यह PDF पासवर्ड से सुरक्षित है'), `<label class="fld">${T('Password','पासवर्ड')}<input id="pwIn" type="password" autocomplete="off"></label><p class="hint">${T('After opening, saving gives you a copy without the password unless you protect it again.','खोलने के बाद सहेजी गई प्रति बिना पासवर्ड की होगी, जब तक आप फिर से सुरक्षित न करें।')}</p>`,
        [{ label: T('Cancel', 'रद्द करें') }, { label: T('Open', 'खोलें'), primary: true, on: () => { v = $('#pwIn').value; } }], () => res(v));
      setTimeout(() => $('#pwIn') && $('#pwIn').focus(), 50);
    });
  }

  function loadPdfJs(bytes) {
    return new Promise((res, rej) => {
      const task = pdfjsLib.getDocument({ data: bytes.slice(0), isEvalSupported: false, useSystemFonts: true });
      let used = null;
      task.onPassword = (cb, reason) => { done(); askPassword(reason === 2).then(p => { if (p == null) { task.destroy(); rej(new Error('cancelled')); } else { used = p; busy(T('Opening…', 'खुल रहा है…')); cb(p); } }); };
      task.promise.then(d => res({ doc: d, password: used }), rej);
    });
  }
  function stripEncryption(doc) {
    const N = PDFName.of;
    for (const [ref, obj] of doc.context.enumerateIndirectObjects()) {
      const d = obj instanceof PDFLib.PDFDict ? obj : obj && obj.dict; if (!d || !d.get) continue;
      const t = d.get(N('Type')), f = d.get(N('Filter'));
      if ((t && String(t) === '/XRef') || d.has(N('Encrypt')) || (f && String(f) === '/Standard' && d.has(N('O')) && d.has(N('U')))) doc.context.delete(ref);
    }
  }
  const libLoad = b => PDFDocument.load(b, { ignoreEncryption: true, updateMetadata: false });

  async function openPdf(bytes, name) {
    busy(T('Opening ', 'खुल रहा है: ') + name + '…');
    try {
      let { doc, password } = await loadPdfJs(bytes);
      let lib = await libLoad(bytes);
      if (lib.isEncrypted) {
        try { lib = await PDFDocument.load(bytes, { password: password || '', updateMetadata: false }); stripEncryption(lib); bytes = await lib.save(); }
        catch (e) { busy(T('Removing protection…', 'सुरक्षा हटाई जा रही है…')); bytes = await rasterizePdf(doc, { dpi: 150, quality: 0.85 }); }
        await doc.destroy(); ({ doc } = await loadPdfJs(bytes));
        if (password) toast(T('Password removed in this copy — Save to keep it unlocked', 'इस प्रति से पासवर्ड हटा दिया गया — सहेजें'), 4500);
      }
      if (S.pdf) S.pdf.destroy();
      Object.assign(S, { name, bytes, pdf: doc, annots: [], undo: [], redo: [], texts: {}, hits: [], sel: null, zoom: 1, meta: null, formVals: null, cur: 0, hasKruti: false }); TS.words = {}; TS.i = -1; tsMenu.remove();
      $('#eName').textContent = name;
      show('editor');
      await setupPages();
      $('#viewer').scrollTop = 0;
      setTool('select');
      updUndo();
    } finally { done(); }
  }

  async function reloadPdf() {
    const keep = $('#viewer').scrollTop;
    const { doc } = await loadPdfJs(S.bytes);
    if (S.pdf) S.pdf.destroy();
    S.pdf = doc; S.texts = {}; S.hits = []; S.sel = null; TS.words = {}; TS.i = -1; tsMenu.remove();
    await setupPages();
    $('#viewer').scrollTop = keep;
    renderVisible();
  }

  /* ---------------- page layout & rendering ---------------- */
  async function setupPages() {
    const host = $('#pages'); host.innerHTML = '';
    S.pages = [];
    for (let i = 1; i <= S.pdf.numPages; i++) {
      const pg = await S.pdf.getPage(i); const vp = pg.getViewport({ scale: 1 });
      const el = document.createElement('div'); el.className = 'page'; el.dataset.i = i - 1;
      el.innerHTML = `<canvas class="pc"></canvas><canvas class="ov"></canvas><span class="pno">${i}</span>`;
      host.appendChild(el);
      const p = { pg, vw: vp.width, vh: vp.height, el, pc: el.children[0], ov: el.children[1], rs: 0, k: 1 };
      S.pages.push(p);
      bindPage(p, i - 1);
    }
    while (S.annots.length < S.pages.length) S.annots.push([]);
    S.annots.length = S.pages.length;
    layout();
  }

  function fitScale() { const w = $('#viewer').clientWidth || 360; const mw = Math.max(...S.pages.map(p => p.vw), 1); return Math.min((w - 16) / mw, 1.8); }
  function layout() {
    if (!S.pages.length) return;
    S.sc = fitScale() * S.zoom;
    for (const p of S.pages) { p.el.style.width = p.vw * S.sc + 'px'; p.el.style.height = p.vh * S.sc + 'px'; }
    $('#zLbl').textContent = Math.round(S.zoom * 100) + '%';
    renderVisible();
    placeSel();
  }
  let rvPending = false;
  function renderVisible() {
    if (rvPending) return; rvPending = true;
    requestAnimationFrame(() => {
      rvPending = false;
      const v = $('#viewer'); const top = v.scrollTop, h = v.clientHeight;
      let cur = 0;
      S.pages.forEach((p, i) => {
        const y = p.el.offsetTop, ph = p.el.offsetHeight;
        if (y + ph / 2 < top + h / 2) cur = i;
        if (y + ph > top - h && y < top + 2 * h) renderPage(i);
        else if ((y + ph < top - 4 * h || y > top + 5 * h) && p.rs) { p.pc.width = p.pc.height = 0; p.ov.width = p.ov.height = 0; p.rs = 0; }
      });
      if (S.pages[0] && S.pages[0].el.offsetTop + 0 > top + h / 2) cur = 0;
      S.cur = cur; $('#ePageInfo').textContent = `${T('Page', 'पृष्ठ')} ${cur + 1} / ${S.pages.length}`;
    });
  }
  $('#viewer').addEventListener('scroll', renderVisible, { passive: true });
  window.addEventListener('resize', () => { if (!$('#editor').hidden) layout(); });

  async function renderPage(i) {
    const p = S.pages[i]; if (!p || p.rs === S.sc || p.busy) return;
    p.busy = true; const s = S.sc;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const k = Math.min(s * dpr, 4096 / Math.max(p.vw, p.vh));
    try {
      const vp = p.pg.getViewport({ scale: k });
      const c = document.createElement('canvas'); c.className = 'pc'; c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
      await p.pg.render({ canvasContext: c.getContext('2d'), viewport: vp, annotationMode: pdfjsLib.AnnotationMode.ENABLE }).promise;
      p.el.replaceChild(c, p.pc); p.pc = c; p.rs = s; p.k = k;
      p.ov.width = c.width; p.ov.height = c.height;
      drawOverlay(i);
      if (S.kv !== 'off' && !S.texts[i]) pageItems(i).then(it => { if (it.some(x => x.kruti)) { S.hasKruti = true; drawOverlay(i); if (S.tool === 'select' && !S.sel) renderProps(); } }).catch(() => { });
    } catch (e) { console.warn(e); }
    finally { p.busy = false; }
    if (S.sc !== s) renderPage(i);
  }

  function zoomTo(z) {
    const v = $('#viewer'); const fy = (v.scrollTop + v.clientHeight / 2) / (v.scrollHeight || 1); const fx = (v.scrollLeft + v.clientWidth / 2) / (v.scrollWidth || 1);
    S.zoom = clamp(z, 0.4, 5); layout();
    v.scrollTop = fy * v.scrollHeight - v.clientHeight / 2; v.scrollLeft = fx * v.scrollWidth - v.clientWidth / 2;
  }
  $('#zIn').onclick = $('#eZoomIn').onclick = () => zoomTo(S.zoom * 1.25);
  $('#zOut').onclick = $('#eZoomOut').onclick = () => zoomTo(S.zoom / 1.25);
  $('#viewer').addEventListener('wheel', e => { if (e.ctrlKey) { e.preventDefault(); zoomTo(S.zoom * (e.deltaY < 0 ? 1.1 : 0.9)); } }, { passive: false });
  // pinch zoom
  { let d0 = 0, z0 = 1; const v = $('#viewer');
    v.addEventListener('touchstart', e => { if (e.touches.length === 2) { d0 = Math.hypot(e.touches[0].clientX - e.touches[1].clientX, e.touches[0].clientY - e.touches[1].clientY); z0 = S.zoom; } }, { passive: true });
    v.addEventListener('touchmove', e => { if (e.touches.length === 2 && d0) { const d = Math.hypot(e.touches[0].clientX - e.touches[1].clientX, e.touches[0].clientY - e.touches[1].clientY); const z = clamp(z0 * d / d0, 0.4, 5); if (Math.abs(z - S.zoom) > 0.04) zoomTo(z); } }, { passive: true });
    v.addEventListener('touchend', () => { d0 = 0; }, { passive: true }); }

  /* ---------------- annotations: model & drawing ---------------- */
  const mctx = document.createElement('canvas').getContext('2d');
  const fontStr = (a, px) => `${a.ital ? 'italic ' : ''}${a.bold ? '700 ' : ''}${px}px "${a.font}", "Noto Sans Devanagari", sans-serif`;
  const fontOK = new Set();
  function fontKey(a) { return (a.bold ? 'b' : '') + a.font; }
  function ensureFont(a) {
    const key = fontKey(a); if (fontOK.has(key)) return null;
    return document.fonts.load(fontStr(a, 24), (a.text || 'अa').slice(0, 40)).then(() => { fontOK.add(key); clearMeasure(); redrawAll(); }).catch(() => fontOK.add(key));
  }
  function clearMeasure() { S.annots.forEach(l => l.forEach(a => { delete a._m; })); }
  function dispText(a) { return a.kruti ? Kruti.fromUnicode(a.text) : a.text; }
  function layoutText(a) {
    const key = [a.text, a.font, a.size, a.w, a.bold, a.kruti, a.border, !!a.bg].join('|');
    if (a._m && a._mk === key) return a._m;
    const t = dispText(a) || ' ';
    mctx.font = fontStr(a, a.size);
    const pad = a.border ? a.size * 0.4 : a.bg ? a.size * 0.18 : 0, lh = a.size * 1.32;
    const maxW = a.w ? Math.max(a.size, a.w - 2 * pad) : Infinity;
    const lines = [];
    for (const para of t.split('\n')) {
      if (maxW === Infinity) { lines.push(para); continue; }
      let line = '';
      for (const word of para.split(/(\s+)/)) { const test = line + word; if (mctx.measureText(test).width > maxW && line.trim()) { lines.push(line.trimEnd()); line = word.trimStart(); } else line = test; }
      lines.push(line);
    }
    const tw = Math.max(a.size * 0.5, ...lines.map(l => mctx.measureText(l).width));
    a._m = { lines, w: a.w || tw + 2 * pad, h: lines.length * lh + 2 * pad, pad, lh }; a._mk = key;
    return a._m;
  }
  function bbox(a) {
    if (a.t === 'text') { const m = layoutText(a); return { x: a.x, y: a.y, w: m.w, h: m.h }; }
    if (a.t === 'img') return { x: a.x, y: a.y, w: a.w, h: a.h };
    if (a.t === 'ink') { let x0 = 1e9, y0 = 1e9, x1 = -1e9, y1 = -1e9; for (let i = 0; i < a.pts.length; i += 2) { x0 = Math.min(x0, a.pts[i]); x1 = Math.max(x1, a.pts[i]); y0 = Math.min(y0, a.pts[i + 1]); y1 = Math.max(y1, a.pts[i + 1]); } const p = a.width / 2; return { x: x0 - p, y: y0 - p, w: x1 - x0 + 2 * p, h: y1 - y0 + 2 * p }; }
    const p = (a.width || 0) / 2; return { x: Math.min(a.x1, a.x2) - p, y: Math.min(a.y1, a.y2) - p, w: Math.abs(a.x2 - a.x1) + 2 * p, h: Math.abs(a.y2 - a.y1) + 2 * p };
  }
  function drawAnnot(ctx, a, s) {
    ctx.save(); ctx.globalAlpha = a.op ?? 1;
    ctx.lineCap = 'round'; ctx.lineJoin = 'round';
    const rotAbout = (cx, cy) => { if (a.rot) { ctx.translate(cx, cy); ctx.rotate(a.rot * Math.PI / 180); ctx.translate(-cx, -cy); } };
    if (a.t === 'text') {
      const m = layoutText(a);
      rotAbout((a.x + m.w / 2) * s, (a.y + m.h / 2) * s);
      ctx.translate(a.x * s, a.y * s);
      if (a.bg) { ctx.fillStyle = a.bg; ctx.fillRect(0, 0, m.w * s, m.h * s); }
      if (a.border) { ctx.strokeStyle = a.color; ctx.lineWidth = Math.max(1.2, a.size * 0.1) * s; const r = a.size * 0.25 * s, w = m.w * s, h = m.h * s; ctx.beginPath(); ctx.roundRect ? ctx.roundRect(0, 0, w, h, r) : ctx.rect(0, 0, w, h); ctx.stroke(); }
      ctx.fillStyle = a.color; ctx.font = fontStr(a, a.size * s); ctx.textBaseline = 'top';
      m.lines.forEach((ln, k) => {
        let x = m.pad;
        if (a.align === 'center' || a.align === 'right') { mctx.font = fontStr(a, a.size); const lw = mctx.measureText(ln).width; x = a.align === 'center' ? (m.w - lw) / 2 : m.w - m.pad - lw; }
        ctx.fillText(ln, x * s, (m.pad + k * m.lh + a.size * 0.12) * s);
      });
    } else if (a.t === 'img') {
      const im = S.imgs[a.src]; if (im && im.complete) { rotAbout((a.x + a.w / 2) * s, (a.y + a.h / 2) * s); ctx.drawImage(im, a.x * s, a.y * s, a.w * s, a.h * s); }
    } else if (a.t === 'ink') {
      ctx.strokeStyle = a.color; ctx.lineWidth = a.width * s; ctx.beginPath();
      const p = a.pts; ctx.moveTo(p[0] * s, p[1] * s);
      if (p.length === 2) ctx.lineTo(p[0] * s + 0.1, p[1] * s);
      for (let i = 2; i < p.length - 2; i += 2) { const mx = (p[i] + p[i + 2]) / 2, my = (p[i + 1] + p[i + 3]) / 2; ctx.quadraticCurveTo(p[i] * s, p[i + 1] * s, mx * s, my * s); }
      if (p.length > 2) ctx.lineTo(p[p.length - 2] * s, p[p.length - 1] * s);
      ctx.stroke();
    } else {
      const x1 = a.x1 * s, y1 = a.y1 * s, x2 = a.x2 * s, y2 = a.y2 * s; const w = x2 - x1, h = y2 - y1;
      ctx.strokeStyle = a.color; ctx.lineWidth = (a.width || 0) * s; ctx.fillStyle = a.fill || 'transparent';
      ctx.beginPath();
      if (a.t === 'rect') { ctx.rect(x1, y1, w, h); if (a.fill) ctx.fill(); }
      else if (a.t === 'ellipse') { ctx.ellipse(x1 + w / 2, y1 + h / 2, Math.abs(w / 2), Math.abs(h / 2), 0, 0, Math.PI * 2); if (a.fill) ctx.fill(); }
      else if (a.t === 'line' || a.t === 'arrow') {
        ctx.moveTo(x1, y1); ctx.lineTo(x2, y2);
        if (a.t === 'arrow') { const an = Math.atan2(y2 - y1, x2 - x1), L = Math.max(10 * s, a.width * 4 * s); ctx.moveTo(x2, y2); ctx.lineTo(x2 - L * Math.cos(an - 0.45), y2 - L * Math.sin(an - 0.45)); ctx.moveTo(x2, y2); ctx.lineTo(x2 - L * Math.cos(an + 0.45), y2 - L * Math.sin(an + 0.45)); }
      }
      else if (a.t === 'check') { ctx.moveTo(x1 + w * 0.08, y1 + h * 0.55); ctx.lineTo(x1 + w * 0.4, y1 + h * 0.88); ctx.lineTo(x1 + w * 0.94, y1 + h * 0.12); }
      else if (a.t === 'cross') { ctx.moveTo(x1 + w * 0.12, y1 + h * 0.12); ctx.lineTo(x2 - w * 0.12, y2 - h * 0.12); ctx.moveTo(x2 - w * 0.12, y1 + h * 0.12); ctx.lineTo(x1 + w * 0.12, y2 - h * 0.12); }
      if (a.width) ctx.stroke();
    }
    ctx.restore();
  }
  function drawOverlay(i) {
    const p = S.pages[i]; if (!p || !p.ov.width) return;
    const ctx = p.ov.getContext('2d'); const s = p.ov.width / p.vw;
    ctx.clearRect(0, 0, p.ov.width, p.ov.height);
    if (S.kv !== 'off' && S.texts[i]) drawKrutiView(ctx, i, s);
    for (const a of S.annots[i] || []) { if (a.t === 'text') ensureFont(a); drawAnnot(ctx, a, s); }
    if (TS.i === i && TS.a >= 0) drawTextSel(ctx, i, s);
    S.hits.forEach((h, k) => { if (h.i !== i) return; ctx.fillStyle = k === S.hit ? 'rgba(200,55,30,.45)' : 'rgba(255,170,0,.35)'; ctx.fillRect(h.x * s, h.y * s, h.w * s, h.h * s); });
  }
  function redrawAll() { S.pages.forEach((p, i) => drawOverlay(i)); placeSel(); }

  function clone(list) { return JSON.parse(JSON.stringify(list, (k, v) => k[0] === '_' ? undefined : v)); }
  function snapshot() { return { bytes: S.bytes, annots: clone(S.annots), meta: S.meta }; }
  function pushUndo() { S.undo.push(snapshot()); if (S.undo.length > 40) S.undo.shift(); S.redo = []; updUndo(); }
  async function restore(snap) {
    const reload = snap.bytes !== S.bytes;
    S.bytes = snap.bytes; S.annots = snap.annots; S.meta = snap.meta; S.sel = null;
    if (reload) { busy(T('Restoring…', 'वापस लाया जा रहा है…')); try { await reloadPdf(); } finally { done(); } }
    redrawAll(); updUndo(); renderProps();
  }
  $('#eUndo').onclick = () => { if (!S.undo.length) return; S.redo.push(snapshot()); restore(S.undo.pop()); };
  $('#eRedo').onclick = () => { if (!S.redo.length) return; S.undo.push(snapshot()); restore(S.redo.pop()); };
  function updUndo() { $('#eUndo').disabled = !S.undo.length; $('#eRedo').disabled = !S.redo.length; }

  /* ---------------- tools & pointer handling ---------------- */
  const TOOLS = [
    ['select', T('Select', 'चुनें'), 'i-select'], ['seltext', T('Select text', 'पाठ चुनें'), 'i-cursor'], ['text', T('Text', 'पाठ'), 'i-text'], ['edittext', T('Edit text', 'पाठ बदलें'), 'i-edit'], ['draw', T('Draw', 'बनाएँ'), 'i-draw'],
    ['hl', T('Highlight', 'हाइलाइट'), 'i-hl'], ['shape', T('Shapes', 'आकृतियाँ'), 'i-shape'], ['white', T('White-out', 'सफ़ेदी'), 'i-white'], ['sign', T('Sign', 'हस्ताक्षर'), 'i-sign'],
    ['stamp', T('Stamp', 'मुहर'), 'i-stamp'], ['image', T('Image', 'चित्र'), 'i-image'], ['note', T('Note', 'नोट'), 'i-note'], ['redact', T('Redact', 'छिपाएँ'), 'i-redact'], ['erase', T('Eraser', 'रबर'), 'i-erase']
  ];
  $('#toolbar').innerHTML = TOOLS.map(([id, l, ic]) => `<button data-t="${id}"><svg><use href="#${ic}"/></svg>${l}</button>`).join('');
  $('#toolbar').onclick = e => { const b = e.target.closest('[data-t]'); if (b) setTool(b.dataset.t); };
  const HINTS = { seltext: T('Touch and drag over text to select it', 'पाठ चुनने के लिए उस पर उँगली रखकर खींचें'), text: T('Tap where the text should go', 'जहाँ पाठ लिखना है वहाँ टैप करें'), edittext: T('Tap a line of existing text to change it', 'बदलने के लिए किसी पंक्ति पर टैप करें'), sign: T('Tap where the signature should go', 'जहाँ हस्ताक्षर लगाना है वहाँ टैप करें'), stamp: T('Tap where the stamp should go', 'जहाँ मुहर लगानी है वहाँ टैप करें'), image: T('Tap where the picture should go', 'जहाँ चित्र लगाना है वहाँ टैप करें'), note: T('Tap to add a note', 'नोट जोड़ने के लिए टैप करें'), white: T('Drag over what you want to hide', 'जिसे छिपाना है उस पर उँगली खींचें'), redact: T('Drag over content to black out — it is removed for good when you save', 'काला करने के लिए उँगली खींचें — सहेजने पर यह स्थायी रूप से हट जाएगा'), erase: T('Tap or drag over marks to remove them', 'हटाने के लिए निशानों पर टैप करें या उँगली खींचें') };
  function setTool(t, quiet) {
    S.tool = t; $$('#toolbar [data-t]').forEach(b => b.classList.toggle('on', b.dataset.t === t));
    $('#editor').classList.toggle('t-select', t === 'select');
    $('#editor').classList.toggle('t-seltext', t === 'seltext');
    if (t !== 'select') selectA(null);
    if (t !== 'seltext') clearTextSel();
    renderProps();
    if (HINTS[t] && !quiet) toast(HINTS[t], 2000);
  }

  function ptOf(e, p) { const r = p.el.getBoundingClientRect(); return { x: (e.clientX - r.left) / S.sc, y: (e.clientY - r.top) / S.sc }; }
  function hitTest(i, pt) {
    const list = S.annots[i] || []; const pad = 8 / S.sc;
    for (let k = list.length - 1; k >= 0; k--) {
      const a = list[k], b = bbox(a);
      if (pt.x < b.x - pad || pt.x > b.x + b.w + pad || pt.y < b.y - pad || pt.y > b.y + b.h + pad) continue;
      if (a.t === 'ink' || a.t === 'line' || a.t === 'arrow') {
        const pts = a.t === 'ink' ? a.pts : [a.x1, a.y1, a.x2, a.y2]; const tol = a.width / 2 + pad;
        if (pts.length === 2 && Math.hypot(pts[0] - pt.x, pts[1] - pt.y) < tol) return a;
        for (let j = 0; j < pts.length - 2; j += 2) if (segDist(pt.x, pt.y, pts[j], pts[j + 1], pts[j + 2], pts[j + 3]) < tol) return a;
        continue;
      }
      return a;
    }
    return null;
  }
  function segDist(px, py, x1, y1, x2, y2) { const dx = x2 - x1, dy = y2 - y1, l = dx * dx + dy * dy; let t = l ? ((px - x1) * dx + (py - y1) * dy) / l : 0; t = clamp(t, 0, 1); return Math.hypot(px - x1 - t * dx, py - y1 - t * dy); }
  function moveA(a, dx, dy) { if (a.t === 'text' || a.t === 'img') { a.x += dx; a.y += dy; } else if (a.t === 'ink') { for (let i = 0; i < a.pts.length; i += 2) { a.pts[i] += dx; a.pts[i + 1] += dy; } } else { a.x1 += dx; a.x2 += dx; a.y1 += dy; a.y2 += dy; } }
  function removeA(i, a) { const l = S.annots[i]; const k = l.indexOf(a); if (k >= 0) l.splice(k, 1); }

  let drag = null, lpT = 0, lpMoved = false, lpStart = null;
  function bindPage(p, i) {
    const ov = p.ov;
    ov.addEventListener('touchstart', e => { if (S.tool === 'select' && e.touches.length === 1) { const t = e.touches[0]; if (hitTest(i, ptOf(t, p))) e.preventDefault(); } }, { passive: false });
    ov.addEventListener('pointerdown', e => onDown(e, p, i));
    ov.addEventListener('pointermove', e => onMove(e, p, i));
    ov.addEventListener('pointerup', e => onUp(e, p, i));
    ov.addEventListener('pointercancel', e => onUp(e, p, i));
    ov.addEventListener('dblclick', e => { const a = hitTest(i, ptOf(e, p)); if (a && a.t === 'text') editText(i, a); });
  }
  function onDown(e, p, i) {
    if (e.button > 0) return;
    const pt = ptOf(e, p); const t = S.tool;
    const cap = () => { try { p.ov.setPointerCapture(e.pointerId); } catch { } };
    if (t === 'seltext') { textSelDown(e, p, i, pt); cap(); return; }
    if (t === 'select') {
      const a = hitTest(i, pt);
      if (!a && e.pointerType === 'mouse') { selectA(null); setTool('seltext', true); textSelDown(e, p, i, pt); cap(); return; }
      if (!a) { clearTimeout(lpT); const sx = e.clientX, sy = e.clientY; lpT = setTimeout(() => { if (lpMoved) return; setTool('seltext', true); textSelDown(e, p, i, pt, true); }, 520); lpMoved = false; lpStart = [sx, sy]; }
      if (a) { if (S.sel && S.sel.a === a && a.t === 'text' && e.pointerType !== 'mouse' && Date.now() - (S.sel.at || 0) > 350 && Date.now() - (S.sel.at || 0) < 900) { editText(i, a); return; } selectA({ i, a, at: Date.now() }); drag = { mode: 'move', i, a, last: pt, moved: false }; cap(); }
      else selectA(null);
      return;
    }
    if (t === 'erase') { pushUndo(); drag = { mode: 'erase', i }; eraseAt(i, pt); cap(); return; }
    if (t === 'draw' || (t === 'hl' && P.hlMode === 'free')) {
      pushUndo();
      const a = t === 'draw' ? { t: 'ink', pts: [pt.x, pt.y], color: P.color, width: P.width, op: P.op } : { t: 'ink', pts: [pt.x, pt.y], color: P.hl, width: 14, op: 0.38 };
      S.annots[i].push(a); drag = { mode: 'ink', i, a }; cap(); drawOverlay(i); return;
    }
    if (t === 'shape' || t === 'white' || t === 'redact' || t === 'hl') {
      pushUndo();
      let a;
      if (t === 'white') a = { t: 'rect', x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y, width: 0, fill: '#ffffff', color: '#ffffff' };
      else if (t === 'redact') a = { t: 'rect', x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y, width: 0, fill: '#000000', color: '#000000', redact: true };
      else if (t === 'hl') a = { t: 'rect', x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y, width: 0, fill: P.hl, color: P.hl, op: 0.38 };
      else a = { t: P.shape, x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y, width: P.width, color: P.color, fill: P.fill && (P.shape === 'rect' || P.shape === 'ellipse') ? P.color : null, op: P.op };
      S.annots[i].push(a); drag = { mode: 'shape', i, a, sx: pt.x, sy: pt.y }; cap(); return;
    }
    if (t === 'text' || t === 'note') { textDialog(i, pt, t === 'note' ? { bg: '#fff2a8', border: false, size: 12, color: '#161412', w: 160, font: P.font } : null); return; }
    if (t === 'edittext') { editExisting(i, pt); return; }
    if (t === 'stamp') { stampSheet(i, pt); return; }
    if (t === 'sign') { signSheet(i, pt); return; }
    if (t === 'image') { addImageAt(i, pt); return; }
  }
  function onMove(e, p, i) {
    if (lpStart && Math.hypot(e.clientX - lpStart[0], e.clientY - lpStart[1]) > 10) { lpMoved = true; clearTimeout(lpT); }
    if (!drag || drag.i !== i) return;
    const pt = ptOf(e, p);
    if (drag.mode === 'tsel') { textSelMove(pt); return; }
    if (drag.mode === 'move') { const dx = pt.x - drag.last.x, dy = pt.y - drag.last.y; if (!drag.moved && Math.hypot(dx, dy) * S.sc < 3) return; if (!drag.moved) { pushUndoBefore(drag.a, i); drag.moved = true; } moveA(drag.a, dx, dy); drag.last = pt; drawOverlay(i); placeSel(); }
    else if (drag.mode === 'ink') { const a = drag.a, n = a.pts.length; if (Math.hypot(pt.x - a.pts[n - 2], pt.y - a.pts[n - 1]) * S.sc > 1.5) { a.pts.push(pt.x, pt.y); drawOverlay(i); } }
    else if (drag.mode === 'shape') { const a = drag.a; a.x2 = pt.x; a.y2 = pt.y; if (e.shiftKey && (a.t === 'rect' || a.t === 'ellipse')) { const d = Math.max(Math.abs(a.x2 - a.x1), Math.abs(a.y2 - a.y1)); a.x2 = a.x1 + Math.sign(a.x2 - a.x1 || 1) * d; a.y2 = a.y1 + Math.sign(a.y2 - a.y1 || 1) * d; } drawOverlay(i); }
    else if (drag.mode === 'erase') eraseAt(i, pt);
    else if (drag.mode === 'resize') resizeTo(pt);
  }
  function pushUndoBefore(a, i) { const k = S.annots[i].indexOf(a); pushUndo(); S.sel.k = k; }
  function onUp(e, p, i) {
    clearTimeout(lpT); lpStart = null;
    if (!drag) return;
    if (drag.mode === 'tsel') { drag = null; textSelUp(); return; }
    if (drag.mode === 'shape') {
      const a = drag.a; const small = Math.abs(a.x2 - a.x1) * S.sc < 6 && Math.abs(a.y2 - a.y1) * S.sc < 6;
      if (small) { if (a.t === 'check' || a.t === 'cross') { const d = 16; a.x1 -= d / 2; a.y1 -= d / 2; a.x2 = a.x1 + d; a.y2 = a.y1 + d; } else { removeA(i, a); S.undo.pop(); updUndo(); } }
      else { if (a.t === 'rect' || a.t === 'ellipse' || a.t === 'check' || a.t === 'cross') { const x1 = Math.min(a.x1, a.x2), x2 = Math.max(a.x1, a.x2), y1 = Math.min(a.y1, a.y2), y2 = Math.max(a.y1, a.y2); Object.assign(a, { x1, x2, y1, y2 }); } }
      drawOverlay(i);
    }
    if (drag.mode === 'move' && !drag.moved && S.sel && S.sel.a === drag.a) placeSel();
    drag = null;
  }
  function eraseAt(i, pt) { const a = hitTest(i, pt); if (a) { removeA(i, a); drawOverlay(i); } }

  /* selection box */
  const selBox = document.createElement('div'); selBox.className = 'selbox'; selBox.innerHTML = '<div class="h"></div>';
  const mini = document.createElement('div'); mini.className = 'mini';
  function selectA(sel) { S.sel = sel; placeSel(); renderProps(); }
  function placeSel() {
    const sel = S.sel;
    if (!sel || !S.pages[sel.i] || !S.annots[sel.i].includes(sel.a)) { selBox.remove(); mini.remove(); if (sel) S.sel = null; return; }
    const p = S.pages[sel.i], b = bbox(sel.a), s = S.sc;
    Object.assign(selBox.style, { left: b.x * s - 4 + 'px', top: b.y * s - 4 + 'px', width: b.w * s + 8 + 'px', height: b.h * s + 8 + 'px' });
    if (selBox.parentNode !== p.el) p.el.appendChild(selBox);
    const a = sel.a;
    mini.innerHTML = (a.t === 'text' ? '<button data-m="edit">' + T('Edit', 'बदलें') + '</button>' : '') +
      '<button data-m="dup" title="Duplicate"><svg><use href="#i-dup"/></svg></button>' +
      (a.t === 'text' || a.t === 'img' ? '<button data-m="rot" title="Rotate"><svg><use href="#i-rotate"/></svg></button>' : '') +
      '<button data-m="front" title="Bring to front">' + T('Front', 'आगे') + '</button><button data-m="del" title="Delete"><svg><use href="#i-trash"/></svg></button>';
    if (mini.parentNode !== p.el) p.el.appendChild(mini);
    const mw = mini.offsetWidth || 200;
    mini.style.left = clamp(b.x * s, 0, Math.max(0, p.vw * s - mw)) + 'px';
    mini.style.top = (b.y * s > 54 ? b.y * s - 50 : (b.y + b.h) * s + 14) + 'px';
  }
  mini.addEventListener('pointerdown', e => e.stopPropagation());
  mini.onclick = e => {
    const b = e.target.closest('[data-m]'); if (!b || !S.sel) return; const { i, a } = S.sel; const m = b.dataset.m;
    if (m === 'edit') return editText(i, a);
    pushUndo();
    if (m === 'del') { removeA(i, a); S.sel = null; }
    else if (m === 'dup') { const c = clone([a])[0]; moveA(c, 14, 14); S.annots[i].push(c); S.sel = { i, a: c }; }
    else if (m === 'rot') { a.rot = ((a.rot || 0) + 90) % 360; }
    else if (m === 'front') { removeA(i, a); S.annots[i].push(a); }
    drawOverlay(i); placeSel(); renderProps();
  };
  selBox.firstChild.addEventListener('pointerdown', e => {
    e.stopPropagation(); if (!S.sel) return; const { i, a } = S.sel;
    pushUndo(); S.sel = { i, a: S.annots[i][S.annots[i].indexOf(a)] };
    drag = { mode: 'resize', i, a, b: bbox(a), o: clone([a])[0] };
    const h = selBox.firstChild; try { h.setPointerCapture(e.pointerId); } catch { }
    const mv = ev => resizeTo(ptOf(ev, S.pages[i])); const up = () => { h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); drag = null; };
    h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up);
  });
  function resizeTo(pt) {
    if (!drag || drag.mode !== 'resize') return;
    const { a, b, o, i } = drag; const fx = Math.max(0.05, (pt.x - b.x) / b.w), fy = Math.max(0.05, (pt.y - b.y) / b.h);
    if (a.t === 'text') { a.size = Math.max(4, o.size * fx); if (o.w) a.w = o.w * fx; delete a._m; }
    else if (a.t === 'img') { a.w = Math.max(8, o.w * fx); a.h = a.w * o.h / o.w; }
    else if (a.t === 'ink') { for (let k = 0; k < a.pts.length; k += 2) { a.pts[k] = b.x + (o.pts[k] - b.x) * fx; a.pts[k + 1] = b.y + (o.pts[k + 1] - b.y) * fy; } }
    else { a.x1 = b.x + (o.x1 - b.x) * fx; a.x2 = b.x + (o.x2 - b.x) * fx; a.y1 = b.y + (o.y1 - b.y) * fy; a.y2 = b.y + (o.y2 - b.y) * fy; }
    drawOverlay(i); placeSel();
  }
  document.addEventListener('keydown', e => {
    if ($('#editor').hidden || !$('#sheet').hidden || /INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)) return;
    if ((e.key === 'Delete' || e.key === 'Backspace') && S.sel) { pushUndo(); removeA(S.sel.i, S.sel.a); const i = S.sel.i; S.sel = null; drawOverlay(i); placeSel(); e.preventDefault(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); (e.shiftKey ? $('#eRedo') : $('#eUndo')).click(); }
    if (e.key === 'Escape') { selectA(null); clearTextSel(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c' && TS.i >= 0 && TS.a >= 0) { e.preventDefault(); copyText(selText()); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a' && S.tool === 'seltext') { e.preventDefault(); const i = TS.i >= 0 ? TS.i : S.cur; pageWords(i).then(ws => { if (!ws.length) return; TS.i = i; TS.a = 0; TS.b = ws.length - 1; drawOverlay(i); textSelUp(); }); }
  });

  /* ---------------- properties bar ---------------- */
  function swatches(cur, key) { return COLORS.map(c => `<button class="sw${c === cur ? ' on' : ''}" data-c="${c}" data-k="${key}" style="background:${c}" aria-label="Colour ${c}"></button>`).join('') + `<label><input type="color" data-k="${key}" value="${/^#[0-9a-f]{6}$/i.test(cur) ? cur : '#161412'}" style="width:34px;height:34px;border:0;background:none;padding:0"></label>`; }
  function renderProps() {
    const el = $('#props'); const t = S.tool; const sel = S.sel && S.sel.a;
    let h = '';
    if (t === 'select' && sel) {
      if (sel.t === 'text') h = `${swatches(sel.color, 'color')}<label>${T('Size','आकार')}<input type="range" min="6" max="96" value="${Math.round(sel.size)}" data-p="size"></label><select data-p="font">${fontList().map(f => `<option value="${esc(f)}"${f === sel.font ? ' selected' : ''}>${esc(fontLabel(f))}</option>`).join('')}</select><button class="chip${sel.bold ? ' on' : ''}" data-tog="bold"><b>B</b></button><label>${T('Opacity','पारदर्शिता')}<input type="range" min="10" max="100" value="${Math.round((sel.op ?? 1) * 100)}" data-p="op"></label>`;
      else if (sel.t === 'img') h = `<label>${T('Opacity','पारदर्शिता')}<input type="range" min="10" max="100" value="${Math.round((sel.op ?? 1) * 100)}" data-p="op"></label>`;
      else h = `${swatches(sel.color, 'color')}${sel.width ? `<label>${T('Width','मोटाई')}<input type="range" min="1" max="30" value="${sel.width}" data-p="width"></label>` : ''}<label>${T('Opacity','पारदर्शिता')}<input type="range" min="10" max="100" value="${Math.round((sel.op ?? 1) * 100)}" data-p="op"></label>`;
    } else if (t === 'select') {
      h = `<button class="chip" data-act="seltext">${T('Select text', 'पाठ चुनें')}</button>${S.hasKruti || S.kv === 'on' ? `<button class="chip on" data-act="kruti">${T('Krutidev → Hindi', 'कृतिदेव → हिंदी')}</button>` : ''}<button class="chip" data-act="textview">${T('Page text', 'पृष्ठ का पाठ')}</button><button class="chip" data-act="night">${S.night ? T('Day mode', 'दिन मोड') : T('Night mode', 'रात मोड')}</button><button class="chip" data-act="fit">${T('Fit width', 'चौड़ाई में फ़िट')}</button><span class="hint">${T('Touch and hold text to select it. Tap a mark to move or delete it.', 'पाठ चुनने के लिए उस पर उँगली दबाए रखें। किसी निशान को हिलाने या हटाने के लिए टैप करें।')}</span>`;
    } else if (t === 'text' || t === 'edittext' || t === 'note') {
      h = `${swatches(P.color, 'color')}<label>${T('Size','आकार')}<input type="range" min="6" max="72" value="${P.size}" data-p="size"></label><select data-p="font">${fontList().map(f => `<option value="${esc(f)}"${f === P.font ? ' selected' : ''}>${esc(fontLabel(f))}</option>`).join('')}</select><button class="chip${P.bold ? ' on' : ''}" data-tog="bold"><b>B</b></button>`;
    } else if (t === 'draw') {
      h = `${swatches(P.color, 'color')}<label>${T('Width','मोटाई')}<input type="range" min="1" max="24" value="${P.width}" data-p="width"></label><label>${T('Opacity','पारदर्शिता')}<input type="range" min="10" max="100" value="${Math.round(P.op * 100)}" data-p="op"></label>`;
    } else if (t === 'hl') {
      h = ['#ffd400', '#7be07b', '#ff8fc8', '#7cc7ff', '#ffa94d'].map(c => `<button class="sw${c === P.hl ? ' on' : ''}" data-c="${c}" data-k="hl" style="background:${c}"></button>`).join('') + `<button class="chip${P.hlMode === 'free' ? ' on' : ''}" data-hm="free">${T('Freehand','हाथ से')}</button><button class="chip${P.hlMode === 'box' ? ' on' : ''}" data-hm="box">${T('Box','बॉक्स')}</button>`;
    } else if (t === 'shape') {
      h = [['rect', '▭'], ['ellipse', '◯'], ['line', '╱'], ['arrow', '→'], ['check', '✓'], ['cross', '✕']].map(([s, l]) => `<button class="chip${P.shape === s ? ' on' : ''}" data-sh="${s}">${l}</button>`).join('') + swatches(P.color, 'color') + `<label>${T('Width','मोटाई')}<input type="range" min="1" max="20" value="${P.width}" data-p="width"></label><button class="chip${P.fill ? ' on' : ''}" data-tog="fill">${T('Filled','भरा हुआ')}</button>`;
    } else if (HINTS[t]) h = `<span class="hint">${esc(HINTS[t])}</span>`;
    el.innerHTML = h;
  }
  $('#props').addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    const sel = S.tool === 'select' && S.sel && S.sel.a;
    if (b.dataset.c) { if (sel) { pushUndo(); sel.color = b.dataset.c; if (sel.t === 'rect' && sel.fill) sel.fill = b.dataset.c; if (sel.t === 'ellipse' && sel.fill) sel.fill = b.dataset.c; drawOverlay(S.sel.i); } else P[b.dataset.k] = b.dataset.c; }
    else if (b.dataset.tog) { if (sel) { pushUndo(); sel[b.dataset.tog] = !sel[b.dataset.tog]; delete sel._m; ensureFont(sel); drawOverlay(S.sel.i); placeSel(); } else P[b.dataset.tog] = !P[b.dataset.tog]; }
    else if (b.dataset.sh) P.shape = b.dataset.sh;
    else if (b.dataset.hm) P.hlMode = b.dataset.hm;
    else if (b.dataset.act === 'night') { S.night = !S.night; $('#editor').classList.toggle('night', S.night); }
    else if (b.dataset.act === 'fit') zoomTo(1);
    else if (b.dataset.act === 'textview') return textView();
    else if (b.dataset.act === 'seltext') return setTool('seltext');
    else if (b.dataset.act === 'kruti') return krutiSheet();
    saveProps(); renderProps();
  });
  $('#props').addEventListener('input', e => {
    const x = e.target; const sel = S.tool === 'select' && S.sel && S.sel.a;
    let k = x.dataset.p || x.dataset.k; if (!k) return;
    let v = x.type === 'range' ? +x.value : x.value; if (k === 'op') v = v / 100;
    if (sel) { if (!x._pushed) { pushUndo(); x._pushed = true; } sel[k] = v; if (k === 'color' && sel.fill && sel.t !== 'text') sel.fill = v; delete sel._m; if (sel.t === 'text') ensureFont(sel); drawOverlay(S.sel.i); placeSel(); }
    else { P[k] = v; saveProps(); }
  });

  /* ---------------- text tool ---------------- */
  function textDialog(i, pt, preset, existing, onDone) {
    const a = existing || Object.assign({ t: 'text', x: pt.x, y: pt.y, text: '', font: P.font, size: P.size, color: P.color, bold: P.bold, bg: '', border: false, align: 'left', op: 1, kruti: false }, preset || {});
    const bgOpts = [['', T('None', 'कोई नहीं')], ['#ffffff', T('White (covers below)', 'सफ़ेद (नीचे का ढकें)')], ['#fff2a8', T('Yellow note', 'पीला नोट')], ['#e8f1ff', T('Light blue', 'हल्का नीला')]];
    const body = `<label class="fld">${T('Text — type in English or हिंदी (Unicode)','पाठ — English या हिंदी (यूनिकोड) में लिखें')}<textarea id="tdT" dir="auto" placeholder="${T('Type here…', 'यहाँ लिखें…')}">${esc(a.text)}</textarea></label>
      <div class="row"><label class="fld">${T('Font','फ़ॉन्ट')}<select id="tdF">${fontList().map(f => `<option value="${esc(f)}"${f === a.font ? ' selected' : ''}>${esc(fontLabel(f))}</option>`).join('')}</select></label>
      <label class="fld">${T('Size (pt)','आकार (pt)')}<input id="tdS" type="number" min="4" max="200" value="${Math.round(a.size * 10) / 10}"></label></div>
      <div class="row"><label class="fld">${T('Colour','रंग')}<input id="tdC" type="color" value="${a.color}" style="height:44px;width:100%"></label>
      <label class="fld">${T('Background','पृष्ठभूमि')}<select id="tdB">${bgOpts.map(([v, l]) => `<option value="${v}"${v === (a.bg || '') ? ' selected' : ''}>${l}</option>`).join('')}</select></label></div>
      <div class="row"><label class="chk"><input type="checkbox" id="tdBold"${a.bold ? ' checked' : ''}> ${T('Bold','बोल्ड')}</label><label class="chk"><input type="checkbox" id="tdBox"${a.border ? ' checked' : ''}> ${T('Box border','बॉक्स किनारा')}</label>
      <label class="fld">${T('Align','संरेखण')}<select id="tdA">${[['left', T('Left', 'बाएँ')], ['center', T('Centre', 'बीच')], ['right', T('Right', 'दाएँ')]].map(([v, l]) => `<option value="${v}"${v === a.align ? ' selected' : ''}>${l}</option>`).join('')}</select></label></div>
      <div class="pactions"><button class="btn" id="tdK2U" type="button">${T('Pasted Krutidev → Unicode','चिपकाया कृतिदेव → यूनिकोड')}</button>${krutiFontLoaded ? `<label class="chk"><input type="checkbox" id="tdKr"${a.kruti ? ' checked' : ''}> ${T('Write in Kruti Dev font','कृतिदेव फ़ॉन्ट में लिखें')}</label>` : ''}</div>
      <p class="hint">${krutiFontLoaded ? 'With “Write in Kruti Dev font”, your Unicode typing is converted and drawn in your Kruti Dev font.' : 'To write in the Kruti Dev font itself, load your Kruti Dev .ttf under Hindi tools.'}</p>`;
    openSheet(existing ? T('Edit text', 'पाठ बदलें') : T('Add text', 'पाठ जोड़ें'), body, [
      { label: T('Cancel', 'रद्द करें') },
      { label: existing ? T('Update', 'अपडेट करें') : T('Add', 'जोड़ें'), primary: true, on: () => {
        const text = $('#tdT').value; if (!text.trim()) return;
        if (!existing) pushUndo(); else pushUndo();
        Object.assign(a, { text, font: $('#tdF').value, size: clamp(+$('#tdS').value || 14, 4, 200), color: $('#tdC').value, bg: $('#tdB').value, bold: $('#tdBold').checked, border: $('#tdBox').checked, align: $('#tdA').value, kruti: !!($('#tdKr') && $('#tdKr').checked) });
        if (a.kruti) a.font = 'KrutiUser';
        delete a._m;
        if (!existing) S.annots[i].push(a);
        if (!existing) { P.font = a.font === 'KrutiUser' ? P.font : a.font; P.size = a.size; P.color = a.color; P.bold = a.bold; saveProps(); }
        const f = ensureFont(a);
        (f || Promise.resolve()).then(() => { drawOverlay(i); placeSel(); });
        drawOverlay(i);
        if (onDone) onDone(a);
        if (S.tool === 'text' || S.tool === 'note' || S.tool === 'edittext') { setTool('select'); selectA({ i, a }); }
      } }]);
    $('#tdK2U').onclick = () => { const t = $('#tdT'); t.value = Kruti.toUnicode(t.value); };
    setTimeout(() => $('#tdT') && $('#tdT').focus(), 60);
  }
  function editText(i, a) { textDialog(i, null, null, a); }

  async function editExisting(i, pt) {
    const items = await pageItems(i);
    let best = null, area = 1e12;
    for (const it of items) { if (pt.x >= it.x - 2 && pt.x <= it.x + it.w + 2 && pt.y >= it.y - 2 && pt.y <= it.y + it.h * 1.25 + 2) { const ar = it.w * it.h; if (ar < area) { area = ar; best = it; } } }
    if (!best) { toast(T('No text found there. Scanned pages have no text — use White-out + Text, or OCR.', 'वहाँ कोई पाठ नहीं मिला। स्कैन पृष्ठों में पाठ नहीं होता — सफ़ेदी + पाठ या OCR का उपयोग करें।')); return; }
    // grow to whole line on same baseline
    const line = items.filter(it => Math.abs(it.y - best.y) < best.h * 0.35 && Math.abs(it.h - best.h) < best.h * 0.3).sort((a, b) => a.x - b.x);
    let segs = [best]; let k = line.indexOf(best);
    for (let j = k - 1; j >= 0 && segs[0].x - (line[j].x + line[j].w) < best.h * 1.2; j--) segs.unshift(line[j]);
    for (let j = k + 1; j < line.length && line[j].x - (segs[segs.length - 1].x + segs[segs.length - 1].w) < best.h * 1.2; j++) segs.push(line[j]);
    const x0 = segs[0].x, x1 = Math.max(...segs.map(s => s.x + s.w)), y0 = Math.min(...segs.map(s => s.y)), h = best.h;
    const text = joinSegs(segs, true);
    const serif = /times|serif|roman|georgia|tinos|mangal/i.test(best.font);
    const isHindi = /[ऀ-ॿ]/.test(text);
    textDialog(i, { x: x0, y: y0 - h * 0.12 }, { text, size: h / 1.0, font: isHindi ? (serif ? 'Noto Serif Devanagari' : 'Noto Sans Devanagari') : (serif ? 'Tinos' : 'Arimo'), color: '#000000', bold: best.bold }, null, () => {
      S.annots[i].splice(S.annots[i].length - 1, 0, { t: 'rect', x1: x0 - 1, y1: y0 - h * 0.08, x2: x1 + 1, y2: y0 + h * 1.22, width: 0, fill: '#ffffff', color: '#ffffff' });
      drawOverlay(i);
    });
  }

  /* ---------------- page text (with Krutidev detection) ---------------- */
  async function pageItems(i) {
    if (S.texts[i]) return S.texts[i];
    const pg = S.pages[i].pg; const vp = pg.getViewport({ scale: 1 });
    const tc = await pg.getTextContent();
    try { await pg.getOperatorList(); } catch { }
    const fobj = id => { try { return pg.commonObjs.has(id) ? pg.commonObjs.get(id) : null; } catch { return null; } };
    const fname = id => { const f = fobj(id); return f ? (f.name || '') : ''; };
    const items = []; let kr = 0;
    for (const it of tc.items) {
      if (!it.str) continue;
      const tx = pdfjsLib.Util.transform(vp.transform, it.transform); const h = Math.hypot(tx[2], tx[3]) || it.height || 10;
      const fn = fname(it.fontName); const kruti = Kruti.isKrutiFont(fn); if (kruti) kr++;
      const fo = fobj(it.fontName);
      items.push({ str: it.str, x: tx[4], y: tx[5] - h * 0.85, w: Math.abs(it.width) * vp.scale, h, kruti, font: fn, bold: /bold|black|heavy/i.test(fn), eol: it.hasEOL, missing: !!(fo && fo.missingFile) });
    }
    if (S.krutiMode === 'on') items.forEach(x => x.kruti = !/[ऀ-ॿ]/.test(x.str));
    else if (S.krutiMode === 'off') items.forEach(x => x.kruti = false);
    else if (!kr) { const all = items.map(x => x.str).join(' '); if (Kruti.looksKruti(all)) items.forEach(x => { if (!/^[\x20-\x7e]*\b(the|and|of|to|is|in)\b/i.test(x.str)) x.kruti = true; }); }
    S.texts[i] = items;
    return items;
  }
  function joinSegs(segs, conv) {
    let out = '', run = '', prev = null;
    const flush = () => { if (run) { out += conv ? Kruti.toUnicode(run) : run; run = ''; } };
    for (const s of segs) {
      const gap = prev ? s.x - (prev.x + prev.w) : 0; const sp = prev && gap > s.h * 0.18 ? ' ' : '';
      if (s.kruti) { if (sp) { if (run) run += ' '; else out += ' '; } run += s.str; }
      else { flush(); out += sp + s.str; }
      prev = s;
    }
    flush();
    return out.replace(/\s+/g, ' ').trim();
  }
  async function pageLines(i, conv = true) {
    const items = (await pageItems(i)).filter(x => x.str.trim() || x.str === ' ').slice().sort((a, b) => a.y - b.y || a.x - b.x);
    const lines = [];
    for (const it of items) {
      if (!it.str.trim()) continue;
      const L = lines.find(l => Math.abs(l.y - it.y) < Math.min(l.h, it.h) * 0.5);
      if (L) { L.segs.push(it); L.h = Math.max(L.h, it.h); } else lines.push({ y: it.y, h: it.h, segs: [it] });
    }
    lines.sort((a, b) => a.y - b.y);
    for (const l of lines) { l.segs.sort((a, b) => a.x - b.x); l.text = joinSegs(l.segs, conv); l.x = l.segs[0].x; l.x2 = Math.max(...l.segs.map(s => s.x + s.w)); l.bold = l.segs.every(s => s.bold); }
    return lines;
  }
  async function pageTextStr(i, conv = true) { return (await pageLines(i, conv)).map(l => l.text).join('\n'); }

  function textView() {
    const i = S.cur;
    openSheet(`Text of page ${i + 1}`, `<div class="seg" id="tvK"><button data-v="auto"${S.krutiMode === 'auto' ? ' class="on"' : ''}>${T('Auto-detect Krutidev','कृतिदेव स्वतः पहचानें')}</button><button data-v="on"${S.krutiMode === 'on' ? ' class="on"' : ''}>${T('Treat as Krutidev','कृतिदेव मानें')}</button><button data-v="off"${S.krutiMode === 'off' ? ' class="on"' : ''}>${T('As is','जैसा है')}</button></div><textarea class="out" id="tvOut" readonly>${T('Reading…','पढ़ा जा रहा है…')}</textarea><p class="hint">${T('Krutidev text is shown converted to Unicode so you can copy it into any app.','कृतिदेव पाठ यूनिकोड में बदलकर दिखाया गया है, ताकि किसी भी ऐप में कॉपी कर सकें।')}</p>`,
      [{ label: T('Copy', 'कॉपी करें'), on: async () => { try { await navigator.clipboard.writeText($('#tvOut').value); toast(T('Copied', 'कॉपी हो गया')); } catch { $('#tvOut').select(); toast(T('Select all and copy', 'सब चुनें और कॉपी करें')); } return false; } }, { label: T('Done', 'हो गया'), primary: true }]);
    const fill = async () => { $('#tvOut').value = (await pageTextStr(i)) || '(No text on this page — it may be a scan. Use OCR.)'; };
    $('#tvK').onclick = e => { const b = e.target.closest('[data-v]'); if (!b) return; S.krutiMode = b.dataset.v; S.texts = {}; $$('#tvK button').forEach(x => x.classList.toggle('on', x === b)); fill(); };
    fill();
  }

  /* ---------------- search ---------------- */
  $('#eSearch').onclick = () => { $('#searchBar').hidden = false; $('#searchIn').focus(); };
  $('#searchClose').onclick = () => { $('#searchBar').hidden = true; S.hits = []; S.hit = -1; redrawAll(); $('#searchCount').textContent = '0'; };
  let sT;
  $('#searchIn').addEventListener('input', () => { clearTimeout(sT); sT = setTimeout(runSearch, 300); });
  $('#searchIn').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); stepHit(e.shiftKey ? -1 : 1); } });
  $('#searchNext').onclick = () => stepHit(1); $('#searchPrev').onclick = () => stepHit(-1);
  async function runSearch() {
    const q = $('#searchIn').value.trim().toLowerCase(); S.hits = []; S.hit = -1;
    if (q.length >= 1) {
      for (let i = 0; i < S.pages.length; i++) {
        for (const it of await pageItems(i)) {
          const s = (it.kruti ? Kruti.toUnicode(it.str) : it.str).toLowerCase(); let from = 0, k;
          while ((k = s.indexOf(q, from)) >= 0) { const f = s.length ? it.w / s.length : 0; S.hits.push({ i, x: it.x + (it.kruti ? 0 : k * f), y: it.y, w: it.kruti ? it.w : Math.max(4, q.length * f), h: it.h * 1.15 }); from = k + q.length; }
        }
      }
    }
    $('#searchCount').textContent = S.hits.length ? `0/${S.hits.length}` : '0';
    redrawAll(); if (S.hits.length) stepHit(1);
  }
  function stepHit(d) {
    if (!S.hits.length) return; S.hit = (S.hit + d + S.hits.length) % S.hits.length; const h = S.hits[S.hit];
    $('#searchCount').textContent = `${S.hit + 1}/${S.hits.length}`;
    const p = S.pages[h.i]; const v = $('#viewer'); v.scrollTop = p.el.offsetTop + h.y * S.sc - v.clientHeight / 3; v.scrollLeft = Math.max(0, p.el.offsetLeft + h.x * S.sc - 40);
    redrawAll();
  }

  /* ---------------- text selection (copy, highlight, underline, strike, cut) ---------------- */
  const TS = { i: -1, a: -1, b: -1, words: {}, end: 'b' };
  const tsMenu = document.createElement('div'); tsMenu.className = 'mini tsmenu';
  async function pageWords(i) {
    if (TS.words[i]) return TS.words[i];
    const items = await pageItems(i); const words = [];
    for (const it of items) {
      const str = it.str; if (!str.trim()) continue;
      const cw = it.w / (str.length || 1); const re = /\S+/g; let m;
      while ((m = re.exec(str))) words.push({ x: it.x + m.index * cw, y: it.y, w: Math.max(2, m[0].length * cw), h: it.h, t: m[0], kruti: it.kruti });
    }
    words.sort((p, q) => p.y - q.y || p.x - q.x);
    const lines = [];
    for (const w of words) { let L = null; for (let k = lines.length - 1; k >= 0 && k >= lines.length - 4; k--) if (Math.abs(lines[k].y - w.y) < Math.min(lines[k].h, w.h) * 0.5) { L = lines[k]; break; } if (!L) { L = { y: w.y, h: w.h, ws: [] }; lines.push(L); } L.ws.push(w); }
    const out = []; lines.forEach((l, li) => { l.ws.sort((p, q) => p.x - q.x); l.ws.forEach(w => { w.line = li; out.push(w); }); });
    return (TS.words[i] = out);
  }
  function nearestWord(ws, pt) {
    let best = -1, bd = 1e12;
    ws.forEach((w, k) => { const dx = pt.x < w.x ? w.x - pt.x : pt.x > w.x + w.w ? pt.x - w.x - w.w : 0; const dy = pt.y < w.y ? w.y - pt.y : pt.y > w.y + w.h ? pt.y - w.y - w.h : 0; const d = dx + dy * 3; if (d < bd) { bd = d; best = k; } });
    return best;
  }
  function selRange() { return [Math.min(TS.a, TS.b), Math.max(TS.a, TS.b)]; }
  function selLines() {
    const ws = TS.words[TS.i] || []; const [a, b] = selRange(); const out = [];
    for (let k = a; k <= b; k++) { const w = ws[k]; if (!w) continue; const L = out[out.length - 1]; if (L && L.line === w.line) { L.x2 = w.x + w.w; L.y = Math.min(L.y, w.y); L.h = Math.max(L.h, w.h); L.ws.push(w); } else out.push({ line: w.line, x: w.x, x2: w.x + w.w, y: w.y, h: w.h, ws: [w] }); }
    return out;
  }
  function selText() { return selLines().map(L => joinSegs(L.ws.map(w => ({ str: w.t, x: w.x, w: w.w, h: w.h, kruti: w.kruti })), true)).join('\n'); }
  function drawTextSel(ctx, i, s) {
    const L = selLines(); if (!L.length) return;
    ctx.save(); ctx.fillStyle = 'rgba(29,110,235,.28)';
    L.forEach(l => ctx.fillRect(l.x * s, (l.y - l.h * 0.1) * s, (l.x2 - l.x) * s, l.h * 1.25 * s));
    const f = L[0], z = L[L.length - 1];
    ctx.fillStyle = '#1d6eeb';
    [[f.x, f.y - f.h * 0.1, f.y + f.h * 1.15], [z.x2, z.y - z.h * 0.1, z.y + z.h * 1.15]].forEach(([x, y0, y1]) => { ctx.fillRect(x * s - 1.5 * s / S.sc, y0 * s, 3 * s / S.sc, (y1 - y0) * s); ctx.beginPath(); ctx.arc(x * s, y1 * s + 9 * s / S.sc, 9 * s / S.sc, 0, Math.PI * 2); ctx.fill(); });
    ctx.restore();
  }
  function clearTextSel() { const i = TS.i; TS.i = -1; TS.a = TS.b = -1; tsMenu.remove(); if (i >= 0) drawOverlay(i); }
  async function textSelDown(e, p, i, pt, longPress) {
    drag = { mode: 'tsel', i, pending: true };
    const ws = await pageWords(i);
    if (!ws.length) { drag = null; toast(T('No selectable text on this page — it may be a scan. Use OCR to get the text.', 'इस पृष्ठ पर चुनने योग्य पाठ नहीं — यह स्कैन हो सकता है। पाठ के लिए OCR का उपयोग करें।'), 4000); if (longPress) setTool('select', true); return; }
    // grabbing a handle of the current selection?
    if (TS.i === i && TS.a >= 0) {
      const L = selLines(), f = L[0], z = L[L.length - 1], tol = 26 / S.sc;
      if (f && Math.hypot(pt.x - f.x, pt.y - (f.y + f.h * 1.15 + 9 / S.sc)) < tol) { TS.end = 'a'; if (TS.a > TS.b) [TS.a, TS.b] = [TS.b, TS.a]; tsMenu.remove(); if (drag) drag.pending = false; return; }
      if (z && Math.hypot(pt.x - z.x2, pt.y - (z.y + z.h * 1.15 + 9 / S.sc)) < tol) { TS.end = 'b'; if (TS.a > TS.b) [TS.a, TS.b] = [TS.b, TS.a]; tsMenu.remove(); if (drag) drag.pending = false; return; }
    }
    if (TS.i >= 0 && TS.i !== i) clearTextSel();
    const k = nearestWord(ws, pt); TS.i = i; TS.a = TS.b = k; TS.end = 'b'; tsMenu.remove();
    if (drag) drag.pending = false;
    drawOverlay(i);
    if (longPress) { drag = null; textSelUp(); try { navigator.vibrate && navigator.vibrate(15); } catch { } }
  }
  function textSelMove(pt) {
    if (!drag || drag.pending || TS.i < 0) return;
    const k = nearestWord(TS.words[TS.i] || [], pt); if (k < 0) return;
    if (TS.end === 'a') TS.a = k; else TS.b = k;
    drawOverlay(TS.i);
  }
  function textSelUp() {
    if (TS.i < 0 || TS.a < 0) return;
    const L = selLines(); if (!L.length) return;
    const p = S.pages[TS.i]; const s = S.sc; const f = L[0];
    tsMenu.innerHTML = [['copy', T('Copy', 'कॉपी')], ['all', T('Select all', 'सब चुनें')], ['hl', T('Highlight', 'हाइलाइट')], ['ul', T('Underline', 'रेखांकित')], ['st', T('Strike', 'काटें')], ['cut', T('Cut', 'कट')], ['x', '✕']].map(([k, l]) => `<button data-ts="${k}">${l}</button>`).join('');
    p.el.appendChild(tsMenu);
    const mw = tsMenu.offsetWidth || 300;
    tsMenu.style.left = clamp(f.x * s, 0, Math.max(0, p.vw * s - mw)) + 'px';
    const top = (f.y - f.h * 0.1) * s - 54; tsMenu.style.top = (top > 4 ? top : (L[L.length - 1].y + L[L.length - 1].h * 1.3) * s + 26) + 'px';
  }
  async function copyText(t) {
    try { if (window.DzAndroid && window.DzAndroid.copy) { window.DzAndroid.copy(t); toast(T('Copied', 'कॉपी हो गया')); return; } await navigator.clipboard.writeText(t); toast(T('Copied', 'कॉपी हो गया')); }
    catch { openSheet(T('Copy text', 'पाठ कॉपी करें'), `<textarea class="out" readonly>${esc(t)}</textarea><p class="hint">${T('Select all and copy.', 'सब चुनें और कॉपी करें।')}</p>`, [{ label: T('Close', 'बंद करें') }]); }
  }
  tsMenu.addEventListener('pointerdown', e => e.stopPropagation());
  tsMenu.onclick = async e => {
    const b = e.target.closest('[data-ts]'); if (!b || TS.i < 0) return; const k = b.dataset.ts, i = TS.i;
    if (k === 'x') return clearTextSel();
    if (k === 'all') { TS.a = 0; TS.b = (TS.words[i] || []).length - 1; drawOverlay(i); return textSelUp(); }
    if (k === 'copy') { await copyText(selText()); return; }
    const L = selLines(); pushUndo();
    if (k === 'cut') await copyText(selText());
    for (const l of L) {
      const x1 = l.x, x2 = l.x2, y = l.y, h = l.h;
      if (k === 'hl') S.annots[i].push({ t: 'rect', x1, y1: y - h * 0.05, x2, y2: y + h * 1.12, width: 0, fill: P.hl, color: P.hl, op: 0.38 });
      else if (k === 'ul') S.annots[i].push({ t: 'line', x1, y1: y + h * 1.06, x2, y2: y + h * 1.06, width: Math.max(0.8, h * 0.07), color: '#1d3b8f', op: 1 });
      else if (k === 'st') S.annots[i].push({ t: 'line', x1, y1: y + h * 0.55, x2, y2: y + h * 0.55, width: Math.max(0.8, h * 0.07), color: '#c8371e', op: 1 });
      else if (k === 'cut') S.annots[i].push({ t: 'rect', x1: x1 - 1, y1: y - h * 0.12, x2: x2 + 1, y2: y + h * 1.2, width: 0, fill: '#ffffff', color: '#ffffff' });
    }
    clearTextSel(); drawOverlay(i);
    toast({ hl: T('Highlighted', 'हाइलाइट किया गया'), ul: T('Underlined', 'रेखांकित किया गया'), st: T('Struck through', 'काटा गया'), cut: T('Cut — text copied and removed from the page', 'कट — पाठ कॉपी हुआ और पृष्ठ से हटाया गया') }[k]);
  };

  /* ---------------- Krutidev shown as Hindi on the page ---------------- */
  S.kv = store.get('dz-kv', 'auto');
  function drawKrutiView(ctx, i, s) {
    const items = S.texts[i].filter(x => x.kruti && x.str.trim() && (S.kv === 'on' || x.missing)); if (!items.length) return;
    ctx.save(); ctx.textBaseline = 'alphabetic';
    for (const it of items) {
      const t = Kruti.toUnicode(it.str); const fs = it.h * 0.8 * s;
      ctx.fillStyle = '#ffffff'; ctx.fillRect(it.x * s - 1, (it.y - it.h * 0.08) * s, it.w * s + 2, it.h * 1.22 * s);
      ctx.font = `${it.bold ? '700 ' : ''}${fs}px "Noto Sans Devanagari", sans-serif`; ctx.fillStyle = '#111';
      const mw = ctx.measureText(t).width; const sx = mw > it.w * s ? (it.w * s) / mw : 1;
      ctx.save(); ctx.translate(it.x * s, (it.y + it.h * 0.85) * s); ctx.scale(sx, 1); ctx.fillText(t, 0, 0); ctx.restore();
    }
    ctx.restore();
  }
  async function krutiSheet() {
    busy(T('Checking the pages…', 'पृष्ठ जाँचे जा रहे हैं…'));
    let n = 0; for (let i = 0; i < S.pages.length; i++) n += (await pageItems(i)).filter(x => x.kruti).length; done();
    openSheet(T('Krutidev → Hindi', 'कृतिदेव → हिंदी'), `<p>${n ? `${T('Krutidev text found:', 'कृतिदेव पाठ मिला:')} <b>${n}</b> ${T('pieces.', 'स्थानों पर।')}` : T('No Krutidev text was detected automatically. If the page shows English-looking gibberish, choose “Always”.', 'कृतिदेव पाठ स्वतः नहीं मिला। अगर पृष्ठ पर अंग्रेज़ी जैसे बेमतलब अक्षर दिखें तो “हमेशा” चुनें।')}</p>
      <div class="seg" id="kvSeg"><button data-v="auto">${T('Auto', 'स्वतः')}</button><button data-v="on">${T('Always', 'हमेशा')}</button><button data-v="off">${T('Off', 'बंद')}</button></div>
      <p class="hint">${T('Auto shows Hindi wherever the Krutidev font is missing on this device. “Always” draws converted Hindi over every Krutidev line.', 'स्वतः: जहाँ इस डिवाइस में कृतिदेव फ़ॉन्ट नहीं है वहाँ हिंदी दिखाएँ। हमेशा: हर कृतिदेव पंक्ति पर हिंदी दिखाएँ।')}</p>
      <div class="pactions"><button class="btn" id="kvBake">${T('Make Hindi permanent in the PDF', 'PDF में हिंदी स्थायी करें')}</button><button class="btn" id="kvText">${T('Copy the text in Hindi', 'हिंदी में पाठ कॉपी करें')}</button></div>`, [{ label: T('Done', 'हो गया'), primary: true }]);
    const mark = () => $$('#kvSeg button').forEach(b => b.classList.toggle('on', b.dataset.v === S.kv)); mark();
    $('#kvSeg').onclick = e => { const b = e.target.closest('[data-v]'); if (!b) return; S.kv = b.dataset.v; store.set('dz-kv', S.kv); if (S.kv === 'on') S.krutiMode = 'auto'; mark(); redrawAll(); };
    $('#kvText').onclick = () => { closeSheet(); textView(); };
    $('#kvBake').onclick = async () => {
      closeSheet(); busy(T('Converting…', 'बदला जा रहा है…')); pushUndo(); let c = 0;
      await document.fonts.load('20px "Noto Sans Devanagari"', 'अ').catch(() => { });
      for (let i = 0; i < S.pages.length; i++) {
        for (const it of (await pageItems(i)).filter(x => x.kruti && x.str.trim())) {
          S.annots[i].push({ t: 'rect', x1: it.x - 1, y1: it.y - it.h * 0.08, x2: it.x + it.w + 1, y2: it.y + it.h * 1.14, width: 0, fill: '#ffffff', color: '#ffffff' });
          S.annots[i].push({ t: 'text', x: it.x, y: it.y - it.h * 0.12, text: Kruti.toUnicode(it.str), font: 'Noto Sans Devanagari', size: it.h * 0.8, color: '#111111', bold: it.bold, op: 1, align: 'left', bg: '', border: false }); c++;
        }
        progress((i + 1) / S.pages.length);
      }
      done(); redrawAll(); toast(c ? T('Hindi text added — tap Save to keep it', 'हिंदी पाठ जोड़ा गया — रखने के लिए सहेजें') : T('No Krutidev text found', 'कृतिदेव पाठ नहीं मिला'), 4000);
    };
  }

  /* ---------------- stamps, signatures, images ---------------- */
  const STAMPS = [['APPROVED', '#1f7a3a'], ['VERIFIED', '#1d3b8f'], ['RECEIVED', '#1d3b8f'], ['REJECTED', '#c8371e'], ['DRAFT', '#7a3fb0'], ['CONFIDENTIAL', '#c8371e'], ['PAID', '#1f7a3a'], ['COPY', '#161412'],
    ['स्वीकृत', '#1f7a3a'], ['सत्यापित', '#1d3b8f'], ['प्राप्त', '#1d3b8f'], ['अस्वीकृत', '#c8371e'], ['गोपनीय', '#c8371e'], ['प्रतिलिपि', '#161412'], ['आवश्यक', '#c8371e'], ['तत्काल', '#c8371e']];
  function today() { const d = new Date(); return [d.getDate(), d.getMonth() + 1, d.getFullYear()].map(n => String(n).padStart(2, '0')).join('/'); }
  function stampSheet(i, pt) {
    openSheet(T('Stamp · मुहर', 'मुहर · Stamp'), `<div class="stamps">${STAMPS.map(([t, c], k) => `<button class="stampbtn" style="color:${c}" data-k="${k}">${esc(t)}</button>`).join('')}</div>
      <label class="chk"><input type="checkbox" id="stDate" ${store.get('dz-stdate', true) ? 'checked' : ''}> Add today’s date (${today()})</label>
      <div class="row"><label class="fld">${T('Or your own stamp text','या अपनी मुहर का पाठ')}<input id="stTxt" placeholder="e.g. वनमंडलाधिकारी, उत्तर बैतूल"></label><label class="fld" style="flex:0 0 90px">${T('Colour','रंग')}<input id="stCol" type="color" value="#1d3b8f" style="height:44px;width:100%"></label></div>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Add custom', 'अपना जोड़ें'), primary: true, on: () => { const t = $('#stTxt').value.trim(); if (!t) { toast(T('Type stamp text or tap a preset', 'मुहर का पाठ लिखें या कोई तैयार मुहर चुनें')); return false; } place(t, $('#stCol').value); } }]);
    const place = (t, c) => {
      const withDate = $('#stDate').checked; store.set('dz-stdate', withDate);
      pushUndo();
      const a = { t: 'text', x: pt.x, y: pt.y, text: withDate ? t + '\n' + today() : t, font: 'Noto Sans Devanagari', size: 18, color: c, bold: true, border: true, align: 'center', op: 0.9, rot: 0 };
      const m = layoutText(a); a.x -= m.w / 2; a.y -= m.h / 2;
      S.annots[i].push(a); ensureFont(a); drawOverlay(i); closeSheet(); setTool('select'); selectA({ i, a });
    };
    $('.stamps').onclick = e => { const b = e.target.closest('[data-k]'); if (b) { const [t, c] = STAMPS[+b.dataset.k]; place(t, c); } };
  }

  function addImg(dataUrl) { return new Promise((res, rej) => { const id = 'im' + uid(); const im = new Image(); im.onload = () => { S.imgs[id] = im; res({ id, im }); }; im.onerror = () => rej(new Error('Could not read that image')); im.src = dataUrl; }); }
  const fileToDataUrl = f => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsDataURL(f); });
  async function placeImage(i, pt, dataUrl, maxW) {
    const { id, im } = await addImg(dataUrl); const p = S.pages[i];
    let w = Math.min(maxW || p.vw * 0.4, im.naturalWidth * 0.75), h = w * im.naturalHeight / im.naturalWidth;
    pushUndo(); const a = { t: 'img', x: clamp(pt.x - w / 2, 0, p.vw - w), y: clamp(pt.y - h / 2, 0, p.vh - h), w, h, src: id, op: 1 };
    S.annots[i].push(a); drawOverlay(i); setTool('select'); selectA({ i, a });
  }
  async function addImageAt(i, pt) {
    const [f] = await pickFiles('image/*'); if (!f) return;
    try { const url = await shrinkImage(await fileToDataUrl(f), 2000); await placeImage(i, pt, url); } catch (e) { err(e); }
  }
  async function shrinkImage(url, max) {
    const { im } = await addImg(url); const k = Math.min(1, max / Math.max(im.naturalWidth, im.naturalHeight));
    if (k >= 1 && url.length < 3e6) return url;
    const c = document.createElement('canvas'); c.width = Math.round(im.naturalWidth * k); c.height = Math.round(im.naturalHeight * k);
    c.getContext('2d').drawImage(im, 0, 0, c.width, c.height); return c.toDataURL(/png/.test(url.slice(0, 30)) ? 'image/png' : 'image/jpeg', 0.9);
  }

  function signSheet(i, pt) {
    const saved = store.get('dz-sigs', []);
    let mode = saved.length ? 'saved' : 'draw', color = store.get('dz-sigcol', '#1d3b8f');
    const body = `<div class="seg" id="sgSeg">${[['saved', T('Saved', 'सहेजा गया')], ['draw', T('Draw', 'बनाएँ')], ['type', 'Type'], ['upload', 'Photo']].map(([m, l]) => `<button data-m="${m}">${l}</button>`).join('')}</div>
      <div data-pane="saved">${saved.length ? `<div class="sigs">${saved.map((s, k) => `<button data-s="${k}"><img src="${s}" alt="Saved signature ${k + 1}"></button>`).join('')}</div><p class="hint">${T('Tap one to place it. Long-press to remove.','लगाने के लिए टैप करें। हटाने के लिए देर तक दबाएँ।')}</p>` : '<p class="hint">' + T('No saved signatures yet.','अभी कोई सहेजा हस्ताक्षर नहीं।') + '</p>'}</div>
      <div data-pane="draw"><canvas class="pad" id="sgPad"></canvas><div class="row" style="margin-top:8px"><button class="btn" id="sgClear" type="button">${T('Clear','साफ़ करें')}</button></div></div>
      <div data-pane="type"><label class="fld">${T('Your name (English or हिंदी)','आपका नाम (English या हिंदी)')}<input id="sgName" placeholder="Niveadhan / निवेधन"></label><label class="fld">${T('Style','शैली')}<select id="sgFont">${['Kalam', 'Dancing Script', 'Caveat', 'Tiro Devanagari Hindi'].map(f => `<option>${f}</option>`).join('')}</select></label><canvas class="pad" id="sgPrev" style="height:110px"></canvas></div>
      <div data-pane="upload"><button class="btn" id="sgPick" type="button">${T('Choose photo of signature','हस्ताक्षर की फ़ोटो चुनें')}</button><label class="chk"><input type="checkbox" id="sgBg" checked> ${T('Remove white paper background','काग़ज़ की सफ़ेद पृष्ठभूमि हटाएँ')}</label><canvas class="pad" id="sgUp" style="height:140px"></canvas></div>
      <div class="row"><div class="stamps" id="sgCol">${['#161412', '#1d3b8f', '#c8371e'].map(c => `<button class="sw${c === color ? ' on' : ''}" data-c="${c}" style="background:${c}"></button>`).join('')}</div><label class="chk"><input type="checkbox" id="sgSave" checked> ${T('Save for next time','अगली बार के लिए सहेजें')}</label></div>`;
    const sh = openSheet(T('Signature · हस्ताक्षर', 'हस्ताक्षर · Signature'), body, [{ label: T('Cancel', 'रद्द करें') }, { label: T('Place', 'लगाएँ'), primary: true, on: async () => { const url = await currentSig(); if (!url) { toast(T('Draw, type or choose a signature first', 'पहले हस्ताक्षर बनाएँ, टाइप करें या चुनें')); return false; } if ($('#sgSave').checked && mode !== 'saved') { const l = store.get('dz-sigs', []); l.unshift(url); store.set('dz-sigs', l.slice(0, 4)); } await placeImage(i, pt, url, S.pages[i].vw * 0.28); } }]);
    const setMode = m => { mode = m; $$('#sgSeg button', sh).forEach(b => b.classList.toggle('on', b.dataset.m === m)); $$('[data-pane]', sh).forEach(p => p.hidden = p.dataset.pane !== m); if (m === 'draw') initPad(); if (m === 'type') drawTyped(); };
    $('#sgSeg', sh).onclick = e => { const b = e.target.closest('[data-m]'); if (b) setMode(b.dataset.m); };
    // saved
    const sigsEl = $('.sigs', sh);
    if (sigsEl) {
      sigsEl.onclick = async e => { const b = e.target.closest('[data-s]'); if (!b) return; closeSheet(); await placeImage(i, pt, saved[+b.dataset.s], S.pages[i].vw * 0.28); };
      sigsEl.oncontextmenu = e => { const b = e.target.closest('[data-s]'); if (!b) return; e.preventDefault(); saved.splice(+b.dataset.s, 1); store.set('dz-sigs', saved); b.remove(); toast(T('Signature removed', 'हस्ताक्षर हटाया गया')); };
    }
    // draw pad
    let strokes = [], padReady = false;
    const pad = $('#sgPad', sh);
    function initPad() {
      if (padReady) return; padReady = true;
      const r = pad.getBoundingClientRect(); pad.width = r.width * 2; pad.height = r.height * 2;
      const ctx = pad.getContext('2d'); let cur = null;
      const P2 = e => { const b = pad.getBoundingClientRect(); return [(e.clientX - b.left) * 2, (e.clientY - b.top) * 2]; };
      const redraw = () => { ctx.clearRect(0, 0, pad.width, pad.height); ctx.strokeStyle = color; ctx.lineWidth = 5; ctx.lineCap = ctx.lineJoin = 'round'; for (const s of strokes) { ctx.beginPath(); ctx.moveTo(s[0], s[1]); for (let k = 2; k < s.length; k += 2) ctx.lineTo(s[k], s[k + 1]); if (s.length === 2) ctx.lineTo(s[0] + .1, s[1]); ctx.stroke(); } };
      pad._redraw = redraw;
      pad.onpointerdown = e => { pad.setPointerCapture(e.pointerId); cur = P2(e); strokes.push(cur); redraw(); };
      pad.onpointermove = e => { if (!cur) return; cur.push(...P2(e)); redraw(); };
      pad.onpointerup = pad.onpointercancel = () => cur = null;
      $('#sgClear', sh).onclick = () => { strokes = []; redraw(); };
    }
    // typed
    const prev = $('#sgPrev', sh);
    async function drawTyped() {
      const r = prev.getBoundingClientRect(); prev.width = Math.max(300, r.width * 2); prev.height = Math.max(120, r.height * 2);
      const f = $('#sgFont', sh).value, t = $('#sgName', sh).value || 'Signature';
      try { await document.fonts.load(`64px "${f}"`, t); } catch { }
      const ctx = prev.getContext('2d'); ctx.clearRect(0, 0, prev.width, prev.height); ctx.fillStyle = color; let px = 90; ctx.font = `${px}px "${f}"`;
      while (ctx.measureText(t).width > prev.width - 30 && px > 20) { px -= 4; ctx.font = `${px}px "${f}"`; }
      ctx.textBaseline = 'middle'; ctx.fillText(t, 15, prev.height / 2);
    }
    $('#sgName', sh).oninput = drawTyped; $('#sgFont', sh).onchange = drawTyped;
    // upload
    let upImg = null; const up = $('#sgUp', sh);
    const drawUp = () => {
      if (!upImg) return; const k = Math.min(1, 1200 / upImg.naturalWidth); up.width = upImg.naturalWidth * k; up.height = upImg.naturalHeight * k;
      const ctx = up.getContext('2d'); ctx.drawImage(upImg, 0, 0, up.width, up.height);
      if ($('#sgBg', sh).checked) { const d = ctx.getImageData(0, 0, up.width, up.height), a = d.data; let sum = 0; for (let k2 = 0; k2 < a.length; k2 += 4) sum += a[k2] + a[k2 + 1] + a[k2 + 2]; const mean = sum / (a.length / 4) / 3; const thr = mean * 0.78;
        const [cr, cg, cb] = [1, 3, 5].map(o => parseInt(color.substr(o, 2), 16));
        for (let k2 = 0; k2 < a.length; k2 += 4) { const v = (a[k2] + a[k2 + 1] + a[k2 + 2]) / 3; if (v > thr) a[k2 + 3] = 0; else { a[k2] = cr; a[k2 + 1] = cg; a[k2 + 2] = cb; a[k2 + 3] = clamp((thr - v) / thr * 400, 60, 255); } } ctx.putImageData(d, 0, 0); }
    };
    $('#sgPick', sh).onclick = async () => { const [f] = await pickFiles('image/*'); if (!f) return; const url = await shrinkImage(await fileToDataUrl(f), 1600); upImg = (await addImg(url)).im; drawUp(); };
    $('#sgBg', sh).onchange = drawUp;
    $('#sgCol', sh).onclick = e => { const b = e.target.closest('[data-c]'); if (!b) return; color = b.dataset.c; store.set('dz-sigcol', color); $$('#sgCol .sw', sh).forEach(x => x.classList.toggle('on', x === b)); if (pad._redraw) pad._redraw(); drawTyped(); drawUp(); };
    function trim(c) {
      const ctx = c.getContext('2d'); const d = ctx.getImageData(0, 0, c.width, c.height).data; let x0 = c.width, y0 = c.height, x1 = 0, y1 = 0;
      for (let y = 0; y < c.height; y++) for (let x = 0; x < c.width; x++) if (d[(y * c.width + x) * 4 + 3] > 10) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
      if (x1 <= x0) return null; const o = document.createElement('canvas'); o.width = x1 - x0 + 12; o.height = y1 - y0 + 12; o.getContext('2d').drawImage(c, x0 - 6, y0 - 6, o.width, o.height, 0, 0, o.width, o.height); return o.toDataURL('image/png');
    }
    async function currentSig() { if (mode === 'draw') return strokes.length ? trim(pad) : null; if (mode === 'type') { if (!$('#sgName', sh).value.trim()) return null; await drawTyped(); return trim(prev); } if (mode === 'upload') return upImg ? trim(up) : null; return null; }
    setMode(mode);
  }

  /* ---------------- export ---------------- */
  async function fontsFor(list) { await Promise.all(list.filter(a => a.t === 'text').map(a => document.fonts.load(fontStr(a, 24), (a.text || 'a').slice(0, 60)).catch(() => { }))); clearMeasure(); }
  async function buildPdf(opts = {}) {
    const doc = await libLoad(S.bytes);
    if (opts.flatten) { try { doc.getForm().flatten({ updateFieldAppearances: false }); } catch { } }
    const pages = doc.getPages();
    for (let i = 0; i < pages.length; i++) {
      const list = S.annots[i]; if (!list || !list.length) continue;
      progress(i / pages.length); await tick();
      const pj = S.pages[i].pg; const vp = pj.getViewport({ scale: 1 });
      const redact = list.some(a => a.redact);
      const k = redact ? 2.5 : 3;
      const cv = document.createElement('canvas'); cv.width = Math.ceil(vp.width * k); cv.height = Math.ceil(vp.height * k);
      const ctx = cv.getContext('2d');
      if (redact) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height); await pj.render({ canvasContext: ctx, viewport: pj.getViewport({ scale: k }), annotationMode: pdfjsLib.AnnotationMode.ENABLE }).promise; }
      await fontsFor(list);
      list.forEach(a => drawAnnot(ctx, a, k));
      const blob = await new Promise(r => cv.toBlob(r, redact ? 'image/jpeg' : 'image/png', 0.92));
      const bytes = new Uint8Array(await blob.arrayBuffer());
      const img = redact ? await doc.embedJpg(bytes) : await doc.embedPng(bytes);
      const page = pages[i];
      if (redact) { page.node.set(PDFName.of('Contents'), doc.context.obj([])); page.node.delete(PDFName.of('Annots')); }
      const bl = vp.convertToPdfPoint(0, vp.height), br = vp.convertToPdfPoint(vp.width, vp.height), tl = vp.convertToPdfPoint(0, 0);
      const name = page.node.newXObject('DzOv', img.ref);
      page.pushOperators(PDFLib.pushGraphicsState(), PDFLib.concatTransformationMatrix(br[0] - bl[0], br[1] - bl[1], tl[0] - bl[0], tl[1] - bl[1], bl[0], bl[1]), PDFLib.drawObject(name), PDFLib.popGraphicsState());
    }
    applyMeta(doc);
    if (opts.protect) doc.encrypt(opts.protect);
    return doc.save({ useObjectStreams: true, updateFieldAppearances: false });
  }
  function applyMeta(doc) {
    const m = S.meta; doc.setProducer('PDF Editor'); doc.setModificationDate(new Date());
    if (!m) return;
    if (m.title != null) doc.setTitle(m.title); if (m.author != null) doc.setAuthor(m.author); if (m.subject != null) doc.setSubject(m.subject);
    if (m.keywords != null) doc.setKeywords(m.keywords.split(',').map(s => s.trim()).filter(Boolean)); if (m.creator != null) doc.setCreator(m.creator);
  }

  function saveSheet(protectFirst) {
    const hasRedact = S.annots.some(l => l.some(a => a.redact));
    let hasForm = false; try { hasForm = !!S.formVals; } catch { }
    openSheet(T('Save PDF', 'PDF सहेजें'), `<label class="fld">${T('File name','फ़ाइल का नाम')}<input id="svName" value="${esc(baseName(S.name))}"></label>
      <label class="chk"><input type="checkbox" id="svPw"${protectFirst ? ' checked' : ''}> ${T('Protect with a password','पासवर्ड से सुरक्षित करें')}</label>
      <div id="svPwBox"${protectFirst ? '' : ' hidden'}><div class="row"><label class="fld">${T('Password to open','खोलने का पासवर्ड')}<input id="svU" type="password" autocomplete="new-password"></label><label class="fld">${T('Owner password (optional)','स्वामी पासवर्ड (वैकल्पिक)')}<input id="svO" type="password" autocomplete="new-password"></label></div>
        <label class="chk"><input type="checkbox" id="svPrint" checked> ${T('Allow printing','प्रिंट की अनुमति')}</label><label class="chk"><input type="checkbox" id="svCopy" checked> ${T('Allow copying text','पाठ कॉपी की अनुमति')}</label><label class="chk"><input type="checkbox" id="svMod"> ${T('Allow editing','संपादन की अनुमति')}</label><p class="hint">${T('AES-256 encryption. Keep the password safe — it cannot be recovered.','AES-256 एन्क्रिप्शन। पासवर्ड सुरक्षित रखें — इसे वापस नहीं पाया जा सकता।')}</p></div>
      <label class="chk"><input type="checkbox" id="svFlat"${hasForm ? ' checked' : ''}> ${T('Flatten form fields (make them part of the page)','फ़ॉर्म फ़ील्ड पृष्ठ में मिलाएँ (Flatten)')}</label>
      ${hasRedact ? '<p class="hint"><span class="badge">Redaction</span> Pages with black redaction boxes are saved as images so the hidden text cannot be recovered.</p>' : ''}
      <p class="hint">${T('Your marks, text and signatures are merged into the pages so they look the same in every PDF reader.','आपके निशान, पाठ और हस्ताक्षर पृष्ठ में मिला दिए जाते हैं, ताकि हर PDF रीडर में एक जैसे दिखें।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Save PDF', 'PDF सहेजें'), primary: true, on: async () => {
        let protect = null;
        if ($('#svPw').checked) { const u = $('#svU').value; if (!u) { toast(T('Enter a password', 'पासवर्ड डालें')); return false; } protect = { userPassword: u, ownerPassword: $('#svO').value || u + '#owner' + uid(), permissions: { printing: $('#svPrint').checked ? 'highResolution' : false, copying: $('#svCopy').checked, modifying: $('#svMod').checked, annotating: $('#svMod').checked, fillingForms: true, contentAccessibility: true, documentAssembly: $('#svMod').checked } }; }
        const name = ($('#svName').value.trim() || 'document').replace(/\.pdf$/i, '') + '.pdf'; const flatten = $('#svFlat').checked;
        closeSheet(); busy(T('Preparing PDF…', 'PDF तैयार हो रही है…'));
        try { const out = await buildPdf({ protect, flatten }); done(); saveFile(name, new Blob([out], { type: 'application/pdf' })); } catch (e) { err(e); }
      } }]);
    $('#svPw').onchange = e => $('#svPwBox').hidden = !e.target.checked;
  }
  $('#eSave').onclick = () => saveSheet(false);
  $('#eShare').onclick = async () => {
    busy(T('Preparing PDF…', 'PDF तैयार हो रही है…'));
    try { const out = await buildPdf(); done(); const f = [{ name: baseName(S.name) + '.pdf', blob: new Blob([out], { type: 'application/pdf' }) }]; if (canShare(f)) shareNow(f); else deliver(f); }
    catch (e) { err(e); }
  };

  /* ---------------- structural page operations ---------------- */
  function rotAnnot(a, W, H, cw) {
    const f = (x, y) => cw ? [H - y, x] : [y, W - x];
    if (a.t === 'text' || a.t === 'img') { const b = bbox(a); const [cx, cy] = f(b.x + b.w / 2, b.y + b.h / 2); a.x = cx - b.w / 2; a.y = cy - b.h / 2; a.rot = (((a.rot || 0) + (cw ? 90 : 270)) % 360); }
    else if (a.t === 'ink') { for (let k = 0; k < a.pts.length; k += 2) { const [x, y] = f(a.pts[k], a.pts[k + 1]); a.pts[k] = x; a.pts[k + 1] = y; } }
    else { const [x1, y1] = f(a.x1, a.y1), [x2, y2] = f(a.x2, a.y2); Object.assign(a, { x1: Math.min(x1, x2), y1: Math.min(y1, y2), x2: Math.max(x1, x2), y2: Math.max(y1, y2) }); }
  }
  async function structOp(label, fn) {
    pushUndo(); busy(label);
    try {
      const doc = await libLoad(S.bytes);
      let map = await fn(doc);
      if (map && map.bytes) { S.bytes = map.bytes; map = map.map; } else S.bytes = await doc.save({ updateFieldAppearances: false });
      if (map) S.annots = map.map(o => o >= 0 ? clone(S.annots[o] || []) : []);
      await reloadPdf();
      redrawAll();
    } catch (e) { S.undo.pop(); updUndo(); throw e; }
    finally { done(); }
  }
  const range = n => [...Array(n).keys()];
  async function rotatePages(idx, cw) {
    const dims = idx.map(i => [S.pages[i].vw, S.pages[i].vh]);
    await structOp(T('Rotating…', 'घुमाया जा रहा है…'), doc => { idx.forEach(i => { const p = doc.getPage(i); p.setRotation(degrees((p.getRotation().angle + (cw ? 90 : 270)) % 360)); }); idx.forEach((i, k) => S.annots[i].forEach(a => rotAnnot(a, dims[k][0], dims[k][1], cw))); return null; });
  }
  async function deletePages(idx) {
    if (idx.length >= S.pages.length) { toast(T('A PDF needs at least one page', 'PDF में कम से कम एक पृष्ठ होना चाहिए')); return; }
    await structOp(T('Deleting pages…', 'पृष्ठ हटाए जा रहे हैं…'), doc => { [...idx].sort((a, b) => b - a).forEach(i => doc.removePage(i)); return range(S.pages.length).filter(i => !idx.includes(i)); });
  }
  async function duplicatePages(idx) {
    await structOp(T('Duplicating…', 'प्रतिलिपि बन रही है…'), async doc => { const order = range(S.pages.length); const sorted = [...idx].sort((a, b) => b - a); for (const i of sorted) { const [cp] = await doc.copyPages(doc, [i]); doc.insertPage(i + 1, cp); order.splice(i + 1, 0, i); } return order; });
  }
  async function movePages(idx, d) {
    const n = S.pages.length; const order = range(n); const sel = new Set(idx);
    if (d < 0) { for (let k = 1; k < n; k++) if (sel.has(order[k]) && !sel.has(order[k - 1])) [order[k - 1], order[k]] = [order[k], order[k - 1]]; }
    else { for (let k = n - 2; k >= 0; k--) if (sel.has(order[k]) && !sel.has(order[k + 1])) [order[k + 1], order[k]] = [order[k], order[k + 1]]; }
    await reorder(order);
  }
  async function reorder(order) {
    await structOp(T('Reordering…', 'क्रम बदला जा रहा है…'), async doc => {
      const refs = doc.getPages().map(p => p.ref); const kids = doc.catalog.Pages().Kids();
      const flat = kids.size() === refs.length && refs.every((r, k) => kids.get(k) === r);
      if (flat) { order.forEach((o, k) => kids.set(k, refs[o])); return order; }
      // nested page tree: rebuild into a fresh document
      const nd = await PDFDocument.create(); (await nd.copyPages(doc, order)).forEach(p => nd.addPage(p));
      return { bytes: await nd.save(), map: order };
    });
  }
  async function insertBlank(after) {
    await structOp(T('Adding page…', 'पृष्ठ जोड़ा जा रहा है…'), doc => { const p = doc.getPage(after); const { width, height } = p.getSize(); doc.insertPage(after + 1, [width, height]); const o = range(S.pages.length); o.splice(after + 1, 0, -1); return o; });
  }
  async function insertFiles(after, files) {
    const parts = [];
    for (const f of files) parts.push(await fileToPdfBytes(f));
    await structOp(T('Inserting…', 'जोड़ा जा रहा है…'), async doc => {
      const o = range(S.pages.length); let at = after + 1;
      for (const b of parts) { const src = await libLoad(b); const cps = await doc.copyPages(src, src.getPageIndices()); for (const c of cps) { doc.insertPage(at, c); o.splice(at, 0, -1); at++; } }
      return o;
    });
  }
  async function fileToPdfBytes(f) {
    if (/pdf$/i.test(f.name) || f.type === 'application/pdf') { const b = new Uint8Array(await f.arrayBuffer()); const d = await libLoad(b); if (d.isEncrypted) { const pw = await askPassword(false); if (pw == null) throw new Error('cancelled'); const dd = await PDFDocument.load(b, { password: pw }); stripEncryption(dd); return dd.save(); } return b; }
    if (/^image\//.test(f.type)) return imagesToPdfBytes([f], { size: 'a4', orient: 'auto', margin: 18, filter: 'none' });
    throw new Error(f.name + ' is not a PDF or image');
  }
  async function extractPages(idx, name) {
    busy(T('Extracting…', 'निकाला जा रहा है…'));
    try { const src = await PDFDocument.load(await buildPdf(), { updateMetadata: false }); const nd = await PDFDocument.create(); const cps = await nd.copyPages(src, idx); cps.forEach(p => nd.addPage(p)); const out = await nd.save(); done(); await saveFile(name, new Blob([out])); }
    catch (e) { err(e); }
  }

  function parseRange(str, n) {
    const out = []; if (!str || !str.trim()) return range(n);
    for (const part of str.split(/[,;\s]+/).filter(Boolean)) {
      const m = /^(\d+)?\s*-\s*(\d+)?$/.exec(part);
      if (m) { const a = clamp(+(m[1] || 1), 1, n), b = clamp(+(m[2] || n), 1, n); for (let k = Math.min(a, b); k <= Math.max(a, b); k++) out.push(k - 1); }
      else if (/^\d+$/.test(part)) { const k = +part; if (k >= 1 && k <= n) out.push(k - 1); }
      else if (/^odd$/i.test(part)) range(n).filter(k => k % 2 === 0).forEach(k => out.push(k));
      else if (/^even$/i.test(part)) range(n).filter(k => k % 2 === 1).forEach(k => out.push(k));
    }
    return [...new Set(out)];
  }

  /* pages sheet */
  async function pagesSheet() {
    const sel = new Set([S.cur]);
    const sh = openSheet(`Pages (${S.pages.length})`, `<div class="pactions">
      <button class="btn" data-a="all">${T('Select all','सब चुनें')}</button><button class="btn" data-a="none">${T('None','कोई नहीं')}</button>
      <button class="btn" data-a="ccw" title="Rotate left">${T('↺ Left','↺ बाएँ')}</button><button class="btn" data-a="cw" title="Rotate right">${T('↻ Right','↻ दाएँ')}</button>
      <button class="btn" data-a="up">${T('← Move','← पीछे')}</button><button class="btn" data-a="down">${T('Move →','आगे →')}</button>
      <button class="btn" data-a="dup">${T('Duplicate','प्रतिलिपि')}</button><button class="btn" data-a="blank">${T('+ Blank','+ खाली पृष्ठ')}</button><button class="btn" data-a="ins">${T('+ From file','+ फ़ाइल से')}</button>
      <button class="btn" data-a="ext">${T('Extract','अलग निकालें')}</button><button class="btn" data-a="del" style="color:var(--acc)">${T('Delete','हटाएँ')}</button></div>
      <p class="hint">${T('Tap pages to select. Double-tap to jump to a page.','चुनने के लिए पृष्ठों पर टैप करें। पृष्ठ पर जाने के लिए दो बार टैप करें।')}</p><div class="thumbs" id="thumbs"></div>`, [{ label: T('Done', 'हो गया'), primary: true }]);
    const grid = $('#thumbs', sh);
    const draw = () => {
      grid.innerHTML = S.pages.map((p, i) => `<div class="th${sel.has(i) ? ' on' : ''}" data-i="${i}"><span class="ck"><svg><use href="#i-check"/></svg></span><canvas width="${Math.round(p.vw * 0.35)}" height="${Math.round(p.vh * 0.35)}"></canvas>${i + 1}</div>`).join('');
      $$('.th', grid).forEach(async (t, i) => { const c = $('canvas', t); const p = S.pages[i]; try { await p.pg.render({ canvasContext: c.getContext('2d'), viewport: p.pg.getViewport({ scale: 0.35 }), annotationMode: pdfjsLib.AnnotationMode.ENABLE }).promise; const ctx = c.getContext('2d'); (S.annots[i] || []).forEach(a => drawAnnot(ctx, a, 0.35)); } catch { } });
    };
    draw();
    grid.onclick = e => { const t = e.target.closest('.th'); if (!t) return; const i = +t.dataset.i; sel.has(i) ? sel.delete(i) : sel.add(i); t.classList.toggle('on', sel.has(i)); };
    grid.ondblclick = e => { const t = e.target.closest('.th'); if (!t) return; closeSheet(); goPage(+t.dataset.i); };
    $('.pactions', sh).onclick = async e => {
      const b = e.target.closest('[data-a]'); if (!b) return; const a = b.dataset.a; const idx = [...sel].sort((x, y) => x - y);
      try {
        if (a === 'all') { S.pages.forEach((_, i) => sel.add(i)); return draw(); }
        if (a === 'none') { sel.clear(); return draw(); }
        if (!idx.length && a !== 'ins' && a !== 'blank') return toast(T('Select pages first', 'पहले पृष्ठ चुनें'));
        if (a === 'cw' || a === 'ccw') await rotatePages(idx, a === 'cw');
        else if (a === 'del') { await deletePages(idx); sel.clear(); }
        else if (a === 'dup') await duplicatePages(idx);
        else if (a === 'up' || a === 'down') { await movePages(idx, a === 'up' ? -1 : 1); const n = S.pages.length; const ns = idx.map(i => clamp(i + (a === 'up' ? -1 : 1), 0, n - 1)); sel.clear(); ns.forEach(i => sel.add(i)); }
        else if (a === 'blank') await insertBlank(idx.length ? idx[idx.length - 1] : S.cur);
        else if (a === 'ins') { const fs = await pickFiles('.pdf,image/*', true); if (fs.length) await insertFiles(idx.length ? idx[idx.length - 1] : S.cur, fs); }
        else if (a === 'ext') { await extractPages(idx, baseName(S.name) + '_pages_' + compactRange(idx) + '.pdf'); return; }
        $('.sh-head h3', sh).textContent = `Pages (${S.pages.length})`; draw();
      } catch (er) { err(er); }
    };
  }
  function compactRange(idx) { const out = []; let s = idx[0], p = idx[0]; for (let k = 1; k <= idx.length; k++) { if (idx[k] === p + 1) { p = idx[k]; continue; } out.push(s === p ? s + 1 : `${s + 1}-${p + 1}`); s = p = idx[k]; } return out.join(','); }
  function goPage(i) { const p = S.pages[i]; if (p) $('#viewer').scrollTop = p.el.offsetTop - 8; }
  $('#ePages').onclick = () => pagesSheet();

  /* ---------------- rasterize / compress ---------------- */
  async function rasterizePdf(pdfDoc, { dpi = 150, quality = 0.75, gray = false, withAnnots = false } = {}) {
    const nd = await PDFDocument.create();
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const pg = await pdfDoc.getPage(i); const vp1 = pg.getViewport({ scale: 1 }); const k = dpi / 72;
      const vp = pg.getViewport({ scale: k }); const c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
      const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
      await pg.render({ canvasContext: ctx, viewport: vp, annotationMode: pdfjsLib.AnnotationMode.ENABLE }).promise;
      if (withAnnots && S.annots[i - 1]) { await fontsFor(S.annots[i - 1]); S.annots[i - 1].forEach(a => drawAnnot(ctx, a, k)); }
      if (gray) { const d = ctx.getImageData(0, 0, c.width, c.height); const a = d.data; for (let j = 0; j < a.length; j += 4) { const v = a[j] * .299 + a[j + 1] * .587 + a[j + 2] * .114; a[j] = a[j + 1] = a[j + 2] = v; } ctx.putImageData(d, 0, 0); }
      const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', quality));
      const img = await nd.embedJpg(new Uint8Array(await blob.arrayBuffer()));
      const p = nd.addPage([vp1.width, vp1.height]); p.drawImage(img, { x: 0, y: 0, width: vp1.width, height: vp1.height });
      progress(i / pdfDoc.numPages); c.width = c.height = 0;
    }
    return nd.save({ useObjectStreams: true });
  }
  function compressSheet() {
    const cur = S.bytes.length;
    openSheet(T('Compress PDF', 'PDF छोटा करें'), `<p>${T('Current size: ','वर्तमान आकार: ')}<b>${kb(cur)}</b></p>
      <div class="flist" id="cmpL">${[['lossless', 'Clean up only', 'Keeps text selectable. Small savings.'], ['med', 'Recommended · 150 dpi', 'Good for email and portals. Pages become images.'], ['high', 'Strong · 100 dpi', 'Smaller files, still readable.'], ['max', 'Smallest · 72 dpi', 'Lowest quality.']].map(([v, t, h], k) => `<label class="fitem"><input type="radio" name="cmp" value="${v}"${k === 1 ? ' checked' : ''}><span><b>${t}</b><br><small class="hint">${h}</small></span></label>`).join('')}</div>
      <label class="chk"><input type="checkbox" id="cmpG"> ${T('Convert to black &amp; white (grey)','श्वेत-श्याम (ग्रे) में बदलें')}</label><p class="hint" id="cmpRes"></p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Compress', 'छोटा करें'), primary: true, on: async () => {
        const lvl = $('input[name=cmp]:checked').value, gray = $('#cmpG').checked;
        busy(T('Compressing…', 'छोटा किया जा रहा है…'));
        try {
          let out;
          if (lvl === 'lossless') { out = await buildPdf(); const d = await PDFDocument.load(out); out = await d.save({ useObjectStreams: true }); }
          else { const tmp = await pdfjsLib.getDocument({ data: (await buildPdf()).slice(0), isEvalSupported: false }).promise; out = await rasterizePdf(tmp, { dpi: { med: 150, high: 100, max: 72 }[lvl], quality: { med: 0.72, high: 0.6, max: 0.45 }[lvl], gray }); tmp.destroy(); }
          done();
          const pct = Math.round((1 - out.length / cur) * 100);
          openSheet(T('Compressed', 'छोटा किया गया'), `<p>${kb(cur)} → <b>${kb(out.length)}</b> (${pct > 0 ? pct + '% smaller' : 'no saving — the file was already compact'}).</p>`, [
            { label: T('Save', 'सहेजें'), on: () => saveFile(baseName(S.name) + '_compressed.pdf', new Blob([out])) },
            { label: T('Open result', 'परिणाम खोलें'), primary: true, on: () => openPdf(out, baseName(S.name) + '_compressed.pdf') }]);
          return false;
        } catch (e) { err(e); }
      } }]);
  }

  /* ---------------- merge / split ---------------- */
  function mergeSheet(initial) {
    const files = Array.isArray(initial) ? [...initial] : [];
    const sh = openSheet(T('Merge files', 'फ़ाइलें जोड़ें'), `${S.bytes ? '<label class="chk"><input type="checkbox" id="mgCur" checked> ' + T('Start with the open document','खुले दस्तावेज़ से शुरू करें') + '</label>' : ''}<div class="flist" id="mgL"></div><button class="btn" id="mgAdd" type="button"><svg><use href="#i-plus"/></svg>${T('Add PDFs or images','PDF या चित्र जोड़ें')}</button><p class="hint">${T('Use the arrows to set the order.','क्रम तय करने के लिए तीर इस्तेमाल करें।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Merge', 'जोड़ें'), primary: true, on: async () => {
        const useCur = $('#mgCur') && $('#mgCur').checked;
        if (files.length + (useCur ? 1 : 0) < 2) { toast(T('Add at least two files', 'कम से कम दो फ़ाइलें जोड़ें')); return false; }
        busy(T('Merging…', 'जोड़ा जा रहा है…'));
        try {
          const nd = await PDFDocument.create(); const parts = [];
          if (useCur) parts.push(await buildPdf());
          for (const f of files) parts.push(await fileToPdfBytes(f));
          for (let k = 0; k < parts.length; k++) { const src = await libLoad(parts[k]); (await nd.copyPages(src, src.getPageIndices())).forEach(p => nd.addPage(p)); progress((k + 1) / parts.length); }
          const out = await nd.save({ useObjectStreams: true }); done();
          await openPdf(out, (useCur ? baseName(S.name) : baseName(files[0].name)) + '_merged.pdf');
          toast('Merged ' + parts.length + ' files — tap Save to download');
        } catch (e) { err(e); }
      } }]);
    const draw = () => { $('#mgL', sh).innerHTML = files.map((f, k) => `<div class="fitem"><span>${k + 1}. ${esc(f.name)}</span><button data-u="${k}" aria-label="Move up">↑</button><button data-d="${k}" aria-label="Move down">↓</button><button data-r="${k}" aria-label="Remove">✕</button></div>`).join(''); };
    if (files.length) setTimeout(draw, 0);
    $('#mgAdd', sh).onclick = async () => { files.push(...await pickFiles('.pdf,image/*', true)); draw(); };
    $('#mgL', sh).onclick = e => { const b = e.target.closest('button'); if (!b) return; const k = +(b.dataset.u ?? b.dataset.d ?? b.dataset.r); if (b.dataset.r != null) files.splice(k, 1); else { const j = b.dataset.u != null ? k - 1 : k + 1; if (j >= 0 && j < files.length) [files[j], files[k]] = [files[k], files[j]]; } draw(); };
  }
  function splitSheet() {
    const n = S.pages.length;
    openSheet(T('Split PDF', 'PDF विभाजित करें'), `<div class="seg" id="spSeg"><button data-m="ranges" class="on">${T('By ranges','सीमा से')}</button><button data-m="every">${T('Every N pages','हर N पृष्ठ')}</button><button data-m="each">${T('Each page','हर पृष्ठ')}</button></div>
      <label class="fld" id="spR">Ranges — one file per group, e.g. 1-3, 4-10, 11-${n}<input id="spRange" value="1-${Math.ceil(n / 2)}, ${Math.ceil(n / 2) + 1}-${n}"></label>
      <label class="fld" id="spN" hidden>${T('Pages per file','प्रति फ़ाइल पृष्ठ')}<input id="spEvery" type="number" min="1" value="2"></label><p class="hint">This document has ${n} pages. Several files are saved together as a .zip.</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Split', 'विभाजित करें'), primary: true, on: async () => {
        const m = $('#spSeg .on').dataset.m; let groups = [];
        if (m === 'each') groups = range(n).map(i => [i]);
        else if (m === 'every') { const e = Math.max(1, +$('#spEvery').value || 1); for (let i = 0; i < n; i += e) groups.push(range(Math.min(e, n - i)).map(k => i + k)); }
        else groups = $('#spRange').value.split(',').map(g => parseRange(g, n)).filter(g => g.length);
        if (!groups.length) { toast(T('Enter page ranges', 'पृष्ठ सीमा डालें')); return false; }
        busy(T('Splitting…', 'विभाजित किया जा रहा है…'));
        try {
          const src = await PDFDocument.load(await buildPdf()); const outs = [];
          for (let g = 0; g < groups.length; g++) { const nd = await PDFDocument.create(); (await nd.copyPages(src, groups[g])).forEach(p => nd.addPage(p)); outs.push({ name: `${baseName(S.name)}_${compactRange(groups[g])}.pdf`, data: await nd.save() }); progress((g + 1) / groups.length); }
          done(); deliver(outs.map(o => ({ name: o.name, blob: o.data })), { zipName: baseName(S.name) + '_split' });
        } catch (e) { err(e); }
      } }]);
    $('#spSeg').onclick = e => { const b = e.target.closest('[data-m]'); if (!b) return; $$('#spSeg button').forEach(x => x.classList.toggle('on', x === b)); $('#spR').hidden = b.dataset.m !== 'ranges'; $('#spN').hidden = b.dataset.m !== 'every'; };
  }

  /* ---------------- watermark, page numbers, crop, metadata ---------------- */
  function watermarkSheet() {
    openSheet(T('Watermark', 'वॉटरमार्क'), `<label class="fld">${T('Text','पाठ')}<input id="wmT" value="गोपनीय · CONFIDENTIAL"></label>
      <div class="row"><label class="fld">${T('Font','फ़ॉन्ट')}<select id="wmF">${fontList().map(f => `<option value="${esc(f)}">${esc(fontLabel(f))}</option>`).join('')}</select></label><label class="fld">${T('Size','आकार')}<input id="wmS" type="number" value="54"></label></div>
      <div class="row"><label class="fld">${T('Colour','रंग')}<input id="wmC" type="color" value="#c8371e" style="height:44px;width:100%"></label><label class="fld">${T('Opacity %','पारदर्शिता %')}<input id="wmO" type="number" min="5" max="100" value="18"></label><label class="fld">${T('Angle','कोण')}<input id="wmA" type="number" value="-35"></label></div>
      <label class="fld">${T('Pages (blank = all, e.g. 1-3, 5, odd)','पृष्ठ (खाली = सभी, जैसे 1-3, 5, odd)')}<input id="wmP"></label><p class="hint">${T('The watermark is added as an editable mark on each page — you can still move or delete it before saving.','वॉटरमार्क हर पृष्ठ पर जुड़ता है — सहेजने से पहले उसे हिला या हटा सकते हैं।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Add watermark', 'वॉटरमार्क लगाएँ'), primary: true, on: async () => {
        const base = { t: 'text', text: $('#wmT').value || 'WATERMARK', font: $('#wmF').value, size: +$('#wmS').value || 54, color: $('#wmC').value, op: clamp((+$('#wmO').value || 18) / 100, .03, 1), rot: +$('#wmA').value || 0, bold: true, align: 'center', bg: '', border: false };
        await document.fonts.load(fontStr(base, 24), base.text).catch(() => { }); pushUndo();
        for (const i of parseRange($('#wmP').value, S.pages.length)) { const p = S.pages[i]; const a = Object.assign({}, base); const m = layoutText(a); a.x = (p.vw - m.w) / 2; a.y = (p.vh - m.h) / 2; S.annots[i].push(a); }
        redrawAll(); toast(T('Watermark added', 'वॉटरमार्क जोड़ा गया'));
      } }]);
  }
  function numbersSheet() {
    openSheet(T('Page numbers, header & footer', 'पृष्ठ संख्या, हेडर और फुटर'), `<div class="row"><label class="fld">${T('Number style','संख्या शैली')}<select id="pnF"><option value="{n}">1, 2, 3</option><option value="Page {n} of {N}">Page 1 of 10</option><option value="पृष्ठ {n} / {N}">पृष्ठ 1 / 10</option><option value="- {n} -">- 1 -</option><option value="">${T('No numbers','संख्या नहीं')}</option></select></label>
      <label class="fld">${T('Position','स्थान')}<select id="pnP"><option value="bc">${T('Bottom centre','नीचे बीच में')}</option><option value="br">${T('Bottom right','नीचे दाएँ')}</option><option value="bl">${T('Bottom left','नीचे बाएँ')}</option><option value="tc">${T('Top centre','ऊपर बीच में')}</option><option value="tr">${T('Top right','ऊपर दाएँ')}</option><option value="tl">${T('Top left','ऊपर बाएँ')}</option></select></label></div>
      <div class="row"><label class="fld">${T('Start at','शुरुआत')}<input id="pnS" type="number" value="1"></label><label class="fld">${T('Size','आकार')}<input id="pnZ" type="number" value="10"></label><label class="fld">${T('Margin (pt)','हाशिया (pt)')}<input id="pnM" type="number" value="24"></label></div>
      <label class="fld">${T('Header text (top centre)','हेडर पाठ (ऊपर बीच में)')}<input id="pnH" placeholder="e.g. कार्यालय वनमंडलाधिकारी"></label><label class="fld">${T('Footer text (bottom left)','फुटर पाठ (नीचे बाएँ)')}<input id="pnFt" placeholder="e.g. File no. / दिनांक"></label>
      <label class="fld">${T('Pages (blank = all)','पृष्ठ (खाली = सभी)')}<input id="pnR"></label>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Add', 'जोड़ें'), primary: true, on: async () => {
        const fmt = $('#pnF').value, pos = $('#pnP').value, start = +$('#pnS').value || 1, size = +$('#pnZ').value || 10, M = +$('#pnM').value || 24, H = $('#pnH').value.trim(), F = $('#pnFt').value.trim();
        const idx = parseRange($('#pnR').value, S.pages.length); const N = idx.length;
        const mk = (text, i, where) => { const p = S.pages[i]; const a = { t: 'text', text, font: 'Noto Sans Devanagari', size, color: '#161412', op: 1, bold: false, align: 'left', bg: '', border: false }; const m = layoutText(a); const v = where[0], hpos = where[1]; a.x = hpos === 'l' ? M : hpos === 'r' ? p.vw - M - m.w : (p.vw - m.w) / 2; a.y = v === 't' ? M - m.h / 2 : p.vh - M - m.h / 2; S.annots[i].push(a); };
        await document.fonts.load(`${size}px "Noto Sans Devanagari"`, 'पृष्ठ 1').catch(() => { }); clearMeasure();
        pushUndo();
        idx.forEach((i, k) => { if (fmt) mk(fmt.replace('{n}', k + start).replace('{N}', N + start - 1), i, pos); if (H) mk(H, i, 'tc'); if (F) mk(F, i, 'bl'); });
        redrawAll(); toast('Added to ' + N + ' pages');
      } }]);
  }
  function cropSheet() {
    openSheet(T('Crop pages', 'पृष्ठ काटें'), `<p class="hint">${T('Trim the edges of pages (in millimetres).','पृष्ठ के किनारे काटें (मिलीमीटर में)।')}</p><div class="row"><label class="fld">${T('Top','ऊपर')}<input id="crT" type="number" value="10"></label><label class="fld">${T('Bottom','नीचे')}<input id="crB" type="number" value="10"></label><label class="fld">${T('Left','बाएँ')}<input id="crL" type="number" value="10"></label><label class="fld">${T('Right','दाएँ')}<input id="crR" type="number" value="10"></label></div>
      <label class="fld">${T('Pages (blank = all)','पृष्ठ (खाली = सभी)')}<input id="crP" value="${S.cur + 1}"></label>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Crop', 'काटें'), primary: true, on: async () => {
        const mm = v => (+v || 0) * 72 / 25.4; const t = mm($('#crT').value), b = mm($('#crB').value), l = mm($('#crL').value), r = mm($('#crR').value);
        const idx = parseRange($('#crP').value, S.pages.length);
        await structOp(T('Cropping…', 'काटा जा रहा है…'), doc => { idx.forEach(i => { const p = doc.getPage(i); const cb = p.getCropBox(); if (cb.width - l - r < 36 || cb.height - t - b < 36) return; p.setCropBox(cb.x + l, cb.y + b, cb.width - l - r, cb.height - t - b); if (!p.getRotation().angle) S.annots[i].forEach(a => moveA(a, -l, -t)); }); return null; });
      } }]);
  }
  async function metaSheet() {
    const d = await libLoad(S.bytes); const m = Object.assign({ title: d.getTitle() || '', author: d.getAuthor() || '', subject: d.getSubject() || '', keywords: d.getKeywords() || '', creator: d.getCreator() || '' }, S.meta || {});
    openSheet(T('Document properties', 'दस्तावेज़ विवरण'), ['title', 'author', 'subject', 'keywords', 'creator'].map(k => `<label class="fld">${k[0].toUpperCase() + k.slice(1)}<input id="md_${k}" value="${esc(m[k])}"></label>`).join('') + `<p class="hint">${S.pages.length} pages · ${kb(S.bytes.length)} · PDF ${esc(String(S.pdf._pdfInfo && S.pdf._pdfInfo.fingerprints ? '' : ''))}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Apply', 'लागू करें'), primary: true, on: () => { pushUndo(); S.meta = {}; ['title', 'author', 'subject', 'keywords', 'creator'].forEach(k => S.meta[k] = $('#md_' + k).value); toast(T('Properties will be saved with the PDF', 'विवरण PDF के साथ सहेजा जाएगा')); } }]);
  }

  /* ---------------- forms ---------------- */
  async function formSheet() {
    const doc = await libLoad(S.bytes); let fields = [];
    try { fields = doc.getForm().getFields(); } catch { }
    if (!fields.length) { toast(T('This PDF has no fillable fields. Use the Text tool to type on it.', 'इस PDF में भरने योग्य फ़ील्ड नहीं हैं। पाठ टूल से टाइप करें।'), 4000); setTool('text'); return; }
    const vals = S.formVals || {};
    const rows = fields.map((f, k) => {
      const n = f.getName(); const id = 'ff' + k; const label = `<span>${esc(n)}</span>`;
      if (f instanceof PDFLib.PDFTextField) return `<label class="fld">${label}<input id="${id}" data-n="${esc(n)}" data-t="text" value="${esc(vals[n] ?? f.getText() ?? '')}"></label>`;
      if (f instanceof PDFLib.PDFCheckBox) return `<label class="chk"><input type="checkbox" id="${id}" data-n="${esc(n)}" data-t="check"${(vals[n] ?? f.isChecked()) ? ' checked' : ''}>${label}</label>`;
      if (f instanceof PDFLib.PDFDropdown || f instanceof PDFLib.PDFOptionList || f instanceof PDFLib.PDFRadioGroup) { const opts = f.getOptions(); const cur = vals[n] ?? [].concat(f.getSelected ? f.getSelected() : [])[0]; return `<label class="fld">${label}<select id="${id}" data-n="${esc(n)}" data-t="choice"><option value=""></option>${opts.map(o => `<option${o === cur ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></label>`; }
      return '';
    }).join('');
    openSheet(T('Fill form', 'फ़ॉर्म भरें'), rows + '<p class="hint">' + T('Hindi (Unicode) values are supported. Choose “Flatten” when saving to lock the answers.','हिंदी (यूनिकोड) भी लिख सकते हैं। उत्तर लॉक करने के लिए सहेजते समय “Flatten” चुनें।') + '</p>', [{ label: T('Cancel', 'रद्द करें') }, { label: T('Apply', 'लागू करें'), primary: true, on: async () => {
      const v = {}; $$('#sheet [data-n]').forEach(el => { v[el.dataset.n] = el.dataset.t === 'check' ? el.checked : el.value; });
      busy(T('Filling form…', 'फ़ॉर्म भरा जा रहा है…'));
      try { pushUndo(); const d2 = await libLoad(S.bytes); await applyFormValues(d2, v, false); S.bytes = await d2.save({ updateFieldAppearances: false }); S.formVals = null; await reloadPdf(); redrawAll(); done(); toast(T('Form filled', 'फ़ॉर्म भर दिया गया')); }
      catch (e) { S.undo.pop(); err(e); }
    } }]);
  }
  async function applyFormValues(doc, v, flatten) {
    const form = doc.getForm(); const custom = [];
    for (const [n, val] of Object.entries(v)) {
      let f; try { f = form.getField(n); } catch { continue; }
      if (f instanceof PDFLib.PDFTextField) { f.setText(val || ''); if (/[^\x00-\xff]/.test(val || '')) custom.push([f, val]); }
      else if (f instanceof PDFLib.PDFCheckBox) val ? f.check() : f.uncheck();
      else if (f instanceof PDFLib.PDFRadioGroup) { if (val) f.select(val); }
      else if (f instanceof PDFLib.PDFDropdown || f instanceof PDFLib.PDFOptionList) { if (val) f.select(val); else f.clear(); }
    }
    custom.forEach(([f]) => form.markFieldAsClean(f.ref));
    form.updateFieldAppearances(await doc.embedFont(PDFLib.StandardFonts.Helvetica));
    // Hindi / other scripts: draw the value with the browser's text shaping and use it as the field's appearance
    await document.fonts.load('20px "Noto Sans Devanagari"', 'अ').catch(() => { });
    for (const [f, val] of custom) {
      for (const w of f.acroField.getWidgets()) {
        const r = w.getRectangle(); const K = 4; const c = document.createElement('canvas'); c.width = Math.max(4, Math.round(r.width * K)); c.height = Math.max(4, Math.round(r.height * K));
        const x = c.getContext('2d'); let px = Math.min(r.height * 0.68, 14) * K; x.font = `${px}px "Noto Sans Devanagari", sans-serif`;
        while (x.measureText(val).width > c.width - 4 * K && px > 4 * K) { px -= K; x.font = `${px}px "Noto Sans Devanagari", sans-serif`; }
        x.fillStyle = '#000'; x.textBaseline = 'middle'; x.fillText(val, 2 * K, c.height / 2 + px * 0.06);
        const img = await doc.embedPng(new Uint8Array(await (await new Promise(res => c.toBlob(res, 'image/png'))).arrayBuffer()));
        const xo = doc.context.formXObject([PDFLib.pushGraphicsState(), PDFLib.concatTransformationMatrix(r.width, 0, 0, r.height, 0, 0), PDFLib.drawObject('Im0'), PDFLib.popGraphicsState()], { BBox: [0, 0, r.width, r.height], Resources: { XObject: { Im0: img.ref } } });
        w.setNormalAppearance(doc.context.register(xo));
      }
    }
    if (flatten) form.flatten({ updateFieldAppearances: false });
  }

  /* ---------------- conversions out of PDF ---------------- */
  function rangeSheet(title, extra, label, run) {
    openSheet(title, `<label class="fld">${T('Pages (blank = all, e.g. 1-3, 5)','पृष्ठ (खाली = सभी, जैसे 1-3, 5)')}<input id="rgP"></label>${extra || ''}`, [{ label: T('Cancel', 'रद्द करें') }, { label, primary: true, on: async () => { const idx = parseRange($('#rgP').value, S.pages.length); if (!idx.length) { toast(T('No pages selected', 'कोई पृष्ठ नहीं चुना गया')); return false; } try { await run(idx); } catch (e) { err(e); } } }]);
  }
  const KR_OPT = '<label class="chk"><input type="checkbox" id="rgK" checked> ' + T('Convert Krutidev text to Unicode','कृतिदेव पाठ को यूनिकोड में बदलें') + '</label>';
  function toImagesSheet() {
    rangeSheet(T('PDF to images', 'PDF से चित्र'), `<div class="row"><label class="fld">${T('Format','प्रारूप')}<select id="imF"><option value="png">${T('PNG (sharp)','PNG (साफ़)')}</option><option value="jpg">${T('JPG (smaller)','JPG (छोटा)')}</option></select></label><label class="fld">${T('Quality','गुणवत्ता')}<select id="imD"><option value="96">${T('Screen · 96 dpi','स्क्रीन · 96 dpi')}</option><option value="150" selected>${T('Standard · 150 dpi','सामान्य · 150 dpi')}</option><option value="300">${T('Print · 300 dpi','प्रिंट · 300 dpi')}</option></select></label></div><label class="chk"><input type="checkbox" id="imA" checked> ${T('Include my edits','मेरे बदलाव शामिल करें')}</label>`, T('Convert', 'बदलें'), async idx => {
      const fmt = $('#imF').value, dpi = +$('#imD').value, withA = $('#imA').checked; busy(T('Making images…', 'चित्र बन रहे हैं…'));
      const outs = [];
      for (let n = 0; n < idx.length; n++) {
        const i = idx[n], p = S.pages[i]; const k = dpi / 72; const vp = p.pg.getViewport({ scale: k });
        const c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height); const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
        await p.pg.render({ canvasContext: ctx, viewport: vp, annotationMode: pdfjsLib.AnnotationMode.ENABLE }).promise;
        if (withA) { await fontsFor(S.annots[i]); S.annots[i].forEach(a => drawAnnot(ctx, a, k)); }
        outs.push({ name: `${baseName(S.name)}_p${i + 1}.${fmt}`, blob: await new Promise(r => c.toBlob(r, fmt === 'png' ? 'image/png' : 'image/jpeg', 0.9)) });
        progress((n + 1) / idx.length);
      }
      done(); deliver(outs, { zipName: baseName(S.name) + '_images' });
    });
  }
  function xmlEsc(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, ''); }
  async function makeDocx(paras) {
    await need('jszip');
    const run = p => `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Mangal"/>${p.bold ? '<w:b/><w:bCs/>' : ''}<w:sz w:val="${p.sz}"/><w:szCs w:val="${p.sz}"/><w:lang w:val="en-IN" w:bidi="hi-IN"/></w:rPr><w:t xml:space="preserve">${xmlEsc(p.text)}</w:t></w:r>`;
    const body = paras.map(p => p.br ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : `<w:p><w:pPr><w:spacing w:after="${p.after || 80}"/>${p.ind ? `<w:ind w:left="${p.ind}"/>` : ''}${p.center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${run(p)}</w:p>`).join('');
    const z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`);
    return z.generateAsync({ type: 'blob' });
  }
  function toWordSheet() {
    rangeSheet(T('PDF to Word', 'PDF से Word'), KR_OPT + '<p class="hint">' + T('Text and paragraphs are rebuilt so you can edit them in Word. Hindi uses the Mangal font. Scanned pages need OCR first.','पाठ और अनुच्छेद Word में संपादन योग्य बनते हैं। हिंदी मंगल फ़ॉन्ट में होगी। स्कैन पृष्ठों के लिए पहले OCR करें।') + '</p>', T('Convert', 'बदलें'), async idx => {
      const conv = $('#rgK').checked; busy(T('Reading text…', 'पाठ पढ़ा जा रहा है…')); const paras = []; let empty = 0;
      for (let n = 0; n < idx.length; n++) {
        const i = idx[n]; const lines = await pageLines(i, conv); if (!lines.length) empty++;
        const pw = S.pages[i].vw; const hs = lines.map(l => l.h).sort((a, b) => a - b); const med = hs[Math.floor(hs.length / 2)] || 11;
        let cur = null;
        lines.forEach((l, k) => {
          const next = lines[k + 1]; const centered = Math.abs((l.x + l.x2) / 2 - pw / 2) < pw * 0.06 && (l.x2 - l.x) < pw * 0.6;
          const p = cur || { text: '', sz: Math.round(clamp(l.h, 6, 40) * 2), bold: l.bold, center: centered, ind: l.x > pw * 0.18 && !centered ? Math.round((l.x - pw * 0.1) * 20) : 0 };
          p.text += (p.text ? ' ' : '') + l.text;
          const cont = next && !centered && next.y - l.y < l.h * 1.9 && Math.abs(next.h - l.h) < l.h * 0.2 && l.x2 > pw * 0.72 && Math.abs(next.x - lines[k].x) < l.h * 3;
          if (cont) cur = p; else { p.after = next && next.y - l.y > l.h * 2.2 ? 200 : 80; paras.push(p); cur = null; }
          if (l.h > med * 1.25) p.bold = true;
        });
        if (n < idx.length - 1) paras.push({ br: true });
        progress((n + 1) / idx.length);
      }
      const blob = await makeDocx(paras); done();
      if (empty === idx.length) toast(T('No text found — these look like scanned pages. Use OCR.', 'पाठ नहीं मिला — ये स्कैन पृष्ठ लगते हैं। OCR का उपयोग करें।'), 5000);
      await saveFile(baseName(S.name) + '.docx', blob);
    });
  }
  function toExcelSheet() {
    rangeSheet(T('PDF to Excel', 'PDF से Excel'), KR_OPT + '<label class="chk"><input type="checkbox" id="xlOne"> ' + T('All pages on one sheet','सभी पृष्ठ एक शीट में') + '</label><p class="hint">' + T('Columns are detected from the text positions — works best on tables and registers.','पाठ की स्थिति से कॉलम पहचाने जाते हैं — तालिकाओं और रजिस्टरों पर सबसे अच्छा।') + '</p>', T('Convert', 'बदलें'), async idx => {
      const conv = $('#rgK').checked, one = $('#xlOne').checked; busy(T('Detecting tables…', 'तालिकाएँ पहचानी जा रही हैं…')); await need('xlsx');
      const wb = XLSX.utils.book_new(); let all = [];
      for (let n = 0; n < idx.length; n++) {
        const lines = await pageLines(idx[n], conv); const rows = [];
        for (const l of lines) {
          const cells = []; let cur = null, prev = null;
          for (const s of l.segs) { const gap = prev ? s.x - (prev.x + prev.w) : 0; if (!cur || gap > s.h * 1.1) { cur = [s]; cells.push(cur); } else cur.push(s); prev = s; }
          const vals = [];
          cells.forEach(c => { const raw = c.map(x => x.str).join(' '); if (/\S(\s{2,}|\t)\S/.test(raw) && c.length === 1) raw.split(/\s{2,}|\t/).forEach(t => vals.push(c[0].kruti && conv ? Kruti.toUnicode(t) : t)); else vals.push(joinSegs(c, conv)); });
          rows.push(vals.map(t => { t = t.trim(); const num = t.replace(/,/g, ''); return /^-?\d+(\.\d+)?$/.test(num) && num.length < 15 ? +num : t; }));
        }
        if (one) { all = all.concat(rows, [[]]); } else XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), T('Page ', 'पृष्ठ ') + (idx[n] + 1));
        progress((n + 1) / idx.length);
      }
      if (one) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(all), 'Data');
      const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }); done();
      await saveFile(baseName(S.name) + '.xlsx', new Blob([out]));
    });
  }
  function toTextSheet() {
    rangeSheet(T('PDF to text', 'PDF से पाठ'), KR_OPT, T('Convert', 'बदलें'), async idx => {
      const conv = $('#rgK').checked; busy(T('Reading text…', 'पाठ पढ़ा जा रहा है…')); let t = '';
      for (let n = 0; n < idx.length; n++) { t += (n ? '\n\n' : '') + `— Page ${idx[n] + 1} —\n` + await pageTextStr(idx[n], conv); progress((n + 1) / idx.length); }
      done();
      openSheet(T('Extracted text', 'निकाला गया पाठ'), `<textarea class="out" id="txOut" readonly>${esc(t)}</textarea>`, [{ label: T('Copy', 'कॉपी करें'), on: async () => { try { await navigator.clipboard.writeText(t); toast(T('Copied', 'कॉपी हो गया')); } catch { $('#txOut').select(); } return false; } }, { label: T('Save .txt', '.txt सहेजें'), primary: true, on: () => saveFile(baseName(S.name) + '.txt', new Blob([t], { type: 'text/plain' })) }]);
    });
  }

  /* ---------------- OCR ---------------- */
  async function ocrRun(sources, langs) {
    await need('tess');
    const base = new URL('lib/tess/', location.href).href;
    busy(T('Starting text recognition…', 'पाठ पहचान शुरू हो रही है…'));
    const worker = await Tesseract.createWorker(langs, 1, { workerPath: base + 'dz-worker.js', corePath: base, langPath: base + 'data', workerBlobURL: false, cacheMethod: 'none', gzip: true,
      logger: m => { if (m.status === 'recognizing text') progress(m.progress); $('#busyMsg').textContent = m.status === 'recognizing text' ? `Reading text… (${ocrRun.n})` : 'Preparing ' + (m.status || '') + '…'; } });
    let out = '';
    try {
      for (let k = 0; k < sources.length; k++) { ocrRun.n = `${k + 1} of ${sources.length}`; const c = await sources[k].canvas(); const { data } = await worker.recognize(c); out += (sources.length > 1 ? `${k ? '\n\n' : ''}— ${sources[k].label} —\n` : '') + data.text.trim(); }
    } finally { await worker.terminate(); done(); }
    return out;
  }
  function ocrSheet(images) {
    const fromPdf = !images && !!S.bytes;
    openSheet(T('OCR — scan to text', 'OCR — स्कैन से पाठ'), `${fromPdf ? `<label class="fld">${T('Pages (blank = all)','पृष्ठ (खाली = सभी)')}<input id="ocP" value="${S.cur + 1}"></label>` : `<p>${images.length} image${images.length > 1 ? 's' : ''} selected.</p>`}
      <label class="fld">${T('Language','भाषा')}<select id="ocL"><option value="hin+eng">${T('Hindi + English','हिंदी + English')}</option><option value="hin">${T('Hindi only','केवल हिंदी')}</option><option value="eng">${T('English only','केवल English')}</option></select></label>
      <p class="hint">${T('Runs on your device. First run loads the language data (about 5 MB); each page takes 10–40 seconds on a phone.','आपके डिवाइस पर चलता है। पहली बार भाषा डेटा (लगभग 5 MB) लोड होता है; फ़ोन पर हर पृष्ठ में 10–40 सेकंड लगते हैं।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Read text', 'पाठ पढ़ें'), primary: true, on: async () => {
        const langs = $('#ocL').value.split('+');
        let sources;
        if (fromPdf) sources = parseRange($('#ocP').value, S.pages.length).map(i => ({ label: T('Page ', 'पृष्ठ ') + (i + 1), canvas: async () => { const p = S.pages[i]; const vp = p.pg.getViewport({ scale: 2.4 }); const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); await p.pg.render({ canvasContext: x, viewport: vp }).promise; return c; } }));
        else sources = images.map(f => ({ label: f.name, canvas: async () => { const { im } = await addImg(await shrinkImage(await fileToDataUrl(f), 2600)); const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight; c.getContext('2d').drawImage(im, 0, 0); return c; } }));
        closeSheet();
        try {
          const text = await ocrRun(sources, langs);
          showOcr(text, S.name ? baseName(S.name) : 'scan');
        } catch (e) { err(e); }
      } }]);
  }

  function showOcr(text, base) {
    openSheet(T('Recognised text', 'पहचाना गया पाठ'), `<textarea class="out" id="ocOut">${esc(text)}</textarea><p class="hint">${T('Check names and numbers — OCR can misread faint or handwritten text.','नाम और संख्याएँ जाँच लें — धुंधला या हस्तलिखित पाठ गलत पढ़ा जा सकता है।')}</p>`,
            [{ label: T('Copy', 'कॉपी करें'), on: async () => { try { await navigator.clipboard.writeText($('#ocOut').value); toast(T('Copied', 'कॉपी हो गया')); } catch { $('#ocOut').select(); } return false; } },
             { label: T('Save .txt', '.txt सहेजें'), on: () => { saveFile(base + '_ocr.txt', new Blob([$('#ocOut').value], { type: 'text/plain' })); return false; } },
             { label: T('Save Word', 'Word सहेजें'), primary: true, on: async () => { const t = $('#ocOut').value; const blob = await makeDocx(t.split('\n').map(l => /^— .+ —$/.test(l) ? { br: true } : { text: l, sz: 24 })); await saveFile(base + '_ocr.docx', blob); return false; } }]);
  }
  /* ---------------- images to PDF / scanner ---------------- */
  function imagesToPdfSheet(initial) {
    const files = [...(initial || [])];
    const sh = openSheet(T('Images to PDF · Scan', 'फ़ोटो से PDF · स्कैन'), `<div class="flist" id="ipL"></div><button class="btn" id="ipAdd" type="button"><svg><use href="#i-plus"/></svg>${T('Add photos','फ़ोटो जोड़ें')}</button>
      <div class="row"><label class="fld">${T('Page size','पृष्ठ आकार')}<select id="ipS"><option value="a4">${T('A4','A4')}</option><option value="letter">${T('Letter','Letter')}</option><option value="legal">${T('Legal','Legal')}</option><option value="fit">${T('Same as photo','फ़ोटो जितना')}</option></select></label><label class="fld">${T('Orientation','दिशा')}<select id="ipO"><option value="auto">${T('Auto','स्वतः')}</option><option value="p">${T('Portrait','खड़ा')}</option><option value="l">${T('Landscape','आड़ा')}</option></select></label></div>
      <div class="row"><label class="fld">${T('Margin','हाशिया')}<select id="ipM"><option value="0">${T('None','कोई नहीं')}</option><option value="18" selected>${T('Small','छोटा')}</option><option value="40">${T('Large','बड़ा')}</option></select></label><label class="fld">${T('Look','रूप')}<select id="ipF"><option value="none">${T('Original colour','मूल रंग')}</option><option value="doc" selected>${T('Document scan (clean white)','दस्तावेज़ स्कैन (साफ़ सफ़ेद)')}</option><option value="gray">${T('Greyscale','ग्रेस्केल')}</option><option value="bw">${T('Black &amp; white','श्वेत-श्याम')}</option></select></label></div>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Make PDF', 'PDF बनाएँ'), primary: true, on: async () => {
        if (!files.length) { toast(T('Add at least one photo', 'कम से कम एक फ़ोटो जोड़ें')); return false; }
        busy(T('Building PDF…', 'PDF बन रही है…'));
        try { const out = await imagesToPdfBytes(files, { size: $('#ipS').value, orient: $('#ipO').value, margin: +$('#ipM').value, filter: $('#ipF').value }); done(); await openPdf(out, baseName(files[0].name) + '.pdf'); toast(T('PDF ready — tap Save to download', 'PDF तैयार है — डाउनलोड के लिए सहेजें दबाएँ')); }
        catch (e) { err(e); }
      } }]);
    const draw = () => { $('#ipL', sh).innerHTML = files.map((f, k) => `<div class="fitem"><span>${k + 1}. ${esc(f.name)}</span><button data-u="${k}">↑</button><button data-d="${k}">↓</button><button data-r="${k}">✕</button></div>`).join('') || '<p class="hint">' + T('No photos yet.','अभी कोई फ़ोटो नहीं।') + '</p>'; };
    $('#ipAdd', sh).onclick = async () => { files.push(...await pickFiles('image/*', true)); draw(); };
    $('#ipL', sh).onclick = e => { const b = e.target.closest('button'); if (!b) return; const k = +(b.dataset.u ?? b.dataset.d ?? b.dataset.r); if (b.dataset.r != null) files.splice(k, 1); else { const j = b.dataset.u != null ? k - 1 : k + 1; if (j >= 0 && j < files.length) [files[j], files[k]] = [files[k], files[j]]; } draw(); };
    draw();
  }
  async function imagesToPdfBytes(files, o) {
    const doc = await PDFDocument.create();
    const SZ = { a4: [595.28, 841.89], letter: [612, 792], legal: [612, 1008] };
    for (let k = 0; k < files.length; k++) {
      let bmp; try { bmp = await createImageBitmap(files[k], { imageOrientation: 'from-image' }); } catch { const { im } = await addImg(await fileToDataUrl(files[k])); bmp = im; }
      const iw = bmp.width || bmp.naturalWidth, ih = bmp.height || bmp.naturalHeight; const sc = Math.min(1, 2400 / Math.max(iw, ih));
      const c = document.createElement('canvas'); c.width = Math.round(iw * sc); c.height = Math.round(ih * sc); const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); ctx.drawImage(bmp, 0, 0, c.width, c.height);
      if (o.filter !== 'none') filterImage(ctx, c.width, c.height, o.filter);
      const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.85)); const img = await doc.embedJpg(new Uint8Array(await blob.arrayBuffer()));
      let [pw, ph] = o.size === 'fit' ? [c.width * 0.6, c.height * 0.6] : SZ[o.size];
      const land = o.orient === 'l' || (o.orient === 'auto' && c.width > c.height);
      if (o.size !== 'fit' && land) [pw, ph] = [ph, pw];
      const m = o.size === 'fit' ? 0 : o.margin; const f = Math.min((pw - 2 * m) / c.width, (ph - 2 * m) / c.height); const w = c.width * f, h = c.height * f;
      const pg = doc.addPage([pw, ph]); pg.drawImage(img, { x: (pw - w) / 2, y: (ph - h) / 2, width: w, height: h });
      progress((k + 1) / files.length);
    }
    return doc.save();
  }
  function filterImage(ctx, w, h, mode) {
    const d = ctx.getImageData(0, 0, w, h), a = d.data;
    if (mode === 'doc' || mode === 'bw') {
      const sw = Math.max(1, Math.round(w / 24)), shh = Math.max(1, Math.round(h / 24));
      const s = document.createElement('canvas'); s.width = sw; s.height = shh; const sc = s.getContext('2d'); sc.drawImage(ctx.canvas, 0, 0, sw, shh);
      const b = document.createElement('canvas'); b.width = w; b.height = h; const bc = b.getContext('2d'); bc.imageSmoothingQuality = 'high'; bc.drawImage(s, 0, 0, w, h); const bg = bc.getImageData(0, 0, w, h).data;
      for (let i = 0; i < a.length; i += 4) {
        for (let c = 0; c < 3; c++) { const v = a[i + c] / Math.max(40, bg[i + c]) * 255; a[i + c] = clamp((v - 30) * 1.25, 0, 255); }
        if (mode === 'bw') { const g = a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114; const v = g > 170 ? 255 : g < 110 ? 0 : (g - 110) * 4.25; a[i] = a[i + 1] = a[i + 2] = v; }
      }
    } else if (mode === 'gray') { for (let i = 0; i < a.length; i += 4) { const g = a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114; a[i] = a[i + 1] = a[i + 2] = g; } }
    ctx.putImageData(d, 0, 0);
  }

  /* ---------------- Hindi tools ---------------- */
  async function loadKrutiFont(buf, persist) {
    const ff = new FontFace('KrutiUser', buf); await ff.load(); document.fonts.add(ff); krutiFontLoaded = true; fontOK.add('KrutiUser'); fontOK.add('bKrutiUser');
    if (persist) { try { const u = new Uint8Array(buf); let s = ''; for (let k = 0; k < u.length; k += 32768) s += String.fromCharCode.apply(null, u.subarray(k, k + 32768)); localStorage.setItem('dz-kruti', btoa(s)); } catch { } }
  }
  // a Kruti Dev font installed on the computer (common on government PCs) is used automatically
  (async () => {
    if (krutiFontLoaded) return;
    for (const n of ['Kruti Dev 010', 'KrutiDev010', 'Kruti Dev 010 Regular', 'DevLys 010']) {
      try { const ff = new FontFace('KrutiUser', `local('${n}')`); await ff.load(); document.fonts.add(ff); krutiFontLoaded = true; fontOK.add('KrutiUser'); fontOK.add('bKrutiUser'); return; } catch { }
    }
  })();
  (async () => { try { const b = localStorage.getItem('dz-kruti'); if (b) { const bin = atob(b); const u = new Uint8Array(bin.length); for (let k = 0; k < bin.length; k++) u[k] = bin.charCodeAt(k); await loadKrutiFont(u.buffer, false); } } catch { } })();

  function hindiSheet() {
    const sh = openSheet(T('Hindi tools · कृतिदेव ⇄ यूनिकोड', 'हिंदी टूल्स · कृतिदेव ⇄ यूनिकोड'), `<div class="kbox">
      <label class="fld">${T('Krutidev text (paste here)','कृतिदेव पाठ (यहाँ चिपकाएँ)')}<textarea id="hkK" style="font-family:${krutiFontLoaded ? 'KrutiUser,' : ''}monospace" placeholder="e.g. Hkkjr ljdkj] e/;izns'k"></textarea></label>
      <div class="pactions"><button class="btn primary" id="hkToU" type="button">${T('↓ Krutidev → Unicode','↓ कृतिदेव → यूनिकोड')}</button><button class="btn" id="hkToK" type="button">${T('↑ Unicode → Krutidev','↑ यूनिकोड → कृतिदेव')}</button><button class="btn" id="hkCp" type="button">${T('Copy Unicode','यूनिकोड कॉपी करें')}</button><button class="btn" id="hkCk" type="button">${T('Copy Krutidev','कृतिदेव कॉपी करें')}</button></div>
      <label class="fld">${T('Unicode text (मंगल / Noto)','यूनिकोड पाठ (मंगल / Noto)')}<textarea id="hkU" placeholder="भारत सरकार, मध्यप्रदेश"></textarea></label></div>
      <div class="pactions"><button class="btn" id="hkFile" type="button"><svg><use href="#i-word"/></svg>${T('Convert a Word / text file','Word / पाठ फ़ाइल बदलें')}</button><button class="btn" id="hkFont" type="button">${krutiFontLoaded ? 'Kruti Dev font loaded ✓ — replace' : 'Load my Kruti Dev font (.ttf)'}</button></div>
      <p class="hint">Word files: only text set in a Kruti Dev / DevLys font is converted, so English stays untouched. To <b>type in Krutidev</b> on PDFs, load your Kruti Dev font file once; it stays in this browser.</p>`, [{ label: T('Done', 'हो गया'), primary: true }]);
    const K = $('#hkK', sh), U2 = $('#hkU', sh);
    $('#hkToU', sh).onclick = () => U2.value = Kruti.toUnicode(K.value);
    $('#hkToK', sh).onclick = () => K.value = Kruti.fromUnicode(U2.value);
    const cp = async t => { try { await navigator.clipboard.writeText(t); toast(T('Copied', 'कॉपी हो गया')); } catch { toast(T('Select the text and copy', 'पाठ चुनें और कॉपी करें')); } };
    $('#hkCp', sh).onclick = () => cp(U2.value); $('#hkCk', sh).onclick = () => cp(K.value);
    $('#hkFont', sh).onclick = async () => { const [f] = await pickFiles('.ttf,.otf,.woff,font/*'); if (!f) return; try { await loadKrutiFont(await f.arrayBuffer(), true); toast(T('Kruti Dev font ready — choose “Kruti Dev (your font)” in the Text tool', 'कृतिदेव फ़ॉन्ट तैयार — पाठ टूल में “Kruti Dev (your font)” चुनें')); $('#hkFont', sh).textContent = 'Kruti Dev font loaded ✓ — replace'; K.style.fontFamily = 'KrutiUser,monospace'; } catch { toast(T('That font file could not be loaded', 'यह फ़ॉन्ट फ़ाइल लोड नहीं हो सकी')); } };
    $('#hkFile', sh).onclick = async () => {
      const [f] = await pickFiles('.docx,.txt'); if (!f) return;
      try {
        busy(T('Converting…', 'बदला जा रहा है…'));
        if (/\.docx$/i.test(f.name)) { await need('jszip', 'mammoth'); const r = await Office.krutiDocx(await f.arrayBuffer()); done(); if (!r.count) { toast('No Kruti Dev / DevLys font text found in this file. If it is Krutidev, open it and use Kruti→Unicode.', 6000); return; } await saveFile(baseName(f.name) + '_unicode.docx', new Blob([r.buf])); toast(r.count + ' text runs converted'); }
        else { const t = await f.text(); done(); await saveFile(baseName(f.name) + '_unicode.txt', new Blob([Kruti.toUnicode(t)], { type: 'text/plain' })); }
      } catch (e) { err(e); }
    };
  }

  /* ---------------- tool catalogue ---------------- */
  const CAT = [
    [T('Edit & sign', 'संपादन और हस्ताक्षर'), [
      ['edit', 'i-edit', T('Edit PDF', 'PDF संपादित करें'), T('Text, draw, highlight, shapes', 'पाठ, ड्रॉइंग, हाइलाइट, आकृतियाँ'), true], ['sign', 'i-sign', T('Sign', 'हस्ताक्षर'), T('Draw, type or photo', 'बनाएँ, टाइप करें या फ़ोटो'), true], ['form', 'i-form', T('Fill form', 'फ़ॉर्म भरें'), T('Fillable fields', 'भरने योग्य फ़ील्ड'), true],
      ['stamp', 'i-stamp', T('Stamp', 'मुहर'), 'स्वीकृत, सत्यापित, APPROVED…', true], ['redact', 'i-redact', T('Redact', 'छिपाएँ'), T('Remove text for good', 'पाठ स्थायी रूप से हटाएँ'), true], ['ocr', 'i-ocr', 'OCR', T('Scan → text (Hindi + English)', 'स्कैन → पाठ (हिंदी + English)'), false]]],
    [T('Organise', 'व्यवस्थित करें'), [
      ['pages', 'i-pages', T('Organise pages', 'पृष्ठ व्यवस्थित करें'), T('Rotate, delete, reorder', 'घुमाएँ, हटाएँ, क्रम बदलें'), true], ['merge', 'i-merge', T('Merge', 'जोड़ें'), T('Join PDFs and photos', 'PDF और फ़ोटो जोड़ें'), false], ['split', 'i-split', T('Split', 'विभाजित करें'), T('By ranges or every N pages', 'पृष्ठ सीमा या हर N पृष्ठ पर'), true],
      ['crop', 'i-crop', T('Crop', 'काटें'), T('Trim page edges', 'पृष्ठ के किनारे काटें'), true], ['water', 'i-water', T('Watermark', 'वॉटरमार्क'), 'गोपनीय / CONFIDENTIAL', true], ['num', 'i-num', T('Page numbers', 'पृष्ठ संख्या'), T('Header and footer too', 'हेडर और फुटर भी'), true]]],
    [T('Convert', 'बदलें'), [
      ['office', 'i-word', 'Word / Excel / PPT', T('Open, edit and convert to PDF', 'खोलें, बदलें और PDF बनाएँ'), false], ['scan', 'i-camera', T('Scanner', 'स्कैनर'), T('Camera → auto crop → PDF', 'कैमरा → स्वतः क्रॉप → PDF'), false], ['img2pdf', 'i-imgpdf', T('Photos to PDF', 'फ़ोटो से PDF'), T('Pick many photos at once', 'एक साथ कई फ़ोटो चुनें'), false],
      ['pdf2word', 'i-word', T('PDF to Word', 'PDF से Word'), T('Editable .docx', 'संपादन योग्य .docx'), true], ['pdf2xls', 'i-sheet', T('PDF to Excel', 'PDF से Excel'), T('Tables to .xlsx', 'तालिकाएँ .xlsx में'), true], ['pdf2img', 'i-image', T('PDF to images', 'PDF से चित्र'), T('PNG or JPG', 'PNG या JPG'), true], ['pdf2txt', 'i-text', T('PDF to text', 'PDF से पाठ'), T('Copy all text', 'पूरा पाठ कॉपी करें'), true]]],
    [T('Secure & optimise', 'सुरक्षा और अनुकूलन'), [
      ['protect', 'i-lock', T('Protect', 'सुरक्षित करें'), T('AES-256 password', 'AES-256 पासवर्ड'), true], ['unlock', 'i-unlock', T('Remove password', 'पासवर्ड हटाएँ'), T('Unlock a PDF you can open', 'जिस PDF का पासवर्ड पता है उसे खोलें'), false],
      ['compress', 'i-compress', T('Compress', 'छोटा करें'), T('Smaller for email', 'ईमेल के लिए छोटा'), true], ['meta', 'i-info', T('Properties', 'विवरण'), T('Title, author, keywords', 'शीर्षक, लेखक, कीवर्ड'), true]]],
    [T('Hindi', 'हिंदी'), [
      ['hindi', 'i-hindi', 'Krutidev ⇄ Unicode', T('Text and Word files', 'पाठ और Word फ़ाइलें'), false], ['krutipdf', 'i-hindi', T('Krutidev PDF → Hindi', 'कृतिदेव PDF → हिंदी'), T('Read old Krutidev PDFs', 'पुरानी कृतिदेव PDF पढ़ें'), true]]]
  ];
  const ACTIONS = {
    edit: () => setTool('text'), sign: () => setTool('sign'), stamp: () => setTool('stamp'), redact: () => setTool('redact'), form: formSheet,
    ocr: () => S.bytes && !$('#editor').hidden ? ocrSheet() : pickFiles('.pdf,image/*', true).then(async fs => { if (!fs.length) return; if (/pdf$/i.test(fs[0].name)) { await openFile(fs[0]); ocrSheet(); } else ocrSheet(fs); }),
    pages: pagesSheet, merge: mergeSheet, split: splitSheet, crop: cropSheet, water: watermarkSheet, num: numbersSheet,
    office: () => pickFiles('.doc,.docx,.dot,.dotx,.odt,.rtf,.txt,.xls,.xlsx,.xlsm,.xlsb,.ods,.csv,.ppt,.pptx,.pps,.ppsx,.odp').then(f => f[0] && openFile(f[0])),
    img2pdf: () => Scanner.open({ gallery: true }), pdf2word: toWordSheet, pdf2xls: toExcelSheet, pdf2img: toImagesSheet, pdf2txt: toTextSheet,
    protect: () => saveSheet(true), unlock: () => pickFiles('.pdf').then(async f => { if (!f[0]) return; await openFile(f[0]); toast(T('If it asked for a password, it is now removed — tap Save', 'पासवर्ड हटा दिया गया है — सहेजें दबाएँ'), 5000); }),
    compress: compressSheet, meta: metaSheet, hindi: hindiSheet, krutipdf: krutiSheet, scan: () => window.Scanner && Scanner.open()
  };
  async function runTool(id, needsPdf) {
    try {
      if (needsPdf && (!S.bytes || $('#editor').hidden)) {
        if (!S.bytes || $('#editor').hidden) { const [f] = await pickFiles('.pdf'); if (!f) return; await openPdf(new Uint8Array(await f.arrayBuffer()), f.name); }
      }
      await ACTIONS[id]();
    } catch (e) { err(e); }
  }
  const tileHtml = (only) => CAT.map(([g, items]) => `<div class="grp"><h2>${g}</h2><div class="grid">${items.filter(it => !only || only(it)).map(([id, ic, t, s, np]) => `<button class="tile" data-tool="${id}" data-np="${np ? 1 : ''}"><svg><use href="#${ic}"/></svg><b>${esc(t)}</b><small>${esc(s)}</small></button>`).join('')}</div></div>`).join('');
  $('#toolGrid').innerHTML = tileHtml();
  document.addEventListener('click', e => { const t = e.target.closest('[data-tool]'); if (!t) return; const inSheet = t.closest('#sheet'); if (inSheet) closeSheet(); runTool(t.dataset.tool, !!t.dataset.np); });
  $('#eMore').onclick = () => openSheet(T('All tools', 'सभी टूल्स'), tileHtml(it => it[0] !== 'unlock') + `<div class="pactions" style="margin-top:12px"><button class="btn" id="mmNight">${S.night ? 'Day mode' : 'Night reading mode'}</button><button class="btn" id="mmText">${T('Page text','पृष्ठ का पाठ')}</button><button class="btn" id="mmClose">${T('Close document','दस्तावेज़ बंद करें')}</button></div>`, []);
  document.addEventListener('click', e => {
    if (e.target.id === 'mmNight') { S.night = !S.night; $('#editor').classList.toggle('night', S.night); closeSheet(); }
    if (e.target.id === 'mmText') { closeSheet(); textView(); }
    if (e.target.id === 'mmClose') { closeSheet(); show('home'); }
  });

  /* ---------------- home wiring ---------------- */
  $('#openBtn').onclick = () => $('#fileIn').click();
  $('#heroScan').onclick = e => { e.preventDefault(); e.stopPropagation(); Scanner.open(); };
  $('#fileIn').onchange = e => { const fs = [...e.target.files]; e.target.value = ''; openFiles(fs); };
  const drop = $('#drop');
  ['dragenter', 'dragover'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  document.addEventListener('drop', e => { const fs = [...(e.dataTransfer && e.dataTransfer.files || [])]; if (!fs.length) return; if (!$('#editor').hidden && S.bytes && fs.every(f => /pdf$|^image\//i.test(f.type || f.name))) { insertFiles(S.pages.length - 1, fs).catch(err); toast(T('Adding at the end…', 'अंत में जोड़ा जा रहा है…')); } else openFiles(fs); });
  $('#eBack').onclick = () => show('home');
  // Android app hooks: back button and files opened from other apps
  window.dzBack = () => {
    if (!$('#busy').hidden) return 'handled';
    if (!$('#sheet').hidden) { closeSheet(); return 'handled'; }
    if ($('#scEdit') && !$('#scEdit').hidden) { $('#seBack').click(); return 'handled'; }
    if ($('#scanner') && !$('#scanner').hidden) { $('#scBack').click(); return 'handled'; }
    if (TS.i >= 0) { clearTextSel(); return 'handled'; }
    if (!$('#searchBar').hidden) { $('#searchClose').click(); return 'handled'; }
    if (!$('#editor').hidden || !$('#office').hidden) { show('home'); return 'handled'; }
    return 'exit';
  };
  window.dzIncoming = async () => {
    const A = window.DzAndroid; if (!A || !A.incomingCount) return;
    const n = A.incomingCount(); if (!n) return;
    busy(T('Opening…', 'खुल रहा है…'));
    const files = [];
    try {
      for (let i = 0; i < n; i++) {
        const size = A.incomingSize(i); if (!size) continue;
        const name = A.incomingName(i) || 'document', mime = A.incomingMime(i) || '';
        const out = new Uint8Array(size); const CH = 1048576;
        for (let o = 0; o < size; o += CH) { const bin = atob(A.incomingChunk(i, o, CH)); for (let k = 0; k < bin.length; k++) out[o + k] = bin.charCodeAt(k); }
        let fname = name; if (!/\.[a-z0-9]{2,5}$/i.test(fname)) { const e = { 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp' }[mime]; if (e) fname += '.' + e; }
        files.push(new File([out], fname, { type: mime }));
        progress((i + 1) / n);
      }
    } finally { A.incomingDone(); done(); }
    if (files.length) openFiles(files);
  };
  window.dzDesktopIncoming = async () => {
    if (!window.DzDesktop) return;
    try { const f = await window.DzDesktop.incoming(); if (f && f.data) openFile(new File([f.data], f.name)); } catch (e) { err(e); }
  };
  if (window.DzDesktop) setTimeout(window.dzDesktopIncoming, 300);
  window.U = { need, esc, toast, busy, progress, done, err, saveFile, openSheet, closeSheet, openPdf, show };
  Office.wire();
  setTool('select');

  window.DZ = { deliver, saveFile, shareNow, showOcr, copyText, S, buildPdf, openPdf, pageTextStr, Kruti: window.Kruti, setTool, imagesToPdfBytes, ocrRun, structOp, rotatePages, deletePages, movePages, duplicatePages, insertBlank, reorder };
}
