/* Document scanner: camera / gallery → auto crop (edge detection + perspective) → auto filter → PDF or images → save / share */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const T = (a, b) => (window.T ? window.T(a, b) : a);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const U = () => window.U;
  const SC = { pages: [], cur: -1, mode: 'crop', drag: -1, idMode: false };
  let uid = 1;

  const FILTERS = [['auto', T('Auto', 'स्वतः')], ['magic', T('Magic colour', 'मैजिक रंग')], ['doc', T('Document', 'दस्तावेज़')], ['bw', T('Black & white', 'श्वेत-श्याम')], ['gray', T('Grey', 'ग्रे')], ['bright', T('Bright', 'उजला')], ['none', T('Original', 'मूल')]];

  /* ---------- UI ---------- */
  function build() {
    if ($('#scanner')) return;
    const sec = document.createElement('section'); sec.id = 'scanner'; sec.className = 'view'; sec.hidden = true;
    sec.innerHTML = `<header class="ebar"><button class="ib" id="scBack" title="Back"><svg><use href="#i-back"/></svg></button>
      <div class="fname"><b>${T('Scanner', 'स्कैनर')}</b><small id="scCount"></small></div>
      <button class="btn" id="scOcr"><svg><use href="#i-ocr"/></svg><span class="hide-xs">${T('Text', 'पाठ')}</span></button>
      <button class="btn primary" id="scMake"><svg><use href="#i-save"/></svg>${T('Save / Share', 'सहेजें / शेयर')}</button></header>
      <div id="scBody"><div class="scgrid" id="scGrid"></div></div>
      <nav class="scbar"><button class="scb" id="scGal"><svg><use href="#i-image"/></svg>${T('Gallery', 'गैलरी')}</button>
        <button class="shutter" id="scCam" aria-label="${T('Take photo', 'फ़ोटो लें')}"><svg><use href="#i-camera"/></svg></button>
        <button class="scb" id="scAll"><svg><use href="#i-water"/></svg>${T('Filter all', 'सभी पर फ़िल्टर')}</button></nav>`;
    document.body.insertBefore(sec, $('#scrim'));
    const ed = document.createElement('div'); ed.id = 'scEdit'; ed.hidden = true;
    ed.innerHTML = `<header class="ebar"><button class="ib" id="seBack" title="Back"><svg><use href="#i-back"/></svg></button>
      <div class="fname"><b>${T('Adjust page', 'पृष्ठ ठीक करें')}</b><small id="seInfo"></small></div>
      <div class="seg" id="seMode" style="min-width:160px"><button data-m="crop">${T('Crop', 'काटें')}</button><button data-m="preview">${T('Result', 'परिणाम')}</button></div>
      <button class="btn primary" id="seDone">${T('Done', 'हो गया')}</button></header>
      <div class="scstage" id="seStage"><canvas id="seCan"></canvas><svg id="seSvg"></svg></div>
      <div class="scfil scroll" id="seFil">${FILTERS.map(([k, l]) => `<button class="chip" data-f="${k}">${l}</button>`).join('')}</div>
      <nav class="scbar small"><button class="scb" data-a="auto"><svg><use href="#i-crop"/></svg>${T('Auto crop', 'स्वतः काटें')}</button><button class="scb" data-a="full"><svg><use href="#i-pages"/></svg>${T('Full photo', 'पूरी फ़ोटो')}</button>
        <button class="scb" data-a="rl"><svg style="transform:scaleX(-1)"><use href="#i-rotate"/></svg>${T('Left', 'बाएँ')}</button><button class="scb" data-a="rr"><svg><use href="#i-rotate"/></svg>${T('Right', 'दाएँ')}</button>
        <button class="scb" data-a="prev">◀ ${T('Move', 'पीछे')}</button><button class="scb" data-a="next">${T('Move', 'आगे')} ▶</button>
        <button class="scb" data-a="retake"><svg><use href="#i-camera"/></svg>${T('Retake', 'फिर से लें')}</button><button class="scb" data-a="del" style="color:var(--acc)"><svg><use href="#i-trash"/></svg>${T('Delete', 'हटाएँ')}</button></nav>
      <div class="senext" id="seNext" hidden><button class="btn" id="seKeep">${T('Keep & scan next page', 'रखें और अगला पृष्ठ स्कैन करें')}</button></div>`;
    document.body.insertBefore(ed, $('#scrim'));

    $('#scBack').onclick = () => { if (SC.pages.length) U().openSheet(T('Leave the scanner?', 'स्कैनर छोड़ें?'), `<p>${T('Your scanned pages stay here until you close the app.', 'आपके स्कैन किए पृष्ठ ऐप बंद होने तक यहीं रहेंगे।')}</p>`, [{ label: T('Discard pages', 'पृष्ठ हटाएँ'), on: () => { SC.pages = []; renderGrid(); U().show('home'); } }, { label: T('Keep and leave', 'रखें और बाहर जाएँ'), primary: true, on: () => U().show('home') }]); else U().show('home'); };
    $('#scCam').onclick = () => capture();
    $('#scGal').onclick = () => gallery();
    $('#scAll').onclick = filterAllSheet;
    $('#scMake').onclick = makeSheet;
    $('#scOcr').onclick = ocrPages;
    $('#scGrid').onclick = e => { const c = e.target.closest('[data-pid]'); if (c) openEditor(SC.pages.findIndex(p => p.id === +c.dataset.pid)); else if (e.target.closest('#scEmptyCam')) capture(); else if (e.target.closest('#scEmptyGal')) gallery(); };
    $('#seBack').onclick = () => closeEditor();
    $('#seDone').onclick = () => closeEditor();
    $('#seKeep').onclick = () => { closeEditor(); capture(); };
    $('#seMode').onclick = e => { const b = e.target.closest('[data-m]'); if (b) { SC.mode = b.dataset.m; drawEditor(); } };
    $('#seFil').onclick = e => { const b = e.target.closest('[data-f]'); if (!b) return; const p = SC.pages[SC.cur]; p.filter = b.dataset.f; p.thumb = null; SC.mode = 'preview'; drawEditor(); };
    ed.querySelector('.scbar').onclick = e => { const b = e.target.closest('[data-a]'); if (b) editAction(b.dataset.a); };
    const svg = $('#seSvg');
    svg.addEventListener('pointerdown', e => { const h = e.target.closest('[data-h]'); if (!h) return; SC.drag = +h.dataset.h; svg.setPointerCapture(e.pointerId); e.preventDefault(); });
    svg.addEventListener('pointermove', e => { if (SC.drag < 0) return; const p = SC.pages[SC.cur]; const m = SC.map; const r = svg.getBoundingClientRect();
      const x = (e.clientX - r.left - m.ox) / m.k, y = (e.clientY - r.top - m.oy) / m.k; p.quad[SC.drag] = [clamp(x, 0, p.img.width), clamp(y, 0, p.img.height)]; drawQuad(); });
    const up = () => { if (SC.drag >= 0) { SC.drag = -1; SC.pages[SC.cur].thumb = null; } };
    svg.addEventListener('pointerup', up); svg.addEventListener('pointercancel', up);
    window.addEventListener('resize', () => { if (!$('#scEdit').hidden) drawEditor(); });
  }

  function open(opts = {}) {
    build();
    $$('.view').forEach(v => v.hidden = v.id !== 'scanner');
    renderGrid();
    if (opts.files && opts.files.length) addFiles(opts.files, false);
    else if (opts.gallery) gallery();
  }

  function renderGrid() {
    const g = $('#scGrid'); if (!g) return;
    $('#scCount').textContent = SC.pages.length ? `${SC.pages.length} ${T(SC.pages.length === 1 ? 'page' : 'pages', 'पृष्ठ')}` : T('Camera or gallery', 'कैमरा या गैलरी');
    $('#scMake').disabled = $('#scOcr').disabled = $('#scAll').disabled = !SC.pages.length;
    if (!SC.pages.length) {
      g.innerHTML = `<div class="scempty"><div class="scpic" aria-hidden="true"><i></i><i></i><i></i></div><h2>${T('Scan documents', 'दस्तावेज़ स्कैन करें')}</h2>
        <p>${T('Take photos of pages or pick them from the gallery. Edges are found and straightened automatically, the paper is cleaned, and you get a PDF or images to save or share.', 'पृष्ठों की फ़ोटो लें या गैलरी से चुनें। किनारे अपने-आप पहचानकर सीधे किए जाते हैं, काग़ज़ साफ़ होता है, और आपको सहेजने या शेयर करने के लिए PDF या चित्र मिलते हैं।')}</p>
        <div class="pactions" style="justify-content:center"><button class="btn primary big" id="scEmptyCam"><svg><use href="#i-camera"/></svg>${T('Take photo', 'फ़ोटो लें')}</button><button class="btn big" id="scEmptyGal"><svg><use href="#i-image"/></svg>${T('Choose photos', 'फ़ोटो चुनें')}</button></div></div>`;
      return;
    }
    g.innerHTML = SC.pages.map((p, k) => `<button class="sccard" data-pid="${p.id}"><img alt="" src="${p.thumb || ''}"><span>${k + 1}</span></button>`).join('');
    SC.pages.forEach((p, k) => { if (!p.thumb) thumbOf(p).then(u => { const im = g.querySelector(`[data-pid="${p.id}"] img`); if (im) im.src = u; }); });
  }
  async function thumbOf(p) {
    if (p.thumb) return p.thumb;
    await tick(); const c = processPage(p, 420); p.thumb = c.toDataURL('image/jpeg', 0.8); return p.thumb;
  }
  const tick = () => new Promise(r => setTimeout(r, 0));

  /* ---------- input ---------- */
  function pick(accept, multiple, capture) {
    return new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.accept = accept; i.multiple = !!multiple; if (capture) i.setAttribute('capture', 'environment'); i.onchange = () => res([...i.files]); i.click(); });
  }
  async function capture(replaceIdx) {
    const fs = await pick('image/*', false, true); if (!fs.length) return;
    await addFiles(fs, true, replaceIdx);
  }
  async function gallery() {
    if (window.DzAndroid) U().toast(T('Tip: tap several photos to select them together', 'सुझाव: एक साथ चुनने के लिए कई फ़ोटो पर टैप करें'), 2500);
    const fs = await pick('image/*', true, false); if (fs.length) await addFiles(fs, false);
  }
  async function loadImage(f) {
    let bmp;
    try { bmp = await createImageBitmap(f, { imageOrientation: 'from-image' }); }
    catch { bmp = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = () => rej(new Error(T('Could not read that image', 'यह चित्र पढ़ा नहीं जा सका'))); im.src = URL.createObjectURL(f); }); }
    const w = bmp.width || bmp.naturalWidth, h = bmp.height || bmp.naturalHeight; const k = Math.min(1, 2600 / Math.max(w, h));
    const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k);
    c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height); if (bmp.close) bmp.close();
    return c;
  }
  async function addFiles(files, fromCamera, replaceIdx) {
    U().busy(T('Reading photos…', 'फ़ोटो पढ़ी जा रही हैं…'));
    let last = -1;
    try {
      for (let k = 0; k < files.length; k++) {
        const img = await loadImage(files[k]);
        const quad = detectQuad(img);
        const p = { id: uid++, img, quad: quad || fullQuad(img), auto: !!quad, rot: 0, filter: 'auto', thumb: null };
        if (replaceIdx != null && SC.pages[replaceIdx]) { SC.pages[replaceIdx] = p; last = replaceIdx; } else { SC.pages.push(p); last = SC.pages.length - 1; }
        U().progress((k + 1) / files.length); await tick();
      }
    } catch (e) { U().err(e); }
    U().done(); renderGrid();
    if (fromCamera && last >= 0) openEditor(last, true);
    else if (files.length) U().toast(`${files.length} ${T(files.length === 1 ? 'page added' : 'pages added', 'पृष्ठ जोड़े गए')}`);
  }
  const fullQuad = c => [[0, 0], [c.width, 0], [c.width, c.height], [0, c.height]];

  /* ---------- edge detection ---------- */
  function detectQuad(src) {
    try {
      const k = 360 / Math.max(src.width, src.height); const w = Math.max(8, Math.round(src.width * k)), h = Math.max(8, Math.round(src.height * k));
      const c = document.createElement('canvas'); c.width = w; c.height = h; const x = c.getContext('2d', { willReadFrequently: true });
      x.filter = 'blur(2px)'; x.drawImage(src, 0, 0, w, h); x.filter = 'none';
      const d = x.getImageData(0, 0, w, h).data; const g = new Uint8Array(w * h); const hist = new Uint32Array(256);
      for (let i = 0; i < w * h; i++) { const v = (d[i * 4] * 0.299 + d[i * 4 + 1] * 0.587 + d[i * 4 + 2] * 0.114) | 0; g[i] = v; hist[v]++; }
      // Otsu threshold
      let sum = 0; for (let t = 0; t < 256; t++) sum += t * hist[t];
      let sB = 0, wB = 0, best = 0, thr = 128; const tot = w * h;
      for (let t = 0; t < 256; t++) { wB += hist[t]; if (!wB) continue; const wF = tot - wB; if (!wF) break; sB += t * hist[t]; const mB = sB / wB, mF = (sum - sB) / wF; const v = wB * wF * (mB - mF) ** 2; if (v > best) { best = v; thr = t; } }
      const tryMask = bright => {
        const m = new Uint8Array(w * h); for (let i = 0; i < w * h; i++) m[i] = bright ? g[i] > thr : g[i] <= thr;
        // largest 4-connected component
        const lab = new Int32Array(w * h); let bestN = 0, bestL = 0, L = 0; const q = new Int32Array(w * h);
        for (let i = 0; i < w * h; i++) {
          if (!m[i] || lab[i]) continue; L++; let qh = 0, qt = 0, n = 0; q[qt++] = i; lab[i] = L;
          while (qh < qt) { const p = q[qh++]; n++; const px = p % w, py = (p / w) | 0;
            if (px > 0 && m[p - 1] && !lab[p - 1]) { lab[p - 1] = L; q[qt++] = p - 1; }
            if (px < w - 1 && m[p + 1] && !lab[p + 1]) { lab[p + 1] = L; q[qt++] = p + 1; }
            if (py > 0 && m[p - w] && !lab[p - w]) { lab[p - w] = L; q[qt++] = p - w; }
            if (py < h - 1 && m[p + w] && !lab[p + w]) { lab[p + w] = L; q[qt++] = p + w; } }
          if (n > bestN) { bestN = n; bestL = L; }
        }
        if (bestN < tot * 0.12 || bestN > tot * 0.97) return null;
        let tl = [0, 0, 1e9], tr = [0, 0, -1e9], br = [0, 0, -1e9], bl = [0, 0, 1e9];
        for (let y = 0; y < h; y++) for (let x2 = 0; x2 < w; x2++) { if (lab[y * w + x2] !== bestL) continue;
          const s1 = x2 + y, s2 = x2 - y; if (s1 < tl[2]) tl = [x2, y, s1]; if (s1 > br[2]) br = [x2, y, s1]; if (s2 > tr[2]) tr = [x2, y, s2]; if (s2 < bl[2]) bl = [x2, y, s2]; }
        const quad = [tl, tr, br, bl].map(p => [p[0] / k, p[1] / k]);
        const area = Math.abs(polyArea(quad)); const full = src.width * src.height;
        if (area < full * 0.15 || area > full * 0.985 || !convex(quad)) return null;
        return { quad, fill: bestN / (area * k * k) };
      };
      const a = tryMask(true), b = tryMask(false);
      const cand = [a, b].filter(Boolean).sort((p, q) => q.fill - p.fill)[0];
      return cand && cand.fill > 0.8 ? cand.quad : null;
    } catch { return null; }
  }
  function polyArea(q) { let a = 0; for (let i = 0; i < 4; i++) { const [x1, y1] = q[i], [x2, y2] = q[(i + 1) % 4]; a += x1 * y2 - x2 * y1; } return a / 2; }
  function convex(q) { let sign = 0; for (let i = 0; i < 4; i++) { const [ax, ay] = q[i], [bx, by] = q[(i + 1) % 4], [cx, cy] = q[(i + 2) % 4]; const z = (bx - ax) * (cy - by) - (by - ay) * (cx - bx); if (!z) continue; if (!sign) sign = Math.sign(z); else if (Math.sign(z) !== sign) return false; } return true; }

  /* ---------- perspective warp ---------- */
  function homography(src, dst) { // maps dst -> src
    const A = [], B = [];
    for (let i = 0; i < 4; i++) { const [x, y] = dst[i], [u, v] = src[i]; A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); B.push(u); A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); B.push(v); }
    for (let c = 0; c < 8; c++) { let p = c; for (let r = c + 1; r < 8; r++) if (Math.abs(A[r][c]) > Math.abs(A[p][c])) p = r; [A[c], A[p]] = [A[p], A[c]]; [B[c], B[p]] = [B[p], B[c]];
      for (let r = 0; r < 8; r++) { if (r === c) continue; const f = A[r][c] / A[c][c]; for (let k = c; k < 8; k++) A[r][k] -= f * A[c][k]; B[r] -= f * B[c]; } }
    return B.map((b, i) => b / A[i][i]);
  }
  function warp(img, quad, maxDim) {
    const dist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);
    let W = Math.max(dist(quad[0], quad[1]), dist(quad[3], quad[2])), H = Math.max(dist(quad[0], quad[3]), dist(quad[1], quad[2]));
    const k = Math.min(1, maxDim / Math.max(W, H)); W = Math.max(8, Math.round(W * k)); H = Math.max(8, Math.round(H * k));
    const isFull = quad.every((p, i) => Math.abs(p[0] - fullQuad(img)[i][0]) < 1 && Math.abs(p[1] - fullQuad(img)[i][1]) < 1);
    const out = document.createElement('canvas'); out.width = W; out.height = H;
    if (isFull) { out.getContext('2d').drawImage(img, 0, 0, W, H); return out; }
    // sample from a source copy no bigger than needed
    const sk = Math.min(1, (Math.max(W, H) * 1.15) / Math.max(img.width, img.height));
    const sw = Math.round(img.width * sk), sh = Math.round(img.height * sk);
    const sc = document.createElement('canvas'); sc.width = sw; sc.height = sh; const sx = sc.getContext('2d', { willReadFrequently: true }); sx.drawImage(img, 0, 0, sw, sh);
    const sd = sx.getImageData(0, 0, sw, sh).data;
    const Hm = homography(quad.map(p => [p[0] * sk, p[1] * sk]), [[0, 0], [W, 0], [W, H], [0, H]]);
    const ox = out.getContext('2d'); const od = ox.createImageData(W, H); const o = od.data;
    const [a, b, c, d, e, f, g, h] = Hm;
    for (let y = 0; y < H; y++) {
      for (let x = 0; x < W; x++) {
        const z = g * x + h * y + 1; let u = (a * x + b * y + c) / z, v = (d * x + e * y + f) / z;
        u = clamp(u, 0, sw - 1.001); v = clamp(v, 0, sh - 1.001);
        const x0 = u | 0, y0 = v | 0, fx = u - x0, fy = v - y0; const i0 = (y0 * sw + x0) * 4, i1 = i0 + 4, i2 = i0 + sw * 4, i3 = i2 + 4; const oi = (y * W + x) * 4;
        for (let ch = 0; ch < 3; ch++) o[oi + ch] = (sd[i0 + ch] * (1 - fx) + sd[i1 + ch] * fx) * (1 - fy) + (sd[i2 + ch] * (1 - fx) + sd[i3 + ch] * fx) * fy;
        o[oi + 3] = 255;
      }
    }
    ox.putImageData(od, 0, 0);
    return out;
  }
  function rotate(c, deg) {
    deg = ((deg % 360) + 360) % 360; if (!deg) return c;
    const o = document.createElement('canvas'); const sw = deg % 180 !== 0; o.width = sw ? c.height : c.width; o.height = sw ? c.width : c.height;
    const x = o.getContext('2d'); x.translate(o.width / 2, o.height / 2); x.rotate(deg * Math.PI / 180); x.drawImage(c, -c.width / 2, -c.height / 2); return o;
  }

  /* ---------- filters ---------- */
  function chooseAuto(c) {
    const k = 80 / Math.max(c.width, c.height); const t = document.createElement('canvas'); t.width = Math.max(2, Math.round(c.width * k)); t.height = Math.max(2, Math.round(c.height * k));
    const x = t.getContext('2d', { willReadFrequently: true }); x.drawImage(c, 0, 0, t.width, t.height); const d = x.getImageData(0, 0, t.width, t.height).data;
    let col = 0; for (let i = 0; i < d.length; i += 4) col += Math.abs(d[i] - d[i + 1]) + Math.abs(d[i + 1] - d[i + 2]);
    return col / (d.length / 4) > 38 ? 'magic' : 'doc';
  }
  function applyFilter(c, mode) {
    if (mode === 'none') return c;
    if (mode === 'auto') mode = chooseAuto(c);
    const w = c.width, h = c.height; const ctx = c.getContext('2d', { willReadFrequently: true });
    const im = ctx.getImageData(0, 0, w, h), a = im.data;
    let bg = null;
    if (mode === 'doc' || mode === 'bw' || mode === 'magic') {
      const sw = Math.max(1, Math.round(w / 28)), sh = Math.max(1, Math.round(h / 28));
      const s = document.createElement('canvas'); s.width = sw; s.height = sh; const sx = s.getContext('2d'); sx.filter = 'blur(1px)'; sx.drawImage(c, 0, 0, sw, sh);
      // background = brightest neighbourhood (dilate) so text strokes don't darken the estimate
      const sd = sx.getImageData(0, 0, sw, sh); const dd = sd.data; const cp = new Uint8ClampedArray(dd);
      for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) for (let ch = 0; ch < 3; ch++) { let m = 0; for (let yy = Math.max(0, y - 1); yy <= Math.min(sh - 1, y + 1); yy++) for (let xx = Math.max(0, x - 1); xx <= Math.min(sw - 1, x + 1); xx++) m = Math.max(m, cp[(yy * sw + xx) * 4 + ch]); dd[(y * sw + x) * 4 + ch] = m; }
      sx.putImageData(sd, 0, 0);
      const b = document.createElement('canvas'); b.width = w; b.height = h; const bx = b.getContext('2d', { willReadFrequently: true }); bx.imageSmoothingQuality = 'high'; bx.drawImage(s, 0, 0, w, h);
      bg = bx.getImageData(0, 0, w, h).data;
    }
    if (mode === 'doc' || mode === 'bw' || mode === 'magic') {
      for (let i = 0; i < a.length; i += 4) {
        for (let ch = 0; ch < 3; ch++) { const v = a[i + ch] / Math.max(50, bg[i + ch]) * 255; a[i + ch] = clamp((v - 28) * 1.22, 0, 255); }
        if (mode === 'magic') { const g = (a[i] + a[i + 1] + a[i + 2]) / 3; for (let ch = 0; ch < 3; ch++) a[i + ch] = clamp(g + (a[i + ch] - g) * 1.35, 0, 255); }
        else if (mode === 'bw') { const g = a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114; const v = g > 175 ? 255 : g < 115 ? 0 : (g - 115) * 4.25; a[i] = a[i + 1] = a[i + 2] = v; }
        else { const g = a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114; if (Math.max(a[i], a[i + 1], a[i + 2]) - Math.min(a[i], a[i + 1], a[i + 2]) < 40) a[i] = a[i + 1] = a[i + 2] = g; }
      }
    } else {
      // auto levels (1% / 99%)
      const hist = new Uint32Array(256); for (let i = 0; i < a.length; i += 4) hist[(a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114) | 0]++;
      const n = a.length / 4; let lo = 0, hi = 255, acc = 0; for (let t = 0; t < 256; t++) { acc += hist[t]; if (acc > n * 0.01) { lo = t; break; } } acc = 0; for (let t = 255; t >= 0; t--) { acc += hist[t]; if (acc > n * 0.01) { hi = t; break; } }
      const sc = 255 / Math.max(20, hi - lo), gam = mode === 'bright' ? 0.8 : 1;
      for (let i = 0; i < a.length; i += 4) {
        for (let ch = 0; ch < 3; ch++) a[i + ch] = 255 * Math.pow(clamp((a[i + ch] - lo) * sc, 0, 255) / 255, gam);
        if (mode === 'gray') { const g = a[i] * .299 + a[i + 1] * .587 + a[i + 2] * .114; a[i] = a[i + 1] = a[i + 2] = g; }
      }
    }
    ctx.putImageData(im, 0, 0); return c;
  }
  function processPage(p, maxDim) { return applyFilter(rotate(warp(p.img, p.quad, maxDim), p.rot), p.filter); }

  /* ---------- page editor ---------- */
  function openEditor(k, afterCapture) {
    if (k < 0 || !SC.pages[k]) return;
    SC.cur = k; SC.mode = afterCapture ? 'crop' : 'preview';
    $('#scEdit').hidden = false; $('#seNext').hidden = !afterCapture;
    drawEditor();
    if (afterCapture && !SC.pages[k].auto) U().toast(T('Edges not found — drag the corners to the page edges', 'किनारे नहीं मिले — कोनों को पृष्ठ के किनारों तक खींचें'), 3500);
  }
  function closeEditor() { $('#scEdit').hidden = true; SC.cur = -1; renderGrid(); }
  function drawEditor() {
    const p = SC.pages[SC.cur]; if (!p) return;
    $('#seInfo').textContent = `${T('Page', 'पृष्ठ')} ${SC.cur + 1} / ${SC.pages.length}`;
    $$('#seMode button').forEach(b => b.classList.toggle('on', b.dataset.m === SC.mode));
    $$('#seFil [data-f]').forEach(b => b.classList.toggle('on', b.dataset.f === p.filter));
    const stage = $('#seStage'), can = $('#seCan'), svg = $('#seSvg');
    const SW = stage.clientWidth || 360, SH = stage.clientHeight || 480;
    const src = SC.mode === 'crop' ? p.img : processPage(p, 1400);
    const k = Math.min((SW - 24) / src.width, (SH - 24) / src.height);
    const dw = Math.round(src.width * k), dh = Math.round(src.height * k), ox = Math.round((SW - dw) / 2), oy = Math.round((SH - dh) / 2);
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    can.width = dw * dpr; can.height = dh * dpr; Object.assign(can.style, { width: dw + 'px', height: dh + 'px', left: ox + 'px', top: oy + 'px' });
    can.getContext('2d').drawImage(src, 0, 0, can.width, can.height);
    SC.map = { k, ox, oy };
    svg.setAttribute('width', SW); svg.setAttribute('height', SH);
    if (SC.mode === 'crop') drawQuad(); else svg.innerHTML = '';
  }
  function drawQuad() {
    const p = SC.pages[SC.cur], m = SC.map, svg = $('#seSvg');
    const pts = p.quad.map(([x, y]) => [m.ox + x * m.k, m.oy + y * m.k]);
    svg.innerHTML = `<polygon points="${pts.map(q => q.join(',')).join(' ')}" fill="rgba(200,55,30,.12)" stroke="#c8371e" stroke-width="2.5"/>` +
      pts.map((q, i) => `<g data-h="${i}"><circle cx="${q[0]}" cy="${q[1]}" r="24" fill="transparent"/><circle cx="${q[0]}" cy="${q[1]}" r="11" fill="#fff" stroke="#c8371e" stroke-width="3"/></g>`).join('');
  }
  function editAction(a) {
    const k = SC.cur, p = SC.pages[k]; if (!p) return;
    if (a === 'auto') { const q = detectQuad(p.img); if (q) { p.quad = q; p.auto = true; U().toast(T('Edges found', 'किनारे मिल गए')); } else U().toast(T('Could not find the page edges — drag the corners', 'किनारे नहीं मिले — कोने खींचें')); SC.mode = 'crop'; }
    else if (a === 'full') { p.quad = fullQuad(p.img); SC.mode = 'crop'; }
    else if (a === 'rl') p.rot = (p.rot + 270) % 360;
    else if (a === 'rr') p.rot = (p.rot + 90) % 360;
    else if (a === 'prev' && k > 0) { [SC.pages[k - 1], SC.pages[k]] = [SC.pages[k], SC.pages[k - 1]]; SC.cur = k - 1; }
    else if (a === 'next' && k < SC.pages.length - 1) { [SC.pages[k + 1], SC.pages[k]] = [SC.pages[k], SC.pages[k + 1]]; SC.cur = k + 1; }
    else if (a === 'retake') { closeEditor(); capture(k); return; }
    else if (a === 'del') { SC.pages.splice(k, 1); closeEditor(); return; }
    p.thumb = null; drawEditor();
  }
  function filterAllSheet() {
    U().openSheet(T('Filter for all pages', 'सभी पृष्ठों के लिए फ़िल्टर'), `<div class="stamps">${FILTERS.map(([k, l]) => `<button class="chip" data-fa="${k}">${l}</button>`).join('')}</div><p class="hint">${T('Auto picks “Document” for printed pages and “Magic colour” for coloured ones.', 'स्वतः: छपे पृष्ठों के लिए “दस्तावेज़” और रंगीन के लिए “मैजिक रंग” चुनता है।')}</p>`, [{ label: T('Close', 'बंद करें') }]);
    $('#sheet .stamps').onclick = e => { const b = e.target.closest('[data-fa]'); if (!b) return; SC.pages.forEach(p => { p.filter = b.dataset.fa; p.thumb = null; }); U().closeSheet(); renderGrid(); };
  }

  /* ---------- output ---------- */
  function stamp() { const d = new Date(), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}_${z(d.getHours())}${z(d.getMinutes())}`; }
  function makeSheet() {
    if (!SC.pages.length) return;
    const sh = U().openSheet(T('Save or share the scan', 'स्कैन सहेजें या शेयर करें'), `<label class="fld">${T('File name', 'फ़ाइल का नाम')}<input id="smName" value="Scan_${stamp()}"></label>
      <div class="seg" id="smOut"><button data-v="pdf" class="on">PDF</button><button data-v="jpg">${T('Images (JPG)', 'चित्र (JPG)')}</button></div>
      <div class="row"><label class="fld">${T('Page size', 'पृष्ठ आकार')}<select id="smSize"><option value="a4">A4</option><option value="letter">Letter</option><option value="legal">Legal</option><option value="fit">${T('Same as photo', 'फ़ोटो जितना')}</option></select></label>
      <label class="fld">${T('Quality / file size', 'गुणवत्ता / फ़ाइल आकार')}<select id="smQ"><option value="high">${T('High · 300 dpi', 'उच्च · 300 dpi')}</option><option value="mid" selected>${T('Balanced · 200 dpi', 'संतुलित · 200 dpi')}</option><option value="low">${T('Small · 150 dpi (WhatsApp/email)', 'छोटा · 150 dpi (WhatsApp/ईमेल)')}</option></select></label></div>
      <label class="chk"><input type="checkbox" id="smId"> ${T('ID card layout — 2 photos (front and back) on one page', 'पहचान-पत्र लेआउट — एक पृष्ठ पर 2 फ़ोटो (आगे और पीछे)')}</label>
      <label class="chk"><input type="checkbox" id="smPw"> ${T('Protect PDF with a password', 'PDF को पासवर्ड से सुरक्षित करें')}</label>
      <label class="fld" id="smPwBox" hidden>${T('Password', 'पासवर्ड')}<input id="smPwIn" type="password" autocomplete="new-password"></label>
      <p class="hint">${SC.pages.length} ${T('pages. Photos are straightened, cleaned and resized automatically.', 'पृष्ठ। फ़ोटो अपने-आप सीधी, साफ़ और सही आकार की की जाती हैं।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Create', 'बनाएँ'), primary: true, on: async () => {
        const name = ($('#smName').value.trim() || 'Scan_' + stamp()).replace(/[\\/:*?"<>|]+/g, '_');
        const out = $('#smOut .on').dataset.v, size = $('#smSize').value, q = $('#smQ').value, id = $('#smId').checked;
        const pw = $('#smPw').checked ? $('#smPwIn').value : '';
        if ($('#smPw').checked && !pw) { U().toast(T('Enter a password', 'पासवर्ड डालें')); return false; }
        U().closeSheet();
        try { await createOutput({ name, out, size, q, id, pw }); } catch (e) { U().err(e); }
        return false;
      } }]);
    $('#smOut', sh).onclick = e => { const b = e.target.closest('[data-v]'); if (!b) return; $$('#smOut button', sh).forEach(x => x.classList.toggle('on', x === b)); const pdf = b.dataset.v === 'pdf'; ['#smSize', '#smId', '#smPw'].forEach(s => $(s, sh).closest('label').style.display = pdf ? '' : 'none'); $('#smPwBox', sh).hidden = !pdf || !$('#smPw', sh).checked; };
    $('#smPw', sh).onchange = e => $('#smPwBox', sh).hidden = !e.target.checked;
  }
  async function createOutput(o) {
    const DIM = { high: 3508, mid: 2339, low: 1754 }[o.q], QUAL = { high: 0.88, mid: 0.8, low: 0.68 }[o.q];
    U().busy(T('Processing pages…', 'पृष्ठ तैयार हो रहे हैं…'));
    const imgs = [];
    for (let k = 0; k < SC.pages.length; k++) {
      await tick();
      const c = processPage(SC.pages[k], DIM);
      const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', QUAL));
      imgs.push({ blob, w: c.width, h: c.height }); c.width = c.height = 0;
      U().progress((k + 1) / SC.pages.length);
    }
    if (o.out === 'jpg') {
      U().done();
      window.DZ.deliver(imgs.map((im, k) => ({ name: `${o.name}${imgs.length > 1 ? '_' + (k + 1) : ''}.jpg`, blob: im.blob })), { zipName: o.name });
      return;
    }
    const { PDFDocument } = PDFLib; const doc = await PDFDocument.create();
    const SZ = { a4: [595.28, 841.89], letter: [612, 792], legal: [612, 1008] };
    const dpi = { high: 300, mid: 200, low: 150 }[o.q];
    if (o.id) {
      const cardW = 85.6 / 25.4 * 72 * 1.25; // a little larger than real size for legibility
      for (let k = 0; k < imgs.length; k += 2) {
        const page = doc.addPage(SZ.a4);
        for (let j = 0; j < 2 && imgs[k + j]; j++) {
          const im = imgs[k + j]; const emb = await doc.embedJpg(new Uint8Array(await im.blob.arrayBuffer()));
          let w = cardW, h = w * im.h / im.w; if (h > 330) { h = 330; w = h * im.w / im.h; }
          const cy = j === 0 ? 841.89 * 0.72 : 841.89 * 0.3;
          page.drawImage(emb, { x: (595.28 - w) / 2, y: cy - h / 2, width: w, height: h });
        }
      }
    } else {
      for (const im of imgs) {
        const emb = await doc.embedJpg(new Uint8Array(await im.blob.arrayBuffer()));
        let pw, ph;
        if (o.size === 'fit') { pw = im.w * 72 / dpi; ph = im.h * 72 / dpi; }
        else { [pw, ph] = SZ[o.size]; if (im.w > im.h) [pw, ph] = [ph, pw]; }
        const f = Math.min(pw / im.w, ph / im.h); const w = im.w * f, h = im.h * f;
        doc.addPage([pw, ph]).drawImage(emb, { x: (pw - w) / 2, y: (ph - h) / 2, width: w, height: h });
      }
    }
    doc.setTitle(o.name); doc.setProducer('PDF Editor scanner');
    if (o.pw) doc.encrypt({ userPassword: o.pw, ownerPassword: o.pw + '#' + Math.random().toString(36).slice(2), permissions: { printing: 'highResolution', copying: true, modifying: false, annotating: true, fillingForms: true, contentAccessibility: true, documentAssembly: false } });
    const bytes = await doc.save({ useObjectStreams: true });
    U().done();
    window.DZ.deliver([{ name: o.name + '.pdf', blob: new Blob([bytes], { type: 'application/pdf' }) }], { openPdf: !o.pw });
  }
  async function ocrPages() {
    if (!SC.pages.length) return;
    const src = SC.pages.map((p, k) => ({ label: `${T('Page', 'पृष्ठ')} ${k + 1}`, canvas: async () => processPage(p, 2400) }));
    U().openSheet(T('Read text from the scan (OCR)', 'स्कैन से पाठ पढ़ें (OCR)'), `<label class="fld">${T('Language', 'भाषा')}<select id="soL"><option value="hin+eng">हिंदी + English</option><option value="hin">${T('Hindi only', 'केवल हिंदी')}</option><option value="eng">${T('English only', 'केवल English')}</option></select></label><p class="hint">${T('Runs on your device; each page takes 10–40 seconds on a phone.', 'आपके डिवाइस पर चलता है; फ़ोन पर हर पृष्ठ में 10–40 सेकंड लगते हैं।')}</p>`,
      [{ label: T('Cancel', 'रद्द करें') }, { label: T('Read text', 'पाठ पढ़ें'), primary: true, on: async () => {
        const langs = $('#soL').value.split('+'); U().closeSheet();
        try { const text = await window.DZ.ocrRun(src, langs); window.DZ.showOcr(text, 'Scan_' + stamp()); } catch (e) { U().err(e); }
        return false;
      } }]);
  }

  window.Scanner = { open, addFiles: (f) => { open(); return addFiles(f, false); } };
})();
