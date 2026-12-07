/* Office documents: open .docx .doc .odt .rtf .txt | .xlsx .xls .xlsm .xlsb .ods .csv | .pptx .ppt .odp, view, edit, convert to PDF */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = s => [...document.querySelectorAll(s)];
  const O = { name: '', ext: '', kind: '', buf: null, wb: null, sheet: 0, editing: false, kmode: 'auto', kcount: 0, text: '' };
  const T = (a, b) => (window.T ? window.T(a, b) : a);
  const convText = (t, mode) => mode === 'all' ? Kruti.toUnicode(t) : mode === 'auto' ? t.split('\n').map(l => Kruti.looksKruti(l) ? Kruti.toUnicode(l) : l).join('\n') : t;
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const u8 = c => c instanceof Uint8Array ? c : Uint8Array.from(c || []);
  const kid = (el, n) => el ? [...el.children].find(c => c.nodeName === n) || null : null;
  const kids = (el, n) => el ? [...el.children].filter(c => c.nodeName === n) : [];
  const deep = (el, n) => el ? el.getElementsByTagName(n)[0] || null : null;
  const xmlDoc = s => new DOMParser().parseFromString(s, 'application/xml');

  const KIND = {
    docx: 'docx', dotx: 'docx', docm: 'docx', doc: 'doc', dot: 'doc', odt: 'odt', rtf: 'rtf', txt: 'txt',
    xlsx: 'sheet', xls: 'sheet', xlsm: 'sheet', xlsb: 'sheet', ods: 'sheet', csv: 'sheet',
    pptx: 'pptx', ppsx: 'pptx', potx: 'pptx', ppt: 'ppt', pps: 'ppt', odp: 'odp'
  };

  async function open(file) {
    const U = window.U;
    O.name = file.name; O.ext = (file.name.split('.').pop() || '').toLowerCase();
    O.kind = KIND[O.ext]; O.buf = await file.arrayBuffer(); O.editing = false; O.kmode = 'auto'; O.kcount = 0; O.sheet = 0; O.wb = null;
    if (!O.kind) throw new Error('This file type is not supported');
    U.show('office');
    $('#oName').textContent = O.name;
    $('#oEdit').hidden = !['docx', 'doc', 'odt', 'rtf', 'txt', 'sheet'].includes(O.kind);
    $('#oSaveSrc').hidden = true;
    $('#oEdit').classList.remove('primary');
    U.busy(T('Opening ', 'खुल रहा है: ') + O.name + '…');
    try { await render(); } finally { U.done(); }
  }

  async function render() {
    const U = window.U, view = $('#docView');
    $('#oTabs').hidden = true;
    view.innerHTML = '';
    let info = ''; O.kcount = 0;
    const kNote = n => n ? ' · ' + T(`Krutidev shown as Hindi (${n})`, `कृतिदेव हिंदी में दिखाया गया (${n})`) : '';
    if (O.kind === 'docx') {
      await U.need('mammoth', 'jszip');
      const r = await krutiDocx(O.buf, O.kmode);
      O.converted = r; O.kcount = r.count;
      const res = await mammoth.convertToHtml({ arrayBuffer: r.buf.slice(0) }, {
        convertImage: mammoth.images.imgElement(img => img.read('base64').then(d => ({ src: 'data:' + img.contentType + ';base64,' + d })))
      });
      view.innerHTML = '<div class="docpage">' + res.value + '</div>';
      info = T('Word document', 'Word दस्तावेज़') + kNote(r.count);
    } else if (['doc', 'odt', 'rtf', 'txt'].includes(O.kind)) {
      let text = '';
      if (O.kind === 'doc') { await U.need('xlsx'); text = docText(new Uint8Array(O.buf)); info = T('Word 97-2003 · text and paragraphs', 'Word 97-2003 · पाठ और अनुच्छेद'); }
      else if (O.kind === 'odt') { await U.need('jszip'); text = await odfText(O.buf); info = 'OpenDocument'; }
      else if (O.kind === 'rtf') { text = rtfText(new TextDecoder('latin1').decode(O.buf)); info = 'RTF'; }
      else { text = new TextDecoder().decode(O.buf); info = T('Plain text', 'सादा पाठ'); }
      const conv = convText(text, O.kmode); O.kcount = conv === text ? 0 : conv.split('\n').filter((l, k) => l !== text.split('\n')[k]).length;
      O.text = conv;
      view.innerHTML = '<div class="docpage">' + conv.split(/\n/).map(p => p.trim() ? '<p>' + esc(p).replace(/\t/g, ' &nbsp; ') + '</p>' : '<p>&nbsp;</p>').join('') + '</div>';
      info += kNote(O.kcount);
    } else if (O.kind === 'sheet') {
      await U.need('xlsx');
      if (!O.wb) { O.wb = XLSX.read(O.buf, { type: 'array', cellDates: true, dense: false }); if (O.kmode !== 'off') O.kcount = krutiCells(O.wb, null, 'auto'); }
      renderSheet();
      info = O.wb.SheetNames.length + ' ' + T(O.wb.SheetNames.length > 1 ? 'sheets' : 'sheet', 'शीट') + kNote(O.kcount);
    } else if (O.kind === 'pptx') {
      await U.need('jszip');
      const n = await renderPptx(O.buf, view, O.kmode);
      info = n + ' ' + T(n === 1 ? 'slide' : 'slides', 'स्लाइड') + kNote(O.kcount);
      fitSlides();
    } else if (O.kind === 'ppt' || O.kind === 'odp') {
      let slides;
      if (O.kind === 'ppt') { await U.need('xlsx'); slides = pptText(new Uint8Array(O.buf)); info = T('PowerPoint 97-2003 · text of each slide', 'PowerPoint 97-2003 · हर स्लाइड का पाठ'); }
      else { await U.need('jszip'); slides = await odpText(O.buf); info = 'OpenDocument'; }
      slides = slides.map(s => s.map(t => { const c = convText(t, O.kmode); if (c !== t) O.kcount++; return c; }));
      info += kNote(O.kcount);
      view.innerHTML = slides.map((s, i) => `<div class="slidebox"><div class="slide" style="width:960px;height:540px;padding:40px 56px"><p style="color:#888;font-size:14px;margin:0 0 10px">${T('Slide', 'स्लाइड')} ${i + 1}</p>${s.map((t, k) => `<p style="margin:0 0 12px;font-size:${k ? 24 : 36}px;font-weight:${k ? 400 : 700};font-family:'Noto Sans Devanagari',sans-serif">${esc(t)}</p>`).join('')}</div></div>`).join('') || '<div class="docpage"><p>' + T('No slide text found in this file.','इस फ़ाइल में स्लाइड पाठ नहीं मिला।') + '</p></div>';
      fitSlides();
    }
    $('#oInfo').textContent = info;
    $('#oKruti').classList.toggle('primary', O.kcount > 0 || O.kmode === 'all');
    $('#oSaveSrc').hidden = !(O.kcount > 0 || O.editing);
    $('#oSaveSrcLbl').textContent = O.kind === 'sheet' ? T('Save', 'सहेजें') + ' .' + (O.ext === 'csv' ? 'csv' : O.ext === 'ods' ? 'ods' : 'xlsx') : O.kind === 'docx' ? T('Hindi .docx', 'हिंदी .docx') : T('Hindi text', 'हिंदी पाठ');
  }

  // convert Krutidev string cells; mode 'auto' = cells that look like Krutidev, 'cols' = given columns
  function krutiCells(wb, cols, mode, names) {
    let n = 0;
    for (const nm of names || wb.SheetNames) {
      const ws = wb.Sheets[nm]; if (!ws) continue;
      for (const ref in ws) {
        if (ref[0] === '!') continue; const cell = ws[ref]; if (cell.t !== 's' || typeof cell.v !== 'string') continue;
        const col = ref.replace(/\d+$/, '');
        const go = mode === 'cols' ? (!cols.length || cols.includes(col)) && !/[ऀ-ॿ]/.test(cell.v) : Kruti.looksKruti(cell.v);
        if (go) { cell.v = Kruti.toUnicode(cell.v); delete cell.h; delete cell.w; delete cell.r; n++; }
      }
    }
    return n;
  }

  function renderSheet() {
    const tabs = $('#oTabs'), view = $('#docView'), wb = O.wb;
    if (wb.SheetNames.length > 1) {
      tabs.hidden = false;
      tabs.innerHTML = wb.SheetNames.map((n, i) => `<button class="chip${i === O.sheet ? ' on' : ''}" data-i="${i}">${esc(n)}</button>`).join('');
      tabs.onclick = e => { const b = e.target.closest('[data-i]'); if (!b) return; collectSheet(); O.sheet = +b.dataset.i; renderSheet(); };
    }
    const ws = wb.Sheets[wb.SheetNames[O.sheet]];
    const html = ws && ws['!ref'] ? XLSX.utils.sheet_to_html(ws, { header: '', footer: '', editable: O.editing }) : '<table><tr><td>(empty sheet)</td></tr></table>';
    view.innerHTML = '<div class="xlwrap">' + html + '</div>';
  }

  function collectSheet() {
    if (O.kind !== 'sheet' || !O.editing) return;
    const t = $('#docView table'); if (!t) return;
    const name = O.wb.SheetNames[O.sheet];
    O.wb.Sheets[name] = XLSX.utils.table_to_sheet(t, { raw: false });
  }

  function fitSlides() {
    const w = Math.min($('#oView').clientWidth - 16, 960);
    document.querySelectorAll('#docView .slidebox').forEach(b => {
      const s = b.firstElementChild, W = parseFloat(s.style.width), H = parseFloat(s.style.height), k = w / W;
      s.style.transform = `scale(${k})`; b.style.width = W * k + 'px'; b.style.height = H * k + 'px';
    });
  }
  window.addEventListener('resize', () => { if (!$('#office').hidden) fitSlides(); });

  /* ---------- Krutidev inside .docx ---------- */
  // mode: 'auto' (Kruti fonts + text that looks like Krutidev), 'all' (all non-Hindi text), 'off', 'toKruti' (Unicode Hindi -> Krutidev)
  async function krutiDocx(buf, mode) {
    if (mode === true) mode = 'auto'; if (mode === false) mode = 'off';
    const zip = await JSZip.loadAsync(buf);
    const styles = zip.file('word/styles.xml') ? xmlDoc(await zip.file('word/styles.xml').async('string')) : null;
    const styleFont = {}; let defFont = '';
    if (styles) {
      const dd = deep(styles, 'w:docDefaults'); const f = dd && deep(dd, 'w:rFonts');
      if (f) defFont = f.getAttribute('w:ascii') || f.getAttribute('w:hAnsi') || '';
      for (const st of styles.getElementsByTagName('w:style')) {
        const rf = deep(st, 'w:rFonts'); const based = deep(st, 'w:basedOn');
        styleFont[st.getAttribute('w:styleId')] = { f: rf ? (rf.getAttribute('w:ascii') || rf.getAttribute('w:hAnsi') || '') : '', b: based ? based.getAttribute('w:val') : '' };
      }
    }
    const sf = id => { let n = 0; while (id && styleFont[id] && n++ < 10) { if (styleFont[id].f) return styleFont[id].f; id = styleFont[id].b; } return ''; };
    const DEV = /[ऀ-ॿ]/;
    let found = 0, count = 0;
    const parts = Object.keys(zip.files).filter(p => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(p));
    for (const p of parts) {
      const d = xmlDoc(await zip.file(p).async('string'));
      let changed = false;
      const setFont = (r, rPr, rf, name) => { let f2 = rf; if (!f2) { let pr = rPr; if (!pr) { pr = d.createElementNS(r.namespaceURI, 'w:rPr'); r.insertBefore(pr, r.firstChild); } f2 = d.createElementNS(r.namespaceURI, 'w:rFonts'); pr.insertBefore(f2, pr.firstChild); } ['w:ascii', 'w:hAnsi', 'w:cs'].forEach(a => f2.setAttribute(a, name)); };
      for (const para of [...d.getElementsByTagName('w:p')]) {
        const ps = deep(kid(para, 'w:pPr'), 'w:pStyle'); const pFont = sf(ps && ps.getAttribute('w:val')) || defFont;
        const runs = kids(para, 'w:r').concat(kids(para, 'w:hyperlink').flatMap(h => kids(h, 'w:r')));
        const ptext = runs.map(r => kids(r, 'w:t').map(t => t.textContent).join('')).join('');
        const pAuto = mode === 'auto' && Kruti.looksKruti(ptext);
        let prev = null;
        for (const r of runs) {
          const rPr = kid(r, 'w:rPr'); const rf = rPr && kid(rPr, 'w:rFonts'); const rs = rPr && kid(rPr, 'w:rStyle');
          const font = (rf && (rf.getAttribute('w:ascii') || rf.getAttribute('w:hAnsi'))) || sf(rs && rs.getAttribute('w:val')) || pFont;
          const ts = kids(r, 'w:t'); if (!ts.length) { prev = null; continue; }
          const txt = ts.map(t => t.textContent).join('');
          if (mode === 'toKruti') {
            if (DEV.test(txt)) { ts.forEach((t, k) => { t.textContent = k ? '' : Kruti.fromUnicode(txt); }); ts[0].setAttribute('xml:space', 'preserve'); setFont(r, rPr, rf, 'Kruti Dev 010'); count++; changed = true; }
            continue;
          }
          const fontK = Kruti.isKrutiFont(font); if (fontK) found++;
          const conv = mode !== 'off' && !DEV.test(txt) && txt.trim() && (fontK || mode === 'all' || (pAuto && (txt.replace(/\s/g, '').length < 6 || Kruti.looksKruti(txt))));
          if (!conv) { prev = null; continue; }
          if (prev && !/\s$/.test(prev.raw)) { prev.raw += txt; prev.t.textContent = Kruti.toUnicode(prev.raw); ts.forEach(t => t.textContent = ''); }
          else { ts.forEach((t, k) => { t.textContent = k ? '' : Kruti.toUnicode(txt); }); prev = { t: ts[0], raw: txt }; ts[0].setAttribute('xml:space', 'preserve'); }
          setFont(r, rPr, rf, 'Mangal');
          count++; changed = true;
        }
      }
      if (changed) zip.file(p, new XMLSerializer().serializeToString(d));
    }
    const out = count ? await zip.generateAsync({ type: 'arraybuffer' }) : buf;
    return { buf: out, found, count };
  }

  /* ---------- legacy .doc (Word 97-2003) text via piece table ---------- */
  function docText(bytes) {
    const cfb = XLSX.CFB.read(bytes, { type: 'array' });
    const wdE = XLSX.CFB.find(cfb, 'WordDocument'); if (!wdE) throw new Error('Not a Word 97-2003 document');
    const wd = u8(wdE.content); const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
    const flags = dv.getUint16(0x0A, true);
    const tE = XLSX.CFB.find(cfb, (flags & 0x0200) ? '1Table' : '0Table'); if (!tE) throw new Error('Word table stream missing');
    const tb = u8(tE.content); const tv = new DataView(tb.buffer, tb.byteOffset, tb.byteLength);
    const fcClx = dv.getUint32(0x1A2, true);
    let p = fcClx;
    while (tb[p] === 1) p += 3 + tv.getUint16(p + 1, true);
    if (tb[p] !== 2) throw new Error('Unsupported Word file layout');
    const lcb = tv.getUint32(p + 1, true); p += 5;
    const n = (lcb - 4) / 12; let out = '';
    for (let k = 0; k < n; k++) {
      const cs = tv.getUint32(p + k * 4, true), ce = tv.getUint32(p + (k + 1) * 4, true);
      const pcd = p + (n + 1) * 4 + k * 8; const fcRaw = tv.getUint32(pcd + 2, true);
      const comp = (fcRaw & 0x40000000) !== 0; let fc = fcRaw & 0x3FFFFFFF; const len = ce - cs;
      if (comp) { fc /= 2; out += new TextDecoder('windows-1252').decode(wd.subarray(fc, fc + len)); }
      else out += new TextDecoder('utf-16le').decode(wd.subarray(fc, fc + len * 2));
    }
    return out.replace(/\x13[^\x14\x15]*\x14?([^\x15]*)\x15/g, '$1').replace(/\r\x07/g, '\n').replace(/\x07/g, '\t').replace(/[\r\x0b\x0c]/g, '\n').replace(/[\x00-\x08\x0e-\x1f]/g, '');
  }

  /* ---------- legacy .ppt text ---------- */
  function pptText(bytes) {
    const cfb = XLSX.CFB.read(bytes, { type: 'array' });
    const e = XLSX.CFB.find(cfb, 'PowerPoint Document'); if (!e) throw new Error('Not a PowerPoint 97-2003 file');
    const s = u8(e.content); const v = new DataView(s.buffer, s.byteOffset, s.byteLength);
    const slides = []; let cur = null;
    const walk = (a, b, depth) => {
      let q = a;
      while (q + 8 <= b && depth < 12) {
        const vi = v.getUint16(q, true), type = v.getUint16(q + 2, true), len = v.getUint32(q + 4, true), body = q + 8;
        if (body + len > b) break;
        if (type === 0x03F3 || type === 0x03EE) { cur = []; slides.push(cur); }
        if ((vi & 0xF) === 0xF) { if (type !== 0x03F0 && type !== 0x0F9F) walk(body, body + len, depth + 1); }
        else if (type === 0x0FA0 || type === 0x0FA8) {
          const t = type === 0x0FA0 ? new TextDecoder('utf-16le').decode(s.subarray(body, body + len)) : new TextDecoder('windows-1252').decode(s.subarray(body, body + len));
          if (t.trim()) { if (!cur) { cur = []; slides.push(cur); } cur.push(t.replace(/\r/g, '\n').trim()); }
        }
        q = body + len;
      }
    };
    walk(0, s.length, 0);
    const seen = new Set();
    return slides.filter(x => x.length).filter(x => { const k = x.join('|'); if (seen.has(k)) return false; seen.add(k); return true; });
  }

  /* ---------- OpenDocument ---------- */
  async function odfContent(buf) { const z = await JSZip.loadAsync(buf); return xmlDoc(await z.file('content.xml').async('string')); }
  function odfNodeText(el) {
    let t = '';
    for (const c of el.childNodes) {
      if (c.nodeType === 3) t += c.nodeValue;
      else if (c.nodeName === 'text:s') t += ' '.repeat(+c.getAttribute('text:c') || 1);
      else if (c.nodeName === 'text:tab') t += '\t';
      else if (c.nodeName === 'text:line-break') t += '\n';
      else if (c.nodeType === 1) t += odfNodeText(c);
    }
    return t;
  }
  async function odfText(buf) {
    const d = await odfContent(buf); const out = [];
    for (const el of d.getElementsByTagName('*')) {
      if (el.nodeName === 'text:p' || el.nodeName === 'text:h') { if (el.parentNode.nodeName !== 'text:p') out.push(odfNodeText(el)); }
    }
    return out.join('\n');
  }
  async function odpText(buf) {
    const d = await odfContent(buf);
    return [...d.getElementsByTagName('draw:page')].map(pg => [...pg.getElementsByTagName('text:p')].map(odfNodeText).filter(t => t.trim()));
  }

  /* ---------- RTF ---------- */
  function rtfText(s) {
    let out = '', i = 0; const stack = []; let skip = false, uc = 1;
    const dest = /^(fonttbl|colortbl|stylesheet|info|pict|object|header|footer|xmlnstbl|listtable|listoverridetable|rsidtbl|generator|themedata|datastore|latentstyles)$/;
    while (i < s.length) {
      const c = s[i];
      if (c === '{') { stack.push(skip); i++; continue; }
      if (c === '}') { skip = stack.pop() || false; i++; continue; }
      if (c === '\\') {
        const n = s[i + 1];
        if (n === '\'') { if (!skip) out += new TextDecoder('windows-1252').decode(new Uint8Array([parseInt(s.substr(i + 2, 2), 16)])); i += 4; continue; }
        if (n === '*') { skip = true; i += 2; continue; }
        if (/[\\{}]/.test(n)) { if (!skip) out += n; i += 2; continue; }
        const m = /^([a-z]+)(-?\d+)? ?/i.exec(s.slice(i + 1, i + 40));
        if (!m) { i += 2; continue; }
        const w = m[1], arg = m[2]; i += 1 + m[0].length;
        if (dest.test(w)) skip = true;
        else if (!skip) {
          if (w === 'par' || w === 'line' || w === 'row') out += '\n';
          else if (w === 'tab' || w === 'cell') out += '\t';
          else if (w === 'uc') uc = +arg;
          else if (w === 'u') { let cp = +arg; if (cp < 0) cp += 65536; out += String.fromCharCode(cp); i += uc; }
        }
        continue;
      }
      if (c === '\r' || c === '\n') { i++; continue; }
      if (!skip) out += c; i++;
    }
    return out;
  }

  /* ---------- PPTX rendering ---------- */
  async function renderPptx(buf, view, kruti) { const kmode = kruti;
    const zip = await JSZip.loadAsync(buf);
    const cache = {};
    const xml = async p => { if (p in cache) return cache[p]; const f = zip.file(p); return (cache[p] = f ? xmlDoc(await f.async('string')) : null); };
    const resolve = (dir, t) => { if (t.startsWith('/')) return t.slice(1); const a = dir.split('/'); for (const s of t.split('/')) { if (s === '..') a.pop(); else if (s !== '.') a.push(s); } return a.join('/'); };
    const rels = async p => {
      const dir = p.slice(0, p.lastIndexOf('/')), name = p.slice(p.lastIndexOf('/') + 1);
      const d = await xml(dir + '/_rels/' + name + '.rels'); const m = {};
      if (d) for (const r of d.getElementsByTagName('Relationship')) m[r.getAttribute('Id')] = { type: r.getAttribute('Type') || '', target: r.getAttribute('TargetMode') === 'External' ? '' : resolve(dir, r.getAttribute('Target')) };
      return m;
    };
    const pres = await xml('ppt/presentation.xml'); if (!pres) throw new Error('Not a PowerPoint file');
    const sz = deep(pres, 'p:sldSz'); const SW = +(sz && sz.getAttribute('cx')) || 9144000, SH = +(sz && sz.getAttribute('cy')) || 6858000;
    const prel = await rels('ppt/presentation.xml');
    const slidePaths = [...pres.getElementsByTagName('p:sldId')].map(e => prel[e.getAttribute('r:id')]?.target).filter(Boolean);
    const k = 960 / SW, W = 960, H = Math.round(SH * k);
    const blobUrls = {};
    const media = async p => {
      if (blobUrls[p]) return blobUrls[p];
      const f = zip.file(p); if (!f) return '';
      const ext = p.split('.').pop().toLowerCase(); const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[ext];
      if (!mime) return '';
      const b = await f.async('base64');
      return (blobUrls[p] = 'data:' + mime + ';base64,' + b);
    };
    let theme = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
    let html = '';
    for (const sp of slidePaths) {
      const sd = await xml(sp); if (!sd) continue;
      const sr = await rels(sp);
      const lp = Object.values(sr).find(r => r.type.endsWith('/slideLayout'))?.target;
      const ld = lp ? await xml(lp) : null; const lr = lp ? await rels(lp) : {};
      const mp = Object.values(lr).find(r => r.type.endsWith('/slideMaster'))?.target;
      const md = mp ? await xml(mp) : null; const mr = mp ? await rels(mp) : {};
      const tp = Object.values(mr).find(r => r.type.endsWith('/theme'))?.target;
      if (tp) { const td = await xml(tp); const cs = td && deep(td, 'a:clrScheme'); if (cs) for (const c of cs.children) { const v = kid(c, 'a:srgbClr') || kid(c, 'a:sysClr'); if (v) theme[c.nodeName.replace('a:', '')] = v.getAttribute('val') === 'windowText' ? '000000' : v.getAttribute('val') === 'window' ? 'FFFFFF' : (v.getAttribute('lastClr') || v.getAttribute('val')); } }
      const color = el => colorOf(el, theme);
      // placeholder positions and default sizes
      const phMap = {};
      const collect = d => { if (!d) return; for (const s of d.getElementsByTagName('p:sp')) { const ph = deep(s, 'p:ph'); const x = deep(kid(s, 'p:spPr'), 'a:xfrm'); if (ph && x) { const t = ph.getAttribute('type') || 'body', i = ph.getAttribute('idx'); phMap['t:' + t] = x; if (i) phMap['i:' + i] = x; } } };
      collect(md); collect(ld);
      const ts = md && deep(md, 'p:txStyles');
      const defSz = (style, lvl) => { const st = ts && kid(ts, style); const l = st && kid(st, 'a:lvl' + (lvl + 1) + 'pPr'); const r = l && kid(l, 'a:defRPr'); return r && r.getAttribute('sz') ? r.getAttribute('sz') / 100 : (style === 'p:titleStyle' ? 44 : 24 - lvl * 2); };
      let bg = '#ffffff';
      for (const d of [sd, ld, md]) { const b = d && deep(d, 'p:bg'); if (b) { const f = deep(b, 'a:solidFill'); if (f) { bg = color(f); break; } const ref = deep(b, 'p:bgRef'); if (ref) { const c = color(ref); if (c) { bg = c; break; } } } }
      const renderTree = async (tree, rl, tf, skipPh) => {
        let out = '';
        for (const el of tree.children) {
          if (el.nodeName === 'p:grpSp') {
            const x = deep(kid(el, 'p:grpSpPr'), 'a:xfrm'); let t2 = tf;
            if (x) { const o = kid(x, 'a:off'), e = kid(x, 'a:ext'), co = kid(x, 'a:chOff'), ce = kid(x, 'a:chExt'); if (o && e && co && ce) { const sx = (+e.getAttribute('cx') || 1) / (+ce.getAttribute('cx') || 1), sy = (+e.getAttribute('cy') || 1) / (+ce.getAttribute('cy') || 1), ox = +o.getAttribute('x'), oy = +o.getAttribute('y'), cx = +co.getAttribute('x'), cy = +co.getAttribute('y'); t2 = (X, Y, w, h) => tf(ox + (X - cx) * sx, oy + (Y - cy) * sy, w * sx, h * sy); } }
            out += await renderTree(el, rl, t2, skipPh);
          } else if (el.nodeName === 'p:sp' || el.nodeName === 'p:cxnSp') {
            const ph = deep(kid(el, 'p:nvSpPr'), 'p:ph');
            if (ph && skipPh) continue;
            const spPr = kid(el, 'p:spPr');
            let x = deep(spPr, 'a:xfrm');
            if (!x && ph) x = phMap['i:' + ph.getAttribute('idx')] || phMap['t:' + (ph.getAttribute('type') || 'body')];
            if (!x) continue;
            const box = place(x, tf, k); if (!box) continue;
            let st = box.css;
            const fill = kid(spPr, 'a:solidFill'); if (fill) st += `background:${color(fill)};`;
            const ln = kid(spPr, 'a:ln'); const lf = ln && kid(ln, 'a:solidFill'); if (lf) st += `border:${Math.max(1, (+ln.getAttribute('w') || 12700) * k)}px solid ${color(lf)};`;
            const geom = deep(spPr, 'a:prstGeom'); const pr = geom && geom.getAttribute('prst');
            if (pr === 'ellipse') st += 'border-radius:50%;'; else if (pr === 'roundRect') st += 'border-radius:10px;';
            const tx = kid(el, 'p:txBody');
            const phType = ph ? (ph.getAttribute('type') || 'body') : '';
            const isTitle = /title|ctrTitle/i.test(phType);
            out += `<div class="sp" style="${st}">${tx ? textBody(tx, { k, color, kmode, defSz: l => defSz(isTitle ? 'p:titleStyle' : (ph ? 'p:bodyStyle' : 'p:otherStyle'), l), bullets: !!ph && !isTitle && !/subTitle|sldNum|dt|ftr/.test(phType) }) : ''}</div>`;
          } else if (el.nodeName === 'p:pic') {
            const x = deep(kid(el, 'p:spPr'), 'a:xfrm'); const box = x && place(x, tf, k); if (!box) continue;
            const blip = deep(el, 'a:blip'); const id = blip && (blip.getAttribute('r:embed'));
            const src = id && rl[id] ? await media(rl[id].target) : '';
            if (src) out += `<img src="${src}" style="${box.css}object-fit:fill" alt="">`;
          } else if (el.nodeName === 'p:graphicFrame') {
            const x = kid(el, 'p:xfrm'); const box = x && place(x, tf, k); const tbl = deep(el, 'a:tbl'); if (!box || !tbl) continue;
            const rows = kids(tbl, 'a:tr').map(tr => '<tr>' + kids(tr, 'a:tc').map(tc => { const t = kid(tc, 'a:txBody'); return '<td>' + (t ? textBody(t, { k, color, kmode, defSz: () => 18 }) : '') + '</td>'; }).join('') + '</tr>').join('');
            out += `<table style="${box.css}height:auto">${rows}</table>`;
          }
        }
        return out;
      };
      const id = (X, Y, w, h) => [X, Y, w, h];
      let inner = '';
      const mt = md && deep(md, 'p:spTree'); if (mt) inner += await renderTree(mt, mr, id, true);
      const lt = ld && deep(ld, 'p:spTree'); if (lt) inner += await renderTree(lt, lr, id, true);
      inner += await renderTree(deep(sd, 'p:spTree'), sr, id, false);
      html += `<div class="slidebox"><div class="slide" style="width:${W}px;height:${H}px;background:${bg}">${inner}</div></div>`;
    }
    view.innerHTML = html || '<div class="docpage"><p>' + T('No slides found.','कोई स्लाइड नहीं मिली।') + '</p></div>';
    return slidePaths.length;
  }

  function place(x, tf, k) {
    const o = kid(x, 'a:off'), e = kid(x, 'a:ext'); if (!o || !e) return null;
    const [X, Y, w, h] = tf(+o.getAttribute('x') || 0, +o.getAttribute('y') || 0, +e.getAttribute('cx') || 0, +e.getAttribute('cy') || 0);
    const rot = (+x.getAttribute('rot') || 0) / 60000;
    const flip = (x.getAttribute('flipH') === '1' ? ' scaleX(-1)' : '') + (x.getAttribute('flipV') === '1' ? ' scaleY(-1)' : '');
    return { css: `left:${(X * k).toFixed(1)}px;top:${(Y * k).toFixed(1)}px;width:${(w * k).toFixed(1)}px;height:${(h * k).toFixed(1)}px;` + (rot || flip ? `transform:rotate(${rot}deg)${flip};` : '') };
  }

  function colorOf(el, theme) {
    if (!el) return '';
    const c = kid(el, 'a:srgbClr') || kid(el, 'a:schemeClr') || kid(el, 'a:sysClr') || kid(el, 'a:prstClr');
    if (!c) return '';
    let hex;
    if (c.nodeName === 'a:srgbClr') hex = c.getAttribute('val');
    else if (c.nodeName === 'a:sysClr') hex = c.getAttribute('lastClr') || '000000';
    else if (c.nodeName === 'a:prstClr') return c.getAttribute('val');
    else { const v = c.getAttribute('val'); hex = theme[{ tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }[v] || v] || '000000'; }
    let r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
    const lm = kid(c, 'a:lumMod'), lo = kid(c, 'a:lumOff'), sh = kid(c, 'a:shade'), ti = kid(c, 'a:tint');
    if (lm || lo) { let [h, s, l] = hsl(r, g, b); l = l * (lm ? lm.getAttribute('val') / 1e5 : 1) + (lo ? lo.getAttribute('val') / 1e5 : 0); [r, g, b] = rgb(h, s, Math.min(1, Math.max(0, l))); }
    if (sh) { const f = sh.getAttribute('val') / 1e5; r *= f; g *= f; b *= f; }
    if (ti) { const f = ti.getAttribute('val') / 1e5; r = 1 - (1 - r) * f; g = 1 - (1 - g) * f; b = 1 - (1 - b) * f; }
    const a = kid(c, 'a:alpha');
    const to = v => Math.round(v * 255);
    return a ? `rgba(${to(r)},${to(g)},${to(b)},${a.getAttribute('val') / 1e5})` : `rgb(${to(r)},${to(g)},${to(b)})`;
  }
  function hsl(r, g, b) { const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return [h, s, l]; }
  function rgb(h, s, l) { if (!s) return [l, l, l]; const q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; const f = t => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < .5 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; }; return [f(h + 1 / 3), f(h), f(h - 1 / 3)]; }

  function textBody(tx, o) {
    const bp = kid(tx, 'a:bodyPr');
    const anchor = bp && bp.getAttribute('anchor');
    const fit = bp && kid(bp, 'a:normAutofit'); const fs = fit && fit.getAttribute('fontScale') ? fit.getAttribute('fontScale') / 1e5 : 1;
    const ins = (a, d) => ((bp && bp.getAttribute(a)) ? +bp.getAttribute(a) : d) * o.k;
    let h = `<div style="display:flex;flex-direction:column;height:100%;justify-content:${anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start'};padding:${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px">`;
    for (const p of kids(tx, 'a:p')) {
      const pPr = kid(p, 'a:pPr'); const lvl = +(pPr && pPr.getAttribute('lvl')) || 0;
      const al = { ctr: 'center', r: 'right', just: 'justify' }[pPr && pPr.getAttribute('algn')] || 'left';
      const defR = pPr && kid(pPr, 'a:defRPr');
      let line = '', plain = '';
      const praw = [...p.children].filter(r => r.nodeName === 'a:r' || r.nodeName === 'a:fld').map(r => { const t = kid(r, 'a:t'); return t ? t.textContent : ''; }).join('');
      const pAuto = o.kmode === 'auto' && Kruti.looksKruti(praw);
      for (const r of p.children) {
        if (r.nodeName === 'a:br') { line += '<br>'; continue; }
        if (r.nodeName !== 'a:r' && r.nodeName !== 'a:fld') continue;
        const rp = kid(r, 'a:rPr'); const t = kid(r, 'a:t'); let txt = t ? t.textContent : '';
        const face = ((rp && (kid(rp, 'a:latin') || kid(rp, 'a:cs'))) || {}).getAttribute?.('typeface') || '';
        if (o.kmode && o.kmode !== 'off' && txt.trim() && !/[\u0900-\u097F]/.test(txt) && (Kruti.isKrutiFont(face) || o.kmode === 'all' || pAuto)) { txt = Kruti.toUnicode(txt); O.kcount++; }
        plain += txt;
        const szv = (rp && rp.getAttribute('sz')) || (defR && defR.getAttribute('sz'));
        const pt = (szv ? szv / 100 : o.defSz(lvl)) * fs;
        const fill = rp && kid(rp, 'a:solidFill');
        let st = `font-size:${(pt * 12700 * o.k).toFixed(1)}px;`;
        if (rp && rp.getAttribute('b') === '1') st += 'font-weight:700;';
        if (rp && rp.getAttribute('i') === '1') st += 'font-style:italic;';
        if (rp && rp.getAttribute('u') && rp.getAttribute('u') !== 'none') st += 'text-decoration:underline;';
        if (fill) st += 'color:' + o.color(fill) + ';';
        line += `<span style="${st}">${esc(txt)}</span>`;
      }
      const fr = line.match(/font-size:[\d.]+px/);
      const bullet = o.bullets && plain.trim() && !(pPr && kid(pPr, 'a:buNone')) ? `<span style="${fr ? fr[0] : ''}">• </span>` : '';
      h += `<p style="text-align:${al};margin-left:${lvl * 24}px">${bullet}${line || '&nbsp;'}</p>`;
    }
    return h + '</div>';
  }

  /* ---------- to PDF ---------- */
  async function toPdf() {
    const U = window.U;
    collectSheet();
    await U.need('h2c');
    U.busy(T('Converting to PDF…', 'PDF में बदला जा रहा है…'));
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-20000px;top:0;width:auto;z-index:-1';
    document.body.appendChild(host);
    const shots = [];
    try {
      if (O.kind === 'pptx' || O.kind === 'ppt' || O.kind === 'odp') {
        const slides = [...document.querySelectorAll('#docView .slide')];
        for (let i = 0; i < slides.length; i++) {
          const c = slides[i].cloneNode(true); c.style.transform = 'none'; host.innerHTML = ''; host.appendChild(c);
          shots.push(await snap(c)); U.progress((i + 1) / slides.length);
        }
      } else if (O.kind === 'sheet') {
        const t = document.querySelector('#docView table'); if (!t) throw new Error('Nothing to convert');
        for (let s = 0; s < O.wb.SheetNames.length; s++) {
          const ws = O.wb.Sheets[O.wb.SheetNames[s]]; if (!ws || !ws['!ref']) continue;
          host.innerHTML = '<div class="xlwrap" style="display:inline-block;box-shadow:none">' + XLSX.utils.sheet_to_html(ws, { header: '', footer: '' }) + '</div>';
          const tb = host.querySelector('table'); const tw = Math.max(1040, tb.scrollWidth);
          const ph = Math.round(tw * 794 / 1123) - 60;
          const rows = [...tb.rows]; let i = 0;
          while (i < rows.length) {
            const pg = document.createElement('div'); pg.className = 'xlwrap'; pg.style.cssText = `width:${tw + 60}px;height:${ph + 60}px;padding:30px;box-shadow:none;overflow:hidden`;
            const nt = document.createElement('table'); pg.appendChild(nt); host.innerHTML = ''; host.appendChild(pg);
            const start = i;
            while (i < rows.length) { nt.appendChild(rows[i].cloneNode(true)); if (nt.offsetHeight > ph && i > start) { nt.lastChild.remove(); break; } i++; }
            shots.push(await snap(pg, true));
          }
          U.progress((s + 1) / O.wb.SheetNames.length);
        }
      } else {
        const src = document.querySelector('#docView .docpage');
        const pages = paginate(src, host);
        for (let i = 0; i < pages.length; i++) { host.innerHTML = ''; host.appendChild(pages[i]); shots.push(await snap(pages[i])); U.progress((i + 1) / pages.length); }
      }
    } finally { host.remove(); }
    const doc = await PDFLib.PDFDocument.create();
    for (const s of shots) {
      const img = await doc.embedJpg(s.bytes);
      let w, h;
      if (s.land) { w = 841.89; h = 595.28; } else if (s.w > s.h * 1.05) { w = 841.89; h = w * s.h / s.w; } else { w = 595.28; h = w * s.h / s.w; }
      const p = doc.addPage([w, h]); p.drawImage(img, { x: 0, y: 0, width: w, height: h });
    }
    const out = await doc.save();
    U.done();
    return out;
  }

  async function snap(el, land) {
    let c;
    try { c = await html2canvas(el, { scale: 2, backgroundColor: '#ffffff', logging: false, useCORS: true }); }
    catch (e) { c = fallbackCanvas(el); }
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.9));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), w: c.width, h: c.height, land };
  }

  function fallbackCanvas(el) {
    const c = document.createElement('canvas'); c.width = 1588; c.height = 2246; const x = c.getContext('2d');
    x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.fillStyle = '#111'; x.font = '30px "Noto Sans Devanagari", sans-serif';
    let y = 120; for (const line of el.innerText.split('\n')) { x.fillText(line.slice(0, 90), 120, y); y += 46; if (y > 2150) break; }
    return c;
  }

  function paginate(src, host) {
    const W = 794, H = 1123, PAD = 64;
    const pages = []; let pg;
    const newPage = () => { pg = document.createElement('div'); pg.className = 'docpage'; pg.style.cssText = `width:${W}px;height:${H}px;padding:${PAD}px;box-shadow:none;overflow:hidden`; host.innerHTML = ''; host.appendChild(pg); pages.push(pg); };
    const over = () => pg.scrollHeight > pg.clientHeight + 1;
    newPage();
    for (const n of [...src.childNodes]) {
      const c = n.cloneNode(true);
      pg.appendChild(c);
      if (!over()) continue;
      if (c.nodeName === 'TABLE' && c.rows.length > 1) {
        c.remove(); const rows = [...n.rows];
        let t = n.cloneNode(false); pg.appendChild(t); let body = document.createElement('tbody'); t.appendChild(body);
        for (const r of rows) {
          body.appendChild(r.cloneNode(true));
          if (over() && body.rows.length > 1) { body.lastChild.remove(); newPage(); t = n.cloneNode(false); pg.appendChild(t); body = document.createElement('tbody'); t.appendChild(body); body.appendChild(r.cloneNode(true)); }
        }
        continue;
      }
      if (pg.childNodes.length > 1) { c.remove(); newPage(); pg.appendChild(c); }
    }
    pages.forEach(p => p.remove());
    return pages;
  }

  /* ---------- toolbar actions ---------- */
  function wire() {
    const U = window.U;
    $('#oBack').onclick = () => U.show('home');
    $('#oKruti').onclick = () => {
      const isSheet = O.kind === 'sheet', isDocx = O.kind === 'docx';
      const sh = U.openSheet(T('Krutidev → Hindi', 'कृतिदेव → हिंदी'), `<p>${O.kcount ? T(`Krutidev text found and shown in Hindi: <b>${O.kcount}</b> places.`, `कृतिदेव पाठ मिला और हिंदी में दिखाया गया: <b>${O.kcount}</b> स्थान।`) : T('No Krutidev text was detected automatically.', 'कृतिदेव पाठ स्वतः नहीं मिला।')}</p>
        <div class="seg" id="kmSeg"><button data-v="auto">${T('Auto', 'स्वतः')}</button><button data-v="all">${isSheet ? T('Choose columns', 'कॉलम चुनें') : T('All text', 'पूरा पाठ')}</button><button data-v="off">${T('Off', 'बंद')}</button></div>
        <p class="hint">${T('Auto converts text set in Kruti Dev / DevLys fonts and text that looks like Krutidev, so English stays as it is. “All text” converts everything (use it when Hindi still looks like English letters).', 'स्वतः: Kruti Dev / DevLys फ़ॉन्ट वाला और कृतिदेव जैसा दिखने वाला पाठ बदलता है, अंग्रेज़ी वैसी ही रहती है। “पूरा पाठ”: सब बदलता है (जब हिंदी अब भी अंग्रेज़ी अक्षरों जैसी दिखे)।')}</p>
        <div class="pactions">${O.kcount ? `<button class="btn" id="kmSave">${isDocx ? T('Save as Hindi (Unicode) .docx', 'हिंदी (यूनिकोड) .docx सहेजें') : isSheet ? T('Save converted file', 'बदली हुई फ़ाइल सहेजें') : T('Save Hindi text', 'हिंदी पाठ सहेजें')}</button>` : ''}${isDocx ? `<button class="btn" id="kmToK">${T('Save as Krutidev .docx (for offices using Kruti Dev)', 'कृतिदेव .docx सहेजें (Kruti Dev वाले कार्यालयों के लिए)')}</button>` : ''}</div>`, [{ label: T('Done', 'हो गया'), primary: true }]);
      const mark = () => $$('#kmSeg button').forEach(b => b.classList.toggle('on', b.dataset.v === O.kmode)); mark();
      $('#kmSeg', sh).onclick = async e => {
        const b = e.target.closest('[data-v]'); if (!b) return; const v = b.dataset.v;
        if (isSheet && v === 'all') { U.closeSheet(); return columnsSheet(); }
        O.kmode = v; mark(); if (isSheet) O.wb = null;
        U.busy(T('Updating…', 'अपडेट हो रहा है…')); try { await render(); } finally { U.done(); }
        U.closeSheet();
      };
      const sv = $('#kmSave', sh); if (sv) sv.onclick = () => { U.closeSheet(); $('#oSaveSrc').click(); };
      const tk = $('#kmToK', sh); if (tk) tk.onclick = async () => { U.closeSheet(); U.busy(T('Converting…', 'बदला जा रहा है…')); try { const r = await krutiDocx(O.buf, 'toKruti'); U.done(); if (!r.count) { U.toast(T('No Unicode Hindi text found to convert', 'बदलने के लिए यूनिकोड हिंदी पाठ नहीं मिला')); return; } U.saveFile(O.name.replace(/\.[^.]+$/, '') + '_krutidev.docx', new Blob([r.buf])); } catch (e2) { U.err(e2); } };
    };
    function columnsSheet() {
      U.openSheet(T('Convert Krutidev cells', 'कृतिदेव सेल बदलें'), `<p class="hint">${T('Choose the columns that hold Krutidev text. English text in those columns would be changed too.', 'कृतिदेव पाठ वाले कॉलम चुनें। उन कॉलम का English पाठ भी बदल जाएगा।')}</p>
        <label class="fld">${T('Columns (e.g. B, C, F) — leave blank for every column','कॉलम (जैसे B, C, F) — सभी कॉलम के लिए खाली छोड़ें')}<input id="kcCols" placeholder="B, C"></label>
        <label class="chk"><input type="checkbox" id="kcAll"> ${T('All sheets','सभी शीट')}</label>`, [
        { label: T('Cancel', 'रद्द करें') },
        { label: T('Convert', 'बदलें'), primary: true, on: () => {
          collectSheet();
          const cols = $('#kcCols').value.toUpperCase().split(/[\s,]+/).filter(Boolean);
          const n = krutiCells(O.wb, cols, 'cols', $('#kcAll').checked ? O.wb.SheetNames : [O.wb.SheetNames[O.sheet]]);
          O.kcount += n; O.kmode = 'all'; renderSheet(); $('#oSaveSrc').hidden = false; $('#oKruti').classList.add('primary');
          U.toast(n + ' ' + T('cells converted to Hindi', 'सेल हिंदी में बदले गए'));
        } }]);
    }
    $('#oEdit').onclick = async () => {
      if (O.kind === 'sheet') { collectSheet(); O.editing = !O.editing; renderSheet(); $('#oSaveSrc').hidden = false; }
      else { const d = $('#docView .docpage'); if (!d) return; O.editing = d.contentEditable !== 'true'; d.contentEditable = O.editing ? 'true' : 'false'; if (O.editing) d.focus(); U.toast(O.editing ? 'Edit the text directly, then tap To PDF' : 'Editing off'); }
      $('#oEdit').classList.toggle('primary', O.editing);
    };
    $('#oCopy').onclick = async () => {
      const t = $('#docView').innerText;
      try { await navigator.clipboard.writeText(t); U.toast(T('Text copied', 'पाठ कॉपी हो गया')); } catch { U.openSheet(T('Text', 'पाठ'), `<textarea class="out" readonly>${esc(t)}</textarea><p class="hint">${T('Select all and copy.','सब चुनें और कॉपी करें।')}</p>`, [{ label: T('Close', 'बंद करें') }]); }
    };
    $('#oSaveSrc').onclick = async () => {
      const base = O.name.replace(/\.[^.]+$/, '');
      if (O.kind === 'docx') { U.saveFile(base + (O.kcount ? '_hindi' : '') + '.docx', new Blob([O.converted.buf])); return; }
      if (O.kind === 'sheet') {
        collectSheet();
        const bt = O.ext === 'csv' ? 'csv' : O.ext === 'ods' ? 'ods' : 'xlsx';
        const out = XLSX.write(O.wb, { bookType: bt, type: 'array' });
        U.saveFile(base + (O.kcount ? '_hindi' : '_edited') + '.' + bt, new Blob([out]));
        return;
      }
      U.saveFile(base + '_hindi.txt', new Blob([$('#docView').innerText], { type: 'text/plain' }));
    };
    $('#oPdf').onclick = async () => {
      try {
        const bytes = await toPdf();
        U.saveFile(O.name.replace(/\.[^.]+$/, '') + '.pdf', new Blob([bytes], { type: 'application/pdf' }), { openPdf: true });
      } catch (e) { U.done(); U.err(e); }
    };
  }

  window.Office = { open, wire, toPdf, docText, pptText, rtfText, krutiDocx: (b, m) => krutiDocx(b, m || 'auto') };
})();
