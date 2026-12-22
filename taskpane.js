/* GeoKMZ — panel lateral para Excel (Office.js)
 * Complemento "GeoKMZ"
 */
(() => {
  'use strict';
  const K = window.KMZCore;
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = K.esc;
  const KEY = 'geokmz.cfg.v1';

  /* ------------------------------------------------------------------ *
   *  Íconos de interfaz (trazo, 24×24)
   * ------------------------------------------------------------------ */
  const sv = (d) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${d}</svg>`;
  const ICO = {
    kmzOut: sv('<path d="M12 21s-6.5-5.6-6.5-11a6.5 6.5 0 0 1 13 0c0 5.4-6.5 11-6.5 11z"/><circle cx="12" cy="10" r="2.3"/><path d="M19 15v6M16.5 18.5 19 21l2.5-2.5"/>'),
    kmzIn: sv('<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M9 9v11M15 9v11"/>'),
    layers: sv('<path d="M12 3 2.5 8 12 13l9.5-5z"/><path d="m2.5 12.5 9.5 5 9.5-5"/><path d="m2.5 17 9.5 5 9.5-5"/>'),
    table: sv('<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M10 4v16"/>'),
    refresh: sv('<path d="M20 11A8 8 0 0 0 6.3 6.3L4 8.5"/><path d="M4 4v4.5h4.5"/><path d="M4 13a8 8 0 0 0 13.7 4.7L20 15.5"/><path d="M20 20v-4.5h-4.5"/>'),
    upload: sv('<path d="M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/><path d="M12 15V4M7.5 8.5 12 4l4.5 4.5"/>'),
    folder: sv('<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>'),
    plus: sv('<path d="M12 5v14M5 12h14"/>'),
    trash: sv('<path d="M4 7h16M10 11v6M14 11v6M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12M9 7V4h6v3"/>'),
    up: sv('<path d="m6 15 6-6 6 6"/>'),
    down: sv('<path d="m6 9 6 6 6-6"/>'),
    x: sv('<path d="M6 6l12 12M18 6 6 18"/>'),
    ok: sv('<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>'),
    warn: sv('<path d="M12 3 2 20h20z"/><path d="M12 10v4M12 17h.01"/>'),
    err: sv('<circle cx="12" cy="12" r="9"/><path d="M15 9l-6 6M9 9l6 6"/>'),
    pt: sv('<circle cx="12" cy="12" r="4"/>'),
    line: sv('<path d="M4 18 10 8l5 6 5-9"/>'),
    poly: sv('<path d="M5 6l10-2 5 8-6 8-9-3z"/>'),
    file: sv('<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'),
    float: sv('<rect x="3" y="7" width="14" height="13" rx="2"/><path d="M8 7V5a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2h-2"/>'),
    dock: sv('<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M15 4v16"/>'),
    image: sv('<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="9" cy="10" r="2"/><path d="m21 17-5-5-9 8"/>'),
    globe: sv('<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>'),
    cad: sv('<path d="M12 3v4M12 17v4M3 12h4M17 12h4"/><circle cx="12" cy="12" r="5"/><path d="m9.5 9.5 5 5M14.5 9.5l-5 5"/>')
  };
  function paintIcons(root) {
    $$('[data-i]', root || document).forEach(e => { if (!e.dataset.p) { e.innerHTML = ICO[e.dataset.i] || ''; e.dataset.p = 1; } });
  }

  /* ------------------------------------------------------------------ *
   *  Estado y configuración persistente
   * ------------------------------------------------------------------ */
  const DEF = {
    crsId: 'WGS84_18S', mode: 'single', icon: 'calicata', color: K.BRAND, scale: 1, labels: true, labelColor: '#ffffff',
    labelScale: 0.8, useZ: false, folders: true, split: false, cats: {}, impCRS: 'AUTO', impVertices: true, impData: true,
    impTarget: 'new', restyle: true, polyColor: K.BRAND, polyAlpha: 0.25, lineWidth: 3, applyLines: false, hdrMode: 'auto',
    vertexLayout: 'inline', float: false, photos: false, photoReduce: true, photoWidth: 320, dupTol: 1, revFilter: 'obs', impStrata: true,
    dest: 'kmz', cadType: 'cogo', cadSym: 'circulo_x', cadSize: 1, cadTextH: 1, cadTarget: 'activo',
    cadLayers: { pts: { name: 'GEOKMZ-CALICATAS', color: '#7030A0', lw: 0.3, lt: 'Continuous' }, txt: { name: 'GEOKMZ-TEXTO', color: '#000000', lw: 0.18, lt: 'Continuous' } }
  };
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem(KEY)) || {}; } catch (e) { /* sin almacenamiento */ }
  const S = {
    inExcel: false, mode: new URLSearchParams(location.search).get('mode') === 'float' ? 'float' : 'pane',
    table: null, prep: null, check: null, include: new Map(), group: false, extra: new Set(), strata: new Set(), levels: [],
    imports: [], merge: [], dir: null, photoIndex: null, photoSrc: '',
    cfg: Object.assign({}, DEF, saved)
  };
  const persist = () => { try { localStorage.setItem(KEY, JSON.stringify(S.cfg)); } catch (e) { /* */ } };

  /* ------------------------------------------------------------------ *
   *  Avisos, espera y diálogos
   * ------------------------------------------------------------------ */
  let toastT;
  function toast(msg, kind, ms) {
    const t = $('#toast');
    t.className = 'toast ' + (kind || 'ok');
    t.innerHTML = (ICO[kind || 'ok'] || '') + `<div>${msg}</div>`;
    requestAnimationFrame(() => t.classList.add('show'));
    clearTimeout(toastT);
    toastT = setTimeout(() => t.classList.remove('show'), ms || 4200);
  }
  function busy(msg) { $('#busyMsg').textContent = msg || 'Procesando…'; $('#busy').hidden = false; }
  function idle() { $('#busy').hidden = true; }
  function ask(html, buttons) {
    return new Promise(res => {
      $('#modalMsg').innerHTML = html;
      const box = $('#modalBtns'); box.innerHTML = '';
      buttons.forEach(b => {
        const el = document.createElement('button');
        el.className = 'btn ' + (b.primary ? 'primary' : 'ghost');
        el.textContent = b.t;
        el.onclick = () => { $('#modal').hidden = true; res(b.v); };
        box.appendChild(el);
      });
      $('#modal').hidden = false;
    });
  }
  async function guard(fn) {
    try { await fn(); } catch (e) {
      idle();
      if (e && e.name === 'AbortError') return;
      console.error(e);
      toast(esc(e && e.message ? e.message : String(e)), 'err', 7000);
    }
  }

  /* ------------------------------------------------------------------ *
   *  Capa Excel (Office.js) y modo demostración
   * ------------------------------------------------------------------ */
  const colLetter = (i) => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const FMT = {
    'Longitud (°)': '0.00000000', 'Latitud (°)': '0.00000000', 'Este (m)': '0.000', 'Norte (m)': '0.000',
    'Altitud (m)': '#,##0.00', 'Longitud / Perímetro (m)': '#,##0.00', 'Área (m²)': '#,##0.00', 'Área (ha)': '0.0000'
  };
  const cleanCell = (v) => {
    if (v === null || v === undefined) return '';
    if (typeof v === 'string' && /^[=+\-@]/.test(v) && isNaN(Number(v))) return "'" + v;
    return v;
  };

  const XL = {
    async listSources() {
      return Excel.run(async ctx => {
        const t = ctx.workbook.tables; t.load('items/name');
        const n = ctx.workbook.names; n.load('items/name,items/type,items/visible');
        await ctx.sync();
        return [].concat(
          t.items.map(x => ({ value: 't:' + x.name, label: 'Tabla: ' + x.name })),
          n.items.filter(x => x.type === 'Range' && x.visible !== false).map(x => ({ value: 'n:' + x.name, label: 'Nombre: ' + x.name }))
        );
      });
    },
    async read(src) {
      return Excel.run(async ctx => {
        let rng, note = '';
        if (src === '__sel') {
          const sel = ctx.workbook.getSelectedRange();
          sel.load('cellCount,address');
          await ctx.sync();
          const used = sel.worksheet.getUsedRangeOrNullObject(true);
          used.load('isNullObject');
          await ctx.sync();
          if (used.isNullObject) throw new Error('La hoja activa está vacía.');
          if (sel.cellCount === 1) { rng = used; note = 'Se seleccionó una sola celda: se leyó todo el rango usado de la hoja.'; }
          else rng = sel.getIntersectionOrNullObject(used);
        } else if (src.startsWith('t:')) rng = ctx.workbook.tables.getItem(src.slice(2)).getRange();
        else rng = ctx.workbook.names.getItem(src.slice(2)).getRange();
        rng.load('isNullObject');
        await ctx.sync();
        if (rng.isNullObject) throw new Error('La selección no contiene datos.');
        rng.load('values,text,address,rowIndex,columnIndex');
        await ctx.sync();
        return { values: rng.values, text: rng.text, address: rng.address, rowIndex: rng.rowIndex, colIndex: rng.columnIndex, note };
      });
    },
    async select(sheet, r0, r1, c0, nc) {
      return Excel.run(async ctx => {
        const ws = sheet ? ctx.workbook.worksheets.getItem(sheet) : ctx.workbook.worksheets.getActiveWorksheet();
        ws.activate();
        ws.getRangeByIndexes(r0 - 1, c0, Math.max(1, r1 - r0 + 1), Math.max(1, nc)).select();
        await ctx.sync();
        return true;
      });
    },
    async write(base, T, opts) {
      return Excel.run(async ctx => {
        const sheets = ctx.workbook.worksheets; sheets.load('items/name');
        await ctx.sync();
        const used = new Set(sheets.items.map(s => s.name.toLowerCase()));
        const uniq = (b) => {
          const n = (b.replace(/[\\/?*[\]:']/g, ' ').replace(/\s+/g, ' ').trim() || 'KMZ').slice(0, 31);
          let c = n, k = 2;
          while (used.has(c.toLowerCase())) { const s = ` (${k++})`; c = n.slice(0, 31 - s.length) + s; }
          used.add(c.toLowerCase()); return c;
        };
        let ws, start, created = [];
        if (opts.target === 'cell') {
          const sel = ctx.workbook.getSelectedRange();
          start = sel.getCell(0, 0); ws = sel.worksheet;
        } else {
          ws = sheets.add(uniq(base)); start = ws.getRange('A1'); created.push(ws);
        }
        await put(ctx, ws, start, T.head, T.rows, opts.target !== 'cell', T.kinds);
        let ws2 = null;
        if (T.vrows && T.vrows.length) {
          ws2 = sheets.add(uniq(base + ' vértices'));
          await put(ctx, ws2, ws2.getRange('A1'), T.vhead, T.vrows, true);
        }
        ws.activate();
        await ctx.sync();
        return { sheet: opts.target === 'cell' ? 'la hoja activa' : base, vertices: !!ws2 };
      });

      async function put(ctx, ws, start, head, rows, asTable, kinds) {
        const C = head.length, CH = 4000;
        start.getResizedRange(0, C - 1).values = [head];
        for (let i = 0; i < rows.length; i += CH) {
          const part = rows.slice(i, i + CH).map(r => head.map((_, j) => cleanCell(r[j])));
          start.getOffsetRange(1 + i, 0).getResizedRange(part.length - 1, C - 1).values = part;
          await ctx.sync();
        }
        const all = start.getResizedRange(rows.length, C - 1);
        const hdr = start.getResizedRange(0, C - 1);
        if (asTable && rows.length) {
          const tb = ws.tables.add(all, true);
          tb.style = 'TableStyleLight1';
        }
        hdr.format.fill.color = K.BRAND;
        hdr.format.font.color = '#FFFFFF';
        hdr.format.font.bold = true;
        hdr.format.rowHeight = 20;
        hdr.format.verticalAlignment = 'Center';
        if (rows.length) {
          head.forEach((h, j) => {
            if (FMT[h]) {
              const col = start.getOffsetRange(1, j).getResizedRange(rows.length - 1, 0);
              col.numberFormat = rows.map(() => [FMT[h]]);
            }
          });
        }
        if (kinds && kinds.includes('vertex')) {
          // Filas de cada polígono/línea resaltadas; sus vértices quedan debajo
          const fi = kinds.map((k, i) => (k === 'feature' ? i : -1)).filter(i => i >= 0);
          for (let k = 0; k < fi.length; k++) {
            const r = start.getOffsetRange(1 + fi[k], 0).getResizedRange(0, C - 1);
            r.format.fill.color = '#EDE7F6'; r.format.font.bold = true; r.format.font.color = '#35205E';
            if (k % 300 === 299) await ctx.sync();
          }
        }
        all.format.autofitColumns();
        await ctx.sync();
        const d = head.indexOf('Descripción');
        if (d >= 0) start.getOffsetRange(0, d).format.columnWidth = 220;
        if (asTable) { try { ws.freezePanes.freezeRows(1); } catch (e) { /* API antigua */ } }
        await ctx.sync();
      }
    }
  };

  const DEMO = {
    values: [['REGISTRO DE EXPLORACIÓN', '', '', '', '', '', '', '', '', ''],
      ['Calicata', 'Este', 'Norte', 'Cota', 'Tipo', 'Estrato', 'De (m)', 'Hasta (m)', 'SUCS', 'Observación'],
      ['C-01', 178420.15, 8502310.42, 3412.5, 'Calicata', 'E-1', 0, 0.3, 'OL', 'Plataforma'],
      ['', '', '', '', '', 'E-2', 0.3, 1.1, 'GM', ''],
      ['', '', '', '', '', 'E-3', 1.1, 1.5, 'GC', ''],
      ['C-02', 178905.6, 8502788.1, 3420.1, 'Calicata', 'E-1', 0, 0.6, 'SC', ''],
      ['C-02', 178905.6, 8502788.1, 3420.1, 'Calicata', 'E-2', 0.6, 1.5, 'CL', ''],
      ['C-03', 179380.2, 8503102.9, 3431.8, 'Calicata', 'E-1', 0, 0.8, 'CL', 'Nivel freático 1.2 m'],
      ['C-03', 179385.1, 8503103.5, 3431.8, 'Calicata', 'E-2', 0.8, 1.5, 'ML', 'Nivel freático 1.2 m'],
      ['C-04', 178905.6, 8502788.1, 3440.0, 'Calicata', 'E-1', 0, 1.5, 'ML', ''],
      ['T-01', 180300.7, 8503950.0, 3452.6, 'Trinchera', 'E-1', 0, 2.0, 'GC', 'Talud de corte'],
      ['C-05', 180820.4, 8052310.0, 3460.3, 'Calicata', 'E-1', 0, 1.5, 'GP', ''],
      ['C-06', 950000.0, 8504610.8, 3471.0, 'Calicata', 'E-1', 0, 1.5, 'SM', '']],
    async listSources() { return [{ value: 't:Calicatas', label: 'Tabla: Calicatas' }]; },
    async read() {
      return { values: this.values, text: this.values.map(r => r.map(v => String(v))), address: 'Hoja1!A1:J13', rowIndex: 0, colIndex: 0, note: '' };
    },
    async select(...a) { console.log('[demo] select', a); return true; },
    async write(base, T, opts) {
      console.log('[demo] write', base, T.head, T.rows.length, T.vrows.length, opts);
      return { sheet: base + ' (demo)', vertices: T.vrows.length > 0 };
    }
  };
  /* ------------------------------------------------------------------ *
   *  Ventana flotante: el panel de Excel atiende las operaciones de Excel
   *  que pide la ventana flotante (Office Dialog API, mensajes por partes)
   * ------------------------------------------------------------------ */
  const CHUNK = 20000;
  let seq = 0;
  function sendParts(obj, post) {
    const str = JSON.stringify(obj), id = 'm' + (++seq) + '_' + Date.now();
    const n = Math.max(1, Math.ceil(str.length / CHUNK));
    for (let i = 0; i < n; i++) post(JSON.stringify({ c: id, i, n, d: str.slice(i * CHUNK, (i + 1) * CHUNK) }));
  }
  const inbox = {};
  function receiveParts(raw, onObj) {
    let m; try { m = JSON.parse(raw); } catch (e) { return; }
    if (!m || !m.c) return;
    const b = inbox[m.c] = inbox[m.c] || { n: m.n, parts: [], got: 0 };
    if (b.parts[m.i] === undefined) { b.parts[m.i] = m.d; b.got++; }
    if (b.got === b.n) { delete inbox[m.c]; try { onObj(JSON.parse(b.parts.join(''))); } catch (e) { console.error(e); } }
  }

  // --- lado de la ventana flotante ---
  const pending = {};
  let reqN = 0;
  const REMOTE = {
    call(op, args) {
      return new Promise((resolve, reject) => {
        const id = 'r' + (++reqN);
        pending[id] = { resolve, reject, t: setTimeout(() => { delete pending[id]; reject(new Error('El panel de Excel no respondió. Ábrelo y vuelve a intentar.')); }, 90000) };
        sendParts({ type: 'req', id, op, args }, (msg) => Office.context.ui.messageParent(msg));
      });
    },
    listSources() { return this.call('listSources', []); },
    read(src) { return this.call('read', [src]); },
    select(...a) { return this.call('select', a); },
    write(base, T, opts) { return this.call('write', [base, T, opts]); }
  };
  function onParentMessage(arg) {
    receiveParts(arg.message, (obj) => {
      if (obj.type === 'res' && pending[obj.id]) {
        const p = pending[obj.id]; delete pending[obj.id]; clearTimeout(p.t);
        obj.ok ? p.resolve(obj.result) : p.reject(new Error(obj.error || 'Error en Excel'));
      }
    });
  }

  // --- lado del panel de Excel ---
  let dlg = null;
  const floatSupported = () => {
    try { return !!(window.Office && Office.context && Office.context.requirements && Office.context.requirements.isSetSupported('DialogApi', '1.2')); }
    catch (e) { return false; }
  };
  function openFloat() {
    if (dlg) return;
    const url = location.origin + location.pathname + '?mode=float';
    Office.context.ui.displayDialogAsync(url, { height: 86, width: 30, displayInIframe: false }, (r) => {
      if (r.status === Office.AsyncResultStatus.Failed) { toast('No se pudo abrir la ventana flotante: ' + esc(r.error.message), 'err'); return; }
      dlg = r.value;
      $('#floatCover').hidden = false;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => receiveParts(arg.message, handleFloatRequest));
      dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { dlg = null; $('#floatCover').hidden = true; });
    });
  }
  function closeFloat() { if (dlg) { try { dlg.close(); } catch (e) { /* */ } } dlg = null; $('#floatCover').hidden = true; }
  async function handleFloatRequest(obj) {
    if (obj.type === 'dock') { closeFloat(); return; }
    if (obj.type === 'pref') { S.cfg.float = !!obj.value; persist(); return; }
    if (obj.type !== 'req') return;
    let res;
    try { res = { type: 'res', id: obj.id, ok: true, result: await XL[obj.op](...obj.args) }; }
    catch (e) { res = { type: 'res', id: obj.id, ok: false, error: e && e.message ? e.message : String(e) }; }
    if (dlg) sendParts(res, (msg) => dlg.messageChild(msg));
  }

  const X = () => (S.mode === 'float' ? REMOTE : S.inExcel ? XL : DEMO);

  /* ------------------------------------------------------------------ *
   *  Guardado de archivos: carpeta elegida / Guardar como / Descargas
   * ------------------------------------------------------------------ */
  const canPickDir = typeof window.showDirectoryPicker === 'function';
  const canSaveAs = typeof window.showSaveFilePicker === 'function';

  const IDB = {
    open() {
      return new Promise((res, rej) => {
        const r = indexedDB.open('geokmz', 1);
        r.onupgradeneeded = () => r.result.createObjectStore('kv');
        r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
      });
    },
    async get(k) { const db = await this.open(); return new Promise(res => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(null); }); },
    async set(k, v) { const db = await this.open(); return new Promise(res => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').put(v, k); tx.oncomplete = () => res(); tx.onerror = () => res(); }); },
    async del(k) { const db = await this.open(); return new Promise(res => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').delete(k); tx.oncomplete = () => res(); tx.onerror = () => res(); }); }
  };

  function renderDest() {
    $$('[data-dest]').forEach(box => {
      let title, subtitle;
      if (S.dir) { title = S.dir.name; subtitle = 'Carpeta de destino'; }
      else if (canSaveAs) { title = 'Se preguntará al guardar'; subtitle = 'Se abrirá el cuadro «Guardar como»'; }
      else { title = 'Carpeta Descargas'; subtitle = 'Este Excel no permite elegir carpeta'; }
      box.innerHTML = `<i data-i="folder"></i><div class="txt"><b title="${esc(title)}">${esc(title)}</b><span>${esc(subtitle)}</span></div>` +
        (canPickDir ? `<button class="btn ghost sm" data-act="pick">${S.dir ? 'Cambiar' : 'Elegir carpeta'}</button>` : '') +
        (S.dir ? `<button class="icon-btn" data-act="clear" title="Quitar carpeta"><i data-i="x"></i></button>` : '');
      paintIcons(box);
      const p = $('[data-act=pick]', box); if (p) p.onclick = () => guard(pickDir);
      const c = $('[data-act=clear]', box); if (c) c.onclick = async () => { S.dir = null; try { await IDB.del('dir'); } catch (e) { /* */ } renderDest(); };
    });
  }
  async function pickDir() {
    const h = await window.showDirectoryPicker({ id: 'geokmz', mode: 'readwrite', startIn: S.dir || 'documents' });
    S.dir = h;
    try { await IDB.set('dir', h); } catch (e) { /* */ }
    renderDest();
    toast(`Carpeta de destino: <b>${esc(h.name)}</b>`);
  }
  async function dirReady() {
    if (!S.dir) return false;
    try {
      const o = { mode: 'readwrite' };
      if ((await S.dir.queryPermission(o)) === 'granted') return true;
      return (await S.dir.requestPermission(o)) === 'granted';
    } catch (e) { return false; }
  }
  async function exists(dir, name) {
    try { await dir.getFileHandle(name); return true; } catch (e) { return false; }
  }
  async function saveBytes(bytes, fileName, opts) {
    const o = opts || {};
    const blob = new Blob([bytes], { type: 'application/vnd.google-earth.kmz' });
    if (S.dir && (await dirReady())) {
      let name = fileName;
      if (await exists(S.dir, name)) {
        const a = o.overwrite || await ask(`Ya existe <b>${esc(name)}</b> en <b>${esc(S.dir.name)}</b>.`,
          [{ v: 'cancel', t: 'Cancelar' }, { v: 'copy', t: 'Guardar copia' }, { v: 'replace', t: 'Reemplazar', primary: true }]);
        if (a === 'cancel') return null;
        if (a === 'copy') {
          const b = name.replace(/\.kmz$/i, ''); let k = 2;
          while (await exists(S.dir, `${b}_${k}.kmz`)) k++;
          name = `${b}_${k}.kmz`;
        }
      }
      const fh = await S.dir.getFileHandle(name, { create: true });
      const w = await fh.createWritable(); await w.write(blob); await w.close();
      return `${S.dir.name}\\${name}`;
    }
    if (canSaveAs && !o.noDialog) {
      try {
        const fh = await window.showSaveFilePicker({
          suggestedName: fileName, id: 'geokmz-save',
          types: [{ description: 'Google Earth (KMZ)', accept: { 'application/vnd.google-earth.kmz': ['.kmz'] } }]
        });
        const w = await fh.createWritable(); await w.write(blob); await w.close();
        return fh.name;
      } catch (e) {
        if (e.name === 'AbortError') throw e;
        console.warn('Guardar como no disponible, se descarga', e);
      }
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = fileName; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 5000);
    return `Descargas\\${fileName}`;
  }

  /** SVG → PNG con canvas (para incrustar en el KMZ) */
  function renderIcon(svg, size) {
    return new Promise((res, rej) => {
      const url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
      const img = new Image();
      img.onload = () => {
        const c = document.createElement('canvas'); c.width = c.height = size;
        c.getContext('2d').drawImage(img, 0, 0, size, size);
        URL.revokeObjectURL(url);
        c.toBlob(b => b ? b.arrayBuffer().then(ab => res(new Uint8Array(ab))) : rej(new Error('No se pudo crear el PNG')), 'image/png');
      };
      img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('No se pudo dibujar el ícono')); };
      img.src = url;
    });
  }

  /* ------------------------------------------------------------------ *
   *  Pestañas
   * ------------------------------------------------------------------ */
  function showTab(name) {
    $$('.tab').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
    $$('.pane').forEach(p => p.classList.toggle('active', p.id === 'tab-' + name));
  }

  /* ================================================================== *
   *  EXPORTAR: Excel → KMZ
   * ================================================================== */
  async function refreshSources() {
    const sel = $('#srcSelect'); const cur = sel.value;
    const list = await X().listSources();
    sel.innerHTML = '<option value="__sel">Selección actual de la hoja</option>' +
      list.map(o => `<option value="${esc(o.value)}">${esc(o.label)}</option>`).join('');
    if ([...sel.options].some(o => o.value === cur)) sel.value = cur;
  }

  async function readExcel() {
    busy('Leyendo datos de Excel…');
    const src = $('#srcSelect').value;
    const r = await X().read(src);
    idle();
    if (!r.values.length) throw new Error('El rango está vacío.');
    const mode = $('#hdrMode').value;
    S.cfg.hdrMode = mode; persist();
    const D = K.detectTable(r.values, r.text, mode);
    const sheet = (r.address.split('!')[0] || '').replace(/^'|'$/g, '');
    const rowNumbers = D.rowIndex.map(i => r.rowIndex + i + 1);
    const headers = D.headers.map((h, j) => /^Columna \d+$/.test(h) ? `Columna ${colLetter(r.colIndex + j)}` : h);
    S.table = { headers, short: D.short, rows: D.rows, text: D.text, rowNumbers, address: r.address, sheet, src, colIndex: r.colIndex };
    S.include = new Map(); S.warnAck = false;
    const hdrTxt = D.headerRows.length
      ? `encabezado en fila${D.headerRows.length > 1 ? 's' : ''} ${D.headerRows.map(i => r.rowIndex + i + 1).join('–')}`
      : 'sin encabezado';
    const dataTxt = rowNumbers.length ? `datos en filas ${rowNumbers[0]}–${rowNumbers[rowNumbers.length - 1]}` : 'sin datos';
    $('#readInfo').innerHTML = `<b>${esc(r.address)}</b> · ${D.rows.length} fila(s) · ${headers.length} columna(s)<br>` +
      `${esc(hdrTxt)} · ${esc(dataTxt)}` + (r.note ? `<br>${esc(r.note)}` : '');
    $('#sumSource').textContent = `${D.rows.length} filas · ${r.address.split('!').pop()}`;
    setupColumns();
    if (!$('#fileName').value) {
      const base = src.startsWith('t:') || src.startsWith('n:') ? src.slice(2) : (sheet || 'Calicatas');
      $('#fileName').value = K.safeFileName(base, 'Calicatas');
      if (!$('#docName').value) $('#docName').value = base;
    }
    ['#cardColumns', '#cardCRS'].forEach(x => { $(x).hidden = false; });
    $('#cadGroup').value = '';
    applyDest();
    $('#cardSource').classList.add('collapsed');
    recompute();
    if (S.photoIndex) matchPhotos();
    toast(`${D.rows.length} fila(s) leídas de <b>${esc(r.address)}</b>`);
  }

  function fillSelect(sel, headers, val, optional) {
    sel.innerHTML = (optional ? '<option value="-1">— ninguna —</option>' : '') +
      headers.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join('');
    sel.value = String(val);
    if (sel.value === '' || sel.selectedIndex < 0) sel.value = optional ? '-1' : '0';
  }

  const CAT_ALT = /\b(tipo|categoria|clase|estado|grupo|tramo|sector|calificacion|resultado|prospeccion)\b/;
  function mappedCols(m) { return [m.name, m.x, m.y, m.z, m.category, m.description].filter(i => i >= 0); }
  function freeCols(m) { const u = mappedCols(m || currentMap()); return S.table.headers.map((_, i) => i).filter(i => !u.includes(i)); }

  /** Asigna las columnas libres a «calicata» o «estrato» según su contenido */
  function autoAssign() {
    const m = currentMap();
    const free = freeCols(m);
    if (S.group) {
      S.extra = new Set(free.filter(i => S.levels[i] === 'calicata'));
      S.strata = new Set(free.filter(i => S.levels[i] === 'estrato'));
    } else {
      S.extra = new Set(free.filter(i => S.levels[i] !== 'empty'));
      S.strata = new Set();
    }
  }
  function analyzeGroups() {
    const nameCol = +$('#mapName').value;
    S.an = nameCol >= 0 ? K.analyzeColumns(S.table, nameCol) : { groups: S.table.rows.length, rows: S.table.rows.length, multi: 0, levels: S.table.headers.map(() => 'calicata'), grouped: false };
    S.levels = S.an.levels;
  }

  function setupColumns() {
    const H = S.table.headers;
    const det = K.detectColumns(H, { short: S.table.short, rows: S.table.rows });
    const m = det.mapping;
    fillSelect($('#mapName'), H, m.name, true);
    fillSelect($('#mapX'), H, m.x >= 0 ? m.x : Math.min(1, H.length - 1), false);
    fillSelect($('#mapY'), H, m.y >= 0 ? m.y : Math.min(2, H.length - 1), false);
    fillSelect($('#mapZ'), H, m.z, true);
    fillSelect($('#mapCategory'), H, m.category, true);
    fillSelect($('#mapDesc'), H, m.description, true);
    if (det.geographic) { S.cfg.crsId = 'GEO'; $('#crsSelect').value = 'GEO'; }
    analyzeGroups();
    S.group = !!S.an.grouped;
    $('#chkGroup').checked = S.group;
    if (S.group) {
      // en tablas por estrato, la categoría y la descripción deben ser de la calicata (no del estrato)
      if (m.category >= 0 && S.levels[m.category] === 'estrato') {
        const used = [m.name, m.x, m.y, m.z, m.description];
        const alt = H.findIndex((h, i) => !used.includes(i) && S.levels[i] === 'calicata' && CAT_ALT.test(K.nameKey(h).replace(/[^a-z]/g, ' ')));
        $('#mapCategory').value = String(alt);
      }
      if (m.description >= 0 && S.levels[m.description] === 'estrato') $('#mapDesc').value = '-1';
    }
    autoAssign();
    renderChips();
    if (+$('#mapCategory').value >= 0) setMode('category');
    const ok = m.name >= 0 && m.x >= 0 && m.y >= 0;
    $('#cardColumns').classList.toggle('collapsed', ok && !S.group);
  }

  function renderGroupInfo() {
    const box = $('#groupInfo');
    if (!S.table || !S.an) { box.innerHTML = ''; return; }
    const a = S.an;
    if (S.group) {
      box.innerHTML = `<b>${a.rows}</b> fila(s) → <b>${a.groups}</b> calicata(s)` + (a.multi ? ` · ${a.multi} con varios estratos` : '') +
        (a.orphans ? ` · ${a.orphans} fila(s) sin calicata al inicio` : '') + '. Las filas sin nombre (celdas combinadas) se suman a la calicata de arriba.';
    } else {
      box.innerHTML = a.multi ? `Hay <b>${a.multi}</b> nombre(s) repetidos: si cada fila es un estrato, activa esta opción.` : 'Cada fila es un punto.';
    }
    $('#strataBox').hidden = !S.group;
  }

  function renderColSummary() {
    if (!S.table) return;
    const H = S.table.headers, m = currentMap();
    const item = (lbl, i) => i >= 0 ? `<span>${lbl}: <b>${esc(H[i])}</b></span>` : '';
    const geo = $('#crsSelect').value === 'GEO';
    const extra = m.extra.length, strat = m.strata.length;
    $('#colSummary').innerHTML = item('Nombre', m.name) + item(geo ? 'Lon' : 'Este', m.x) + item(geo ? 'Lat' : 'Norte', m.y) +
      item('Cota', m.z) + item('Categoría', m.category) + item('Descripción', m.description) +
      (extra ? `<span>+ <b>${extra}</b> dato(s) de la calicata</span>` : '') +
      (S.group ? `<span>Estratos: <b>${strat}</b> columna(s)</span>` : '') + `<span>Clic en «Columnas» para editar</span>`;
    $('#sumColumns').textContent = S.group && S.an ? `${S.an.groups} calicatas · ${S.an.rows} filas` : `${H.length} columnas`;
    renderGroupInfo();
  }

  function renderChips() {
    const H = S.table.headers;
    const free = freeCols();
    [...S.extra].forEach(i => { if (!free.includes(i)) S.extra.delete(i); });
    [...S.strata].forEach(i => { if (!free.includes(i)) S.strata.delete(i); });
    renderColSummary();
    const draw = (boxSel, set, other) => {
      const box = $(boxSel);
      box.innerHTML = free.length ? free.map(i => `<span class="chip ${set.has(i) ? 'on' : ''}" data-idx="${i}" title="${esc(H[i])}${S.group && S.levels[i] === 'estrato' ? ' · cambia entre estratos' : ''}">${esc(H[i])}</span>`).join('')
        : '<span class="hint">No hay más columnas.</span>';
      $$('.chip', box).forEach(c => c.onclick = () => {
        const i = +c.dataset.idx;
        if (set.has(i)) set.delete(i); else { set.add(i); other.delete(i); }
        renderChips(); recompute(true);
      });
    };
    draw('#extraChips', S.extra, S.strata);
    if (S.group) draw('#strataChips', S.strata, S.extra);
  }

  function currentMap() {
    return {
      name: +$('#mapName').value, x: +$('#mapX').value, y: +$('#mapY').value, z: +$('#mapZ').value,
      category: +$('#mapCategory').value, description: +$('#mapDesc').value,
      extra: [...(S.extra || [])].sort((a, b) => a - b),
      strata: S.group ? [...(S.strata || [])].sort((a, b) => a - b) : []
    };
  }

  function recompute(quiet) {
    if (!S.table) return;
    const crs = $('#crsSelect').value;
    S.cfg.crsId = crs; persist();
    const geo = crs === 'GEO';
    $('#lblX span').firstChild.nodeValue = geo ? 'Longitud ' : 'Este (X) ';
    $('#lblY span').firstChild.nodeValue = geo ? 'Latitud ' : 'Norte (Y) ';
    const map = currentMap();
    map.extra = map.extra.filter(i => ![map.z, map.category, map.description].includes(i));
    S.prep = K.preparePoints(S.table, map, crs, { group: S.group });
    S.check = K.checkPoints(S.prep.points, crs, { dupTol: +$('#dupTol').value });
    ensureCats();
    renderValidation();
    renderReview();
    if (!quiet) renderCatTable();
    renderColSummary();
    drawExport();
    if (S.photoIndex) matchPhotos();
    if (S.cfg.dest === 'cad') renderCadNumHint();
  }

  /** ¿La calicata va en el KMZ? (las que tienen error quedan fuera salvo que se marquen) */
  const isIncluded = (p) => { const k = K.nameKey(p.name) + '@' + p.row; return S.include.has(k) ? S.include.get(k) : p.status !== 'err'; };
  const setIncluded = (p, v) => { S.include.set(K.nameKey(p.name) + '@' + p.row, v); };
  function exportPoints() { return S.prep ? S.prep.points.filter(isIncluded) : []; }

  function renderValidation() {
    const p = S.prep, box = $('#validation'), c = S.check.counts;
    const n = p.points.length, inc = exportPoints().length;
    const unit = S.group ? 'calicata(s)' : 'punto(s)';
    let h = '';
    if (n) {
      h += `<div class="vmsg ok">${ICO.ok}<div><b>${n}</b> ${unit} · ${esc(K.getCRS(S.cfg.crsId).label)}` +
        (S.group ? ` · ${S.table.rows.length} filas` : '') + `<br><b>${c.ok}</b> sin observaciones` +
        (c.warn ? ` · <b>${c.warn}</b> con advertencias` : '') + (c.err ? ` · <b>${c.err}</b> con error` : '') +
        `<br>Irán al KMZ: <b>${inc}</b> de ${n}</div></div>`;
    }
    if (S.check.dupPairs) h += `<div class="vmsg warn">${ICO.warn}<div><b>${S.check.dupPairs}</b> par(es) de calicatas distintas con la misma coordenada.</div></div>`;
    p.warnings.forEach(w => { h += `<div class="vmsg warn">${ICO.warn}<div>${esc(w)}</div></div>`; });
    if (p.errors.length) {
      h += `<div class="vmsg err">${ICO.err}<div><b>${p.errors.length}</b> fila(s) o calicata(s) omitidas<details><summary>Ver detalle</summary><ul>` +
        p.errors.slice(0, 40).map(e => `<li>Fila ${e.row}${e.name ? ' (' + esc(e.name) + ')' : ''}: ${esc(e.msg)}</li>`).join('') +
        (p.errors.length > 40 ? `<li>… y ${p.errors.length - 40} más</li>` : '') + '</ul></details></div></div>';
    }
    if (!n) h += `<div class="vmsg err">${ICO.err}<div>No hay puntos válidos. Revisa las columnas de coordenadas.</div></div>`;
    box.innerHTML = h;
    $('#btnExport').disabled = !inc;
    $('#btnExport').innerHTML = `<i>${ICO.kmzOut}</i> Generar KMZ` + (inc ? ` (${inc} ${S.group ? 'calicatas' : 'puntos'})` : '');
    $('#sumCRS').textContent = `${K.getCRS(S.cfg.crsId).label} · ${inc}/${n}` + (c.err || c.warn ? ` · ${c.err + c.warn} obs.` : '');
  }

  function renderReview() {
    const box = $('#reviewList');
    const pts = S.prep ? S.prep.points : [];
    $('#reviewBox').hidden = !pts.length;
    if (!pts.length) { box.innerHTML = ''; return; }
    const all = S.cfg.revFilter === 'all';
    const list = pts.map((p, i) => ({ p, i })).filter(({ p }) => all || p.status !== 'ok' || !isIncluded(p));
    if (!list.length) { box.innerHTML = `<div class="rv-empty">${ICO.ok} Todas las coordenadas están bien. Usa «Todas» para ver la lista completa.</div>`; return; }
    const ico = { ok: ICO.ok, warn: ICO.warn, err: ICO.err };
    box.innerHTML = list.slice(0, 400).map(({ p, i }) => {
      const meta = [p.strata ? `${p.strata.rows.length} estrato(s)` : '', p.rows.length > 1 ? `filas ${p.rows[0]}–${p.rows[p.rows.length - 1]}` : `fila ${p.row}`,
        S.cfg.crsId === 'GEO' ? `${K.esc(p.lat.toFixed(6))}, ${K.esc(p.lon.toFixed(6))}` : `E ${p.x.toFixed(2)} · N ${p.y.toFixed(2)}`].filter(Boolean).join(' · ');
      return `<div class="rv ${isIncluded(p) ? '' : 'off'}" data-i="${i}"><input type="checkbox" ${isIncluded(p) ? 'checked' : ''} title="Incluir en el KMZ">` +
        `<span class="st ${p.status}">${ico[p.status]}</span><div><span class="nm" title="Ir a sus filas en Excel">${esc(p.name)}</span><span class="meta">${esc(meta)}</span>` +
        (p.issues.length ? `<ul>${p.issues.map(x => `<li class="${x.level}">${esc(x.msg)}</li>`).join('')}</ul>` : '') + '</div></div>';
    }).join('') + (list.length > 400 ? `<div class="rv-empty">… y ${list.length - 400} más</div>` : '');
    $$('.rv', box).forEach(row => {
      const p = pts[+row.dataset.i];
      $('input', row).onchange = (e) => { setIncluded(p, e.target.checked); row.classList.toggle('off', !e.target.checked); renderValidation(); if (S.photoIndex) matchPhotos(); if (S.cfg.dest === 'cad') renderCadNumHint(); };
      $('.nm', row).onclick = () => guard(() => gotoRows(p));
    });
  }
  async function gotoRows(p) {
    const r0 = Math.min(...p.rows), r1 = Math.max(...p.rows);
    await X().select(S.table.sheet, r0, r1, S.table.colIndex || 0, S.table.headers.length);
  }

  function styleOf(p) {
    if (S.cfg.mode === 'category') {
      const c = S.cfg.cats[p.category];
      if (c) return c;
    }
    return { icon: S.cfg.icon, color: S.cfg.color };
  }

  function drawExport() {
    const box = $('#sumSym'); if (!box) return;
    if (S.cfg.mode === 'single') box.innerHTML = `${K.iconSVG(S.cfg.icon, S.cfg.color, 16)} ${esc(K.ICONS[S.cfg.icon].label)}`;
    else box.textContent = 'Por categoría';
    box.querySelectorAll('svg').forEach(x => { x.style.verticalAlign = 'middle'; });
  }

  /* ---------- simbología ---------- */
  function setMode(mode) {
    S.cfg.mode = mode; persist();
    $$('#symMode button').forEach(b => b.classList.toggle('on', b.dataset.v === mode));
    $('#symSingle').hidden = mode !== 'single';
    $('#symCategory').hidden = mode !== 'category';
    renderCatTable(); drawExport();
  }

  function renderIconGrid() {
    $('#iconGrid').innerHTML = Object.entries(K.ICONS).map(([k, v]) =>
      `<button data-k="${k}" title="${esc(v.label)}" class="${k === S.cfg.icon ? 'on' : ''}">${K.iconSVG(k, S.cfg.color, 30)}</button>`).join('');
    $$('#iconGrid button').forEach(b => b.onclick = () => { S.cfg.icon = b.dataset.k; persist(); renderIconGrid(); drawExport(); });
  }
  function renderSwatches() {
    const box = $('#swatches');
    const cur = S.cfg.color.toLowerCase();
    box.innerHTML = K.PALETTE.map(c => `<span class="sw ${c.toLowerCase() === cur ? 'on' : ''}" data-c="${c}" style="background:${c}" title="${c}"></span>`).join('') +
      `<span class="color-pair" title="Cualquier color"><input type="color" id="customColor" value="${S.cfg.color}">` +
      `<input type="text" id="customHex" class="hex" maxlength="7" value="${S.cfg.color.toUpperCase()}"></span>`;
    const setC = (c, redraw) => { S.cfg.color = c; persist(); renderIconGrid(); drawExport(); if (redraw) renderSwatches(); };
    $$('.sw', box).forEach(x => x.onclick = () => setC(x.dataset.c, true));
    $('#customColor').oninput = (e) => { $('#customHex').value = e.target.value.toUpperCase(); setC(e.target.value); };
    $('#customColor').onchange = () => renderSwatches();
    $('#customHex').onchange = (e) => {
      const v = normHex(e.target.value);
      if (v) setC(v, true); else { toast('Color no válido. Usa el formato #RRGGBB', 'warn'); e.target.value = S.cfg.color.toUpperCase(); }
    };
  }
  function normHex(v) {
    let h = String(v || '').trim().replace(/^#?/, '#');
    if (/^#[0-9a-f]{3}$/i.test(h)) h = '#' + h.slice(1).split('').map(c => c + c).join('');
    return /^#[0-9a-f]{6}$/i.test(h) ? h.toLowerCase() : null;
  }

  function ensureCats() {
    if (!S.prep) return;
    const cats = K.categoriesOf(S.prep.points);
    cats.forEach((c, i) => {
      if (!S.cfg.cats[c.value]) {
        const sample = S.prep.points.find(p => p.category === c.value);
        S.cfg.cats[c.value] = {
          icon: K.guessIcon(c.value) || (sample && K.guessIcon(sample.name)) || S.cfg.icon,
          color: K.guessColor(c.value, i)
        };
      }
    });
    persist();
  }

  function renderCatTable() {
    const box = $('#catTable');
    if (!S.prep) { box.innerHTML = ''; return; }
    if (+$('#mapCategory').value < 0) {
      box.innerHTML = '<div class="cat-empty">Selecciona una columna de <b>Categoría</b> (p. ej. Tipo, Clasificación o Tramo) en el paso 2.</div>';
      return;
    }
    const cats = K.categoriesOf(S.prep.points);
    const opts = Object.entries(K.ICONS).map(([k, v]) => `<option value="${k}">${esc(v.label)}</option>`).join('');
    box.innerHTML = cats.map((c, i) => {
      const st = S.cfg.cats[c.value];
      return `<div class="cat-row" data-idx="${i}"><span class="ic">${K.iconSVG(st.icon, st.color, 28)}</span>` +
        `<span class="nm" title="${esc(c.value)}">${esc(c.value)}<small>${c.count} ${S.group ? 'calicata(s)' : 'punto(s)'}</small></span>` +
        `<select>${opts}</select><input type="color" value="${st.color}"></div>`;
    }).join('');
    $$('.cat-row', box).forEach(row => {
      const c = cats[+row.dataset.idx];
      const st = S.cfg.cats[c.value];
      const sel = $('select', row), col = $('input', row);
      sel.value = st.icon;
      const upd = () => {
        S.cfg.cats[c.value] = { icon: sel.value, color: col.value }; persist();
        $('.ic', row).innerHTML = K.iconSVG(sel.value, col.value, 28);
        drawExport();
      };
      sel.onchange = upd; col.oninput = upd;
    });
  }

  function applyPreset(kind) {
    if (!S.prep) return;
    const cats = K.categoriesOf(S.prep.points);
    const sem = [K.SEMAFORO.verde, K.SEMAFORO.ambar, K.SEMAFORO.rojo];
    cats.forEach((c, i) => {
      const cur = S.cfg.cats[c.value] || {};
      const sample = S.prep.points.find(p => p.category === c.value);
      const autoIcon = K.guessIcon(c.value) || (sample && K.guessIcon(sample.name)) || cur.icon || S.cfg.icon;
      if (kind === 'auto') S.cfg.cats[c.value] = { icon: autoIcon, color: K.PALETTE[i % K.PALETTE.length] };
      if (kind === 'morado') S.cfg.cats[c.value] = { icon: cur.icon || autoIcon, color: K.BRAND };
      if (kind === 'semaforo') {
        const g = K.guessColor(c.value, i);
        S.cfg.cats[c.value] = { icon: cur.icon || autoIcon, color: sem.includes(g) ? g : sem[i % 3] };
      }
    });
    persist(); renderCatTable(); drawExport();
  }

  function symConfig(extra) {
    return Object.assign({
      mode: S.cfg.mode, icon: S.cfg.icon, color: S.cfg.color, categories: S.cfg.cats,
      scale: S.cfg.scale, labels: S.cfg.labels, labelColor: S.cfg.labelColor, labelScale: S.cfg.labelScale,
      useZ: S.cfg.useZ, folders: $('#chkFolders').checked, crsId: S.cfg.crsId, brand: K.BRAND,
      docName: $('#docName').value.trim() || $('#fileName').value.trim() || 'Calicatas',
      folderName: S.table && S.table.src.length > 2 && S.table.src !== '__sel' ? S.table.src.slice(2) : 'Puntos'
    }, extra || {});
  }

  /* ---------- fotografías ---------- */
  const IMG_RX = /\.(jpe?g|png|webp|gif|bmp)$/i;
  const keyOf = (t) => String(t == null ? '' : t).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, '');
  function parsePhotoName(fileName) {
    const stem = fileName.replace(/\.[^.]+$/, '');
    const m = stem.match(/^(.*?)\s*_\s*(\d{1,3})$/);
    return m ? { base: m[1], idx: +m[2] } : { base: stem, idx: 0 };
  }
  /** entries: [{name, get: () => Promise<File>}] */
  function indexPhotos(entries, label) {
    const idx = new Map();
    let heic = 0;
    entries.forEach(e => {
      if (/\.(heic|heif)$/i.test(e.name)) { heic++; return; }
      if (!IMG_RX.test(e.name)) return;
      const { base, idx: n } = parsePhotoName(e.name);
      const k = keyOf(base);
      if (!idx.has(k)) idx.set(k, []);
      idx.get(k).push(Object.assign({ n }, e));
    });
    idx.forEach(list => list.sort((a, b) => a.n - b.n || a.name.localeCompare(b.name)));
    S.photoIndex = idx; S.photoSrc = label; S.photoHeic = heic;
    S.photoTotal = [...idx.values()].reduce((a, l) => a + l.length, 0);
    matchPhotos();
  }
  async function walkDir(dir, depth, out) {
    for await (const [name, h] of dir.entries()) {
      if (h.kind === 'file') out.push({ name, get: () => h.getFile() });
      else if (depth < 2) await walkDir(h, depth + 1, out);
    }
    return out;
  }
  async function pickPhotoDir() {
    if (typeof window.showDirectoryPicker === 'function') {
      const d = await window.showDirectoryPicker({ id: 'geokmz-fotos', mode: 'read' });
      busy('Buscando fotos…');
      const list = await walkDir(d, 0, []);
      idle();
      indexPhotos(list, d.name);
    } else {
      $('#dirPhotos').click();
    }
  }
  function photosFor(p) { return S.photoIndex ? (S.photoIndex.get(keyOf(p.name)) || []) : []; }
  function matchPhotos() {
    const box = $('#photoStatus');
    if (!S.photoIndex) { box.innerHTML = ''; $('#sumPhotos').textContent = ''; return; }
    const pts = exportPoints();
    const withP = pts.filter(p => photosFor(p).length);
    const without = pts.filter(p => !photosFor(p).length);
    const used = withP.reduce((a, p) => a + photosFor(p).length, 0);
    let h = `<div class="vmsg ok">${ICO.ok}<div><b>${esc(S.photoSrc)}</b>: ${S.photoTotal} foto(s) · ` +
      `<b>${withP.length}</b> de ${pts.length} ${S.group ? 'calicata(s)' : 'punto(s)'} con foto · ${used} foto(s) se incluirán</div></div>`;
    if (without.length && pts.length) {
      h += `<div class="vmsg warn">${ICO.warn}<div>${without.length} ${S.group ? 'calicata(s)' : 'punto(s)'} sin foto<details><summary>Ver</summary>` +
        `<ul class="photo-list">${without.slice(0, 80).map(p => `<li>${esc(p.name)}</li>`).join('')}</ul></details></div></div>`;
    }
    if (S.photoHeic) h += `<div class="vmsg warn">${ICO.warn}<div>${S.photoHeic} foto(s) HEIC no se pueden incluir; guárdalas como JPG.</div></div>`;
    box.innerHTML = h;
    $('#sumPhotos').textContent = `${withP.length}/${pts.length} con foto`;
  }
  async function photoBytes(file, reduce) {
    if (!reduce && /\.(jpe?g|png)$/i.test(file.name)) {
      return { bytes: new Uint8Array(await file.arrayBuffer()), ext: file.name.match(/\.(jpe?g|png)$/i)[1].toLowerCase().replace('jpeg', 'jpg') };
    }
    const bmp = await createImageBitmap(file);
    const max = reduce ? 1280 : 4096;
    const k = Math.min(1, max / Math.max(bmp.width, bmp.height));
    const c = document.createElement('canvas');
    c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height);
    bmp.close && bmp.close();
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.82));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), ext: 'jpg' };
  }
  /** Devuelve {points (con .photos), files} para incrustar en el KMZ */
  async function attachPhotos(points) {
    if (!$('#chkPhotos').checked || !S.photoIndex) return { points, files: {} };
    const files = {}, out = [];
    const reduce = $('#chkPhotoReduce').checked, width = +$('#photoWidth').value;
    let n = 0;
    const total = points.reduce((a, p) => a + photosFor(p).length, 0);
    for (const p of points) {
      const list = photosFor(p);
      if (!list.length) { out.push(p); continue; }
      const photos = [];
      for (const [k, ph] of list.entries()) {
        busy(`Procesando fotos… ${++n}/${total}`);
        try {
          const { bytes, ext } = await photoBytes(await ph.get(), reduce);
          const href = `files/fotos/${K.safeFileName(p.name, 'punto').replace(/\s+/g, '_')}_${k + 1}.${ext}`;
          files[href] = bytes;
          photos.push({ href, label: ph.name, width });
        } catch (e) { console.warn('Foto omitida', ph.name, e); }
      }
      out.push(Object.assign({}, p, { photos }));
    }
    return { points: out, files };
  }

  /* ================================================================== *
   *  EXPORTAR → CIVIL 3D (enlace con GeoCAD por carpeta compartida)
   * ================================================================== */
  const CAD_SYMS = [
    { id: 'circulo_x', name: 'Círculo con equis', b: 'x', f: 'c' },
    { id: 'circulo_cruz', name: 'Círculo con cruz', b: '+', f: 'c' },
    { id: 'circulo_punto', name: 'Círculo con punto', b: '.', f: 'c' },
    { id: 'circulo', name: 'Círculo', b: '', f: 'c' },
    { id: 'cuadro_x', name: 'Cuadrado con equis', b: 'x', f: 's' },
    { id: 'cuadro_cruz', name: 'Cuadrado con cruz', b: '+', f: 's' },
    { id: 'cuadro', name: 'Cuadrado', b: '', f: 's' },
    { id: 'circulo_cuadro_x', name: 'Círculo y cuadrado con equis', b: 'x', f: 'cs' },
    { id: 'x', name: 'Equis', b: 'x', f: '' },
    { id: 'cruz', name: 'Cruz', b: '+', f: '' },
    { id: 'punto', name: 'Punto', b: '.', f: '' }
  ];
  const LWS = [[-3, 'Por defecto'], [0, '0.00 mm'], [0.05, '0.05 mm'], [0.09, '0.09 mm'], [0.13, '0.13 mm'], [0.15, '0.15 mm'], [0.18, '0.18 mm'],
    [0.2, '0.20 mm'], [0.25, '0.25 mm'], [0.3, '0.30 mm'], [0.35, '0.35 mm'], [0.4, '0.40 mm'], [0.5, '0.50 mm'], [0.6, '0.60 mm'],
    [0.7, '0.70 mm'], [0.8, '0.80 mm'], [1, '1.00 mm'], [1.2, '1.20 mm'], [1.4, '1.40 mm'], [2, '2.00 mm']];
  const LTS = [['Continuous', 'Continua'], ['DASHED', 'Discontinua (DASHED)'], ['HIDDEN', 'Oculta (HIDDEN)'], ['CENTER', 'Eje (CENTER)'],
    ['DASHDOT', 'Trazo y punto (DASHDOT)'], ['DOT', 'Puntos (DOT)'], ['PHANTOM', 'Fantasma (PHANTOM)'], ['BORDER', 'Borde (BORDER)']];

  function cadSymSVG(id, size, color) {
    const s = CAD_SYMS.find(x => x.id === id) || CAD_SYMS[0];
    const c = color || '#4B2E83', w = 2.2;
    let g = '';
    if (s.f.includes('s')) g += `<rect x="5" y="5" width="22" height="22" fill="none" stroke="${c}" stroke-width="${w}"/>`;
    if (s.f.includes('c')) g += `<circle cx="16" cy="16" r="${s.f === 'cs' ? 9 : 11}" fill="none" stroke="${c}" stroke-width="${w}"/>`;
    if (s.b === 'x') g += `<path d="M8 8 24 24M24 8 8 24" stroke="${c}" stroke-width="${w}" stroke-linecap="round"/>`;
    if (s.b === '+') g += `<path d="M16 5v22M5 16h22" stroke="${c}" stroke-width="${w}" stroke-linecap="round"/>`;
    if (s.b === '.') g += `<circle cx="16" cy="16" r="2.6" fill="${c}"/>`;
    return `<svg viewBox="0 0 32 32" width="${size}" height="${size}">${g}</svg>`;
  }

  function cadCfg() {
    const d = DEF.cadLayers;
    S.cfg.cadLayers = S.cfg.cadLayers || JSON.parse(JSON.stringify(d));
    ['pts', 'txt'].forEach(k => {
      const L = S.cfg.cadLayers[k] = S.cfg.cadLayers[k] || {};
      Object.keys(d[k]).forEach(key => { if (L[key] === undefined || L[key] === null || L[key] === '') L[key] = d[k][key]; });
    });
    return S.cfg;
  }

  function setDest(v) {
    S.cfg.dest = v === 'cad' ? 'cad' : 'kmz'; persist();
    $$('#expDest button').forEach(b => b.classList.toggle('on', b.dataset.v === S.cfg.dest));
    applyDest();
  }
  function applyDest() {
    const cad = S.cfg.dest === 'cad', has = !!S.table;
    $('#cardSym').hidden = !has || cad;
    $('#cardPhotos').hidden = !has || cad;
    $('#cardSave').hidden = !has || cad;
    $('#cardCad').hidden = !has || !cad;
    $('#sumSource').title = '';
    if (cad) { renderCad(); startCadPoll(); } else stopCadPoll();
  }

  function renderCad() {
    const c = cadCfg();
    $$('#cadType button').forEach(b => b.classList.toggle('on', b.dataset.v === c.cadType));
    $('#lblGroup').hidden = c.cadType !== 'cogo';
    $('#cadSym').innerHTML = CAD_SYMS.map(s => `<button data-k="${s.id}" title="${esc(s.name)}" class="${s.id === c.cadSym ? 'on' : ''}">${cadSymSVG(s.id, 26, c.cadLayers.pts.color === '#000000' ? '#23212A' : c.cadLayers.pts.color)}</button>`).join('');
    $$('#cadSym button').forEach(b => b.onclick = () => { S.cfg.cadSym = b.dataset.k; persist(); renderCad(); });
    $('#cadSize').value = c.cadSize; $('#cadTextH').value = c.cadTextH;
    $$('#cardCad .layer').forEach(box => {
      const L = c.cadLayers[box.dataset.layer];
      const nm = $('.lnm', box), col = $('.lcol', box), lw = $('.llw', box), lt = $('.llt', box);
      if (!lw.options.length) {
        lw.innerHTML = LWS.map(([v, t]) => `<option value="${v}">${t}</option>`).join('');
        lt.innerHTML = LTS.map(([v, t]) => `<option value="${v}">${t}</option>`).join('');
      }
      nm.value = L.name; col.value = L.color; lw.value = String(L.lw); lt.value = L.lt;
      const upd = () => {
        L.name = nm.value.trim() || (box.dataset.layer === 'pts' ? 'GEOKMZ-CALICATAS' : 'GEOKMZ-TEXTO');
        L.color = col.value; L.lw = +lw.value; L.lt = lt.value; persist();
        if (box.dataset.layer === 'pts') renderCadSymOnly();
      };
      nm.onchange = upd; col.oninput = upd; lw.onchange = upd; lt.onchange = upd;
    });
    if (!$('#cadGroup').value) $('#cadGroup').value = defaultCadName();
    renderCadNumHint();
    renderCadLink();
  }
  function renderCadSymOnly() {
    const c = cadCfg(), col = c.cadLayers.pts.color === '#000000' ? '#23212A' : c.cadLayers.pts.color;
    $$('#cadSym button').forEach(b => { b.innerHTML = cadSymSVG(b.dataset.k, 26, col); });
  }
  function defaultCadName() {
    const t = S.table;
    const base = $('#docName').value.trim() || $('#fileName').value.trim() ||
      (t && (t.src.startsWith('t:') || t.src.startsWith('n:')) ? t.src.slice(2) : (t && t.sheet) || 'Calicatas');
    return base;
  }
  function renderCadNumHint() {
    const n = exportPoints().length;
    const unit = S.group ? 'calicatas' : 'puntos';
    $('#cadNumHint').innerHTML = n ? `Se enviarán <b>${n}</b> ${unit}, numerados del <b>1</b> al <b>${n}</b>, con su descripción tal cual (p. ej. <b>${esc(exportPoints()[0].name)}</b>). Sin cota → 0.` : 'No hay puntos para enviar.';
    $('#btnCadSend').disabled = !n; $('#btnCadFile').disabled = !n;
    $('#sumCad').textContent = n ? `${n} ${unit}` : '';
  }

  /* ---------- carpeta de enlace ---------- */
  const ESTADO = 'geocad_estado.json';
  // Carpeta de enlace de GeoCAD 1.3.1+: oculta (ProgramData) y fuera de Documentos/Escritorio
  const RUTA_ENLACE = 'C:\\ProgramData\\Autodesk\\GeoCAD\\Enlace';
  const AYUDA_RUTA = `Pulsa «Elegir carpeta», escribe <b>${RUTA_ENLACE}</b> en la casilla <i>Carpeta</i> y pulsa <i>Seleccionar carpeta</i> (es una carpeta oculta que crea GeoCAD al abrir Civil 3D).`;
  S.cad = { dir: null, perm: 'none', estado: null, timer: null };
  async function cadPerm(request) {
    const d = S.cad.dir; if (!d) return 'none';
    try {
      let p = await d.queryPermission({ mode: 'readwrite' });
      if (p !== 'granted' && request) p = await d.requestPermission({ mode: 'readwrite' });
      return p;
    } catch (e) { return 'denied'; }
  }
  async function pickCadDir() {
    if (typeof window.showDirectoryPicker !== 'function') throw new Error('Este Excel no permite elegir carpetas. Usa «Guardar archivo para GEOPUNTOS».');
    const d = await window.showDirectoryPicker({ id: 'geokmz-civil3d', mode: 'readwrite', startIn: 'documents' });
    S.cad.dir = d;
    try { await IDB.set('cadDir', d); } catch (e) { /* */ }
    await refreshEstado();
    if (!S.cad.estado) toast(`Carpeta <b>${esc(d.name)}</b> elegida, pero GeoCAD no está escribiendo allí. La carpeta correcta es <b>${RUTA_ENLACE}</b> (comando GEOENLACE en Civil 3D la muestra).`, 'warn', 10000);
  }
  async function readJSON(name) {
    const fh = await S.cad.dir.getFileHandle(name);
    const f = await fh.getFile();
    return { data: JSON.parse(await f.text()), mtime: f.lastModified };
  }
  async function refreshEstado() {
    S.cad.perm = await cadPerm(false);
    if (S.cad.perm !== 'granted') { S.cad.estado = null; renderCadLink(); return; }
    try {
      const { data } = await readJSON(ESTADO);
      const t = Date.parse(data.latido || '');
      data.vivo = isFinite(t) && (Date.now() - t) < 30000;
      S.cad.estado = data;
    } catch (e) { S.cad.estado = null; }
    renderCadLink();
  }
  function startCadPoll() { if (!S.cad.timer) { refreshEstado(); S.cad.timer = setInterval(() => { if (!document.hidden) refreshEstado(); }, 4000); } }
  function stopCadPoll() { if (S.cad.timer) { clearInterval(S.cad.timer); S.cad.timer = null; } }

  function renderCadLink() {
    const box = $('#cadLink'); if (!box) return;
    const e = S.cad.estado, d = S.cad.dir;
    let cls = '', title, sub, btn;
    if (!d) { title = 'Sin carpeta de enlace'; sub = AYUDA_RUTA; btn = 'Elegir carpeta'; }
    else if (S.cad.perm !== 'granted') { cls = 'warn'; title = d.name; sub = 'Excel necesita permiso para usar la carpeta.'; btn = 'Permitir'; }
    else if (e && e.vivo) {
      cls = 'ok'; title = `Conectado · ${esc(e.producto || 'Civil 3D')}`;
      sub = `${esc(d.name)} · GeoCAD ${esc(e.version || '')} · ${e.dibujos ? e.dibujos.length : 0} dibujo(s) abierto(s)`; btn = 'Cambiar';
    } else if (e) { cls = 'warn'; title = 'Civil 3D no responde'; sub = `${esc(d.name)} · ábrelo (con GeoCAD) para enviar.`; btn = 'Cambiar'; }
    else { cls = 'warn'; title = 'Civil 3D cerrado o carpeta equivocada'; sub = `Carpeta «${esc(d.name)}» sin señal de GeoCAD. Abre Civil 3D o elige <b>${RUTA_ENLACE}</b>.`; btn = 'Cambiar'; }
    box.className = 'link-box ' + cls;
    box.innerHTML = `<span class="dot"></span><div class="txt"><b>${title}</b>${sub}</div><button class="btn ghost sm" id="btnCadDir">${btn}</button>`;
    $('#btnCadDir').onclick = () => guard(async () => {
      if (S.cad.dir && S.cad.perm !== 'granted') { await cadPerm(true); await refreshEstado(); }
      else await pickCadDir();
    });
    renderCadTargets();
  }

  function renderCadTargets() {
    const sel = $('#cadTarget'); if (!sel) return;
    const cur = sel.value || S.cfg.cadTarget || 'activo';
    const e = S.cad.estado && S.cad.estado.vivo ? S.cad.estado : null;
    const act = e && e.dibujos ? e.dibujos.find(x => x.activo) : null;
    let h = `<option value="activo">Dibujo activo${act ? ': ' + esc(act.nombre) : ''}</option>`;
    if (e && e.dibujos) e.dibujos.filter(x => !x.activo).forEach(x => { h += `<option value="abierto|${esc(x.ruta)}">Abierto: ${esc(x.nombre)}</option>`; });
    h += '<option value="archivo">Buscar archivo DWG… (se elige en Civil 3D)</option>';
    sel.innerHTML = h;
    sel.value = [...sel.options].some(o => o.value === cur) ? cur : 'activo';
    const sys = act && act.sistema ? act.sistema : '';
    sel.title = sys;
  }

  /* ---------- pedido ---------- */
  function buildPedido(destino) {
    const c = cadCfg();
    const pts = exportPoints();
    if (!pts.length) throw new Error('No hay puntos para enviar.');
    const crs = S.cfg.crsId;
    let sistema = K.getCRS(crs).label, crsId = crs, conv = null;
    if (crs === 'GEO') {
      const lon = pts.map(p => p.lon).sort((a, b) => a - b)[pts.length >> 1];
      const zone = K.zoneFromLon(lon);
      crsId = `WGS84_${zone}S`; sistema = `WGS 84 / UTM ${zone}S (convertido de geográficas)`;
      conv = (p) => K.toUTM(p.lon, p.lat, 'AUTO', zone);
    }
    const L = (k) => ({ nombre: c.cadLayers[k].name, color: c.cadLayers[k].color, grosor: c.cadLayers[k].lw, tipoLinea: c.cadLayers[k].lt });
    const id = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14) + '_' + Math.random().toString(36).slice(2, 6);
    return {
      id, origen: 'GeoKMZ ' + K.VERSION, tipo: c.cadType, destino,
      nombre: ($('#cadGroup').value.trim() || defaultCadName()),
      sistema, crsId, simbolo: c.cadSym,
      tamano: Math.max(0.01, +$('#cadSize').value || 1), alturaTexto: Math.max(0.01, +$('#cadTextH').value || 1),
      capaPuntos: L('pts'), capaTexto: L('txt'), estiloTexto: 'Arial',
      puntos: pts.map((p, i) => {
        const u = conv ? conv(p) : { e: p.x, n: p.y };
        return { n: i + 1, este: +u.e.toFixed(4), norte: +u.n.toFixed(4), cota: p.z == null ? 0 : +(+p.z).toFixed(3), desc: p.name };
      })
    };
  }
  function targetDestino() {
    const v = $('#cadTarget').value || 'activo';
    S.cfg.cadTarget = v.startsWith('abierto|') ? 'activo' : v; persist();
    if (v.startsWith('abierto|')) return { modo: 'abierto', dibujo: v.slice(8) };
    return { modo: v === 'archivo' ? 'archivo' : 'activo' };
  }
  async function confirmObs() {
    const obs = exportPoints().filter(p => p.status !== 'ok');
    if (!obs.length || S.warnAck) return true;
    const errN = obs.filter(p => p.status === 'err').length;
    const a = await ask(`<b>${obs.length}</b> ${S.group ? 'calicata(s)' : 'punto(s)'} incluidas tienen observaciones` +
      (errN ? ` (<b>${errN}</b> con error)` : '') + ` en sus coordenadas:<br><span class="hint">${obs.slice(0, 8).map(p => esc(p.name)).join(', ')}${obs.length > 8 ? '…' : ''}</span>`,
      [{ v: 'rev', t: 'Revisar' }, { v: 'go', t: 'Continuar', primary: true }]);
    if (a !== 'go') { const c = $('#cardCRS'); c.classList.remove('collapsed'); c.scrollIntoView({ behavior: 'smooth' }); S.cfg.revFilter = 'obs'; renderReview(); return false; }
    S.warnAck = true; return true;
  }

  async function doCadSend() {
    if (!S.cad.dir) { await pickCadDir(); if (!S.cad.dir) return; }
    if ((await cadPerm(true)) !== 'granted') throw new Error('Sin permiso para usar la carpeta de enlace.');
    await refreshEstado();
    if (!(await confirmObs())) return;
    if (!S.cad.estado || !S.cad.estado.vivo) {
      const a = await ask('<b>Civil 3D no responde</b> en la carpeta de enlace.<br>Abre Civil 3D 2027 (con GeoCAD) y vuelve a intentar. Si envías ahora, el pedido quedará en la carpeta y se insertará cuando Civil 3D lo lea (hasta 30 min).',
        [{ v: 'no', t: 'Cancelar' }, { v: 'yes', t: 'Enviar igual', primary: true }]);
      if (a !== 'yes') return;
    }
    const destino = targetDestino();
    const ped = buildPedido(destino);
    const fname = `pedido_${ped.id}.json`;
    // Se escribe con otro nombre y luego se renombra: así GeoCAD nunca ve un pedido a medias
    // y no hay carrera si lo procesa (y lo borra) justo al cerrarse el archivo.
    let closeErr = null;
    const tmpName = `envio_${ped.id}.tmp`;
    const fh = await S.cad.dir.getFileHandle(typeof FileSystemFileHandle !== 'undefined' && 'move' in FileSystemFileHandle.prototype ? tmpName : fname, { create: true });
    const w = await fh.createWritable();
    await w.write(JSON.stringify(ped, null, 1));
    try { await w.close(); } catch (e) { closeErr = e; }
    if (fh.name === tmpName) {
      try { await fh.move(fname); }
      catch (e) {
        // Sin renombrar: copiar al nombre final
        try {
          const fh2 = await S.cad.dir.getFileHandle(fname, { create: true });
          const w2 = await fh2.createWritable(); await w2.write(JSON.stringify(ped, null, 1));
          try { await w2.close(); } catch (e2) { closeErr = e2; }
          try { await S.cad.dir.removeEntry(tmpName); } catch (e3) { /* */ }
        } catch (e4) { throw e4; }
      }
    }
    $('#cadResult').innerHTML = '';
    busy(destino.modo === 'archivo' ? 'Elige el dibujo en Civil 3D…' : 'Enviando a Civil 3D…');
    const limit = Date.now() + (destino.modo === 'archivo' ? 300000 : 90000);
    let resp = null;
    while (Date.now() < limit) {
      await new Promise(r => setTimeout(r, 700));
      try { resp = (await readJSON(`respuesta_${ped.id}.json`)).data; break; } catch (e) { /* aún no */ }
    }
    idle();
    if (!resp && closeErr) throw new Error('No se pudo escribir el pedido en la carpeta de enlace: ' + (closeErr.message || closeErr));
    if (!resp) {
      $('#cadResult').innerHTML = `<div class="vmsg warn">${ICO.warn}<div>Civil 3D no respondió todavía. El pedido sigue en la carpeta y se insertará cuando Civil 3D esté libre (no debe tener un comando en curso).</div></div>`;
      return;
    }
    try { await S.cad.dir.removeEntry(`respuesta_${ped.id}.json`); } catch (e) { /* */ }
    showCadResult(resp);
    refreshEstado();
  }
  function showCadResult(r) {
    const av = (r.avisos || []).map(a => `<li>${esc(a)}</li>`).join('');
    const rango = r.primerNumero ? ` · números ${r.primerNumero}–${r.ultimoNumero}` : '';
    $('#cadResult').innerHTML = r.ok
      ? `<div class="vmsg ok">${ICO.ok}<div><b>${esc(r.mensaje || 'Listo')}</b>${esc(rango)}${av ? `<ul>${av}</ul>` : ''}</div></div>`
      : `<div class="vmsg err">${ICO.err}<div><b>No se insertaron los puntos.</b> ${esc(r.mensaje || '')}${av ? `<ul>${av}</ul>` : ''}</div></div>`;
    toast(r.ok ? esc(r.mensaje || 'Puntos insertados en Civil 3D') : 'Civil 3D: ' + esc(r.mensaje || 'error'), r.ok ? 'ok' : 'err', 7000);
  }
  async function doCadFile() {
    if (!(await confirmObs())) return;
    const ped = buildPedido({ modo: 'activo' });
    const bytes = new TextEncoder().encode(JSON.stringify(ped, null, 1));
    const name = K.safeFileName(ped.nombre, 'Calicatas') + '.geokmz.json';
    const where = await saveBytes(bytes, name);
    if (where) toast(`Archivo guardado: <b>${esc(where)}</b>. En Civil 3D usa <b>GEOPUNTOS</b> (pestaña GeoCAD › Importar puntos).`, 'ok', 8000);
  }

  async function doExport() {
    const pts0 = exportPoints();
    if (!pts0.length) throw new Error('No hay puntos válidos para exportar.');
    const obs = pts0.filter(p => p.status !== 'ok');
    if (obs.length && !S.warnAck) {
      const errN = obs.filter(p => p.status === 'err').length;
      const a = await ask(`<b>${obs.length}</b> ${S.group ? 'calicata(s)' : 'punto(s)'} incluidas tienen observaciones` +
        (errN ? ` (<b>${errN}</b> con error)` : '') + ` en sus coordenadas:<br><span class="hint">${obs.slice(0, 8).map(p => esc(p.name)).join(', ')}${obs.length > 8 ? '…' : ''}</span>`,
        [{ v: 'rev', t: 'Revisar' }, { v: 'go', t: 'Generar igual', primary: true }]);
      if (a !== 'go') { const c = $('#cardCRS'); c.classList.remove('collapsed'); c.scrollIntoView({ behavior: 'smooth' }); S.cfg.revFilter = 'obs'; renderReview(); return; }
      S.warnAck = true;
    }
    const base = K.safeFileName($('#fileName').value.replace(/\.kmz$/i, ''), 'Calicatas');
    const split = $('#chkSplit').checked && +$('#mapCategory').value >= 0;
    if (split && !S.dir && canPickDir) {
      const a = await ask('Para guardar <b>un KMZ por categoría</b> elige primero la carpeta de destino.',
        [{ v: 'no', t: 'Cancelar' }, { v: 'yes', t: 'Elegir carpeta', primary: true }]);
      if (a !== 'yes') return;
      await pickDir();
    }
    if (S.dir) await dirReady();
    busy('Generando KMZ…');
    const saved = [];
    const ph = await attachPhotos(pts0);
    busy('Generando KMZ…');
    if (split) {
      const cats = K.categoriesOf(ph.points);
      for (const c of cats) {
        const pts = ph.points.filter(p => p.category === c.value);
        const sym = symConfig({ docName: `${symConfig().docName} – ${c.value}`, folders: false, folderName: c.value });
        const files = {};
        pts.forEach(p => (p.photos || []).forEach(f => { files[f.href] = ph.files[f.href]; }));
        const { bytes } = await K.buildPointsKMZ(pts, sym, renderIcon, files);
        const where = await saveBytes(bytes, `${base}_${K.safeFileName(c.value, 'sin_categoria')}.kmz`, { noDialog: !!S.dir });
        if (where) saved.push(where);
      }
    } else {
      const { bytes } = await K.buildPointsKMZ(ph.points, symConfig(), renderIcon, ph.files);
      const where = await saveBytes(bytes, `${base}.kmz`);
      if (where) saved.push(where);
    }
    idle();
    if (saved.length) {
      toast(saved.length === 1 ? `KMZ guardado: <b>${esc(saved[0])}</b>` :
        `${saved.length} KMZ guardados en <b>${esc(S.dir ? S.dir.name : 'Descargas')}</b>`, 'ok', 6000);
    }
  }

  async function excelAsSource() {
    if (!S.table) await readExcel();
    if (!exportPoints().length) throw new Error('No hay puntos válidos en la selección.');
    const ph = await attachPhotos(exportPoints());
    busy('Preparando capa de Excel…');
    const sym = symConfig();
    const { kml, icons } = K.buildPointsKML(ph.points, sym);
    const files = Object.assign({}, ph.files);
    for (const ic of icons) if (!files[ic.href]) files[ic.href] = await renderIcon(K.iconSVG(ic.icon, ic.color, 64), 64);
    const parsed = K.parseKML(kml);
    idle();
    return { kind: 'excel', label: sym.docName, kmlText: kml, kmlPath: 'doc.kml', files, features: parsed.features };
  }

  /* ================================================================== *
   *  LEER KMZ: KMZ → Excel
   * ================================================================== */
  async function loadFiles(fileList) {
    const out = [];
    for (const f of fileList) {
      if (!/\.(kmz|kml)$/i.test(f.name)) { toast(`${esc(f.name)}: solo se aceptan .kmz o .kml`, 'warn'); continue; }
      busy(`Leyendo ${f.name}…`);
      const r = await K.readKMZ(new Uint8Array(await f.arrayBuffer()), f.name);
      out.push(r);
    }
    idle();
    return out;
  }
  function counts(features) {
    const c = { 'Punto': 0, 'Línea': 0, 'Polígono': 0 };
    features.forEach(f => { c[f.type] = (c[f.type] || 0) + 1; });
    return c;
  }
  function srcIcon(s) {
    if (s.kind === 'excel') return 'table';
    const c = counts(s.features);
    return c['Polígono'] ? 'poly' : c['Línea'] ? 'line' : 'pt';
  }
  function metaText(s) {
    const c = counts(s.features);
    const parts = [];
    if (c['Punto']) parts.push(`${c['Punto']} punto(s)`);
    if (c['Línea']) parts.push(`${c['Línea']} línea(s)`);
    if (c['Polígono']) parts.push(`${c['Polígono']} polígono(s)`);
    return parts.join(' · ') || 'Sin geometrías';
  }

  function renderList(boxSel, arr, onChange, editable) {
    const box = $(boxSel);
    box.innerHTML = arr.map((s, i) => `<div class="src" data-idx="${i}"><span class="ic"><i data-i="${srcIcon(s)}"></i></span>` +
      `<div class="body">${editable ? `<input type="text" value="${esc(s.label || s.name)}" title="Nombre de la carpeta en el KMZ">` : `<b>${esc(s.name)}</b>`}` +
      `<div class="meta">${esc(metaText(s))}</div></div><div class="acts">` +
      (editable ? `<button data-a="up" title="Subir"><i data-i="up"></i></button><button data-a="down" title="Bajar"><i data-i="down"></i></button>` : '') +
      `<button data-a="del" class="del" title="Quitar"><i data-i="trash"></i></button></div></div>`).join('');
    paintIcons(box);
    $$('.src', box).forEach(row => {
      const i = +row.dataset.idx;
      const inp = $('input', row); if (inp) inp.oninput = () => { arr[i].label = inp.value; autoMergeName(); };
      $$('button', row).forEach(b => b.onclick = () => {
        const a = b.dataset.a;
        if (a === 'del') arr.splice(i, 1);
        if (a === 'up' && i > 0) [arr[i - 1], arr[i]] = [arr[i], arr[i - 1]];
        if (a === 'down' && i < arr.length - 1) [arr[i + 1], arr[i]] = [arr[i], arr[i + 1]];
        onChange();
      });
    });
  }

  function impOpts() {
    const types = {};
    $$('.impType').forEach(c => { types[c.value] = c.checked; });
    return { types, crsOut: $('#impCRS').value, vertexLayout: $('#vertexLayout').value, includeData: $('#chkImpData').checked, strataRows: $('#chkStrataRows').checked };
  }
  function refreshImport() {
    renderList('#importList', S.imports, refreshImport, false);
    $('#cardImpOpts').hidden = !S.imports.length;
    if (!S.imports.length) return;
    const all = [].concat(...S.imports.map(s => s.features));
    const c = counts(all);
    $('#cPt').textContent = c['Punto']; $('#cLn').textContent = c['Línea']; $('#cPg').textContent = c['Polígono'];
    renderPreview();
  }
  function renderPreview() {
    const T = K.featuresToTables(S.imports, impOpts());
    const show = ['N°', 'Nombre', 'Geometría', 'Este (m)', 'Norte (m)', 'Sistema UTM', 'Longitud / Perímetro (m)', 'Área (m²)', 'Longitud (°)', 'Latitud (°)', 'Carpeta'];
    const idx = show.map(h => T.head.indexOf(h)).filter(i => i >= 0);
    const iSt = T.head.indexOf('Estrato N°');
    const extra = iSt >= 0 ? T.head.map((h, i) => i).filter(i => i >= iSt).slice(0, 5)
      : T.head.map((h, i) => i).filter(i => i > T.head.indexOf('Descripción') && T.head.indexOf('Descripción') >= 0).slice(0, 4);
    const cols = idx.concat(extra);
    const fmtv = (v) => typeof v === 'number' ? (Number.isInteger(v) ? v : v.toFixed(3)) : v;
    $('#impPreview').innerHTML = T.rows.length ?
      `<table><tr>${cols.map(i => `<th>${esc(T.head[i])}</th>`).join('')}</tr>` +
      T.rows.slice(0, 12).map((r, k) => `<tr class="${T.kinds[k] === 'feature' && T.kinds.includes('vertex') ? 'feat' : ''}">${cols.map(i => `<td title="${esc(r[i])}">${esc(fmtv(r[i]))}</td>`).join('')}</tr>`).join('') +
      '</table>' : '<div class="cat-empty">No hay elementos del tipo seleccionado.</div>';
    $('#btnInsert').disabled = !T.rows.length;
    const nf = T.kinds.filter(k => k === 'feature').length, ne = T.elements || nf;
    $('#btnInsert').innerHTML = `<i>${ICO.table}</i> Insertar ${ne} elemento(s)` + (nf > ne ? ` · ${nf} filas (una por estrato)` : '') + (T.rows.length > nf ? ` + ${T.rows.length - nf} vértices` : '');
  }
  async function doInsert() {
    const o = impOpts();
    const T = K.featuresToTables(S.imports, o);
    if (!T.rows.length) throw new Error('No hay elementos para insertar.');
    const target = $('#impTarget .on').dataset.v;
    busy('Escribiendo en Excel…');
    const base = S.imports.length === 1 ? S.imports[0].name : 'KMZ combinados';
    const r = await X().write(base, T, { target });
    idle();
    const nf = T.kinds.filter(k => k === 'feature').length;
    toast(`${T.elements || nf} elemento(s) insertados en <b>${esc(r.sheet)}</b>` + (T.elements && nf > T.elements ? ` (${nf} filas, una por estrato)` : '') +
      (T.rows.length > nf ? ` con ${T.rows.length - nf} vértices debajo` : '') +
      (r.vertices ? ` y ${T.vrows.length} vértices en hoja aparte` : ''), 'ok', 6000);
  }

  /* ================================================================== *
   *  COMBINAR
   * ================================================================== */
  function refreshMerge() {
    renderList('#mergeList', S.merge, refreshMerge, true);
    $('#cardMergeOpts').hidden = !S.merge.length;
    autoMergeName();
  }
  function autoMergeName() {
    if (S.mergeNameTouched || !S.merge.length) return;
    const n = K.safeFileName(S.merge.map(s => s.label || s.name).slice(0, 3).join(' - '), 'Combinado').slice(0, 80);
    $('#mFileName').value = n;
    $('#mDocName').placeholder = n;
  }
  function addToMerge(src) {
    S.merge.push(Object.assign({ label: src.label || src.name }, src));
    refreshMerge();
  }
  async function doMerge() {
    if (!S.merge.length) throw new Error('Agrega al menos una capa.');
    if (S.dir) await dirReady();
    busy('Combinando capas…');
    const opts = {
      docName: $('#mDocName').value.trim() || $('#mFileName').value.trim() || 'KMZ combinado',
      restyle: {
        enabled: $('#chkRestyle').checked, polyColor: $('#polyColor').value, lineColor: $('#polyColor').value,
        polyAlpha: +$('#rAlpha').value, lineWidth: +$('#rWidth').value, applyLines: $('#chkLines').checked
      }
    };
    const { bytes } = await K.mergeToKMZ(S.merge, opts);
    const name = K.safeFileName($('#mFileName').value.replace(/\.kmz$/i, ''), 'Combinado') + '.kmz';
    const where = await saveBytes(bytes, name);
    idle();
    if (where) toast(`KMZ combinado guardado: <b>${esc(where)}</b>`, 'ok', 6000);
  }

  /* ================================================================== *
   *  Inicio
   * ================================================================== */
  function bindRange(rId, oId, key, fmt, after) {
    const r = $(rId), o = $(oId);
    r.value = S.cfg[key];
    const show = () => { o.textContent = fmt ? fmt(+r.value) : (+r.value).toFixed(1); };
    show();
    r.oninput = () => { S.cfg[key] = +r.value; persist(); show(); if (after) after(); };
  }

  function boot() {
    paintIcons();
    $('#ver').textContent = K.VERSION;
    const demo = !S.inExcel && S.mode !== 'float';
    $('#envBadge').hidden = !demo;
    if (demo) $('#envBadge').title = 'Fuera de Excel: datos de demostración';

    // Tarjetas plegables
    $$('.card h3').forEach(h => h.addEventListener('click', (e) => {
      if (e.target.closest('input,select,button,label')) return;
      h.parentElement.classList.toggle('collapsed');
    }));

    // Ventana flotante
    if (S.mode === 'float') {
      document.body.classList.add('floating');
      $('#btnDock').hidden = false;
      $('#btnDock').onclick = () => sendParts({ type: 'dock' }, (m) => Office.context.ui.messageParent(m));
      try { Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage); } catch (e) { console.error(e); }
      $('#floatPref').hidden = false;
      $('#chkFloatAlways').checked = !!S.cfg.float;
      $('#chkFloatAlways').onchange = (e) => { S.cfg.float = e.target.checked; persist(); sendParts({ type: 'pref', value: e.target.checked }, (m) => Office.context.ui.messageParent(m)); };
    } else if (S.inExcel && floatSupported()) {
      $('#btnFloat').hidden = false;
      $('#btnFloat').onclick = openFloat;
      $('#btnBackDock').onclick = closeFloat;
      $('#floatPref').hidden = false;
      $('#chkFloatAlways').checked = !!S.cfg.float;
      $('#chkFloatAlways').onchange = (e) => { S.cfg.float = e.target.checked; persist(); };
      if (S.cfg.float) setTimeout(openFloat, 300);
    }

    // Pestañas
    $$('.tab').forEach(b => b.onclick = () => showTab(b.dataset.tab));
    const t = new URLSearchParams(location.search).get('tab');
    if (t && $('#tab-' + t)) showTab(t);

    // Sistemas de coordenadas
    $('#crsSelect').innerHTML = K.CRS.map(c => `<option value="${c.id}">${esc(c.label)}</option>`).join('');
    $('#crsSelect').value = S.cfg.crsId;
    $('#impCRS').innerHTML = '<option value="AUTO">Automático – WGS 84 (zona según longitud)</option>' +
      K.CRS.filter(c => c.id !== 'GEO').map(c => `<option value="${c.id}">${esc(c.label)}</option>`).join('');
    $('#impCRS').value = S.cfg.impCRS;

    // Exportar
    $('#hdrMode').value = S.cfg.hdrMode || 'auto';
    $('#hdrMode').onchange = () => { if (S.table) guard(readExcel); };
    $('#btnExtraAll').onclick = () => { if (!S.table) return; autoAssign(); renderChips(); recompute(true); };
    $('#btnExtraNone').onclick = () => { S.extra = new Set(); S.strata = new Set(); renderChips(); recompute(true); };
    $('#chkGroup').onchange = (e) => { if (!S.table) return; S.group = e.target.checked; S.include = new Map(); S.warnAck = false; autoAssign(); renderChips(); recompute(); };
    $('#dupTol').value = String(S.cfg.dupTol ?? 1);
    $('#dupTol').onchange = (e) => { S.cfg.dupTol = +e.target.value; persist(); S.warnAck = false; recompute(true); };
    $$('#revFilter button').forEach(b => {
      b.classList.toggle('on', b.dataset.v === S.cfg.revFilter);
      b.onclick = () => { $$('#revFilter button').forEach(x => x.classList.toggle('on', x === b)); S.cfg.revFilter = b.dataset.v; persist(); renderReview(); };
    });

    // Fotografías
    $('#chkPhotos').checked = !!S.cfg.photos;
    $('#photoBox').hidden = !S.cfg.photos;
    $('#chkPhotos').onchange = (e) => { S.cfg.photos = e.target.checked; persist(); $('#photoBox').hidden = !e.target.checked; };
    $('#chkPhotoReduce').checked = S.cfg.photoReduce !== false;
    $('#chkPhotoReduce').onchange = (e) => { S.cfg.photoReduce = e.target.checked; persist(); };
    $('#photoWidth').value = String(S.cfg.photoWidth || 320);
    $('#photoWidth').onchange = (e) => { S.cfg.photoWidth = +e.target.value; persist(); };
    $('#btnPhotoDir').onclick = () => guard(pickPhotoDir);
    const fromInput = (files, label) => indexPhotos([...files].map(f => ({ name: f.name, get: async () => f })), label);
    $('#dirPhotos').onchange = (e) => { const f = e.target.files; if (f.length) fromInput(f, (f[0].webkitRelativePath || '').split('/')[0] || 'Carpeta'); e.target.value = ''; };
    $('#filePhotos').onchange = (e) => { if (e.target.files.length) fromInput(e.target.files, `${e.target.files.length} archivo(s)`); e.target.value = ''; };
    $('#btnRead').onclick = () => guard(readExcel);
    $('#btnRefreshSrc').onclick = () => guard(async () => { await refreshSources(); toast('Lista de tablas y nombres actualizada'); });
    ['#mapName', '#mapX', '#mapY', '#mapZ', '#mapCategory', '#mapDesc'].forEach(s => $(s).onchange = () => {
      const m = currentMap();
      [m.name, m.x, m.y, m.z, m.category, m.description].forEach(i => { S.extra.delete(i); S.strata.delete(i); });
      if (s === '#mapName') { analyzeGroups(); S.include = new Map(); if (S.group && !S.an.grouped && !S.an.multi) { /* mantiene la elección del usuario */ } autoAssign(); }
      S.warnAck = false;
      renderChips(); recompute();
      if (s === '#mapCategory' && m.category >= 0) setMode('category');
    });
    $('#crsSelect').onchange = () => recompute();
    $$('#symMode button').forEach(b => b.onclick = () => setMode(b.dataset.v));
    $$('[data-preset]').forEach(b => b.onclick = () => applyPreset(b.dataset.preset));
    bindRange('#rScale', '#oScale', 'scale', null, drawExport);
    bindRange('#rLabel', '#oLabel', 'labelScale');
    $('#chkLabels').checked = S.cfg.labels; $('#chkLabels').onchange = (e) => { S.cfg.labels = e.target.checked; persist(); };
    $('#labelColor').value = S.cfg.labelColor; $('#labelColor').oninput = (e) => { S.cfg.labelColor = e.target.value; persist(); };
    $('#chkUseZ').checked = S.cfg.useZ; $('#chkUseZ').onchange = (e) => { S.cfg.useZ = e.target.checked; persist(); };
    $('#chkFolders').checked = S.cfg.folders; $('#chkFolders').onchange = (e) => { S.cfg.folders = e.target.checked; persist(); };
    $('#chkSplit').checked = S.cfg.split; $('#chkSplit').onchange = (e) => { S.cfg.split = e.target.checked; persist(); };
    $('#btnExport').onclick = () => guard(doExport);
    $('#btnSendMerge').onclick = () => guard(async () => { addToMerge(await excelAsSource()); showTab('merge'); toast('Selección agregada a <b>Combinar</b>'); });
    renderIconGrid(); renderSwatches();
    $$('#symMode button').forEach(b => b.classList.toggle('on', b.dataset.v === S.cfg.mode));
    $('#symSingle').hidden = S.cfg.mode !== 'single'; $('#symCategory').hidden = S.cfg.mode !== 'category';

    // Leer KMZ
    const drop = $('#dropImport');
    $('#fileImport').onchange = (e) => guard(async () => { S.imports.push(...await loadFiles(e.target.files)); e.target.value = ''; refreshImport(); });
    ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => guard(async () => { S.imports.push(...await loadFiles(e.dataTransfer.files)); refreshImport(); }));
    $$('.impType').forEach(c => c.onchange = () => { renderPreview(); });
    $('#impCRS').onchange = (e) => { S.cfg.impCRS = e.target.value; persist(); renderPreview(); };
    $('#vertexLayout').value = S.cfg.vertexLayout || 'inline';
    $('#vertexLayout').onchange = (e) => { S.cfg.vertexLayout = e.target.value; persist(); renderPreview(); };
    $('#chkStrataRows').checked = S.cfg.impStrata !== false;
    $('#chkStrataRows').onchange = (e) => { S.cfg.impStrata = e.target.checked; persist(); renderPreview(); };
    $('#chkImpData').checked = S.cfg.impData; $('#chkImpData').onchange = (e) => { S.cfg.impData = e.target.checked; persist(); renderPreview(); };
    $$('#impTarget button').forEach(b => {
      b.classList.toggle('on', b.dataset.v === S.cfg.impTarget);
      b.onclick = () => { $$('#impTarget button').forEach(x => x.classList.toggle('on', x === b)); S.cfg.impTarget = b.dataset.v; persist(); };
    });
    $('#btnInsert').onclick = () => guard(doInsert);
    $('#btnImpToMerge').onclick = () => { S.imports.forEach(s => addToMerge(Object.assign({ kind: 'kmz', label: s.name }, s))); showTab('merge'); toast(`${S.imports.length} archivo(s) enviados a <b>Combinar</b>`); };

    // Combinar
    $('#btnMergeSel').onclick = () => guard(async () => { addToMerge(await excelAsSource()); });
    $('#fileMerge').onchange = (e) => guard(async () => {
      (await loadFiles(e.target.files)).forEach(s => addToMerge(Object.assign({ kind: 'kmz', label: s.name }, s)));
      e.target.value = '';
    });
    $('#chkRestyle').checked = S.cfg.restyle;
    $('#restyleBox').hidden = !S.cfg.restyle;
    $('#chkRestyle').onchange = (e) => { S.cfg.restyle = e.target.checked; persist(); $('#restyleBox').hidden = !e.target.checked; };
    $('#polyColor').value = S.cfg.polyColor; $('#polyHex').value = S.cfg.polyColor.toUpperCase();
    $('#polyColor').oninput = (e) => { S.cfg.polyColor = e.target.value; $('#polyHex').value = e.target.value.toUpperCase(); persist(); };
    $('#polyHex').onchange = (e) => { const v = normHex(e.target.value); if (v) { S.cfg.polyColor = v; $('#polyColor').value = v; persist(); } else e.target.value = S.cfg.polyColor.toUpperCase(); };
    bindRange('#rWidth', '#oWidth', 'lineWidth', v => v.toFixed(1));
    bindRange('#rAlpha', '#oAlpha', 'polyAlpha', v => Math.round(v * 100) + '%');
    $('#chkLines').checked = S.cfg.applyLines; $('#chkLines').onchange = (e) => { S.cfg.applyLines = e.target.checked; persist(); };
    $('#btnMerge').onclick = () => guard(doMerge);
    $('#mFileName').oninput = () => { S.mergeNameTouched = !!$('#mFileName').value.trim(); };

    // Destino: Google Earth o Civil 3D
    cadCfg();
    $$('#expDest button').forEach(b => { b.classList.toggle('on', b.dataset.v === S.cfg.dest); b.onclick = () => setDest(b.dataset.v); });
    $$('#cadType button').forEach(b => b.onclick = () => { S.cfg.cadType = b.dataset.v; persist(); renderCad(); });
    $('#cadSize').onchange = (e) => { S.cfg.cadSize = Math.max(0.01, +e.target.value || 1); persist(); };
    $('#cadTextH').onchange = (e) => { S.cfg.cadTextH = Math.max(0.01, +e.target.value || 1); persist(); };
    $('#btnCadSend').onclick = () => guard(doCadSend);
    $('#btnCadFile').onclick = () => guard(doCadFile);
    IDB.get('cadDir').then(h => { if (h) { S.cad.dir = h; if (S.cfg.dest === 'cad') refreshEstado(); } }).catch(() => { /* */ });
    applyDest();

    // Carpeta recordada
    renderDest();
    if (canPickDir) IDB.get('dir').then(h => { if (h) { S.dir = h; renderDest(); } }).catch(() => { /* */ });

    guard(refreshSources);
  }

  let booted = false;
  const start = (inExcel) => { if (booted) return; booted = true; S.inExcel = inExcel && S.mode !== 'float'; boot(); };
  if (window.Office && typeof Office.onReady === 'function') {
    Office.onReady(info => start(!!info && info.host === Office.HostType.Excel));
  } else {
    document.addEventListener('DOMContentLoaded', () => start(false));
    if (document.readyState !== 'loading') start(false);
  }
})();
