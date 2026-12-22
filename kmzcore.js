/*!
 * KMZCore — núcleo de conversión Excel ⇄ KML/KMZ
 * Complemento "GeoKMZ"
 * Funciona en el navegador (window.KMZCore) y en Node (module.exports).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('proj4'), require('jszip'), require('@xmldom/xmldom'));
  } else {
    root.KMZCore = factory(root.proj4, root.JSZip, null);
  }
})(typeof self !== 'undefined' ? self : this, function (proj4, JSZip, xmldom) {
  'use strict';

  const DOMParserC = xmldom ? xmldom.DOMParser : DOMParser;
  const XMLSerializerC = xmldom ? xmldom.XMLSerializer : XMLSerializer;
  const KML_NS = 'http://www.opengis.net/kml/2.2';
  const GX_NS = 'http://www.google.com/kml/ext/2.2';
  const BRAND = '#4B2E83';

  /* ------------------------------------------------------------------ *
   *  Sistemas de referencia
   * ------------------------------------------------------------------ */
  const WGS84 = '+proj=longlat +datum=WGS84 +no_defs';
  const CRS = [
    { id: 'WGS84_17S', label: 'WGS 84 / UTM 17S', zone: 17, datum: 'WGS84', proj: utmDef(17, 'WGS84') },
    { id: 'WGS84_18S', label: 'WGS 84 / UTM 18S', zone: 18, datum: 'WGS84', proj: utmDef(18, 'WGS84') },
    { id: 'WGS84_19S', label: 'WGS 84 / UTM 19S', zone: 19, datum: 'WGS84', proj: utmDef(19, 'WGS84') },
    { id: 'PSAD56_17S', label: 'PSAD 56 / UTM 17S', zone: 17, datum: 'PSAD56', proj: utmDef(17, 'PSAD56') },
    { id: 'PSAD56_18S', label: 'PSAD 56 / UTM 18S', zone: 18, datum: 'PSAD56', proj: utmDef(18, 'PSAD56') },
    { id: 'PSAD56_19S', label: 'PSAD 56 / UTM 19S', zone: 19, datum: 'PSAD56', proj: utmDef(19, 'PSAD56') },
    { id: 'GEO', label: 'Geográficas WGS 84 (Lat / Lon)', zone: null, datum: 'WGS84', proj: WGS84 }
  ];

  function utmDef(zone, datum, north) {
    const hemi = north ? '' : ' +south';
    if (datum === 'PSAD56') {
      return `+proj=utm +zone=${zone}${hemi} +ellps=intl +towgs84=-288,175,-376,0,0,0,0 +units=m +no_defs`;
    }
    return `+proj=utm +zone=${zone}${hemi} +datum=WGS84 +units=m +no_defs`;
  }
  function getCRS(id) { return CRS.find(c => c.id === id) || CRS[1]; }

  /** UTM (o geográficas) → [lon, lat] WGS84 */
  function toLonLat(x, y, crsId) {
    const c = getCRS(crsId);
    if (c.id === 'GEO') return [x, y]; // x = lon, y = lat
    return proj4(c.proj, WGS84, [x, y]);
  }
  function zoneFromLon(lon) { return Math.min(60, Math.max(1, Math.floor((lon + 180) / 6) + 1)); }
  /** [lon,lat] WGS84 → {e,n,zone,label}. crsId = 'AUTO' usa la zona de la longitud (WGS84). */
  function toUTM(lon, lat, crsId, forceZone) {
    let zone, datum = 'WGS84';
    if (!crsId || crsId === 'AUTO') { zone = forceZone || zoneFromLon(lon); }
    else { const c = getCRS(crsId); zone = c.zone || zoneFromLon(lon); datum = c.datum; }
    const north = lat >= 0 && (!crsId || crsId === 'AUTO');
    const [e, n] = proj4(WGS84, utmDef(zone, datum, north), [lon, lat]);
    return { e, n, zone, label: `${datum === 'PSAD56' ? 'PSAD56' : 'WGS84'} ${zone}${north ? 'N' : 'S'}` };
  }

  /* ------------------------------------------------------------------ *
   *  Utilidades
   * ------------------------------------------------------------------ */
  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }
  function cdata(s) { return '<![CDATA[' + String(s).replace(/]]>/g, ']]]]><![CDATA[>') + ']]>'; }
  function norm(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  }
  function isBlank(v) { return v === null || v === undefined || String(v).trim() === ''; }

  /** Número tolerante: "8 512 345,67", "8,512,345.67", "345.6", 345.6 */
  function parseNumber(v) {
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    if (isBlank(v)) return NaN;
    let s = String(v).trim().replace(/[\s  ']/g, '').replace(/m$/i, '');
    const hasC = s.includes(','), hasD = s.includes('.');
    if (hasC && hasD) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (hasC) {
      if (/^-?\d{1,3}(,\d{3}){2,}$/.test(s)) s = s.replace(/,/g, '');
      else s = s.replace(',', '.');
    }
    const n = Number(s);
    return isFinite(n) ? n : NaN;
  }

  /** Coordenada geográfica: decimal o GMS ("13°31'12.5\"S", "72 0 5 W") */
  function parseGeo(v) {
    if (typeof v === 'number') return v;
    if (isBlank(v)) return NaN;
    const s = String(v).trim().toUpperCase();
    const n = parseNumber(s);
    if (!isNaN(n)) return n;
    const neg = /[SWO]/.test(s) || /^-/.test(s);
    const parts = s.replace(/,/g, '.').match(/\d+(\.\d+)?/g);
    if (!parts) return NaN;
    const d = +parts[0], m = +(parts[1] || 0), sec = +(parts[2] || 0);
    const val = d + m / 60 + sec / 3600;
    return neg ? -val : val;
  }

  /** '#RRGGBB' + alfa(0-1) → 'aabbggrr' (formato KML) */
  function kmlColor(hex, alpha) {
    const h = String(hex || '#ffffff').replace('#', '');
    const r = h.substr(0, 2), g = h.substr(2, 2), b = h.substr(4, 2);
    const a = Math.round(Math.max(0, Math.min(1, alpha == null ? 1 : alpha)) * 255).toString(16).padStart(2, '0');
    return (a + b + g + r).toLowerCase();
  }
  /** 'aabbggrr' → {hex:'#rrggbb', alpha} */
  function fromKmlColor(c) {
    const s = String(c || '').trim();
    if (s.length !== 8) return null;
    return { hex: '#' + s.substr(6, 2) + s.substr(4, 2) + s.substr(2, 2), alpha: parseInt(s.substr(0, 2), 16) / 255 };
  }
  function shade(hex, pct) {
    const h = hex.replace('#', '');
    const f = (i) => {
      const v = parseInt(h.substr(i, 2), 16);
      const t = pct < 0 ? v * (1 + pct) : v + (255 - v) * pct;
      return Math.round(Math.max(0, Math.min(255, t))).toString(16).padStart(2, '0');
    };
    return '#' + f(0) + f(2) + f(4);
  }
  function safeFileName(s, fallback) {
    const r = String(s || '').normalize('NFC').replace(/[\\/:*?"<>|#&'%]+/g, ' ').replace(/\s+/g, ' ').trim();
    return r || fallback || 'archivo';
  }

  /* ------------------------------------------------------------------ *
   *  Íconos profesionales (SVG 64×64 → PNG en el KMZ)
   * ------------------------------------------------------------------ */
  const ICONS = {
    calicata:   { label: 'Calicata',              hot: [0.5, 0.5] },
    trinchera:  { label: 'Trinchera',             hot: [0.5, 0.5] },
    perforacion:{ label: 'Perforación / SPT',     hot: [0.5, 0.5] },
    dpl:        { label: 'DPL / DCP',             hot: [0.5, 0.5] },
    muestra:    { label: 'Muestra',               hot: [0.5, 0.5] },
    cantera:    { label: 'Cantera',               hot: [0.5, 0.5] },
    bm:         { label: 'BM / Punto de control', hot: [0.5, 0.5] },
    alerta:     { label: 'Alerta / Falla',        hot: [0.5, 0.5] },
    pin:        { label: 'Pin',                   hot: [0.5, 0.0] },
    circulo:    { label: 'Círculo',               hot: [0.5, 0.5] },
    estrella:   { label: 'Estrella',              hot: [0.5, 0.5] }
  };

  const HALO = {
    calicata: '<rect x="7" y="7" width="50" height="50" rx="9"/>',
    trinchera: '<rect x="3" y="15" width="58" height="34" rx="8"/>',
    perforacion: '<circle cx="32" cy="32" r="27"/>',
    dpl: '<path d="M4 9 H60 L32 60 Z" stroke-linejoin="round"/>',
    muestra: '<path d="M32 3 L61 32 L32 61 L3 32 Z" stroke-linejoin="round"/>',
    cantera: '<path d="M32 3 L57 17.5 V46.5 L32 61 L7 46.5 V17.5 Z" stroke-linejoin="round"/>',
    bm: '<path d="M32 3 L62 57 H2 Z" stroke-linejoin="round"/>',
    alerta: '<path d="M32 3 L62 57 H2 Z" stroke-linejoin="round"/>',
    pin: '<path d="M32 62 C26 52 9 38 9 24 A23 23 0 1 1 55 24 C55 38 38 52 32 62 Z"/>',
    circulo: '<circle cx="32" cy="32" r="25"/>',
    estrella: '<path d="M32 2 L40.5 21.5 L61.5 23.3 L45.6 37.2 L50.4 58 L32 47 L13.6 58 L18.4 37.2 L2.5 23.3 L23.5 21.5 Z" stroke-linejoin="round"/>'
  };

  function iconBody(type, c, dk) {
    switch (type) {
      case 'calicata':
        return `<rect x="13" y="13" width="38" height="38" rx="4" fill="#fff" stroke="${c}" stroke-width="5"/>
          <path d="M15.5 48.5 L48.5 15.5 V46 Q48.5 48.5 46 48.5 Z" fill="${c}"/>
          <rect x="13" y="13" width="38" height="38" rx="4" fill="none" stroke="${dk}" stroke-width="1"/>`;
      case 'trinchera':
        return `<rect x="8.5" y="20.5" width="47" height="23" rx="4" fill="#fff" stroke="${c}" stroke-width="5"/>
          <path d="M11 41 L53 23 V39 Q53 41 51 41 Z" fill="${c}"/>
          <rect x="8.5" y="20.5" width="47" height="23" rx="4" fill="none" stroke="${dk}" stroke-width="1"/>`;
      case 'perforacion':
        return `<circle cx="32" cy="32" r="20" fill="#fff" stroke="${c}" stroke-width="5"/>
          <path d="M32 32 V14.5 A17.5 17.5 0 0 1 49.5 32 Z" fill="${c}"/>
          <path d="M32 32 V49.5 A17.5 17.5 0 0 1 14.5 32 Z" fill="${c}"/>
          <circle cx="32" cy="32" r="22.5" fill="none" stroke="${dk}" stroke-width="1"/>`;
      case 'dpl':
        return `<path d="M13 14 H51 L32 50 Z" fill="${c}" stroke="${dk}" stroke-width="1.2" stroke-linejoin="round"/>
          <path d="M32 18 V32" stroke="#fff" stroke-width="3.6" stroke-linecap="round"/>
          <path d="M26.5 31 H37.5 L32 41 Z" fill="#fff" stroke="#fff" stroke-width="1" stroke-linejoin="round"/>
          <path d="M27 20 H37" stroke="#fff" stroke-width="3" stroke-linecap="round"/>`;
      case 'muestra':
        return `<path d="M32 10 L54 32 L32 54 L10 32 Z" fill="${c}" stroke="${dk}" stroke-width="1.2"/>
          <circle cx="32" cy="32" r="7" fill="#fff"/>`;
      case 'cantera':
        return `<path d="M32 9 L52 20.5 V43.5 L32 55 L12 43.5 V20.5 Z" fill="${c}" stroke="${dk}" stroke-width="1.2"/>
          <path d="M22 44 L42 24" stroke="#fff" stroke-width="3.6" stroke-linecap="round"/>
          <path d="M35 19 Q44 20 47 29" fill="none" stroke="#fff" stroke-width="3.6" stroke-linecap="round"/>
          <path d="M22 24 L42 44" stroke="#fff" stroke-width="3.6" stroke-linecap="round"/>
          <path d="M17 27 L27 17" stroke="#fff" stroke-width="6.5" stroke-linecap="round"/>`;
      case 'bm':
        return `<path d="M32 12 L54 51 H10 Z" fill="${c}" stroke="${dk}" stroke-width="1.2" stroke-linejoin="round"/>
          <circle cx="32" cy="38" r="7" fill="#fff"/><circle cx="32" cy="38" r="2.8" fill="${c}"/>`;
      case 'alerta':
        return `<path d="M32 12 L54 51 H10 Z" fill="${c}" stroke="${dk}" stroke-width="1.2" stroke-linejoin="round"/>
          <path d="M32 24 V38" stroke="#fff" stroke-width="5" stroke-linecap="round"/>
          <circle cx="32" cy="45" r="3" fill="#fff"/>`;
      case 'pin':
        return `<path d="M32 55 C27 47 14.5 36 14.5 24 A17.5 17.5 0 1 1 49.5 24 C49.5 36 37 47 32 55 Z" fill="${c}" stroke="${dk}" stroke-width="1.2"/>
          <circle cx="32" cy="24" r="7.5" fill="#fff"/>`;
      case 'circulo':
        return `<circle cx="32" cy="32" r="18.5" fill="${c}" stroke="${dk}" stroke-width="1.2"/>
          <circle cx="32" cy="32" r="6" fill="#fff"/>`;
      case 'estrella':
        return `<path d="M32 11 L37.6 24.4 L52 25.6 L41 35.1 L44.4 49.3 L32 41.7 L19.6 49.3 L23 35.1 L12 25.6 L26.4 24.4 Z" fill="${c}" stroke="${dk}" stroke-width="1.2" stroke-linejoin="round"/>`;
      default:
        return iconBody('circulo', c, dk);
    }
  }

  /** SVG del ícono. type ∈ ICONS, color '#RRGGBB'. */
  function iconSVG(type, color, size) {
    if (!ICONS[type]) type = 'circulo';
    const c = color || BRAND;
    const dk = shade(c, -0.45);
    const halo = HALO[type];
    const sz = size || 64;
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${sz}" height="${sz}" viewBox="0 0 64 64">` +
      `<g transform="translate(1.2 2)" fill="#000" fill-opacity=".32" stroke="none">${halo}</g>` +
      `<g fill="#fff" stroke="#1b1b1b" stroke-opacity=".35" stroke-width="1.4">${halo}</g>` +
      iconBody(type, c, dk) + `</svg>`;
  }

  /** Sugerencia de ícono según el texto (código o tipo) */
  function guessIcon(text) {
    const t = norm(text);
    if (/^c[-_ ]?\d|calicat/.test(t)) return 'calicata';
    if (/^t[-_ ]?\d|trinch/.test(t)) return 'trinchera';
    if (/^(p|sp|pt|bh)[-_ ]?\d|perfor|sondaj|sondeo|spt|diamant/.test(t)) return 'perforacion';
    if (/dpl|dcp|cono|penetrom/.test(t)) return 'dpl';
    if (/cant/.test(t)) return 'cantera';
    if (/^m[-_ ]?\d|muestr/.test(t)) return 'muestra';
    if (/^bm|hito|control|^pc[-_ ]?\d|geodes/.test(t)) return 'bm';
    if (/falla|desliz|alert|critic|huayco|erosion/.test(t)) return 'alerta';
    return null;
  }

  const PALETTE = ['#4B2E83', '#C0392B', '#2E86C1', '#27AE60', '#E67E22', '#8E44AD', '#16A085',
    '#D4AC0D', '#E84393', '#5D6D7E', '#1F618D', '#A04000', '#117864', '#6C3483'];
  const SEMAFORO = { verde: '#27AE60', ambar: '#F39C12', rojo: '#C0392B' };

  function guessColor(text, idx) {
    const t = norm(text);
    if (/verde|bueno|apto|green|^ok$|^a-1|^a-2-4|^a-2-6|^a-3/.test(t)) return SEMAFORO.verde;
    if (/ambar|amarill|regular|medio|^a-4/.test(t)) return SEMAFORO.ambar;
    if (/rojo|malo|no apto|critic|red|^a-5|^a-6|^a-7|^a-2-7|^a-2-5/.test(t)) return SEMAFORO.rojo;
    return PALETTE[idx % PALETTE.length];
  }

  /* ------------------------------------------------------------------ *
   *  Detección de columnas
   * ------------------------------------------------------------------ */
  const COLUMN_HINTS = {
    name: [/\bcalicatas?\b/, /\b(prospeccion|prospecciones|sondaje|perforacion|trinchera)\b/, /^(nombre|codigo|cod\.?|cod)\b/,
      /\b(nombre|codigo)\b/, /\bpuntos?\b/, /^(id|estacion|muestra)\b/, /^n[°o.]?$/, /\bitem\b/],
    x: [/^(este|east|easting)\b/, /\b(este|east|easting)\b/, /^(x|e)(\s*\(m\))?$/, /^coord(enada)?s?\s*(x|e)$/, /^(longitud|lon|lng|long)\b/],
    y: [/^(norte|north|northing)\b/, /\b(norte|north|northing)\b/, /^(y|n)(\s*\(m\))?$/, /^coord(enada)?s?\s*(y|n)$/, /^(latitud|lat)\b/],
    z: [/^(cota|elev|elevacion|altitud|altura|msnm)\b/, /\b(cota|elevacion|altitud|msnm)\b/, /^(z|h)(\s*\(m\))?$/],
    category: [/^(tipo|categoria|clase|clasificacion|estado|grupo|sucs|aashto|tramo|sector|calificacion|resultado)\b/,
      /\b(tipo|clasificacion|sucs|aashto|tramo)\b/],
    description: [/^(descripcion|observacion|observaciones|comentario|comentarios|nota|notas|obs\.?)\b/, /\b(descripcion|observacion)\b/]
  };

  function numOf(v) { const n = parseNumber(v); return isFinite(n) ? n : NaN; }
  function isCoordRow(row) {
    let utm = 0, geo = 0;
    row.forEach(v => {
      const n = numOf(v);
      if (isNaN(n)) return;
      if (Math.abs(n) >= 100000 && Math.abs(n) < 10000000) utm++;
      else if (Math.abs(n) <= 180 && /[.,]\d{3,}/.test(String(v)) ) geo++;
    });
    return utm >= 2 || geo >= 2 || (utm >= 1 && geo >= 1);
  }
  function rowBlank(row) { return row.every(isBlank); }
  function textCells(row) { return row.filter(v => !isBlank(v) && isNaN(numOf(v))).length; }

  /**
   * Detecta automáticamente filas de encabezado (1 a 4, combinadas) y filas de datos.
   * values/text: matrices de Excel. mode: 'auto' | 'first' | 'none'
   */
  function detectTable(values, text, mode) {
    const V = values, T = text || values;
    const nrow = V.length, ncol = nrow ? V[0].length : 0;
    let dataStart = 0, hdr = [];
    if (mode === 'first') { hdr = nrow ? [0] : []; dataStart = hdr.length; }
    else if (mode === 'none') { hdr = []; dataStart = 0; }
    else {
      dataStart = -1;
      for (let i = 0; i < nrow; i++) {
        if (!isCoordRow(V[i])) continue;
        // otra fila con coordenadas poco después (en tablas por estrato hay filas sin coordenadas entre medio)
        let more = i + 1 >= nrow;
        for (let k = i + 1; k < Math.min(nrow, i + 12) && !more; k++) more = isCoordRow(V[k]);
        if (!more) { more = true; for (let k = i + 12; k < nrow; k++) if (isCoordRow(V[k])) { more = false; break; } } // un solo punto en la tabla
        if (more) { dataStart = i; break; }
      }
      if (dataStart < 0) { dataStart = nrow > 1 ? 1 : 0; hdr = nrow > 1 ? [0] : []; }
      else {
        for (let i = dataStart - 1; i >= 0 && hdr.length < 4; i--) {
          if (rowBlank(V[i]) || isCoordRow(V[i])) break;
          if (textCells(T[i]) === 0) break;
          hdr.unshift(i);
        }
      }
    }
    // Nombres de columna: une las filas de encabezado (celdas combinadas → se propagan a la derecha)
    const parts = hdr.map((ri, k) => {
      const row = T[ri].map(v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim());
      if (k < hdr.length - 1) { // filas superiores: rellenar a la derecha (celdas combinadas)
        let last = '';
        for (let j = 0; j < ncol; j++) {
          if (row[j]) last = row[j];
          else if (last) {
            const below = hdr.slice(k + 1).some(r2 => String(T[r2][j] || '').trim());
            row[j] = below ? last : '';
            if (!below) last = '';
          }
        }
      }
      return row;
    });
    const headers = [], short = [];
    for (let j = 0; j < ncol; j++) {
      const ps = [];
      parts.forEach(r => { if (r[j] && ps[ps.length - 1] !== r[j]) ps.push(r[j]); });
      headers.push(ps.join(' ') || `Columna ${j + 1}`);
      short.push(ps[ps.length - 1] || '');
    }
    // Filas de datos: se ignoran vacías y notas sueltas (≤1 celda y sin coordenadas)
    const rows = [], txt = [], idx = [];
    for (let i = dataStart; i < nrow; i++) {
      if (hdr.includes(i)) continue;
      const r = V[i];
      if (rowBlank(r)) continue;
      if (!isCoordRow(r) && r.filter(v => !isBlank(v)).length <= 1) continue;
      rows.push(r); txt.push(T[i]); idx.push(i);
    }
    return { headers, short, headerRows: hdr, dataStart, rows, text: txt, rowIndex: idx };
  }

  /** Asigna columnas por nombre y, si falta, por el contenido de los datos */
  function detectColumns(headers, opts) {
    const o = opts || {};
    const H = headers.map(norm);
    const SH = (o.short || headers).map(norm);
    const rows = o.rows || [];
    const used = new Set();
    const out = {};
    const tryKey = (key) => {
      for (const rx of COLUMN_HINTS[key]) {
        for (const arr of [SH, H]) {
          const i = arr.findIndex((h, j) => !used.has(j) && h && rx.test(h));
          if (i >= 0) return i;
        }
      }
      return -1;
    };
    for (const key of ['x', 'y', 'z', 'name', 'category', 'description']) {
      out[key] = tryKey(key);
      if (out[key] >= 0) used.add(out[key]);
    }
    // Por contenido: Este 100 000–999 999, Norte 1 000 000–10 000 000
    const colStats = headers.map((_, j) => {
      const vals = rows.slice(0, 200).map(r => numOf(r[j])).filter(v => !isNaN(v));
      const txtN = rows.slice(0, 200).filter(r => !isBlank(r[j]) && isNaN(numOf(r[j]))).length;
      const avg = vals.length ? vals.reduce((a, b) => a + Math.abs(b), 0) / vals.length : 0;
      return { n: vals.length, txt: txtN, avg };
    });
    const pick = (test) => colStats.findIndex((c, j) => !used.has(j) && test(c));
    if (out.x < 0) { const i = pick(c => c.n && c.avg >= 100000 && c.avg < 1000000); if (i >= 0) { out.x = i; used.add(i); } }
    if (out.y < 0) { const i = pick(c => c.n && c.avg >= 1000000 && c.avg < 10000000); if (i >= 0) { out.y = i; used.add(i); } }
    if (out.name < 0) { const i = pick(c => c.txt >= Math.max(1, rows.length * 0.6)); if (i >= 0) { out.name = i; used.add(i); } }
    if (out.name < 0) { const i = headers.findIndex((h, j) => !used.has(j)); if (i >= 0) { out.name = i; used.add(i); } }
    const geo = (out.x >= 0 && /\b(lon|lng|long|longitud)\b/.test(H[out.x])) || (out.y >= 0 && /\b(lat|latitud)\b/.test(H[out.y])) ||
      (out.x >= 0 && colStats[out.x].n && colStats[out.x].avg <= 180 && out.y >= 0 && colStats[out.y].avg <= 90);
    return { mapping: out, geographic: !!geo };
  }

  /* ------------------------------------------------------------------ *
   *  Preparación de puntos desde la tabla de Excel
   *  (una fila por punto, o tabla bruta con una fila por estrato)
   * ------------------------------------------------------------------ */
  function nameKey(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, '');
  }
  function cellTxt(trow, j) { return j >= 0 && trow ? String(trow[j] == null ? '' : trow[j]).replace(/\s+/g, ' ').trim() : ''; }

  /** Agrupa las filas por nombre; las filas sin nombre (celdas combinadas) pertenecen a la anterior */
  function groupRows(table, nameCol) {
    const txt = table.text || table.rows;
    const groups = [], byKey = new Map();
    let cur = null, orphans = [];
    table.rows.forEach((row, i) => {
      const nm = cellTxt(txt[i] || row, nameCol);
      if (!nm) { if (cur) cur.idx.push(i); else orphans.push(i); return; }
      const k = nameKey(nm);
      let g = byKey.get(k);
      if (!g) { g = { key: k, name: nm, idx: [] }; byKey.set(k, g); groups.push(g); }
      else if (g !== cur) g.split = true; // la misma calicata aparece separada en la tabla
      g.idx.push(i); cur = g;
    });
    return { groups, orphans };
  }

  /**
   * Analiza una tabla bruta: ¿hay calicatas repetidas (una fila por estrato)?
   * Clasifica cada columna como dato de la calicata (constante dentro de cada una)
   * o dato por estrato (cambia entre filas de la misma calicata).
   */
  function analyzeColumns(table, nameCol) {
    const txt = table.text || table.rows;
    const ncol = table.headers.length;
    const { groups, orphans } = groupRows(table, nameCol);
    const multi = groups.filter(g => g.idx.length > 1).length;
    const levels = [];
    for (let j = 0; j < ncol; j++) {
      if (j === nameCol) { levels.push('name'); continue; }
      let any = false, varies = false;
      for (const g of groups) {
        const vals = new Set();
        g.idx.forEach(i => { const v = cellTxt(txt[i], j); if (v) { vals.add(v.toLowerCase()); any = true; } });
        if (vals.size > 1) { varies = true; break; }
      }
      levels.push(!any ? 'empty' : varies ? 'estrato' : 'calicata');
    }
    return { groups: groups.length, rows: table.rows.length, multi, orphans: orphans.length, levels,
      grouped: groups.length > 0 && (multi > 0) };
  }

  /**
   * table: {headers:[], rows:[[...]] (valores), text:[[...]] (texto mostrado), rowNumbers:[]}
   * map:   {name,x,y,z,category,description, extra:[índices ficha], strata:[índices por estrato]}
   * opts:  {group:bool}
   * Devuelve {points, errors, warnings, info}
   *  point = {row, rows:[filas Excel], name, x, y, lon, lat, z, category, description, fields, strata:{head, rows, rowNums}}
   */
  function preparePoints(table, map, crsId, opts) {
    const o = opts || {};
    const pts = [], errors = [], warnings = [], info = [];
    const isGeo = crsId === 'GEO';
    const txt = table.text || table.rows;
    const rowNo = (i) => table.rowNumbers ? table.rowNumbers[i] : (table.firstRow || 1) + i;
    const strata = (map.strata || []).filter(j => j >= 0 && j !== map.x && j !== map.y && j !== map.name);
    const extra = (map.extra || []).filter(j => j >= 0 && j !== map.x && j !== map.y && j !== map.name && !strata.includes(j));
    let swapped = 0;
    const readXY = (row) => {
      let x = isGeo ? parseGeo(row[map.x]) : parseNumber(row[map.x]);
      let y = isGeo ? parseGeo(row[map.y]) : parseNumber(row[map.y]);
      let sw = false;
      if (!isGeo && x > 1500000 && y < 1500000) { const t = x; x = y; y = t; sw = true; }
      if (isGeo && Math.abs(x) <= 20 && Math.abs(y) > 60) { const t = x; x = y; y = t; sw = true; }
      return { x, y, ok: isFinite(x) && isFinite(y), sw };
    };

    // 1) Grupos de filas
    let groups;
    if (o.group && map.name >= 0) {
      const G = groupRows(table, map.name);
      G.orphans.forEach(i => errors.push({ row: rowNo(i), name: '', msg: 'Fila sin nombre de calicata antes de la primera calicata' }));
      groups = G.groups;
    } else {
      groups = table.rows.map((row, i) => ({ name: map.name >= 0 ? cellTxt(txt[i] || row, map.name) : '', idx: [i] }));
    }

    // 2) Un punto por grupo
    groups.forEach((g, gi) => {
      const first = g.idx[0];
      const name = g.name || (map.name >= 0 ? '' : `P-${gi + 1}`);
      const rowsXL = g.idx.map(rowNo);
      // coordenada: la primera fila que la tenga
      let xy = null; const diff = [];
      g.idx.forEach(i => {
        const r = readXY(table.rows[i]);
        if (!r.ok) return;
        if (!xy) { xy = Object.assign({ row: rowNo(i) }, r); return; }
        const d = isGeo ? Math.hypot((r.x - xy.x) * 111320 * Math.cos(xy.y * Math.PI / 180), (r.y - xy.y) * 110540) : Math.hypot(r.x - xy.x, r.y - xy.y);
        if (d > 0.5) diff.push({ row: rowNo(i), d });
      });
      if (!name && map.name >= 0) {
        if (g.idx.every(i => table.rows[i].every(isBlank))) return;
        errors.push({ row: rowsXL[0], name: '', msg: 'Fila sin nombre de calicata', rows: rowsXL }); return;
      }
      if (!xy) {
        errors.push({ row: rowsXL[0], name, msg: g.idx.length > 1 ? 'Ninguna fila de la calicata tiene coordenadas' : 'Coordenada vacía o no numérica', rows: rowsXL });
        return;
      }
      if (xy.sw) swapped++;
      let lon, lat;
      try { [lon, lat] = toLonLat(xy.x, xy.y, crsId); } catch (e) {
        errors.push({ row: xy.row, name, msg: 'No se pudo convertir: ' + e.message, rows: rowsXL }); return;
      }
      if (!isFinite(lon) || !isFinite(lat) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
        errors.push({ row: xy.row, name, msg: 'Coordenada fuera de rango', rows: rowsXL }); return;
      }
      const firstVal = (j) => { if (j < 0) return ''; for (const i of g.idx) { const v = cellTxt(txt[i], j); if (v) return v; } return ''; };
      const firstNum = (j) => { if (j < 0) return NaN; for (const i of g.idx) { const v = parseNumber(table.rows[i][j]); if (isFinite(v)) return v; } return NaN; };
      const z = firstNum(map.z);
      const fields = [];
      extra.forEach(j => { const v = firstVal(j); if (v) fields.push([String(table.headers[j] || `Col ${j + 1}`), v]); });
      // estratos
      let st = null;
      if (strata.length) {
        const srows = [], snums = [];
        g.idx.forEach(i => {
          const vals = strata.map(j => cellTxt(txt[i], j));
          if (vals.some(v => v)) { srows.push(vals); snums.push(rowNo(i)); }
        });
        if (srows.length) st = { head: strata.map(j => String(table.headers[j] || `Col ${j + 1}`)), rows: srows, rowNums: snums };
      }
      const p = {
        row: rowsXL[0], rows: rowsXL, name: name || `P-${pts.length + 1}`, x: xy.x, y: xy.y, lon, lat, z: isNaN(z) ? null : z,
        category: map.category >= 0 ? (firstVal(map.category) || '(sin categoría)') : '',
        categoryLabel: map.category >= 0 ? String(table.headers[map.category] || 'Categoría') : '',
        description: map.description >= 0 ? firstVal(map.description) : '',
        fields, strata: st, issues: []
      };
      if (diff.length) {
        const dm = Math.max(...diff.map(d => d.d));
        p.issues.push({ level: 'warn', code: 'incons', msg: `Coordenadas distintas entre sus filas (hasta ${dm < 1000 ? dm.toFixed(1) + ' m' : (dm / 1000).toFixed(2) + ' km'}; filas ${diff.map(d => d.row).join(', ')}). Se usó la de la fila ${xy.row}.` });
      }
      if (g.split) p.issues.push({ level: 'warn', code: 'split', msg: `Sus filas no están juntas en la tabla (filas ${rowsXL.join(', ')}). Se unieron en una sola calicata.` });
      pts.push(p);
    });
    if (swapped) warnings.push(`${swapped} punto(s) tenían Este/Norte invertidos; se corrigieron automáticamente.`);
    if (!o.group) {
      const seen = new Map();
      pts.forEach(p => { const k = nameKey(p.name); seen.set(k, (seen.get(k) || 0) + 1); });
      const rep = [...seen.values()].filter(n => n > 1).length;
      if (rep) warnings.push(`${rep} nombre(s) se repiten en varias filas. Si la tabla tiene una fila por estrato, activa «Agrupar por calicata».`);
    }
    return { points: pts, errors, warnings, info };
  }

  /* ------------------------------------------------------------------ *
   *  Revisión de coordenadas antes de generar el KMZ
   * ------------------------------------------------------------------ */
  const PERU = { lonMin: -81.45, lonMax: -68.6, latMin: -18.4, latMax: 0.05 };
  function inPeru(lon, lat) { return lon >= PERU.lonMin && lon <= PERU.lonMax && lat >= PERU.latMin && lat <= PERU.latMax; }
  function distM(a, b) {
    const R = 6371008.8, r = Math.PI / 180;
    const dLat = (b.lat - a.lat) * r, dLon = (b.lon - a.lon) * r;
    const h = Math.sin(dLat / 2) ** 2 + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.sin(dLon / 2) ** 2;
    return 2 * R * Math.asin(Math.min(1, Math.sqrt(h)));
  }
  function fmtDist(d) { return d < 1 ? d.toFixed(2) + ' m' : d < 1000 ? d.toFixed(1) + ' m' : (d / 1000).toFixed(d < 10000 ? 2 : 1) + ' km'; }
  function median(a) { if (!a.length) return NaN; const s = a.slice().sort((x, y) => x - y), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }

  /**
   * Revisa los puntos: rango UTM, Perú, zona, puntos alejados del resto y coordenadas repetidas.
   * opts: {dupTol: metros (0 = solo idénticas)}
   * Agrega p.issues [{level:'err'|'warn'|'info', code, msg}] y p.status ('ok'|'warn'|'err').
   * Devuelve {counts:{ok,warn,err}, dupPairs, center}
   */
  function checkPoints(points, crsId, opts) {
    const o = Object.assign({ dupTol: 1 }, opts);
    const c = getCRS(crsId);
    const isGeo = c.id === 'GEO';
    points.forEach(p => { p.issues = (p.issues || []).filter(i => i.code === 'incons' || i.code === 'split'); });
    // rango UTM y Perú
    points.forEach(p => {
      if (!isGeo) {
        if (p.x < 160000 || p.x > 840000) p.issues.push({ level: 'err', code: 'utmE', msg: `Este ${fmt(p.x, 3)} fuera del rango UTM (160 000 – 840 000 m).` });
        if (p.y <= 0 || p.y > 10000000) p.issues.push({ level: 'err', code: 'utmN', msg: `Norte ${fmt(p.y, 3)} fuera del rango UTM sur (0 – 10 000 000 m).` });
        else if (p.y < 7900000) p.issues.push({ level: 'err', code: 'utmN', msg: `Norte ${fmt(p.y, 3)} demasiado bajo para el Perú (mínimo ≈ 7 960 000 m). Revisa si falta o sobra un dígito.` });
      }
      if (!inPeru(p.lon, p.lat)) p.issues.push({ level: 'err', code: 'peru', msg: `Cae fuera del Perú (lat ${fmt(p.lat, 5)}, lon ${fmt(p.lon, 5)}).` });
      if (c.zone) {
        const z0 = -186 + c.zone * 6, z1 = z0 + 6;
        const out = p.lon < z0 ? z0 - p.lon : p.lon > z1 ? p.lon - z1 : 0;
        if (out > 1.5) p.issues.push({ level: 'err', code: 'zone', msg: `Queda a ${out.toFixed(1)}° fuera de la zona ${c.zone}S: probable zona o datum equivocado.` });
        else if (out > 0) p.issues.push({ level: 'info', code: 'zoneExt', msg: `Está ${fmtDist(out * 111320 * Math.cos(p.lat * Math.PI / 180))} fuera del límite de la zona ${c.zone}S (zona extendida; normal si el proyecto cruza zonas).` });
      }
    });
    // centro del proyecto con los puntos sin error
    const good = points.filter(p => !p.issues.some(i => i.level === 'err'));
    const base = good.length >= 3 ? good : points;
    const center = { lon: median(base.map(p => p.lon)), lat: median(base.map(p => p.lat)) };
    // alejados del resto
    if (base.length >= 4) {
      const d = base.map(p => distM(p, center));
      const md = median(d);
      const lim = Math.max(20000, md * 6);
      points.forEach(p => {
        if (p.issues.some(i => i.level === 'err')) return;
        const dp = distM(p, center);
        if (dp > lim) p.issues.push({ level: 'warn', code: 'far', msg: `Muy alejada del resto (${fmtDist(dp)} del centro del proyecto). Revisa si hay un dígito errado.` });
      });
    }
    // sugerencia de zona para los que caen fuera
    if (c.zone && good.length) {
      points.forEach(p => {
        if (!p.issues.some(i => i.code === 'zone' || i.code === 'peru' || i.code === 'far')) return;
        for (const alt of CRS.filter(k => k.zone && k.datum === c.datum && k.zone !== c.zone)) {
          try {
            const [lo, la] = toLonLat(p.x, p.y, alt.id);
            const q = { lon: lo, lat: la };
            if (inPeru(lo, la) && distM(q, center) < 150000) { p.issues.push({ level: 'info', code: 'sugg', msg: `Con ${alt.label} caería dentro del área del proyecto (${fmtDist(distM(q, center))} del centro).` }); break; }
          } catch (e) { /* */ }
        }
      });
    }
    // coordenadas repetidas entre calicatas distintas (rejilla)
    const tol = Math.max(0.001, +o.dupTol || 0);
    const cell = Math.max(tol, 1);
    const grid = new Map(), dupPairs = [];
    const keyXY = (p) => isGeo ? [p.lon * 111320 * Math.cos(p.lat * Math.PI / 180), p.lat * 110540] : [p.x, p.y];
    points.forEach((p, i) => {
      const [x, y] = keyXY(p);
      const gx = Math.floor(x / cell), gy = Math.floor(y / cell);
      for (let a = -1; a <= 1; a++) for (let b = -1; b <= 1; b++) {
        (grid.get((gx + a) + ':' + (gy + b)) || []).forEach(j => {
          const q = points[j], [qx, qy] = keyXY(q);
          const d = Math.hypot(x - qx, y - qy);
          if (d <= tol && nameKey(p.name) !== nameKey(q.name)) dupPairs.push([j, i, d]);
        });
      }
      const k = gx + ':' + gy; if (!grid.has(k)) grid.set(k, []); grid.get(k).push(i);
    });
    dupPairs.forEach(([i, j, d]) => {
      const a = points[i], b = points[j];
      const t = d < 0.005 ? 'Coordenada idéntica a' : `A ${fmtDist(d)} de`;
      a.issues.push({ level: 'warn', code: 'dup', msg: `${t} ${b.name} (fila ${b.row}).` });
      b.issues.push({ level: 'warn', code: 'dup', msg: `${t} ${a.name} (fila ${a.row}).` });
    });
    const counts = { ok: 0, warn: 0, err: 0 };
    points.forEach(p => {
      if (p.issues.some(i => i.level === 'err' || i.code === 'far')) p.issues = p.issues.filter(i => i.code !== 'zoneExt');
      p.status = p.issues.some(i => i.level === 'err') ? 'err' : p.issues.some(i => i.level === 'warn') ? 'warn' : 'ok';
      counts[p.status]++;
    });
    return { counts, dupPairs: dupPairs.length, center };
  }

  function categoriesOf(points) {
    const m = new Map();
    points.forEach(p => m.set(p.category, (m.get(p.category) || 0) + 1));
    return [...m.entries()].map(([value, count]) => ({ value, count }));
  }

  /* ------------------------------------------------------------------ *
   *  Construcción de KML de puntos
   * ------------------------------------------------------------------ */
  function fmt(n, d) { return n == null || isNaN(n) ? '' : Number(n).toFixed(d); }

  function strataHTML(st, brand) {
    if (!st || !st.rows.length) return '';
    const th = ['N°'].concat(st.head).map(h => `<th style="padding:3px 6px;background:${brand};color:#fff;font-weight:600;text-align:left;white-space:nowrap">${esc(h)}</th>`).join('');
    const trs = st.rows.map((r, i) => `<tr style="background:${i % 2 ? '#ffffff' : '#F3EFFA'}"><td style="padding:3px 6px;color:#6E6880">${i + 1}</td>` +
      r.map(v => `<td style="padding:3px 6px;color:#111;vertical-align:top">${esc(v)}</td>`).join('') + '</tr>').join('');
    return `<div style="margin-top:8px;font-weight:700;color:${brand};font-size:12px">Estratos (${st.rows.length})</div>` +
      `<table style="border-collapse:collapse;width:100%;font-size:11px;border:1px solid #DDD5EE;margin-top:3px"><tr>${th}</tr>${trs}</table>`;
  }

  function balloonHTML(p, crsId, brand) {
    const c = getCRS(crsId);
    const rows = [];
    if (c.id === 'GEO') {
      rows.push(['Latitud', fmt(p.lat, 6)], ['Longitud', fmt(p.lon, 6)]);
    } else {
      rows.push(['Este (m)', fmt(p.x, 3)], ['Norte (m)', fmt(p.y, 3)], ['Sistema', c.label]);
      rows.push(['Lat / Lon WGS84', `${fmt(p.lat, 6)}, ${fmt(p.lon, 6)}`]);
    }
    if (p.z != null) rows.push(['Cota (m s.n.m.)', fmt(p.z, 2)]);
    if (p.category && p.category !== '(sin categoría)') rows.push([p.categoryLabel || 'Categoría', p.category]);
    p.fields.forEach(f => rows.push(f));
    if (p.description) rows.push(['Descripción', p.description]);
    const tr = rows.map((r, i) =>
      `<tr style="background:${i % 2 ? '#ffffff' : '#F3EFFA'}"><td style="padding:3px 8px;color:#4a4a4a;font-weight:600;white-space:nowrap;vertical-align:top">${esc(r[0])}</td>` +
      `<td style="padding:3px 8px;color:#111">${esc(r[1])}</td></tr>`).join('');
    const wide = p.strata && p.strata.rows.length ? Math.min(640, 300 + 70 * p.strata.head.length) : (p.photos && p.photos.length ? 360 : 380);
    return `<div style="font-family:Segoe UI,Arial,sans-serif;min-width:250px;max-width:${wide}px">` +
      `<div style="background:${brand};color:#fff;padding:7px 10px;font-weight:700;font-size:14px;border-radius:4px 4px 0 0">${esc(p.name)}</div>` +
      `<table style="border-collapse:collapse;width:100%;font-size:12px;border:1px solid #DDD5EE">${tr}</table>` +
      strataHTML(p.strata, brand) +
      (p.photos && p.photos.length ? `<div style="padding-top:6px">` + p.photos.map(ph =>
        `<div style="margin-top:6px"><img src="${esc(ph.href)}" width="${ph.width || 320}" style="border-radius:4px;border:1px solid #DDD5EE;display:block"/>` +
        `<div style="font-size:10px;color:#6E6880;padding-top:2px">${esc(ph.label || '')}</div></div>`).join('') + `</div>` : '') +
      `<div style="font-size:10px;color:#8a8a8a;padding-top:4px;text-align:right">GeoKMZ</div></div>`;
  }

  function styleBlock(id, icon, color, sym) {
    const meta = ICONS[icon] || ICONS.circulo;
    const href = `files/${icon}_${color.replace('#', '').toLowerCase()}.png`;
    const lbl = sym.labels ? kmlColor(sym.labelColor || '#ffffff', 1) : '00ffffff';
    const sc = sym.scale || 1;
    const mk = (suffix, s, ls) =>
      `<Style id="${id}${suffix}"><IconStyle><scale>${s}</scale><Icon><href>${href}</href></Icon>` +
      `<hotSpot x="${meta.hot[0]}" y="${meta.hot[1]}" xunits="fraction" yunits="fraction"/></IconStyle>` +
      `<LabelStyle><color>${lbl}</color><scale>${ls}</scale></LabelStyle>` +
      `<BalloonStyle><text>$[description]</text></BalloonStyle></Style>`;
    const xml = mk('_n', sc, sym.labels ? (sym.labelScale || 0.8) : 0) +
      mk('_h', +(sc * 1.25).toFixed(2), +((sym.labels ? (sym.labelScale || 0.8) : 0.8) * 1.15).toFixed(2)) +
      `<StyleMap id="${id}"><Pair><key>normal</key><styleUrl>#${id}_n</styleUrl></Pair>` +
      `<Pair><key>highlight</key><styleUrl>#${id}_h</styleUrl></Pair></StyleMap>`;
    return { xml, href, icon, color };
  }

  function lookAt(points) {
    if (!points.length) return '';
    let a = Infinity, b = -Infinity, c = Infinity, d = -Infinity;
    points.forEach(p => { a = Math.min(a, p.lon); b = Math.max(b, p.lon); c = Math.min(c, p.lat); d = Math.max(d, p.lat); });
    const lon = (a + b) / 2, lat = (c + d) / 2;
    const span = Math.max((b - a) * 111320 * Math.cos(lat * Math.PI / 180), (d - c) * 110540, 300);
    return `<LookAt><longitude>${lon.toFixed(7)}</longitude><latitude>${lat.toFixed(7)}</latitude>` +
      `<altitude>0</altitude><heading>0</heading><tilt>0</tilt><range>${Math.round(span * 2.2)}</range>` +
      `<altitudeMode>relativeToGround</altitudeMode></LookAt>`;
  }

  /**
   * sym = {mode:'single'|'category', icon, color, categories:{valor:{icon,color}},
   *        scale, labels, labelColor, labelScale, folders:bool, docName, crsId, brand}
   * Devuelve {kml, icons:[{href, icon, color}]}
   */
  function buildPointsKML(points, sym) {
    const brand = sym.brand || BRAND;
    const styleIdx = new Map();
    const styles = [];
    const styleFor = (p) => {
      let icon = sym.icon || 'calicata', color = sym.color || brand;
      if (sym.mode === 'category') {
        const cs = (sym.categories || {})[p.category];
        if (cs) { icon = cs.icon || icon; color = cs.color || color; }
      }
      const key = icon + '|' + color.toLowerCase();
      if (!styleIdx.has(key)) {
        const id = 'st' + styleIdx.size;
        styleIdx.set(key, id);
        styles.push(styleBlock(id, icon, color, sym));
      }
      return styleIdx.get(key);
    };
    const pm = (p) => {
      const sid = styleFor(p);
      const ext = [];
      if (sym.crsId !== 'GEO') { ext.push(['Este', fmt(p.x, 3)], ['Norte', fmt(p.y, 3)], ['Sistema', getCRS(sym.crsId).label]); }
      if (p.z != null) ext.push(['Cota', fmt(p.z, 2)]);
      if (p.category) ext.push(['Categoría', p.category]);
      p.fields.forEach(f => ext.push(f));
      if (p.description) ext.push(['Descripción', p.description]);
      if (p.strata && p.strata.rows.length) {
        ext.push(['Estratos', String(p.strata.rows.length)]);
        p.strata.rows.forEach((r, i) => r.forEach((v, j) => { if (v) ext.push([`Estrato ${i + 1} · ${p.strata.head[j]}`, v]); }));
      }
      if (p.photos && p.photos.length) ext.push(['Fotografías', p.photos.map(f => f.label).join(', ')]);
      const seen = new Set();
      const extXml = ext.filter(([k]) => { const ok = !seen.has(k); seen.add(k); return ok; })
        .map(([k, v]) => `<Data name="${esc(k)}"><value>${esc(v)}</value></Data>`).join('');
      const alt = p.z != null && sym.useZ ? p.z : 0;
      return `<Placemark><name>${esc(p.name)}</name>` +
        `<description>${cdata(balloonHTML(p, sym.crsId, brand))}</description>` +
        `<styleUrl>#${sid}</styleUrl><ExtendedData>${extXml}</ExtendedData>` +
        `<Point><altitudeMode>${sym.useZ && p.z != null ? 'absolute' : 'clampToGround'}</altitudeMode>` +
        `<coordinates>${p.lon.toFixed(8)},${p.lat.toFixed(8)},${fmt(alt, 2) || 0}</coordinates></Point></Placemark>`;
    };
    let body = '';
    if (sym.folders && points.some(p => p.category)) {
      const groups = new Map();
      points.forEach(p => { if (!groups.has(p.category)) groups.set(p.category, []); groups.get(p.category).push(p); });
      for (const [cat, list] of groups) {
        body += `<Folder><name>${esc(cat)} (${list.length})</name><open>0</open>${list.map(pm).join('')}</Folder>`;
      }
    } else {
      body = `<Folder><name>${esc(sym.folderName || 'Puntos')} (${points.length})</name><open>1</open>${points.map(pm).join('')}</Folder>`;
    }
    const stamp = new Date().toISOString().slice(0, 10);
    const kml = `<?xml version="1.0" encoding="UTF-8"?>\n` +
      `<kml xmlns="${KML_NS}" xmlns:gx="${GX_NS}">\n<Document>` +
      `<name>${esc(sym.docName || 'Calicatas')}</name><open>1</open>` +
      `<description>${esc(`Generado con GeoKMZ · ${getCRS(sym.crsId).label} · ${points.length} punto(s) · ${stamp}`)}</description>` +
      lookAt(points) + styles.map(s => s.xml).join('') + body + `</Document>\n</kml>\n`;
    return { kml, icons: styles.map(s => ({ href: s.href, icon: s.icon, color: s.color })) };
  }

  /**
   * renderIcon(svgString, size) → Promise<Uint8Array PNG>
   */
  async function packKMZ(kmlText, iconList, renderIcon, extraFiles) {
    const zip = new JSZip();
    zip.file('doc.kml', kmlText);
    const done = new Set();
    for (const ic of iconList || []) {
      if (done.has(ic.href)) continue;
      done.add(ic.href);
      const png = await renderIcon(iconSVG(ic.icon, ic.color, 64), 64);
      zip.file(ic.href, png);
    }
    for (const [path, data] of Object.entries(extraFiles || {})) {
      if (!zip.file(path)) zip.file(path, data);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 },
      mimeType: 'application/vnd.google-earth.kmz' });
  }

  async function buildPointsKMZ(points, sym, renderIcon, extraFiles) {
    const { kml, icons } = buildPointsKML(points, sym);
    return { bytes: await packKMZ(kml, icons, renderIcon, extraFiles), kml, icons };
  }

  /* ------------------------------------------------------------------ *
   *  Lectura de KML / KMZ
   * ------------------------------------------------------------------ */
  function kids(node, name) {
    const out = [];
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && (!name || ln(c) === name)) out.push(c);
    }
    return out;
  }
  function ln(n) { return n.localName || String(n.nodeName).replace(/^.*:/, ''); }
  function kid(node, name) { return kids(node, name)[0] || null; }
  function txt(node) { return node ? String(node.textContent || '').trim() : ''; }
  function desc(node, name) {
    const out = [];
    (function walk(n) { for (let c = n.firstChild; c; c = c.nextSibling) { if (c.nodeType === 1) { if (ln(c) === name) out.push(c); walk(c); } } })(node);
    return out;
  }

  function parseCoords(s) {
    const out = [];
    String(s || '').trim().split(/\s+/).forEach(t => {
      if (!t) return;
      const p = t.split(',').map(Number);
      if (p.length >= 2 && isFinite(p[0]) && isFinite(p[1])) out.push([p[0], p[1], isFinite(p[2]) ? p[2] : 0]);
    });
    return out;
  }

  function htmlToText(h) {
    return String(h || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|li|h\d)>/gi, '\n')
      .replace(/<\/t[dh]>/gi, ' ').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
      .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
  }

  /** Extrae geometrías de un nodo (Point, LineString, Polygon, MultiGeometry, gx:Track) */
  function geometriesOf(pm) {
    const out = [];
    const visit = (g) => {
      const t = ln(g);
      if (t === 'Point') out.push({ type: 'Punto', coords: parseCoords(txt(kid(g, 'coordinates'))) });
      else if (t === 'LineString') out.push({ type: 'Línea', coords: parseCoords(txt(kid(g, 'coordinates'))) });
      else if (t === 'LinearRing') out.push({ type: 'Polígono', rings: [parseCoords(txt(kid(g, 'coordinates')))] });
      else if (t === 'Polygon') {
        const rings = [];
        const ob = kid(g, 'outerBoundaryIs');
        if (ob) rings.push(parseCoords(txt(desc(ob, 'coordinates')[0])));
        kids(g, 'innerBoundaryIs').forEach(ib => rings.push(parseCoords(txt(desc(ib, 'coordinates')[0]))));
        out.push({ type: 'Polígono', rings });
      } else if (t === 'MultiGeometry' || t === 'MultiTrack') kids(g).forEach(visit);
      else if (t === 'Track') {
        const coords = kids(g, 'coord').map(c => txt(c).split(/\s+/).map(Number)).filter(a => a.length >= 2)
          .map(a => [a[0], a[1], a[2] || 0]);
        out.push({ type: 'Línea', coords });
      }
    };
    kids(pm).forEach(visit);
    return out;
  }

  function extData(pm) {
    const data = {};
    const ed = kid(pm, 'ExtendedData');
    if (!ed) return data;
    desc(ed, 'Data').forEach(d => {
      const k = d.getAttribute('name') || '';
      const dn = txt(kid(d, 'displayName'));
      data[dn || k] = txt(kid(d, 'value'));
    });
    desc(ed, 'SimpleData').forEach(d => { data[d.getAttribute('name') || ''] = txt(d); });
    return data;
  }

  /** Recorre el KML y devuelve elementos con su ruta de carpetas */
  function parseKML(text) {
    const doc = new DOMParserC().parseFromString(text, 'text/xml');
    const root = doc.documentElement;
    if (!root || ln(root) === 'parsererror' || desc(root, 'parsererror').length) {
      throw new Error('El archivo KML no es un XML válido');
    }
    const features = [];
    let docName = '';
    const walk = (node, path) => {
      for (const c of kids(node)) {
        const t = ln(c);
        if (t === 'Document' || t === 'Folder') {
          const nm = txt(kid(c, 'name'));
          if (t === 'Document' && !docName) docName = nm;
          walk(c, nm ? path.concat(nm) : path);
        } else if (t === 'Placemark') {
          const name = txt(kid(c, 'name'));
          const geoms = geometriesOf(c);
          const data = extData(c);
          let description = htmlToText(txt(kid(c, 'description')));
          // Globo generado por GeoKMZ: los datos ya están en ExtendedData
          if (Object.keys(data).length && /(GeoKMZ|KMZ|S\.A\.C\.)$/.test(description)) description = '';
          const styleUrl = txt(kid(c, 'styleUrl'));
          geoms.forEach((g, gi) => features.push(Object.assign({
            name: geoms.length > 1 ? `${name} [${gi + 1}]` : name,
            folder: path.slice(1).join(' / ') || path.join(' / '),
            description, data, styleUrl
          }, g)));
        } else if (t === 'kml') walk(c, path);
      }
    };
    walk(root, []);
    if (!features.length && ln(root) !== 'kml') walk(root.parentNode || root, []);
    return { docName, features };
  }

  function isZip(u8) { return u8.length > 3 && u8[0] === 0x50 && u8[1] === 0x4b; }
  function decodeText(u8) {
    if (typeof TextDecoder !== 'undefined') return new TextDecoder('utf-8').decode(u8);
    return Buffer.from(u8).toString('utf8');
  }

  /** Lee un .kmz o .kml. Devuelve {name, kmlText, kmlPath, files:{ruta:Uint8Array}, docName, features} */
  async function readKMZ(input, fileName) {
    const u8 = input instanceof Uint8Array ? input : new Uint8Array(input);
    let kmlText, kmlPath = 'doc.kml';
    const files = {};
    if (isZip(u8)) {
      const zip = await JSZip.loadAsync(u8);
      const names = Object.keys(zip.files).filter(n => !zip.files[n].dir);
      const kmls = names.filter(n => /\.kml$/i.test(n));
      if (!kmls.length) throw new Error('El KMZ no contiene ningún archivo .kml');
      kmlPath = kmls.find(n => /^doc\.kml$/i.test(n)) || kmls.find(n => !n.includes('/')) || kmls[0];
      kmlText = await zip.file(kmlPath).async('string');
      for (const n of names) if (n !== kmlPath) files[n] = await zip.file(n).async('uint8array');
    } else {
      kmlText = decodeText(u8);
    }
    const parsed = parseKML(kmlText);
    return Object.assign({ name: String(fileName || 'archivo').replace(/\.(kmz|kml)$/i, ''), kmlText, kmlPath, files }, parsed);
  }

  /* ------------------------------------------------------------------ *
   *  Métricas y tablas de salida
   * ------------------------------------------------------------------ */
  function ringArea(pts) {
    let a = 0;
    for (let i = 0, n = pts.length; i < n; i++) { const [x1, y1] = pts[i], [x2, y2] = pts[(i + 1) % n]; a += x1 * y2 - x2 * y1; }
    return Math.abs(a) / 2;
  }
  function pathLen(pts, closed) {
    let L = 0;
    for (let i = 1; i < pts.length; i++) L += Math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]);
    if (closed && pts.length > 2) L += Math.hypot(pts[0][0] - pts[pts.length - 1][0], pts[0][1] - pts[pts.length - 1][1]);
    return L;
  }
  function openRing(r) {
    if (r.length > 1) { const a = r[0], b = r[r.length - 1]; if (a[0] === b[0] && a[1] === b[1]) return r.slice(0, -1); }
    return r;
  }
  function centroidLL(coords) {
    let x = 0, y = 0; coords.forEach(c => { x += c[0]; y += c[1]; });
    return [x / coords.length, y / coords.length];
  }

  /** Calcula vértices, centroide y métricas UTM de cada elemento */
  function analyze(feature, crsOut) {
    const f = feature;
    if (f.type === 'Punto') {
      const c = f.coords[0] || [NaN, NaN, 0];
      const u = isFinite(c[0]) ? toUTM(c[0], c[1], crsOut) : { e: NaN, n: NaN, label: '' };
      return { ref: c, refUTM: u, vertices: 1, length: null, area: null };
    }
    const rings = f.type === 'Polígono' ? f.rings.map(openRing) : [f.coords];
    const all = rings[0] || [];
    if (!all.length) return { ref: [NaN, NaN, 0], refUTM: { e: NaN, n: NaN, label: '' }, vertices: 0, length: null, area: null };
    const cLL = centroidLL(all);
    const zone = crsOut && crsOut !== 'AUTO' ? null : zoneFromLon(cLL[0]);
    const proj = (c) => { const u = toUTM(c[0], c[1], crsOut, zone); return [u.e, u.n]; };
    const pr = rings.map(r => r.map(proj));
    let area = null, length;
    if (f.type === 'Polígono') {
      area = ringArea(pr[0]) - pr.slice(1).reduce((s, r) => s + ringArea(r), 0);
      length = pathLen(pr[0], true);
    } else length = pathLen(pr[0], false);
    let refUTM;
    if (f.type === 'Polígono' && pr[0].length > 2) {
      // centroide de área en UTM
      let A = 0, cx = 0, cy = 0; const P = pr[0];
      for (let i = 0; i < P.length; i++) {
        const [x1, y1] = P[i], [x2, y2] = P[(i + 1) % P.length]; const k = x1 * y2 - x2 * y1;
        A += k; cx += (x1 + x2) * k; cy += (y1 + y2) * k;
      }
      A /= 2;
      const u0 = toUTM(cLL[0], cLL[1], crsOut, zone);
      refUTM = Math.abs(A) > 1e-9 ? { e: cx / (6 * A), n: cy / (6 * A), zone: u0.zone, label: u0.label } : u0;
    } else refUTM = toUTM(cLL[0], cLL[1], crsOut, zone);
    return { ref: [cLL[0], cLL[1], all[0][2] || 0], refUTM, vertices: rings.reduce((s, r) => s + r.length, 0), length, area, rings, zone };
  }

  /**
   * Construye tablas listas para Excel.
   * opts: {types:{Punto,Línea,Polígono}, crsOut, vertexLayout:'inline'|'sheet'|'none', includeData:bool}
   * Con 'inline', debajo de cada línea/polígono van sus vértices (V1, V2…) con Este/Norte, lat/lon y el lado al siguiente vértice.
   * Devuelve {head, rows, kinds, vhead, vrows, counts}; kinds[i] ∈ 'feature' | 'vertex'.
   */
  function featuresToTables(sources, opts) {
    const o = Object.assign({ types: { 'Punto': true, 'Línea': true, 'Polígono': true }, crsOut: 'AUTO', vertexLayout: 'inline', includeData: true, strataRows: true }, opts);
    if (o.vertices === false && !opts.vertexLayout) o.vertexLayout = 'none';
    const dataKeys = [], strataCols = [];
    const feats = [];
    const SRX = /^Estrato (\d+) · (.+)$/;
    sources.forEach(src => src.features.forEach(f => { if (o.types[f.type]) feats.push({ src, f }); }));
    if (o.includeData) feats.forEach(({ f }) => Object.keys(f.data || {}).forEach(k => {
      const m = o.strataRows ? SRX.exec(k) : null;
      if (m) { if (!strataCols.includes(m[2])) strataCols.push(m[2]); return; }
      if (o.strataRows && k === 'Estratos') return;
      if (k && !dataKeys.includes(k)) dataKeys.push(k);
    }));
    const expand = strataCols.length > 0;
    const BASE = ['N°', 'Archivo', 'Nombre', 'Carpeta', 'Geometría', 'Descripción', 'Vértice'];
    const dataLabel = (k) => BASE.includes(k) ? `${k} (dato)` : k;
    const multi = sources.length > 1;
    const head = ['N°'].concat(multi ? ['Archivo'] : [], ['Nombre', 'Carpeta', 'Geometría', 'N° vértices',
      'Longitud (°)', 'Latitud (°)', 'Altitud (m)', 'Este (m)', 'Norte (m)', 'Sistema UTM',
      'Longitud / Perímetro (m)', 'Área (m²)', 'Área (ha)'], o.includeData ? ['Descripción'] : [], dataKeys.map(dataLabel), expand ? ['Estrato N°'].concat(strataCols.map(dataLabel)) : []);
    const H = (h) => head.indexOf(h);
    const rows = [], kinds = [];
    const vhead = ['N° elemento'].concat(multi ? ['Archivo'] : [], ['Nombre', 'Geometría', 'Anillo', 'Vértice', 'Longitud (°)', 'Latitud (°)', 'Altitud (m)', 'Este (m)', 'Norte (m)', 'Sistema UTM', 'Lado al siguiente (m)']);
    const vrows = [];
    const counts = { 'Punto': 0, 'Línea': 0, 'Polígono': 0 };
    feats.forEach(({ src, f }, i) => {
      counts[f.type]++;
      const a = analyze(f, o.crsOut);
      const gtxt = f.type === 'Punto' ? 'Punto' : (f.type === 'Polígono' ? 'Polígono (centroide)' : 'Línea (centro)');
      const r = [i + 1].concat(multi ? [src.name] : [], [f.name, f.folder, gtxt, a.vertices,
        round(a.ref[0], 8), round(a.ref[1], 8), round(a.ref[2], 2), round(a.refUTM.e, 3), round(a.refUTM.n, 3), a.refUTM.label || '',
        a.length == null ? '' : round(a.length, 2), a.area == null ? '' : round(a.area, 2), a.area == null ? '' : round(a.area / 10000, 4)],
        o.includeData ? [f.description || ''] : [], dataKeys.map(k => (f.data || {})[k] ?? ''));
      if (expand) {
        // una fila por estrato (KMZ generados con estratos); los datos de la calicata se repiten
        const st = {};
        Object.keys(f.data || {}).forEach(k => { const m = SRX.exec(k); if (m) { (st[m[1]] = st[m[1]] || {})[m[2]] = f.data[k]; } });
        const nums = Object.keys(st).map(Number).sort((a, b) => a - b);
        if (!nums.length) { rows.push(r.concat(['', ...strataCols.map(() => '')])); kinds.push('feature'); }
        nums.forEach(n => { rows.push(r.concat([n, ...strataCols.map(c => st[n][c] ?? '')])); kinds.push('feature'); });
      } else { rows.push(r); kinds.push('feature'); }
      if (f.type === 'Punto' || o.vertexLayout === 'none') return;
      const rings = f.type === 'Polígono' ? f.rings.map(openRing) : [f.coords];
      rings.forEach((ring, ri) => {
        const U = ring.map(c => toUTM(c[0], c[1], o.crsOut, a.zone));
        ring.forEach((c, vi) => {
          const u = U[vi];
          const closed = f.type === 'Polígono';
          const nx = vi + 1 < ring.length ? vi + 1 : (closed ? 0 : -1);
          const lado = nx >= 0 ? Math.hypot(U[nx].e - u.e, U[nx].n - u.n) : null;
          const ringTxt = f.type === 'Polígono' ? (ri === 0 ? 'Exterior' : `Interior ${ri}`) : '-';
          const vname = `V${vi + 1}`;
          if (o.vertexLayout === 'sheet') {
            vrows.push([i + 1].concat(multi ? [src.name] : [], [f.name, f.type, ringTxt, vi + 1, round(c[0], 8), round(c[1], 8), round(c[2], 2),
              round(u.e, 3), round(u.n, 3), u.label, lado == null ? '' : round(lado, 3)]));
          } else {
            const vr = head.map(() => '');
            vr[H('Nombre')] = vname;
            vr[0] = `${i + 1}.${vi + 1}`;
            vr[H('Geometría')] = f.type === 'Polígono' && ri > 0 ? `Vértice (interior ${ri})` : 'Vértice';
            vr[H('Longitud (°)')] = round(c[0], 8); vr[H('Latitud (°)')] = round(c[1], 8); vr[H('Altitud (m)')] = round(c[2], 2);
            vr[H('Este (m)')] = round(u.e, 3); vr[H('Norte (m)')] = round(u.n, 3); vr[H('Sistema UTM')] = u.label;
            if (lado != null) {
              vr[H('Longitud / Perímetro (m)')] = round(lado, 3);
              if (H('Descripción') >= 0) vr[H('Descripción')] = `Lado ${vname}–V${nx + 1}`;
            }
            rows.push(vr); kinds.push('vertex');
          }
        });
      });
    });
    return { head, rows, kinds, vhead, vrows, counts, elements: feats.length };
  }
  function round(v, d) { if (v == null || !isFinite(v)) return ''; const k = Math.pow(10, d); return Math.round(v * k) / k; }

  /* ------------------------------------------------------------------ *
   *  Combinación de KMZ / KML
   * ------------------------------------------------------------------ */
  const KML_NAMESPACES = [KML_NS, 'http://earth.google.com/kml/2.0', 'http://earth.google.com/kml/2.1',
    'http://earth.google.com/kml/2.2', 'http://www.google.com/earth/kml/2', null, ''];

  /** Copia un nodo a otro documento normalizando el espacio de nombres KML */
  function cloneInto(doc, node) {
    if (node.nodeType === 3) return doc.createTextNode(node.nodeValue);
    if (node.nodeType === 4) return doc.createCDATASection(node.nodeValue);
    if (node.nodeType !== 1) return null;
    const ns = node.namespaceURI;
    let el;
    if (ns === GX_NS || (node.prefix === 'gx')) el = doc.createElementNS(GX_NS, 'gx:' + ln(node));
    else if (KML_NAMESPACES.includes(ns)) el = doc.createElementNS(KML_NS, ln(node));
    else el = doc.createElementNS(ns, node.nodeName);
    for (let i = 0; i < node.attributes.length; i++) {
      const at = node.attributes[i];
      if (/^xmlns(:|$)/.test(at.name)) continue;
      if (at.namespaceURI && at.namespaceURI !== KML_NS) el.setAttributeNS(at.namespaceURI, at.name, at.value);
      else el.setAttribute(at.name, at.value);
    }
    for (let c = node.firstChild; c; c = c.nextSibling) { const k = cloneInto(doc, c); if (k) el.appendChild(k); }
    return el;
  }

  function el(doc, name, text) {
    const e = doc.createElementNS(KML_NS, name);
    if (text != null) e.appendChild(doc.createTextNode(String(text)));
    return e;
  }

  /**
   * sources: [{label, kmlText, kmlPath, files}]
   * opts: {docName, restyle:{enabled, polyColor, polyAlpha, lineColor, lineWidth, applyLines}}
   * Devuelve {kml, files}
   */
  function mergeSources(sources, opts) {
    const o = opts || {};
    const out = new DOMParserC().parseFromString(
      `<kml xmlns="${KML_NS}" xmlns:gx="${GX_NS}"><Document></Document></kml>`, 'text/xml');
    const D = desc(out.documentElement, 'Document')[0];
    D.appendChild(el(out, 'name', o.docName || 'KMZ combinado'));
    D.appendChild(el(out, 'open', 1));
    D.appendChild(el(out, 'description', `Combinado con GeoKMZ · ${sources.length} fuente(s) · ${new Date().toISOString().slice(0, 10)}`));
    const rs = o.restyle && o.restyle.enabled ? o.restyle : null;
    if (rs) {
      const st = el(out, 'Style'); st.setAttribute('id', 'geokmz_poly');
      const ls = el(out, 'LineStyle'); ls.appendChild(el(out, 'color', kmlColor(rs.lineColor || BRAND, 1))); ls.appendChild(el(out, 'width', rs.lineWidth || 3));
      const ps = el(out, 'PolyStyle'); ps.appendChild(el(out, 'color', kmlColor(rs.polyColor || BRAND, rs.polyAlpha == null ? 0.25 : rs.polyAlpha)));
      ps.appendChild(el(out, 'fill', 1)); ps.appendChild(el(out, 'outline', 1));
      st.appendChild(ls); st.appendChild(ps); D.appendChild(st);
    }
    const files = {};
    const allLL = [];
    let anchor = null; // primera carpeta: los estilos se insertan antes
    sources.forEach((src, si) => {
      const pre = `s${si + 1}_`;
      const dirPre = `s${si + 1}/`;
      const sdoc = new DOMParserC().parseFromString(src.kmlText, 'text/xml');
      const root = sdoc.documentElement;
      const sDoc = ln(root) === 'kml' ? (kids(root).find(k => ['Document', 'Folder'].includes(ln(k))) || root) : root;
      const kmlDir = (src.kmlPath || 'doc.kml').includes('/') ? src.kmlPath.replace(/[^/]+$/, '') : '';
      const folder = el(out, 'Folder');
      folder.appendChild(el(out, 'name', src.label || `Fuente ${si + 1}`));
      folder.appendChild(el(out, 'open', 1));
      const childList = (ln(sDoc) === 'Document' || ln(sDoc) === 'Folder') ? kids(sDoc) : kids(root);
      // Si la raíz no es Document (p.ej. Placemark suelto)
      if (ln(sDoc) === 'Placemark') childList.splice(0, childList.length, sDoc);
      childList.forEach(c => {
        const t = ln(c);
        if (['name', 'open', 'visibility', 'description', 'Snippet', 'LookAt', 'Camera', 'atom:author', 'author', 'link'].includes(t)) return;
        const cl = cloneInto(out, c);
        if (['Style', 'StyleMap', 'Schema'].includes(t)) D.insertBefore(cl, anchor);
        else folder.appendChild(cl);
        prefixTree(cl);
      });
      function prefixTree(node) {
        const all = [node].concat(descAll(node));
        all.forEach(n => {
          if (n.nodeType !== 1) return;
          const t = ln(n);
          const id = n.getAttribute && n.getAttribute('id');
          if (id && ['Style', 'StyleMap', 'Schema'].includes(t)) n.setAttribute('id', pre + id);
          if (t === 'styleUrl' || t === 'schemaUrl') {
            const v = txt(n); if (v.startsWith('#')) setText(n, '#' + pre + v.slice(1));
          }
          if (t === 'SchemaData') {
            const v = n.getAttribute('schemaUrl') || ''; if (v.startsWith('#')) n.setAttribute('schemaUrl', '#' + pre + v.slice(1));
          }
          if (t === 'href') {
            const v = txt(n);
            if (v && !/^(https?:|file:|root:|#)/i.test(v)) {
              const full = (kmlDir + v).replace(/^\.\//, '');
              setText(n, dirPre + full);
            }
          }
          if (t === 'coordinates') parseCoords(txt(n)).forEach(c => allLL.push(c));
          if ((t === 'description' || t === 'text') && /src\s*=/.test(n.textContent || '')) {
            const v = String(n.textContent).replace(/(src\s*=\s*["'])(?!https?:|data:|file:|\/)([^"']+)/gi,
              (m0, a1, path) => a1 + dirPre + (kmlDir + path).replace(/^\.\//, ''));
            setText(n, v);
          }
        });
        if (rs) {
          all.filter(n => n.nodeType === 1 && ln(n) === 'Placemark').forEach(pm => {
            const hasPoly = descAll(pm).some(n => n.nodeType === 1 && ln(n) === 'Polygon');
            const hasLine = descAll(pm).some(n => n.nodeType === 1 && ln(n) === 'LineString');
            const hasPoint = descAll(pm).some(n => n.nodeType === 1 && ln(n) === 'Point');
            if (!hasPoint && (hasPoly || (rs.applyLines && hasLine))) {
              kids(pm).filter(k => ['styleUrl', 'Style', 'StyleMap'].includes(ln(k))).forEach(k => pm.removeChild(k));
              const su = el(out, 'styleUrl', '#geokmz_poly');
              const after = kids(pm).find(k => !['name', 'visibility', 'open', 'description', 'Snippet', 'address', 'phoneNumber', 'LookAt', 'Camera', 'TimeStamp', 'TimeSpan', 'Region'].includes(ln(k)));
              pm.insertBefore(su, after || null);
            }
          });
        }
      }
      D.appendChild(folder);
      if (!anchor) anchor = folder;
      Object.entries(src.files || {}).forEach(([p, data]) => { files[dirPre + p] = data; });
    });
    if (allLL.length) {
      const pts = allLL.map(c => ({ lon: c[0], lat: c[1] }));
      const la = new DOMParserC().parseFromString(`<x xmlns="${KML_NS}">${lookAt(pts)}</x>`, 'text/xml');
      const lk = kids(la.documentElement)[0];
      const dsc = kid(D, 'description');
      if (lk) D.insertBefore(cloneInto(out, lk), dsc ? dsc.nextSibling : null);
    }
    let kml = new XMLSerializerC().serializeToString(out);
    if (!/^<\?xml/.test(kml)) kml = '<?xml version="1.0" encoding="UTF-8"?>\n' + kml;
    return { kml, files };
  }
  function descAll(n) { const o = []; (function w(x) { for (let c = x.firstChild; c; c = c.nextSibling) { o.push(c); if (c.nodeType === 1) w(c); } })(n); return o; }
  function setText(n, v) { while (n.firstChild) n.removeChild(n.firstChild); n.appendChild(n.ownerDocument.createTextNode(v)); }

  async function mergeToKMZ(sources, opts) {
    const { kml, files } = mergeSources(sources, opts);
    const zip = new JSZip();
    zip.file('doc.kml', kml);
    Object.entries(files).forEach(([p, d]) => zip.file(p, d));
    return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } }), kml };
  }

  /** Convierte un KML a GeoJSON simple para la vista previa del mapa */
  function toGeoJSON(features) {
    return {
      type: 'FeatureCollection',
      features: features.map(f => {
        let geometry;
        if (f.type === 'Punto') geometry = { type: 'Point', coordinates: (f.coords[0] || [0, 0]).slice(0, 2) };
        else if (f.type === 'Línea') geometry = { type: 'LineString', coordinates: f.coords.map(c => c.slice(0, 2)) };
        else geometry = { type: 'Polygon', coordinates: f.rings.map(r => r.map(c => c.slice(0, 2))) };
        return { type: 'Feature', properties: { name: f.name, kind: f.type }, geometry };
      })
    };
  }

  return {
    VERSION: '1.3.0', BRAND, CRS, getCRS, toLonLat, toUTM, zoneFromLon, parseNumber, parseGeo,
    kmlColor, fromKmlColor, shade, safeFileName, esc,
    ICONS, iconSVG, guessIcon, guessColor, PALETTE, SEMAFORO,
    detectTable, detectColumns, analyzeColumns, groupRows, nameKey, preparePoints, checkPoints, categoriesOf, strataHTML, buildPointsKML, buildPointsKMZ, packKMZ,
    parseKML, readKMZ, analyze, featuresToTables, mergeSources, mergeToKMZ, toGeoJSON
  };
});
