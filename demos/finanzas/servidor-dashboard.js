/**
 * Análisis de ingresos, egresos y honorarios 2026 — Web App de Google Apps Script
 *
 * Lee la pestaña ESTRUCTURA_DEFINITIVA de las planillas de egresos y honorarios,
 * y las hojas por área de la planilla de facturas de venta (ingresos), y sirve
 * el dashboard. La página vuelve a pedir los datos cada minuto.
 *
 * Privacidad: al navegador solo llegan las columnas que el dashboard usa.
 * Nunca se envían RUT, nombres de personas a honorarios, n° de documento,
 * descripciones ni observaciones. Las personas se cuentan con un código
 * anónimo (hash del RUT). Los nombres de proveedores de egresos solo se
 * envían si MOSTRAR_PROVEEDORES = true, y los de clientes de facturas solo si
 * MOSTRAR_CLIENTES = true (nunca su RUT).
 */
const CONFIG = {
  egresos:    { spreadsheetId: 'demo-egresos',    sheet: 'ESTRUCTURA_DEFINITIVA' },
  honorarios: { spreadsheetId: 'demo-honorarios', sheet: 'ESTRUCTURA_DEFINITIVA' },
  // Facturas de venta: una hoja por área. La hoja "Resumen" aporta el dólar observado del mes.
  facturas:   { spreadsheetId: 'demo-facturas', resumen: 'Resumen' },
};

// true: muestra el ranking de proveedores (incluye personas que reciben reembolsos).
// Déjalo en false si la página va a ser pública.
const MOSTRAR_PROVEEDORES = true;
// true: muestra el ranking de clientes de facturas de venta.
const MOSTRAR_CLIENTES = true;
// Panel de detalle (clic en una barra ya filtrada): muestra los movimientos con todas sus columnas,
// salvo RUT y nombres de personas. Ponlo en false si la página va a ser pública.
const DETALLE_MOVIMIENTOS = true;
// Dentro del detalle, incluir los pagos de honorarios (sin RUT ni nombre).
const DETALLE_HONORARIOS = true;
// Máximo de movimientos por tipo que se envían al panel.
const LIMITE_DETALLE = 1000;

const TITULO = 'Análisis de ingresos, egresos y honorarios 2026';
const TZ = 'America/Santiago';


/** La página llama a esta función. */
function getData() {
  const out = { at: new Date().toISOString(), mostrarProveedores: MOSTRAR_PROVEEDORES };
  out.egresos = safe_(function () { return leerEgresos_(); });
  out.honorarios = safe_(function () { return leerHonorarios_(); });
  out.facturas = CONFIG.facturas && !/^PEGAR_/.test(CONFIG.facturas.spreadsheetId)
    ? safe_(function () { return leerFacturas_(); })
    : { status: 'off', message: 'Falta el ID de la planilla de facturas en CONFIG' };
  out.mostrarClientes = MOSTRAR_CLIENTES;
  return out;
}

function safe_(fn) {
  try { return { status: 'ok', rows: fn() }; }
  catch (e) { return { status: 'error', message: String(e && e.message || e) }; }
}

/* ---------------- lectura ---------------- */

function tabla_(cfg) {
  const sh = SpreadsheetApp.openById(cfg.spreadsheetId).getSheetByName(cfg.sheet);
  if (!sh) throw new Error('No existe la pestaña "' + cfg.sheet + '"');
  const values = sh.getDataRange().getValues();
  const head = (values.shift() || []).map(function (h) { return String(h).trim().toLowerCase(); });
  const col = function (name, obligatoria) {
    const i = head.indexOf(name);
    if (i < 0 && obligatoria) throw new Error('Falta la columna "' + name + '" en ' + cfg.sheet);
    return i;
  };
  const filas = values.filter(function (r) { return r.some(function (v) { return v !== '' && v !== null; }); });
  return { filas: filas, col: col, head: head };
}

function leerEgresos_(det) {
  const t = tabla_(CONFIG.egresos);
  const c = {
    id: t.col('id_movimiento', false), emision: t.col('fecha_emision', true), pago: t.col('fecha_pago', false),
    venc: t.col('fecha_vencimiento', false), area: t.col('area', true), cc: t.col('centro_costo', true),
    fin: t.col('financiamiento', true), tg: t.col('tipo_gasto', false), td: t.col('tipo_documento', false),
    prov: t.col('proveedor', false), total: t.col('total', true), iva: t.col('iva', false), est: t.col('estado_pago', false),
  };
  if (det) det.head = t.head;
  return t.filas.map(function (r) {
    return {
      m: mes_(r[c.emision]) || mes_(r[c.pago]) || 'Sin fecha',
      area: txt_(r[c.area]), cc: txt_(r[c.cc]), fin: txt_(r[c.fin]),
      tg: txt_(get_(r, c.tg)), td: txt_(get_(r, c.td)),
      prov: MOSTRAR_PROVEEDORES ? txt_(get_(r, c.prov)) : '',
      monto: num_(r[c.total]),
      iva: num_(get_(r, c.iva)),
      est: txt_(get_(r, c.est)),
      venc: fecha_(get_(r, c.venc)),
      _r: det ? r : undefined,
    };
  });
}

function leerHonorarios_(det) {
  const t = tabla_(CONFIG.honorarios);
  const c = {
    periodo: t.col('periodo', true), rut: t.col('rut', false), cat: t.col('categoria', false),
    area: t.col('area', true), cc: t.col('centro_costo', true), fin: t.col('financiamiento', true),
    td: t.col('tipo_documento', false), bruto: t.col('monto_bruto', true),
    ret: t.col('monto_retencion', false), liq: t.col('monto_liquido', false), est: t.col('estado_pago', false),
  };
  if (det) det.head = t.head;
  return t.filas.map(function (r) {
    return {
      m: mes_(r[c.periodo]) || 'Sin fecha',
      area: txt_(r[c.area]), cc: txt_(r[c.cc]), fin: txt_(r[c.fin]),
      cat: txt_(get_(r, c.cat)), td: txt_(get_(r, c.td)),
      pid: anon_(get_(r, c.rut)),
      monto: num_(r[c.bruto]), ret: num_(get_(r, c.ret)), liq: num_(get_(r, c.liq)),
      est: txt_(get_(r, c.est)),
      _r: det ? r : undefined,
    };
  });
}

/* ---------------- facturas de venta (ingresos) ---------------- */

/**
 * Una fila por factura VIGENTE. Montos en pesos:
 *  - neto: sin IVA (exento + neto). total: con IVA.
 *  - Facturas en USD/EUR (exportación, sin IVA): pesos según SII; si aún no están en el SII,
 *    monto × tipo de cambio de la factura; si no hay, USD × dólar observado del mes (hoja Resumen).
 */
function leerFacturas_(det) {
  const ss = SpreadsheetApp.openById(CONFIG.facturas.spreadsheetId);
  const dolar = dolarDelMes_(ss.getSheetByName(CONFIG.facturas.resumen || 'Resumen'));
  const cat = catalogoCentros_();
  const out = [];
  ss.getSheets().forEach(function (sh) {
    const v = sh.getDataRange().getValues();
    let hi = -1;
    for (let i = 0; i < Math.min(12, v.length); i++) {
      const h = v[i].map(function (x) { return norm_(x); });
      if (h.indexOf('folio') >= 0 && h.indexOf('estado') >= 0 && h.indexOf('monto neto (clp)') >= 0) { hi = i; break; }
    }
    if (hi < 0) return;
    const h = v[hi].map(function (x) { return norm_(x); });
    const c = function (n) { return h.indexOf(n); };
    if (det && !det.head) det.head = v[hi].map(function (x) { return String(x).trim(); });
    const col = {
      folio: c('folio'), est: c('estado'), fecha: c('fecha emision'), mon: c('moneda factura'), usd: c('monto usd'), eur: c('monto eur'),
      ex: c('monto exento (clp)'), neto: c('monto neto (clp)'), iva: c('iva (clp)'), total: c('total (clp)'),
      tc: c('tipo de cambio de la factura'), sii: c('equivalente clp en sii (referencia)'),
      cli: c('cliente (razon social)'), cc: c('centro de costo'), td: c('tipo documento'),
    };
    // el área sale del título de la hoja ("... - Área TT"); si no, del nombre de la hoja
    const tit = String(v[0][0] || ''), m = tit.match(/Área\s+(.+)$/i);
    const area = (m ? m[1] : sh.getName()).trim();
    for (let i = hi + 1; i < v.length; i++) {
      const r = v[i];
      if (!String(get_(r, col.folio)).trim()) continue;               // filas vacías o de totales
      if (norm_(get_(r, col.est)) !== 'vigente') continue;            // solo vigentes (como la planilla)
      const mon = String(get_(r, col.mon) || 'CLP').trim().toUpperCase();
      const mes = mes_(get_(r, col.fecha)) || 'Sin fecha';
      let neto, total, estimado = false;
      const ext = mon === 'CLP' ? 0 : num_(get_(r, mon === 'EUR' ? col.eur : col.usd));
      if (mon === 'CLP') {
        neto = num_(get_(r, col.ex)) + num_(get_(r, col.neto));
        total = num_(get_(r, col.total)) || neto + num_(get_(r, col.iva));
      } else {
        neto = num_(get_(r, col.sii));
        if (!neto && num_(get_(r, col.tc))) { neto = ext * num_(get_(r, col.tc)); estimado = true; }
        if (!neto && mon === 'USD' && dolar[mes]) { neto = ext * dolar[mes]; estimado = true; }
        total = neto;
      }
      // el centro de la factura se cruza con el catálogo (mismo nombre, sin importar tildes ni mayúsculas)
      const ccH = txt_(get_(r, col.cc)), enCat = cat[norm_(ccH)];
      out.push({
        m: mes, area: txt_(area), ccH: ccH, cc: enCat ? enCat.centro : '', fin: enCat ? enCat.fin : '', td: txt_(get_(r, col.td)), mon: mon,
        cli: MOSTRAR_CLIENTES ? txt_(get_(r, col.cli)) : '',
        neto: Math.round(neto), total: Math.round(total), est: estimado ? 1 : 0, ext: ext,
        _r: det ? reordenar_(det.head, v[hi], r) : undefined,
      });
    }
  });
  return out;
}

/** Ordena una fila según los encabezados de la primera hoja (por si una hoja tiene columnas en otro orden). */
function reordenar_(head, hFila, r) {
  const hn = hFila.map(function (x) { return norm_(x); });
  return head.map(function (h) { const i = hn.indexOf(norm_(h)); return i >= 0 ? r[i] : ''; });
}

/* ---------------- detalle de movimientos (panel lateral) ---------------- */

/**
 * q = { sets: ['in','eg','ho'], area, cc, fin, desde, hasta, iva: 'sin'|'con', corte: { campo: valor } }
 * Devuelve, por tipo, las columnas permitidas y los movimientos que cumplen los filtros.
 * Nunca envía RUT ni nombres de personas.
 */
function getDetalle(q) {
  if (!DETALLE_MOVIMIENTOS) return { ok: false, error: 'El detalle de movimientos está desactivado en esta versión del dashboard.' };
  q = q || {};
  const out = { ok: true, sets: {} };
  (q.sets || []).forEach(function (set) {
    if (set === 'ho' && !DETALLE_HONORARIOS) { out.sets.ho = { off: true }; return; }
    const det = {};
    let rows;
    if (set === 'eg') rows = leerEgresos_(det);
    else if (set === 'ho') rows = leerHonorarios_(det);
    else if (set === 'in') {
      if (/^PEGAR_/.test(CONFIG.facturas.spreadsheetId)) return;
      rows = leerFacturas_(det).map(function (r) {
        r.cc = r.cc || 'Fuera del catálogo: ' + r.ccH; r.fin = r.fin || 'Sin dato'; r.cli = r.cli || 'Sin dato'; return r;
      });
    } else return;
    const monto = function (r) { return set === 'in' ? (q.iva === 'con' ? r.total : r.neto) : set === 'eg' && q.iva !== 'con' ? r.monto - (r.iva || 0) : r.monto; };
    const sel = rows.filter(function (r) { return pasaDetalle_(r, q); });
    // columnas visibles: todas menos RUT, nombres de personas y columnas internas
    const head = det.head || [];
    const ver = head.map(function (h) {
      const n = norm_(h);
      if (!n || /(^|[^a-z])(rut|nombre)([^a-z]|$)/.test(n) || n === 'ref_nomina') return false;
      if (set === 'eg' && n === 'proveedor' && !MOSTRAR_PROVEEDORES) return false;
      if (set === 'in' && /^cliente/.test(n) && !MOSTRAR_CLIENTES) return false;
      return true;
    });
    const idx = head.map(function (h, i) { return i; }).filter(function (i) { return ver[i]; });
    const hn = head.map(function (h) { return norm_(h); });
    const v = function (r, n) { const i = hn.indexOf(n); return i >= 0 && ver[i] ? r._r[i] : ''; };
    const fmt = function (x) { return x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd') : x; };
    const lista = sel.map(function (r) {
      let s;
      if (set === 'eg') s = { ref: v(r, 'id_movimiento'), fecha: fmt(v(r, 'fecha_emision')) || r.m, txt: v(r, 'proveedor') || v(r, 'descripcion'), sub: [r.tg, r.cc].join(' · '), est: r.est };
      else if (set === 'ho') s = { ref: v(r, 'id_pago'), fecha: r.m, txt: r.cat, sub: [r.cc, v(r, 'folio') ? 'boleta ' + v(r, 'folio') : ''].filter(String).join(' · '), est: r.est };
      else s = { ref: 'Folio ' + v(r, 'folio'), fecha: fmt(v(r, 'fecha emision')) || r.m, txt: (MOSTRAR_CLIENTES ? v(r, 'cliente (razon social)') : '') || v(r, 'glosa / hito'), sub: [r.td, r.cc].join(' · '), est: r.mon !== 'CLP' ? r.mon + (r.est ? ' (estimado)' : '') : '' };
      s.monto = Math.round(monto(r));
      return { s: s, f: idx.map(function (i) { return fmt(r._r[i]); }) };
    }).sort(function (a, b) { return String(b.s.fecha).localeCompare(String(a.s.fecha)); });
    out.sets[set] = {
      cols: idx.map(function (i) { return head[i]; }), n: lista.length,
      suma: lista.reduce(function (a, x) { return a + x.s.monto; }, 0),
      rows: lista.slice(0, LIMITE_DETALLE),
    };
  });
  return out;
}

function pasaDetalle_(r, q) {
  const eq = function (a, b) { return norm_(a) === norm_(b); };
  if (q.area && !eq(r.area, q.area)) return false;
  if (q.cc && !eq(r.cc, q.cc)) return false;
  if (q.fin && !eq(r.fin, q.fin)) return false;
  if ((q.desde || q.hasta) && r.m === 'Sin fecha') return false;
  if (q.desde && r.m < q.desde) return false;
  if (q.hasta && r.m > q.hasta) return false;
  const c = q.corte || {};
  for (const k in c) if (!eq(r[k], c[k])) return false;
  return true;
}

/** Centros del catálogo (hoja CATALOGO de la planilla de egresos): { centro normalizado: {centro, area, fin} }. */
function catalogoCentros_() {
  const out = {};
  try {
    const sh = SpreadsheetApp.openById(CONFIG.egresos.spreadsheetId).getSheetByName('CATALOGO');
    if (!sh) return out;
    sh.getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[1] || '').trim()) out[norm_(r[1])] = { area: String(r[0] || '').trim(), centro: String(r[1]).trim(), fin: String(r[2] || '').trim() };
    });
  } catch (e) { /* sin catálogo, los ingresos quedan sin centro */ }
  return out;
}

/** Lee la tabla "Dólar observado promedio del mes" de la hoja Resumen: { 'yyyy-MM': valor }. */
function dolarDelMes_(sh) {
  const out = {};
  if (!sh) return out;
  const v = sh.getDataRange().getValues();
  const MES = { ene: 1, feb: 2, mar: 3, abr: 4, may: 5, jun: 6, jul: 7, ago: 8, sep: 9, oct: 10, nov: 11, dic: 12 };
  for (let i = 0; i < v.length; i++) {
    const j = v[i].map(function (x) { return norm_(x); }).indexOf('dolar observado promedio del mes');
    if (j < 0) continue;
    for (let k = i + 1; k < v.length; k++) {
      const mm = norm_(v[k][0]).match(/^([a-z]{3})\w*\s+(\d{4})$/);
      if (!mm) break;
      if (MES[mm[1]] && num_(v[k][j])) out[mm[2] + '-' + ('0' + MES[mm[1]]).slice(-2)] = num_(v[k][j]);
    }
    break;
  }
  return out;
}

function norm_(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }

/* ---------------- utilidades ---------------- */

function get_(r, i) { return i >= 0 ? r[i] : ''; }
function txt_(v) { const s = String(v == null ? '' : v).trim(); return s || 'Sin dato'; }
function num_(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '').replace(/[$\s.]/g, '').replace(',', '.');
  const n = Number(s);
  return isFinite(n) ? n : 0;
}
function mes_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM');
  const m = String(v || '').match(/^(\d{4})-(\d{2})/);
  return m ? m[1] + '-' + m[2] : '';
}
function fecha_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const m = String(v || '').match(/^\d{4}-\d{2}-\d{2}/);
  return m ? m[0] : '';
}
function anon_(rut) {
  const s = String(rut || '').replace(/[^0-9kK]/g, '').toUpperCase();
  if (!s) return '';
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'demo:' + s);
  return Utilities.base64EncodeWebSafe(d).slice(0, 12);
}

