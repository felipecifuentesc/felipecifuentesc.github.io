const CONFIG = {
  egresos:    { spreadsheetId: 'demo-egresos',    sheet: 'ESTRUCTURA_DEFINITIVA' },
  honorarios: { spreadsheetId: 'demo-honorarios', sheet: 'ESTRUCTURA_DEFINITIVA' },
};


/**
 * Registro de Egresos y Honorarios 2026 — Web App de Google Apps Script
 *
 * Archivos del proyecto:
 *   Config.gs       IDs de las planillas (el único archivo con datos propios)
 *   Code.gs         este archivo: carga del formulario, guardado de egresos, escritura en la base
 *   Nomina.gs       Honorarios Mensual (hojas NOMINA y NOMINA_SECCIONES)
 *   Movimientos.gs  ver, modificar y eliminar movimientos ya ingresados
 *   Catalogo.gs     áreas, centros de costo, financiamientos y proyectos (alta y archivo)
 *   Index.html      la página
 *
 * Escribe en la pestaña ESTRUCTURA_DEFINITIVA de cada planilla, solo en las columnas de ingreso:
 * las fórmulas (área, financiamiento por defecto, IVA, total, id_pago, retención, líquido) no se tocan.
 * Cada cambio queda registrado en la pestaña REGISTRO_WEB.
 */
const TZ = 'America/Santiago';
const HOJA_LOG = 'REGISTRO_WEB';
const SIN_RETENCION = ['Convenio', 'Ad honorem', 'Sin documento'];


/* ================= datos para armar el formulario ================= */

function getFormulario() {
  const out = { usuario: usuario_(), hoy: Utilities.formatDate(hoy_(), TZ, 'yyyy-MM') };
  try { asegurarProyectos_(); } catch (e) { /* si falla, el formulario igual carga */ }
  out.egresos = intentar_(function () {
    const ss = abrir_('egresos'), t = tabla_(ss.getSheetByName(CONFIG.egresos.sheet));
    const listas = columnas_(ss.getSheetByName('LISTAS'));
    const cat = catalogo_(ss);
    const provs = {};
    t.filas.forEach(function (r) {
      const rut = s_(r[t.c.rut_proveedor]), nom = s_(r[t.c.proveedor]);
      if (nom) provs[(rut || '') + '|' + nom] = { rut: rut, nombre: nom };
    });
    return {
      tiposDocumento: listas.tipo_documento || [], divisas: listas.divisa || [], estadosPago: listas.estado_pago || [],
      tiposGasto: unicos_(t.filas.map(function (r) { return r[t.c.tipo_gasto]; })),
      proyectos: cat.proyectos, proyArchivados: cat.proyArchivados,
      centros: cat.centros, financiamientos: cat.financiamientos, finArchivados: cat.finArchivados,
      proveedores: Object.keys(provs).map(function (k) { return provs[k]; }).sort(function (a, b) { return a.nombre.localeCompare(b.nombre, 'es'); }),
      siguienteId: siguienteIdEgreso_(t),
    };
  });
  out.honorarios = intentar_(function () {
    const ss = abrir_('honorarios'), t = tabla_(ss.getSheetByName(CONFIG.honorarios.sheet));
    const listas = columnas_(ss.getSheetByName('LISTAS'));
    const cat = catalogo_(ss);
    const personas = {};
    t.filas.forEach(function (r) {
      const rut = s_(r[t.c.rut]), nom = s_(r[t.c.nombre]);
      if (!nom) return;
      personas[(rut || '') + '|' + nom] = { rut: rut, nombre: nom, categoria: s_(r[t.c.categoria]), centro: s_(r[t.c.centro_costo]), tipo_documento: s_(r[t.c.tipo_documento]) };
    });
    return {
      tiposDocumento: listas.tipo_documento || [], estadosSolicitud: listas.estado_solicitud || [], estadosPago: listas.estado_pago || [],
      categorias: unicos_(t.filas.map(function (r) { return r[t.c.categoria]; })),
      proyectos: cat.proyectos, proyArchivados: cat.proyArchivados,
      centros: cat.centros, financiamientos: cat.financiamientos, finArchivados: cat.finArchivados, tasas: tasas_(ss),
      personas: Object.keys(personas).map(function (k) { return personas[k]; }).sort(function (a, b) { return a.nombre.localeCompare(b.nombre, 'es'); }),
    };
  });
  return out;
}

/* ================= campos de cada tipo ================= */

const CAMPOS_EGRESO = {
  // campo: tipo
  tipo_documento: 'texto', n_documento: 'textoPlano', fecha_emision: 'fecha', fecha_vencimiento: 'fecha', fecha_pago: 'fecha',
  rut_proveedor: 'textoPlano', proveedor: 'texto', descripcion: 'texto', tipo_gasto: 'texto', centro_costo: 'texto',
  proyecto: 'texto', cuenta_contable: 'texto', divisa: 'texto', tipo_cambio: 'numero', monto_neto: 'numero', monto_exento: 'numero',
  estado_pago: 'texto', n_rendicion: 'texto', link_documento: 'texto', url_documento: 'texto', observaciones: 'texto', tiene_pendientes: 'texto',
};
const CAMPOS_HONORARIO = {
  periodo: 'textoPlano', rut: 'textoPlano', nombre: 'texto', categoria: 'texto', centro_costo: 'texto', proyecto: 'texto',
  tipo_documento: 'texto', folio: 'textoPlano', fecha_emision: 'fecha', fecha_pago: 'fecha', monto_bruto: 'numero',
  estado_solicitud: 'texto', estado_pago: 'texto', id_movimiento_erp: 'textoPlano', observaciones: 'texto', tiene_pendientes: 'texto',
};
/** Columna que se agrega al final de ESTRUCTURA_DEFINITIVA de honorarios para unir cada movimiento con su línea mensual. */
const COL_REF = 'ref_nomina';

/* ================= egresos ================= */

function guardarEgreso(d, confirmado) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('egresos'), sh = ss.getSheetByName(CONFIG.egresos.sheet), t = tabla_(sh);
    const v = validarEgreso_(t, d, 0);
    if (v.error) return { ok: false, error: v.error };
    if (v.avisos.length && !confirmado) return { ok: false, avisos: v.avisos };
    const id = siguienteIdEgreso_(t);
    const fila = filaLibre_(sh, t, 'id_movimiento');
    escribirFila_(sh, t, fila, Object.assign({}, d, { id_movimiento: id }), Object.assign({ id_movimiento: 'textoPlano' }, CAMPOS_EGRESO), d.financiamiento_manual ? { financiamiento: d.financiamiento_manual } : null);
    SpreadsheetApp.flush();
    log_(ss, 'egreso', id, fila, d.proveedor + ' · ' + (num_(d.monto_neto) + num_(d.monto_exento)));
    return { ok: true, id: id, fila: fila, siguienteId: siguienteIdEgreso_(tabla_(sh)) };
  } finally { lock.releaseLock(); }
}

/** excluirFila: al modificar un movimiento, no compararlo consigo mismo. */
function validarEgreso_(t, d, excluirFila) {
  const faltan = requeridos_(d, ['tipo_documento', 'fecha_emision', 'proveedor', 'centro_costo', 'divisa', 'estado_pago']);
  if (!num_(d.monto_neto) && !num_(d.monto_exento)) faltan.push('monto neto o exento');
  if (faltan.length) return { error: 'Faltan datos: ' + faltan.join(', ') };
  const avisos = [];
  if (d.rut_proveedor && !rutValido_(d.rut_proveedor)) avisos.push('El RUT ' + d.rut_proveedor + ' no tiene un dígito verificador válido.');
  const folio = s_(d.n_documento).toUpperCase(), rutN = normRut_(d.rut_proveedor), provN = norm_(d.proveedor);
  if (folio && folio !== 'PENDIENTE') {
    t.filas.forEach(function (r, i) {
      if (t.nums[i] === excluirFila) return;
      const mismoEmisor = rutN ? normRut_(r[t.c.rut_proveedor]) === rutN : norm_(r[t.c.proveedor]) === provN;
      if (mismoEmisor && s_(r[t.c.n_documento]).toUpperCase() === folio && s_(r[t.c.tipo_documento]) === s_(d.tipo_documento))
        avisos.push('Ya existe ' + s_(r[t.c.id_movimiento]) + ' con el mismo emisor, tipo de documento y folio ' + folio + '.');
    });
  }
  if (d.fecha_vencimiento && d.fecha_emision && d.fecha_vencimiento < d.fecha_emision) avisos.push('La fecha de vencimiento es anterior a la de emisión.');
  return { avisos: avisos };
}

/* ================= honorarios ================= */

/** Abre la planilla de honorarios una vez (se reutiliza al confirmar varias líneas) y asegura la columna ref_nomina. */
function contextoHonorarios_() {
  const ss = abrir_('honorarios'), sh = ss.getSheetByName(CONFIG.honorarios.sheet);
  let t = tabla_(sh);
  if (t.c[COL_REF] === undefined) {
    const col = sh.getLastColumn() + 1;
    sh.getRange(1, col).setValue(COL_REF).setFontWeight('bold');
    t = tabla_(sh);
  }
  return { ss: ss, sh: sh, t: t };
}

function validarHonorario_(ctx, d, excluirFila) {
  const faltan = requeridos_(d, ['periodo', 'nombre', 'centro_costo', 'tipo_documento', 'monto_bruto', 'estado_pago']);
  const conDoc = SIN_RETENCION.indexOf(s_(d.tipo_documento)) < 0;
  if (conDoc && !d.fecha_emision) faltan.push('fecha de emisión (necesaria para la retención)');
  if (faltan.length) return { error: 'Faltan datos: ' + faltan.join(', ') };
  if (!/^\d{4}-\d{2}$/.test(s_(d.periodo))) return { error: 'El período debe tener el formato AAAA-MM.' };
  const t = ctx.t, avisos = [];
  if (d.rut && !rutValido_(d.rut)) avisos.push('El RUT ' + d.rut + ' no tiene un dígito verificador válido.');
  const rutN = normRut_(d.rut), folio = s_(d.folio);
  t.filas.forEach(function (r, i) {
    if (t.nums[i] === excluirFila) return;
    if (!rutN || normRut_(r[t.c.rut]) !== rutN) return;
    const id = s_(r[t.c.id_pago]) || 'un registro';
    if (folio && s_(r[t.c.folio]) === folio) avisos.push('Ya existe ' + id + ' con el mismo RUT y folio ' + folio + '.');
    else if (mesTxt_(r[t.c.periodo]) === s_(d.periodo) && num_(r[t.c.monto_bruto]) === num_(d.monto_bruto))
      avisos.push('Ya existe ' + id + ' para la misma persona, período y monto.');
  });
  return { avisos: avisos };
}

/** Valida e inserta un honorario. No toma el lock ni hace flush: lo hace quien la llama. */
function insertarHonorario_(ctx, d, confirmado) {
  const v = validarHonorario_(ctx, d, 0);
  if (v.error) return { ok: false, error: v.error };
  if (v.avisos.length && !confirmado) return { ok: false, avisos: v.avisos };
  const fila = filaLibre_(ctx.sh, ctx.t, 'periodo');
  escribirFila_(ctx.sh, ctx.t, fila, d, Object.assign({ ref_nomina: 'textoPlano' }, CAMPOS_HONORARIO), d.financiamiento_manual ? { financiamiento: d.financiamiento_manual } : null);
  // para que la validación de duplicados de las siguientes líneas considere esta
  const fake = []; Object.keys(ctx.t.c).forEach(function (k) { fake[ctx.t.c[k]] = d[k] !== undefined ? d[k] : ''; });
  ctx.t.filas.push(fake); ctx.t.nums.push(fila);
  return { ok: true, fila: fila };
}

/* ================= escritura ================= */

/** Primera fila después de la última con datos en la columna clave. Si no quedan filas preparadas, agrega una copiando las fórmulas de la anterior. */
function filaLibre_(sh, t, clave) {
  const col = t.c[clave] + 1;
  const vals = sh.getRange(2, col, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  let ultima = 1;
  for (let i = vals.length - 1; i >= 0; i--) { if (s_(vals[i][0]) !== '') { ultima = i + 2; break; } }
  const fila = ultima + 1;
  if (fila > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  const ancho = sh.getLastColumn();
  const formulas = sh.getRange(fila, 1, 1, ancho).getFormulas()[0];
  if (fila > 2 && formulas.every(function (f) { return !f; })) {
    // fila sin fórmulas preparadas: copiar formato, validaciones y fórmulas de la fila anterior y limpiar los valores
    const prev = sh.getRange(fila - 1, 1, 1, ancho);
    prev.copyTo(sh.getRange(fila, 1, 1, ancho));
    const pf = prev.getFormulas()[0];
    pf.forEach(function (f, j) { if (!f) sh.getRange(fila, j + 1).clearContent(); });
  }
  return fila;
}

/**
 * Escribe una fila completa en una sola operación. Las celdas con fórmula se reescriben con
 * su misma fórmula (no cambian), salvo las de "extras", que reemplazan la fórmula a propósito.
 */
function escribirFila_(sh, t, fila, datos, campos, extras) {
  const ancho = sh.getLastColumn();
  const rg = sh.getRange(fila, 1, 1, ancho);
  const formulas = rg.getFormulas()[0], valores = rg.getValues()[0], formatos = rg.getNumberFormats()[0];
  const out = valores.map(function (v, j) { return formulas[j] ? formulas[j] : v; });
  const poner = function (campo, tipo, valor, forzar) {
    const j = t.c[campo];
    if (j === undefined || j < 0 || j >= ancho) return;
    if (formulas[j] && !forzar) return; // nunca escribir sobre una fórmula
    if (valor === '' || valor === null || valor === undefined) { out[j] = formulas[j] && !forzar ? formulas[j] : ''; return; }
    if (tipo === 'fecha') out[j] = fecha_(valor);
    else if (tipo === 'numero') out[j] = num_(valor);
    else if (tipo === 'textoPlano') { formatos[j] = '@'; out[j] = String(valor).trim(); }
    else out[j] = String(valor).trim();
  };
  Object.keys(campos).forEach(function (campo) { poner(campo, campos[campo], datos[campo], false); });
  if (extras) Object.keys(extras).forEach(function (campo) { poner(campo, 'texto', extras[campo], true); });
  rg.setNumberFormats([formatos]);
  rg.setValues([out]);
}

/**
 * Al modificar un movimiento: las columnas que en las filas preparadas son fórmula (área, financiamiento,
 * IVA, total, tasa, retención, líquido) vuelven a ser fórmula en esta fila, para que se recalculen.
 * Las filas históricas traen esos campos como valores fijos. "excluir" = columnas que se dejan como están
 * (los ids y el financiamiento cuando se eligió uno manual).
 */
function asegurarFormulas_(sh, t, fila, excluir) {
  const ancho = sh.getLastColumn();
  const plantilla = filaPlantilla_(sh, t, ancho);
  if (!plantilla) return 0;
  const fp = sh.getRange(plantilla, 1, 1, ancho).getFormulas()[0], fa = sh.getRange(fila, 1, 1, ancho).getFormulas()[0];
  const nombres = {}; Object.keys(t.c).forEach(function (k) { nombres[t.c[k]] = k; });
  let n = 0;
  for (let j = 0; j < ancho; j++) {
    if (!fp[j] || fa[j] || excluir.indexOf(nombres[j]) >= 0) continue;
    sh.getRange(plantilla, j + 1).copyTo(sh.getRange(fila, j + 1));
    n++;
  }
  return n;
}

/** Una fila preparada con fórmulas: la primera vacía después de los datos, o la última con datos que tenga fórmulas. */
function filaPlantilla_(sh, t, ancho) {
  const ultima = t.nums.length ? Math.max.apply(null, t.nums) : 1;
  for (let r = ultima + 1; r <= Math.min(ultima + 5, sh.getMaxRows()); r++) if (sh.getRange(r, 1, 1, ancho).getFormulas()[0].some(Boolean)) return r;
  for (let r = ultima; r >= Math.max(2, ultima - 30); r--) if (sh.getRange(r, 1, 1, ancho).getFormulas()[0].some(Boolean)) return r;
  return 0;
}

function log_(ss, tipo, id, fila, detalle) {
  logVarios_(ss, [[hoy_(), usuario_(), tipo, id, fila, detalle]]);
}

function logVarios_(ss, filas) {
  if (!filas.length) return;
  let sh = ss.getSheetByName(HOJA_LOG);
  if (!sh) { sh = ss.insertSheet(HOJA_LOG); sh.appendRow(['fecha', 'usuario', 'tipo', 'id', 'fila', 'detalle']); sh.setFrozenRows(1); }
  sh.getRange(sh.getLastRow() + 1, 1, filas.length, 6).setValues(filas);
}

/* ================= lectura ================= */

function abrir_(k) { return SpreadsheetApp.openById(CONFIG[k].spreadsheetId); }

/** Lee ESTRUCTURA_DEFINITIVA: c = columna por encabezado, filas = filas con datos, nums = su número de fila en la hoja. */
function tabla_(sh) {
  if (!sh) throw new Error('No existe la pestaña ESTRUCTURA_DEFINITIVA');
  const v = sh.getDataRange().getValues();
  const head = v.shift().map(function (h) { return String(h).trim().toLowerCase(); });
  const c = {}; head.forEach(function (h, i) { if (h && c[h] === undefined) c[h] = i; });
  const clave = c.id_movimiento !== undefined ? c.id_movimiento : c.periodo;
  const filas = [], nums = [];
  v.forEach(function (r, i) { if (s_(r[clave]) !== '') { filas.push(r); nums.push(i + 2); } });
  return { c: c, filas: filas, nums: nums };
}

function columnas_(sh) {
  const out = {};
  if (!sh) return out;
  const v = sh.getDataRange().getValues(), head = v.shift();
  head.forEach(function (h, j) {
    if (!h) return;
    out[String(h).trim()] = v.map(function (r) { return s_(r[j]); }).filter(Boolean);
  });
  return out;
}

function tasas_(ss) {
  const tasas = {};
  const pr = ss.getSheetByName('PARAM_RETENCION');
  if (pr) pr.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0] !== '' && r[1] !== '') tasas[String(Math.round(Number(r[0])))] = Number(r[1]); });
  return tasas;
}

function siguienteIdEgreso_(t) {
  let max = 0;
  t.filas.forEach(function (r) { const m = s_(r[t.c.id_movimiento]).match(/^MOV-(\d+)/i); if (m) max = Math.max(max, +m[1]); });
  return 'MOV-' + ('000' + (max + 1)).slice(-Math.max(4, String(max + 1).length));
}

/* ================= utilidades ================= */

function intentar_(fn) { try { return Object.assign({ status: 'ok' }, fn()); } catch (e) { return { status: 'error', message: String(e && e.message || e) }; } }
function usuario_() { try { return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail(); } catch (e) { return ''; } }
function s_(v) { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd'); return String(v == null ? '' : v).trim(); }
/** "2026-11-23" → fecha a mediodía (evita que la zona horaria del proyecto la corra al día anterior). */
function fecha_(v) {
  if (v instanceof Date) return v;
  const p = String(v).trim().split('-');
  return p.length === 3 ? new Date(+p[0], +p[1] - 1, +p[2], 12) : String(v);
}
function mesTxt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM');
  const m = String(v == null ? '' : v).match(/^(\d{4})-(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : '';
}
function num_(v) { if (typeof v === 'number') return v; const n = Number(String(v || '').replace(/[$\s.]/g, '').replace(',', '.')); return isFinite(n) ? n : 0; }
function norm_(v) { return s_(v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' '); }
function normRut_(v) { return s_(v).replace(/[^0-9kK]/g, '').toUpperCase(); }
function requeridos_(d, ks) { return ks.filter(function (k) { return s_(d[k]) === ''; }).map(function (k) { return k.replace(/_/g, ' '); }); }
function unicos_(vals) {
  const m = {};
  vals.forEach(function (v) { const s = s_(v); if (!s) return; const k = norm_(s); m[k] = m[k] || {}; m[k][s] = (m[k][s] || 0) + 1; });
  return Object.keys(m).map(function (k) { const f = m[k]; return Object.keys(f).sort(function (a, b) { return f[b] - f[a]; })[0]; }).sort(function (a, b) { return a.localeCompare(b, 'es'); });
}
function rutValido_(rut) {
  const s = normRut_(rut); if (s.length < 2) return false;
  const cuerpo = s.slice(0, -1), dv = s.slice(-1);
  let suma = 0, m = 2;
  for (let i = cuerpo.length - 1; i >= 0; i--) { suma += +cuerpo[i] * m; m = m === 7 ? 2 : m + 1; }
  const r = 11 - (suma % 11), esperado = r === 11 ? '0' : r === 10 ? 'K' : String(r);
  return dv === esperado;
}



/**
 * Catálogo de áreas, centros de costo, financiamientos y proyectos.
 *
 * Lee y escribe la pestaña CATALOGO de las DOS planillas (egresos y honorarios), para que
 * queden siempre iguales:
 *   A área · B centro de costo · C financiamiento por defecto · D archivado (centro)
 *   E lista de financiamientos · F archivado (financiamiento)
 *   G lista de proyectos · H archivado (proyecto)
 * La lista de proyectos se arma sola la primera vez con los proyectos ya usados en las dos planillas.
 * Un área nueva se crea al agregar su primer centro de costo. Archivar un área archiva todos sus centros.
 * Lo archivado deja de ofrecerse en los formularios, pero sigue siendo válido en la planilla y el dashboard.
 */
const ARCHIVADO = 'Archivado';

function catalogo_(ss) {
  const sh = ss.getSheetByName('CATALOGO');
  if (!sh) throw new Error('No existe la pestaña CATALOGO');
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 8).getValues().slice(1);
  const centros = [], fins = [], finArch = [], proys = [], proyArch = [];
  v.forEach(function (r) {
    if (s_(r[0]) && s_(r[1])) centros.push({ area: s_(r[0]), centro: s_(r[1]), financiamiento: s_(r[2]), archivado: esArchivado_(r[3]) });
    if (s_(r[4])) (esArchivado_(r[5]) ? finArch : fins).push(s_(r[4]));
    if (s_(r[6])) (esArchivado_(r[7]) ? proyArch : proys).push(s_(r[6]));
  });
  return { centros: centros, financiamientos: fins, finArchivados: finArch, proyectos: proys, proyArchivados: proyArch };
}

/** Columna de cada lista simple del catálogo (la siguiente columna es su marca de archivado). */
const LISTAS_CAT = {
  financiamiento: { col: 5, activos: 'financiamientos', archivados: 'finArchivados', nombre: 'El financiamiento', nuevo: 'financiamiento' },
  proyecto: { col: 7, activos: 'proyectos', archivados: 'proyArchivados', nombre: 'El proyecto', nuevo: 'proyecto' },
};

/**
 * La primera vez, llena la lista de proyectos (columna G) con los proyectos ya usados en las dos bases,
 * para que lo histórico siga siendo válido. Si la columna ya tiene encabezado, no hace nada.
 */
function asegurarProyectos_() {
  const ps = ['egresos', 'honorarios'].map(function (k) { const ss = abrir_(k); return { k: k, ss: ss, sh: ss.getSheetByName('CATALOGO') }; });
  const faltan = ps.filter(function (p) { return p.sh && !s_(p.sh.getRange(1, 7).getValue()); });
  if (!faltan.length) return;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const usados = {};
    ps.forEach(function (p) {
      const est = p.ss.getSheetByName(CONFIG[p.k].sheet); if (!est) return;
      const t = tabla_(est); if (t.c.proyecto === undefined) return;
      t.filas.forEach(function (r) { const v = s_(r[t.c.proyecto]); if (v && !usados[norm_(v)]) usados[norm_(v)] = v; });
    });
    const lista = Object.keys(usados).map(function (k) { return usados[k]; }).sort(function (a, b) { return a.localeCompare(b, 'es'); });
    faltan.forEach(function (p) {
      if (s_(p.sh.getRange(1, 7).getValue())) return; // otro usuario lo hizo mientras tanto
      p.sh.getRange(1, 7, 1, 2).setValues([['proyectos', 'proyecto_archivado']]);
      if (lista.length) p.sh.getRange(2, 7, lista.length, 1).setValues(lista.map(function (x) { return [x]; }));
      log_(p.ss, 'catálogo', 'proyectos', '', 'Lista inicial con ' + lista.length + ' proyectos ya usados');
      actualizarValidaciones_(p.ss);
    });
  } finally { lock.releaseLock(); }
}

function esArchivado_(v) { return /archiv/i.test(s_(v)); }

/** d = { area, centro, financiamiento } */
function agregarCentro(d) {
  let area = s_(d && d.area), centro = s_(d && d.centro), fin = s_(d && d.financiamiento);
  if (!area || !centro || !fin) return { ok: false, error: 'Completa área, centro de costo y financiamiento por defecto.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const planillas = ['egresos', 'honorarios'].map(function (k) { const ss = abrir_(k); return { k: k, ss: ss, cat: catalogo_(ss) }; });
    // usar la escritura existente si el área o el financiamiento ya existen con otras mayúsculas o tildes
    planillas.forEach(function (p) {
      p.cat.centros.forEach(function (c) { if (norm_(c.area) === norm_(area)) area = c.area; });
      p.cat.financiamientos.concat(p.cat.finArchivados).forEach(function (f) { if (norm_(f) === norm_(fin)) fin = f; });
    });
    for (let i = 0; i < planillas.length; i++) {
      const ya = planillas[i].cat.centros.filter(function (c) { return norm_(c.centro) === norm_(centro); })[0];
      if (ya && norm_(ya.area) !== norm_(area)) return { ok: false, error: 'El centro «' + ya.centro + '» ya existe en el área «' + ya.area + '» (planilla de ' + planillas[i].k + ').' };
    }
    const hecho = [], reactivado = [];
    planillas.forEach(function (p) {
      const sh = p.ss.getSheetByName('CATALOGO');
      asegurarEncabezados_(sh);
      const todasFin = p.cat.financiamientos.concat(p.cat.finArchivados).map(norm_);
      if (todasFin.indexOf(norm_(fin)) < 0) agregarFinEn_(sh, fin);
      else if (p.cat.finArchivados.map(norm_).indexOf(norm_(fin)) >= 0) marcarFin_(sh, fin, false);
      const ya = p.cat.centros.filter(function (c) { return norm_(c.centro) === norm_(centro); })[0];
      if (!ya) {
        const fila = ultimaFilaCentro_(sh) + 1;
        // inserta solo en A:D, sin mover la lista de financiamientos de las columnas E:F
        sh.getRange(fila, 1, 1, 4).insertCells(SpreadsheetApp.Dimension.ROWS);
        sh.getRange(fila, 1, 1, 4).setValues([[area, centro, fin, '']]);
        log_(p.ss, 'catálogo', 'centro de costo', fila, area + ' / ' + centro + ' / ' + fin);
        hecho.push(p.k);
      } else if (ya.archivado) {
        marcarCentros_(sh, [ya.centro], false);
        reactivado.push(p.k);
      }
      actualizarValidaciones_(p.ss);
    });
    const msg = hecho.length ? 'Se agregó «' + centro + '» en ' + (hecho.length === 2 ? 'las dos planillas' : 'la planilla de ' + hecho[0]) + '.'
      : reactivado.length ? 'El centro «' + centro + '» estaba archivado y se reactivó.' : 'El centro ya existía en las dos planillas.';
    return { ok: true, mensaje: msg, catalogo: catalogo_(abrir_('honorarios')) };
  } finally { lock.releaseLock(); }
}

function agregarFinanciamiento(nombre) { return agregarALista_('financiamiento', nombre); }
function agregarProyecto(nombre) { return agregarALista_('proyecto', nombre); }

function agregarALista_(tipo, nombre) {
  const L = LISTAS_CAT[tipo];
  let v = s_(nombre);
  if (!v) return { ok: false, error: 'Escribe el nombre del ' + L.nuevo + '.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const hecho = [], reactivado = [];
    ['egresos', 'honorarios'].forEach(function (k) {
      const ss = abrir_(k), cat = catalogo_(ss), sh = ss.getSheetByName('CATALOGO');
      asegurarEncabezados_(sh);
      if (cat[L.archivados].map(norm_).indexOf(norm_(v)) >= 0) { marcarLista_(sh, L.col, v, false); reactivado.push(k); return; }
      if (cat[L.activos].map(norm_).indexOf(norm_(v)) >= 0) return;
      agregarEnLista_(sh, L.col, v);
      log_(ss, 'catálogo', tipo, '', v);
      actualizarValidaciones_(ss);
      hecho.push(k);
    });
    const msg = hecho.length ? 'Se agregó «' + v + '» en ' + (hecho.length === 2 ? 'las dos planillas' : 'la planilla de ' + hecho[0]) + '.'
      : reactivado.length ? '«' + v + '» estaba archivado y se reactivó.' : 'Ese ' + L.nuevo + ' ya existía.';
    return { ok: true, mensaje: msg, catalogo: catalogo_(abrir_('honorarios')) };
  } finally { lock.releaseLock(); }
}

/**
 * Archiva o reactiva. tipo: 'centro' | 'area' | 'financiamiento'. archivar: true/false.
 * Archivar un área archiva todos sus centros; reactivarla los reactiva.
 */
function archivarCatalogo(tipo, nombre, archivar) {
  nombre = s_(nombre);
  if (!nombre || ['centro', 'area', 'financiamiento', 'proyecto'].indexOf(tipo) < 0) return { ok: false, error: 'Datos no válidos.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let n = 0, usos = 0;
    ['egresos', 'honorarios'].forEach(function (k) {
      const ss = abrir_(k), sh = ss.getSheetByName('CATALOGO'), cat = catalogo_(ss);
      asegurarEncabezados_(sh);
      if (tipo === 'proyecto') {
        n = Math.max(n, marcarLista_(sh, LISTAS_CAT.proyecto.col, nombre, archivar));
      } else if (tipo === 'financiamiento') {
        n = Math.max(n, marcarFin_(sh, nombre, archivar));
        usos = cat.centros.filter(function (c) { return !c.archivado && norm_(c.financiamiento) === norm_(nombre); }).length;
      } else {
        const centros = cat.centros.filter(function (c) { return tipo === 'area' ? norm_(c.area) === norm_(nombre) : norm_(c.centro) === norm_(nombre); }).map(function (c) { return c.centro; });
        n = Math.max(n, marcarCentros_(sh, centros, archivar));
      }
      log_(ss, 'catálogo', (archivar ? 'archivar ' : 'reactivar ') + tipo, '', nombre);
    });
    if (!n) return { ok: false, error: 'No se encontró «' + nombre + '» en el catálogo.' };
    const que = tipo === 'area' ? 'El área «' + nombre + '» (' + n + (n === 1 ? ' centro)' : ' centros)') : (tipo === 'centro' ? 'El centro «' : tipo === 'proyecto' ? 'El proyecto «' : 'El financiamiento «') + nombre + '»';
    let msg = que + (archivar ? ' quedó archivad' : ' se reactivó') + (archivar ? (tipo === 'area' ? 'a' : 'o') : '') + ' en las dos planillas.';
    if (archivar && tipo === 'financiamiento' && usos) msg += ' Ojo: es el financiamiento por defecto de ' + usos + (usos === 1 ? ' centro activo' : ' centros activos') + '; esos centros lo siguen usando.';
    return { ok: true, mensaje: msg, catalogo: catalogo_(abrir_('honorarios')) };
  } finally { lock.releaseLock(); }
}

/**
 * Archiva o reactiva varios proyectos de una vez (una sola escritura por planilla).
 * nombres: lista de proyectos. Devuelve el catálogo actualizado y los nombres efectivamente cambiados.
 */
function archivarProyectos(nombres, archivar) {
  nombres = (nombres || []).map(s_).filter(function (x) { return x; });
  if (!nombres.length) return { ok: false, error: 'No hay proyectos seleccionados.' };
  const keys = nombres.map(norm_), cambiados = {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    ['egresos', 'honorarios'].forEach(function (k) {
      const ss = abrir_(k), sh = ss.getSheetByName('CATALOGO');
      asegurarEncabezados_(sh);
      const alto = ultimaFilaLista_(sh, 7) - 1;
      if (alto < 1) return;
      const v = sh.getRange(2, 7, alto, 2).getValues();
      let c = 0;
      v.forEach(function (r) {
        if (s_(r[0]) && keys.indexOf(norm_(r[0])) >= 0 && esArchivado_(r[1]) !== !!archivar) { r[1] = archivar ? ARCHIVADO : ''; cambiados[s_(r[0])] = 1; c++; }
      });
      if (!c) return;
      sh.getRange(2, 8, alto, 1).setValues(v.map(function (r) { return [r[1]]; }));
      log_(ss, 'catálogo', (archivar ? 'archivar' : 'reactivar') + ' proyectos', '', c + ': ' + Object.keys(cambiados).join(' · ').slice(0, 2000));
    });
    const lista = Object.keys(cambiados), n = lista.length;
    const msg = !n ? (archivar ? 'Los proyectos seleccionados ya estaban archivados.' : 'Los proyectos seleccionados ya estaban activos.')
      : (n === 1 ? 'El proyecto «' + lista[0] + '» ' + (archivar ? 'quedó archivado' : 'se reactivó') : n + ' proyectos ' + (archivar ? 'quedaron archivados' : 'se reactivaron')) + ' en las dos planillas.';
    return { ok: true, mensaje: msg, cambiados: lista, catalogo: catalogo_(abrir_('honorarios')) };
  } finally { lock.releaseLock(); }
}

function marcarCentros_(sh, centros, archivar) {
  const keys = centros.map(norm_), v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 2).getValues();
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    if (s_(v[i][0]) && keys.indexOf(norm_(v[i][1])) >= 0) { sh.getRange(i + 1, 4).setValue(archivar ? ARCHIVADO : ''); n++; }
  }
  return n;
}

function marcarFin_(sh, fin, archivar) { return marcarLista_(sh, 5, fin, archivar); }

function marcarLista_(sh, col, valor, archivar) {
  const v = sh.getRange(1, col, Math.max(1, sh.getLastRow()), 1).getValues();
  let n = 0;
  for (let i = 1; i < v.length; i++) if (norm_(v[i][0]) === norm_(valor)) { sh.getRange(i + 1, col + 1).setValue(archivar ? ARCHIVADO : ''); n++; }
  return n;
}

function asegurarEncabezados_(sh) {
  const h = sh.getRange(1, 1, 1, 8).getValues()[0];
  if (!s_(h[3])) sh.getRange(1, 4).setValue('archivado');
  if (!s_(h[5])) sh.getRange(1, 6).setValue('financiamiento_archivado');
  if (!s_(h[6])) sh.getRange(1, 7).setValue('proyectos');
  if (!s_(h[7])) sh.getRange(1, 8).setValue('proyecto_archivado');
}

function ultimaFilaCentro_(sh) {
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 2).getValues();
  let ultima = 1;
  for (let i = 1; i < v.length; i++) if (s_(v[i][0]) && s_(v[i][1])) ultima = i + 1;
  return ultima;
}

function ultimaFilaFin_(sh) { return ultimaFilaLista_(sh, 5); }

function ultimaFilaLista_(sh, col) {
  const v = sh.getRange(1, col, Math.max(1, sh.getLastRow()), 1).getValues();
  let ultima = 1;
  for (let i = 1; i < v.length; i++) if (s_(v[i][0])) ultima = i + 1;
  return ultima;
}

function agregarFinEn_(sh, fin) { agregarEnLista_(sh, 5, fin); }
function agregarEnLista_(sh, col, v) { sh.getRange(ultimaFilaLista_(sh, col) + 1, col).setValue(v); }

/** Las listas desplegables de centro de costo, financiamiento y proyecto en ESTRUCTURA_DEFINITIVA pasan a cubrir el catálogo completo. */
function actualizarValidaciones_(ss) {
  try {
    const cat = ss.getSheetByName('CATALOGO'), est = ss.getSheetByName('ESTRUCTURA_DEFINITIVA');
    if (!cat || !est) return;
    const head = est.getRange(1, 1, 1, est.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
    const alto = est.getMaxRows() - 1;
    const poner = function (col, rango) {
      const j = head.indexOf(col); if (j < 0) return;
      const regla = SpreadsheetApp.newDataValidation().requireValueInRange(cat.getRange(rango), true).setAllowInvalid(true).build();
      est.getRange(2, j + 1, alto, 1).setDataValidation(regla);
    };
    poner('centro_costo', 'B2:B' + ultimaFilaCentro_(cat));
    poner('financiamiento', 'E2:E' + ultimaFilaFin_(cat));
    if (ultimaFilaLista_(cat, 7) > 1) poner('proyecto', 'G2:G' + ultimaFilaLista_(cat, 7));
  } catch (e) { /* la lista desplegable es una ayuda; si falla, el catálogo igual quedó guardado */ }
}

/**
 * Movimientos ya ingresados en ESTRUCTURA_DEFINITIVA: buscar, modificar y eliminar.
 *
 * - Modificar reescribe solo las columnas de ingreso: las fórmulas siguen calculando. Si el
 *   financiamiento vuelve a «según catálogo», se restaura su fórmula.
 * - Eliminar borra la fila. Antes, la deja copiada completa en REGISTRO_WEB para poder recuperarla.
 * - Un honorario que vino de Honorarios Mensual (columna ref_nomina) queda sincronizado con su línea:
 *   al modificarlo se actualiza la línea, y al eliminarlo la línea vuelve a quedar pendiente.
 * - En honorarios, el id_pago lo calcula la planilla contando las boletas del período: si se borra
 *   o cambia de período un pago, los id_pago siguientes del mismo período se renumeran.
 */
const MOV = {
  egreso: { k: 'egresos', id: 'id_movimiento' },
  honorario: { k: 'honorarios', id: 'id_pago' },
};

/** filtro = { q, mes, limite } */
function getMovimientos(tipo, filtro) {
  const cfg = MOV[tipo]; if (!cfg) throw new Error('Tipo no válido');
  filtro = filtro || {};
  const ctx = tipo === 'honorario' ? contextoHonorarios_() : (function () { const ss = abrir_('egresos'), sh = ss.getSheetByName(CONFIG.egresos.sheet); return { ss: ss, sh: sh, t: tabla_(sh) }; })();
  const t = ctx.t, q = norm_(filtro.q || ''), qRut = /\d{3,}/.test(filtro.q || '') ? normRut_(filtro.q) : '';
  const mes = s_(filtro.mes), lim = Math.min(Math.max(+filtro.limite || 100, 1), 1000);
  const filas = [], meses = {};
  let total = 0;
  for (let i = t.filas.length - 1; i >= 0; i--) {
    const m = resumenMov_(tipo, t, t.filas[i], t.nums[i]);
    if (m.mes) meses[m.mes] = 1;
    if (mes && m.mes !== mes) continue;
    if (q) {
      const hay = norm_([m.id, m.texto, m.rut, m.centro, m.area, m.doc, m.extra, m.estado].join(' ')).indexOf(q) >= 0;
      if (!hay && !(qRut && normRut_(m.rut).indexOf(qRut) >= 0)) continue;
    }
    total++;
    if (filas.length < lim) filas.push(m);
  }
  return { filas: filas, total: total, meses: Object.keys(meses).sort().reverse() };
}

function resumenMov_(tipo, t, r, fila) {
  const g = function (k) { return t.c[k] === undefined ? '' : r[t.c[k]]; };
  if (tipo === 'egreso') return {
    fila: fila, id: s_(g('id_movimiento')), fecha: s_(g('fecha_emision')), mes: mesTxt_(g('fecha_emision')) || mesTxt_(g('fecha_pago')),
    texto: s_(g('proveedor')), rut: s_(g('rut_proveedor')), centro: s_(g('centro_costo')), area: s_(g('area')),
    monto: num_(g('total')), estado: s_(g('estado_pago')), doc: [s_(g('tipo_documento')), s_(g('n_documento'))].filter(Boolean).join(' '),
    extra: s_(g('descripcion')), ref: '',
  };
  return {
    fila: fila, id: s_(g('id_pago')), fecha: mesTxt_(g('periodo')), mes: mesTxt_(g('periodo')),
    texto: s_(g('nombre')), rut: s_(g('rut')), centro: s_(g('centro_costo')), area: s_(g('area')),
    monto: num_(g('monto_bruto')), estado: s_(g('estado_pago')), doc: [s_(g('tipo_documento')), s_(g('folio'))].filter(Boolean).join(' '),
    extra: s_(g('observaciones')) + ' ' + s_(g('categoria')), ref: s_(g(COL_REF)),
  };
}

/** Datos completos de un movimiento, para llenar el formulario de edición. ref = { fila, id } */
function getMovimiento(tipo, ref) {
  const x = abrirMov_(tipo), fila = localizarMov_(x, tipo, ref);
  const r = leerMovDatos_(x, tipo, fila);
  return { ok: true, tipo: tipo, ref: { fila: fila, id: r.id }, ref_nomina: r.ref_nomina, datos: r.datos, area: r.area };
}

/** Lee los campos editables de un movimiento tal como están ahora en la planilla. */
function leerMovDatos_(x, tipo, fila) {
  const t = x.t, sh = x.sh;
  const rg = sh.getRange(fila, 1, 1, sh.getLastColumn()), v = rg.getValues()[0], f = rg.getFormulas()[0];
  const campos = tipo === 'egreso' ? CAMPOS_EGRESO : CAMPOS_HONORARIO, d = {};
  Object.keys(campos).forEach(function (k) {
    const j = t.c[k]; if (j === undefined) { d[k] = ''; return; }
    const val = v[j];
    if (k === 'periodo') d[k] = mesTxt_(val);
    else if (campos[k] === 'fecha') d[k] = val instanceof Date ? s_(val) : s_(val).slice(0, 10);
    else if (campos[k] === 'numero') d[k] = val === '' ? '' : num_(val);
    else d[k] = s_(val);
  });
  // financiamiento: «según catálogo» si es fórmula o si coincide con el que corresponde al centro; si no, es una excepción manual
  const jf = t.c.financiamiento;
  d.financiamiento_manual = '';
  if (jf !== undefined && !f[jf] && s_(v[jf])) {
    const c = catalogo_(x.ss).centros.filter(function (y) { return norm_(y.centro) === norm_(d.centro_costo); })[0];
    if (!c || norm_(c.financiamiento) !== norm_(v[jf])) d.financiamiento_manual = s_(v[jf]);
  }
  return { id: s_(v[t.c[MOV[tipo].id]]), ref_nomina: t.c[COL_REF] !== undefined ? s_(v[t.c[COL_REF]]) : '', datos: d, area: s_(v[t.c.area]) };
}

/**
 * Para no pisar cambios hechos por otros: los campos que el usuario NO tocó (igual que cuando abrió el formulario)
 * toman el valor que tiene la planilla ahora. Devuelve los campos que cambiaron en la planilla mientras se editaba.
 */
function mezclarConBase_(campos, d, original, actual) {
  if (!original) return [];
  const ajenos = [];
  Object.keys(campos).concat(['financiamiento_manual']).forEach(function (k) {
    const o = s_(original[k]), a = s_(actual[k]);
    if (s_(d[k]) === o) d[k] = actual[k];
    if (a !== o) ajenos.push(k);
  });
  return ajenos;
}

function notaAjenos_(ajenos) {
  return ajenos.length ? ' Se conservaron cambios hechos en la planilla mientras editabas (' + ajenos.map(function (k) { return k === 'financiamiento_manual' ? 'financiamiento' : k; }).join(', ') + ').' : '';
}

/** Modifica un movimiento existente. */
function guardarMovimiento(tipo, ref, d, confirmado, original) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const x = abrirMov_(tipo);
    let fila;
    try { fila = localizarMov_(x, tipo, ref); } catch (e) { return { ok: false, error: e.message }; }
    const ajenos = mezclarConBase_(tipo === 'egreso' ? CAMPOS_EGRESO : CAMPOS_HONORARIO, d, original, leerMovDatos_(x, tipo, fila).datos);
    if (tipo === 'egreso') {
      const v = validarEgreso_(x.t, d, fila);
      if (v.error) return { ok: false, error: v.error };
      if (v.avisos.length && !confirmado) return { ok: false, avisos: v.avisos };
      const conservar = clasificacionFija_(x, fila, d);
      escribirFila_(x.sh, x.t, fila, d, CAMPOS_EGRESO, d.financiamiento_manual ? { financiamiento: d.financiamiento_manual } : null);
      asegurarFormulas_(x.sh, x.t, fila, ['id_movimiento'].concat(d.financiamiento_manual ? ['financiamiento'] : [], conservar));
      SpreadsheetApp.flush();
      log_(x.ss, 'egreso modificado', ref.id, fila, d.proveedor + ' · ' + (num_(d.monto_neto) + num_(d.monto_exento)));
      return { ok: true, id: ref.id, fila: fila, mensaje: notaAjenos_(ajenos).trim() };
    }
    const v = validarHonorario_(x, d, fila);
    if (v.error) return { ok: false, error: v.error };
    if (v.avisos.length && !confirmado) return { ok: false, avisos: v.avisos };
    const refNom = x.t.c[COL_REF] !== undefined ? s_(x.sh.getRange(fila, x.t.c[COL_REF] + 1).getValue()) : '';
    actualizarMovHonorario_(x, fila, d);
    SpreadsheetApp.flush();
    const nuevoId = s_(x.sh.getRange(fila, x.t.c.id_pago + 1).getValue());
    let mensaje = '';
    if (refNom) mensaje = actualizarLineaDesdeMov_(x.ss, refNom, d);
    sincronizarNomina_(x.ss, leerNomina_(hojaNomina_(x.ss)), contextoHonorarios_());
    log_(x.ss, 'honorario modificado', nuevoId, fila, d.nombre + ' · ' + num_(d.monto_bruto));
    return { ok: true, id: nuevoId, fila: fila, mensaje: (mensaje + notaAjenos_(ajenos)).trim() };
  } finally { lock.releaseLock(); }
}

/** Elimina un movimiento de la base (queda copiado en REGISTRO_WEB). */
function eliminarMovimiento(tipo, ref) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const x = abrirMov_(tipo);
    let fila;
    try { fila = localizarMov_(x, tipo, ref); } catch (e) { return { ok: false, error: e.message }; }
    const copia = filaComoObjeto_(x.sh, x.t, fila);
    const refNom = tipo === 'honorario' && x.t.c[COL_REF] !== undefined ? s_(x.sh.getRange(fila, x.t.c[COL_REF] + 1).getValue()) : '';
    x.sh.deleteRow(fila);
    SpreadsheetApp.flush();
    log_(x.ss, tipo + ' eliminado', ref.id, fila, 'ELIMINADO DE LA BASE: ' + JSON.stringify(copia));
    let mensaje = '';
    if (tipo === 'honorario') {
      const sh = hojaNomina_(x.ss), n = leerNomina_(sh);
      if (refNom) {
        const l = n.lineas.filter(function (y) { return y.id_linea === refNom; })[0];
        if (l && l.estado_linea === 'Confirmada') {
          l.estado_linea = 'Pendiente'; l.id_pago = ''; l.fila_bd = ''; l.confirmado_por = ''; l.confirmado_en = '';
          marcar_(l); escribirLinea_(sh, n, l);
          mensaje = 'La línea de ' + l.nombre + ' en Honorarios Mensual (' + l.mes + ') volvió a quedar pendiente.';
        }
      }
      sincronizarNomina_(x.ss, leerNomina_(sh), contextoHonorarios_());
    }
    return { ok: true, mensaje: mensaje };
  } finally { lock.releaseLock(); }
}

function abrirMov_(tipo) {
  if (tipo === 'honorario') return contextoHonorarios_();
  if (tipo !== 'egreso') throw new Error('Tipo no válido');
  const ss = abrir_('egresos'), sh = ss.getSheetByName(CONFIG.egresos.sheet);
  return { ss: ss, sh: sh, t: tabla_(sh) };
}

/**
 * Encuentra la fila de un movimiento. Egresos: por id_movimiento (no cambia).
 * Honorarios: la fila indicada debe seguir teniendo ese id_pago (el id puede haberse renumerado).
 */
function localizarMov_(x, tipo, ref) {
  const t = x.t, ci = t.c[MOV[tipo].id], fila = num_(ref && ref.fila), id = s_(ref && ref.id);
  const i = t.nums.indexOf(fila);
  if (i >= 0 && s_(t.filas[i][ci]) === id) return fila;
  if (tipo === 'egreso' && id) for (let k = 0; k < t.filas.length; k++) if (s_(t.filas[k][ci]) === id) return t.nums[k];
  throw new Error('El movimiento ' + id + ' ya no está en la fila ' + fila + ' (la planilla cambió). Recarga la lista y vuelve a intentarlo.');
}

/** Lleva a la línea de Honorarios Mensual los cambios hechos al movimiento. */
/** Copia a una línea mensual los datos de un movimiento de honorarios (no toca sus observaciones). */
function lineaDesdeHonorario_(l, d) {
  ['rut', 'nombre', 'categoria', 'centro_costo', 'proyecto', 'tipo_documento', 'folio', 'fecha_emision', 'fecha_pago', 'periodo',
    'estado_solicitud', 'estado_pago', 'id_movimiento_erp', 'tiene_pendientes'].forEach(function (k) { if (d[k] !== undefined) l[k] = s_(d[k]); });
  l.monto_bruto = d.monto_bruto === '' ? '' : num_(d.monto_bruto);
  l.financiamiento = s_(d.financiamiento_manual);
}

function actualizarLineaDesdeMov_(ss, idLinea, d) {
  const sh = hojaNomina_(ss), n = leerNomina_(sh);
  const l = n.lineas.filter(function (y) { return y.id_linea === idLinea; })[0];
  if (!l) return '';
  lineaDesdeHonorario_(l, d);
  marcar_(l); escribirLinea_(sh, n, l);
  return 'También se actualizó la línea de ' + l.nombre + ' en Honorarios Mensual (' + l.mes + ').';
}

/**
 * Honorarios Mensual (antes "nómina mensual").
 *
 * Vive en la planilla de honorarios:
 *   NOMINA            una fila por persona y mes (sección, boleta, pago, datos bancarios, contrato)
 *   NOMINA_SECCIONES  las secciones de cada mes y su orden (equipos, relatores, prácticas…)
 *
 * - Cada mes se crea copiando el anterior (sin las líneas eliminadas), con folio, fechas y estados
 *   en blanco. El mes en curso se crea solo la primera vez que alguien lo abre, salvo que se haya
 *   eliminado a propósito. Un mes sin líneas confirmadas se puede eliminar (deshacer la creación).
 * - Cada línea se puede editar, eliminar (y restaurar) o confirmar. Confirmar crea el movimiento en
 *   ESTRUCTURA_DEFINITIVA y lo marca en la columna ref_nomina con el id de la línea.
 * - Una línea confirmada se puede editar (se actualiza también el movimiento) o revertir: el
 *   movimiento se borra de la base y la línea vuelve a quedar pendiente.
 */
const HOJA_NOMINA = 'NOMINA';
const HOJA_SECCIONES = 'NOMINA_SECCIONES';
const NOM_COLS = [
  'id_linea', 'mes', 'orden', 'seccion', 'estado_linea',
  'rut', 'nombre', 'categoria', 'centro_costo', 'financiamiento', 'proyecto',
  'tipo_documento', 'folio', 'fecha_emision', 'fecha_pago', 'periodo', 'monto_bruto',
  'estado_solicitud', 'estado_pago',
  'banco', 'tipo_cuenta', 'numero_cuenta', 'correo', 'detalle', 'observaciones',
  'id_pago', 'fila_bd', 'confirmado_por', 'confirmado_en', 'modificado_por', 'modificado_en',
  'id_movimiento_erp', 'tiene_pendientes',
];
const NOM_EDITABLES = [
  'seccion', 'rut', 'nombre', 'categoria', 'centro_costo', 'financiamiento', 'proyecto',
  'tipo_documento', 'folio', 'fecha_emision', 'fecha_pago', 'periodo', 'monto_bruto',
  'estado_solicitud', 'estado_pago', 'banco', 'tipo_cuenta', 'numero_cuenta', 'correo', 'detalle', 'observaciones',
  'id_movimiento_erp', 'tiene_pendientes',
];
/** Campos de la línea que también están en el movimiento: si cambian en una línea confirmada, se actualiza la base. */
const NOM_EN_BASE = ['rut', 'nombre', 'categoria', 'centro_costo', 'financiamiento', 'proyecto', 'tipo_documento', 'folio',
  'fecha_emision', 'fecha_pago', 'periodo', 'monto_bruto', 'estado_solicitud', 'estado_pago', 'observaciones', 'id_movimiento_erp', 'tiene_pendientes', 'seccion'];
const NOM_TEXTO = ['id_linea', 'mes', 'rut', 'folio', 'periodo', 'numero_cuenta', 'id_pago', 'confirmado_en', 'modificado_en', 'id_movimiento_erp'];
const NOM_FECHAS = ['fecha_emision', 'fecha_pago'];
const NOM_NUMEROS = ['orden', 'monto_bruto', 'fila_bd'];

/* ================= meses ================= */

/** Devuelve las líneas de un mes. Si es el mes en curso y aún no existe, lo crea copiando el anterior. */
function getNomina(mes) {
  const ss = abrir_('honorarios'), sh = hojaNomina_(ss);
  let n = leerNomina_(sh);
  const actual = Utilities.formatDate(hoy_(), TZ, 'yyyy-MM');
  let meses = mesesNomina_(n);
  if (!mes) mes = meses.indexOf(actual) >= 0 ? actual : (meses[0] && meses[0] > actual ? meses[0] : actual);
  let creado = '';
  if (mes === actual && meses.indexOf(actual) < 0 && meses.length && meses[0] < actual && !sinAuto_(actual)) {
    const lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      n = leerNomina_(sh);
      if (mesesNomina_(n).indexOf(actual) < 0) { const r = crearMes_(ss, sh, n, actual); creado = r.origen; }
      n = leerNomina_(sh);
    } finally { lock.releaseLock(); }
  }
  const ctx = contextoHonorarios_();
  const sinc = sincronizarNomina_(ss, n, ctx);
  const r = respuestaNomina_(ss, n, mes, creado, sinc.huerfanas);
  r.pagosSinVincular = pagosSinVincular_(ctx, mes).length;
  return r;
}

/** Crea un mes copiando el último mes anterior que tenga líneas. */
function crearMes(mes) {
  if (!/^\d{4}-\d{2}$/.test(s_(mes))) return { ok: false, error: 'Mes no válido.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss);
    let n = leerNomina_(sh);
    if (mesesNomina_(n).indexOf(mes) >= 0) return { ok: false, error: 'Ese mes ya existe.' };
    const r = crearMes_(ss, sh, n, mes);
    if (!r.ok) return r;
    try { PropertiesService.getScriptProperties().deleteProperty('nomina_sin_auto_' + mes); } catch (e) {}
    n = leerNomina_(sh);
    return Object.assign({ ok: true }, respuestaNomina_(ss, n, mes, r.origen, []));
  } finally { lock.releaseLock(); }
}

/** Elimina un mes completo (deshace su creación). Solo si no tiene líneas confirmadas. */
function eliminarMes(mes) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss);
    let n = leerNomina_(sh);
    const del = n.lineas.filter(function (l) { return l.mes === mes; });
    if (!del.length) return { ok: false, error: 'Ese mes no tiene líneas.' };
    const conf = del.filter(function (l) { return l.estado_linea === 'Confirmada'; }).length;
    if (conf) return { ok: false, error: 'El mes tiene ' + conf + (conf === 1 ? ' línea confirmada' : ' líneas confirmadas') + '. Reviértelas primero para poder eliminarlo.' };
    borrarFilas_(sh, del.map(function (l) { return l._fila; }));
    escribirSeccionesMes_(ss, mes, []);
    const actual = Utilities.formatDate(hoy_(), TZ, 'yyyy-MM');
    if (mes === actual) { try { PropertiesService.getScriptProperties().setProperty('nomina_sin_auto_' + mes, '1'); } catch (e) {} }
    log_(ss, 'honorarios mensual', mes, '', 'Mes eliminado: ' + del.length + ' líneas');
    n = leerNomina_(sh);
    const meses = mesesNomina_(n);
    return Object.assign({ ok: true, eliminado: mes, n: del.length }, respuestaNomina_(ss, n, meses[0] || actual, '', []));
  } finally { lock.releaseLock(); }
}

/* ================= secciones ================= */

function agregarSeccion(mes, nombre) {
  return conSecciones_(mes, function (lista) {
    nombre = s_(nombre);
    if (!nombre) return 'Escribe el nombre de la sección.';
    if (lista.some(function (s) { return norm_(s) === norm_(nombre); })) return 'Ya existe una sección con ese nombre.';
    lista.push(nombre);
  });
}

/** Renombra la sección en el mes (sus líneas incluidas). Si el nombre nuevo ya existe, las une. */
function renombrarSeccion(mes, viejo, nuevo) {
  nuevo = s_(nuevo);
  return conSecciones_(mes, function (lista, n, sh) {
    if (!nuevo) return 'Escribe el nuevo nombre.';
    const i = lista.indexOf(viejo); if (i < 0) return 'La sección ya no existe. Recarga.';
    const existente = lista.filter(function (s) { return s !== viejo && norm_(s) === norm_(nuevo); })[0];
    moverLineasDeSeccion_(sh, n, mes, viejo, existente || nuevo);
    if (existente) lista.splice(i, 1); else lista[i] = nuevo;
  });
}

/** Elimina una sección. Si tiene líneas, se mueven a "destino". */
function eliminarSeccion(mes, nombre, destino) {
  return conSecciones_(mes, function (lista, n, sh) {
    const i = lista.indexOf(nombre); if (i < 0) return 'La sección ya no existe. Recarga.';
    const lineas = n.lineas.filter(function (l) { return l.mes === mes && l.seccion === nombre; });
    if (lineas.some(function (l) { return l.estado_linea !== 'Eliminada'; })) {
      if (!destino || destino === nombre || lista.indexOf(destino) < 0) return 'La sección tiene líneas: elige a qué sección moverlas.';
    }
    if (lineas.length && destino) moverLineasDeSeccion_(sh, n, mes, nombre, destino);
    lista.splice(i, 1);
  });
}

/** delta = -1 sube, +1 baja */
function moverSeccion(mes, nombre, delta) {
  return conSecciones_(mes, function (lista) {
    const i = lista.indexOf(nombre), j = i + (delta < 0 ? -1 : 1);
    if (i < 0 || j < 0 || j >= lista.length) return '';
    lista.splice(i, 1); lista.splice(j, 0, nombre);
  });
}

function conSecciones_(mes, fn) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss);
    let n = leerNomina_(sh);
    const lista = seccionesMes_(leerSecciones_(ss), n, mes);
    const err = fn(lista, n, sh);
    if (err) return { ok: false, error: err };
    escribirSeccionesMes_(ss, mes, lista);
    n = leerNomina_(sh);
    return Object.assign({ ok: true }, respuestaNomina_(ss, n, mes, '', []));
  } finally { lock.releaseLock(); }
}

function moverLineasDeSeccion_(sh, n, mes, de, a) {
  const col = n.c.seccion + 1, quien = usuario_(), cuando = ahora_();
  n.lineas.filter(function (l) { return l.mes === mes && l.seccion === de; }).forEach(function (l) {
    l.seccion = a; l.modificado_por = quien; l.modificado_en = cuando;
    sh.getRange(l._fila, col).setValue(a);
    if (n.c.modificado_en !== undefined) sh.getRange(l._fila, n.c.modificado_en + 1).setNumberFormat('@').setValue(cuando);
    if (n.c.modificado_por !== undefined) sh.getRange(l._fila, n.c.modificado_por + 1).setValue(quien);
  });
}

/* ================= líneas ================= */

function agregarLinea(mes, datos) {
  if (!/^\d{4}-\d{2}$/.test(s_(mes))) return { ok: false, error: 'Mes no válido.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh);
    const delMes = n.lineas.filter(function (l) { return l.mes === mes; });
    const sec = s_(datos.seccion) || 'Sin sección';
    const mismas = delMes.filter(function (l) { return l.seccion === sec; });
    const orden = mismas.length ? Math.max.apply(null, mismas.map(function (l) { return num_(l.orden); })) + 0.01
      : (delMes.length ? Math.max.apply(null, delMes.map(function (l) { return num_(l.orden); })) + 1 : 1);
    const linea = lineaVacia_();
    const err = aplicarCambios_(linea, datos);
    if (err) return { ok: false, error: err };
    Object.assign(linea, {
      id_linea: nuevoId_(), mes: mes, orden: Math.round(orden * 1000) / 1000, seccion: sec, estado_linea: 'Pendiente',
      periodo: linea.periodo || mes, estado_pago: linea.estado_pago || 'Pendiente', tiene_pendientes: linea.tiene_pendientes || 'No',
    });
    marcar_(linea);
    anexarLineas_(sh, n, [linea]);
    const lista = seccionesMes_(leerSecciones_(ss), n, mes);
    if (lista.indexOf(sec) < 0) { lista.push(sec); escribirSeccionesMes_(ss, mes, lista); }
    return { ok: true, linea: limpiar_(linea) };
  } finally { lock.releaseLock(); }
}

/**
 * Guarda cambios en una línea. "version" es el modificado_en que tenía la página.
 * Si la línea está confirmada y cambian datos que también están en la base, se actualiza el movimiento.
 */
function guardarLinea(id, cambios, version, confirmado) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh);
    const linea = n.lineas.filter(function (l) { return l.id_linea === id; })[0];
    if (!linea) return { ok: false, error: 'La línea ya no existe. Recarga.' };
    if (version && linea.modificado_en && version !== linea.modificado_en)
      return { ok: false, conflicto: true, error: 'Otra persona modificó esta línea (' + linea.modificado_por + '). Se cargó la versión actual.', linea: limpiar_(linea) };
    if (linea.estado_linea === 'Eliminada') return { ok: false, error: 'La línea está eliminada. Restáurala para editarla.', linea: limpiar_(linea) };
    const nueva = Object.assign({}, linea);
    const err = aplicarCambios_(nueva, cambios);
    if (err) return { ok: false, error: err, linea: limpiar_(linea) };
    let aviso = '';
    if (linea.estado_linea === 'Confirmada' && NOM_EN_BASE.some(function (k) { return String(nueva[k]) !== String(linea[k]); })) {
      const ctx = contextoHonorarios_();
      const fila = filaDeLinea_(ctx, linea);
      if (!fila) return { ok: false, error: 'No se encontró el movimiento ' + linea.id_pago + ' en la base. Si se borró a mano, revierte la línea.', linea: limpiar_(linea) };
      // solo se escriben los campos que el usuario cambió; el resto queda como está hoy en la base
      const d = aHonorario_(nueva), actual = leerMovDatos_(ctx, 'honorario', fila).datos;
      const ajenos = mezclarConBase_(CAMPOS_HONORARIO, d, aHonorario_(linea), actual);
      const v = validarHonorario_(ctx, d, fila);
      if (v.error) return { ok: false, error: v.error, linea: limpiar_(linea) };
      if (v.avisos.length && !confirmado) return { ok: false, avisos: v.avisos, linea: limpiar_(linea) };
      actualizarMovHonorario_(ctx, fila, d);
      SpreadsheetApp.flush();
      lineaDesdeHonorario_(nueva, d);
      const sinc = sincronizarNomina_(ss, n, contextoHonorarios_()); // el id_pago puede cambiar si cambió el período
      nueva.id_pago = sinc.porId[id] ? sinc.porId[id].id : nueva.id_pago;
      nueva.fila_bd = sinc.porId[id] ? sinc.porId[id].fila : nueva.fila_bd;
      log_(ctx.ss, 'honorario modificado (mensual ' + linea.mes + ')', nueva.id_pago, nueva.fila_bd, nueva.nombre + ' · ' + num_(nueva.monto_bruto));
      aviso = 'También se actualizó el movimiento ' + nueva.id_pago + ' en la base.' + notaAjenos_(ajenos);
    }
    marcar_(nueva);
    escribirLinea_(sh, n, nueva);
    return { ok: true, linea: limpiar_(nueva), mensaje: aviso };
  } finally { lock.releaseLock(); }
}

function eliminarLinea(id, version) {
  return conLinea_(id, version, function (linea) {
    if (linea.estado_linea !== 'Pendiente') return { ok: false, error: 'Solo se pueden eliminar líneas pendientes. Si está confirmada, primero reviértela.' };
    linea.estado_linea = 'Eliminada';
    return { ok: true };
  });
}

function restaurarLinea(id, version) {
  return conLinea_(id, version, function (linea) {
    if (linea.estado_linea !== 'Eliminada') return { ok: false, error: 'La línea no está eliminada.' };
    linea.estado_linea = 'Pendiente';
    return { ok: true };
  });
}

/**
 * Confirma líneas: cada una crea un movimiento en ESTRUCTURA_DEFINITIVA.
 * Con forzar=false, las líneas con avisos (posible duplicado, RUT inválido) no se guardan
 * y vuelven con sus avisos para que se confirmen una por una.
 */
function confirmarLineas(ids, forzar) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh);
    const porId = {}; n.lineas.forEach(function (l) { porId[l.id_linea] = l; });
    const ctx = contextoHonorarios_();
    const resultados = [], escritas = [];
    (ids || []).forEach(function (id) {
      const linea = porId[id];
      if (!linea) { resultados.push({ id: id, ok: false, error: 'La línea ya no existe. Recarga.' }); return; }
      if (linea.estado_linea !== 'Pendiente') { resultados.push({ id: id, ok: false, error: 'La línea ya está ' + linea.estado_linea.toLowerCase() + '.', linea: limpiar_(linea) }); return; }
      const d = aHonorario_(linea); d.ref_nomina = linea.id_linea;
      const r = insertarHonorario_(ctx, d, !!forzar);
      if (!r.ok) { resultados.push({ id: id, ok: false, error: r.error, avisos: r.avisos }); return; }
      escritas.push({ linea: linea, fila: r.fila });
    });
    if (escritas.length) {
      SpreadsheetApp.flush();
      const filas = escritas.map(function (e) { return e.fila; });
      const desde = Math.min.apply(null, filas), hasta = Math.max.apply(null, filas);
      const ids_pago = ctx.sh.getRange(desde, ctx.t.c.id_pago + 1, hasta - desde + 1, 1).getValues();
      const quien = usuario_(), cuando = ahora_(), logs = [];
      escritas.forEach(function (e) {
        const l = e.linea;
        l.estado_linea = 'Confirmada';
        l.id_pago = s_(ids_pago[e.fila - desde][0]) || ('fila ' + e.fila);
        l.fila_bd = e.fila; l.confirmado_por = quien; l.confirmado_en = cuando;
        marcar_(l);
        escribirLinea_(sh, n, l);
        logs.push([hoy_(), quien, 'honorario (mensual ' + l.mes + ')', l.id_pago, e.fila, l.nombre + ' · ' + num_(l.monto_bruto)]);
        resultados.push({ id: l.id_linea, ok: true, id_pago: l.id_pago, linea: limpiar_(l) });
      });
      logVarios_(ctx.ss, logs);
    }
    return { ok: true, resultados: resultados };
  } finally { lock.releaseLock(); }
}

/**
 * Revierte líneas confirmadas: borra su movimiento de ESTRUCTURA_DEFINITIVA y las deja pendientes,
 * con todos sus datos. Lo borrado queda copiado en REGISTRO_WEB.
 */
function revertirLineas(ids) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh);
    const ctx = contextoHonorarios_();
    const resultados = [], borrar = [], logs = [], quien = usuario_();
    (ids || []).forEach(function (id) {
      const l = n.lineas.filter(function (x) { return x.id_linea === id; })[0];
      if (!l) { resultados.push({ id: id, ok: false, error: 'La línea ya no existe. Recarga.' }); return; }
      if (l.estado_linea !== 'Confirmada') { resultados.push({ id: id, ok: false, error: 'La línea no está confirmada.', linea: limpiar_(l) }); return; }
      const fila = filaDeLinea_(ctx, l);
      if (fila) {
        borrar.push(fila);
        logs.push([hoy_(), quien, 'honorario revertido (mensual ' + l.mes + ')', l.id_pago, fila, 'ELIMINADO DE LA BASE: ' + JSON.stringify(filaComoObjeto_(ctx.sh, ctx.t, fila))]);
      } else {
        logs.push([hoy_(), quien, 'honorario revertido (mensual ' + l.mes + ')', l.id_pago, '', 'El movimiento ya no estaba en la base']);
      }
      l.estado_linea = 'Pendiente'; l.id_pago = ''; l.fila_bd = ''; l.confirmado_por = ''; l.confirmado_en = '';
      marcar_(l);
      escribirLinea_(sh, n, l);
      resultados.push({ id: id, ok: true, linea: limpiar_(l), sinMovimiento: !fila });
    });
    if (borrar.length) {
      borrarFilas_(ctx.sh, borrar);
      SpreadsheetApp.flush();
      sincronizarNomina_(ss, leerNomina_(sh), contextoHonorarios_());
    }
    logVarios_(ctx.ss, logs);
    return { ok: true, resultados: resultados };
  } finally { lock.releaseLock(); }
}

/* ================= relación con la base ================= */

/** Fila del movimiento de una línea confirmada: por ref_nomina; si no, por fila_bd + id_pago (líneas confirmadas antes de ref_nomina). */
function filaDeLinea_(ctx, l) {
  const t = ctx.t, cr = t.c[COL_REF], ci = t.c.id_pago;
  if (cr !== undefined) for (let i = 0; i < t.filas.length; i++) if (s_(t.filas[i][cr]) === l.id_linea) return t.nums[i];
  if (l.fila_bd && l.id_pago) {
    const i = t.nums.indexOf(num_(l.fila_bd));
    if (i >= 0 && s_(t.filas[i][ci]) === l.id_pago) {
      if (cr !== undefined) ctx.sh.getRange(t.nums[i], cr + 1).setNumberFormat('@').setValue(l.id_linea); // migración: deja la referencia
      return t.nums[i];
    }
  }
  return 0;
}

/** Actualiza id_pago y fila_bd de las líneas confirmadas según la base (cambian al borrar o mover movimientos). */
function sincronizarNomina_(ss, n, ctx) {
  const out = { porId: {}, huerfanas: [] };
  const conf = n.lineas.filter(function (l) { return l.estado_linea === 'Confirmada'; });
  if (!conf.length) return out;
  ctx = ctx || contextoHonorarios_();
  const t = ctx.t, cr = t.c[COL_REF], ci = t.c.id_pago, mapa = {};
  t.filas.forEach(function (r, i) { const ref = s_(r[cr]); if (ref) mapa[ref] = { fila: t.nums[i], id: s_(r[ci]) }; });
  conf.forEach(function (l) {
    let m = mapa[l.id_linea];
    if (!m) { const fila = filaDeLinea_(ctx, l); if (fila) m = { fila: fila, id: l.id_pago }; }
    if (!m) { out.huerfanas.push(l.id_linea); return; }
    out.porId[l.id_linea] = m;
    if (m.id !== l.id_pago || num_(m.fila) !== num_(l.fila_bd)) {
      l.id_pago = m.id; l.fila_bd = m.fila;
      escribirLinea_(n.sh, n, l);
    }
  });
  return out;
}

/** Escribe en la base los datos de un honorario existente (sin tocar el id ni ref_nomina); repone las fórmulas. */
function actualizarMovHonorario_(ctx, fila, d) {
  const conservar = clasificacionFija_(ctx, fila, d);
  escribirFila_(ctx.sh, ctx.t, fila, d, CAMPOS_HONORARIO, d.financiamiento_manual ? { financiamiento: d.financiamiento_manual } : null);
  asegurarFormulas_(ctx.sh, ctx.t, fila, ['id_pago', COL_REF].concat(d.financiamiento_manual ? ['financiamiento'] : [], conservar));
}

/**
 * En filas históricas el área puede estar escrita a mano (no fórmula). Si el centro de costo no cambia y esa área
 * es distinta de la que daría el catálogo, se respeta tal cual. (El financiamiento ya se maneja con financiamiento_manual.)
 */
function clasificacionFija_(x, fila, d) {
  const t = x.t, jc = t.c.centro_costo, ja = t.c.area;
  if (jc === undefined || ja === undefined) return [];
  const rg = x.sh.getRange(fila, 1, 1, x.sh.getLastColumn()), v = rg.getValues()[0], f = rg.getFormulas()[0];
  if (f[ja] || !s_(v[ja]) || norm_(v[jc]) !== norm_(d.centro_costo)) return [];
  const c = catalogo_(x.ss).centros.filter(function (y) { return norm_(y.centro) === norm_(d.centro_costo); })[0];
  return c && norm_(c.area) === norm_(v[ja]) ? [] : ['area'];
}

function filaComoObjeto_(sh, t, fila) {
  const v = sh.getRange(fila, 1, 1, sh.getLastColumn()).getValues()[0], o = {};
  Object.keys(t.c).forEach(function (k) { const x = v[t.c[k]]; if (x !== '' && x !== null) o[k] = x instanceof Date ? s_(x) : x; });
  return o;
}

/** Borra filas de una hoja (de abajo hacia arriba, agrupando las consecutivas). */
function borrarFilas_(sh, filas) {
  const fs = filas.map(Number).filter(Boolean).sort(function (a, b) { return b - a; });
  let i = 0;
  while (i < fs.length) {
    let fin = fs[i], ini = fin;
    while (i + 1 < fs.length && fs[i + 1] === ini - 1) { ini--; i++; }
    sh.deleteRows(ini, fin - ini + 1);
    i++;
  }
}

/* ================= lectura y escritura de NOMINA ================= */

function hojaNomina_(ss) {
  let sh = ss.getSheetByName(HOJA_NOMINA);
  if (!sh) {
    sh = ss.insertSheet(HOJA_NOMINA);
    sh.getRange(1, 1, 1, NOM_COLS.length).setValues([NOM_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    NOM_TEXTO.forEach(function (k) { sh.getRange(2, NOM_COLS.indexOf(k) + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@'); });
    return sh;
  }
  const ancho = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, ancho).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const faltan = NOM_COLS.filter(function (k) { return head.indexOf(k) < 0; });
  if (faltan.length) {
    let ultima = 0; head.forEach(function (h, i) { if (h) ultima = i + 1; });
    sh.getRange(1, ultima + 1, 1, faltan.length).setValues([faltan]).setFontWeight('bold');
  }
  return sh;
}

function leerNomina_(sh) {
  const ancho = sh.getLastColumn(), alto = sh.getLastRow();
  const head = sh.getRange(1, 1, 1, ancho).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const c = {}; head.forEach(function (h, i) { if (h && c[h] === undefined) c[h] = i; });
  const vals = alto > 1 ? sh.getRange(2, 1, alto - 1, ancho).getValues() : [];
  const lineas = [];
  vals.forEach(function (r, i) {
    const l = { _fila: i + 2 };
    NOM_COLS.forEach(function (k) {
      const v = c[k] === undefined ? '' : r[c[k]];
      if (k === 'mes' || k === 'periodo') l[k] = mesTxt_(v);
      else if (NOM_NUMEROS.indexOf(k) >= 0) l[k] = v === '' || v === null ? '' : num_(v);
      else if (k === 'confirmado_en' || k === 'modificado_en') l[k] = v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss') : s_(v);
      else l[k] = s_(v);
    });
    if (!l.mes || (!l.nombre && !l.id_linea)) return;
    if (!l.estado_linea) l.estado_linea = 'Pendiente';
    lineas.push(l);
  });
  // líneas importadas sin id: se les asigna uno para poder editarlas
  const sinId = lineas.filter(function (l) { return !l.id_linea; });
  if (sinId.length && c.id_linea !== undefined) {
    sinId.forEach(function (l) { l.id_linea = nuevoId_(); sh.getRange(l._fila, c.id_linea + 1).setNumberFormat('@').setValue(l.id_linea); });
  }
  return { sh: sh, c: c, ancho: ancho, lineas: lineas };
}

function mesesNomina_(n) {
  const m = {}; n.lineas.forEach(function (l) { m[l.mes] = 1; });
  return Object.keys(m).sort().reverse();
}

function respuestaNomina_(ss, n, mes, creado, huerfanas) {
  const meses = mesesNomina_(n);
  const anteriores = meses.filter(function (m) { return m < mes; });
  const secciones = seccionesMes_(leerSecciones_(ss), n, mes);
  const todas = [];
  n.lineas.forEach(function (l) { if (l.seccion && todas.indexOf(l.seccion) < 0) todas.push(l.seccion); });
  return {
    mes: mes, meses: meses, creado: creado || '', origen: anteriores[0] || '',
    actual: Utilities.formatDate(hoy_(), TZ, 'yyyy-MM'),
    secciones: secciones, seccionesTodas: todas, huerfanas: huerfanas || [],
    lineas: n.lineas.filter(function (l) { return l.mes === mes; })
      .sort(function (a, b) { return num_(a.orden) - num_(b.orden); }).map(limpiar_),
  };
}

function crearMes_(ss, sh, n, mes) {
  const origen = mesesNomina_(n).filter(function (m) { return m < mes; })[0];
  if (!origen) return { ok: false, error: 'No hay un mes anterior para copiar. Agrega las líneas a mano con «Agregar línea».' };
  const secs = seccionesMes_(leerSecciones_(ss), n, origen);
  const base = n.lineas.filter(function (l) { return l.mes === origen && l.estado_linea !== 'Eliminada'; })
    .sort(function (a, b) { return (secs.indexOf(a.seccion) - secs.indexOf(b.seccion)) || (num_(a.orden) - num_(b.orden)); });
  const nuevas = base.map(function (l, i) {
    const x = lineaVacia_();
    ['seccion', 'rut', 'nombre', 'categoria', 'centro_costo', 'financiamiento', 'proyecto', 'tipo_documento', 'monto_bruto',
      'banco', 'tipo_cuenta', 'numero_cuenta', 'correo', 'detalle', 'id_movimiento_erp'].forEach(function (k) { x[k] = l[k]; });
    Object.assign(x, { id_linea: nuevoId_(), mes: mes, orden: i + 1, estado_linea: 'Pendiente', periodo: mes, estado_pago: 'Pendiente', tiene_pendientes: 'No' });
    marcar_(x);
    return x;
  });
  if (nuevas.length) anexarLineas_(sh, n, nuevas);
  escribirSeccionesMes_(ss, mes, secs);
  log_(ss, 'honorarios mensual', mes, '', 'Creado copiando ' + origen + ': ' + nuevas.length + ' líneas');
  return { ok: true, origen: origen, n: nuevas.length };
}

function sinAuto_(mes) { try { return !!PropertiesService.getScriptProperties().getProperty('nomina_sin_auto_' + mes); } catch (e) { return false; } }

/** Lee la nómina, busca la línea, aplica fn y la guarda. Controla que nadie la haya cambiado entretanto. */
function conLinea_(id, version, fn) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh);
    const linea = n.lineas.filter(function (l) { return l.id_linea === id; })[0];
    if (!linea) return { ok: false, error: 'La línea ya no existe. Recarga.' };
    if (version && linea.modificado_en && version !== linea.modificado_en)
      return { ok: false, conflicto: true, error: 'Otra persona modificó esta línea (' + linea.modificado_por + '). Se cargó la versión actual.', linea: limpiar_(linea) };
    const r = fn(linea);
    if (!r.ok) return Object.assign(r, { linea: limpiar_(linea) });
    marcar_(linea);
    escribirLinea_(sh, n, linea);
    return { ok: true, linea: limpiar_(linea) };
  } finally { lock.releaseLock(); }
}

function aplicarCambios_(linea, cambios) {
  const keys = Object.keys(cambios || {}).filter(function (k) { return NOM_EDITABLES.indexOf(k) >= 0; });
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    let v = cambios[k] == null ? '' : String(cambios[k]).trim();
    if (k === 'monto_bruto') { if (v !== '' && !isFinite(Number(v))) return 'Monto no válido.'; v = v === '' ? '' : num_(v); }
    if (NOM_FECHAS.indexOf(k) >= 0 && v && !/^\d{4}-\d{2}-\d{2}$/.test(v)) return 'Fecha no válida: ' + v;
    if (k === 'periodo' && v && !/^\d{4}-\d{2}$/.test(v)) return 'El período debe tener el formato AAAA-MM.';
    if (k === 'seccion' && !v) v = 'Sin sección';
    linea[k] = v;
  }
  return '';
}

function aHonorario_(l) {
  const obs = ['Honorarios mensual ' + l.mes + (l.seccion ? ' · ' + l.seccion : ''), l.observaciones].filter(Boolean).join(' · ');
  return {
    periodo: l.periodo || l.mes, rut: l.rut, nombre: l.nombre, categoria: l.categoria, centro_costo: l.centro_costo,
    proyecto: l.proyecto, tipo_documento: l.tipo_documento, folio: l.folio, fecha_emision: l.fecha_emision,
    fecha_pago: l.fecha_pago, monto_bruto: l.monto_bruto === '' ? '' : String(l.monto_bruto),
    estado_solicitud: l.estado_solicitud, estado_pago: l.estado_pago || 'Pendiente',
    observaciones: obs, tiene_pendientes: l.tiene_pendientes || 'No', id_movimiento_erp: l.id_movimiento_erp, financiamiento_manual: l.financiamiento,
  };
}

function filaDeLineaNomina_(n, l) {
  const fila = []; for (let j = 0; j < n.ancho; j++) fila.push('');
  NOM_COLS.forEach(function (k) {
    const j = n.c[k]; if (j === undefined) return;
    const v = l[k];
    if (v === '' || v === null || v === undefined) fila[j] = '';
    else if (NOM_FECHAS.indexOf(k) >= 0) fila[j] = fecha_(v);
    else if (NOM_NUMEROS.indexOf(k) >= 0) fila[j] = num_(v);
    else fila[j] = String(v);
  });
  return fila;
}

function escribirLinea_(sh, n, l) {
  const rg = sh.getRange(l._fila, 1, 1, n.ancho);
  const actual = rg.getValues()[0], nueva = filaDeLineaNomina_(n, l);
  // conserva columnas extra que alguien haya agregado a la hoja
  for (let j = 0; j < n.ancho; j++) if (nueva[j] === '' && !esColNomina_(n, j)) nueva[j] = actual[j];
  formatoTexto_(sh, n, l._fila, 1);
  rg.setValues([nueva]);
}

function anexarLineas_(sh, n, lineas) {
  const desde = Math.max(sh.getLastRow(), 1) + 1;
  if (desde + lineas.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), desde + lineas.length - 1 - sh.getMaxRows());
  lineas.forEach(function (l, i) { l._fila = desde + i; });
  formatoTexto_(sh, n, desde, lineas.length);
  sh.getRange(desde, 1, lineas.length, n.ancho).setValues(lineas.map(function (l) { return filaDeLineaNomina_(n, l); }));
}

function formatoTexto_(sh, n, fila, alto) {
  NOM_TEXTO.forEach(function (k) { if (n.c[k] !== undefined) sh.getRange(fila, n.c[k] + 1, alto, 1).setNumberFormat('@'); });
}

/* ================= NOMINA_SECCIONES ================= */

function hojaSecciones_(ss) {
  let sh = ss.getSheetByName(HOJA_SECCIONES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_SECCIONES);
    sh.getRange(1, 1, 1, 3).setValues([['mes', 'seccion', 'orden']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  }
  return sh;
}

function leerSecciones_(ss) {
  const sh = hojaSecciones_(ss), alto = sh.getLastRow();
  const v = alto > 1 ? sh.getRange(2, 1, alto - 1, 3).getValues() : [];
  return { sh: sh, filas: v.map(function (r) { return { mes: mesTxt_(r[0]), seccion: s_(r[1]), orden: num_(r[2]) }; }).filter(function (x) { return x.mes && x.seccion; }) };
}

/** Secciones del mes en su orden; se agregan al final las que tienen líneas activas pero no están en la lista. */
function seccionesMes_(sec, n, mes) {
  const lista = sec.filas.filter(function (x) { return x.mes === mes; }).sort(function (a, b) { return a.orden - b.orden; }).map(function (x) { return x.seccion; });
  n.lineas.filter(function (l) { return l.mes === mes && l.estado_linea !== 'Eliminada'; })
    .sort(function (a, b) { return num_(a.orden) - num_(b.orden); })
    .forEach(function (l) { const s = l.seccion || 'Sin sección'; if (lista.indexOf(s) < 0) lista.push(s); });
  return lista;
}

function escribirSeccionesMes_(ss, mes, lista) {
  const sec = leerSecciones_(ss), sh = sec.sh;
  const todas = sec.filas.filter(function (x) { return x.mes !== mes; })
    .concat(lista.map(function (s, i) { return { mes: mes, seccion: s, orden: i + 1 }; }));
  const alto = Math.max(sh.getLastRow() - 1, 0);
  if (alto) sh.getRange(2, 1, alto, 3).clearContent();
  if (todas.length) {
    sh.getRange(2, 1, todas.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, todas.length, 3).setValues(todas.map(function (x) { return [x.mes, x.seccion, x.orden]; }));
  }
}

/* ================= utilidades ================= */

function esColNomina_(n, j) { return NOM_COLS.some(function (k) { return n.c[k] === j; }); }
function lineaVacia_() { const l = {}; NOM_COLS.forEach(function (k) { l[k] = ''; }); return l; }
function limpiar_(l) { const o = {}; NOM_COLS.forEach(function (k) { o[k] = l[k] === undefined ? '' : l[k]; }); return o; }
function marcar_(l) { l.modificado_por = usuario_(); l.modificado_en = ahora_(); }
function ahora_() { return Utilities.formatDate(hoy_(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function nuevoId_() { return 'L' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase(); }


/* ================= vincular con pagos ya cargados en la base ================= */

/**
 * Une líneas pendientes del mes con pagos que ya están en ESTRUCTURA_DEFINITIVA (cargados a mano o
 * importados), sin crear pagos nuevos. La línea queda confirmada y toma los datos de la base: folio,
 * fechas, monto, estados, centro de costo, etc.
 * Empareja por RUT (o nombre si no hay RUT) y período; si hay varios pagos de la misma persona, por monto
 * y luego por folio. Lo que no es claro queda sin vincular y se informa.
 *
 * ids: líneas a vincular (null = todas las pendientes del mes). aplicar=false solo devuelve el plan.
 * crearFaltantes: con ids=null, crea líneas (ya vinculadas) para los pagos del mes que no tienen línea.
 */
function vincularMes(mes, ids, aplicar, crearFaltantes) {
  if (!/^\d{4}-\d{2}$/.test(s_(mes))) return { ok: false, error: 'Mes no válido.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss);
    let n = leerNomina_(sh);
    const ctx = contextoHonorarios_(), t = ctx.t;
    const lineas = n.lineas.filter(function (l) { return l.mes === mes && l.estado_linea === 'Pendiente' && (!ids || ids.indexOf(l.id_linea) >= 0); });
    const plan = planVinculo_(ctx, mes, lineas, n.lineas.filter(function (x) { return x.mes === mes && x.estado_linea !== 'Eliminada'; }));
    // pagos sin línea: los que no se usaron ni son opción de una línea ambigua (esos se resuelven a mano)
    const enDuda = {}; plan.ambiguas.forEach(function (x) { x.opciones.forEach(function (p) { enDuda[p.fila] = 1; }); });
    const sinLinea = ids ? [] : pagosSinVincular_(ctx, mes).filter(function (p) { return !plan.usadas[p.fila] && !enDuda[p.fila]; });
    const resumen = {
      vincular: plan.pares.map(function (x) { return { id_linea: x.l.id_linea, nombre: x.l.nombre, id_pago: x.p.id, folio: x.p.folio, monto: x.p.monto, montoLinea: num_(x.l.monto_bruto) }; }),
      sinPago: plan.sinPago.map(function (l) { return { id_linea: l.id_linea, nombre: l.nombre }; }),
      ambiguas: plan.ambiguas.map(function (x) { return { id_linea: x.l.id_linea, nombre: x.l.nombre, montoLinea: num_(x.l.monto_bruto),
        opciones: x.opciones.map(function (p) { return p.id + ' (' + (p.folio ? 'folio ' + p.folio + ', ' : '') + '$' + Math.round(p.monto).toLocaleString('es-CL') + ')'; }),
        pagos: x.opciones.map(function (p) { return { fila: p.fila, id: p.id, folio: p.folio, monto: p.monto, periodo: p.periodo }; }) }; }),
      pagosSinLinea: sinLinea.map(function (p) { return { id_pago: p.id, nombre: p.nombre, monto: p.monto, folio: p.folio }; }),
    };
    if (!aplicar) return { ok: true, aplicado: false, resumen: resumen };

    const quien = usuario_(), cuando = ahora_(), cr = t.c[COL_REF];
    const refs = ctx.sh.getRange(2, cr + 1, Math.max(1, ctx.sh.getLastRow() - 1), 1).getValues();
    plan.pares.forEach(function (x) {
      datosDesdeBase_(ctx, x.p, x.l);
      Object.assign(x.l, { estado_linea: 'Confirmada', id_pago: x.p.id, fila_bd: x.p.fila, confirmado_por: quien + ' (vinculada)', confirmado_en: cuando });
      x.l.modificado_por = quien; x.l.modificado_en = cuando;
      refs[x.p.fila - 2][0] = x.l.id_linea;
    });
    escribirLineasEnBloque_(sh, n, plan.pares.map(function (x) { return x.l; }));
    let nuevas = [];
    if (crearFaltantes && sinLinea.length) {
      const sec = 'Agregadas desde la base';
      const delMes = n.lineas.filter(function (l) { return l.mes === mes; });
      let orden = delMes.length ? Math.max.apply(null, delMes.map(function (l) { return num_(l.orden); })) + 1 : 1;
      nuevas = sinLinea.map(function (p) {
        const l = lineaVacia_();
        datosDesdeBase_(ctx, p, l);
        Object.assign(l, { id_linea: nuevoId_(), mes: mes, orden: orden++, seccion: sec, estado_linea: 'Confirmada', id_pago: p.id, fila_bd: p.fila,
          confirmado_por: quien + ' (desde la base)', confirmado_en: cuando, modificado_por: quien, modificado_en: cuando });
        refs[p.fila - 2][0] = l.id_linea;
        return l;
      });
      anexarLineas_(sh, n, nuevas);
      const lista = seccionesMes_(leerSecciones_(ss), n, mes);
      if (lista.indexOf(sec) < 0) { lista.push(sec); escribirSeccionesMes_(ss, mes, lista); }
    }
    ctx.sh.getRange(2, cr + 1, refs.length, 1).setNumberFormat('@').setValues(refs);
    SpreadsheetApp.flush();
    log_(ss, 'honorarios mensual', mes, '', 'Vinculadas con pagos existentes: ' + plan.pares.length + (nuevas.length ? ' · líneas creadas desde la base: ' + nuevas.length : ''));
    n = leerNomina_(sh);
    return Object.assign({ ok: true, aplicado: true, resumen: resumen, creadas: nuevas.length }, respuestaNomina_(ss, n, mes, '', []), { pagosSinVincular: pagosSinVincular_(contextoHonorarios_(), mes).length });
  } finally { lock.releaseLock(); }
}

/** Pagos de la base del período, todavía sin línea mensual. */
function pagosSinVincular_(ctx, mes) {
  const t = ctx.t, cr = t.c[COL_REF], out = [];
  t.filas.forEach(function (r, i) {
    if (mesTxt_(r[t.c.periodo]) !== mes || (cr !== undefined && s_(r[cr]))) return;
    out.push(pagoBase_(t, r, t.nums[i]));
  });
  return out;
}

function pagoBase_(t, r, fila) {
  return { fila: fila, r: r, id: s_(r[t.c.id_pago]), rut: s_(r[t.c.rut]), nombre: s_(r[t.c.nombre]), periodo: mesTxt_(r[t.c.periodo]), monto: num_(r[t.c.monto_bruto]), folio: s_(r[t.c.folio]) };
}

function planVinculo_(ctx, mes, lineas, todas) {
  todas = todas || lineas;
  const libres = pagosSinVincular_(ctx, mes);
  const t = ctx.t, cr = t.c[COL_REF];
  // también pagos de otros períodos sin vincular, para líneas cuyo período no es el mes (p. ej. boletas atrasadas)
  const otros = {};
  lineas.forEach(function (l) { if (l.periodo && l.periodo !== mes) otros[l.periodo] = 1; });
  Object.keys(otros).forEach(function (per) { pagosSinVincular_(ctx, per).forEach(function (p) { libres.push(p); }); });
  const usadas = {}, pares = [], ambiguas = [], sinPago = [];
  const misma = function (l, p) {
    const a = normRut_(l.rut), b = normRut_(p.rut);
    return a.length > 1 && b.length > 1 ? a === b : norm_(l.nombre) === norm_(p.nombre);
  };
  /** Pagos libres de la persona en el mes de la nómina y en el período de la línea (primero los del mes). */
  const candidatos = function (l) {
    const per = l.periodo || mes;
    const c = libres.filter(function (p) { return !usadas[p.fila] && p.periodo === mes && misma(l, p); });
    if (per !== mes) libres.forEach(function (p) { if (!usadas[p.fila] && p.periodo === per && misma(l, p)) c.push(p); });
    return c;
  };
  const lineasDe = function (l) { return todas.filter(function (x) { return x.mes === l.mes && misma(x, { rut: l.rut, nombre: l.nombre }); }).length; };
  const elegir = function (l, c, estricto) {
    let ex = c.filter(function (p) { return p.monto === num_(l.monto_bruto); });
    if (ex.length > 1) { const delMes = ex.filter(function (p) { return p.periodo === mes; }); if (delMes.length) ex = delMes; }
    if (ex.length > 1 && l.folio) ex = ex.filter(function (p) { return p.folio === s_(l.folio); });
    if (ex.length === 1) return ex[0];
    if (estricto || ex.length > 1) return null;
    // monto distinto: solo si la persona tiene una sola línea y un solo pago posible (la base manda)
    if (c.length === 1 && lineasDe(l) === 1) return c[0];
    if (l.folio) { const f = c.filter(function (p) { return p.folio === s_(l.folio); }); if (f.length === 1) return f[0]; }
    return null;
  };
  // 1ª pasada: coincidencias exactas (persona + monto); 2ª: el resto
  const pendientes = [];
  lineas.forEach(function (l) { const p = elegir(l, candidatos(l), true); if (p) { usadas[p.fila] = 1; pares.push({ l: l, p: p }); } else pendientes.push(l); });
  pendientes.forEach(function (l) {
    const c = candidatos(l), p = elegir(l, c, false);
    if (p) { usadas[p.fila] = 1; pares.push({ l: l, p: p }); }
    else if (c.length) ambiguas.push({ l: l, opciones: c });
    else sinPago.push(l);
  });
  return { pares: pares, ambiguas: ambiguas, sinPago: sinPago, usadas: usadas };
}

/** Copia a la línea los datos del pago en la base. El financiamiento solo si es una excepción al catálogo. */
function datosDesdeBase_(ctx, p, l) {
  const t = ctx.t, r = p.r, g = function (k) { return t.c[k] === undefined ? '' : r[t.c[k]]; };
  l.periodo = mesTxt_(g('periodo')); l.rut = s_(g('rut')) || l.rut; l.nombre = s_(g('nombre')) || l.nombre;
  ['categoria', 'centro_costo', 'proyecto', 'tipo_documento', 'folio', 'estado_solicitud', 'estado_pago', 'id_movimiento_erp', 'tiene_pendientes'].forEach(function (k) { const v = s_(g(k)); if (v || k === 'folio') l[k] = v; });
  l.fecha_emision = g('fecha_emision') instanceof Date ? s_(g('fecha_emision')) : s_(g('fecha_emision')).slice(0, 10);
  l.fecha_pago = g('fecha_pago') instanceof Date ? s_(g('fecha_pago')) : s_(g('fecha_pago')).slice(0, 10);
  l.monto_bruto = g('monto_bruto') === '' ? '' : num_(g('monto_bruto'));
  if (!ctx.cat) ctx.cat = catalogo_(ctx.ss);
  const c = ctx.cat.centros.filter(function (y) { return norm_(y.centro) === norm_(l.centro_costo); })[0];
  const f = s_(g('financiamiento'));
  l.financiamiento = f && (!c || norm_(c.financiamiento) !== norm_(f)) ? f : '';
}

/** Escribe muchas líneas de NOMINA en una sola operación (conserva las columnas extra de la hoja). */
function escribirLineasEnBloque_(sh, n, lineas) {
  if (!lineas.length) return;
  const alto = sh.getLastRow() - 1, rg = sh.getRange(2, 1, alto, n.ancho), vals = rg.getValues();
  lineas.forEach(function (l) {
    const nueva = filaDeLineaNomina_(n, l), i = l._fila - 2;
    for (let j = 0; j < n.ancho; j++) if (esColNomina_(n, j)) vals[i][j] = nueva[j];
  });
  NOM_TEXTO.forEach(function (k) { if (n.c[k] !== undefined) sh.getRange(2, n.c[k] + 1, alto, 1).setNumberFormat('@'); });
  rg.setValues(vals);
}


/** Deshace una vinculación (o una confirmación) sin borrar nada de la base: el pago queda, la línea vuelve a pendiente. */
function desvincularLineas(ids) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh), ctx = contextoHonorarios_();
    const cr = ctx.t.c[COL_REF], resultados = [], quien = usuario_();
    (ids || []).forEach(function (id) {
      const l = n.lineas.filter(function (x) { return x.id_linea === id; })[0];
      if (!l || l.estado_linea !== 'Confirmada') { resultados.push({ id: id, ok: false, error: 'La línea no está confirmada.' }); return; }
      const fila = filaDeLinea_(ctx, l);
      if (fila && cr !== undefined) ctx.sh.getRange(fila, cr + 1).setValue('');
      const idp = l.id_pago;
      l.estado_linea = 'Pendiente'; l.id_pago = ''; l.fila_bd = ''; l.confirmado_por = ''; l.confirmado_en = '';
      marcar_(l); escribirLinea_(sh, n, l);
      log_(ss, 'honorarios mensual', idp, fila || '', 'Desvinculada la línea de ' + l.nombre + ' (el pago sigue en la base)');
      resultados.push({ id: id, ok: true, linea: limpiar_(l), id_pago: idp });
    });
    return { ok: true, resultados: resultados };
  } finally { lock.releaseLock(); }
}


/** Vincula una línea con un pago elegido a mano (para los casos con varios pagos posibles). */
function vincularConPago(idLinea, fila, idPago) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = abrir_('honorarios'), sh = hojaNomina_(ss), n = leerNomina_(sh), ctx = contextoHonorarios_(), t = ctx.t, cr = t.c[COL_REF];
    const l = n.lineas.filter(function (x) { return x.id_linea === idLinea; })[0];
    if (!l || l.estado_linea !== 'Pendiente') return { ok: false, error: 'La línea ya no está pendiente. Recarga.' };
    const i = t.nums.indexOf(num_(fila));
    if (i < 0 || s_(t.filas[i][t.c.id_pago]) !== s_(idPago)) return { ok: false, error: 'El pago ' + idPago + ' cambió de fila. Recarga e intenta de nuevo.' };
    if (s_(t.filas[i][cr])) return { ok: false, error: 'Ese pago ya está vinculado a otra línea.' };
    const p = pagoBase_(t, t.filas[i], t.nums[i]), quien = usuario_(), cuando = ahora_();
    datosDesdeBase_(ctx, p, l);
    Object.assign(l, { estado_linea: 'Confirmada', id_pago: p.id, fila_bd: p.fila, confirmado_por: quien + ' (vinculada)', confirmado_en: cuando, modificado_por: quien, modificado_en: cuando });
    ctx.sh.getRange(p.fila, cr + 1).setNumberFormat('@').setValue(l.id_linea);
    escribirLinea_(sh, n, l);
    log_(ss, 'honorarios mensual', p.id, p.fila, 'Vinculada a mano la línea de ' + l.nombre);
    return { ok: true, linea: limpiar_(l) };
  } finally { lock.releaseLock(); }
}