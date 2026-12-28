/*
 * Google Sheets simulado, en memoria, para probar la demo sin planillas ni cuenta.
 * Implementa solo lo que usan los scripts: hojas, rangos, fórmulas por columna y google.script.run.
 * Empresa, personas, RUT, proveedores, montos y documentos son inventados.
 * Los RUT usan números que no están asignados (40.000.0xx y 49.900.0xx).
 * Lo que se cambia dura mientras la pestaña esté abierta y se comparte entre el registro y el dashboard.
 */
(function () {
  'use strict';
  var CLAVE = 'demo-finanzas-v1';
  /** La demo siempre transcurre el 20 de noviembre de 2026. */
  window.hoy_ = function () { var d = new Date(); return new Date(2026, 10, 20, d.getHours(), d.getMinutes(), d.getSeconds()); };

  function txt(v) { return String(v == null ? '' : v).trim(); }
  function plano(v) { return txt(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); }
  function mes(v) { return v instanceof Date ? v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) : txt(v).slice(0, 7); }
  function numero(v) { return typeof v === 'number' ? v : Number(v) || 0; }

  /* ---------- fórmulas: las mismas columnas calculadas que tiene la planilla ---------- */
  function buscarCentro(h, f, col) {
    var c = plano(h.valor(f, 'centro_costo')); if (!c) return '';
    var cat = h.libro.hoja('CATALOGO').datos;
    for (var i = 1; i < cat.length; i++) if (cat[i][1] && plano(cat[i][1].v) === c) return cat[i][col] ? cat[i][col].v : '';
    return '';
  }
  function hayMonto(h, f) { return h.valor(f, 'monto_neto') !== '' || h.valor(f, 'monto_exento') !== ''; }
  function tasa(h, f) {
    var b = h.valor(f, 'monto_bruto'), e = h.valor(f, 'fecha_emision');
    if (b === '') return '';
    if (['Convenio', 'Ad honorem', 'Sin documento'].indexOf(h.valor(f, 'tipo_documento')) >= 0 || !(e instanceof Date)) return 0;
    var p = h.libro.hoja('PARAM_RETENCION').datos;
    for (var i = 1; i < p.length; i++) if (p[i][0].v === e.getFullYear()) return p[i][1].v;
    return 0;
  }
  var FORMULAS = {
    '=AREA_DEL_CENTRO()': function (h, f) { return buscarCentro(h, f, 0); },
    '=FINANCIAMIENTO_DEL_CENTRO()': function (h, f) { return buscarCentro(h, f, 2); },
    '=IVA()': function (h, f) { return !hayMonto(h, f) ? '' : h.valor(f, 'tipo_documento') === 'Factura afecta' ? Math.round(numero(h.valor(f, 'monto_neto')) * 0.19) : 0; },
    '=TOTAL()': function (h, f) { return !hayMonto(h, f) ? '' : numero(h.valor(f, 'monto_neto')) + numero(h.valor(f, 'monto_exento')) + numero(h.valor(f, 'iva')); },
    '=TASA()': tasa,
    '=RETENCION()': function (h, f) { var b = h.valor(f, 'monto_bruto'); return b === '' ? '' : Math.round(numero(b) * tasa(h, f)); },
    '=LIQUIDO()': function (h, f) { var b = h.valor(f, 'monto_bruto'); return b === '' ? '' : numero(b) - Math.round(numero(b) * tasa(h, f)); },
    '=ID_PAGO()': function (h, f) {
      var p = mes(h.valor(f, 'periodo')); if (!p) return '';
      var j = h.columna('periodo'), n = 0;
      for (var i = 1; i <= f; i++) if (h.datos[i][j] && mes(h.datos[i][j].v) === p) n++;
      return 'HON-' + p + '-' + ('00' + n).slice(-3);
    },
  };

  /* ---------- hojas y rangos ---------- */
  function celda(v, f, n) { return { v: v === undefined || v === null ? '' : v, f: f || '', n: n || '' }; }
  function Hoja(libro, nombre, datos, filas) { this.libro = libro; this.nombre = nombre; this.datos = datos || []; this.max = Math.max(filas || 200, this.datos.length); }
  Hoja.prototype = {
    columna: function (n) { var h = this.datos[0] || []; for (var j = 0; j < h.length; j++) if (h[j] && h[j].v === n) return j; return -1; },
    valor: function (f, n) { var j = this.columna(n); return j < 0 ? '' : this.leer(f, j); },
    leer: function (i, j) { var c = this.datos[i] && this.datos[i][j]; return !c ? '' : c.f && FORMULAS[c.f] ? FORMULAS[c.f](this, i) : c.v; },
    poner: function (i, j, v) {
      while (this.datos.length <= i) this.datos.push([]);
      var c = this.datos[i][j] = celda(v, '', this.datos[i][j] && this.datos[i][j].n);
      if (typeof v === 'string' && FORMULAS[v]) { c.f = v; c.v = ''; }
    },
    getName: function () { return this.nombre; },
    getMaxRows: function () { return Math.max(this.max, this.datos.length); },
    getLastRow: function () { for (var i = this.datos.length - 1; i >= 0; i--) if ((this.datos[i] || []).some(function (c) { return c && (c.f || c.v !== ''); })) return i + 1; return 0; },
    getLastColumn: function () { var m = 0; this.datos.forEach(function (f) { for (var j = f.length - 1; j >= m; j--) if (f[j] && (f[j].f || f[j].v !== '')) { m = j + 1; break; } }); return m; },
    getDataRange: function () { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); },
    getRange: function (f, c, h, w) {
      if (typeof f === 'string') { var m = f.match(/^([A-Z])(\d+):[A-Z](\d+)$/); return new Rango(this, +m[2], m[1].charCodeAt(0) - 64, +m[3] - +m[2] + 1, 1); }
      return new Rango(this, f, c, h || 1, w || 1);
    },
    insertRowsAfter: function (f, n) { this.max += n; },
    deleteRow: function (f) { this.deleteRows(f, 1); },
    deleteRows: function (f, n) { this.datos.splice(f - 1, n); this.max -= n; guardarPronto(); },
    appendRow: function (v) { this.getRange(this.getLastRow() + 1, 1, 1, v.length).setValues([v]); },
    setFrozenRows: function () {},
  };
  function Rango(h, f, c, alto, ancho) { this.h = h; this.f = f - 1; this.c = c - 1; this.alto = alto; this.ancho = ancho; }
  Rango.prototype = {
    mapa: function (fn) { var o = []; for (var i = 0; i < this.alto; i++) { o.push([]); for (var j = 0; j < this.ancho; j++) o[i].push(fn(this.f + i, this.c + j, i, j)); } return o; },
    cel: function (i, j) { return this.h.datos[i] && this.h.datos[i][j]; },
    getValues: function () { var h = this.h; return this.mapa(function (i, j) { return h.leer(i, j); }); },
    getValue: function () { return this.h.leer(this.f, this.c); },
    getFormulas: function () { var s = this; return this.mapa(function (i, j) { var c = s.cel(i, j); return c ? c.f : ''; }); },
    getNumberFormats: function () { var s = this; return this.mapa(function (i, j) { var c = s.cel(i, j); return c && c.n || 'General'; }); },
    setValues: function (v) { var h = this.h; this.mapa(function (i, j, a, b) { h.poner(i, j, v[a][b]); }); guardarPronto(); return this; },
    setValue: function (v) { this.h.poner(this.f, this.c, v); guardarPronto(); return this; },
    setNumberFormats: function (v) { var s = this; this.mapa(function (i, j, a, b) { var c = s.cel(i, j); if (c) c.n = v[a][b]; }); return this; },
    setNumberFormat: function () { return this; },
    setFontWeight: function () { return this; },
    setDataValidation: function () { return this; },
    clearContent: function () { var h = this.h; this.mapa(function (i, j) { if (h.datos[i] && h.datos[i][j]) h.datos[i][j] = celda(''); }); guardarPronto(); return this; },
    copyTo: function (d) { var s = this; this.mapa(function (i, j, a, b) { var c = s.cel(i, j) || celda(''), f = d.f + a; while (d.h.datos.length <= f) d.h.datos.push([]); d.h.datos[f][d.c + b] = celda(c.v, c.f, c.n); }); guardarPronto(); },
    insertCells: function () {
      var h = this.h;
      for (var j = this.c; j < this.c + this.ancho; j++) {
        for (var i = h.datos.length - 1; i >= this.f; i--) { if (!h.datos[i + this.alto]) h.datos[i + this.alto] = []; h.datos[i + this.alto][j] = h.datos[i][j]; }
        for (var k = 0; k < this.alto; k++) if (h.datos[this.f + k]) h.datos[this.f + k][j] = celda('');
      }
    },
  };
  function Libro(id) { this.id = id; this.hojas = []; }
  Libro.prototype = {
    hoja: function (n) { return this.hojas.filter(function (h) { return h.nombre === n; })[0] || null; },
    getSheetByName: function (n) { return this.hoja(n); },
    getSheets: function () { return this.hojas.slice(); },
    insertSheet: function (n) { var h = new Hoja(this, n, []); this.hojas.push(h); return h; },
    agregar: function (n, filas, max) { this.hojas.push(new Hoja(this, n, filas.map(function (f) { return f.map(function (v) { return typeof v === 'string' && FORMULAS[v] ? celda('', v) : celda(v); }); }), max)); },
  };

  /* ---------- servicios de Apps Script ---------- */
  var LIBROS = {};
  var regla = { requireValueInRange: function () { return regla; }, setAllowInvalid: function () { return regla; }, build: function () { return {}; } };
  window.SpreadsheetApp = {
    openById: function (id) { if (!LIBROS[id]) throw new Error('No existe la planilla ' + id); return LIBROS[id]; },
    flush: function () {}, Dimension: { ROWS: 'ROWS' }, newDataValidation: function () { return regla; },
  };
  window.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  var props = {};
  window.PropertiesService = { getScriptProperties: function () { return { getProperty: function (k) { return props[k] || null; }, setProperty: function (k, v) { props[k] = v; }, deleteProperty: function (k) { delete props[k]; } }; } };
  window.Session = { getActiveUser: function () { return { getEmail: function () { return 'demo@example.com'; } }; } };
  window.Logger = { log: function () {} };
  window.Utilities = {
    DigestAlgorithm: { SHA_256: 1 },
    formatDate: function (d, tz, f) {
      var p = function (n) { return ('0' + n).slice(-2); };
      return f.replace('yyyy', d.getFullYear()).replace('MM', p(d.getMonth() + 1)).replace('dd', p(d.getDate())).replace('HH', p(d.getHours())).replace('mm', p(d.getMinutes())).replace('ss', p(d.getSeconds()));
    },
    computeDigest: function (a, s) { var h = 5381; for (var i = 0; i < s.length; i++) h = (h * 33 ^ s.charCodeAt(i)) >>> 0; return h; },
    base64EncodeWebSafe: function (h) { return 'p' + h.toString(36); },
    getUuid: function () { var s = ''; while (s.length < 32) s += Math.floor(Math.random() * 16).toString(16); return s; },
  };
  /** google.script.run: llama a la función del servidor con una copia de los argumentos y responde de forma asíncrona. */
  function corredor(ok, mal) {
    return new Proxy({}, { get: function (_, n) {
      if (n === 'withSuccessHandler') return function (f) { return corredor(f, mal); };
      if (n === 'withFailureHandler') return function (f) { return corredor(ok, f); };
      return function () {
        var args = JSON.parse(JSON.stringify([].slice.call(arguments)));
        setTimeout(function () {
          var r;
          try { r = JSON.parse(JSON.stringify(window[n].apply(null, args))); }
          catch (e) { if (mal) mal(e); return; }
          if (ok) ok(r);
        }, 180);
      };
    } });
  }
  window.google = { script: { run: corredor() } };

  /* ---------- guardado durante la visita ---------- */
  var pendiente = 0;
  function guardarPronto() { if (!pendiente) pendiente = setTimeout(guardar, 50); }
  function guardar() {
    pendiente = 0;
    try {
      sessionStorage.setItem(CLAVE, JSON.stringify(Object.keys(LIBROS).map(function (id) {
        return [id, LIBROS[id].hojas.map(function (h) { return [h.nombre, h.max, h.datos.map(function (f) { return Array.from(f, function (c) { return !c ? 0 : c.f ? { f: c.f } : c.v instanceof Date ? { d: c.v.getTime() } : c.v === '' ? 0 : c.v; }); })]; })];
      })));
    } catch (e) { /* sin guardado, la demo funciona igual */ }
  }
  function recuperar() {
    try {
      var g = JSON.parse(sessionStorage.getItem(CLAVE)); if (!g) return false;
      g.forEach(function (l) {
        var lib = LIBROS[l[0]] = new Libro(l[0]);
        l[1].forEach(function (h) { lib.hojas.push(new Hoja(lib, h[0], h[2].map(function (f) { return f.map(function (c) { return c === 0 ? celda('') : c && c.f ? celda('', c.f) : c && c.d ? celda(new Date(c.d)) : celda(c); }); }), h[1])); });
      });
      return true;
    } catch (e) { LIBROS = {}; return false; }
  }
  window.addEventListener('pagehide', function () { if (pendiente) { clearTimeout(pendiente); guardar(); } });
  window.reiniciarDemo = function () { clearTimeout(pendiente); pendiente = 1; try { sessionStorage.removeItem(CLAVE); } catch (e) {} location.reload(); };

  /* ---------- datos inventados ---------- */
  function sembrar() {
    var semilla = 20261;
    var az = function () { semilla = (semilla * 1103515245 + 12345) % 2147483648; return semilla / 2147483648; };
    var entre = function (a, b) { return Math.round(a + az() * (b - a)); };
    var de = function (l) { return l[Math.floor(az() * l.length)]; };
    var miles = function (n) { return Math.round(n / 1000) * 1000; };
    var fecha = function (m, d) { return new Date(2026, m - 1, d, 12); };
    var per = function (m) { return '2026-' + ('0' + m).slice(-2); };
    var rut = function (n) {
      var s = 0, m = 2, c = String(n);
      for (var i = c.length - 1; i >= 0; i--) { s += +c[i] * m; m = m === 7 ? 2 : m + 1; }
      var r = 11 - s % 11;
      return c.replace(/\B(?=(\d{3})+$)/g, '.') + '-' + (r === 11 ? '0' : r === 10 ? 'K' : r);
    };

    var CENTROS = [
      ['Servicios', 'Consultoría', 'Ventas'], ['Servicios', 'Soporte a clientes', 'Ventas'], ['Servicios', 'Desarrollo web', 'Ventas'],
      ['Capacitación', 'Cursos abiertos', 'Ventas'], ['Capacitación', 'Programas para empresas', 'Convenios'], ['Capacitación', 'Material didáctico', 'Recursos propios'],
      ['Proyectos', 'Eficiencia energética', 'Subsidios'], ['Proyectos', 'Archivo digital', 'Subsidios'], ['Proyectos', 'Huertos urbanos', 'Convenios'],
      ['Operaciones', 'Logística', 'Recursos propios'], ['Operaciones', 'Infraestructura', 'Recursos propios'],
      ['Administración', 'Oficina central', 'Recursos propios'], ['Administración', 'Comunicaciones', 'Recursos propios'],
    ];
    var FINS = ['Ventas', 'Convenios', 'Subsidios', 'Recursos propios'];
    var PROYECTOS = ['Aula Abierta', 'Barrio Verde', 'Biblioteca Digital', 'Luz Eficiente', 'Portal Clientes', 'Ruta Logística', 'Taller Norte'];
    var catalogo = function () {
      var f = [['area', 'centro_costo', 'financiamiento', 'archivado', 'financiamientos', 'financiamiento_archivado', 'proyectos', 'proyecto_archivado']];
      CENTROS.forEach(function (c, i) { f.push([c[0], c[1], c[2], '', FINS[i] || '', '', PROYECTOS[i] || '', PROYECTOS[i] === 'Taller Norte' ? 'Archivado' : '']); });
      return f;
    };
    var listas = function (o) {
      var k = Object.keys(o), n = Math.max.apply(null, k.map(function (x) { return o[x].length; })), f = [k];
      for (var i = 0; i < n; i++) f.push(k.map(function (x) { return o[x][i] || ''; }));
      return f;
    };

    /* egresos: [proveedor, tipo de gasto, centros, tipo de documento, desde, hasta, veces al mes, descripción] */
    var PROV = [
      ['Arriendos Plaza Ficticia', 'Arriendo', ['Oficina central'], 'Factura exenta', 5200000, 5200000, 1, 'Arriendo de oficina'],
      ['Nube Demo SpA', 'Software', ['Desarrollo web', 'Soporte a clientes'], 'Factura afecta', 900000, 2100000, 2, 'Servidores y licencias'],
      ['Imprenta Papel Imaginario', 'Impresión', ['Material didáctico', 'Comunicaciones'], 'Factura afecta', 450000, 2400000, 2, 'Impresión de material'],
      ['Transportes Ruta Ejemplo', 'Transporte', ['Logística', 'Huertos urbanos'], 'Factura afecta', 380000, 1900000, 3, 'Traslado de equipos y materiales'],
      ['Café Muestra', 'Alimentación', ['Cursos abiertos', 'Programas para empresas'], 'Factura afecta', 120000, 780000, 3, 'Coffee break para participantes'],
      ['Ferretería Prueba y Error', 'Materiales', ['Infraestructura', 'Huertos urbanos', 'Eficiencia energética'], 'Factura afecta', 150000, 2600000, 3, 'Materiales y herramientas'],
      ['Equipos Modelo Ltda.', 'Equipamiento', ['Archivo digital', 'Eficiencia energética', 'Consultoría'], 'Factura afecta', 1800000, 8200000, 1, 'Equipos para el proyecto'],
      ['Energía Supuesta', 'Servicios básicos', ['Oficina central'], 'Factura afecta', 310000, 640000, 1, 'Consumo eléctrico'],
      ['Agencia Boceto', 'Difusión', ['Comunicaciones', 'Cursos abiertos'], 'Factura afecta', 600000, 2800000, 1, 'Campaña de difusión'],
      ['Asesorías Caso Tipo', 'Asesorías', ['Oficina central', 'Eficiencia energética'], 'Factura exenta', 1400000, 3900000, 1, 'Asesoría mensual'],
      ['Aseo Maqueta', 'Servicios generales', ['Infraestructura'], 'Factura afecta', 980000, 980000, 1, 'Servicio de aseo'],
      ['Cloud Sample Inc.', 'Software', ['Desarrollo web'], 'Invoice', 420000, 890000, 1, 'Suscripción mensual'],
      ['Caja chica', 'Gastos menores', ['Oficina central', 'Logística', 'Huertos urbanos'], 'Boleta', 18000, 145000, 3, 'Compras menores'],
    ];
    var CAB_EG = ['id_movimiento', 'tipo_documento', 'n_documento', 'fecha_emision', 'fecha_vencimiento', 'fecha_pago', 'rut_proveedor', 'proveedor', 'descripcion', 'tipo_gasto', 'area', 'centro_costo', 'financiamiento', 'proyecto', 'cuenta_contable', 'divisa', 'tipo_cambio', 'monto_neto', 'monto_exento', 'iva', 'total', 'estado_pago', 'n_rendicion', 'link_documento', 'url_documento', 'observaciones', 'tiene_pendientes'];
    var movs = [];
    for (var m = 1; m <= 11; m++) PROV.forEach(function (p, i) {
      for (var k = 0; k < p[6]; k++) {
        var dia = entre(1, m === 11 ? 19 : 27), monto = miles(entre(p[4], p[5]) * (m === 1 || m === 2 ? 0.7 : 1));
        movs.push({ m: m, dia: dia, p: p, rut: p[0] === 'Caja chica' || p[3] === 'Invoice' ? '' : rut(49900010 + i * 7), monto: monto, cc: de(p[2]) });
      }
    });
    movs.sort(function (a, b) { return a.m - b.m || a.dia - b.dia; });
    var folio = 1200;
    var eg = movs.map(function (x, i) {
      var p = x.p, td = p[3], ex = td !== 'Factura afecta', usd = td === 'Invoice';
      var est = x.m < 9 ? 'Pagado' : x.m === 9 ? (az() < 0.88 ? 'Pagado' : 'Vencido') : x.m === 10 ? (az() < 0.7 ? 'Pagado' : az() < 0.5 ? 'Pendiente' : 'Vencido') : (az() < 0.3 ? 'Pagado' : 'Pendiente');
      folio += entre(3, 40);
      return ['MOV-' + ('000' + (i + 1)).slice(-4), td, String(folio), fecha(x.m, x.dia), td === 'Boleta' ? '' : new Date(2026, x.m - 1, x.dia + 30, 12), est === 'Pagado' ? new Date(2026, x.m - 1, x.dia + (x.m === 11 ? 1 : entre(5, 28)), 12) : '',
        x.rut, p[0], p[7], p[1], '=AREA_DEL_CENTRO()', x.cc, '=FINANCIAMIENTO_DEL_CENTRO()', x.cc === 'Huertos urbanos' ? 'Barrio Verde' : x.cc === 'Archivo digital' ? 'Biblioteca Digital' : x.cc === 'Eficiencia energética' ? 'Luz Eficiente' : '',
        '', usd ? 'USD' : 'CLP', usd ? 940 : 1, ex ? '' : x.monto, ex ? x.monto : '', '=IVA()', '=TOTAL()', est, '', td + ' ' + folio, 'https://example.com/documentos/' + folio, '', est === 'Vencido' ? 'Sí' : 'No'];
    });
    var vacia = CAB_EG.map(function (c) { return { area: '=AREA_DEL_CENTRO()', financiamiento: '=FINANCIAMIENTO_DEL_CENTRO()', iva: '=IVA()', total: '=TOTAL()' }[c] || ''; });
    for (var v = 0; v < 40; v++) eg.push(vacia);
    var L = LIBROS['demo-egresos'] = new Libro('demo-egresos');
    L.agregar('ESTRUCTURA_DEFINITIVA', [CAB_EG].concat(eg), eg.length + 100);
    L.agregar('CATALOGO', catalogo());
    L.agregar('LISTAS', listas({ tipo_documento: ['Factura afecta', 'Factura exenta', 'Boleta', 'Nota de crédito', 'Invoice', 'Reembolso'], divisa: ['CLP', 'USD', 'EUR'], estado_pago: ['Pagado', 'Pago parcial', 'Pendiente', 'Vencido'] }));

    /* honorarios: [nombre, cargo, centro, sección, tipo de documento, monto, mes de inicio] */
    var PERS = [
      ['Amalia Prueba', 'Coordinadora', 'Eficiencia energética', 'Equipo de proyectos', 'BHE', 1450000, 1], ['Bruno Ejemplo', 'Analista', 'Eficiencia energética', 'Equipo de proyectos', 'BHE', 980000, 1],
      ['Carla Muestra', 'Archivista', 'Archivo digital', 'Equipo de proyectos', 'BHE', 890000, 2], ['Darío Modelo', 'Digitalizador', 'Archivo digital', 'Equipo de proyectos', 'BHE', 620000, 3],
      ['Elisa Ficticia', 'Monitora', 'Huertos urbanos', 'Equipo de proyectos', 'BHE', 540000, 3], ['Fabián Supuesto', 'Monitor', 'Huertos urbanos', 'Equipo de proyectos', 'BHE', 540000, 4],
      ['Gabriela Demo', 'Relatora', 'Cursos abiertos', 'Relatores', 'BHE', 760000, 2], ['Hugo Boceto', 'Relator', 'Cursos abiertos', 'Relatores', 'BHE', 680000, 3],
      ['Irene Maqueta', 'Relatora', 'Programas para empresas', 'Relatores', 'BHE', 920000, 3], ['Joaquín Borrador', 'Relator', 'Programas para empresas', 'Relatores', 'BHE', 850000, 5],
      ['Karina Ensayo', 'Diseñadora', 'Material didáctico', 'Relatores', 'BHE', 710000, 1], ['León Prototipo', 'Desarrollador', 'Desarrollo web', 'Servicios', 'BHE', 1350000, 1],
      ['Marta Plantilla', 'Consultora', 'Consultoría', 'Servicios', 'BHE', 1600000, 1], ['Nicolás Simulado', 'Soporte', 'Soporte a clientes', 'Servicios', 'BHE', 720000, 2],
      ['Olivia Versión', 'Practicante', 'Comunicaciones', 'Prácticas', 'Convenio', 250000, 6], ['Pablo Esquema', 'Practicante', 'Soporte a clientes', 'Prácticas', 'Convenio', 250000, 7],
    ];
    var CAB_HO = ['id_pago', 'periodo', 'rut', 'nombre', 'categoria', 'area', 'centro_costo', 'financiamiento', 'proyecto', 'tipo_documento', 'folio', 'fecha_emision', 'fecha_pago', 'monto_bruto', 'tasa_retencion', 'monto_retencion', 'monto_liquido', 'estado_solicitud', 'estado_pago', 'id_movimiento_erp', 'observaciones', 'tiene_pendientes', 'ref_nomina'];
    var CAB_NOM = ['id_linea', 'mes', 'orden', 'seccion', 'estado_linea', 'rut', 'nombre', 'categoria', 'centro_costo', 'financiamiento', 'proyecto', 'tipo_documento', 'folio', 'fecha_emision', 'fecha_pago', 'periodo', 'monto_bruto', 'estado_solicitud', 'estado_pago', 'banco', 'tipo_cuenta', 'numero_cuenta', 'correo', 'detalle', 'observaciones', 'id_pago', 'fila_bd', 'confirmado_por', 'confirmado_en', 'modificado_por', 'modificado_en', 'id_movimiento_erp', 'tiene_pendientes'];
    var PROY = { 'Eficiencia energética': 'Luz Eficiente', 'Archivo digital': 'Biblioteca Digital', 'Huertos urbanos': 'Barrio Verde', 'Cursos abiertos': 'Aula Abierta', 'Desarrollo web': 'Portal Clientes' };
    var ho = [], nom = [];
    var filaHo = function (mm, p, i, fol, emi, pag, est, ref) {
      return ['=ID_PAGO()', per(mm), rut(40000010 + i * 11), p[0], p[1], '=AREA_DEL_CENTRO()', p[2], '=FINANCIAMIENTO_DEL_CENTRO()', PROY[p[2]] || '', p[4], fol, emi, pag, p[5], '=TASA()', '=RETENCION()', '=LIQUIDO()', 'Aprobada', est, '', '', 'No', ref];
    };
    for (var h = 1; h <= 10; h++) {
      var orden = 0;
      PERS.forEach(function (p, i) {
        if (h < p[6]) return;
        var conv = p[4] === 'Convenio', fol = conv ? '' : String(40 + i * 9 + h), emi = conv ? '' : fecha(h, entre(24, 28)), pag = new Date(2026, h, entre(3, 9), 12);
        var est = h < 10 || i % 5 ? 'Pagado' : 'Por confirmar', ref = h === 10 ? 'LOCT' + ('00' + i).slice(-3) : '';
        ho.push(filaHo(h, p, i, fol, emi, pag, est, ref));
        if (h === 10) nom.push([ref, per(10), ++orden, p[3], 'Confirmada', rut(40000010 + i * 11), p[0], p[1], p[2], '', PROY[p[2]] || '', p[4], fol, emi, pag, per(10), p[5], 'Aprobada', est, i % 2 ? 'Banco Demo' : 'Banco Ejemplo', i % 3 ? 'Cuenta corriente' : 'Cuenta vista', '000-' + ('00' + i).slice(-3), 'persona' + (i + 1) + '@example.com', '', '', 'HON-2026-10-' + ('00' + orden).slice(-3), ho.length + 1, 'demo@example.com', '2026-10-30 10:00:00', 'demo@example.com', '2026-10-30 10:00:00', '', 'No']);
      });
    }
    PERS.forEach(function (p, i) {
      var conv = p[4] === 'Convenio', lista = conv || i % 3 !== 1, cargada = i === 6 || i === 12;
      var fol = conv || !lista || cargada ? '' : String(51 + i * 9), emi = conv || !lista || cargada ? '' : fecha(11, entre(16, 19));
      if (cargada) ho.push(filaHo(11, p, i, String(51 + i * 9), fecha(11, 17), '', 'Pendiente', ''));
      nom.push(['LNOV' + ('00' + i).slice(-3), per(11), i + 1, p[3], 'Pendiente', rut(40000010 + i * 11), p[0], p[1], p[2], '', PROY[p[2]] || '', p[4], fol, emi, '', per(11), p[5], '', 'Pendiente', i % 2 ? 'Banco Demo' : 'Banco Ejemplo', i % 3 ? 'Cuenta corriente' : 'Cuenta vista', '000-' + ('00' + i).slice(-3), 'persona' + (i + 1) + '@example.com', '', '', '', '', '', '', 'demo@example.com', '2026-11-02 09:00:00', '', 'No']);
    });
    var vaciaHo = CAB_HO.map(function (c) { return { id_pago: '=ID_PAGO()', area: '=AREA_DEL_CENTRO()', financiamiento: '=FINANCIAMIENTO_DEL_CENTRO()', tasa_retencion: '=TASA()', monto_retencion: '=RETENCION()', monto_liquido: '=LIQUIDO()' }[c] || ''; });
    for (var w = 0; w < 40; w++) ho.push(vaciaHo);
    var H = LIBROS['demo-honorarios'] = new Libro('demo-honorarios');
    H.agregar('ESTRUCTURA_DEFINITIVA', [CAB_HO].concat(ho), ho.length + 100);
    H.agregar('CATALOGO', catalogo());
    H.agregar('LISTAS', listas({ tipo_documento: ['BHE', 'Convenio', 'Ad honorem', 'Sin documento'], estado_solicitud: ['Solicitada', 'Aprobada', 'Rechazada'], estado_pago: ['Pagado', 'Por confirmar', 'Pendiente'] }));
    H.agregar('PARAM_RETENCION', [['anio', 'tasa'], [2025, 0.145], [2026, 0.1525], [2027, 0.16]]);
    H.agregar('NOMINA', [CAB_NOM].concat(nom), 300);
    var secc = [['mes', 'seccion', 'orden']];
    [10, 11].forEach(function (mm) { ['Equipo de proyectos', 'Relatores', 'Servicios', 'Prácticas'].forEach(function (s, i) { secc.push([per(mm), s, i + 1]); }); });
    H.agregar('NOMINA_SECCIONES', secc);

    /* facturas de venta: una hoja por área. [cliente, centro, tipo, glosa, desde, hasta, meses] */
    var TODOS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
    var VENTAS = {
      'Servicios': [
        ['Comercial Uno Ficticia', 'Consultoría', 'Factura afecta', 'Asesoría mensual', 5200000, 8800000, TODOS], ['Clínica Imaginaria', 'Soporte a clientes', 'Factura afecta', 'Plan de soporte', 3100000, 3400000, TODOS],
        ['Viña Supuesta', 'Desarrollo web', 'Factura afecta', 'Etapa de desarrollo', 6400000, 12500000, [2, 4, 7, 9, 11]], ['Sample Retail LLC', 'Desarrollo web', 'Factura de exportación', 'Hito de desarrollo', 5200, 9800, [3, 6, 8, 10]],
      ],
      'Capacitación': [
        ['Municipalidad de Ejemplo', 'Programas para empresas', 'Factura exenta', 'Programa de formación', 7800000, 13400000, [3, 5, 6, 8, 9, 11]], ['Colegio Modelo', 'Cursos abiertos', 'Factura exenta', 'Inscripciones', 1900000, 4600000, [3, 4, 5, 6, 8, 9, 10]],
        ['Cooperativa Muestra', 'Seminarios', 'Factura exenta', 'Seminario anual', 2700000, 2700000, [5, 10]],
      ],
      'Proyectos': [
        ['Fondo de Prueba', 'Eficiencia energética', 'Factura exenta', 'Cuota del subsidio', 18500000, 21000000, [2, 5, 8, 11]], ['Fundación Hipotética', 'Archivo digital', 'Factura exenta', 'Cuota del subsidio', 11200000, 13800000, [3, 7, 10]],
        ['Junta de Vecinos Demo', 'Huertos urbanos', 'Factura exenta', 'Aporte del convenio', 4300000, 6200000, [4, 6, 9]],
      ],
    };
    var DOLAR = [985, 972, 961, 955, 948, 940, 936, 944, 951, 947, 940], MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov'];
    var F = LIBROS['demo-facturas'] = new Libro('demo-facturas'), fv = 300;
    F.agregar('Resumen', [['Resumen de facturación 2026'], ['Mes', 'Dólar observado promedio del mes']].concat(MESES.map(function (x, i) { return [x + ' 2026', DOLAR[i]]; })));
    Object.keys(VENTAS).forEach(function (area) {
      var filas = [['Control de facturas de venta 2026 - Área ' + area], [], ['Folio', 'Estado', 'Fecha emisión', 'Tipo documento', 'RUT cliente', 'Cliente (razón social)', 'Glosa / Hito', 'Centro de costo', 'Moneda factura', 'Monto USD', 'Monto EUR', 'Tipo de cambio de la factura', 'Monto exento (CLP)', 'Monto neto (CLP)', 'IVA (CLP)', 'Total (CLP)', 'Equivalente CLP en SII (referencia)', 'OC']];
      var det = [];
      VENTAS[area].forEach(function (c, i) { c[6].forEach(function (mm) { det.push({ c: c, i: i, m: mm, d: entre(2, mm === 11 ? 19 : 28) }); }); });
      det.sort(function (a, b) { return a.m - b.m || a.d - b.d; }).forEach(function (x, n) {
        var c = x.c, usd = c[2] === 'Factura de exportación', afecta = c[2] === 'Factura afecta', mt = usd ? entre(c[4], c[5]) : miles(entre(c[4], c[5]) * 1.25), iva = afecta ? Math.round(mt * 0.19) : 0;
        filas.push([String(++fv), n % 13 === 12 ? 'Anulada' : 'Vigente', fecha(x.m, x.d), c[2], usd ? '' : rut(49900500 + x.i * 13 + area.length), c[0], c[3], c[1], usd ? 'USD' : 'CLP', usd ? mt : '', '', usd && x.m < 10 ? DOLAR[x.m - 1] : '', usd || afecta ? '' : mt, afecta ? mt : '', afecta ? iva : '', usd ? '' : mt + iva, usd && x.m < 7 ? Math.round(mt * DOLAR[x.m - 1]) : '', 'OC-' + (100 + fv)]);
      });
      F.agregar(area, filas);
    });
  }
  if (!recuperar()) { sembrar(); guardar(); }
})();
