/**
 * ═══════════════════════════════════════════════════════════════════════════
 * HOJA DE RUTA Y CARTERA PRIORIZADA — base propia (piloto) · OGAME
 * Apps Script del Sheet «Base de la Hoja de Ruta (piloto)».
 * De «Carpeta Departamental» lee (sin escribir) monto, modalidad y beneficiarios para la ayuda memoria.
 * Del Sheet «Hoja de Ruta - Intervenciones + Normativa» usa solo la pestaña IntervencionesMTC (el universo vigente):
 * busca ahí si una intervención ya existe; al aprobar una nueva, le agrega una línea; y al aprobar un cambio de información
 * fija, corrige su fila (área, código, modalidad, discursos). No toca lo demás ni reemplaza a
 * HojaDeRuta_backend.gs, que sigue atendiendo a la página publicada.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * PESTAÑAS
 *   Universo                  una fila por intervención. En el módulo: Vigente = SI y Hoja de Ruta = SI.
 *                             Cartera Priorizada = SI → ciclo Quincenal; NO → ciclo Mensual.
 *   Hitos                     catálogo de hitos; un hito que se quita pasa a Vigente = NO.
 *   Cortes                    un corte por ciclo. Corte = plazo de actualización = fecha de corte.
 *   Reporte abierto (· Hitos) lo registrado en los cortes abiertos; se vacía al publicar cada uno.
 *   Actual (· Hitos)          lo publicado, completo: es lo único que lee la vista de consulta y el visor.
 *   Histórico de reportes / de hitos   los reportes de cada corte publicado.
 *   Solicitudes               cambios pedidos por las unidades y su resolución.
 *   Asignaciones              especialista OGAME de cada intervención, con historial (vigente: Hasta vacío).
 *   Bitácora · KPIs · Correos de alertas · Cat_Unidades · Cat_Tipos · Cat_Listas
 *
 * FLUJO DEL CORTE (igual en los dos ciclos)
 *   OGAME abre el corte → la unidad registra → el órgano valida o devuelve → OGAME valida o devuelve →
 *   OGAME publica el corte (todo validado).
 *   · Sin órgano (Cat_Unidades › Órgano = «-»): el registro pasa directo a OGAME.
 *   · Edición por etapa: la unidad edita hasta que valide el siguiente nivel; el órgano, hasta el visto
 *     bueno de OGAME; OGAME, desde la validación del órgano hasta publicar.
 *   · Hitos concluidos: si todos los hitos vigentes están publicados como «Cumplido», no se reporta.
 *   · La fecha de cada hito debe ser coherente con su estado respecto del mes de la fecha de corte.
 *
 * SOLICITUDES (van directo a OGAME, haya o no un corte abierto; no impiden publicarlo)
 *   Alta · Paso a la Cartera Priorizada · Corrección · Retiro de la Cartera Priorizada · Retiro de la Hoja de Ruta ·
 *   Alta de hito · Corrección de hito · Baja de hito
 *   · Al aprobar cambia Universo o Hitos. Lo publicado (Actual) recién cambia al publicar el corte del ciclo.
 *   · Alta: si la intervención ya está en el universo se incorpora con su mismo código y datos; si es nueva (de cualquier
 *     tipo), se pide su información fija y se agrega también al universo. Los datos que cambian cada mes (estado situacional,
 *     fase, monto, beneficiarios, financiamiento…) no se piden aquí: se reportan en el corte de cada módulo.
 *   · Un hito nuevo o modificado entra al reporte abierto; si la unidad ya había registrado, el registro vuelve a
 *     ella para que ponga o revise la fecha y el estado, y repite la validación. Quitar un hito no lo devuelve.
 *
 * PERMISOS: los del Sheet «Accesos del Hub OGAME». Columna «Cartera Priorizada» = ciclo Quincenal y
 *   «Hoja de Ruta» = ciclo Mensual. Toda acción exige el pase del ingreso único del Hub.
 *
 * INSTALACIÓN
 *   1. En el Sheet de la base: Extensiones → Apps Script, pegar este archivo completo y guardar.
 *      (recomendado) Servicios → + → Google Sheets API → Agregar: lee todas las pestañas en una sola llamada.
 *   2. Configuración del proyecto → Propiedades del script: HUB_SECRETO y ACCESOS_ID, con los mismos valores
 *      que el Apps Script de la Hoja de Ruta. (PORTADA = SI solo cuando reemplace al módulo actual.)
 *   3. Ejecutar una vez prepararBase() y revisar el registro.
 *   4. Implementar → Nueva implementación → Aplicación web: ejecutar como «Yo», acceso «Cualquier usuario».
 *      Los cambios posteriores: Gestionar implementaciones → Nueva versión.
 */

// ── CONFIGURACIÓN ──────────────────────────────────────────────────────────
var BASE_ID = '1UX-Z9LjlWozPUqJ88nGUw3pSLu95Qfh0yRoLWSM_QKA';
var CONFIG_HUB_ID = '1o9a-eKu8FqNb-OcsihkGDkBFQpnhXOgPXhpI61vadJA';   // solo si PORTADA = SI
var CARPETA_ID = '17nD83Qr1sAJWHKJMFp-81dYNDRvwP-zEA4-NCiiiaRo';      // «Carpeta Departamental» › Actual (solo lectura)
// Universo vigente. Cuando entre en funcionamiento la base de Intervenciones MTC, se apunta a ella (solo cambian estas
// líneas y las funciones de la sección UNIVERSO DE INTERVENCIONES).
var UNIVERSO_ID = '1Bjp130MWeO7sQx-EzrXh_hOs8GlGc2qg9Kq17WNLdcY', UNIVERSO_HOJA = 'IntervencionesMTC';
var TZ = 'America/Lima';
var CICLOS = ['Mensual', 'Quincenal'];
var MODULO_DE_CICLO = { Mensual: 'Hoja de Ruta', Quincenal: 'Cartera Priorizada' };
var MAX_MOTIVO = 300;

var H = { UNIVERSO: 'Universo', HITOS: 'Hitos', CORTES: 'Cortes', REP: 'Reporte abierto', REPH: 'Reporte abierto · Hitos',
          ACTUAL: 'Actual', ACTUALH: 'Actual · Hitos', HIST: 'Histórico de reportes', HISTH: 'Histórico de hitos',
          SOL: 'Solicitudes', ASIG: 'Asignaciones', BIT: 'Bitácora', KPIS: 'KPIs', CORREOS: 'Correos de alertas',
          CAT_U: 'Cat_Unidades', CAT_T: 'Cat_Tipos', CAT_L: 'Cat_Listas' };

var ENC = {};
ENC[H.UNIVERSO] = ['COD INTERNO', 'Tipo', 'Vigente', 'Unidad reportante', 'Nombre de la intervención', 'Detalle de Intervención',
  'Área de influencia', 'Tipo de Código', 'Código', 'Tipo de Infraestructura', 'Tipo de Órgano ejecutor', 'Crédito suplementario',
  'Monto del crédito S/', 'Hoja de Ruta', 'Cartera Priorizada', 'Relevancia sectorial', 'Incluida en', 'Fecha de alta',
  'Registrado por', 'Última modificación', 'Modificado por', 'Modalidad de ejecución'];
ENC[H.HITOS] = ['CODHITOS', 'COD INTERNO', 'Hito clave', 'Categoría del hito', 'Vigente', 'Fecha prevista inicial', 'Fecha de alta',
  'Registrado por', 'Última modificación', 'Modificado por'];
ENC[H.CORTES] = ['Ciclo', 'Corte', 'Estado', 'Abierto por', 'Fecha de apertura', 'Publicado por', 'Fecha de publicación',
  'Intervenciones', 'Hitos'];
ENC[H.REP] = ['ID reporte', 'Ciclo', 'Corte', 'COD INTERNO', 'Unidad reportante', 'Estado situacional', 'Estado', 'Observación',
  'Registrado por', 'Fecha de registro', 'Validado por el órgano', 'Fecha de validación del órgano', 'Validado por OGAME',
  'Fecha de validación OGAME', 'Correcciones'];
ENC[H.REPH] = ['ID reporte', 'Corte', 'COD INTERNO', 'CODHITOS', 'Fecha de Cumplimiento', 'Estado de Cumplimiento',
  'Motivo de reprogramación'];
ENC[H.HIST] = ENC[H.REP]; ENC[H.HISTH] = ENC[H.REPH];
ENC[H.ACTUAL] = ['Ciclo', 'Fecha de corte', 'Fecha de registro', 'COD INTERNO', 'Tipo', 'Grupo', 'Órgano', 'Unidad reportante',
  'Nombre de la intervención', 'Detalle de Intervención', 'Área de influencia', 'Tipo de Código', 'Código', 'Cartera Priorizada',
  'Relevancia sectorial', 'Incluida en', 'Responsable OGAME', 'Estado situacional', 'Hitos vigentes', 'Hitos cumplidos'];
ENC[H.ACTUALH] = ['Ciclo', 'Fecha de corte', 'Fecha de registro', 'COD INTERNO', 'CODHITOS', 'Hito clave', 'Categoría del hito',
  'Fecha de Cumplimiento', 'Estado de Cumplimiento', 'Motivo de reprogramación', 'Veces reprogramado'];
ENC[H.SOL] = ['ID solicitud', 'Tipo', 'Corte', 'COD INTERNO', 'Unidad reportante', 'Datos', 'Motivo', 'Estado', 'Solicitado por',
  'Fecha de solicitud', 'Resuelto por', 'Fecha de resolución', 'COD asignado', 'Sustento OGAME', 'CODHITOS', 'Corte en que se publica'];
ENC[H.ASIG] = ['Ámbito', 'Clave', 'Especialista', 'Desde', 'Hasta', 'Asignado por'];
ENC[H.BIT] = ['Fecha', 'Usuario', 'Acción', 'Detalle'];
ENC[H.KPIS] = ['Indicador', 'Valor', 'Unidad', 'Corte', 'Calculado el'];
ENC[H.CORREOS] = ['Fecha y hora', 'Órgano / entidad', 'Hitos vencidos', 'Vencen este mes', 'Vencen el próximo mes', 'Preparado por', 'Cartera'];
ENC[H.CAT_U] = ['Sigla', 'Nombre', 'Grupo', 'Órgano'];
ENC[H.CAT_T] = ['Tipo', 'Tipos de código', 'Datos de intervención', 'Módulo Intervenciones MTC', 'Grupo en la Hoja de Ruta'];
ENC[H.CAT_L] = ['Lista', 'Valor'];
// Columnas que se guardan como número; el resto, como texto (así Sheets no convierte fechas ni códigos)
var NUMERICAS = ['Intervenciones', 'Hitos', 'Hitos vigentes', 'Hitos cumplidos', 'Veces reprogramado', 'Valor',
  'Hitos vencidos', 'Vencen este mes', 'Vencen el próximo mes'];

// Estados del registro en el corte abierto. Sin fila en «Reporte abierto» = pendiente de la unidad.
var E_OBS = 'Observado', E_ORG = 'Pendiente del órgano', E_OG = 'Pendiente OGAME', E_VAL = 'Validado por OGAME';
var AMBITO = 'Hoja de Ruta';
var S_ALTA = 'Alta', S_PCART = 'Paso a la Cartera Priorizada', S_CORR = 'Corrección', S_RCART = 'Retiro de la Cartera Priorizada', S_RHR = 'Retiro de la Hoja de Ruta',
    S_HALTA = 'Alta de hito', S_HCORR = 'Corrección de hito', S_HBAJA = 'Baja de hito';
// Datos de la intervención que se corrigen por solicitud. El nombre, el tipo y la unidad no: vienen del universo.
var CAMPOS_CORRECCION = ['Detalle de Intervención', 'Área de influencia', 'Tipo de Código', 'Código', 'Modalidad de ejecución', 'Relevancia sectorial', 'Incluida en'];


// ── ENTRADA WEB ────────────────────────────────────────────────────────────
function doGet() { return responder_({ ok: true, mensaje: 'Web App Base de la Hoja de Ruta (piloto) activo' }); }
function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return responder_({ ok: false, mensaje: 'Solicitud no válida.' }); }
  return responder_(procesar(d));
}
function responder_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

var LECTURA = { datos: accDatos_, leerCorreosAlerta: accLeerCorreos_, financiera: accFinanciera_, universo: accUniverso_ };
var ESCRITURA = { registrar: accRegistrar_, validarOrgano: accValidarOrgano_, validarOgame: accValidarOgame_,
                  solicitar: accSolicitar_, resolverSolicitudes: accResolver_, abrirCorte: accAbrirCorte_,
                  publicarCorte: accPublicarCorte_, asignarResponsables: accAsignar_, registrarCorreoAlerta: accRegistrarCorreo_ };

// Acciones que no cambian lo publicado: a la página nueva se le devuelve solo lo demás (d.parcial)
var SIN_PUBLICAR = { registrar: 1, validarOrgano: 1, validarOgame: 1, solicitar: 1, resolverSolicitudes: 1, asignarResponsables: 1 };
function HOJAS_DATOS_() { return [H.UNIVERSO, H.HITOS, H.CORTES, H.REP, H.REPH, H.ACTUAL, H.ACTUALH, H.SOL, H.ASIG, H.CAT_U, H.CAT_T, H.CAT_L]; }

function procesar(d) {
  MEMO = {};
  var t0 = Date.now(), r = procesarAccion_(d);
  if (r) r._ms = Date.now() - t0;   // tiempo del script; la página lo muestra en la consola
  return r;
}
function procesarAccion_(d) {
  try {
    var acc = d && d.accion, fn = LECTURA[acc] || ESCRITURA[acc];
    if (!fn) return no_('Acción no reconocida: ' + acc);
    var v = verificarPaseHub_(d.pase);
    if (!v.ok) return { ok: false, sesion: false, mensaje: v.mensaje };
    if (acc === 'datos' && d.alEntrar) leerPiloto_(true);   // al entrar: permisos al día
    var u = permisosHub_(v.usuario);
    if (!u.ok) return u;
    if (LECTURA[acc]) { if (acc === 'datos') precargar_(HOJAS_DATOS_()); return fn(u, d); }
    // Acciones que escriben: una a la vez, leyendo de nuevo dentro del turno
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) return no_('El sistema está ocupado con otra operación. Intenta de nuevo en unos segundos.');
    try {
      var parcial = !!(d.parcial && SIN_PUBLICAR[acc]);
      precargar_(HOJAS_DATOS_().filter(function (n) { return !(parcial && n === H.ACTUAL); }));
      var r = fn(u, d);
      SpreadsheetApp.flush(); lock.releaseLock();   // ya está grabado: el siguiente no espera a que se arme esta respuesta
      // También si solo una parte del bloque se grabó: la página debe mostrar cómo quedó
      if (d.conDatos && (r.ok || (r.resultados || []).some(function (x) { return x.ok; }))) r.datos = accDatos_(u, { parcial: parcial });
      return r;
    } finally { if (lock.hasLock()) { SpreadsheetApp.flush(); lock.releaseLock(); } }
  } catch (err) {
    console.error(err && err.stack || err);
    return no_('Error: ' + (err && err.message || err));
  }
}
function no_(m, extra) { var o = { ok: false, mensaje: m }; for (var k in (extra || {})) o[k] = extra[k]; return o; }


// ── TEXTO, FECHAS ──────────────────────────────────────────────────────────
function esFecha_(f) { return !!f && typeof f.getFullYear === 'function'; }
function txt_(v) { return v === null || v === undefined ? '' : esFecha_(v) ? fmt_(v) : String(v).trim(); }
function clave_(v) { return txt_(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').toUpperCase(); }
function si_(v) { return clave_(v) === 'SI'; }
function fmt_(d) { return d ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : ''; }
function ahora_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'); }
function hoy_() { return aFecha_(Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy')); }
function aFecha_(v) {
  if (esFecha_(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var t = txt_(v), m, d = null;
  if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) d = [+m[3], +m[2], +m[1]];
  else if ((m = t.match(/^(\d{4})-(\d{2})-(\d{2})/))) d = [+m[1], +m[2], +m[3]];
  if (!d) return null;
  var f = new Date(d[0], d[1] - 1, d[2]);
  return f.getMonth() === d[1] - 1 && f.getDate() === d[2] ? f : null;   // 31/02 no es fecha
}
var MES_IDX = { ene: 0, feb: 1, mar: 2, abr: 3, may: 4, jun: 5, jul: 6, ago: 7, sep: 8, set: 8, oct: 9, nov: 10, dic: 11 };
var MESES_TXT = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
// «dic-26» → año*12 + mes; null si está vacío o no se reconoce
function indiceMes_(f) {
  if (esFecha_(f)) return f.getFullYear() * 12 + f.getMonth();
  var m = txt_(f).toLowerCase().match(/^([a-z]{3})[-\s\/.]*(\d{2}|\d{4})$/);
  if (!m || MES_IDX[m[1]] === undefined) return null;
  var a = +m[2]; if (a < 100) a += 2000;
  return a * 12 + MES_IDX[m[1]];
}
function etiquetaMes_(i) { return MESES_TXT[i % 12] + '-' + String(Math.floor(i / 12)).slice(-2); }


// ── LECTURA Y ESCRITURA DE PESTAÑAS ────────────────────────────────────────
var MEMO = {};
function libro_() { return MEMO.ss || (MEMO.ss = SpreadsheetApp.openById(BASE_ID)); }
function hoja_(n) {
  var h = libro_().getSheetByName(n);
  if (!h) throw new Error('No existe la pestaña «' + n + '». Ejecuta prepararBase().');
  return h;
}
// Lee varias pestañas en una sola llamada (servicio avanzado «Google Sheets API»). Sin el servicio, cada una se lee aparte.
function precargar_(nombres) {
  if (typeof Sheets === 'undefined' || !Sheets.Spreadsheets) return;
  try {
    var v = Sheets.Spreadsheets.Values.batchGet(BASE_ID, { ranges: nombres.map(function (n) { return "'" + n + "'"; }),
      valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'FORMATTED_STRING' }).valueRanges;
    MEMO.v = {}; nombres.forEach(function (n, i) { MEMO.v[n] = v[i].values || []; });
  } catch (e) { MEMO.v = null; console.warn('Lectura en lote no disponible: ' + (e && e.message || e)); }
}
// Filas como objetos { encabezado: texto }. Se ubican por nombre de columna, no por posición.
function leer_(n) {
  MEMO.t = MEMO.t || {};
  if (MEMO.t[n]) return MEMO.t[n];
  var v = (MEMO.v || {})[n] || hoja_(n).getDataRange().getValues(), enc = (v[0] || []).map(txt_), filas = [];
  ENC[n].forEach(function (c) { if (enc.indexOf(c) < 0) throw new Error('La pestaña «' + n + '» no tiene la columna «' + c + '».'); });
  var pos = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i].some(function (c) { return txt_(c) !== ''; })) continue;
    var o = {}; enc.forEach(function (k, j) { if (k) o[k] = txt_(v[i][j]); });
    filas.push(o); pos.push(i + 1);
  }
  // Cómo estaba cada fila al leerla, para escribir después solo las que cambien
  (MEMO.b = MEMO.b || {})[n] = enc.slice(0, ENC[n].length).join('|') !== ENC[n].join('|') ? null
    : { filas: filas.slice(), pos: pos, texto: filas.map(function (o) { return textoFila_(n, o); }) };
  return (MEMO.t[n] = filas);
}
// Una fila oculta por un filtro no se escribe y Apps Script no avisa: se quita el filtro antes de escribir
function sinFiltro_(h) { var f = h.getFilter && h.getFilter(); if (f) f.remove(); }
function textoFila_(n, o) { return JSON.stringify(ENC[n].map(function (k) { return txt_(o[k]); })); }
function matriz_(n, filas) {
  return filas.map(function (o) { return ENC[n].map(function (k) {
    var x = o[k];
    if (NUMERICAS.indexOf(k) >= 0) return x === '' || x === undefined || x === null ? '' : Number(x);
    x = x === undefined || x === null ? '' : String(x);
    return x.charAt(0) === '=' ? "'" + x : x;   // un texto que empieza con «=» no debe volverse fórmula
  }); });
}
function poner_(h, n, fila, filas) {
  if (!filas.length) return;
  var enc = ENC[n], falta = fila + filas.length - 1 - h.getMaxRows();
  if (falta > 0) h.insertRowsAfter(h.getMaxRows(), falta);
  var r = h.getRange(fila, 1, filas.length, enc.length);
  r.setNumberFormat('@');
  enc.forEach(function (k, j) { if (NUMERICAS.indexOf(k) >= 0) h.getRange(fila, j + 1, filas.length, 1).setNumberFormat('0'); });
  r.setValues(matriz_(n, filas));
}
// Escribe solo las filas que cambiaron desde que se leyó la pestaña e intercala o agrega las nuevas. false = hay que reescribirla
function escribirCambios_(n, filas) {
  var b = (MEMO.b || {})[n], tope = 60;
  if (!b) return false;
  // Las que ya estaban deben seguir todas y en el mismo orden; entre ellas, grupos de filas nuevas
  var k = 0, grupos = [], g = null;
  filas.forEach(function (o) {
    if (o === b.filas[k]) { k++; g = null; } else { if (!g) grupos.push(g = { tras: k - 1, filas: [] }); g.filas.push(o); }
  });
  if (k < b.filas.length || grupos.length > 10) return false;
  var cambian = []; b.filas.forEach(function (o, i) { if (textoFila_(n, o) !== b.texto[i]) cambian.push(i); });
  if (cambian.length > tope) return false;
  var h = hoja_(n);
  if (cambian.length || grupos.length) sinFiltro_(h);
  for (var i = 0; i < cambian.length;) {   // filas seguidas, en una sola escritura
    var j = i; while (j + 1 < cambian.length && b.pos[cambian[j + 1]] === b.pos[cambian[j]] + 1) j++;
    poner_(h, n, b.pos[cambian[i]], cambian.slice(i, j + 1).map(function (k) { return b.filas[k]; }));
    i = j + 1;
  }
  grupos.reverse().forEach(function (x) {   // de abajo hacia arriba, para no mover las posiciones que faltan
    if (x.tras === b.filas.length - 1) { poner_(h, n, h.getLastRow() + 1, x.filas); return; }
    var fila = x.tras < 0 ? 1 : b.pos[x.tras];
    h.insertRowsAfter(fila, x.filas.length); poner_(h, n, fila + 1, x.filas);
  });
  return true;
}
// Deja la pestaña igual a «filas»: solo lo que cambió o, si no se puede, completa (con el encabezado de ENC)
function escribir_(n, filas) {
  if (escribirCambios_(n, filas)) { MEMO.t[n] = filas; MEMO.b[n] = null; return; }
  if (MEMO.b) MEMO.b[n] = null;
  var h = hoja_(n), antes = h.getLastRow(), enc = ENC[n];
  sinFiltro_(h);
  h.getRange(1, 1, 1, enc.length).setValues([enc]);
  poner_(h, n, 2, filas);
  var sobra = antes - 1 - filas.length;
  if (sobra > 0) h.getRange(filas.length + 2, 1, sobra, Math.max(enc.length, h.getLastColumn())).clearContent();
  MEMO.t = MEMO.t || {}; MEMO.t[n] = filas;
}
function agregar_(n, filas) {
  if (!filas.length) return;
  var h = hoja_(n); sinFiltro_(h);
  poner_(h, n, h.getLastRow() + 1, filas);
  if (MEMO.b) MEMO.b[n] = null;
  // Lo ya leído se completa con lo agregado, sin volver a leer la pestaña
  if ((MEMO.t || {})[n]) MEMO.t[n] = MEMO.t[n].concat(filas.map(function (f) { var o = {}; ENC[n].forEach(function (k) { o[k] = txt_(f[k]); }); return o; }));
}
function anotar_(u, accion, detalle) { agregar_(H.BIT, [{ 'Fecha': ahora_(), 'Usuario': u.usuario, 'Acción': accion, 'Detalle': detalle }]); }
function porClave_(filas, k) { var o = {}; filas.forEach(function (f) { if (f[k]) o[f[k]] = f; }); return o; }
function agrupar_(filas, k) { var o = {}; filas.forEach(function (f) { (o[f[k]] = o[f[k]] || []).push(f); }); return o; }


// ── CATÁLOGOS E INFORMACIÓN DE CADA INTERVENCIÓN ───────────────────────────
function catalogos_() {
  if (MEMO.cat) return MEMO.cat;
  var c = { unidades: {}, tipos: {}, listas: {}, modalidades: MODALIDADES };
  leer_(H.CAT_U).forEach(function (r) { c.unidades[r['Sigla']] = { nombre: r['Nombre'] || r['Sigla'], grupo: r['Grupo'], organo: r['Órgano'] }; });
  leer_(H.CAT_T).forEach(function (r) {
    c.tipos[r['Tipo']] = { codigos: r['Tipos de código'].split(';').map(txt_).filter(Boolean), datos: si_(r['Datos de intervención']),
                           grupo: r['Grupo en la Hoja de Ruta'] };
  });
  leer_(H.CAT_L).forEach(function (r) { (c.listas[r['Lista']] = c.listas[r['Lista']] || []).push(r['Valor']); });
  return (MEMO.cat = c);
}
function delCatalogo_(lista, v) {   // valor tal como está en la lista; null si no está
  var k = clave_(v), l = catalogos_().listas[lista] || [];
  for (var i = 0; i < l.length; i++) if (clave_(l[i]) === k) return l[i];
  return null;
}
function sinOrgano_(o) { o = txt_(o); return o === '' || o === '-'; }
function cicloDe_(f) { return si_(f['Vigente']) && si_(f['Hoja de Ruta']) ? (si_(f['Cartera Priorizada']) ? 'Quincenal' : 'Mensual') : ''; }
// { COD INTERNO → { cod, fila, ciclo, unidad, organo, resp } } del Universo (ciclo '' = fuera del módulo)
function info_() {
  var cat = catalogos_(), resp = {}, r = {};
  leer_(H.ASIG).forEach(function (a) { if (a['Ámbito'] === AMBITO && !a['Hasta']) resp[a['Clave']] = a['Especialista']; });
  leer_(H.UNIVERSO).forEach(function (f) {
    var c = f['COD INTERNO'], u = cat.unidades[f['Unidad reportante']] || {};
    r[c] = { cod: c, fila: f, ciclo: cicloDe_(f), unidad: f['Unidad reportante'], organo: u.organo || '', grupo: u.grupo || '', resp: resp[c] || '' };
  });
  return r;
}
function hitosVigentes_() { return agrupar_(leer_(H.HITOS).filter(function (h) { return !(clave_(h['Vigente']) === 'NO'); }), 'COD INTERNO'); }


// ── CORTES ─────────────────────────────────────────────────────────────────
function cortes_() {
  var r = {};
  CICLOS.forEach(function (c) { r[c] = { abierto: null, publicado: null }; });
  leer_(H.CORTES).forEach(function (f) {
    if (!r[f['Ciclo']]) return;
    if (f['Estado'] === 'Abierto') r[f['Ciclo']].abierto = f;
    if (f['Estado'] === 'Publicado') r[f['Ciclo']].publicado = f;
  });
  return r;
}
function idReporte_(cod, corte) { return cod + ' · ' + corte; }
function etiquetaCorte_(ciclo, corte) { return ciclo + (corte ? ' · ' + corte : ''); }

// d = { ciclo, plazo }. Si el corte está abierto, corrige el plazo; si no, abre uno nuevo.
function accAbrirCorte_(u, d) {
  var ciclo = txt_(d.ciclo), err = permisoCiclo_(u, ciclo, 'GESTIONAR CORTE'); if (err) return no_(err);
  var plazo = aFecha_(d.plazo); if (!plazo) return no_('Indica el plazo de actualización (fecha de corte).');
  var todos = leer_(H.CORTES), c = cortes_()[ciclo], corte = fmt_(plazo);
  var desde = c.abierto ? aFecha_(c.abierto['Fecha de apertura']) : hoy_();
  if (plazo < desde) return no_('El plazo no puede ser anterior a la apertura del corte (' + fmt_(desde) + ').');
  if (c.publicado && plazo <= aFecha_(c.publicado['Corte'])) return no_('El plazo debe ser posterior al último corte publicado (' + c.publicado['Corte'] + ').');
  var cambiados = 0;
  if (c.abierto) {
    var antes = c.abierto['Corte'];
    if (antes === corte) return { ok: true, corte: c.abierto, mensaje: 'El corte ya tiene ese plazo.' };
    c.abierto['Corte'] = corte;
    escribir_(H.CORTES, todos);
    var ids = {};
    var reps = leer_(H.REP), rh = leer_(H.REPH);
    reps.forEach(function (r) {
      if (r['Ciclo'] !== ciclo) return;
      ids[r['ID reporte']] = idReporte_(r['COD INTERNO'], corte);
      r['ID reporte'] = ids[r['ID reporte']]; r['Corte'] = corte; cambiados++;
    });
    rh.forEach(function (h) { if (ids[h['ID reporte']]) { h['ID reporte'] = ids[h['ID reporte']]; h['Corte'] = corte; } });
    if (cambiados) { escribir_(H.REP, reps); escribir_(H.REPH, rh); }
    anotar_(u, 'Corte corregido', ciclo + ' · ' + antes + ' → ' + corte);
    return { ok: true, corte: c.abierto, actualizados: cambiados, mensaje: 'Plazo corregido.' };
  }
  var f = { 'Ciclo': ciclo, 'Corte': corte, 'Estado': 'Abierto', 'Abierto por': u.usuario, 'Fecha de apertura': ahora_() };
  agregar_(H.CORTES, [f]);
  anotar_(u, 'Corte abierto', ciclo + ' · ' + corte);
  return { ok: true, corte: f, mensaje: 'Corte abierto.' };
}


// ── HITOS: reglas ──────────────────────────────────────────────────────────
//   Cumplido → fecha del mes de corte o anterior · En proceso y Reprogramado → del mes de corte o posterior ·
//   No iniciado → sin fecha, o del mes de corte o posterior. Reprogramado exige motivo.
function normalizarHito_(h) {
  var e = delCatalogo_('Estado de Cumplimiento', h.estado || 'No iniciado'), i = indiceMes_(h.fecha);
  return { codhito: txt_(h.codhito), fecha: i === null ? txt_(h.fecha) : etiquetaMes_(i), estado: e || txt_(h.estado),
           motivo: e === 'Reprogramado' ? txt_(h.motivo).slice(0, MAX_MOTIVO) : '', reconocido: !!e };
}
function errorHito_(h, ref) {
  var e = h.estado, i = indiceMes_(h.fecha), mes = etiquetaMes_(ref);
  if (!h.reconocido) return 'estado no reconocido: «' + e + '»';
  if (h.fecha && i === null) return 'la fecha «' + h.fecha + '» no es válida';
  if (e === 'No iniciado') return i !== null && i < ref ? 'un hito «No iniciado» no puede tener fecha anterior a ' + mes + ': actualiza el estado o reprográmalo con una nueva fecha' : '';
  if (i === null) return 'un hito «' + e + '» necesita fecha de cumplimiento';
  if (e === 'Cumplido' && i > ref) return 'un hito «Cumplido» no puede tener fecha posterior a ' + mes;
  if (e === 'En proceso' && i < ref) return 'un hito «En proceso» no puede tener fecha anterior a ' + mes + ': si no se cumplió en su fecha, márcalo «Reprogramado» con una nueva fecha';
  if (e === 'Reprogramado' && i < ref) return 'un hito «Reprogramado» debe tener una nueva fecha desde ' + mes;
  if (e === 'Reprogramado' && !h.motivo) return 'falta el motivo de reprogramación';
  return '';
}
function errorHitos_(hitos, nombres, corte) {
  var ref = indiceMes_(aFecha_(corte)), l = [];
  hitos.forEach(function (h) { var e = errorHito_(h, ref); if (e) l.push('«' + (nombres[h.codhito] || h.codhito) + '»: ' + e); });
  return l.length ? 'Revisa los hitos — ' + l.join(' | ') : '';
}
// Lo que se publicaría de cada hito vigente: lo enviado; si no, lo registrado en el corte; si no, lo publicado
function hitosEfectivos_(vigentes, enviados, registrados, publicados) {
  var env = {}; (enviados || []).forEach(function (h) { env[txt_(h.codhito)] = h; });
  return (vigentes || []).map(function (v) {
    var c = v['CODHITOS'], f = registrados[c] || publicados[c];
    return normalizarHito_(env[c] || (f ? { codhito: c, fecha: f['Fecha de Cumplimiento'], estado: f['Estado de Cumplimiento'], motivo: f['Motivo de reprogramación'] } : { codhito: c }));
  });
}
function filaHitoRep_(id, corte, cod, h) {
  return { 'ID reporte': id, 'Corte': corte, 'COD INTERNO': cod, 'CODHITOS': h.codhito, 'Fecha de Cumplimiento': h.fecha,
           'Estado de Cumplimiento': h.estado, 'Motivo de reprogramación': h.motivo };
}
function concluida_(vigentes, publicados) {
  return !!(vigentes && vigentes.length) && vigentes.every(function (h) {
    var p = publicados[h['CODHITOS']]; return !!p && p['Estado de Cumplimiento'] === 'Cumplido';
  });
}

// Todo lo que necesitan las acciones del corte abierto, en memoria
function mesa_() {
  var rh = leer_(H.REPH), porCod = {};
  rh.forEach(function (h) { (porCod[h['COD INTERNO']] = porCod[h['COD INTERNO']] || {})[h['CODHITOS']] = h; });
  return { info: info_(), cortes: cortes_(), vig: hitosVigentes_(), pub: porClave_(leer_(H.ACTUALH), 'CODHITOS'),
           reps: leer_(H.REP), rep: porClave_(leer_(H.REP), 'COD INTERNO'), hrep: porCod };
}
function guardarMesa_(m) {
  escribir_(H.REP, m.reps);
  var l = [];
  m.reps.forEach(function (r) { var hs = m.hrep[r['COD INTERNO']] || {}; Object.keys(hs).forEach(function (c) { l.push(hs[c]); }); });
  escribir_(H.REPH, l);
}
function ponerHitos_(m, rep, hitos) {
  var o = {}; hitos.forEach(function (h) { o[h.codhito] = filaHitoRep_(rep['ID reporte'], rep['Corte'], rep['COD INTERNO'], h); });
  m.hrep[rep['COD INTERNO']] = o;
}
function nombresHitos_(vigentes) { var o = {}; (vigentes || []).forEach(function (h) { o[h['CODHITOS']] = h['Hito clave']; }); return o; }
function hitosAjenos_(enviados, vigentes) {
  var n = nombresHitos_(vigentes), l = (enviados || []).map(function (h) { return txt_(h.codhito); }).filter(function (c) { return !(c in n); });
  return l.length ? 'Hitos que no están vigentes en esta intervención: ' + l.join(', ') + '. Vuelve a cargar la página.' : '';
}


// ── ACCIÓN: REGISTRAR (unidad) ─────────────────────────────────────────────
// d = { cod, estado, hitos: [{ codhito, fecha, estado, motivo }] } · o varios a la vez: { items: [{ cod, estado, hitos }] }
function accRegistrar_(u, d) {
  var items = d.items || [d]; if (!items.length) return no_('No hay registros por guardar.');
  var m = mesa_(), res = [], hechos = [];
  items.forEach(function (it) {
    var cod = txt_(it.cod), err = registrarUno_(u, m, cod, it), rep = m.rep[cod];
    if (err) { res.push({ cod: cod, ok: false, mensaje: err }); return; }
    res.push({ cod: cod, ok: true, estado: rep['Estado'] }); hechos.push(rep['ID reporte']);
  });
  if (hechos.length) { guardarMesa_(m); anotar_(u, 'Registro', hechos.join(', ').slice(0, 5000)); }
  if (!d.items) return res[0].ok ? { ok: true, estado: res[0].estado, mensaje: 'Registro guardado.' } : no_(res[0].mensaje);
  var mal = res.filter(function (r) { return !r.ok; });
  return { ok: !mal.length, resultados: res, mensaje: mal.length ? mal.map(function (r) { return r.cod + ': ' + r.mensaje; }).join(' | ') : 'Listo.' };
}
// Aplica un registro en memoria. Devuelve el error, sin haber cambiado nada, o ''.
function registrarUno_(u, m, cod, d) {
  var i = m.info[cod], err = permiso_(u, 'REGISTRAR', i, cod); if (err) return err;
  var corte = m.cortes[i.ciclo].abierto; if (!corte) return sinCorte_(i.ciclo);
  var vig = m.vig[cod] || [], rep = m.rep[cod];
  if (!rep && concluida_(vig, m.pub)) return 'Hitos concluidos: todos los hitos de esta intervención están cumplidos, no se reporta en este corte.';
  if (rep && rep['Estado'] === E_VAL) return 'Este registro ya fue validado por OGAME: para corregirlo, OGAME debe retirar su validación.';
  if (rep && rep['Estado'] === E_OG && !sinOrgano_(i.organo)) return 'Este registro ya fue validado por el órgano: para corregirlo, el órgano debe devolverlo o retirar su validación.';
  if (!txt_(d.estado)) return 'Escribe el estado situacional.';
  if ((err = hitosAjenos_(d.hitos, vig))) return err;
  var hitos = hitosEfectivos_(vig, d.hitos, m.hrep[cod] || {}, m.pub);
  if ((err = errorHitos_(hitos, nombresHitos_(vig), corte['Corte']))) return err;
  if (!rep) { rep = m.rep[cod] = {}; m.reps.push(rep); }
  Object.assign(rep, { 'ID reporte': idReporte_(cod, corte['Corte']), 'Ciclo': i.ciclo, 'Corte': corte['Corte'], 'COD INTERNO': cod,
    'Unidad reportante': i.unidad, 'Estado situacional': txt_(d.estado), 'Estado': sinOrgano_(i.organo) ? E_OG : E_ORG, 'Observación': '',
    'Registrado por': u.usuario, 'Fecha de registro': ahora_(), 'Validado por el órgano': '', 'Fecha de validación del órgano': '',
    'Validado por OGAME': '', 'Fecha de validación OGAME': '', 'Correcciones': rep['Correcciones'] || '' });
  ponerHitos_(m, rep, hitos);
  return '';
}
function sinCorte_(ciclo) { return 'No hay un corte ' + ciclo.toLowerCase() + ' abierto: el registro y la validación se habilitan cuando OGAME lo abra.'; }

// Cambios de contenido del órgano o de OGAME: actualiza el registro y deja constancia en «Correcciones»
function corregir_(m, rep, it, nivel, u) {
  var cod = rep['COD INTERNO'], vig = m.vig[cod] || [], err = hitosAjenos_(it.hitos, vig); if (err) return { error: err };
  var antes = m.hrep[cod] || {}, hitos = hitosEfectivos_(vig, it.hitos, antes, m.pub), nombres = nombresHitos_(vig), cambios = [];
  var estado = it.estado === undefined ? rep['Estado situacional'] : txt_(it.estado);
  if (!estado) return { error: 'Escribe el estado situacional.' };
  if ((err = errorHitos_(hitos, nombres, rep['Corte']))) return { error: err };
  if (estado !== rep['Estado situacional']) cambios.push({ campo: 'Estado situacional', antes: rep['Estado situacional'], ahora: estado });
  hitos.forEach(function (h) {
    var a = antes[h.codhito] || {}, t = function (f, e, mo) { return [f, e, mo].filter(Boolean).join(' · '); };
    var x = t(a['Fecha de Cumplimiento'], a['Estado de Cumplimiento'], a['Motivo de reprogramación']), y = t(h.fecha, h.estado, h.motivo);
    if (x !== y) cambios.push({ campo: h.codhito, antes: x, ahora: y });
  });
  return { cambios: cambios, aplicar: function () {
    if (!cambios.length) return;
    rep['Estado situacional'] = estado; ponerHitos_(m, rep, hitos);
    var l = json_(rep['Correcciones'], []); l.push({ nivel: nivel, usuario: u.usuario, fecha: ahora_(), cambios: cambios });
    while (l.length > 1 && JSON.stringify(l).length > 45000) l.shift();   // límite de una celda
    rep['Correcciones'] = JSON.stringify(l);
  } };
}
function json_(s, def) { try { return s ? JSON.parse(s) : def; } catch (e) { return def; } }


// ── ACCIÓN: VALIDAR (órgano) ───────────────────────────────────────────────
// d.items = [{ cod, decision: 'Validado' | 'Observado' | 'Pendiente', observacion, estado?, hitos? }]
function accValidarOrgano_(u, d) {
  return validar_(u, d, 'VALIDAR N1', function (m, i, rep, it) {
    if (sinOrgano_(i.organo)) return 'Esta intervención no tiene órgano validador: pasa directo a OGAME.';
    if (rep['Estado'] === E_VAL) return 'Este registro ya fue validado por OGAME: para corregirlo, OGAME debe retirar su validación.';
    return errorDecision_(it);
  }, function (rep, it) {
    var ok = it.decision === 'Validado';
    rep['Estado'] = ok ? E_OG : it.decision === 'Observado' ? E_OBS : E_ORG;
    rep['Observación'] = it.decision === 'Observado' ? txt_(it.observacion) : '';
    rep['Validado por el órgano'] = ok ? u.usuario : ''; rep['Fecha de validación del órgano'] = ok ? ahora_() : '';
  }, 'Órgano');
}

// ── ACCIÓN: VALIDAR (OGAME) ───────────────────────────────────────────────
// Igual que el órgano: valida, devuelve a la unidad con una observación o retira su validación.
// d.items = [{ cod, decision: 'Validado' | 'Observado' | 'Pendiente', observacion, estado?, hitos? }] · también acepta { cod, validar: true | false }
function accValidarOgame_(u, d) {
  (d.items || []).forEach(function (it) { if (it.decision === undefined) it.decision = it.validar ? 'Validado' : 'Pendiente'; });
  return validar_(u, d, 'VALIDAR N2', function (m, i, rep, it) {
    if (rep['Estado'] === E_OBS) return 'El registro está devuelto a la unidad: debe corregirlo.';
    if (rep['Estado'] !== E_OG && rep['Estado'] !== E_VAL) return 'El órgano aún no valida este registro.';
    return errorDecision_(it);
  }, function (rep, it) {
    var ok = it.decision === 'Validado', dev = it.decision === 'Observado';
    rep['Estado'] = ok ? E_VAL : dev ? E_OBS : E_OG;
    rep['Observación'] = dev ? txt_(it.observacion) : '';
    rep['Validado por OGAME'] = ok ? u.usuario : ''; rep['Fecha de validación OGAME'] = ok ? ahora_() : '';
    if (dev) { rep['Validado por el órgano'] = ''; rep['Fecha de validación del órgano'] = ''; }   // corregido, vuelve a pasar por el órgano
  }, 'OGAME');
}
function errorDecision_(it) {
  if (['Validado', 'Observado', 'Pendiente'].indexOf(it.decision) < 0) return 'Decisión no válida.';
  return it.decision === 'Observado' && txt_(it.observacion).length < 5 ? 'Escribe la observación para la unidad.' : '';
}
function validar_(u, d, funcion, revisar, aplicar, nivel) {
  var items = d.items || []; if (!items.length) return no_('No hay registros por validar.');
  var m = mesa_(), res = [], hechos = [];
  items.forEach(function (it) {
    var cod = txt_(it.cod), i = m.info[cod], rep = m.rep[cod];
    var err = permiso_(u, funcion, i, cod) || (!m.cortes[i.ciclo].abierto ? sinCorte_(i.ciclo) : '') ||
              (!rep ? 'La unidad aún no registra esta intervención en el corte.' : '') || revisar(m, i, rep, it);
    // Observar o retirar la validación no exige hitos coherentes; validar o cambiar contenido, sí
    var valida = it.decision === 'Validado', edita = it.estado !== undefined || (it.hitos && it.hitos.length);
    var c = null;
    if (!err && (valida || edita)) { c = corregir_(m, rep, it, nivel, u); err = c.error || ''; }
    if (err) { res.push({ cod: cod, ok: false, mensaje: err }); return; }
    if (c) c.aplicar();
    aplicar(rep, it);
    res.push({ cod: cod, ok: true, estado: rep['Estado'] }); hechos.push(cod + ' → ' + rep['Estado']);
  });
  if (hechos.length) { guardarMesa_(m); anotar_(u, 'Validación · ' + nivel, hechos.join(', ').slice(0, 5000)); }
  var mal = res.filter(function (r) { return !r.ok; });
  return { ok: !mal.length, resultados: res, mensaje: mal.length ? mal.map(function (r) { return r.cod + ': ' + r.mensaje; }).join(' | ') : 'Listo.' };
}


// ── PUBLICACIÓN DEL CORTE ──────────────────────────────────────────────────
function revisarCorte_(m, ciclo) {
  var f = { unidad: [], organo: [], ogame: [], fechas: [] }, listas = [], concluidas = [], corte = m.cortes[ciclo].abierto;
  Object.keys(m.info).forEach(function (cod) {
    var i = m.info[cod], rep = m.rep[cod], vig = m.vig[cod] || [];
    if (i.ciclo !== ciclo) return;
    if (!rep) { if (concluida_(vig, m.pub)) concluidas.push(cod); else f.unidad.push(cod); return; }
    if (rep['Estado'] === E_OBS) { f.unidad.push(cod); return; }
    if (rep['Estado'] === E_ORG) { f.organo.push(cod); return; }
    if (rep['Estado'] !== E_VAL) { f.ogame.push(cod); return; }
    if (corte && errorHitos_(hitosEfectivos_(vig, null, m.hrep[cod] || {}, m.pub), {}, corte['Corte'])) { f.fechas.push(cod); return; }
    listas.push(cod);
  });
  var total = Object.keys(f).reduce(function (n, k) { return n + f[k].length; }, 0);
  return { faltan: f, total: total, listas: listas, concluidas: concluidas };
}
function textoFaltan_(f) {
  var t = { unidad: 'pendientes de la unidad', organo: 'pendientes del órgano', ogame: 'pendientes de OGAME',
            fechas: 'con fechas de hitos incoherentes con el corte' };
  return Object.keys(t).filter(function (k) { return f[k].length; }).map(function (k) {
    return t[k] + ' (' + f[k].length + '): ' + f[k].slice(0, 15).join(', ') + (f[k].length > 15 ? '…' : '');
  }).join(' · ');
}
// Datos de la intervención que van a Actual, tomados del Universo
function identidadActual_(i) {
  var f = i.fila, o = { 'Ciclo': i.ciclo, 'COD INTERNO': i.cod, 'Grupo': (catalogos_().tipos[f['Tipo']] || {}).grupo || '', 'Órgano': i.organo || '-',
                        'Responsable OGAME': i.resp };
  ['Tipo', 'Unidad reportante', 'Nombre de la intervención', 'Detalle de Intervención', 'Área de influencia', 'Tipo de Código', 'Código',
   'Cartera Priorizada', 'Relevancia sectorial', 'Incluida en'].forEach(function (k) { o[k] = f[k]; });
  return o;
}
// Veces reprogramado: suma una cuando el hito queda «Reprogramado» con una fecha distinta a la de su reprogramación anterior
function vecesReprogramado_(h, pub, hist) {
  var n = pub ? Number(pub['Veces reprogramado']) || 0 : 0;
  if (h.estado !== 'Reprogramado') return n;
  var ant = null;
  if (pub && pub['Estado de Cumplimiento'] === 'Reprogramado') ant = indiceMes_(pub['Fecha de Cumplimiento']);
  else {
    var mejor = null;
    (hist || []).forEach(function (x) {
      var t = aFecha_(x['Corte']);
      if (x['Estado de Cumplimiento'] === 'Reprogramado' && t && (!mejor || t >= mejor)) { mejor = t; ant = indiceMes_(x['Fecha de Cumplimiento']); }
    });
  }
  return indiceMes_(h.fecha) === ant ? n : n + 1;
}

// d = { ciclo }
function accPublicarCorte_(u, d) {
  var ciclo = txt_(d.ciclo), err = permisoCiclo_(u, ciclo, 'GESTIONAR CORTE'); if (err) return no_(err);
  var m = mesa_(), corte = m.cortes[ciclo].abierto; if (!corte) return no_('No hay un corte ' + ciclo.toLowerCase() + ' abierto.');
  var rev = revisarCorte_(m, ciclo);
  if (rev.total) return no_('Aún no se puede publicar: ' + textoFaltan_(rev.faltan), { faltan: rev.faltan });
  var fc = corte['Corte'], actual = leer_(H.ACTUAL), actualH = leer_(H.ACTUALH);
  var antes = porClave_(actual, 'COD INTERNO'), antesH = agrupar_(actualH, 'COD INTERNO'), histH = agrupar_(leer_(H.HISTH), 'CODHITOS');
  var nuevo = [], nuevoH = [], nInt = 0, nHit = 0, retiradas = [];
  // Se rehace Actual en el orden del Universo. Lo del otro ciclo queda como estaba, salvo lo que sale o cambia de ciclo.
  Object.keys(m.info).forEach(function (cod) {
    var i = m.info[cod], a = antes[cod], rep = m.rep[cod];
    var toca = i.ciclo === ciclo || (a && a['Ciclo'] === ciclo);
    if (!toca) { if (a) { nuevo.push(a); nuevoH = nuevoH.concat(antesH[cod] || []); } return; }
    if (!i.ciclo) { if (a) retiradas.push(cod); return; }
    var reporta = i.ciclo === ciclo && rep;
    if (!reporta && !a) return;   // recién incorporada al otro ciclo: aparece cuando se publique ese corte
    var fila = identidadActual_(i);
    fila['Fecha de corte'] = reporta ? fc : a['Fecha de corte'];
    fila['Fecha de registro'] = reporta ? fmt_(aFecha_(rep['Fecha de registro'])) : a['Fecha de registro'];
    fila['Estado situacional'] = reporta ? rep['Estado situacional'] : a['Estado situacional'];
    var cumplidos = 0, nVig = 0;
    (m.vig[cod] || []).forEach(function (v) {
      var c = v['CODHITOS'], p = m.pub[c];
      if (!reporta && !p) return;   // hito nuevo de una intervención que no se publica en este corte
      var h = hitosEfectivos_([v], null, reporta ? (m.hrep[cod] || {}) : {}, m.pub)[0];
      nVig++; if (h.estado === 'Cumplido') cumplidos++;
      nuevoH.push({ 'Ciclo': i.ciclo, 'Fecha de corte': fila['Fecha de corte'], 'Fecha de registro': fila['Fecha de registro'], 'COD INTERNO': cod,
        'CODHITOS': c, 'Hito clave': v['Hito clave'], 'Categoría del hito': v['Categoría del hito'], 'Fecha de Cumplimiento': h.fecha,
        'Estado de Cumplimiento': h.estado, 'Motivo de reprogramación': h.motivo,
        'Veces reprogramado': reporta ? vecesReprogramado_(h, p, histH[c]) : Number(p['Veces reprogramado']) || 0 });
      if (reporta) nHit++;
    });
    fila['Hitos vigentes'] = nVig; fila['Hitos cumplidos'] = cumplidos;
    nuevo.push(fila); if (reporta) nInt++;
  });
  escribir_(H.ACTUAL, nuevo); escribir_(H.ACTUALH, nuevoH);
  // Se relee lo grabado: si algo no coincide, el corte sigue abierto y no se pierde nada de lo registrado
  SpreadsheetApp.flush();
  var malas = comprobar_(H.ACTUAL, nuevo).concat(comprobar_(H.ACTUALH, nuevoH));
  if (malas.length) return no_('No se pudo publicar el corte: ' + malas.length + ' filas no se grabaron (' + malas.slice(0, 8).join(', ') + '). El corte sigue abierto; avisa al administrador.');

  // Histórico (sin repetir, por si una publicación anterior quedó a medias)
  var ya = porClave_(leer_(H.HIST), 'ID reporte');
  var delCiclo = m.reps.filter(function (r) { return r['Ciclo'] === ciclo; }), nuevos = delCiclo.filter(function (r) { return !ya[r['ID reporte']]; });
  agregar_(H.HIST, nuevos);
  var hh = []; nuevos.forEach(function (r) { var o = m.hrep[r['COD INTERNO']] || {}; Object.keys(o).forEach(function (c) { hh.push(o[c]); }); });
  agregar_(H.HISTH, hh);
  m.reps = m.reps.filter(function (r) { return r['Ciclo'] !== ciclo; });
  guardarMesa_(m);
  var todos = leer_(H.CORTES);
  Object.assign(corte, { 'Estado': 'Publicado', 'Publicado por': u.usuario, 'Fecha de publicación': ahora_(), 'Intervenciones': nInt, 'Hitos': nHit });
  escribir_(H.CORTES, todos);
  var sols = leer_(H.SOL), nSol = 0;
  sols.forEach(function (s) {
    if (s['Estado'] === 'Aprobada' && !s['Corte en que se publica'] && s['Corte'].indexOf(ciclo) === 0) { s['Corte en que se publica'] = etiquetaCorte_(ciclo, fc); nSol++; }
  });
  if (nSol) escribir_(H.SOL, sols);
  anotar_(u, 'Corte publicado', ciclo + ' · ' + fc + ' · ' + nInt + ' intervenciones, ' + nHit + ' hitos, ' + rev.concluidas.length + ' con hitos concluidos' +
    (retiradas.length ? ' · salen: ' + retiradas.join(', ') : ''));
  var kpis;
  try { kpis = actualizarKpis_(); } catch (e) { kpis = { ok: false, mensaje: e.message }; console.error('KPIs: ' + e.message); }
  return { ok: true, publicadas: nInt, hitos: nHit, concluidas: rev.concluidas.length, retiradas: retiradas, solicitudes: nSol, kpis: kpis, mensaje: 'Corte publicado.' };
}
function comprobar_(n, filas) {
  if (!filas.length) return [];
  var v = hoja_(n).getRange(2, 1, filas.length, ENC[n].length).getValues(), e = matriz_(n, filas), malas = [];
  var t = function (x) { return txt_(x).replace(/\r/g, '').replace(/^'=/, '='); };
  e.forEach(function (f, i) { if (f.some(function (c, j) { return t(c) !== t(v[i][j]); })) malas.push(filas[i]['CODHITOS'] || filas[i]['COD INTERNO']); });
  return malas;
}


// ── INDICADORES ────────────────────────────────────────────────────────────
// Se calculan de lo publicado. «Intervenciones» = tipos del grupo Intervenciones (Proyecto y Servicio).
// Con la propiedad PORTADA = SI se copian además a la portada del Hub; en el piloto, no.
function calcularKpis_() {
  var a = leer_(H.ACTUAL), h = leer_(H.ACTUALH), c = cortes_(), mejor = null;
  CICLOS.forEach(function (k) { var f = c[k].publicado && aFecha_(c[k].publicado['Corte']); if (f && (!mejor || f > mejor)) mejor = f; });
  var n = a.filter(function (r) { return r['Grupo'] === 'Intervenciones'; }).length;
  return { corte: mejor, valores: [['Registros', a.length], ['Intervenciones', n], ['Normativas, Acciones y Políticas Públicas', a.length - n],
    ['Hitos Programados', h.length], ['Hitos Cumplidos', h.filter(function (x) { return x['Estado de Cumplimiento'] === 'Cumplido'; }).length]] };
}
function actualizarKpis_() {
  var k = calcularKpis_(), t = ahora_();
  escribir_(H.KPIS, k.valores.map(function (v) { return { 'Indicador': v[0], 'Valor': v[1], 'Unidad': 'Número', 'Corte': fmt_(k.corte), 'Calculado el': t }; }));
  if (!si_(propiedad_('PORTADA'))) return { ok: true, portada: false, valores: k.valores };
  var h = SpreadsheetApp.openById(CONFIG_HUB_ID).getSheetByName('KPIS'); if (!h) throw new Error('No existe la pestaña KPIS de la portada.');
  sinFiltro_(h);
  var v = h.getDataRange().getDisplayValues(), ini = -1, fin = v.length, faltan = [];
  for (var r = 0; r < v.length; r++) {
    var s = txt_(v[r][0]);
    if (ini < 0 && s === 'Hoja de Ruta Estratégica') { ini = r; continue; }
    if (ini >= 0 && s) { fin = r; break; }
  }
  if (ini < 0) throw new Error('No se encontró la sección «Hoja de Ruta Estratégica» en KPIS.');
  if (k.corte) h.getRange(ini + 1, 3).setValue(('0' + k.corte.getDate()).slice(-2) + '-' + MESES_TXT[k.corte.getMonth()].replace('sep', 'set') + '-' + String(k.corte.getFullYear()).slice(-2));
  k.valores.forEach(function (x) {
    for (var q = ini; q < fin; q++) if (txt_(v[q][3]) === x[0]) { h.getRange(q + 1, 5).setValue(x[1]); return; }
    faltan.push(x[0]);
  });
  return { ok: !faltan.length, portada: true, valores: k.valores, faltan: faltan };
}


// ── SOLICITUDES ────────────────────────────────────────────────────────────
// Valida y normaliza los datos de una intervención. completo = alta (todo obligatorio); si no, solo lo que cambia.
function revisarDatos_(x, completo, tipo) {
  var cat = catalogos_(), o = {}, e = [];
  var hay = function (k) { return completo || x[k] !== undefined; };
  if (completo) {
    o['Tipo'] = txt_(x['Tipo']); tipo = o['Tipo']; if (!cat.tipos[tipo]) e.push('Tipo no válido');
    o['Unidad reportante'] = txt_(x['Unidad reportante']); if (!cat.unidades[o['Unidad reportante']]) e.push('Unidad reportante no válida');
    o['Nombre de la intervención'] = txt_(x['Nombre de la intervención']).replace(/\s+/g, ' ').toUpperCase();
    if (o['Nombre de la intervención'].length < 10) e.push('Nombre de la intervención: mínimo 10 caracteres');
    o['Cartera Priorizada'] = si_(x['Cartera Priorizada']) ? 'SI' : 'NO';
  }
  if (hay('Detalle de Intervención')) o['Detalle de Intervención'] = txt_(x['Detalle de Intervención']).replace(/\s+/g, ' ');
  if (hay('Área de influencia')) {
    var a = txt_(x['Área de influencia']).split(',').map(txt_).filter(Boolean), nac = a.some(function (v) { return clave_(v) === 'NACIONAL'; });
    if (!a.length) e.push('Área de influencia obligatoria');
    if (nac && a.length > 1) e.push('Área de influencia: «NACIONAL» va sola');
    var l = nac ? ['NACIONAL'] : a.map(function (v) { var d = delCatalogo_('Departamento', v); if (!d) e.push('Departamento no válido: ' + v); return d; });
    o['Área de influencia'] = l.filter(function (v, i) { return l.indexOf(v) === i; }).join(', ');
  }
  if (hay('Tipo de Código') || hay('Código')) {
    var tc = txt_(x['Tipo de Código']), cods = txt_(x['Código']).split(/[,;\s]+/).filter(Boolean), t = cat.tipos[tipo];
    if (t && t.codigos.indexOf(tc) < 0) e.push('El tipo de código «' + tc + '» no corresponde a ' + tipo);
    if (tc === 'CUI' || tc === 'IDEA') {
      if (!cods.length) e.push('Escribe el código ' + tc);
      cods.forEach(function (c, i) {
        if (!(tc === 'CUI' ? /^\d{7}$/ : /^\d{5,7}$/).test(c)) e.push(tc + ' no válido: ' + c);
        if (cods.indexOf(c) !== i) e.push(tc + ' repetido: ' + c);
      });
    } else cods = [];
    o['Tipo de Código'] = tc; o['Código'] = cods.join(', ');
  }
  if (completo) {   // solo información fija; lo que cambia cada mes se reporta en el corte
    var td = cat.tipos[tipo], lis = function (k, l, opcional) { o[k] = deLista_(l, x[k]); if (!o[k] && (!opcional || txt_(x[k]))) e.push('Elige: ' + k); };
    lis('Tipo de Infraestructura', INFRAESTRUCTURAS, !(td && td.datos));
    if (td && td.datos) {
      lis('Tipo de Órgano ejecutor', EJECUTORES);
      o['Crédito suplementario'] = deLista_(['SI', 'NO'], x['Crédito suplementario']); if (!o['Crédito suplementario']) e.push('Indica si tiene crédito suplementario');
      o['Monto del crédito S/'] = o['Crédito suplementario'] === 'SI' ? monto_(x['Monto del crédito S/']) : '';
      if (o['Crédito suplementario'] === 'SI' && !(Number(o['Monto del crédito S/']) > 0)) e.push('Monto del crédito obligatorio');
    }
  }
  if ((cat.tipos[tipo] || {}).datos ? hay('Modalidad de ejecución') : txt_(x['Modalidad de ejecución'])) {   // dato fijo: solo proyectos y servicios
    o['Modalidad de ejecución'] = (cat.tipos[tipo] || {}).datos ? deLista_(MODALIDADES, x['Modalidad de ejecución']) : '';
    if ((cat.tipos[tipo] || {}).datos && !o['Modalidad de ejecución']) e.push('Elige: Modalidad de ejecución');
  }
  if (hay('Relevancia sectorial')) { o['Relevancia sectorial'] = txt_(x['Relevancia sectorial']); if (o['Relevancia sectorial'].length < 20) e.push('Relevancia sectorial: mínimo 20 caracteres'); }
  if (hay('Incluida en')) o['Incluida en'] = txt_(x['Incluida en']).split(';').map(txt_).filter(Boolean).map(function (v) {
    var d = delCatalogo_('Incluida en', v); if (!d) e.push('«Incluida en» no válido: ' + v); return d; }).filter(Boolean).join('; ');
  return { datos: o, error: e.join('; ') };
}
function deLista_(l, v) { var k = clave_(v); for (var i = 0; i < l.length; i++) if (k && clave_(l[i]) === k) return l[i]; return ''; }
// «1,234.50» → «1234.5»; vacío → «»; null si no es un número
function monto_(v) { var s = txt_(v).replace(/^S\/\.?\s*/i, '').replace(/,/g, ''); return s === '' ? '' : /^\d+(\.\d+)?$/.test(s) ? String(Number(s)) : null; }
// Alta de una intervención que ya está en el universo: su identificación sale de ahí; solo se piden los datos del módulo
function datosDesdeUniverso_(x) {
  var u = universo_()[clave_(x.codUniverso)];
  if (!u) return { error: 'El código ' + txt_(x.codUniverso) + ' no está en el universo de intervenciones.' };
  if (!u.vigente) return { error: u.cod + ' figura como no vigente en el universo de intervenciones.' };
  if (!catalogos_().unidades[u.unidad]) return { error: 'La unidad ' + u.unidad + ' no está en Cat_Unidades.' };
  var r = revisarDatos_({ 'Detalle de Intervención': txt_(x['Detalle de Intervención']), 'Relevancia sectorial': txt_(x['Relevancia sectorial']), 'Incluida en': txt_(x['Incluida en']) }, false, u.tipo), d = r.datos;
  Object.assign(d, { codUniverso: u.cod, 'Tipo': u.tipo, 'Unidad reportante': u.unidad, 'Nombre de la intervención': u.nombre, 'Área de influencia': u.area,
    'Tipo de Código': u.tipoCod, 'Código': u.codigo, 'Tipo de Infraestructura': u.infra, 'Modalidad de ejecución': u.modalidad, 'Cartera Priorizada': si_(x['Cartera Priorizada']) ? 'SI' : 'NO' });
  return r;
}
function revisarHitoNuevo_(x) {
  var n = txt_(x['Hito clave']).replace(/\s+/g, ' '), c = txt_(x['Categoría del hito']), k = c ? delCatalogo_('Categoría del hito', c) : null;
  return { datos: { 'Hito clave': n, 'Categoría del hito': k || '' }, error: n.length < 5 ? 'Escribe el hito (mínimo 5 caracteres)' : !k ? 'Elige la categoría del hito' : '' };
}
function mismaCosa_(a, b) { return clave_(a).replace(/[.\s]+$/, '') === clave_(b).replace(/[.\s]+$/, ''); }

// Revisa una solicitud contra el estado actual de la base. Devuelve { datos, error }.
// pend = otras solicitudes pendientes de la misma intervención.
function revisarSolicitud_(tipo, codhito, datos, i, m, pend) {
  var vig = i ? m.vig[i.cod] || [] : [], h = vig.filter(function (x) { return x['CODHITOS'] === codhito; })[0], r, f = i && i.fila;
  datos = datos || {};
  var otras = pend.filter(function (s) { return s['Tipo'] === tipo && s['CODHITOS'] === (codhito || ''); });
  if (tipo === S_ALTA) {
    r = datos.codUniverso ? datosDesdeUniverso_(datos) : revisarDatos_(datos, true); if (r.error) return r;
    var ya = datos.codUniverso && m.info[r.datos.codUniverso];
    if (ya && ya.ciclo) return { error: ya.cod + ' ya está en la ' + MODULO_DE_CICLO[ya.ciclo] + '.' };
    if (pend.some(function (s) { var d = json_(s['Datos'], {}); return s['Tipo'] === S_ALTA && (datos.codUniverso ? d.codUniverso === r.datos.codUniverso : mismaCosa_(d['Nombre de la intervención'], r.datos['Nombre de la intervención'])); }))
      return { error: 'Ya hay una solicitud pendiente para agregar esta intervención.' };
    var hs = (datos.hitos || []).map(revisarHitoNuevo_), mal = hs.filter(function (x) { return x.error; })[0];
    if (!hs.length) return { error: 'Agrega al menos un hito.' };
    if (mal) return { error: mal.error };
    r.datos.hitos = hs.map(function (x) { return x.datos; });
    return r;
  }
  if (pend.some(function (s) { return [S_RCART, S_RHR].indexOf(s['Tipo']) >= 0; })) return { error: 'Hay un retiro pendiente de resolver para esta intervención.' };
  if (tipo === S_RCART || tipo === S_RHR) {
    if (tipo === S_RCART && i.ciclo !== 'Quincenal') return { error: 'La intervención no está en la Cartera Priorizada.' };
    if (tipo === S_RHR) return { datos: { destino: 'Fuera' }, error: i.ciclo !== 'Mensual' ? 'Usa «Retirar de la Cartera Priorizada».' : '' };
    return { datos: { destino: datos.destino }, error: ['Mensual', 'Fuera'].indexOf(datos.destino) < 0 ? 'Indica si sigue en la Hoja de Ruta mensual o sale del todo.' : '' };
  }
  if (tipo === S_PCART) {
    if (i.ciclo !== 'Mensual') return { error: 'La intervención ya está en la Cartera Priorizada.' };
    if (otras.length) return { error: 'Ya hay una solicitud pendiente para pasarla a la Cartera Priorizada.' };
    return revisarDatos_({ 'Relevancia sectorial': datos['Relevancia sectorial'] === undefined ? f['Relevancia sectorial'] : datos['Relevancia sectorial'],
      'Incluida en': datos['Incluida en'] === undefined ? f['Incluida en'] : datos['Incluida en'] }, false, f['Tipo']);
  }
  if (tipo === S_CORR) {
    if (otras.length) return { error: 'Ya hay una corrección de datos pendiente para esta intervención.' };
    var c = {}; CAMPOS_CORRECCION.forEach(function (k) { if (datos[k] !== undefined && txt_(datos[k]) !== f[k]) c[k] = datos[k]; });
    if (!Object.keys(c).length) return { error: 'No hay cambios en los datos.' };
    if (c['Código'] !== undefined || c['Tipo de Código'] !== undefined) ['Tipo de Código', 'Código'].forEach(function (k) { if (c[k] === undefined) c[k] = f[k]; });
    return revisarDatos_(c, false, f['Tipo']);
  }
  if (tipo === S_HALTA) {
    r = revisarHitoNuevo_(datos); if (r.error) return r;
    if (vig.some(function (x) { return mismaCosa_(x['Hito clave'], r.datos['Hito clave']); }) ||
        otras.some(function (s) { return mismaCosa_(json_(s['Datos'], {})['Hito clave'], r.datos['Hito clave']); })) return { error: 'Ese hito ya existe o ya fue solicitado: «' + r.datos['Hito clave'] + '».' };
    return r;
  }
  if (tipo === S_HCORR || tipo === S_HBAJA) {
    if (!h) return { error: 'El hito ' + codhito + ' no está vigente en esta intervención.' };
    if (pend.some(function (s) { return s['CODHITOS'] === codhito; })) return { error: 'Ya hay una solicitud pendiente para el hito «' + h['Hito clave'] + '».' };
    if (tipo === S_HCORR) {
      r = revisarHitoNuevo_({ 'Hito clave': datos['Hito clave'] === undefined ? h['Hito clave'] : datos['Hito clave'],
                              'Categoría del hito': datos['Categoría del hito'] === undefined ? h['Categoría del hito'] : datos['Categoría del hito'] });
      if (!r.error && r.datos['Hito clave'] === h['Hito clave'] && r.datos['Categoría del hito'] === h['Categoría del hito']) return { error: 'No hay cambios en el hito.' };
      return r;
    }
    var cuenta = function (t) { return pend.filter(function (s) { return s['Tipo'] === t; }).length; };
    return { datos: {}, error: vig.length + cuenta(S_HALTA) - cuenta(S_HBAJA) <= 1 ? 'La intervención debe conservar al menos un hito: agrega primero el que lo reemplaza.' : '' };
  }
  return { error: 'Tipo de solicitud no válido: ' + tipo };
}
function pendientesDe_(sols, cod) { return sols.filter(function (s) { return s['Estado'] === 'Pendiente' && s['COD INTERNO'] === cod; }); }
function siguienteId_(sols) {
  var a = Utilities.formatDate(new Date(), TZ, 'yyyy'), max = 0;
  sols.forEach(function (s) { var x = s['ID solicitud'].match(/^SHR-(\d{4})-(\d+)$/); if (x && x[1] === a) max = Math.max(max, +x[2]); });
  return function () { return 'SHR-' + a + '-' + ('000' + (++max)).slice(-4); };
}

// d = { cod, motivo, items: [{ tipo, codhito?, datos? }] } · en un alta: cod vacío y un solo ítem.
// Se registran todas o ninguna.
function accSolicitar_(u, d) {
  var items = d.items || [], cod = txt_(d.cod), m = mesa_(), sols = leer_(H.SOL), id = siguienteId_(sols), nuevas = [];
  if (!items.length) return no_('No hay cambios por solicitar.');
  if (txt_(d.motivo).length < 5) return no_('Escribe el motivo de la solicitud.');
  var i = m.info[cod], alta = items[0].tipo === S_ALTA, err;
  if (alta) {
    if (items.length > 1) return no_('Un alta se solicita por separado.');
    var x = items[0].datos || {}, uv = x.codUniverso && universo_()[clave_(x.codUniverso)], un = uv ? uv.unidad : txt_(x['Unidad reportante']), cu = catalogos_().unidades[un] || {};
    i = { cod: '', ciclo: si_(x['Cartera Priorizada']) ? 'Quincenal' : 'Mensual', unidad: un, organo: cu.organo || '', resp: '', alta: true };
  }
  if ((err = permiso_(u, 'SOLICITAR', i, cod))) return no_(err, { sinPermiso: true });
  if (items.length > 1 && items.some(function (t) { return t.tipo === S_RCART || t.tipo === S_RHR; })) return no_('El retiro se solicita por separado.');
  if (items.length > 1 && items.some(function (t) { return t.tipo === S_PCART; })) return no_('El paso a la Cartera Priorizada se solicita por separado.');
  var ciclo = items[0].tipo === S_PCART ? 'Quincenal' : i.ciclo;   // la solicitud se atiende en el ciclo al que entra
  var corte = m.cortes[ciclo].abierto, malos = [], pend = alta ? sols.filter(function (s) { return s['Estado'] === 'Pendiente' && s['Tipo'] === S_ALTA; }) : pendientesDe_(sols, cod);
  // Primero lo que agrega, para poder reemplazar un hito en el mismo envío
  items.slice().sort(function (a, b) { return (a.tipo === S_HBAJA) - (b.tipo === S_HBAJA); }).forEach(function (t) {
    var r = revisarSolicitud_(t.tipo, txt_(t.codhito), t.datos, alta ? null : i, m, pend);
    if (r.error) { malos.push(r.error); return; }
    var s = { 'ID solicitud': id(), 'Tipo': t.tipo, 'Corte': etiquetaCorte_(ciclo, corte && corte['Corte']), 'COD INTERNO': cod, 'Unidad reportante': i.unidad,
      'Datos': JSON.stringify(r.datos), 'Motivo': txt_(d.motivo), 'Estado': 'Pendiente', 'Solicitado por': u.usuario, 'Fecha de solicitud': ahora_(),
      'Resuelto por': '', 'Fecha de resolución': '', 'COD asignado': '', 'Sustento OGAME': '', 'CODHITOS': txt_(t.codhito), 'Corte en que se publica': '' };
    nuevas.push(s); pend.push(s);
  });
  if (malos.length) return no_(malos.join(' | '));
  agregar_(H.SOL, nuevas);
  anotar_(u, 'Solicitud enviada', nuevas.map(function (s) { return s['ID solicitud'] + ' ' + s['Tipo']; }).join(', ') + ' · ' + (cod || 'nueva intervención'));
  return { ok: true, ids: nuevas.map(function (s) { return s['ID solicitud']; }), mensaje: nuevas.length === 1 ? 'Solicitud enviada a OGAME.' : nuevas.length + ' solicitudes enviadas a OGAME.' };
}

// d.items = [{ id, decision: 'aprobar' | 'rechazar', datos?, codAsignado?, sustento? }]
//   datos = versión corregida por OGAME (exige sustento) · codAsignado: obligatorio en un alta
function accResolver_(u, d) {
  var items = d.items || []; if (!items.length) return no_('No hay solicitudes por resolver.');
  var m = mesa_(), sols = leer_(H.SOL), universo = leer_(H.UNIVERSO), hitos = leer_(H.HITOS), res = [], hay = {}, t = ahora_();
  items.forEach(function (it) {
    var s = sols.filter(function (x) { return x['ID solicitud'] === it.id; })[0];
    var err = resolverUna_(u, it, s, m, sols, universo, hitos, hay, t);
    if (err) { res.push({ id: it.id, ok: false, mensaje: err }); return; }
    s['Estado'] = it.decision === 'aprobar' ? 'Aprobada' : 'Rechazada'; s['Resuelto por'] = u.usuario; s['Fecha de resolución'] = t; s['Sustento OGAME'] = txt_(it.sustento);
    res.push({ id: it.id, ok: true, estado: s['Estado'], cod: s['COD INTERNO'], codhito: s['CODHITOS'] });
    hay.sol = true;
  });
  // Primero el universo de intervenciones en uso: si no se graba ahí, no se aprueba nada
  if (hay.fijos) corregirUniverso_(hay.fijos);
  if (hay.nuevas) agregarAlUniverso_(hay.nuevas);
  if (hay.uni) escribir_(H.UNIVERSO, universo);
  if (hay.hit) escribir_(H.HITOS, hitos);
  if (hay.rep) guardarMesa_(m);
  if (hay.sol) { escribir_(H.SOL, sols); anotar_(u, 'Solicitudes resueltas', res.filter(function (r) { return r.ok; }).map(function (r) { return r.id + ' ' + r.estado; }).join(', ')); }
  var mal = res.filter(function (r) { return !r.ok; });
  return { ok: !mal.length, resultados: res, mensaje: mal.length ? mal.map(function (r) { return r.id + ': ' + r.mensaje; }).join(' | ') : 'Listo.' };
}
// Aplica una resolución en memoria. Devuelve el error, sin haber cambiado nada, o ''.
function resolverUna_(u, it, s, m, sols, universo, hitos, hay, t) {
  if (!s) return 'Solicitud no encontrada.';
  if (s['Estado'] !== 'Pendiente') return 'La solicitud ya fue resuelta.';
  var alta = s['Tipo'] === S_ALTA, cod = s['COD INTERNO'], i = m.info[cod], prop = json_(s['Datos'], {}), err;
  if (alta) i = { cod: '', ciclo: si_(prop['Cartera Priorizada']) ? 'Quincenal' : 'Mensual', unidad: s['Unidad reportante'],
                  organo: (catalogos_().unidades[s['Unidad reportante']] || {}).organo || '', resp: '', alta: true };
  if ((err = permiso_(u, 'VALIDAR N2', i, cod))) return err;
  if (it.decision === 'rechazar') return txt_(it.sustento).length < 5 ? 'Escribe el motivo del rechazo.' : '';
  if (it.decision !== 'aprobar') return 'Decisión no válida.';
  // Las demás pendientes no impiden aprobar esta (ya se revisaron al solicitarlas): se revisa contra la base actual
  var r = revisarSolicitud_(s['Tipo'], s['CODHITOS'], it.datos || prop, alta ? null : i, m, []);
  if (r.error) return r.error;
  var corregida = it.datos && JSON.stringify(r.datos) !== JSON.stringify(prop);
  if (corregida && txt_(it.sustento).length < 5) return 'Escribe el sustento de la corrección.';
  var f = i.fila, firma = { 'Última modificación': t, 'Modificado por': u.usuario };

  if (alta) {
    var nuevo = r.datos.codUniverso || txt_(it.codAsignado).toUpperCase().replace(/\s+/g, '') || siguienteCodigo_(s['Unidad reportante'], m.info);
    if (!/^[A-Z]+-\d+(-\d+)*$/.test(nuevo)) return 'COD INTERNO no válido: ' + nuevo;
    var fila = m.info[nuevo] && m.info[nuevo].fila;   // estuvo en la Hoja de Ruta y se retiró: vuelve con su misma fila
    if (fila && !r.datos.codUniverso) return 'El COD INTERNO ' + nuevo + ' ya existe en la base.';
    if (!r.datos.codUniverso && universo_()[clave_(nuevo)]) return 'El COD INTERNO ' + nuevo + ' ya existe en el universo de intervenciones.';
    if (!fila) { fila = { 'COD INTERNO': nuevo, 'Fecha de alta': t, 'Registrado por': s['Solicitado por'] + ' / ' + u.usuario }; universo.push(fila); }
    else Object.assign(fila, firma);
    Object.keys(r.datos).forEach(function (k) { if (ENC[H.UNIVERSO].indexOf(k) >= 0) fila[k] = r.datos[k]; });
    Object.assign(fila, { 'Vigente': 'SI', 'Hoja de Ruta': 'SI' });
    if (!r.datos.codUniverso) (hay.nuevas = hay.nuevas || []).push({ fila: fila, organo: i.organo, modalidad: fila['Modalidad de ejecución'] || '' });
    m.info[nuevo] = { cod: nuevo, fila: fila, ciclo: cicloDe_(fila), unidad: fila['Unidad reportante'], organo: i.organo, resp: '' };
    m.vig[nuevo] = m.vig[nuevo] || [];
    r.datos.hitos.forEach(function (h) {
      if (!m.vig[nuevo].some(function (v) { return mismaCosa_(v['Hito clave'], h['Hito clave']); })) nuevoHito_(h, nuevo, s, u, m, hitos, t);
    });
    s['COD INTERNO'] = nuevo; s['COD asignado'] = nuevo; hay.uni = hay.hit = true;
  } else if (s['Tipo'] === S_CORR) {
    if (EN_UNIVERSO.some(function (k) { return r.datos[k] !== undefined; })) (hay.fijos = hay.fijos || []).push({ cod: cod, antes: Object.assign({}, f), datos: r.datos });
    Object.assign(f, r.datos, firma); hay.uni = true;
  } else if ([S_RCART, S_RHR, S_PCART].indexOf(s['Tipo']) >= 0) {
    if (s['Tipo'] === S_PCART) Object.assign(f, r.datos, { 'Cartera Priorizada': 'SI' });
    else if (r.datos.destino === 'Mensual') f['Cartera Priorizada'] = 'NO';
    else { f['Hoja de Ruta'] = 'NO'; f['Cartera Priorizada'] = ''; }
    Object.assign(f, firma); hay.uni = true;
    i.ciclo = cicloDe_(f);
    // Lo demás que estaba pendiente: si sale del todo, se cierra; si pasa a mensual, sigue en ese ciclo
    pendientesDe_(sols, cod).forEach(function (x) {
      if (x === s) return;
      if (i.ciclo) x['Corte'] = etiquetaCorte_(i.ciclo, m.cortes[i.ciclo].abierto && m.cortes[i.ciclo].abierto['Corte']);
      else Object.assign(x, { 'Estado': 'Rechazada', 'Resuelto por': u.usuario, 'Fecha de resolución': t, 'Sustento OGAME': 'La intervención se retiró de la Hoja de Ruta (' + s['ID solicitud'] + ').' });
    });
    if (m.rep[cod]) { m.reps = m.reps.filter(function (x) { return x['COD INTERNO'] !== cod; }); delete m.rep[cod]; delete m.hrep[cod]; hay.rep = true; }
  } else if (s['Tipo'] === S_HALTA) {
    var h = nuevoHito_(r.datos, cod, s, u, m, hitos, t); hay.hit = true;
    s['CODHITOS'] = h['CODHITOS'];
    devolverPorHito_(m, cod, 'Hito nuevo por completar: «' + h['Hito clave'] + '».', hay);
  } else {
    var x = hitos.filter(function (y) { return y['CODHITOS'] === s['CODHITOS']; })[0];
    if (s['Tipo'] === S_HCORR) {
      var era = x['Hito clave'];
      Object.assign(x, r.datos, firma);
      devolverPorHito_(m, cod, 'Hito modificado, revisa su fecha y estado: «' + x['Hito clave'] + '»' + (era !== x['Hito clave'] ? ' (antes «' + era + '»)' : ' (cambió su categoría)') + '.', hay);
    }
    else {
      Object.assign(x, { 'Vigente': 'NO' }, firma);
      m.vig[cod] = m.vig[cod].filter(function (y) { return y !== x; });
      if (m.hrep[cod] && m.hrep[cod][s['CODHITOS']]) { delete m.hrep[cod][s['CODHITOS']]; hay.rep = true; }
    }
    hay.hit = true;
  }
  if (corregida) s['Datos'] = JSON.stringify(r.datos);
  return '';
}
// Un hito nuevo o modificado cambia lo que ya se reportó: el registro vuelve a la unidad y repite la validación.
// Conserva lo reportado. Si la unidad aún no registra, no hay nada que devolver: lo reporta con los demás.
function devolverPorHito_(m, cod, aviso, hay) {
  var rep = m.rep[cod]; if (!rep) return;
  Object.assign(rep, { 'Estado': E_OBS, 'Observación': (rep['Estado'] === E_OBS && rep['Observación'] ? rep['Observación'] + ' ' : '') + aviso,
    'Validado por el órgano': '', 'Fecha de validación del órgano': '', 'Validado por OGAME': '', 'Fecha de validación OGAME': '' });
  hay.rep = true;
}
function nuevoHito_(h, cod, s, u, m, hitos, t) {
  // Correlativo sobre todos los usados alguna vez (también los que ya no están vigentes), para no repetir un código
  var max = 0, re = new RegExp('^' + cod + '-(\\d+)$');
  if (!MEMO.usados) {   // del histórico basta la columna de códigos
    var hh = hoja_(H.HISTH), ult = hh.getLastRow(), cc = ENC[H.HISTH].indexOf('CODHITOS') + 1;
    MEMO.usados = ult < 2 ? [] : hh.getRange(2, cc, ult - 1, 1).getValues().map(function (v) { return txt_(v[0]); });
  }
  MEMO.usados.concat(hitos.concat(leer_(H.ACTUALH)).map(function (x) { return x['CODHITOS']; })).forEach(function (c) { var y = c.match(re); if (y) max = Math.max(max, +y[1]); });
  var f = { 'CODHITOS': cod + '-' + (max + 1), 'COD INTERNO': cod, 'Hito clave': h['Hito clave'], 'Categoría del hito': h['Categoría del hito'], 'Vigente': 'SI',
            'Fecha de alta': t, 'Registrado por': s['Solicitado por'] + ' / ' + u.usuario };
  // Se ubica después del último hito de la misma intervención
  var p = -1; hitos.forEach(function (x, k) { if (x['COD INTERNO'] === cod) p = k; });
  if (p < 0) hitos.push(f); else hitos.splice(p + 1, 0, f);
  (m.vig[cod] = m.vig[cod] || []).push(f);
  return f;
}


// ── ASIGNACIÓN DE RESPONSABLES OGAME ───────────────────────────────────────
// d = { ciclo, cambios: [{ cod, responsable }] } · responsable vacío = sin asignar
function accAsignar_(u, d) {
  var ciclo = txt_(d.ciclo), err = permisoCiclo_(u, ciclo, 'ASIGNAR'); if (err) return no_(err);
  var info = info_(), val = validadoresHub_()[ciclo], filas = leer_(H.ASIG), res = [], n = 0, t = ahora_();
  (d.cambios || []).forEach(function (c) {
    var cod = txt_(c.cod), i = info[cod], k = clave_(c.responsable), nuevo = k ? val[k] : '';
    if (!i || i.ciclo !== ciclo) { res.push({ cod: cod, ok: false, mensaje: 'No pertenece al ciclo ' + ciclo.toLowerCase() + '.' }); return; }
    if (k && !nuevo) { res.push({ cod: cod, ok: false, mensaje: c.responsable + ' no es un validador asignable del ciclo.' }); return; }
    res.push({ cod: cod, ok: true, responsable: nuevo });
    if (clave_(i.resp) === k) return;
    filas.forEach(function (f) { if (f['Ámbito'] === AMBITO && f['Clave'] === cod && !f['Hasta']) f['Hasta'] = t; });
    if (nuevo) filas.push({ 'Ámbito': AMBITO, 'Clave': cod, 'Especialista': nuevo, 'Desde': t, 'Hasta': '', 'Asignado por': u.usuario });
    i.resp = nuevo; n++;
  });
  if (n) { escribir_(H.ASIG, filas); anotar_(u, 'Asignación', ciclo + ' · ' + n + ' intervenciones'); }
  var mal = res.filter(function (r) { return !r.ok; });
  return { ok: !mal.length, resultados: res, cambiados: n, mensaje: mal.length ? mal.map(function (r) { return r.cod + ': ' + r.mensaje; }).join(' | ') : 'Listo.' };
}


// ── ALERTAS: registro de los correos preparados (el Hub no los envía) ──────
var CARTERAS_ALERTA = { '': 'Todas', pri: 'Cartera Priorizada', nopri: 'Mensuales' };
function permisoAlertas_(u) { return CICLOS.some(function (c) { return tieneHub_(u, c, 'GESTIONAR CORTE'); }) ? '' : 'Tu usuario no tiene la función «Gestionar corte».'; }
function accLeerCorreos_(u) {
  var err = permisoAlertas_(u); if (err) return no_(err, { sinPermiso: true });
  var r = {}; leer_(H.CORREOS).forEach(function (f) { r[f['Órgano / entidad']] = { fecha: f['Fecha y hora'], usuario: f['Preparado por'], cartera: f['Cartera'] }; });
  return { ok: true, correos: r };
}
function accRegistrarCorreo_(u, d) {
  var err = permisoAlertas_(u); if (err) return no_(err, { sinPermiso: true });
  var dest = txt_(d.destino), info = info_(), cartera = CARTERAS_ALERTA[txt_(d.cartera)];
  if (!dest || !Object.keys(info).some(function (c) { return (sinOrgano_(info[c].organo) ? info[c].unidad : info[c].organo) === dest; })) return no_('Órgano o entidad no reconocida.');
  if (!cartera) return no_('Cartera no reconocida.');
  var num = function (v) { return Math.max(0, Math.floor(Number(v) || 0)); }, t = ahora_();
  agregar_(H.CORREOS, [{ 'Fecha y hora': t, 'Órgano / entidad': dest, 'Hitos vencidos': num(d.vencidos), 'Vencen este mes': num(d.mes), 'Vencen el próximo mes': num(d.proximo), 'Preparado por': u.usuario, 'Cartera': cartera }]);
  return { ok: true, destino: dest, fecha: t, usuario: u.usuario, cartera: cartera };
}


// ── UNIVERSO DE INTERVENCIONES ─────────────────────────────────────────────
// Listas de la información fija de una intervención
var INFRAESTRUCTURAS = ['AEROPUERTOS', 'COMUNICACIONES', 'FERROVIARIA', 'FLUVIAL', 'PUENTES', 'VIAL'];
var EJECUTORES = ['NACIONAL', 'REGIONAL', 'PROVINCIAL', 'DISTRITAL'];
var MODALIDADES = ['OBRA PÚBLICA', 'APP', 'APP PA', 'ACUERDO GOBIERNO A GOBIERNO (GTOG)', 'OBRAS POR IMPUESTOS', 'ADM. DIRECTA - POR CONTRATA',
  'CANON/TASA POR COBERTURA', 'INVERSIÓN PRIVADA', 'POR DEFINIR'];
var ABREVIATURAS = { 'OBRA PÚBLICA': 'OP', 'ACUERDO GOBIERNO A GOBIERNO (GTOG)': 'GtoG', 'OBRAS POR IMPUESTOS': 'OxI', 'ADM. DIRECTA - POR CONTRATA': 'ADM. DIRECTA - CONTRATA',
  'INVERSIÓN PRIVADA': 'CANON/TASA POR COBERTURA' };
// Columna «Proyecto / Servicio» del universo
var TIPOS_UNIVERSO = { PROYECTO: 'Proyecto', SERVICIO: 'Servicio', POLITICAS: 'Política', SUPERVISION: 'Supervisión', ACCION: 'Acción' };
var TIPO_EN_UNIVERSO = { 'Proyecto': 'PROYECTO', 'Servicio': 'SERVICIO', 'Política': 'POLÍTICAS', 'Supervisión': 'SUPERVISIÓN', 'Acción': 'ACCIÓN' };
function hojaUniverso_() {
  var h = SpreadsheetApp.openById(UNIVERSO_ID).getSheetByName(UNIVERSO_HOJA); if (!h) throw new Error('No existe la pestaña ' + UNIVERSO_HOJA + ' en la Hoja de Ruta actual.');
  return h;
}
// Encabezado (está en la fila 3, debajo del título) y filas
function leerHojaUniverso_(h) {
  var v = h.getDataRange().getDisplayValues();
  for (var i = 0; i < Math.min(v.length, 10); i++) if (txt_(v[i][0]) === 'COD INTERNO') return { enc: v[i].map(txt_), fila: i + 1, v: v };
  throw new Error('La pestaña ' + UNIVERSO_HOJA + ' no tiene la columna COD INTERNO.');
}
// Para corregir una fila basta el encabezado y la columna de códigos
function ubicarUniverso_(h) {
  var c = h.getRange(1, 1, 10, h.getLastColumn()).getDisplayValues();
  for (var i = 0; i < c.length; i++) if (txt_(c[i][0]) === 'COD INTERNO') return { enc: c[i].map(txt_), fila: i + 1, cods: h.getRange(1, 1, h.getLastRow(), 1).getDisplayValues() };
  throw new Error('La pestaña ' + UNIVERSO_HOJA + ' no tiene la columna COD INTERNO.');
}
// { CÓDIGO → { cod, vigente, unidad, nombre, tipo, tipoCod, codigo, area, infra, modalidad } }
function universo_() {
  if (MEMO.universo) return MEMO.universo;
  var x = leerHojaUniverso_(hojaUniverso_()), c = {}, r = {};
  x.enc.forEach(function (k, j) { if (k) c[k] = j; });
  ['Vigente', 'Entidad Reportante', 'Nombre de la intervención', 'Área de influencia', 'Tipo de Código', 'Código', 'Proyecto / Servicio', 'Tipo de Infraestructura'].forEach(function (k) {
    if (c[k] === undefined) throw new Error('La pestaña ' + UNIVERSO_HOJA + ' no tiene la columna «' + k + '».');
  });
  x.v.slice(x.fila).forEach(function (f) {
    var g = function (k) { return txt_(f[c[k]]).replace(/\s+/g, ' '); }, cod = g('COD INTERNO'); if (!cod) return;
    var tc = g('Tipo de Código'), num = g('Código').match(/\d{5,7}/g) || [];
    if (tc === 'CUI' && !num.length) tc = 'PENDIENTE';   // CUI «Por definir»
    r[clave_(cod)] = { cod: cod, vigente: clave_(g('Vigente')) !== 'NO', unidad: g('Entidad Reportante'), nombre: g('Nombre de la intervención'),
      tipo: TIPOS_UNIVERSO[clave_(g('Proyecto / Servicio'))] || 'Proyecto', tipoCod: tc || 'No aplica', codigo: tc === 'CUI' || tc === 'IDEA' ? num.join(', ') : '',
      area: g('Área de influencia').split(',').map(txt_).filter(Boolean).map(function (a) { return delCatalogo_('Departamento', a) || a.toUpperCase(); }).join(', '), infra: g('Tipo de Infraestructura'),
      modalidad: c['Modalidad de ejecución'] === undefined ? '' : deLista_(MODALIDADES, g('Modalidad de ejecución')) };
  });
  return (MEMO.universo = r);
}
// PVN-2026235 → el siguiente correlativo del año, sobre los códigos del universo y los de esta base
function siguienteCodigo_(unidad, info) {
  var pre = unidad + '-' + Utilities.formatDate(new Date(), TZ, 'yyyy'), max = 0, un = universo_();
  Object.keys(un).map(function (k) { return un[k].cod; }).concat(Object.keys(info)).forEach(function (c) {
    if (c.indexOf(pre) === 0 && /^\d+(-|$)/.test(c.slice(pre.length))) max = Math.max(max, parseInt(c.slice(pre.length), 10));
  });
  return pre + ('00' + (max + 1)).slice(-Math.max(3, String(max + 1).length));
}
// Para el buscador de «Agregar intervención»: el universo más lo que solo está en esta base
function accUniverso_(u) {
  if (!CICLOS.some(function (c) { return tieneHub_(u, c, 'SOLICITAR') || tieneHub_(u, c, 'VALIDAR N2'); })) return no_('Tu usuario no tiene la función «Solicitar».', { sinPermiso: true });
  var un = universo_(), info = info_(), sig = {}, l = [];
  Object.keys(un).forEach(function (k) {
    var x = un[k], i = info[x.cod], c = i ? i.ciclo : '';
    l.push([x.cod, x.unidad, x.nombre, x.tipo, x.tipoCod, x.codigo, x.area, x.infra, x.modalidad, x.vigente ? 'SI' : 'NO', c]);
  });
  Object.keys(info).forEach(function (c) {
    var i = info[c], f = i.fila; if (un[clave_(c)] || !i.ciclo) return;
    l.push([c, i.unidad, f['Nombre de la intervención'], f['Tipo'], f['Tipo de Código'], f['Código'], f['Área de influencia'], f['Tipo de Infraestructura'], f['Modalidad de ejecución'], 'SI', i.ciclo]);
  });
  Object.keys(catalogos_().unidades).forEach(function (s) { sig[s] = siguienteCodigo_(s, info); });
  return { ok: true, lista: { k: ['cod', 'unidad', 'nombre', 'tipo', 'tipoCod', 'codigo', 'area', 'infra', 'modalidad', 'vigente', 'ciclo'], f: l }, siguientes: sig,
           listas: { infraestructura: INFRAESTRUCTURAS, ejecutor: EJECUTORES, modalidades: MODALIDADES } };
}
// Corrección aprobada de un dato fijo: se cambia también en la fila que la intervención ya tiene en el universo en uso.
// Solo las celdas de lo solicitado. cambios = [{ cod, antes: fila previa de la base, datos }]
var EN_UNIVERSO = ['Área de influencia', 'Tipo de Código', 'Código', 'Modalidad de ejecución', 'Incluida en'];   // lo demás no está en esa pestaña
function corregirUniverso_(cambios) {
  var h = hojaUniverso_(), x = ubicarUniverso_(h), col = {}, antes = {}, final = {};   // final: lo que queda en cada celda si hay varias correcciones juntas
  x.enc.forEach(function (k, j) { if (k) col[k] = j + 1; });
  cambios.forEach(function (c) {
    var d = c.datos, o = {}, n = -1;
    for (var i = x.fila; i < x.cods.length && n < 0; i++) if (clave_(x.cods[i][0]) === clave_(c.cod)) n = i + 1;
    if (n < 0) return;   // no está en el universo en uso: el cambio queda solo en la base
    antes[n] = antes[n] || h.getRange(n, 1, 1, x.enc.length).getDisplayValues()[0];
    if (d['Área de influencia'] !== undefined) o['Área de influencia'] = d['Área de influencia'];
    if (d['Tipo de Código'] !== undefined || d['Código'] !== undefined) {
      var tc = d['Tipo de Código'] !== undefined ? d['Tipo de Código'] : c.antes['Tipo de Código'];
      o['Tipo de Código'] = tc;
      o['Código'] = (d['Código'] !== undefined ? d['Código'] : c.antes['Código']) || (tc === 'PENDIENTE' ? 'Por definir' : 'No aplica');
    }
    if (d['Modalidad de ejecución']) { o['Modalidad de ejecución'] = d['Modalidad de ejecución']; o['Abreviatura Modalidad'] = ABREVIATURAS[d['Modalidad de ejecución']] || d['Modalidad de ejecución']; }
    // Los discursos son dos columnas aparte: solo la que cambia con lo solicitado
    if (d['Incluida en'] !== undefined) [['Discurso 28 de julio', 'DISCURSO 28', ''], ['Discurso Premier', 'DISCURSO PREMIER', '-']].forEach(function (q) {
      var esta = clave_(d['Incluida en']).indexOf(q[1]) >= 0;
      if (esta !== clave_(c.antes['Incluida en']).indexOf(q[1]) >= 0) o[q[0]] = esta ? 'MENCIONADO' : q[2];
    });
    Object.keys(o).forEach(function (k) { if (col[k]) final[n + '|' + col[k]] = { f: n, c: col[k], v: o[k] }; });
  });
  var celdas = Object.keys(final).map(function (k) { return final[k]; }).filter(function (c) { return txt_(antes[c.f][c.c - 1]) !== c.v; });
  if (!celdas.length) return;
  // Una fila oculta por el filtro no se escribe: se quita, se graba y se vuelve a poner igual
  var filtro = celdas.some(function (c) { return h.isRowHiddenByFilter(c.f); }) ? h.getFilter() : null, rf = filtro && filtro.getRange(), crit = [];
  if (filtro) {
    for (var j = rf.getColumn(); j < rf.getColumn() + rf.getNumColumns(); j++) { var q = filtro.getColumnFilterCriteria(j); if (q) crit.push([j, q.copy().build()]); }
    filtro.remove();
  }
  try {
    celdas.forEach(function (c) { h.getRange(c.f, c.c).setValue(c.v.charAt(0) === '=' ? "'" + c.v : c.v); });
    SpreadsheetApp.flush();
  } finally {
    if (filtro) { var nuevo = rf.createFilter(); crit.forEach(function (c) { nuevo.setColumnFilterCriteria(c[0], c[1]); }); }
  }
  MEMO.universo = null;
  if (celdas.some(function (c) { return txt_(h.getRange(c.f, c.c).getValues()[0][0]) !== c.v; })) throw new Error('No se grabó el cambio en el universo de intervenciones: no se aprobó la solicitud.');
}
// Una línea por cada intervención nueva, de cualquier tipo, después de la última. nuevas = [{ fila, organo, modalidad }]
function agregarAlUniverso_(nuevas) {
  var h = hojaUniverso_(), x = ubicarUniverso_(h), ult = x.cods.length, an = x.enc.length, ya = {};
  x.cods.slice(x.fila).forEach(function (f) { ya[clave_(f[0])] = true; });
  var filas = nuevas.map(function (n) {
    var f = n.fila, cart = si_(f['Cartera Priorizada']), inc = clave_(f['Incluida en']), mod = n.modalidad;
    if (ya[clave_(f['COD INTERNO'])]) throw new Error('El COD INTERNO ' + f['COD INTERNO'] + ' ya existe en el universo de intervenciones.');
    var o = { 'COD INTERNO': f['COD INTERNO'], 'Vigente': 'SI', 'Viceministerio': n.organo || '-', 'Entidad Reportante': f['Unidad reportante'],
      'Discurso 28 de julio': inc.indexOf('DISCURSO 28') >= 0 ? 'MENCIONADO' : '', 'Discurso Premier': inc.indexOf('DISCURSO PREMIER') >= 0 ? 'MENCIONADO' : '-',
      'PRIORIZADOS': cart ? 'SI' : 'NO', 'Nueva Cartera Priorizada': cart ? 'SI' : '', 'Nombre de la intervención': f['Nombre de la intervención'],
      'Área de influencia': f['Área de influencia'], 'Tipo de Código': f['Tipo de Código'], 'Código': f['Código'] || (f['Tipo de Código'] === 'PENDIENTE' ? 'Por definir' : 'No aplica'),
      'Proyecto / Servicio': TIPO_EN_UNIVERSO[f['Tipo']] || f['Tipo'].toUpperCase(), 'Tipo de Infraestructura': f['Tipo de Infraestructura'], 'Modalidad de ejecución': mod,
      'Abreviatura Modalidad': ABREVIATURAS[mod] || mod, 'HOJA DE RUTA': 'SI' };   // en las demás filas es una fórmula sobre Maestro_interv
    return x.enc.map(function (k) { var v = o[k] || ''; return v.charAt(0) === '=' ? "'" + v : v; });
  });
  // El filtro se quita para grabar (una fila oculta no se escribe) y se vuelve a poner, sin criterios, hasta la última línea
  var filtro = h.getFilter(), rf = filtro && filtro.getRange(), col = rf && rf.getColumn(), nc = rf && rf.getNumColumns();
  if (filtro) filtro.remove();
  var falta = ult + filas.length - h.getMaxRows(); if (falta > 0) h.insertRowsAfter(h.getMaxRows(), falta);
  var d = h.getRange(ult + 1, 1, filas.length, an);
  h.getRange(ult, 1, 1, an).copyTo(d, { formatOnly: true });
  d.setNumberFormat('@'); d.setValues(filas);
  SpreadsheetApp.flush();
  var g = d.getDisplayValues(), mal = filas.some(function (f, i) { return txt_(g[i][0]) !== f[0]; });
  if (filtro) h.getRange(x.fila, col, ult + filas.length - x.fila + 1, nc).createFilter();
  if (mal) throw new Error('No se grabó la línea nueva en el universo de intervenciones: no se aprobó la solicitud.');
}


// ── DATOS PARA LA PÁGINA ───────────────────────────────────────────────────
// Todo usuario activo recibe lo publicado. El universo, los hitos, el reporte abierto y las solicitudes solo van a
// quien tiene funciones de edición: lo de su alcance y, si gestiona el corte o asigna, todo el ciclo.
function accDatos_(u, d) {
  var m = mesa_(), cat = catalogos_(), r = { ok: true }, val = validadoresHub_(), sols = leer_(H.SOL);
  var lista = function (c) { return Object.keys(val[c]).map(function (k) { return val[c][k]; }).sort(); };
  r.sesion = { usuario: u.usuario, nombre: u.nombre, unidad: u.unidad, rol: u.rol, alcance: u.alcance, sinAsig: u.sinAsig, fun: u.fun };
  r.cortes = m.cortes;
  if (!(d && d.parcial)) { r.actual = tabla_(H.ACTUAL, leer_(H.ACTUAL)); r.actualHitos = tabla_(H.ACTUALH, leer_(H.ACTUALH)); r.catalogos = cat; }
  var edita = {}, ve = {}, alcance = [];
  CICLOS.forEach(function (c) { edita[c] = (u.fun[c] || []).some(function (f) { return f !== 'CONSULTA'; }); ve[c] = tieneHub_(u, c, 'GESTIONAR CORTE') || tieneHub_(u, c, 'ASIGNAR'); });
  if (!edita.Mensual && !edita.Quincenal) return r;
  var visible = {};
  Object.keys(m.info).forEach(function (cod) {
    var i = m.info[cod]; if (!i.ciclo || !edita[i.ciclo]) return;
    var a = enAlcanceHub_(u, i);
    if (a) alcance.push(cod);
    if (a || ve[i.ciclo]) visible[cod] = true;
  });
  var mias = function (f) { return visible[f['COD INTERNO']]; };
  r.alcance = alcance;
  r.universo = tabla_(H.UNIVERSO, leer_(H.UNIVERSO).filter(mias));
  r.hitos = tabla_(H.HITOS, leer_(H.HITOS).filter(function (h) { return mias(h) && clave_(h['Vigente']) !== 'NO'; }));
  r.reportes = tabla_(H.REP, m.reps.filter(mias)); r.reportesHitos = tabla_(H.REPH, leer_(H.REPH).filter(mias));
  r.concluidas = Object.keys(visible).filter(function (c) { return !m.rep[c] && concluida_(m.vig[c], m.pub); });
  r.responsables = {}; Object.keys(visible).forEach(function (c) { if (m.info[c].resp) r.responsables[c] = m.info[c].resp; });
  r.validadores = { Mensual: lista('Mensual'), Quincenal: lista('Quincenal') };
  // Solicitudes que este usuario puede resolver
  r.resolubles = sols.filter(function (s) {
    if (s['Estado'] !== 'Pendiente') return false;
    var d = json_(s['Datos'], {}), un = s['Unidad reportante'];
    var i = s['Tipo'] === S_ALTA ? { ciclo: si_(d['Cartera Priorizada']) ? 'Quincenal' : 'Mensual', unidad: un, organo: (cat.unidades[un] || {}).organo || '', resp: '', alta: true } : m.info[s['COD INTERNO']];
    return !permiso_(u, 'VALIDAR N2', i, s['COD INTERNO']);
  }).map(function (s) { return s['ID solicitud']; });
  r.solicitudes = tabla_(H.SOL, sols.filter(function (s) {
    if (s['Solicitado por'] === u.usuario) return true;
    if (s['COD INTERNO'] && m.info[s['COD INTERNO']] && m.info[s['COD INTERNO']].ciclo) return mias(s);
    var c = s['Corte'].split(' · ')[0];   // altas y retiradas: por la unidad y el ciclo de la solicitud
    return !!edita[c] && (ve[c] || enAlcanceHub_(u, { cod: s['COD INTERNO'], ciclo: c, unidad: s['Unidad reportante'], organo: (cat.unidades[s['Unidad reportante']] || {}).organo || '', resp: '' }));
  }));
  return r;
}
// Las listas viajan como { k: encabezados, f: filas } para que el paquete pese menos
function tabla_(n, filas) { return { k: ENC[n], f: filas.map(function (o) { return ENC[n].map(function (c) { return o[c] === undefined ? '' : o[c]; }); }) }; }


// Monto, modalidad y beneficiarios de una intervención para su ayuda memoria, de «Carpeta Departamental» › Actual.
// d = { cod } → { fila: { ... } } · fila null si el código no está en la Carpeta
var COLS_FINANCIERA = ['Monto de la intervención S/', 'Fuente del monto', 'CUI compartido', 'Beneficiarios', 'Modalidad de ejecución'];
function accFinanciera_(u, d) {
  var h = SpreadsheetApp.openById(CARPETA_ID).getSheetByName('Actual'); if (!h) return no_('No existe la pestaña Actual en «Carpeta Departamental».');
  var v = h.getDataRange().getValues(), ini = -1, enc, cod = clave_(d.cod);
  for (var i = 0; i < v.length && ini < 0; i++) { enc = v[i].map(clave_); if (enc.indexOf('COD INTERNO') >= 0) ini = i; }
  if (ini < 0) return no_('La Carpeta Departamental no tiene la columna COD INTERNO.');
  var c = enc.indexOf('COD INTERNO');
  for (i = ini + 1; i < v.length; i++) {
    if (clave_(v[i][c]) !== cod) continue;
    var o = {}; COLS_FINANCIERA.forEach(function (k) { var j = enc.indexOf(clave_(k)); o[k] = j < 0 ? '' : txt_(v[i][j]); });
    return { ok: true, fila: o };
  }
  return { ok: true, fila: null };
}


// ── INGRESO ÚNICO DEL HUB Y PERMISOS (mismas reglas que HojaDeRuta_backend.gs) ──
var FUNCIONES_HUB = ['REGISTRAR', 'VALIDAR N1', 'VALIDAR N2', 'GESTIONAR CORTE', 'ASIGNAR', 'SOLICITAR'];
var ALIAS_HUB = { 'ABRIR CORTE': 'GESTIONAR CORTE', 'PUBLICAR': 'GESTIONAR CORTE', 'VER': 'CONSULTA' };
var CACHE_PILOTO = 'piloto_hr', CACHE_PILOTO_SEG = 60;
function propiedad_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
// Usuarios y Permisos, sin contraseñas. Un cambio rige como máximo al minuto; al entrar, de inmediato.
function leerPiloto_(fresco) {
  if (MEMO.piloto && !fresco) return MEMO.piloto;
  var cache = CacheService.getScriptCache(), g = fresco ? null : cache.get(CACHE_PILOTO);
  if (g) return (MEMO.piloto = JSON.parse(g));
  var id = propiedad_('ACCESOS_ID'); if (!id) throw new Error('Falta la propiedad ACCESOS_ID en este Apps Script.');
  var ss = SpreadsheetApp.openById(id);
  var tabla = function (n) {
    var h = ss.getSheetByName(n); if (!h) return [];
    var v = h.getDataRange().getDisplayValues(), enc = v[0].map(txt_);
    return v.slice(1).map(function (f) { var o = {}; enc.forEach(function (k, j) { if (k && k !== 'Contraseña') o[k] = txt_(f[j]); }); return o; });
  };
  MEMO.piloto = { usuarios: tabla('Usuarios').map(function (x) { return { 'Usuario': x['Usuario'], 'Nombre': x['Nombre'], 'Activo': x['Activo'], 'Rol': x['Rol'], 'Unidad / Órgano': unidadDeFila_(x) }; }), permisos: tabla('Permisos') };
  try { cache.put(CACHE_PILOTO, JSON.stringify(MEMO.piloto), CACHE_PILOTO_SEG); } catch (e) {}
  return MEMO.piloto;
}
function unidadDeFila_(o) { return o['Unidad / Órgano'] || o['Unidad'] || ''; }
function filaPermisos_(x) {
  return leerPiloto_().permisos.filter(function (p) { return clave_(unidadDeFila_(p)) === clave_(unidadDeFila_(x)) && clave_(p['Rol']) === clave_(x['Rol']); })[0];
}
function lista_(v) { return txt_(v).split(/\s*,\s*/).map(clave_).filter(Boolean); }
function permisosHub_(usuario) {
  var x = leerPiloto_().usuarios.filter(function (q) { return clave_(q['Usuario']) === clave_(usuario) && si_(q['Activo']); })[0];
  if (!x) return { ok: false, sesion: false, mensaje: 'Tu usuario no está activo.' };
  var p = filaPermisos_(x);
  if (!p) return { ok: false, sesion: false, mensaje: 'Tu usuario no tiene permisos asignados.' };
  var fun = {};
  CICLOS.forEach(function (c) {
    var l = lista_(p[MODULO_DE_CICLO[c]]).map(function (f) { return ALIAS_HUB[f] || f; });
    if (l.indexOf('ADMINISTRAR') >= 0) FUNCIONES_HUB.forEach(function (f) { if (l.indexOf(f) < 0) l.push(f); });
    fun[c] = l;
  });
  return { ok: true, usuario: x['Usuario'], nombre: x['Nombre'] || x['Usuario'], unidad: unidadDeFila_(x), rol: x['Rol'],
           alcance: lista_(p['Alcance de edición'] || p['Ve datos de']), sinAsig: si_(p['Edita sin asignación'] || p['Ve intervenciones sin asignación']), fun: fun };
}
function tieneHub_(u, ciclo, f) { return (u.fun[ciclo] || []).indexOf(f) >= 0; }
// Validadores asignables por ciclo: activos, con «Validar N2» explícito y alcance «Asignadas»
function validadoresHub_() {
  if (MEMO.val) return MEMO.val;
  var out = { Mensual: {}, Quincenal: {} };
  leerPiloto_().usuarios.forEach(function (x) {
    var p = si_(x['Activo']) && x['Usuario'] && filaPermisos_(x); if (!p) return;
    CICLOS.forEach(function (c) {
      if (lista_(p[MODULO_DE_CICLO[c]]).indexOf('VALIDAR N2') >= 0 && lista_(p['Alcance de edición']).indexOf('ASIGNADAS') >= 0) out[c][clave_(x['Usuario'])] = x['Usuario'];
    });
  });
  return (MEMO.val = out);
}
// i = { ciclo, unidad, organo, resp }
function enAlcanceHub_(u, i) {
  if (tieneHub_(u, i.ciclo, 'ADMINISTRAR')) return true;
  var uni = clave_(i.unidad), org = clave_(i.organo), mia = clave_(u.unidad), resp = clave_(i.resp), asig = validadoresHub_()[i.ciclo][resp] ? resp : '';
  return u.alcance.some(function (a) {
    if (a === 'TODAS') return true;
    if (a === 'PROPIA') return !!mia && (uni === mia || org === mia);
    if (a === 'ASIGNADAS') return asig ? asig === clave_(u.usuario) : u.sinAsig;
    return a !== 'NINGUNO' && (uni === a || org === a);
  });
}
function permiso_(u, f, i, cod) {
  if (!i || !i.ciclo) return 'La intervención ' + cod + ' no está en la Hoja de Ruta.';
  if (!tieneHub_(u, i.ciclo, f)) return 'Tu usuario no tiene la función «' + f.charAt(0) + f.slice(1).toLowerCase().replace(/ n(\d)/, ' N$1') + '» en ' + MODULO_DE_CICLO[i.ciclo] + '.';
  return enAlcanceHub_(u, i) ? '' : (i.alta ? 'La unidad ' + i.unidad : 'La intervención ' + cod) + ' está fuera de tu alcance de edición.';
}
function permisoCiclo_(u, ciclo, f) {
  if (CICLOS.indexOf(ciclo) < 0) return 'Ciclo no reconocido: ' + ciclo;
  return tieneHub_(u, ciclo, f) ? '' : 'Tu usuario no tiene la función «' + f.charAt(0) + f.slice(1).toLowerCase() + '» en ' + MODULO_DE_CICLO[ciclo] + '.';
}
// Pase firmado por el Apps Script «Acceso al Hub» (misma clave HUB_SECRETO)
function verificarPaseHub_(token) {
  var NO = { ok: false, mensaje: 'Inicia sesión en el Hub.' }, secreto = propiedad_('HUB_SECRETO');
  if (!secreto) return { ok: false, mensaje: 'Falta la propiedad HUB_SECRETO en este Apps Script.' };
  var p = String(token || '').split('.'); if (p.length !== 2) return NO;
  var a = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(p[0], secreto)).replace(/=+$/, ''), b = p[1], r = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  if (r !== 0) return NO;
  var pase; try { pase = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString()); } catch (x) { return NO; }
  if (!pase || !pase.u || !pase.exp) return NO;
  return Date.now() > pase.exp ? { ok: false, mensaje: 'Tu sesión venció, vuelve a ingresar.' } : { ok: true, usuario: String(pase.u) };
}


// ── MENÚ, PREPARACIÓN Y PRUEBAS ────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Hoja de Ruta')
    .addItem('Revisar la base', 'menuRevisar')
    .addItem('Actualizar indicadores', 'menuKpis')
    .addSeparator()
    .addItem('Guardar punto de prueba (copia en otro archivo)', 'menuGuardarPunto')
    .addItem('Volver al punto de prueba', 'menuVolverAlPunto')
    .addToUi();
}
function menuRevisar() { MEMO = {}; SpreadsheetApp.getUi().alert(revisarBase_()); }
function menuKpis() { MEMO = {}; var k = actualizarKpis_(); SpreadsheetApp.getUi().alert(k.valores.map(function (v) { return v[0] + ': ' + v[1]; }).join('\n')); }

// Pestañas y columnas que falten en el libro en uso. No borra ni mueve nada.
function crearPestanas_() {
  var ss = libro_();
  Object.keys(ENC).forEach(function (n) {
    var h = ss.getSheetByName(n) || ss.insertSheet(n), an = Math.max(1, h.getLastColumn());
    var enc = h.getRange(1, 1, 1, an).getValues()[0].map(txt_).filter(Boolean);
    if (!enc.length) { h.getRange(1, 1, 1, ENC[n].length).setValues([ENC[n]]); h.setFrozenRows(1); return; }
    // Columnas nuevas: se agregan al final, sin mover las demás
    var nuevas = ENC[n].filter(function (k) { return enc.indexOf(k) < 0; });
    if (!nuevas.length) return;
    var faltan = enc.length + nuevas.length - h.getMaxColumns(); if (faltan > 0) h.insertColumnsAfter(h.getMaxColumns(), faltan);
    h.getRange(1, enc.length + 1, 1, nuevas.length).setValues([nuevas]);
  });
}
// Ejecutar UNA vez al instalar y cada vez que el script traiga columnas nuevas: completa encabezados y pestañas que falten y revisa la base. No borra datos.
function prepararBase() {
  MEMO = {};
  crearPestanas_();
  var mod = completarModalidad_();
  var k = actualizarKpis_();
  var t = 'Modalidad completada en ' + mod.n + ' intervenciones; sin modalidad: ' + mod.faltan + '\n' + revisarBase_() + '\nIndicadores: ' + k.valores.map(function (v) { return v[0] + ' ' + v[1]; }).join(' · ');
  console.log(t);
  return t;
}
// Proyectos y servicios sin modalidad: se toma del universo vigente. Los que no están ahí quedan vacíos hasta que se solicite.
function completarModalidad_() {
  var filas = leer_(H.UNIVERSO), un = universo_(), tipos = catalogos_().tipos, n = 0, faltan = 0;
  filas.forEach(function (f) {
    if (!(tipos[f['Tipo']] || {}).datos || f['Modalidad de ejecución']) return;
    var m = (un[clave_(f['COD INTERNO'])] || {}).modalidad;
    if (m) { f['Modalidad de ejecución'] = m; n++; } else faltan++;
  });
  if (n) escribir_(H.UNIVERSO, filas);
  return { n: n, faltan: faltan };
}
function revisarBase_() {
  var info = info_(), cat = catalogos_(), hv = hitosVigentes_(), l = [], n = { Mensual: 0, Quincenal: 0 }, vistos = {}, nh = 0;
  leer_(H.UNIVERSO).forEach(function (f) {
    var c = f['COD INTERNO'];
    if (vistos[c]) l.push('COD INTERNO repetido: ' + c); vistos[c] = true;
    if (!cat.tipos[f['Tipo']]) l.push(c + ': tipo fuera de Cat_Tipos («' + f['Tipo'] + '»)');
    if (!cat.unidades[f['Unidad reportante']]) l.push(c + ': unidad fuera de Cat_Unidades («' + f['Unidad reportante'] + '»)');
    if (info[c].ciclo) { n[info[c].ciclo]++; if (!hv[c]) l.push(c + ': sin hitos vigentes'); }
  });
  var vh = {};
  leer_(H.HITOS).forEach(function (h) {
    if (vh[h['CODHITOS']]) l.push('CODHITOS repetido: ' + h['CODHITOS']); vh[h['CODHITOS']] = true;
    if (!info[h['COD INTERNO']]) l.push(h['CODHITOS'] + ': su intervención no está en el Universo'); else if (clave_(h['Vigente']) !== 'NO') nh++;
  });
  return 'Mensual: ' + n.Mensual + ' · Cartera Priorizada: ' + n.Quincenal + ' · Hitos vigentes: ' + nh + '\n' +
         (l.length ? l.length + ' observaciones:\n' + l.slice(0, 30).join('\n') : 'Sin observaciones.');
}
// Punto de prueba: copia completa del Sheet en otro archivo, para volver a empezar una prueba
function hojasDeTrabajo_() { return [H.UNIVERSO, H.HITOS, H.CORTES, H.REP, H.REPH, H.ACTUAL, H.ACTUALH, H.HIST, H.HISTH, H.SOL, H.ASIG, H.BIT, H.KPIS, H.CORREOS]; }
function menuGuardarPunto() {
  MEMO = {};
  var c = libro_().copy('Punto de prueba · Base de la Hoja de Ruta · ' + ahora_().replace(/[\/:]/g, '-'));
  PropertiesService.getScriptProperties().setProperty('PUNTO_PRUEBA', c.getId());
  SpreadsheetApp.getUi().alert('Punto guardado en: ' + c.getName());
}
function menuVolverAlPunto() {
  var ui = SpreadsheetApp.getUi(), id = propiedad_('PUNTO_PRUEBA');
  if (!id) { ui.alert('Aún no hay un punto de prueba guardado.'); return; }
  if (ui.alert('Se perderá todo lo registrado después del punto de prueba. ¿Continuar?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { ui.alert('Listo: ' + volverAlPunto_(id) + ' pestañas restauradas.'); } finally { lock.releaseLock(); }
}
function volverAlPunto_(id) {
  // Primero se lee todo de la copia; recién después se escribe
  MEMO = { ss: SpreadsheetApp.openById(id) };
  crearPestanas_();   // un punto anterior a una columna nueva también sirve
  var datos = {}; hojasDeTrabajo_().forEach(function (n) { datos[n] = leer_(n); });
  MEMO = {};
  hojasDeTrabajo_().forEach(function (n) { escribir_(n, datos[n]); });
  completarModalidad_();
  SpreadsheetApp.flush();
  return hojasDeTrabajo_().length;
}
