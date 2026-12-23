/**
 * ═══════════════════════════════════════════════════════════════════════════
 * HOJA DE RUTA MTC — OGAME
 * Backend Apps Script — flujo de validación con paso OGAME condicional
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * FLUJO DE DATOS (desde dic-2026, igual para mensuales y quincenales):
 *   Registrador registra → Histórico + Prev (Validado = No, Validado OGAME = No)
 *   Nivel 1 — Validador del órgano (VMT/VMC/SG/Despacho) valida → Prev cols F/G/H.
 *     Ya NO publica: deja el registro listo para OGAME.
 *   Nivel 2 — OGAME valida → Prev col I = Sí → copia Prev → Estado Actual (publica).
 *
 * SIN ÓRGANO (adscritos): si en Maestro_interv la columna "Órgano" es "-" o está
 *   vacía, no hay nivel 1: el registro pasa directo a OGAME.
 *
 * QUIÉN VALIDA EN OGAME: si "Responsable OGAME" es un usuario OGAME de Accesos, solo ese
 *   usuario; si dice "NO APLICA" o está vacío, cualquier especialista OGAME. Con el ingreso
 *   único del Hub (MODO_ACCESO = HUB, ver «INGRESO ÚNICO DEL HUB») lo decide el piloto: solo
 *   cuenta como asignada si el responsable tiene «Validar N2» y alcance «Asignadas»; quien
 *   tiene «Asignar» cambia el responsable desde la página (asignarResponsables_). El script exige que el órgano haya validado antes del visto
 *   bueno OGAME (salvo sin órgano).
 *
 * CORTES (desde dic-2026), uno por ciclo: Mensual (periodicidad MENSUAL u otra) y
 *   Quincenal (SEMANAL en el Maestro = Cartera Priorizada). Pestaña "Cortes".
 *   · OGAME abre el corte (fecha de apertura + plazo informativo). Solo cuentan los
 *     registros con fecha ≥ apertura; los anteriores no se validan (su texto queda como
 *     base para la unidad). No se borra ni modifica ningún registro.
 *   · Con un corte abierto, el visto bueno OGAME YA NO publica: deja Validado OGAME = Sí.
 *   · OGAME publica el corte solo si TODAS las intervenciones vigentes del ciclo tienen
 *     registro del corte validado por el órgano (o sin órgano) y por OGAME. Publicar copia
 *     todo a Estado Actual de una vez y CIERRA el corte: no se registra ni valida hasta
 *     que OGAME abra el siguiente.
 *   · Si un ciclo nunca tuvo corte, funciona como antes (el visto bueno OGAME publica).
 *   · Edición por etapa: la unidad edita mientras el registro del corte no esté validado
 *     por el siguiente nivel (órgano; OGAME en los adscritos sin órgano); el órgano edita,
 *     valida u observa mientras OGAME no haya dado su visto bueno; OGAME edita y valida
 *     desde que el órgano valida hasta que se publica el corte.
 *
 * FECHAS DE LOS HITOS (desde dic-2026): al registrar, validar (órgano, también en lote)
 *   o dar el visto bueno OGAME, la fecha de cada hito vigente debe ser coherente con su
 *   estado respecto del mes de la fecha de corte del registro (sin fecha de corte, del mes
 *   en curso; ver errorFechaHito y refMesCorte). Si no, se rechaza con mensaje.
 *
 * COLUMNAS Histórico de Intervenciones:
 *   A: Fecha de registro   B: COD INTERNO   C: Intervención Estratégica
 *   D: Estado situacional  E: Avance        F: Riesgos de continuidad
 *   G: Registrado por      H: Fecha y hora de registro
 *
 * COLUMNAS Prev - Interv:
 *   A: Fecha de registro (corte del registrador — no cambia cuando actúa el validador/OGAME)
 *   B: COD INTERNO         C: Intervención Estratégica
 *   D: Estado situacional  E: Avance
 *   F: Validado (Sí/No)    G: Estado de Validación (Pendiente/Observado/Validado)
 *   H: Observación         I: Validado OGAME (Sí/No)
 *   J: Fecha de corte (plazo del corte del registro; vacía en cortes de transición)
 *
 * COLUMNAS Estado Actual - Interv:
 *   A: Fecha de registro   B: COD INTERNO   C: Intervención Estratégica
 *   D: Estado situacional  E: Avance        F: Riesgos de continuidad (directo en Sheets)
 *   G: Priorizado          H: HitosHabilitados   I: Fecha de corte
 *   (G, H e I se ubican por encabezado; F no la escribe el script)
 *
 * COLUMNAS de las tres pestañas de hitos (Histórico de Hitos, Prev - Hitos,
 * Estado Actual - Hitos):
 *   A: Fecha de registro   B: COD INTERNO   C: Intervención Estratégica
 *   D: CODHITOS            E: Hito(s) clave(s)
 *   F: Fecha de Cumplimiento                G: Estado de Cumplimiento
 *   H: Motivo de reprogramación (desde dic-2026; obligatorio si G = Reprogramado,
 *      vacío en los demás estados). Si la pestaña no tiene la columna H, el script
 *      la crea con su encabezado (ver prepararHojaHitos).
 *   «Veces reprogramado» (solo en Estado Actual - Hitos, al final): cuántas veces se ha
 *      reprogramado el hito. La calcula el script desde el Histórico al publicar cada corte
 *      (ver «VECES REPROGRAMADO»); se ubica por encabezado.
 *
 * ALERTAS DE HITOS: la página muestra las alertas y prepara el correo a cada unidad; el correo lo
 *   envía el especialista desde su propia cuenta. Aquí solo se anota quién lo preparó y cuándo
 *   (pestaña «Correos de alertas», ver «ALERTAS»).
 */

// ── CONFIGURACIÓN ──────────────────────────────────────────────────────────
var SPREADSHEET_ID = '1Bjp130MWeO7sQx-EzrXh_hOs8GlGc2qg9Kq17WNLdcY';

var HOJA_HIST_INTERV   = 'Histórico de Intervenciones';
var HOJA_HIST_HITOS    = 'Histórico de Hitos';
var HOJA_ESTADO_INTERV = 'Estado Actual - Interv';
var HOJA_ESTADO_HITOS  = 'Estado Actual - Hitos';
var HOJA_PREV_INTERV   = 'Prev - Interv';
var HOJA_PREV_HITOS    = 'Prev - Hitos';
var HOJA_ACCESOS       = 'Accesos';
var HOJA_CORTES        = 'Cortes';   // la crea el script al abrir el primer corte

// Maestro de intervenciones: se ubica por su gid (el mismo que usa el TSV publicado),
// así no depende del nombre de la pestaña. De aquí se leen Periodicidad y Responsable OGAME.
var GID_MAESTRO_INTERV = 352174490;
// Maestro de hitos (gid): para revisar la coherencia de fechas solo en los hitos vigentes.
var GID_MAESTRO_HITOS = 739633342;

var TZ = 'America/Lima';

// Hitos: 8 columnas (A:H). H = motivo de reprogramación.
var NCOL_HITOS = 8;
var ENC_MOTIVO = 'Motivo de reprogramación';
var MAX_MOTIVO = 300;

// Pestañas en las que escribe el script. Si alguien deja un filtro que oculta filas,
// Apps Script NO escribe en esas filas y no da error (causa del corte mensual publicado
// sin datos el 16-dic-2026). Por eso, antes de cada acción que escribe, se quitan los
// criterios del filtro de estas pestañas (ver quitarFiltros). No se restauran.
var HOJAS_CON_ESCRITURA = [HOJA_PREV_INTERV, HOJA_PREV_HITOS, HOJA_ESTADO_INTERV,
                           HOJA_ESTADO_HITOS, HOJA_HIST_INTERV, HOJA_HIST_HITOS, HOJA_CORTES];


// ── FILTROS: se quitan antes de escribir ──────────────────────────────────
// Deja el filtro de cada pestaña sin criterios (todas las filas visibles) y con sus
// botones, sobre todo el rango de datos. Quien necesite filtrar vuelve a aplicar su filtro.
// Recomendado al equipo: usar «Vistas de filtro», que no ocultan filas a los demás.
function quitarFiltros(ss) {
  var quitados = [];
  HOJAS_CON_ESCRITURA.forEach(function(nombre) {
    var hoja = ss.getSheetByName(nombre);
    var filtro = hoja && hoja.getFilter();
    if (!filtro) return;
    filtro.remove();
    hoja.getDataRange().createFilter();
    quitados.push(nombre);
  });
  if (quitados.length) {
    SpreadsheetApp.flush();
    console.log('Filtros quitados antes de escribir: ' + quitados.join(', '));
  }
  return quitados;
}


// ── HITOS: motivo de reprogramación ───────────────────────────────────────
// El motivo solo se guarda si el estado es "Reprogramado"; en otro estado queda vacío.
function motivoHito(h) {
  if (String(h.estadoCumplimiento || '').trim() !== 'Reprogramado') return '';
  return String(h.motivo || '').trim().slice(0, MAX_MOTIVO);
}

// Fila completa de un hito (A:H) para cualquiera de las tres pestañas de hitos.
function filaHito(corte, codigo, nombre, h) {
  return [corte, codigo, nombre, h.codhito, h.nombre || '',
          h.fechaCumplimiento || '', h.estadoCumplimiento || '', motivoHito(h)];
}

// Devuelve un mensaje de error si algún hito "Reprogramado" llega sin motivo; si no, ''.
function errorMotivos(hitos) {
  var faltan = (hitos || []).filter(function(h) {
    return String(h.estadoCumplimiento || '').trim() === 'Reprogramado' && !motivoHito(h);
  }).map(function(h) { return h.nombre || h.codhito; });
  return faltan.length
    ? 'Falta el motivo de reprogramación en: ' + faltan.join('; ')
    : '';
}

// Asegura que la pestaña de hitos tenga la columna H con su encabezado.
function prepararHojaHitos(hoja) {
  var max = hoja.getMaxColumns();
  if (max < NCOL_HITOS) hoja.insertColumnsAfter(max, NCOL_HITOS - max);
  var celda = hoja.getRange(1, NCOL_HITOS);
  if (String(celda.getValue()).trim() === '') celda.setValue(ENC_MOTIVO);
  return hoja;
}

// Ejecutar UNA vez a mano tras actualizar el script: crea la columna H en las tres
// pestañas de hitos. (Si no se ejecuta, se crea sola en el primer registro.)
function prepararColumnaMotivo() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  [HOJA_HIST_HITOS, HOJA_PREV_HITOS, HOJA_ESTADO_HITOS].forEach(function(n) {
    var h = ss.getSheetByName(n);
    if (!h) { Logger.log('✗ No encontrada: ' + n); return; }
    prepararHojaHitos(h);
    Logger.log('✓ ' + n + ' → H1 = "' + h.getRange(1, NCOL_HITOS).getValue() + '"');
  });
}


// ── HITOS: coherencia entre la fecha de cumplimiento y el estado ──────────
// Mes de referencia = mes del día en que se guarda o valida (no el del corte).
//   Cumplido     → fecha obligatoria, del mes de referencia o anterior.
//   En proceso   → fecha obligatoria, del mes de referencia o posterior.
//   Reprogramado → fecha (nueva) obligatoria, del mes de referencia o posterior.
//   No iniciado  → sin fecha, o del mes de referencia o posterior.
var MES_IDX = { ene: 0, feb: 1, mar: 2, abr: 3, may: 4, jun: 5, jul: 6, ago: 7,
                sep: 8, set: 8, oct: 9, nov: 10, dic: 11 };
var MESES_TXT = ['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];

// "dic-26" (o un Date de la hoja) → año*12 + mes; null si está vacío o no se reconoce.
function esFecha(f) { return !!f && typeof f.getFullYear === 'function'; }

function indiceMes(f) {
  if (esFecha(f)) return f.getFullYear() * 12 + f.getMonth();
  var m = String(f || '').trim().toLowerCase().match(/^([a-z]{3})[-\s\/.]*(\d{2}|\d{4})$/);
  if (!m || MES_IDX[m[1]] === undefined) return null;
  var a = parseInt(m[2], 10);
  if (a < 100) a += 2000;
  return a * 12 + MES_IDX[m[1]];
}

function indiceMesHoy() {
  var p = Utilities.formatDate(new Date(), TZ, 'yyyy-MM').split('-');
  return parseInt(p[0], 10) * 12 + parseInt(p[1], 10) - 1;
}

function etiquetaMes(i) {
  return MESES_TXT[i % 12] + '-' + String(Math.floor(i / 12)).slice(-2);
}

// Devuelve el motivo si la fecha no es coherente con el estado; si lo es, ''.
function errorFechaHito(estado, fecha, ref) {
  var e = String(estado || '').trim() || 'No iniciado';
  var hayFecha = esFecha(fecha) || String(fecha || '').trim() !== '';
  var i = indiceMes(fecha);
  var mes = etiquetaMes(ref);
  if (hayFecha && i === null) return 'la fecha «' + fecha + '» no es válida';
  if (e === 'No iniciado') {
    return (i !== null && i < ref)
      ? 'un hito «No iniciado» no puede tener fecha anterior a ' + mes + ': actualiza el estado o reprográmalo con una nueva fecha'
      : '';
  }
  if (['Cumplido', 'En proceso', 'Reprogramado'].indexOf(e) < 0) return '';
  if (i === null) return 'un hito «' + e + '» necesita fecha de cumplimiento';
  if (e === 'Cumplido' && i > ref) return 'un hito «Cumplido» no puede tener fecha posterior a ' + mes;
  if (e === 'En proceso' && i < ref)
    return 'un hito «En proceso» no puede tener fecha anterior a ' + mes + ': si no se cumplió en su fecha, márcalo «Reprogramado» con una nueva fecha';
  if (e === 'Reprogramado' && i < ref) return 'un hito «Reprogramado» debe tener una nueva fecha desde ' + mes;
  return '';
}

// Mensaje con todos los hitos incoherentes de una lista; '' si no hay ninguno.
function errorFechas(hitos, ref) {
  if (ref === undefined || ref === null) ref = indiceMesHoy();
  var errores = [];
  (hitos || []).forEach(function(h) {
    var err = errorFechaHito(h.estadoCumplimiento, h.fechaCumplimiento, ref);
    if (err) errores.push('«' + (h.nombre || h.codhito) + '»: ' + err);
  });
  return errores.length
    ? 'Fechas de hitos incoherentes. Corrige antes de guardar o validar — ' + errores.join(' | ')
    : '';
}

// CODHITOS vigentes del Maestro de hitos → { 'COD-1-1': true }; null si no se encuentra.
function leerHitosVigentes(ss) {
  var hojas = ss.getSheets(), hoja = null;
  for (var k = 0; k < hojas.length; k++) {
    if (hojas[k].getSheetId() === GID_MAESTRO_HITOS) { hoja = hojas[k]; break; }
  }
  if (!hoja) return null;
  var datos = hoja.getDataRange().getValues();
  for (var h = 0; h < Math.min(5, datos.length); h++) {
    var enc = datos[h].map(function(x) { return String(x).trim(); });
    var cHit = enc.indexOf('CODHITOS'), cVig = enc.indexOf('Vigente');
    if (cHit < 0) continue;
    var vig = {};
    for (var r = h + 1; r < datos.length; r++) {
      var c = String(datos[r][cHit]).trim();
      if (!c) continue;
      if (cVig >= 0 && String(datos[r][cVig]).trim().toUpperCase() === 'NO') continue;
      vig[c] = true;
    }
    return vig;
  }
  return null;
}

// ── CONCLUIDAS ─────────────────────────────────────────────────────────────
// Concluida: todos los hitos vigentes de la intervención (Maestro de hitos) figuran «Cumplido»
// en lo publicado (Estado Actual - Hitos). No se reporta en el corte: queda con lo publicado.
// No aplica en los cortes de transición ni a un registro ya hecho en el corte abierto.
function leerConcluidas(ss) {
  var r = {};
  var hojas = ss.getSheets(), hoja = null;
  for (var k = 0; k < hojas.length; k++) {
    if (hojas[k].getSheetId() === GID_MAESTRO_HITOS) { hoja = hojas[k]; break; }
  }
  if (!hoja) return r;
  var datos = hoja.getDataRange().getValues(), porCod = {};
  for (var h = 0; h < Math.min(5, datos.length); h++) {
    var enc = datos[h].map(function(x) { return String(x).trim(); });
    var cCod = enc.indexOf('COD INTERNO'), cHit = enc.indexOf('CODHITOS'), cVig = enc.indexOf('Vigente');
    if (cHit < 0 || cCod < 0) continue;
    for (var f = h + 1; f < datos.length; f++) {
      var cod = String(datos[f][cCod]).trim(), ch = String(datos[f][cHit]).trim();
      if (!cod || !ch) continue;
      if (cVig >= 0 && String(datos[f][cVig]).trim().toUpperCase() === 'NO') continue;
      (porCod[cod] = porCod[cod] || []).push(ch);
    }
    break;
  }
  var est = {};
  leerTabla(prepararHojaHitos(ss.getSheetByName(HOJA_ESTADO_HITOS)), NCOL_HITOS).forEach(function(f) {
    var ch = String(f[3]).trim();
    if (ch) est[ch] = String(f[6]).trim().toLowerCase();
  });
  Object.keys(porCod).forEach(function(cod) {
    if (porCod[cod].every(function(ch) { return est[ch] === 'cumplido'; })) r[cod] = true;
  });
  return r;
}
// ¿La intervención queda fuera del corte por concluida? (registro del corte → sigue su flujo)
function fueraPorConcluida(concluidas, cod, corte, fechaReg) {
  if (!concluidas[cod] || !corte || corte.estado === 'Publicado' || esCorteTransicion(corte)) return false;
  var f = aFecha(fechaReg);
  return !(f && corte.apertura && f >= corte.apertura);
}

// Hitos que quedarían publicados: los de Prev (solo vigentes) con los enviados encima.
function hitosEfectivos(hitosPrev, enviados, vigentes) {
  var mapa = {}, orden = [];
  function poner(h) {
    var c = String(h.codhito || '').trim();
    if (!c) return;
    if (!(c in mapa)) orden.push(c);
    mapa[c] = h;
  }
  (hitosPrev || []).forEach(function(h) {
    var c = String(h.codhito || '').trim();
    if (!vigentes || vigentes[c]) poner(h);
  });
  (enviados || []).forEach(poner);
  return orden.map(function(c) { return mapa[c]; });
}


// ── CORTES ─────────────────────────────────────────────────────────────────
var CICLOS = ['Mensual', 'Quincenal'];
var ENC_CORTES = ['Ciclo', 'Fecha de apertura', 'Plazo de actualización', 'Abierto por',
                  'Abierto el', 'Estado', 'Publicado por', 'Publicado el'];

// Periodicidad del Maestro → ciclo del corte
function cicloDePer(per) {
  return String(per || '').trim().toUpperCase() === 'SEMANAL' ? 'Quincenal' : 'Mensual';
}

// Fecha de una celda o texto ('dd/MM/yyyy', 'yyyy-MM-dd' o Date) → Date a las 00:00; null si no.
function aFecha(v) {
  if (esFecha(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var t = String(v || '').trim(), m;
  if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  if ((m = t.match(/^(\d{4})-(\d{2})-(\d{2})/)))     return new Date(+m[1], +m[2] - 1, +m[3]);
  return null;
}
function fmtFecha(d) { return d ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : ''; }
// ── FECHA DE CORTE ─────────────────────────────────────────────────────────
// La fecha de corte de un corte es su plazo de actualización (vencimiento del plazo de reporte;
// desde el 21-dic-2026, antes era la apertura). La apertura solo marca desde cuándo un registro
// cuenta para el corte. Cada registro de la unidad la
// guarda en «Prev - Interv» (columna «Fecha de corte», junto a su fecha de registro) y al
// publicar pasa a «Estado Actual - Interv». Es el criterio de la coherencia de los hitos.
// Transición: los cortes abiertos antes de este cambio no tienen fecha de corte; en ellos
// todo sigue con la fecha de registro (columna vacía), como hasta ahora.
var ENC_FECHA_CORTE = 'Fecha de corte';
var CORTES_TRANSICION = ['Mensual|01/12/2026'];
function esCorteTransicion(c) {
  return !c || CORTES_TRANSICION.indexOf(c.ciclo + '|' + fmtFecha(c.apertura)) >= 0;
}
// Fecha de corte que llevan los registros del corte abierto ('' si no hay o es de transición)
function fechaCorteDe(c) {
  return (c && c.estado !== 'Publicado' && !esCorteTransicion(c)) ? fechaCorteTexto(c) : '';
}
// Fecha de corte de un corte (abierto o publicado): su plazo; sin plazo, su apertura
function fechaCorteTexto(c) { return fmtFecha(c.plazo || c.apertura); }
// Mes de referencia para la coherencia de los hitos: el de la fecha de corte; sin ella, el actual
function refMesCorte(fechaCorte) {
  var d = aFecha(fechaCorte);
  return d ? d.getFullYear() * 12 + d.getMonth() : indiceMesHoy();
}
// Columna «Fecha de corte» de una hoja (por encabezado); con crear, la agrega al final
function columnaFechaCorte(hoja, crear) {
  var ancho = Math.max(1, hoja.getLastColumn());
  var enc = hoja.getRange(1, 1, 1, ancho).getValues()[0];
  for (var i = 0; i < enc.length; i++) if (String(enc[i]).trim() === ENC_FECHA_CORTE) return i + 1;
  if (!crear) return 0;
  hoja.getRange(1, ancho + 1).setValue(ENC_FECHA_CORTE);
  return ancho + 1;
}
// Crea (si faltan) las columnas «Fecha de corte» en «Prev - Interv» y «Estado Actual - Interv».
// Ejecutar una vez desde el editor (Ejecutar → prepararColumnasFechaCorte). No borra ni mueve datos.
function prepararColumnasFechaCorte() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var r = {};
  [HOJA_PREV_INTERV, HOJA_ESTADO_INTERV].forEach(function(n) {
    var hoja = ss.getSheetByName(n);
    var col = columnaFechaCorte(hoja, true);
    r[n] = hoja.getRange(1, col).getA1Notation();
  });
  Logger.log('Columna «Fecha de corte»: ' + JSON.stringify(r));
  return r;
}

// ── Columnas de Estado Actual - Interv por nombre ──────────────────────────
// A–E son fijas (Fecha de registro, COD INTERNO, Intervención Estratégica, Estado situacional,
// Avance). «Priorizado» y «HitosHabilitados» se ubican por encabezado: entre E y ellas está
// «Riesgos de continuidad», que se llena directo en Sheets y el script no toca.
function columnaPorNombre(hoja, nombre) {
  var ancho = Math.max(1, hoja.getLastColumn());
  var enc = hoja.getRange(1, 1, 1, ancho).getValues()[0];
  for (var i = 0; i < enc.length; i++) if (String(enc[i]).trim() === nombre) return i + 1;
  return 0;
}
// Fila nueva de Estado Actual - Interv: A–E por posición; Priorizado y HitosHabilitados por nombre
function filaNuevaEstado(hoja, ancho, fecha, codigo, nombre, estado, avance, priorizado, habilitados) {
  var fila = [fecha, codigo, nombre, estado, avance];
  while (fila.length < ancho) fila.push('');
  var cP = columnaPorNombre(hoja, 'Priorizado'), cH = columnaPorNombre(hoja, 'HitosHabilitados');
  if (cP) fila[cP - 1] = priorizado;
  if (cH) fila[cH - 1] = habilitados;
  return fila;
}

// { COD INTERNO → fecha de corte } de «Prev - Interv»
function leerFechasCortePrev(hojaPrev) {
  var col = columnaFechaCorte(hojaPrev, false), r = {};
  if (!col || hojaPrev.getLastRow() < 2) return r;
  var cods = hojaPrev.getRange(2, 2, hojaPrev.getLastRow() - 1, 1).getValues();
  var fcs  = hojaPrev.getRange(2, col, hojaPrev.getLastRow() - 1, 1).getValues();
  cods.forEach(function(f, i) {
    var c = String(f[0]).trim(), v = fcs[i][0];
    if (c) r[c] = esFecha(v) ? fmtFecha(v) : String(v || '').trim();
  });
  return r;
}

function hoySinHora() {
  var p = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return aFecha(p);
}

function obtenerHojaCortes(ss, crear) {
  var hoja = ss.getSheetByName(HOJA_CORTES);
  if (!hoja && crear) {
    hoja = ss.insertSheet(HOJA_CORTES);
    hoja.getRange(1, 1, 1, ENC_CORTES.length).setValues([ENC_CORTES]);
  }
  return hoja;
}

// Corte vigente (última fila) y último publicado de cada ciclo.
// → { Mensual: { actual: {...} | null, ultimoPublicado: {...} | null }, Quincenal: {...} }
function leerCortes(ss) {
  var r = {};
  CICLOS.forEach(function(c) { r[c] = { actual: null, ultimoPublicado: null }; });
  var hoja = obtenerHojaCortes(ss, false);
  if (!hoja || hoja.getLastRow() < 2) return r;
  var datos = hoja.getRange(2, 1, hoja.getLastRow() - 1, ENC_CORTES.length).getValues();
  datos.forEach(function(f, i) {
    var ciclo = String(f[0]).trim();
    if (!r[ciclo]) return;
    var c = { fila: i + 2, ciclo: ciclo, apertura: aFecha(f[1]), plazo: aFecha(f[2]),
              abiertoPor: String(f[3] || ''), abiertoEl: f[4], estado: String(f[5] || '').trim(),
              publicadoPor: String(f[6] || ''), publicadoEl: f[7] };
    r[ciclo].actual = c;
    if (c.estado === 'Publicado') r[ciclo].ultimoPublicado = c;
  });
  return r;
}

function corteParaJSON(c) {
  if (!c) return null;
  var txt = function(v) { return esFecha(v) ? Utilities.formatDate(v, TZ, 'dd/MM/yyyy HH:mm') : String(v || ''); };
  return { ciclo: c.ciclo, apertura: fmtFecha(c.apertura), plazo: fmtFecha(c.plazo), estado: c.estado,
           conFechaCorte: !esCorteTransicion(c), fechaCorte: esCorteTransicion(c) ? '' : fechaCorteTexto(c),
           abiertoPor: c.abiertoPor, abiertoEl: txt(c.abiertoEl),
           publicadoPor: c.publicadoPor, publicadoEl: txt(c.publicadoEl) };
}

function accionLeerCortes() {
  var cortes = leerCortes(SpreadsheetApp.openById(SPREADSHEET_ID));
  var out = {};
  CICLOS.forEach(function(c) {
    out[c] = { actual: corteParaJSON(cortes[c].actual), ultimoPublicado: corteParaJSON(cortes[c].ultimoPublicado) };
  });
  return { ok: true, cortes: out };
}

// ¿Se puede registrar o validar este registro en el corte de su ciclo? '' si sí.
//   corte: cortes[ciclo].actual · fechaReg: fecha del registro en Prev (o null al registrar)
function errorCorte(corte, fechaReg, ciclo) {
  if (!corte) return '';   // ciclo sin cortes: funcionamiento anterior
  if (corte.estado === 'Publicado') {
    return 'El corte ' + ciclo.toLowerCase() + ' está publicado y cerrado: el registro y la validación ' +
           'se habilitan cuando OGAME abra el siguiente corte.';
  }
  if (fechaReg !== undefined) {
    var f = aFecha(fechaReg);
    if (!f || (corte.apertura && f < corte.apertura)) {
      return 'Este registro (' + (f ? fmtFecha(f) : 'sin fecha') + ') es anterior al corte ' + ciclo.toLowerCase() +
             ' abierto el ' + fmtFecha(corte.apertura) + ': la unidad debe registrarlo para el corte actual.';
    }
  }
  return '';
}

// Abre (o corrige, si ya está abierto) el corte de un ciclo. Solo usuarios OGAME.
// Solo se ingresa el plazo (fecha de corte); la apertura es el día en que se abre y no cambia al corregir.
function abrirCorte(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var usuario = String(datos.registradoPor || '').trim();
    if (!datos._hub && !leerUsuariosOgame(ss)[usuario]) return { ok: false, mensaje: 'Solo un usuario OGAME puede abrir el corte.' };
    var ciclo = String(datos.ciclo || '').trim();
    if (CICLOS.indexOf(ciclo) < 0) return { ok: false, mensaje: 'Ciclo no reconocido: ' + ciclo };
    var plazo = aFecha(datos.plazo), hoy = hoySinHora();
    if (!plazo) return { ok: false, mensaje: 'Indica el plazo de actualización (fecha de corte).' };
    var cortes = leerCortes(ss)[ciclo];
    // La apertura la pone el sistema: al abrir, el día de hoy; al corregir, se mantiene la del corte
    var corrige = !!(cortes.actual && cortes.actual.estado !== 'Publicado');
    var apertura = corrige ? cortes.actual.apertura : hoy;
    if (plazo < apertura) return { ok: false, mensaje: 'El plazo no puede ser anterior a la apertura del corte (' + fmtFecha(apertura) + ').' };

    var pub = cortes.ultimoPublicado;
    if (!corrige && pub && aFecha(pub.publicadoEl) && apertura <= aFecha(pub.publicadoEl)) {
      return { ok: false, mensaje: 'El corte anterior se publicó hoy (' + fmtFecha(aFecha(pub.publicadoEl)) +
                                   '): el siguiente corte se puede abrir desde mañana.' };
    }
    var hoja = obtenerHojaCortes(ss, true);
    var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
    var fila = [ciclo, fmtFecha(apertura), fmtFecha(plazo), usuario, ahora, 'Abierto', '', ''];
    var actualizados = 0;
    if (corrige) {
      hoja.getRange(cortes.actual.fila, 1, 1, fila.length).setValues([fila]);   // corrección
      // Si cambió el plazo (fecha de corte), los registros ya hechos en el corte toman la nueva
      var nuevo = { ciclo: ciclo, apertura: apertura, plazo: plazo, estado: 'Abierto' };
      if (!esCorteTransicion(nuevo) && fechaCorteTexto(cortes.actual) !== fechaCorteTexto(nuevo)) {
        actualizados = actualizarFechaCortePrev(ss, ciclo, apertura, fechaCorteTexto(nuevo));
      }
    } else {
      hoja.getRange(siguienteFilaLibre(hoja), 1, 1, fila.length).setValues([fila]);
    }
    return { ok: true, corte: { ciclo: ciclo, apertura: fmtFecha(apertura), plazo: fmtFecha(plazo),
                                estado: 'Abierto', abiertoPor: usuario, abiertoEl: ahora,
                                conFechaCorte: !esCorteTransicion({ ciclo: ciclo, apertura: apertura }),
                                fechaCorte: esCorteTransicion({ ciclo: ciclo, apertura: apertura }) ? '' : fmtFecha(plazo) },
             actualizados: actualizados };
  } finally {
    lock.releaseLock();
  }
}

// Pone la fecha de corte nueva en «Prev - Interv» a los registros del ciclo hechos en el corte
// abierto (fecha de registro ≥ apertura). Se usa al corregir el plazo. Devuelve cuántos cambió.
function actualizarFechaCortePrev(ss, ciclo, apertura, fechaCorte) {
  var hoja = ss.getSheetByName(HOJA_PREV_INTERV), col = columnaFechaCorte(hoja, false);
  if (!col || hoja.getLastRow() < 2) return 0;
  var per = leerInfoMaestro(ss).per, n = hoja.getLastRow() - 1;
  var regs = hoja.getRange(2, 1, n, 2).getValues(), fcs = hoja.getRange(2, col, n, 1).getValues();
  var nueva = aFecha(fechaCorte), cambios = 0;
  regs.forEach(function(f, i) {
    var cod = String(f[1]).trim(), d = aFecha(f[0]);
    if (!cod || !d || d < apertura || cicloDePer(per[cod]) !== ciclo) return;
    if (fmtFecha(aFecha(fcs[i][0])) === fechaCorte) return;
    fcs[i][0] = nueva; cambios++;
  });
  if (cambios) hoja.getRange(2, col, n, 1).setValues(fcs);
  return cambios;
}

// Revisa si el corte puede publicarse (opción B: todas las vigentes del ciclo con registro
// del corte validado por el órgano —o sin órgano— y por OGAME).
function revisarCorte(ss, ciclo, corte) {
  var info = leerInfoMaestro(ss);
  var prev = leerTabla(ss.getSheetByName(HOJA_PREV_INTERV), 9);
  var porCod = {};
  prev.forEach(function(f) { var c = String(f[1]).trim(); if (c) porCod[c] = f; });
  var faltan = { unidad: [], organo: [], ogame: [] }, listas = [], concluidas = [];
  var concl = leerConcluidas(ss);
  Object.keys(info.per).forEach(function(cod) {
    if (info.vig[cod] === false) return;
    if (cicloDePer(info.per[cod]) !== ciclo) return;
    var f = porCod[cod];
    // Concluida (todos sus hitos cumplidos): no se reporta; queda con lo publicado
    if (fueraPorConcluida(concl, cod, corte, f ? f[0] : '')) { concluidas.push(cod); return; }
    var fecha = f ? aFecha(f[0]) : null;
    // Pendiente de la unidad: sin registro del corte, u observada por el órgano (debe corregir)
    if (!f || !fecha || fecha < corte.apertura) { faltan.unidad.push(cod); return; }
    var estVal = String(f[6]).trim();
    if (!sinOrgano(info.org[cod]) && estVal === 'Observado') { faltan.unidad.push(cod); return; }
    if (!sinOrgano(info.org[cod]) && estVal !== 'Validado') { faltan.organo.push(cod); return; }
    var i = String(f[8]).trim().toLowerCase();
    if (i !== 'sí' && i !== 'si') { faltan.ogame.push(cod); return; }
    listas.push(f);
  });
  return { faltan: faltan, listas: listas, concluidas: concluidas,
           total: faltan.unidad.length + faltan.organo.length + faltan.ogame.length };
}

// Publica el corte: copia de una vez Prev → Estado Actual (intervenciones e hitos) y lo cierra.
function publicarCorte(datos) {
  var marca = crearCronometro('publicar corte ' + datos.ciclo);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var usuario = String(datos.registradoPor || '').trim();
    if (!datos._hub && !leerUsuariosOgame(ss)[usuario]) return { ok: false, mensaje: 'Solo un usuario OGAME puede publicar el corte.' };
    var ciclo = String(datos.ciclo || '').trim();
    if (CICLOS.indexOf(ciclo) < 0) return { ok: false, mensaje: 'Ciclo no reconocido: ' + ciclo };
    var corte = leerCortes(ss)[ciclo].actual;
    if (!corte || corte.estado === 'Publicado') return { ok: false, mensaje: 'No hay un corte ' + ciclo.toLowerCase() + ' abierto.' };

    var rev = revisarCorte(ss, ciclo, corte);
    if (rev.total > 0) {
      var muestra = function(l) { return l.slice(0, 15).join(', ') + (l.length > 15 ? '…' : ''); };
      return { ok: false, faltan: { unidad: rev.faltan.unidad.length, organo: rev.faltan.organo.length,
                                    ogame: rev.faltan.ogame.length },
               mensaje: 'Aún no se puede publicar: faltan ' + rev.total + ' intervenciones' +
                 (rev.faltan.unidad.length ? ' · pendientes de la unidad (sin registro u observadas): ' + muestra(rev.faltan.unidad) : '') +
                 (rev.faltan.organo.length ? ' · pendientes del órgano: ' + muestra(rev.faltan.organo) : '') +
                 (rev.faltan.ogame.length ? ' · pendientes de OGAME: ' + muestra(rev.faltan.ogame) : '') };
    }
    marca('revisión terminada: ' + rev.listas.length + ' listas');

    // Estado Actual - Interv: se lee completo, se actualiza en memoria y se escribe una vez
    var hojaEst = ss.getSheetByName(HOJA_ESTADO_INTERV);
    var colCorte = columnaFechaCorte(hojaEst, true);
    var fcPrev = leerFechasCortePrev(ss.getSheetByName(HOJA_PREV_INTERV));
    var anchoEst = Math.max(7, hojaEst.getLastColumn(), colCorte);
    var est = hojaEst.getLastRow() > 1 ? hojaEst.getRange(2, 1, hojaEst.getLastRow() - 1, anchoEst).getValues() : [];
    var filaEst = {};
    est.forEach(function(f, i) { var c = String(f[1]).trim(); if (c) filaEst[c] = i; });
    var codigos = {};
    rev.listas.forEach(function(f) {
      var cod = String(f[1]).trim();
      codigos[cod] = { nombre: f[2], fecha: f[0] };
      if (filaEst[cod] !== undefined) {
        var e = est[filaEst[cod]];
        e[0] = f[0]; e[2] = f[2]; e[3] = f[3]; e[4] = f[4];
        e[colCorte - 1] = fcPrev[cod] || '';
      } else {
        var nueva = filaNuevaEstado(hojaEst, anchoEst, f[0], cod, f[2], f[3], f[4], 'No', 'Sí');
        nueva[colCorte - 1] = fcPrev[cod] || '';
        filaEst[cod] = est.length;
        est.push(nueva);
      }
    });
    if (est.length) hojaEst.getRange(2, 1, est.length, anchoEst).setValues(est);
    marca('estado actual interv escrito');

    // Estado Actual - Hitos: hitos de Prev de las intervenciones publicadas
    var hojaEstH = prepararHojaHitos(ss.getSheetByName(HOJA_ESTADO_HITOS));
    var estH = hojaEstH.getLastRow() > 1 ? hojaEstH.getRange(2, 1, hojaEstH.getLastRow() - 1, NCOL_HITOS).getValues() : [];
    var filaEstH = {};
    estH.forEach(function(f, i) { var c = String(f[3]).trim(); if (c) filaEstH[c] = i; });
    var prevH = leerTabla(prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS)), NCOL_HITOS);
    var nHitos = 0;
    prevH.forEach(function(f) {
      var cod = String(f[1]).trim(), ch = String(f[3]).trim();
      if (!ch || !codigos[cod]) return;
      var vals = filaHito(codigos[cod].fecha, cod, codigos[cod].nombre,
        { codhito: ch, nombre: f[4], fechaCumplimiento: f[5], estadoCumplimiento: f[6], motivo: f[7] });
      if (filaEstH[ch] !== undefined) estH[filaEstH[ch]] = vals;
      else { filaEstH[ch] = estH.length; estH.push(vals); }
      nHitos++;
    });
    if (estH.length) hojaEstH.getRange(2, 1, estH.length, NCOL_HITOS).setValues(estH);
    marca('estado actual hitos escrito');

    // Comprobar que todo quedó grabado; si no, el corte NO se marca como publicado
    SpreadsheetApp.flush();
    var fallas = comprobarPublicacion(hojaEst, est, filaEst, codigos, hojaEstH, estH);
    marca('comprobación: ' + fallas.length + ' fallas');
    if (fallas.length) {
      return { ok: false, mensaje: 'No se pudo publicar el corte: ' + fallas.length +
        ' filas de Estado Actual no se grabaron (' + fallas.slice(0, 10).join(', ') +
        (fallas.length > 10 ? '…' : '') + '). El corte sigue abierto: avisa al administrador.' };
    }

    // Cerrar el corte
    var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
    obtenerHojaCortes(ss, true).getRange(corte.fila, 6, 1, 3).setValues([['Publicado', usuario, ahora]]);
    SpreadsheetApp.flush();

    // Veces reprogramado de cada hito (si falla, la publicación sigue siendo válida)
    var veces;
    try { veces = actualizarVecesReprogramado(ss); marca('veces reprogramado actualizado'); }
    catch (err) { veces = { ok: false, mensaje: err.message }; console.log('Veces reprogramado: ' + err.message); }

    // Indicadores de la portada del Hub (si falla, la publicación sigue siendo válida)
    var kpis;
    try { kpis = actualizarKpisHojaRuta(ss); marca('indicadores de la portada actualizados'); }
    catch (err) { kpis = { ok: false, mensaje: err.message }; console.log('Indicadores de la portada: ' + err.message); }
    return { ok: true, publicadas: rev.listas.length, hitos: nHitos, concluidas: rev.concluidas.length, publicadoEl: ahora, kpis: kpis, veces: veces };
  } finally {
    lock.releaseLock();
    marca('fin');
  }
}


// ── INDICADORES DE LA PORTADA DEL HUB ─────────────────────────────────────
// Sección «Hoja de Ruta Estratégica» de la pestaña KPIS de «Configuración Hub OMEI».
// Se actualizan solos al publicar cada corte (mensual o quincenal); también se pueden
// actualizar a mano desde el editor con actualizarIndicadoresPortada().
// Mismas cifras que el panel público sin filtros (lo publicado en Estado Actual):
//   Registros = intervenciones vigentes del Maestro (Vigente ≠ NO)
//   Intervenciones = las de Tipo «Intervenciones»; Normativas, Acciones y Políticas = el resto
//   Hitos Programados = hitos vigentes del Maestro de hitos de esas intervenciones
//   Hitos Cumplidos = de esos, los «Cumplido» en Estado Actual - Hitos
// Corte = fecha del último corte publicado, sea mensual o quincenal: su fecha de corte (plazo) o, en un
// corte de transición (sin fecha de corte), el registro publicado más tardío del ciclo
// (la misma fecha que el aviso «corte del …» del panel). Solo cambia Corte (C) y Valor (E):
// no toca Periodicidad, Unidad, Icono ni Celda.
var CONFIG_HUB_ID = '1o9a-eKu8FqNb-OcsihkGDkBFQpnhXOgPXhpI61vadJA';
var KPIS_PESTANA = 'KPIS';
var KPIS_SECCION = 'Hoja de Ruta Estratégica';
var KPI_REGISTROS = 'Registros', KPI_INTERV = 'Intervenciones',
    KPI_NORMATIVAS = 'Normativas, Acciones y Políticas Públicas',
    KPI_HITOS = 'Hitos Programados', KPI_CUMPLIDOS = 'Hitos Cumplidos';
var MESES_CORTOS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'set', 'oct', 'nov', 'dic'];

function calcularKpisHojaRuta(ss) {
  // Intervenciones vigentes del Maestro (como el panel: una por COD INTERNO)
  var datos = obtenerHojaMaestro(ss).getDataRange().getValues(), interv = {};
  for (var h = 0; h < Math.min(5, datos.length); h++) {
    var enc = datos[h].map(function(x) { return String(x).trim(); });
    var cCod = enc.indexOf('COD INTERNO'), cTip = enc.indexOf('Tipo'), cVig = enc.indexOf('Vigente');
    var cPer = enc.indexOf('Periodicidad');
    if (cCod < 0) continue;
    for (var r = h + 1; r < datos.length; r++) {
      var cod = String(datos[r][cCod]).trim();
      if (!cod || (cVig >= 0 && String(datos[r][cVig]).trim().toUpperCase() === 'NO')) continue;
      interv[cod] = { tipo: (cTip >= 0 && String(datos[r][cTip]).trim()) || 'Intervenciones',
                      ciclo: cicloDePer(cPer >= 0 ? datos[r][cPer] : '') };
    }
    break;
  }
  // Hitos vigentes del Maestro de hitos de esas intervenciones
  var hojaMH = null;
  ss.getSheets().forEach(function(s) { if (s.getSheetId() === GID_MAESTRO_HITOS) hojaMH = s; });
  var mh = hojaMH ? hojaMH.getDataRange().getValues() : [], hitos = [];
  for (var k = 0; k < Math.min(5, mh.length); k++) {
    var e2 = mh[k].map(function(x) { return String(x).trim(); });
    var hCod = e2.indexOf('COD INTERNO'), hHit = e2.indexOf('CODHITOS'), hVig = e2.indexOf('Vigente');
    if (hCod < 0 || hHit < 0) continue;
    for (var f = k + 1; f < mh.length; f++) {
      var c2 = String(mh[f][hCod]).trim(), ch = String(mh[f][hHit]).trim();
      if (!c2 || !ch || !interv[c2]) continue;
      if (hVig >= 0 && String(mh[f][hVig]).trim().toUpperCase() === 'NO') continue;
      hitos.push(ch);
    }
    break;
  }
  // Estado publicado de cada hito
  var estado = {};
  leerTabla(ss.getSheetByName(HOJA_ESTADO_HITOS), NCOL_HITOS).forEach(function(f) {
    var ch = String(f[3]).trim();
    if (ch) estado[ch] = String(f[6]).trim();
  });
  var cods = Object.keys(interv);
  var nInterv = cods.filter(function(c) { return interv[c].tipo === 'Intervenciones'; }).length;
  var nCumpl = hitos.filter(function(ch) { return estado[ch] === 'Cumplido'; }).length;
  return {
    corte: fechaUltimoCortePublicado(ss, interv),
    valores: [[KPI_REGISTROS, cods.length], [KPI_INTERV, nInterv], [KPI_NORMATIVAS, cods.length - nInterv],
              [KPI_HITOS, hitos.length], [KPI_CUMPLIDOS, nCumpl]]
  };
}

// Fecha (Date) del último corte publicado entre los dos ciclos
function fechaUltimoCortePublicado(ss, interv) {
  var cortes = leerCortes(ss), est = leerTabla(ss.getSheetByName(HOJA_ESTADO_INTERV), 2), mejor = null;
  CICLOS.forEach(function(ciclo) {
    var p = cortes[ciclo].ultimoPublicado;
    if (!p) return;
    var fecha = p.plazo || p.apertura;
    if (esCorteTransicion(p)) {   // sin fecha de corte: registro publicado más tardío del ciclo
      var max = null;
      est.forEach(function(f) {
        var i = interv[String(f[1]).trim()], d = aFecha(f[0]);
        if (i && i.ciclo === ciclo && d && (!max || d > max)) max = d;
      });
      if (max) fecha = max;
    }
    if (fecha && (!mejor || fecha > mejor)) mejor = fecha;
  });
  return mejor;
}

function textoCorteKpi(d) {
  if (!d) return '';
  return ('0' + d.getDate()).slice(-2) + '-' + MESES_CORTOS[d.getMonth()] + '-' + String(d.getFullYear()).slice(-2);
}

// Escribe Corte y Valor en la sección «Hoja de Ruta Estratégica» de la pestaña KPIS
function actualizarKpisHojaRuta(ss) {
  var k = calcularKpisHojaRuta(ss);
  var h = SpreadsheetApp.openById(CONFIG_HUB_ID).getSheetByName(KPIS_PESTANA);
  if (!h) throw new Error('No existe la pestaña ' + KPIS_PESTANA + ' en «Configuración Hub OMEI»');
  var filtro = h.getFilter();   // filas ocultas por un filtro no se escriben
  if (filtro) { var rf = filtro.getRange(); filtro.remove(); rf.createFilter(); SpreadsheetApp.flush(); }
  var vals = h.getDataRange().getDisplayValues(), ini = -1, fin = vals.length;
  for (var r = 0; r < vals.length; r++) {
    var sec = String(vals[r][0] || '').trim();
    if (ini < 0 && sec === KPIS_SECCION) { ini = r; continue; }
    if (ini >= 0 && sec) { fin = r; break; }
  }
  if (ini < 0) throw new Error('No se encontró la sección «' + KPIS_SECCION + '» en KPIS');
  var corte = textoCorteKpi(k.corte), faltan = [];
  if (corte) h.getRange(ini + 1, 3).setValue(corte);
  k.valores.forEach(function(v) {
    for (var r2 = ini; r2 < fin; r2++) {
      if (String(vals[r2][3] || '').trim() === v[0]) { h.getRange(r2 + 1, 5).setValue(v[1]); return; }
    }
    faltan.push(v[0]);
  });
  SpreadsheetApp.flush();
  var res = { ok: !faltan.length, corte: corte, valores: k.valores.map(function(v) { return v[0] + ': ' + v[1]; }) };
  if (faltan.length) res.mensaje = 'No se encontraron en KPIS: ' + faltan.join(', ');
  return res;
}

// Ejecutar desde el editor para actualizar los indicadores sin publicar un corte
function actualizarIndicadoresPortada() {
  Logger.log(JSON.stringify(actualizarKpisHojaRuta(SpreadsheetApp.openById(SPREADSHEET_ID))));
}


// Relee Estado Actual y compara con lo que se escribió (intervenciones publicadas y sus
// hitos). Devuelve la lista de códigos cuya fila no quedó grabada.
function comprobarPublicacion(hojaEst, est, filaEst, codigos, hojaEstH, estH) {
  var fallas = [];
  var clave = function(f, cols) { return cols.map(function(c) { return String(f[c]); }).join('|'); };
  if (est.length) {
    var leido = hojaEst.getRange(2, 1, est.length, est[0].length).getValues();
    Object.keys(codigos).forEach(function(cod) {
      var i = filaEst[cod];
      if (clave(leido[i], [0, 1, 3]) !== clave(est[i], [0, 1, 3])) fallas.push(cod);
    });
  }
  if (estH.length) {
    var leidoH = hojaEstH.getRange(2, 1, estH.length, NCOL_HITOS).getValues();
    estH.forEach(function(f, i) {
      if (!codigos[String(f[1]).trim()]) return;
      if (clave(leidoH[i], [0, 3, 5, 6]) !== clave(f, [0, 3, 5, 6])) fallas.push(String(f[3]));
    });
  }
  return fallas;
}


// ── PUNTO DE ENTRADA ───────────────────────────────────────────────────────
// Acciones que no escriben en las pestañas de registro (no hace falta quitar sus filtros)
var SIN_QUITAR_FILTROS = ['leerCortes', 'sesionHub', 'leerCorreosAlerta', 'registrarCorreoAlerta'];
function doPost(e) {
  try {
    var datos = JSON.parse(e.postData.contents);
    // Toda acción que escribe empieza quitando los filtros (filas ocultas = escritura perdida)
    if (SIN_QUITAR_FILTROS.indexOf(datos.accion) < 0) quitarFiltros(SpreadsheetApp.openById(SPREADSHEET_ID));
    // Ingreso único del Hub (MODO_ACCESO = HUB): toda acción que escribe exige el pase del Hub
    // y los permisos del piloto; el usuario lo pone el pase, no la página.
    if (datos.accion !== 'leerCortes' && modoHub_()) {
      var neg = autorizarHub_(datos);
      if (neg) return responder(neg);
    }
    switch (datos.accion) {
      case 'sesionHub':                return responder(sesionHub_(datos));
      case 'asignarResponsables':      return responder(asignarResponsables_(datos));
      case 'registrarHojaRuta':        return responder(registrarHojaRuta(datos));
      case 'validarRegistro':          return responder(validarRegistro(datos));
      case 'validarLote':              return responder(validarLote(datos));
      case 'validarOgame':             return responder(validarOgame(datos));
      case 'actualizarPriorizacion':
      case 'actualizarHitosHabilitados':
        return responder({ ok: false, mensaje: 'La gestión de hitos se retiró del Hub (dic-2026).' });
      case 'leerCortes':               return responder(accionLeerCortes());
      case 'leerCorreosAlerta':        return responder(leerCorreosAlerta_(datos));
      case 'registrarCorreoAlerta':    return responder(registrarCorreoAlerta_(datos));
      case 'abrirCorte':               return responder(abrirCorte(datos));
      case 'publicarCorte':            return responder(publicarCorte(datos));
      default: return responder({ ok: false, mensaje: 'Acción no reconocida: ' + datos.accion });
    }
  } catch (error) {
    return responder({ ok: false, mensaje: 'Error: ' + error.message });
  }
}

function doGet() {
  return responder({ ok: true, mensaje: 'Web App Hoja de Ruta MTC activo' });
}

function responder(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}


// ── CRONÓMETRO ─────────────────────────────────────────────────────────────
// Escribe en el registro de la ejecución cuántos milisegundos pasaron desde el
// inicio hasta cada paso. Se ve en Apps Script → Ejecuciones → clic en la fila.
function crearCronometro(nombreAccion) {
  var t0 = Date.now();
  return function (paso) {
    console.log('[' + nombreAccion + '] ' + paso + ': ' + (Date.now() - t0) + ' ms');
  };
}


// ── VECES REPROGRAMADO (desde dic-2026) ───────────────────────────────────
// Cuántas veces se ha reprogramado cada hito, desde el Histórico de Hitos (jul-2026 en adelante).
// Suma una vez cada vez que el hito queda «Reprogramado» con una fecha distinta a la de su
// reprogramación anterior. Volver a reportarlo con la misma fecha no suma, ni las correcciones
// dentro de un mismo corte: de cada corte cuenta solo el último registro (antes del primer corte,
// el último de cada día). Para el corte publicado manda lo que quedó en Estado Actual, que incluye
// lo que corrigió el órgano (esas correcciones no pasan por el Histórico de Hitos).
var ENC_VECES = 'Veces reprogramado';

// historial: [{ t: ms, orden, mes: índice de mes o null, estado }] · publicado: { t, mes, estado }
// aperturas: ms de apertura de los cortes del ciclo, en orden ascendente
function contarReprogramaciones(historial, publicado, aperturas) {
  var tramo = function(t) {
    var k = 'd' + t;
    aperturas.forEach(function(a) { if (a <= t) k = 'c' + a; });
    return k;
  };
  var orden = [], ultimo = {};
  var poner = function(k, x) { if (!ultimo[k]) orden.push(k); ultimo[k] = x; };
  historial.filter(function(x) { return publicado.t === null || x.t <= publicado.t; })
    .sort(function(a, b) { return a.t - b.t || a.orden - b.orden; })
    .forEach(function(x) { poner(tramo(x.t), x); });
  poner(publicado.t === null ? 'publicado' : tramo(publicado.t), publicado);
  var n = 0, fecha = null;
  orden.forEach(function(k) {
    var x = ultimo[k];
    if (x.estado === 'Reprogramado' && x.mes !== null && x.mes !== fecha) { n++; fecha = x.mes; }
  });
  return n;
}

// Recalcula la columna «Veces reprogramado» de todo Estado Actual - Hitos (la crea si falta).
function actualizarVecesReprogramado(ss) {
  var hojaEst = ss.getSheetByName(HOJA_ESTADO_HITOS);
  var est = leerTabla(hojaEst, NCOL_HITOS);
  if (!est.length) return { ok: true, hitos: 0, reprogramados: 0 };
  var ms = function(v) { var d = aFecha(v); return d ? d.getTime() : null; };
  var hist = {};
  leerTabla(ss.getSheetByName(HOJA_HIST_HITOS), NCOL_HITOS).forEach(function(f, i) {
    var ch = String(f[3]).trim(), t = ms(f[0]);
    if (!ch || t === null) return;
    (hist[ch] = hist[ch] || []).push({ t: t, orden: i, mes: indiceMes(f[5]), estado: String(f[6]).trim() });
  });
  var aperturas = { Mensual: [], Quincenal: [] };
  leerTabla(obtenerHojaCortes(ss, true), 2).forEach(function(f) {
    var c = String(f[0]).trim(), t = ms(f[1]);
    if (aperturas[c] && t !== null) aperturas[c].push(t);
  });
  CICLOS.forEach(function(c) { aperturas[c].sort(function(a, b) { return a - b; }); });
  var per = leerInfoMaestro(ss).per, reprogramados = 0;
  var valores = est.map(function(f) {
    var ch = String(f[3]).trim();
    if (!ch) return [''];
    var n = contarReprogramaciones(hist[ch] || [], { t: ms(f[0]), mes: indiceMes(f[5]), estado: String(f[6]).trim() },
                                   aperturas[cicloDePer(per[String(f[1]).trim()])]);
    if (n) reprogramados++;
    return [n];
  });
  var col = columnaPorNombre(hojaEst, ENC_VECES);
  if (!col) {
    col = Math.max(NCOL_HITOS, hojaEst.getLastColumn()) + 1;
    if (col > hojaEst.getMaxColumns()) hojaEst.insertColumnsAfter(hojaEst.getMaxColumns(), 1);
    hojaEst.getRange(1, col).setValue(ENC_VECES);
  }
  hojaEst.getRange(2, col, valores.length, 1).setValues(valores);
  SpreadsheetApp.flush();
  return { ok: true, hitos: est.length, reprogramados: reprogramados };
}

// Ejecutar UNA vez desde el editor tras actualizar el script: crea y llena «Veces reprogramado» con lo
// ya publicado y crea la pestaña «Correos de alertas». Se puede repetir sin duplicar nada.
function prepararAlertas() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    quitarFiltros(ss);
    var r = actualizarVecesReprogramado(ss);
    obtenerHojaCorreos_(ss, true);
    Logger.log('«' + ENC_VECES + '»: ' + r.hitos + ' hitos, ' + r.reprogramados +
               ' reprogramados al menos una vez. Pestaña «' + HOJA_CORREOS + '» lista.');
    return r;
  } finally {
    lock.releaseLock();
  }
}


// ── ALERTAS: registro de los correos preparados ───────────────────────────
// El Hub no envía correos: prepara el contenido y el especialista lo envía desde su cuenta. Por eso se
// anota «preparado», no «enviado». Lo usa quien tiene «Gestionar corte» en alguno de los dos ciclos;
// no depende del alcance de edición (no es una edición: el correo lleva todos los hitos de las unidades del órgano).
// Un correo por órgano; los adscritos no tienen órgano y cada entidad recibe el suyo. (Las primeras filas,
// del 21 y 22-dic-2026, son correos por unidad.)
var HOJA_CORREOS = 'Correos de alertas';
var ENC_CORREOS = ['Fecha y hora', 'Órgano / entidad', 'Hitos vencidos', 'Vencen este mes', 'Vencen el próximo mes', 'Preparado por', 'Cartera'];
// Cartera elegida en la ventana: '' = todos los hitos
var CARTERAS_ALERTA = { '': 'Todas', pri: 'Cartera Priorizada', nopri: 'Mensuales' };

function obtenerHojaCorreos_(ss, crear) {
  var hoja = ss.getSheetByName(HOJA_CORREOS);
  if (!hoja && crear) {
    hoja = ss.insertSheet(HOJA_CORREOS);
    hoja.getRange(1, 1, 1, ENC_CORREOS.length).setValues([ENC_CORREOS]).setFontWeight('bold');
    hoja.setFrozenRows(1);
  }
  return hoja;
}

// Último correo preparado de cada órgano o entidad → { ok, correos: { DESTINO: { fecha, usuario, cartera } } }
function leerCorreosAlerta_(datos) {
  if (!modoHub_()) return { ok: false, mensaje: 'Requiere el ingreso con la sesión del Hub.' };
  var hoja = obtenerHojaCorreos_(SpreadsheetApp.openById(SPREADSHEET_ID), false), r = {};
  if (hoja) leerTabla(hoja, ENC_CORREOS.length).forEach(function(f) {
    var u = String(f[1]).trim();
    if (u) r[u] = { fecha: esFecha(f[0]) ? Utilities.formatDate(f[0], TZ, 'dd/MM/yyyy HH:mm') : String(f[0]), usuario: String(f[5]), cartera: String(f[6] || '').trim() };
  });
  return { ok: true, correos: r };
}

// datos: { destino: órgano, o unidad si no tiene órgano, cartera: '' | 'pri' | 'nopri', vencidos, mes, proximo }
function registrarCorreoAlerta_(datos) {
  if (!modoHub_()) return { ok: false, mensaje: 'Requiere el ingreso con la sesión del Hub.' };
  var destino = String(datos.destino || '').trim();
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var info = leerInfoMaestro(ss);
  if (!destino || !Object.keys(info.uni).some(function(c) {
    return (sinOrgano(info.org[c]) ? info.uni[c] : info.org[c]) === destino;
  })) return { ok: false, mensaje: 'Órgano o entidad no reconocida.' };
  var cartera = CARTERAS_ALERTA[String(datos.cartera || '')];
  if (!cartera) return { ok: false, mensaje: 'Cartera no reconocida.' };
  var num = function(v) { return Math.max(0, Math.floor(Number(v) || 0)); };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var hoja = obtenerHojaCorreos_(ss, true);
    hoja.getRange(1, 2).setValue(ENC_CORREOS[1]);   // antes decía «Unidad»
    var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
    hoja.getRange(hoja.getLastRow() + 1, 1, 1, ENC_CORREOS.length).setValues([[ahora, destino, num(datos.vencidos),
      num(datos.mes), num(datos.proximo), datos.registradoPor, cartera]]);
    return { ok: true, destino: destino, fecha: ahora, usuario: datos.registradoPor, cartera: cartera };
  } finally {
    lock.releaseLock();
  }
}


// ── ACCIÓN 1: REGISTRO (Registrador o Validador editando contenido) ────────
function registrarHojaRuta(datos) {
  var errMotivo = errorMotivos(datos.hitos);
  if (errMotivo) return { ok: false, mensaje: errMotivo };
  var marca = crearCronometro('registrar ' + datos.codigo);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  marca('lock obtenido');

  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    // Corte cerrado (publicado): no se registra hasta que OGAME abra el siguiente
    var infoReg = leerInfoMaestro(ss);
    var codReg = String(datos.codigo).trim();
    var cicloReg = cicloDePer(infoReg.per[codReg] || datos.periodicidad);
    var corteReg = leerCortes(ss)[cicloReg].actual;
    var errCorteReg = errorCorte(corteReg, undefined, cicloReg);
    if (errCorteReg) return { ok: false, mensaje: errCorteReg };
    // Concluida: todos sus hitos cumplidos → no se reporta en el corte
    if (corteReg && corteReg.estado !== 'Publicado' && !esCorteTransicion(corteReg) && leerConcluidas(ss)[codReg]) {
      var hpc = ss.getSheetByName(HOJA_PREV_INTERV), fpc = buscarFilaPorValor(hpc, 2, codReg);
      var fRegC = fpc > 0 ? hpc.getRange(fpc, 1).getValue() : '';
      if (fueraPorConcluida({ x: true }, 'x', corteReg, fRegC)) {
        return { ok: false, mensaje: 'Hitos concluidos: todos los hitos de seguimiento de esta intervención están cumplidos, no se reporta en este corte.' };
      }
    }
    // Fecha de corte del registro (plazo del corte) y coherencia de los hitos contra ella
    var fechaCorteReg = fechaCorteDe(corteReg);
    var errFechas = errorFechas(datos.hitos, refMesCorte(fechaCorteReg));
    if (errFechas) return { ok: false, mensaje: errFechas };
    // Etapa: con corte abierto, la unidad ya no edita un registro del corte validado por el
    // siguiente nivel (órgano; OGAME si no tiene órgano)
    if (corteReg) {
      var hojaPrevReg = ss.getSheetByName(HOJA_PREV_INTERV);
      var filaReg = buscarFilaPorValor(hojaPrevReg, 2, codReg);
      if (filaReg > 0) {
        var fr = hojaPrevReg.getRange(filaReg, 1, 1, 9).getValues()[0];
        var fReg = aFecha(fr[0]);
        if (fReg && corteReg.apertura && fReg >= corteReg.apertura) {
          var sinOrgReg = sinOrgano(infoReg.org[codReg]);
          var ogameSi = ['sí', 'si'].indexOf(String(fr[8]).trim().toLowerCase()) >= 0;
          if (!sinOrgReg && String(fr[6]).trim() === 'Validado') {
            return { ok: false, mensaje: 'Este registro ya fue validado por el órgano: para corregirlo, el órgano debe observarlo.' };
          }
          if (sinOrgReg && ogameSi) {
            return { ok: false, mensaje: 'Este registro ya fue validado por OGAME: para corregirlo, OGAME debe retirar su visto bueno.' };
          }
        }
      }
    }
    var ahora         = new Date();
    var fechaCorte    = Utilities.formatDate(ahora, TZ, 'dd/MM/yyyy');
    var fechaHora     = Utilities.formatDate(ahora, TZ, 'dd/MM/yyyy HH:mm');
    var registradoPor = datos.registradoPor || datos.organo || '';

    // ── 1. Histórico de Intervenciones ──
    var hojaHistInterv = ss.getSheetByName(HOJA_HIST_INTERV);
    escribirFila(hojaHistInterv, [
      fechaCorte,      // A
      datos.codigo,    // B: COD INTERNO
      datos.nombre,    // C
      datos.estado,    // D
      datos.avance,    // E
      '',              // F: Riesgos de continuidad (se llena directo en Sheets)
      registradoPor,   // G
      fechaHora        // H
    ]);
    marca('histórico interv escrito');

    // ── 2. Histórico de Hitos ──
    if (datos.hitos && datos.hitos.length > 0) {
      var hojaHistHitos = prepararHojaHitos(ss.getSheetByName(HOJA_HIST_HITOS));
      var filasHist = datos.hitos.map(function(h) {
        return filaHito(fechaCorte, datos.codigo, datos.nombre, h);
      });
      escribirFilas(hojaHistHitos, filasHist);
      marca('histórico hitos escrito');
    }

    // ── 3. Prev - Interv ──
    // Al registrar: resetea Validado Vice = No, Estado = Pendiente,
    // Observación vacía, Validado OGAME = No
    var hojaPrevInterv = ss.getSheetByName(HOJA_PREV_INTERV);
    var filaPrev = buscarFilaPorValor(hojaPrevInterv, 2, datos.codigo);
    var valoresPrev = [
      fechaCorte,                        // A: Fecha de registro (corte)
      datos.codigo,                      // B: COD INTERNO
      datos.nombre,                      // C
      datos.estado,                      // D
      datos.avance,                      // E
      'No',                              // F: Validado Vice
      'Pendiente',                       // G: Estado de Validación
      '',                                // H: Observación
      'No'                               // I: Validado OGAME
    ];
    if (filaPrev > 0) {
      hojaPrevInterv.getRange(filaPrev, 1, 1, valoresPrev.length).setValues([valoresPrev]);
    } else {
      escribirFila(hojaPrevInterv, valoresPrev);
      filaPrev = buscarFilaPorValor(hojaPrevInterv, 2, datos.codigo);
    }
    // Fecha de corte del registro (vacía en los cortes de transición)
    var colCortePrev = columnaFechaCorte(hojaPrevInterv, true);
    if (filaPrev > 0) hojaPrevInterv.getRange(filaPrev, colCortePrev).setValue(fechaCorteReg);
    marca('prev interv escrito');

    // ── 4. Prev - Hitos ──
    if (datos.hitos && datos.hitos.length > 0) {
      var hojaPrevHitos = prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS));
      datos.hitos.forEach(function(h) {
        var filaH = buscarFilaPorValor(hojaPrevHitos, 4, h.codhito);
        var vals = filaHito(fechaCorte, datos.codigo, datos.nombre, h);
        if (filaH > 0) {
          hojaPrevHitos.getRange(filaH, 1, 1, vals.length).setValues([vals]);
        } else {
          escribirFila(hojaPrevHitos, vals);
        }
      });
      marca('prev hitos escrito');
    }

    return { ok: true, fechaRegistro: fechaCorte, fechaCorte: fechaCorteReg };

  } finally {
    lock.releaseLock();
    marca('fin');
  }
}


// ── ACCIÓN 2: VALIDAR (Validador) ──────────────────────────────────────────
// Dos entradas, un mismo motor (procesarValidaciones):
//   · validarRegistro → una intervención (lápiz). Puede traer estado situacional e hitos.
//   · validarLote     → varias intervenciones ("Guardar cambios"). Solo estado de
//                       validación y observación.
// NO actualiza el corte (col A). Sí escribe en Histórico para trazabilidad.
// NO publica: desde dic-2026 todo se publica con el visto bueno de OGAME (validarOgame).

function validarRegistro(datos) {
  var r = ejecutarValidaciones([datos], datos.registradoPor || '', 'validar ' + datos.codigo);
  var res = r.resultados[0];
  return res.ok ? { ok: true, publicado: res.publicado } : { ok: false, mensaje: res.mensaje };
}

function validarLote(datos) {
  var cambios = datos.cambios || [];
  var negados = datos._negados || [];   // fuera de los permisos del Hub (ver autorizarHub_)
  if (!cambios.length && !negados.length) return { ok: true, resultados: [] };
  var r = cambios.length ? ejecutarValidaciones(cambios, datos.registradoPor || '', 'lote de ' + cambios.length) : { resultados: [] };
  var resultados = r.resultados.concat(negados);
  var fallidos = resultados.filter(function(x) { return !x.ok; }).length;
  return { ok: fallidos === 0, resultados: resultados };
}

function ejecutarValidaciones(lista, registradoPor, etiqueta) {
  var marca = crearCronometro(etiqueta);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  marca('lock obtenido');
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var r = procesarValidaciones(ss, lista, registradoPor, marca);
    marca('escritura terminada');
    return r;
  } finally {
    lock.releaseLock();
    marca('fin');
  }
}

// Motor: FASE 1 lee todo lo necesario una sola vez; FASE 2 solo escribe.
// Así Sheets no tiene que recalcular entre una lectura y otra.
function procesarValidaciones(ss, lista, registradoPor, marca) {
  var fechaHora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');

  // ── FASE 1: lectura ──
  var hojaPrev  = ss.getSheetByName(HOJA_PREV_INTERV);
  var hojaPrevH = prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS));
  var hojaHist  = ss.getSheetByName(HOJA_HIST_INTERV);

  var prev  = leerTabla(hojaPrev, 9);
  var prevH = leerTabla(hojaPrevH, NCOL_HITOS);

  var filaPrev = indexarFilas(prev, 1);    // COD INTERNO → fila
  var filaPrevH = indexarFilas(prevH, 3);  // CODHITO → fila
  var vigentes  = leerHitosVigentes(ss);   // para la coherencia de fechas
  var fcPrev    = leerFechasCortePrev(hojaPrev); // fecha de corte de cada registro
  var infoM     = leerInfoMaestro(ss);
  var cortes    = leerCortes(ss);
  var hitosPorCod = {};
  prevH.forEach(function(f) {
    var c = String(f[1]).trim();
    if (c) (hitosPorCod[c] = hitosPorCod[c] || []).push({
      codhito: f[3], nombre: f[4], fechaCumplimiento: f[5], estadoCumplimiento: f[6], motivo: f[7]
    });
  });

  // Próximas filas libres (se calculan ahora, antes de escribir nada)
  var sigHist  = siguienteFilaLibre(hojaHist);
  var sigPrevH = siguienteFilaLibre(hojaPrevH);
  marca('lectura terminada');

  // ── FASE 2: escritura ──
  var filasHistorico = [];
  var resultados = [];

  lista.forEach(function(item) {
    var codigo = String(item.codigo || '').trim();
    var fila = filaPrev[codigo];
    if (!fila) {
      resultados.push({ codigo: codigo, ok: false, mensaje: 'No existe registro previo' });
      return;
    }
    var errMotivo = errorMotivos(item.hitos);
    if (errMotivo) {
      resultados.push({ codigo: codigo, ok: false, mensaje: errMotivo });
      return;
    }
    var f = prev[fila - 2];
    // Corte: no se valida un registro anterior a la apertura ni en un corte cerrado
    var cicloV = cicloDePer(infoM.per[codigo]);
    var errCorteV = errorCorte(cortes[cicloV].actual, f[0], cicloV);
    if (errCorteV) {
      resultados.push({ codigo: codigo, ok: false, mensaje: errCorteV });
      return;
    }
    // Etapa: el órgano ya no edita, valida ni observa lo que OGAME validó
    var ogSi = String(f[8]).trim().toLowerCase();
    if (ogSi === 'sí' || ogSi === 'si') {
      resultados.push({ codigo: codigo, ok: false,
        mensaje: 'Este registro ya fue validado por OGAME: para corregirlo, OGAME debe retirar su visto bueno.' });
      return;
    }
    var vTxt = (item.validado || '').toString().toLowerCase();
    // Fechas: se revisan los hitos editados y, si valida, todos los que quedarían vigentes
    var errFechas = errorFechas((vTxt === 'sí' || vTxt === 'si')
      ? hitosEfectivos(hitosPorCod[codigo], item.hitos, vigentes)
      : item.hitos, refMesCorte(fcPrev[codigo]));
    if (errFechas) {
      resultados.push({ codigo: codigo, ok: false, mensaje: errFechas });
      return;
    }
    var corte  = f[0];
    var nombre = item.nombre || f[2];
    var estado = item.estado !== undefined ? item.estado : f[3];
    var validadoTxt = (item.validado || '').toString().toLowerCase();
    var esValidado  = validadoTxt === 'sí' || validadoTxt === 'si';
    var estadoVal   = item.estadoVal || (esValidado ? 'Validado' : 'Pendiente');
    var observacion = item.observacion || '';

    // Prev - Interv: C:D solo si el validador editó contenido (lápiz)
    if (item.estado !== undefined) {
      hojaPrev.getRange(fila, 3, 1, 2).setValues([[nombre, estado]]);
    }
    // Prev - Interv: F, G, H — NO se toca A (corte).
    hojaPrev.getRange(fila, 6, 1, 3).setValues([[esValidado ? 'Sí' : 'No', estadoVal, observacion]]);
    // I (Validado OGAME): si el órgano cambió el contenido o retiró su validación,
    // el visto bueno OGAME anterior ya no corresponde y vuelve a "No".
    if (item.estado !== undefined || (item.hitos && item.hitos.length > 0) || !esValidado) {
      hojaPrev.getRange(fila, 9).setValue('No');
    }

    // Prev - Hitos (solo si vienen editados desde el lápiz)
    if (item.hitos && item.hitos.length > 0) {
      item.hitos.forEach(function(h) {
        var vals = filaHito(corte, codigo, nombre, h);
        var fh = filaPrevH[String(h.codhito).trim()];
        if (!fh) { fh = sigPrevH++; filaPrevH[String(h.codhito).trim()] = fh; }
        hojaPrevH.getRange(fh, 1, 1, NCOL_HITOS).setValues([vals]);
      });
    }

    // Histórico (se escribe todo junto al final)
    filasHistorico.push([corte, codigo, nombre, estado, '', '', registradoPor, fechaHora]);

    // Sin publicación: la validación del órgano deja el registro listo para OGAME.
    resultados.push({ codigo: codigo, ok: true, publicado: false });
  });

  if (filasHistorico.length) {
    hojaHist.getRange(sigHist, 1, filasHistorico.length, 8).setValues(filasHistorico);
  }

  return { resultados: resultados };
}

// Crea un índice { valor de la columna → número de fila en la hoja }
function indexarFilas(tabla, columna) {
  var idx = {};
  tabla.forEach(function(f, i) {
    var v = String(f[columna]).trim();
    if (v) idx[v] = i + 2;
  });
  return idx;
}


// ── ACCIÓN 3: VALIDAR OGAME ────────────────────────────────────────────────
// Puede editar contenido Y/O marcar como validado.
// · Editar: actualiza estado situacional, avance e hitos en Prev. No cambia el corte
//   ni la validación del órgano (cols F/G/H). Deja Validado OGAME = No si no valida.
// · Validar (Validado OGAME = Sí): con corte abierto solo marca Validado OGAME = Sí
//   (se publica con publicarCorte); sin cortes en el ciclo, copia Prev → Estado Actual.
// · En ambos casos exige que el órgano haya validado (salvo sin órgano).
function validarOgame(datos) {
  var errMotivo = errorMotivos(datos.hitos);
  if (errMotivo) return { ok: false, mensaje: errMotivo };
  var marca = crearCronometro('ogame ' + datos.codigo);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  marca('lock obtenido');

  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var ahora         = new Date();
    var fechaHora     = Utilities.formatDate(ahora, TZ, 'dd/MM/yyyy HH:mm');
    var registradoPor = datos.registradoPor || '';
    var esValidado    = (datos.validadoOgame || '').toString().toLowerCase() === 'sí' ||
                        (datos.validadoOgame || '').toString().toLowerCase() === 'si';

    var hojaPrev = ss.getSheetByName(HOJA_PREV_INTERV);
    var filaPrev = buscarFilaPorValor(hojaPrev, 2, datos.codigo);

    if (filaPrev < 0) {
      return { ok: false, mensaje: 'No existe registro previo para: ' + datos.codigo };
    }

    var filaData = hojaPrev.getRange(filaPrev, 1, 1, 9).getValues()[0];
    var fechaCorteExistente = filaData[0];
    var infoM = leerInfoMaestro(ss);
    var codTxt = String(datos.codigo).trim();

    // Nivel 1 antes del nivel 2: OGAME solo edita o valida cuando el órgano ya validó,
    // salvo que la intervención no tenga órgano ("-" o vacío en el Maestro).
    if (!sinOrgano(infoM.org[codTxt]) && String(filaData[6]).trim() !== 'Validado') {
      return { ok: false, mensaje: 'El órgano aún no valida este registro: OGAME puede editarlo ' +
                                   'y validarlo cuando el órgano lo valide.' };
    }
    // Corte: registro del corte abierto
    var cicloO = cicloDePer(infoM.per[codTxt]);
    var corteO = leerCortes(ss)[cicloO].actual;
    var errCorteO = errorCorte(corteO, fechaCorteExistente, cicloO);
    if (errCorteO) return { ok: false, mensaje: errCorteO };
    // Coherencia de los hitos contra la fecha de corte del registro
    var refO = refMesCorte(leerFechasCortePrev(hojaPrev)[codTxt]);
    var errEditados = errorFechas(datos.hitos, refO);
    if (errEditados) return { ok: false, mensaje: errEditados };
    // Fechas coherentes en todos los hitos vigentes que se publicarían
    if (esValidado) {
      var errFechas = errorFechas(hitosEfectivos(
        leerHitosPorCodigo(prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS)), datos.codigo),
        datos.hitos, leerHitosVigentes(ss)), refO);
      if (errFechas) return { ok: false, mensaje: errFechas };
    }

    // Si OGAME editó contenido, actualizar D y E además de I
    var nombre = datos.nombre || filaData[2];
    var estado = datos.estado !== undefined ? datos.estado : filaData[3];
    var avance = datos.avance !== undefined ? datos.avance : filaData[4];

    if (datos.estado !== undefined || datos.avance !== undefined) {
      // OGAME editó contenido: actualizar C, D, E
      hojaPrev.getRange(filaPrev, 3, 1, 3).setValues([[nombre, estado, avance]]);
    }

    // Actualizar col I: Validado OGAME
    hojaPrev.getRange(filaPrev, 9).setValue(esValidado ? 'Sí' : 'No');
    marca('prev escrito');

    // Trazabilidad en Histórico
    var hojaHistInterv = ss.getSheetByName(HOJA_HIST_INTERV);
    escribirFila(hojaHistInterv, [
      fechaCorteExistente, datos.codigo, nombre,
      estado, avance, '',
      registradoPor, fechaHora
    ]);
    marca('histórico escrito');

    // Hitos editados por OGAME: se guardan en Prev SIEMPRE (valide o no) y quedan en el
    // Histórico de Hitos. Antes solo se guardaban si OGAME validaba en el mismo paso,
    // y una edición sin visto bueno se perdía al recargar.
    var hojaPrevH = prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS));
    var hitosData = null;
    if (datos.hitos && datos.hitos.length > 0) {
      datos.hitos.forEach(function(h) {
        var filaH = buscarFilaPorValor(hojaPrevH, 4, h.codhito);
        var vals = filaHito(fechaCorteExistente, datos.codigo, nombre, h);
        if (filaH > 0) {
          hojaPrevH.getRange(filaH, 1, 1, vals.length).setValues([vals]);
        } else {
          escribirFila(hojaPrevH, vals);
        }
      });
      escribirFilas(prepararHojaHitos(ss.getSheetByName(HOJA_HIST_HITOS)), datos.hitos.map(function(h) {
        return filaHito(fechaCorteExistente, datos.codigo, nombre, h);
      }));
      hitosData = datos.hitos;
      marca('hitos guardados');
    }

    // Si OGAME validó: con corte abierto NO se publica (se publica al publicar el corte);
    // en un ciclo que nunca tuvo corte se mantiene el funcionamiento anterior.
    if (esValidado && !corteO) {
      if (!hitosData) hitosData = leerHitosPorCodigo(hojaPrevH, datos.codigo);
      copiarPrevAEstadoActual(ss, datos.codigo, nombre, hitosData, fechaCorteExistente, estado, avance);
      marca('publicado en Estado Actual');
    }

    return { ok: true, publicado: esValidado && !corteO };

  } finally {
    lock.releaseLock();
    marca('fin');
  }
}


// ── HELPER: copiar Prev → Estado Actual ───────────────────────────────────
function copiarPrevAEstadoActual(ss, codigo, nombre, hitos, fechaReg, estado, avance) {
  var hojaEstInterv = ss.getSheetByName(HOJA_ESTADO_INTERV);
  var filaEst = buscarFilaPorValor(hojaEstInterv, 2, codigo);

  if (filaEst > 0) {
    hojaEstInterv.getRange(filaEst, 1, 1, 5).setValues([[
      fechaReg, codigo, nombre,
      estado !== undefined ? estado : '',
      avance  !== undefined ? avance  : ''
    ]]);
    // Publicación sin corte: sin fecha de corte (se muestra la de registro)
    var colCorte = columnaFechaCorte(hojaEstInterv, false);
    if (colCorte) hojaEstInterv.getRange(filaEst, colCorte).setValue('');
  } else {
    escribirFila(hojaEstInterv, filaNuevaEstado(hojaEstInterv, Math.max(7, hojaEstInterv.getLastColumn()),
      fechaReg, codigo, nombre,
      estado !== undefined ? estado : '',
      avance  !== undefined ? avance  : '',
      'No', 'Sí'));
  }

  if (hitos && hitos.length > 0) {
    var hojaEstHitos = prepararHojaHitos(ss.getSheetByName(HOJA_ESTADO_HITOS));
    hitos.forEach(function(h) {
      var hito = {
        codhito:            h.codhito  || h[3] || '',
        nombre:             h.nombre   || h[4] || '',
        fechaCumplimiento:  h.fechaCumplimiento  || h[5] || '',
        estadoCumplimiento: h.estadoCumplimiento || h[6] || '',
        motivo:             h.motivo   || h[7] || ''
      };
      var filaH   = buscarFilaPorValor(hojaEstHitos, 4, hito.codhito);
      var vals    = filaHito(fechaReg, codigo, nombre, hito);
      if (filaH > 0) {
        hojaEstHitos.getRange(filaH, 1, 1, NCOL_HITOS).setValues([vals]);
      } else {
        escribirFila(hojaEstHitos, vals);
      }
    });
  }
}


// ── HELPER: leer hitos de Prev - Hitos por COD INTERNO ────────────────────
function leerHitosPorCodigo(hoja, codigo) {
  var ultima = hoja.getLastRow();
  if (ultima < 2) return [];
  var datos = hoja.getRange(2, 1, ultima - 1, NCOL_HITOS).getValues();
  var resultado = [];
  datos.forEach(function(fila) {
    if (String(fila[1]).trim() === String(codigo).trim()) {
      resultado.push({
        codhito:            fila[3],
        nombre:             fila[4],
        fechaCumplimiento:  fila[5],
        estadoCumplimiento: fila[6],
        motivo:             fila[7]
      });
    }
  });
  return resultado;
}


// ── HELPER: datos del maestro (periodicidad y responsable OGAME) ──────────
function obtenerHojaMaestro(ss) {
  var hojas = ss.getSheets();
  for (var i = 0; i < hojas.length; i++) {
    if (hojas[i].getSheetId() === GID_MAESTRO_INTERV) return hojas[i];
  }
  return null;
}

// Devuelve { per: { 'COD-1': 'MENSUAL', ... }, resp: { 'COD-1': 'OGAME-2', ... },
//            org: { 'COD-1': 'VMT', 'APN-1': '-', ... } }
// Una lectura del Maestro por ejecución (el permiso del Hub y la acción la comparten)
var INFO_MAESTRO_ = null;
function leerInfoMaestro(ss) {
  return INFO_MAESTRO_ || (INFO_MAESTRO_ = leerInfoMaestroSinMemo_(ss));
}
function leerInfoMaestroSinMemo_(ss) {
  var info = { per: {}, resp: {}, org: {}, vig: {}, uni: {}, nom: {} };
  var hoja = obtenerHojaMaestro(ss);
  if (!hoja) {
    console.log('No se encontró el maestro con gid ' + GID_MAESTRO_INTERV);
    return info;
  }
  var datos = hoja.getDataRange().getValues();
  // El encabezado se busca en las primeras 5 filas por si hay títulos arriba
  for (var h = 0; h < Math.min(5, datos.length); h++) {
    var enc  = datos[h].map(function(x) { return String(x).trim(); });
    var cCod = enc.indexOf('COD INTERNO');
    var cPer = enc.indexOf('Periodicidad');
    var cRes = enc.indexOf('Responsable OGAME');
    var cOrg = enc.indexOf('Órgano');
    var cVig = enc.indexOf('Vigente');
    var cUni = enc.indexOf('Unidad');
    var cNom = enc.indexOf('Intervención Estratégica');
    if (cCod >= 0 && cPer >= 0) {
      for (var r = h + 1; r < datos.length; r++) {
        var cod = String(datos[r][cCod]).trim();
        if (!cod) continue;
        info.per[cod] = String(datos[r][cPer]).trim().toUpperCase();
        info.resp[cod] = cRes >= 0 ? String(datos[r][cRes]).trim() : '';
        if (cOrg >= 0) info.org[cod] = String(datos[r][cOrg]).trim();
        if (cUni >= 0) info.uni[cod] = String(datos[r][cUni]).trim();
        if (cNom >= 0 && !info.nom[cod]) info.nom[cod] = String(datos[r][cNom]).trim();
        // Vigente: una fila con NO no cuenta; si el código está repetido, basta una vigente
        var vig = cVig < 0 || String(datos[r][cVig]).trim().toUpperCase() !== 'NO';
        info.vig[cod] = info.vig[cod] === true || vig;
      }
      if (cOrg < 0) console.log('El maestro no tiene la columna "Órgano": se exigirá siempre la validación del órgano');
      return info;
    }
  }
  console.log('El maestro no tiene las columnas "COD INTERNO" y "Periodicidad"');
  return info;
}

// Compatibilidad con funciones anteriores
function leerMapaPeriodicidad(ss) {
  return leerInfoMaestro(ss).per;
}

function obtenerPeriodicidad(ss, codigo) {
  return leerMapaPeriodicidad(ss)[String(codigo).trim()] || '';
}

// Usuarios con Tipo de Usuario = OGAME en la pestaña Accesos → { 'OGAME-2': true, ... }
// (el usuario se guarda tal cual está escrito, para compararlo igual que la página)
function leerUsuariosOgame(ss) {
  var usuarios = {};
  var hoja = ss.getSheetByName(HOJA_ACCESOS);
  if (!hoja) { console.log('No se encontró la pestaña ' + HOJA_ACCESOS); return usuarios; }
  var datos = hoja.getDataRange().getValues();
  for (var h = 0; h < Math.min(5, datos.length); h++) {
    var enc  = datos[h].map(function(x) { return String(x).trim(); });
    var cUsr = enc.indexOf('Usuario');
    var cTip = enc.indexOf('Tipo de Usuario');
    if (cUsr >= 0 && cTip >= 0) {
      for (var r = h + 1; r < datos.length; r++) {
        var usr = String(datos[r][cUsr]).trim();
        var tip = String(datos[r][cTip]).trim().toUpperCase();
        if (usr && tip === 'OGAME') usuarios[usr] = true;
      }
      return usuarios;
    }
  }
  console.log('Accesos no tiene las columnas "Usuario" y "Tipo de Usuario"');
  return usuarios;
}

// ¿La intervención no tiene validador de nivel 1? Órgano "-" o vacío en el Maestro.
// Si el código no está en el Maestro (org undefined) se exige el órgano, por seguridad.
function sinOrgano(org) {
  if (org === undefined || org === null) return false;
  var o = String(org).trim();
  return o === '' || o === '-';
}


// ── INGRESO ÚNICO DEL HUB (etapa 4, dic-2026) ─────────────────────────────
// Propiedades del script:
//   MODO_ACCESO = HUB → toda acción que escribe exige el pase del Hub y los permisos del piloto.
//                       Cualquier otro valor (o vacío) → funcionamiento anterior (pestaña Accesos).
//   HUB_SECRETO       → el mismo valor del Apps Script «Acceso al Hub».
//   ACCESOS_ID        → id del Sheet «Accesos del Hub OGAME (piloto)» (pestañas Usuarios y Permisos).
// Columnas de Permisos: «Hoja de Ruta» rige el ciclo Mensual y «Cartera Priorizada» el Quincenal.
//   Registrar → registra (lápiz) · Validar N1 → valida como órgano · Validar N2 → visto bueno OGAME
//   Gestionar corte → abre, corrige y publica el corte del ciclo · Asignar → elige el «Responsable OGAME»
//   Administrar → todo lo anterior (no cuenta como validador asignable).
// Todo dentro del «Alcance de edición» (salvo Gestionar corte y Asignar, que son del ciclo completo):
//   Propia → su unidad (un órgano: las intervenciones con ese Órgano) · Todas
//   Asignadas → las que tienen como «Responsable OGAME» a este usuario y, con «Edita sin asignación» = SI,
//               también las sin asignar. Una intervención está asignada solo si su responsable es un
//               usuario activo con «Validar N2» y alcance «Asignadas» en ese ciclo.
var MODULO_DE_CICLO = { Mensual: 'Hoja de Ruta', Quincenal: 'Cartera Priorizada' };
var HOJA_ASIGNACIONES = 'Asignaciones OGAME';
var ENC_ASIGNACIONES = ['Fecha y hora', 'Ciclo', 'COD INTERNO', 'Intervención Estratégica',
                        'Responsable anterior', 'Responsable nuevo', 'Asignado por'];
var FUNCIONES_HUB = ['REGISTRAR', 'VALIDAR N1', 'VALIDAR N2', 'GESTIONAR CORTE', 'ASIGNAR', 'SOLICITAR'];
var ALIAS_HUB = { 'ABRIR CORTE': 'GESTIONAR CORTE', 'PUBLICAR': 'GESTIONAR CORTE', 'VER': 'CONSULTA' };

function modoHub_() {
  return String(PropertiesService.getScriptProperties().getProperty('MODO_ACCESO') || '').toUpperCase() === 'HUB';
}
function normHub_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
}

// Usuarios y Permisos del piloto: una lectura por ejecución y copia en caché por 60 s (sin contraseñas),
// para no abrir el piloto en cada acción. Un cambio en Permisos o «Activo» rige como máximo al minuto.
var PILOTO_ = null;
var CACHE_PILOTO_SEG = 60;
// fresco = true (al entrar a la edición): lee el piloto sin caché y la renueva, así un cambio de permisos
// rige en el siguiente ingreso. Las acciones siguientes usan la caché.
function leerPiloto_(fresco) {
  if (PILOTO_ && !fresco) return PILOTO_;
  var cache = CacheService.getScriptCache(), guardado = fresco ? null : cache.get('piloto_hub');
  if (guardado) { try { PILOTO_ = JSON.parse(guardado); return PILOTO_; } catch (e) {} }
  var id = PropertiesService.getScriptProperties().getProperty('ACCESOS_ID');
  if (!id) throw new Error('Falta la propiedad ACCESOS_ID en este Apps Script.');
  var ss = SpreadsheetApp.openById(id);
  var tabla = function(n) {
    var h = ss.getSheetByName(n); if (!h) return [];
    var v = h.getDataRange().getDisplayValues();
    var enc = v[0].map(function(x) { return String(x).trim(); });
    return v.slice(1).map(function(f) {
      var o = {}; enc.forEach(function(k, j) { if (k) o[k] = String(f[j]).trim(); }); return o;
    });
  };
  var usuarios = tabla('Usuarios').map(function(u) { delete u['Contraseña']; return u; });
  PILOTO_ = { usuarios: usuarios, permisos: tabla('Permisos') };
  try { cache.put('piloto_hub', JSON.stringify(PILOTO_), CACHE_PILOTO_SEG); } catch (e) {}
  return PILOTO_;
}
function unidadDeFila_(o) { return o['Unidad / Órgano'] || o['Unidad'] || ''; }

// Permisos de un usuario activo: { ok, usuario, nombre, unidad, rol, alcance[], sinAsig, fun{Mensual,Quincenal} }
function permisosHub_(usuario) {
  var pil = leerPiloto_();
  var u = pil.usuarios.filter(function(x) {
    return normHub_(x['Usuario']) === normHub_(usuario) && normHub_(x['Activo']) === 'SI';
  })[0];
  if (!u) return { ok: false, sesion: false, mensaje: 'Tu usuario no está activo.' };
  var p = pil.permisos.filter(function(x) {
    return normHub_(unidadDeFila_(x)) === normHub_(unidadDeFila_(u)) && normHub_(x['Rol']) === normHub_(u['Rol']);
  })[0];
  if (!p) return { ok: false, sesion: false, mensaje: 'Tu usuario no tiene permisos asignados.' };
  return Object.assign({ ok: true, nombre: u['Nombre'] || u['Usuario'] }, permisosDeFila_(u['Usuario'], unidadDeFila_(u), u['Rol'], p));
}
function permisosDeFila_(usuario, unidad, rol, p) {
  var fun = {};
  Object.keys(MODULO_DE_CICLO).forEach(function(ciclo) {
    var l = String(p[MODULO_DE_CICLO[ciclo]] || '').split(/\s*,\s*/).map(function(f) {
      f = normHub_(f); return ALIAS_HUB[f] || f;
    }).filter(Boolean);
    if (l.indexOf('ADMINISTRAR') >= 0) FUNCIONES_HUB.forEach(function(f) { if (l.indexOf(f) < 0) l.push(f); });
    fun[ciclo] = l;
  });
  var alc = String(p['Alcance de edición'] || p['Ve datos de'] || '').split(/\s*,\s*/).map(normHub_).filter(Boolean);
  return { usuario: usuario, unidad: unidad, rol: rol, alcance: alc,
           sinAsig: normHub_(p['Edita sin asignación'] || p['Ve intervenciones sin asignación']) === 'SI', fun: fun };
}
function tieneHub_(p, ciclo, f) { return (p.fun[ciclo] || []).indexOf(f) >= 0; }
function esAdminHub_(p, ciclo) { return (p.fun[ciclo] || []).indexOf('ADMINISTRAR') >= 0; }

// Validadores asignables por ciclo: usuarios activos con «Validar N2» explícito y alcance «Asignadas»
//   → { Mensual: { 'C.VIGO': 'C.VIGO', ... }, Quincenal: {...} } (clave normalizada → usuario tal cual)
var VALIDADORES_ = null;
function validadoresHub_() {
  if (VALIDADORES_) return VALIDADORES_;
  var pil = leerPiloto_(), out = { Mensual: {}, Quincenal: {} };
  pil.usuarios.forEach(function(u) {
    if (normHub_(u['Activo']) !== 'SI' || !u['Usuario']) return;
    var p = pil.permisos.filter(function(x) {
      return normHub_(unidadDeFila_(x)) === normHub_(unidadDeFila_(u)) && normHub_(x['Rol']) === normHub_(u['Rol']);
    })[0];
    if (!p) return;
    Object.keys(MODULO_DE_CICLO).forEach(function(ciclo) {
      var l = String(p[MODULO_DE_CICLO[ciclo]] || '').split(/\s*,\s*/).map(normHub_);
      var alc = String(p['Alcance de edición'] || '').split(/\s*,\s*/).map(normHub_);
      var k = normHub_(u['Usuario']);
      if (l.indexOf('VALIDAR N2') >= 0 && alc.indexOf('ASIGNADAS') >= 0 && !out[ciclo][k]) out[ciclo][k] = u['Usuario'];
    });
  });
  VALIDADORES_ = out;
  return out;
}
// Responsable OGAME efectivo (normalizado) o '' si la intervención está sin asignar
function asignadoHub_(resp, ciclo) {
  var k = normHub_(resp);
  return k && validadoresHub_()[ciclo][k] ? k : '';
}
// ¿La intervención (cod) está dentro del alcance del usuario?
function enAlcanceHub_(p, cod, info) {
  var ciclo = cicloDePer(info.per[cod]);
  if (esAdminHub_(p, ciclo)) return true;
  var uni = normHub_(info.uni[cod]), org = normHub_(info.org[cod]), mia = normHub_(p.unidad);
  for (var i = 0; i < p.alcance.length; i++) {
    var a = p.alcance[i];
    if (a === 'TODAS') return true;
    if (a === 'PROPIA' && mia && (uni === mia || org === mia)) return true;
    if (a === 'ASIGNADAS') {
      var asig = asignadoHub_(info.resp[cod], ciclo);
      if (asig ? asig === normHub_(p.usuario) : p.sinAsig) return true;
    }
    if (a !== 'PROPIA' && a !== 'TODAS' && a !== 'ASIGNADAS' && a !== 'NINGUNO' && (uni === a || org === a)) return true;
  }
  return false;
}
function puedeHub_(p, f, cod, info) {
  if (info.per[cod] === undefined) return 'La intervención ' + cod + ' no está en el Maestro.';
  var ciclo = cicloDePer(info.per[cod]);
  if (!tieneHub_(p, ciclo, f)) return 'Tu usuario no tiene la función «' + f.charAt(0) + f.slice(1).toLowerCase() +
                                      '» en ' + MODULO_DE_CICLO[ciclo] + '.';
  if (!enAlcanceHub_(p, cod, info)) return 'La intervención ' + cod + ' está fuera de tu alcance de edición.';
  return '';
}

// Verifica el pase y los permisos de la acción. Devuelve null si puede seguir, o la respuesta de rechazo.
// Deja en datos: registradoPor = usuario del pase, _hub = permisos.
function autorizarHub_(datos) {
  var v = verificarPaseHub_(datos.pase);
  if (!v.ok) return { ok: false, sesion: false, mensaje: v.mensaje };
  if (datos.accion === 'sesionHub') { leerPiloto_(true); VALIDADORES_ = null; }   // al entrar: permisos al día
  var p = permisosHub_(v.usuario);
  if (!p.ok) return p;
  datos.registradoPor = p.usuario;
  datos._hub = p;
  var acc = datos.accion;
  if (acc === 'sesionHub') return null;
  // Alertas de hitos: «Gestionar corte» en cualquiera de los dos ciclos, sin alcance de edición
  if (acc === 'leerCorreosAlerta' || acc === 'registrarCorreoAlerta') {
    return CICLOS.some(function(c) { return tieneHub_(p, c, 'GESTIONAR CORTE'); }) ? null
      : { ok: false, sinPermiso: true, mensaje: 'Tu usuario no tiene la función «Gestionar corte».' };
  }
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), info = leerInfoMaestro(ss), err;
  if (acc === 'registrarHojaRuta') err = puedeHub_(p, 'REGISTRAR', String(datos.codigo).trim(), info);
  else if (acc === 'validarRegistro') err = puedeHub_(p, 'VALIDAR N1', String(datos.codigo).trim(), info);
  else if (acc === 'validarOgame') err = puedeHub_(p, 'VALIDAR N2', String(datos.codigo).trim(), info);
  else if (acc === 'validarLote') {
    var ok = [], neg = [];
    (datos.cambios || []).forEach(function(c) {
      var e = puedeHub_(p, 'VALIDAR N1', String(c.codigo).trim(), info);
      if (e) neg.push({ codigo: c.codigo, ok: false, mensaje: e }); else ok.push(c);
    });
    datos.cambios = ok; datos._negados = neg;
    return null;
  } else if (acc === 'abrirCorte' || acc === 'publicarCorte') {
    var ciclo = String(datos.ciclo || '').trim();
    if (CICLOS.indexOf(ciclo) < 0) return { ok: false, mensaje: 'Ciclo no reconocido: ' + ciclo };
    if (!tieneHub_(p, ciclo, 'GESTIONAR CORTE')) err = 'Tu usuario no tiene la función «Gestionar corte» en ' + MODULO_DE_CICLO[ciclo] + '.';
  } else if (acc === 'asignarResponsables') {
    var cic = String(datos.ciclo || '').trim();
    if (CICLOS.indexOf(cic) < 0) return { ok: false, mensaje: 'Ciclo no reconocido: ' + cic };
    if (!tieneHub_(p, cic, 'ASIGNAR')) err = 'Tu usuario no tiene la función «Asignar» en ' + MODULO_DE_CICLO[cic] + '.';
  } else {
    return null;   // acciones retiradas o no reconocidas: las responde doPost
  }
  return err ? { ok: false, sinPermiso: true, mensaje: err } : null;
}

// Para la página: permisos del usuario, validadores asignables y responsables vigentes (el Maestro
// publicado tarda unos minutos en reflejar una asignación nueva).
function sesionHub_(datos) {
  if (!modoHub_()) return { ok: false, hubDesactivado: true, mensaje: 'Ingreso con la sesión del Hub no habilitado.' };
  var p = datos._hub, val = validadoresHub_();
  var info = leerInfoMaestro(SpreadsheetApp.openById(SPREADSHEET_ID));
  var resp = {};
  Object.keys(info.resp).forEach(function(c) { if (info.resp[c]) resp[c] = info.resp[c]; });
  var lista = function(c) { return Object.keys(val[c]).map(function(k) { return val[c][k]; }).sort(); };
  return { ok: true, sesion: { usuario: p.usuario, nombre: p.nombre, unidad: p.unidad, rol: p.rol,
           alcance: p.alcance, sinAsig: p.sinAsig, fun: p.fun },
           validadores: { Mensual: lista('Mensual'), Quincenal: lista('Quincenal') }, resp: resp };
}

// Asigna el «Responsable OGAME» en el Maestro. datos: { ciclo, cambios: [{ codigo, responsable }] }
// responsable = '' → sin asignar. Solo validadores asignables del ciclo. Queda en «Asignaciones OGAME».
function asignarResponsables_(datos) {
  if (!datos._hub) return { ok: false, mensaje: 'La asignación requiere el ingreso con la sesión del Hub.' };
  var ciclo = String(datos.ciclo || '').trim(), cambios = datos.cambios || [];
  if (!cambios.length) return { ok: true, resultados: [] };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var hoja = obtenerHojaMaestro(ss);
    if (!hoja) return { ok: false, mensaje: 'No se encontró el Maestro de intervenciones.' };
    var v = hoja.getDataRange().getValues(), h = -1, cCod = -1, cRes = -1, cPer = -1, cNom = -1;
    for (var i = 0; i < Math.min(5, v.length) && h < 0; i++) {
      var enc = v[i].map(function(x) { return String(x).trim(); });
      if (enc.indexOf('COD INTERNO') >= 0 && enc.indexOf('Responsable OGAME') >= 0) {
        h = i; cCod = enc.indexOf('COD INTERNO'); cRes = enc.indexOf('Responsable OGAME');
        cPer = enc.indexOf('Periodicidad'); cNom = enc.indexOf('Intervención Estratégica');
      }
    }
    if (h < 0) return { ok: false, mensaje: 'El Maestro no tiene las columnas «COD INTERNO» y «Responsable OGAME».' };
    var filas = {};
    for (var r = h + 1; r < v.length; r++) {
      var cod = String(v[r][cCod]).trim();
      if (cod) (filas[cod] = filas[cod] || []).push(r);
    }
    var val = validadoresHub_()[ciclo];
    var celdas = [];   // solo se escriben las celdas que cambian (no se toca el resto de la columna)
    var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
    var hist = [], resultados = [];
    cambios.forEach(function(c) {
      var cod = String(c.codigo || '').trim(), rs = filas[cod];
      if (!rs) { resultados.push({ codigo: cod, ok: false, mensaje: 'No está en el Maestro.' }); return; }
      if (cicloDePer(String(v[rs[0]][cPer]).trim().toUpperCase()) !== ciclo) {
        resultados.push({ codigo: cod, ok: false, mensaje: 'No pertenece al ciclo ' + ciclo.toLowerCase() + '.' }); return;
      }
      var k = normHub_(c.responsable), nuevo = k ? val[k] : '';
      if (k && !nuevo) { resultados.push({ codigo: cod, ok: false, mensaje: c.responsable + ' no es un validador asignable del ciclo.' }); return; }
      var anterior = String(v[rs[0]][cRes]).trim();
      if (normHub_(anterior) === k) { resultados.push({ codigo: cod, ok: true, responsable: nuevo }); return; }
      rs.forEach(function(x) { celdas.push([x + 1, nuevo]); });
      hist.push([ahora, ciclo, cod, cNom >= 0 ? v[rs[0]][cNom] : '', anterior, nuevo || 'Sin asignar', datos.registradoPor]);
      resultados.push({ codigo: cod, ok: true, responsable: nuevo });
    });
    if (hist.length) {
      celdas.forEach(function(c) { hoja.getRange(c[0], cRes + 1).setValue(c[1]); });
      var hh = ss.getSheetByName(HOJA_ASIGNACIONES);
      if (!hh) { hh = ss.insertSheet(HOJA_ASIGNACIONES); hh.getRange(1, 1, 1, ENC_ASIGNACIONES.length).setValues([ENC_ASIGNACIONES]).setFontWeight('bold'); hh.setFrozenRows(1); }
      hh.getRange(hh.getLastRow() + 1, 1, hist.length, ENC_ASIGNACIONES.length).setValues(hist);
    }
    var fallidos = resultados.filter(function(x) { return !x.ok; }).length;
    return { ok: fallidos === 0, resultados: resultados, cambiados: hist.length };
  } finally {
    lock.releaseLock();
  }
}

// Verifica el pase firmado por el Apps Script «Acceso al Hub» (misma clave HUB_SECRETO)
function verificarPaseHub_(token) {
  var NO = { ok: false, mensaje: 'Inicia sesión en el Hub.' };
  var secreto = PropertiesService.getScriptProperties().getProperty('HUB_SECRETO');
  if (!secreto) return { ok: false, mensaje: 'Falta la propiedad HUB_SECRETO en este Apps Script.' };
  var partes = String(token || '').split('.');
  if (partes.length !== 2) return NO;
  var b64 = function (x) { return Utilities.base64EncodeWebSafe(x).replace(/=+$/, ''); };
  var esperada = b64(Utilities.computeHmacSha256Signature(partes[0], secreto));
  var a = esperada, b = partes[1], r = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  if (r !== 0) return NO;
  var pase;
  try { pase = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString()); } catch (x) { return NO; }
  if (!pase || !pase.u || !pase.exp) return NO;
  if (Date.now() > pase.exp) return { ok: false, mensaje: 'Tu sesión venció, vuelve a ingresar.' };
  return { ok: true, usuario: String(pase.u), vence: pase.exp };
}


// ── UTILIDADES ─────────────────────────────────────────────────────────────
function buscarFilaPorValor(hoja, columna, valor) {
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return -1;
  var datos = hoja.getRange(2, columna, ultimaFila - 1, 1).getValues();
  for (var i = 0; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(valor).trim()) return i + 2;
  }
  return -1;
}

function escribirFila(hoja, valores) {
  var fila = siguienteFilaLibre(hoja);
  hoja.getRange(fila, 1, 1, valores.length).setValues([valores]);
}

function escribirFilas(hoja, arrayDeFilas) {
  if (arrayDeFilas.length === 0) return;
  var fila  = siguienteFilaLibre(hoja);
  var ancho = arrayDeFilas[0].length;
  hoja.getRange(fila, 1, arrayDeFilas.length, ancho).setValues(arrayDeFilas);
}

// Busca la primera fila libre mirando SOLO la columna B (COD INTERNO),
// que siempre está llena en todas las hojas donde se escribe.
function siguienteFilaLibre(hoja) {
  var ultima = hoja.getLastRow();
  if (ultima < 2) return 2;
  var colB = hoja.getRange(1, 2, ultima, 1).getValues();
  for (var i = colB.length - 1; i >= 0; i--) {
    if (colB[i][0] !== '' && colB[i][0] !== null) return i + 2;
  }
  return 2;
}


// Lee desde la fila 2 hasta la última, las primeras "ancho" columnas.
function leerTabla(hoja, ancho) {
  var ultima = hoja.getLastRow();
  if (ultima < 2) return [];
  return hoja.getRange(2, 1, ultima - 1, ancho).getValues();
}


// ── PRUEBAS (solo lectura, no escriben en la hoja) ────────────────────────
function verificarDestino() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Logger.log('ESCRIBIENDO EN: ' + ss.getName() + ' — ' + ss.getUrl());
  ss.getSheets().forEach(function(h) {
    Logger.log('  · "' + h.getName() + '"  (última fila: ' + h.getLastRow() + ')');
  });
}

function probarConexion() {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var hojas = [HOJA_HIST_INTERV, HOJA_HIST_HITOS,
               HOJA_ESTADO_INTERV, HOJA_ESTADO_HITOS,
               HOJA_PREV_INTERV, HOJA_PREV_HITOS, HOJA_ACCESOS];
  hojas.forEach(function(nombre) {
    var h = ss.getSheetByName(nombre);
    Logger.log(h ? '✓ "' + nombre + '" — fila ' + h.getLastRow()
                 : '✗ NO ENCONTRADA: "' + nombre + '"');
  });
  var m = obtenerHojaMaestro(ss);
  Logger.log(m ? '✓ Maestro encontrado: "' + m.getName() + '"'
               : '✗ NO ENCONTRADO el maestro (gid ' + GID_MAESTRO_INTERV + ')');
}

function probarPeriodicidad() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var mapa = leerMapaPeriodicidad(ss);
  var codigos = Object.keys(mapa);
  Logger.log('Intervenciones en el maestro: ' + codigos.length);
  codigos.slice(0, 10).forEach(function(c) { Logger.log('  ' + c + ' → ' + mapa[c]); });
}

// Resume el flujo de validación con la regla de dic-2026. No escribe nada.
function probarReglaOgame() {
  var ss   = SpreadsheetApp.openById(SPREADSHEET_ID);
  var info = leerInfoMaestro(ss);
  var usr  = leerUsuariosOgame(ss);
  Logger.log('Usuarios OGAME en Accesos: ' + Object.keys(usr).join(', '));
  var sinOrg = [], asignadas = 0, todos = 0;
  Object.keys(info.per).forEach(function(c) {
    if (sinOrgano(info.org[c])) sinOrg.push(c);
    if (usr[String(info.resp[c] || '').trim()] === true) asignadas++; else todos++;
  });
  Logger.log('Sin órgano (pasan directo a OGAME): ' + sinOrg.length + ' → ' + sinOrg.join(', '));
  Logger.log('Con responsable OGAME asignado: ' + asignadas);
  Logger.log('Sin asignar (las ve cualquier especialista OGAME): ' + todos);
}

// ⚠ Las funciones siguientes ESCRIBEN una intervención ficticia "PRUEBA-1" en la
// hoja real. No ejecutarlas salvo en una copia del archivo.
function probarRegistro() {
  var r = registrarHojaRuta({
    accion: 'registrarHojaRuta',
    codigo: 'PRUEBA-1', nombre: 'Intervención de prueba',
    estado: 'Estado de prueba', avance: '50',
    validado: 'No', registradoPor: 'DGPRTM-1',
    hitos: [
      { codhito: 'PRUEBA-1-1', nombre: 'Hito 1',
        fechaCumplimiento: 'ago-26', estadoCumplimiento: 'En proceso' }
    ]
  });
  Logger.log(JSON.stringify(r));
}

function probarValidacion() {
  var r = validarRegistro({
    accion: 'validarRegistro', codigo: 'PRUEBA-1',
    estadoVal: 'Observado', validado: 'No',
    observacion: 'Falta precisar el avance físico.',
    registradoPor: 'VMT-1'
  });
  Logger.log(JSON.stringify(r));
}

function probarLote() {
  var r = validarLote({
    accion: 'validarLote', registradoPor: 'VMT-1',
    cambios: [
      { codigo: 'PRUEBA-1', estadoVal: 'Validado', validado: 'Sí', observacion: '' }
    ]
  });
  Logger.log(JSON.stringify(r));
}

function probarOgame() {
  var r = validarOgame({
    accion: 'validarOgame', codigo: 'PRUEBA-1',
    validadoOgame: 'Sí', registradoPor: 'OGAME-2'
  });
  Logger.log(JSON.stringify(r));
}


// Desde el editor: permisos que el Hub le da a un usuario (no muestra contraseñas)
function probarPermisosHub() {
  var usuario = 'C.VIGO';
  console.log(JSON.stringify(permisosHub_(usuario)));
  console.log('Validadores asignables: ' + JSON.stringify(validadoresHub_()));
}
