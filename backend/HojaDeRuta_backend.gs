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
 * QUIÉN VALIDA EN OGAME (lo resuelve la página): si "Responsable OGAME" es un usuario
 *   OGAME de Accesos, solo ese usuario; si dice "NO APLICA" o está vacío, cualquier
 *   especialista OGAME. El script exige que el órgano haya validado antes del visto
 *   bueno OGAME (salvo sin órgano).
 *
 * FECHAS DE LOS HITOS (desde dic-2026): al registrar, validar (órgano, también en lote)
 *   o dar el visto bueno OGAME, la fecha de cada hito vigente debe ser coherente con su
 *   estado respecto del mes en curso (ver errorFechaHito). Si no, se rechaza con mensaje.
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
 *
 * COLUMNAS de las tres pestañas de hitos (Histórico de Hitos, Prev - Hitos,
 * Estado Actual - Hitos):
 *   A: Fecha de registro   B: COD INTERNO   C: Intervención Estratégica
 *   D: CODHITOS            E: Hito(s) clave(s)
 *   F: Fecha de Cumplimiento                G: Estado de Cumplimiento
 *   H: Motivo de reprogramación (desde dic-2026; obligatorio si G = Reprogramado,
 *      vacío en los demás estados). Si la pestaña no tiene la columna H, el script
 *      la crea con su encabezado (ver prepararHojaHitos).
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
function errorFechas(hitos) {
  var ref = indiceMesHoy();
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


// ── PUNTO DE ENTRADA ───────────────────────────────────────────────────────
function doPost(e) {
  try {
    var datos = JSON.parse(e.postData.contents);
    switch (datos.accion) {
      case 'registrarHojaRuta':        return responder(registrarHojaRuta(datos));
      case 'validarRegistro':          return responder(validarRegistro(datos));
      case 'validarLote':              return responder(validarLote(datos));
      case 'validarOgame':             return responder(validarOgame(datos));
      case 'actualizarPriorizacion':   return responder(actualizarPriorizacion(datos));
      case 'actualizarHitosHabilitados': return responder(actualizarHitosHabilitados(datos));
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


// ── ACCIÓN 1: REGISTRO (Registrador o Validador editando contenido) ────────
function registrarHojaRuta(datos) {
  var errMotivo = errorMotivos(datos.hitos);
  if (errMotivo) return { ok: false, mensaje: errMotivo };
  var errFechas = errorFechas(datos.hitos);
  if (errFechas) return { ok: false, mensaje: errFechas };
  var marca = crearCronometro('registrar ' + datos.codigo);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  marca('lock obtenido');

  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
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
    }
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

    return { ok: true, fechaRegistro: fechaCorte };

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
  if (!cambios.length) return { ok: true, resultados: [] };
  var r = ejecutarValidaciones(cambios, datos.registradoPor || '', 'lote de ' + cambios.length);
  var fallidos = r.resultados.filter(function(x) { return !x.ok; }).length;
  return { ok: fallidos === 0, resultados: r.resultados };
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
    var vTxt = (item.validado || '').toString().toLowerCase();
    // Fechas: se revisan los hitos editados y, si valida, todos los que quedarían vigentes
    var errFechas = errorFechas((vTxt === 'sí' || vTxt === 'si')
      ? hitosEfectivos(hitosPorCod[codigo], item.hitos, vigentes)
      : item.hitos);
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
// · Validar (Validado OGAME = Sí): además copia Prev → Estado Actual.
function validarOgame(datos) {
  var errMotivo = errorMotivos(datos.hitos);
  if (errMotivo) return { ok: false, mensaje: errMotivo };
  var errEditados = errorFechas(datos.hitos);
  if (errEditados) return { ok: false, mensaje: errEditados };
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

    // Nivel 1 antes del nivel 2: el visto bueno OGAME exige que el órgano haya validado,
    // salvo que la intervención no tenga órgano ("-" o vacío en el Maestro).
    if (esValidado && !sinOrgano(leerInfoMaestro(ss).org[String(datos.codigo).trim()]) &&
        String(filaData[6]).trim() !== 'Validado') {
      return { ok: false, mensaje: 'El órgano aún no valida este registro: el visto bueno OGAME ' +
                                   'se habilita cuando el órgano lo valide.' };
    }
    // Fechas coherentes en todos los hitos vigentes que se publicarían
    if (esValidado) {
      var errFechas = errorFechas(hitosEfectivos(
        leerHitosPorCodigo(prepararHojaHitos(ss.getSheetByName(HOJA_PREV_HITOS)), datos.codigo),
        datos.hitos, leerHitosVigentes(ss)));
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

    // Si OGAME validó: copiar Prev → Estado Actual
    if (esValidado) {
      if (!hitosData) hitosData = leerHitosPorCodigo(hojaPrevH, datos.codigo);
      copiarPrevAEstadoActual(ss, datos.codigo, nombre, hitosData, fechaCorteExistente, estado, avance);
      marca('publicado en Estado Actual');
    }

    return { ok: true };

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
  } else {
    escribirFila(hojaEstInterv, [
      fechaReg, codigo, nombre,
      estado !== undefined ? estado : '',
      avance  !== undefined ? avance  : '',
      'No', 'Sí'
    ]);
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
function leerInfoMaestro(ss) {
  var info = { per: {}, resp: {}, org: {} };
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
    if (cCod >= 0 && cPer >= 0) {
      for (var r = h + 1; r < datos.length; r++) {
        var cod = String(datos[r][cCod]).trim();
        if (!cod) continue;
        info.per[cod] = String(datos[r][cPer]).trim().toUpperCase();
        info.resp[cod] = cRes >= 0 ? String(datos[r][cRes]).trim() : '';
        if (cOrg >= 0) info.org[cod] = String(datos[r][cOrg]).trim();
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


// ── ACCIÓN 4: PRIORIZACIÓN ─────────────────────────────────────────────────
function actualizarPriorizacion(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss   = SpreadsheetApp.openById(SPREADSHEET_ID);
    var hoja = ss.getSheetByName(HOJA_ESTADO_INTERV);
    var fila = buscarFilaPorValor(hoja, 2, datos.codigo);
    if (fila > 0) {
      hoja.getRange(fila, 6).setValue(datos.priorizado);
    } else {
      var f = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
      escribirFila(hoja, [f, datos.codigo, '', '', '', datos.priorizado, 'Sí']);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}


// ── ACCIÓN 5: HABILITACIÓN DE HITOS ────────────────────────────────────────
function actualizarHitosHabilitados(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss   = SpreadsheetApp.openById(SPREADSHEET_ID);
    var hoja = ss.getSheetByName(HOJA_ESTADO_INTERV);
    var fila = buscarFilaPorValor(hoja, 2, datos.codigo);
    if (fila > 0) {
      hoja.getRange(fila, 7).setValue(datos.habilitados);
    } else {
      var f = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
      escribirFila(hoja, [f, datos.codigo, '', '', '', 'No', datos.habilitados]);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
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
