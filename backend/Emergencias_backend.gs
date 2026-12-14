/**
 * ═══════════════════════════════════════════════════════════════════════════
 * EMERGENCIAS VIALES POR LLUVIAS — Consolidado OGAME (módulo aparte del Hub)
 * Apps Script del Sheet «Emergencias viales – Consolidado»
 * (Drive OGAME › Bases OMEI › Modulo Emergencias)
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * QUÉ HACE
 *   1. Busca el archivo de la Oficina de Defensa Nacional POR NOMBRE dentro de la
 *      carpeta compartida (carpeta, nombre y pestaña en «Configuración»), para
 *      que no importe si vuelven a subirlo y Drive le asigna otro ID. Si hay más
 *      de uno con ese nombre, toma el modificado más recientemente y lo avisa en
 *      el Log. Puede ser un Google Sheet o un Excel (.xlsx) guardado
 *      en Drive: el Excel se convierte a una copia temporal de Google Sheet en
 *      la carpeta del Consolidado, se lee y se envía a la papelera.
 *      El archivo de origen solo se lee: nunca se escribe en él.
 *      Requiere el servicio avanzado «Drive API» (Servicios → + → Drive API).
 *   2. Verifica que estén las columnas que usa el Hub (por NOMBRE, no por
 *      posición). Si falta alguna, no toca «Datos» (el Hub sigue con la última
 *      carga buena) y deja el error en «Log» y «Estado».
 *   3. Si la data cambió respecto de la carga anterior, la copia en «Datos» y
 *      marca «Datos actualizados al» con la fecha y hora en que Defensa Nacional
 *      guardó el archivo (última modificación en Drive). Si no
 *      cambió, solo registra la verificación: así el Hub no aparenta tener
 *      datos frescos cuando Defensa Nacional no actualizó.
 *   4. Reescribe «Calidad» con las observaciones de la data tal como viene
 *      (no corrige nada: los errores se corrigen en la fuente).
 *   5. Agrega una fila al «Log» en cada ejecución.
 *   6. En la carga automática, si hay datos nuevos con observaciones de calidad (o si la carga
 *      falla), envía un correo simple al destinatario de «Configuración» con la fecha
 *      y hora de la descarga, el archivo y su versión, y una tabla de las observaciones.
 *      Menú: Emergencias › Enviar correo de observaciones ahora (para probarlo).
 *   7. Escribe los indicadores de la tarjeta del Hub en «Configuración Hub OMEI» › pestaña
 *      KPIS, sección «Emergencias Viales por Lluvias» (la crea al final si no existe), con
 *      el mismo criterio del módulo: emergencias desde el inicio del periodo hasta la fecha
 *      de los datos, días sin resolver contados hasta esa fecha y «Corte» = fecha de los datos.
 *      La primera vez Google pide autorizar el acceso a esa hoja. Si falla, la carga sigue
 *      siendo válida y el motivo queda en el Log.
 *
 * CUÁNDO
 *   - Automático: todos los días a una o varias horas (p. ej. 16:30 y 00:00, para tomar
 *     también lo que Defensa Nacional guarde después de las 16:30). Menú Emergencias ›
 *     Instalar actualización diaria pide la hora a agregar (las ya instaladas se mantienen);
 *     Quitar actualización diaria pide la hora a quitar o «todas». Las horas instaladas
 *     quedan anotadas en «Configuración» › «Hora de actualización automática».
 *     Google lo ejecuta con ±15 minutos de margen.
 *   - Manual: menú Emergencias › Actualizar ahora.
 *
 * LECTURA DESDE EL HUB
 *   doGet() publica en JSON: estado de la carga, configuración (plazo,
 *   periodo, departamentos priorizados), cantidad de observaciones de calidad
 *   y los datos. Se publica como aplicación web:
 *   Implementar → Nueva implementación → Aplicación web
 *   (Ejecutar como: yo · Quién tiene acceso: cualquier usuario).
 *   Cambios posteriores: Gestionar implementaciones → lápiz → Nueva versión.
 */

// ── CONFIGURACIÓN FIJA ─────────────────────────────────────────────────────
// Indicadores de la portada del Hub (hoja «Configuración Hub OMEI», pestaña KPIS)
var KPIS_HUB = {
  ID: '1o9a-eKu8FqNb-OcsihkGDkBFQpnhXOgPXhpI61vadJA',
  PESTANA: 'KPIS',
  SECCION: 'Emergencias Viales por Lluvias',
  PERIODICIDAD: 'Diaria'
};
var MESES_KPI = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'set', 'oct', 'nov', 'dic'];

var EMG = {
  ZONA: 'America/Lima',
  HOJA_DATOS: 'Datos',
  HOJA_ESTADO: 'Estado',
  HOJA_CONFIG: 'Configuración',
  HOJA_CALIDAD: 'Calidad',
  HOJA_LOG: 'Log',
  PROP_HASH: 'EMG_HASH_DATOS',
  FUNCION_DIARIA: 'actualizarAutomatico',

  // Columnas que debe traer la hoja de Defensa Nacional (nombres exactos,
  // incluidos los de la fuente: DEPARTEMENTO, TRAMO_AFECADO).
  COLUMNAS_OBLIGATORIAS: [
    'CODIGO_REPORTE', 'FECHA', 'EVENTO', 'DEPARTEMENTO', 'PROVINCIA',
    'DISTRITO', 'RED_AFECTADA', 'TRAMO_AFECADO', 'SECTOR_AFECTADO',
    'HECHOS', 'NOVEDADES', 'FUENTE', 'ESTADO_INICIAL', 'FECHA_CIERRE',
    'ESTADO_ACTUAL', 'LATITUD', 'LONGITUD'
  ],
  COLUMNAS_FECHA: ['FECHA', 'FECHA_CIERRE'],
  COLUMNAS_NUMERO: ['LATITUD', 'LONGITUD'],
  COLUMNAS_ESTADO: ['ESTADO_INICIAL', 'ESTADO_ACTUAL'],
  ESTADOS_VALIDOS: ['INTERRUMPIDO', 'RESTRINGIDO', 'NORMAL'],

  // Columnas que se envían al Hub (doGet).
  COLUMNAS_HUB: [
    'CODIGO_REPORTE', 'FECHA', 'EVENTO', 'DEPARTEMENTO', 'PROVINCIA',
    'DISTRITO', 'RED_AFECTADA', 'TRAMO_AFECADO', 'SECTOR_AFECTADO',
    'HECHOS', 'NOVEDADES', 'FUENTE', 'ESTADO_INICIAL', 'FECHA_CIERRE',
    'ESTADO_ACTUAL', 'LATITUD', 'LONGITUD'
  ],

  // Límites aproximados del Perú para revisar coordenadas.
  LAT_MIN: -18.5, LAT_MAX: 0.1, LON_MIN: -81.5, LON_MAX: -68.5
};

// ── MENÚ ───────────────────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Emergencias')
    .addItem('Actualizar ahora', 'actualizarManual')
    .addItem('Forzar recarga completa', 'forzarRecarga')
    .addItem('Enviar correo de observaciones ahora', 'enviarCorreoAhora')
    .addSeparator()
    .addItem('Instalar actualización diaria', 'instalarActualizacionDiaria')
    .addItem('Quitar actualización diaria', 'quitarActualizacionDiaria')
    .addToUi();
}

function actualizarManual() {
  var r = actualizar_('Manual');
  SpreadsheetApp.getActive().toast(r.mensaje, 'Emergencias', 8);
}

// Vuelve a escribir «Datos» aunque la fuente no haya cambiado (borra la huella guardada).
function forzarRecarga() {
  PropertiesService.getScriptProperties().deleteProperty(EMG.PROP_HASH);
  var r = actualizar_('Manual (recarga completa)');
  SpreadsheetApp.getActive().toast(r.mensaje, 'Emergencias', 8);
}

// Hace una carga y envía el correo de observaciones aunque no sea la carga automática.
function enviarCorreoAhora() {
  var r = actualizar_('Manual (con correo)', true);
  SpreadsheetApp.getActive().toast(r.mensaje, 'Emergencias', 8);
}

function actualizarAutomatico() {
  actualizar_('Automática', true);
}

// ── ACTIVADOR DIARIO ───────────────────────────────────────────────────────
// Las horas instaladas se guardan en «Configuración» › «Hora de actualización automática»
// (Google no permite leer la hora de un activador ya creado). Los botones la mantienen al día.
function instalarActualizacionDiaria() {
  var ui = SpreadsheetApp.getUi(), cfg = leerConfig_();
  var actuales = hayActivadores_() ? cfg.horas : [];
  var r = ui.prompt('Agregar actualización diaria',
    'Instaladas: ' + (actuales.length ? textoHoras_(actuales) : 'ninguna') +
    '.\n\nEscribe la hora que quieres agregar (hh:mm, hora de Lima; p. ej. 00:00).', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var nuevas = leerHoras_(r.getResponseText());
  if (!nuevas.length) { ui.alert('Hora no válida. Usa el formato hh:mm (p. ej. 16:30 o 00:00).'); return; }
  var horas = actuales.slice();
  nuevas.forEach(function (x) {
    if (!horas.some(function (y) { return y.h === x.h && y.m === x.m; })) horas.push(x);
  });
  aplicarHoras_(horas);
}

function quitarActualizacionDiaria() {
  var ui = SpreadsheetApp.getUi(), cfg = leerConfig_();
  if (!hayActivadores_()) { ui.alert('No hay actualización diaria instalada.'); return; }
  var r = ui.prompt('Quitar actualización diaria',
    'Instaladas: ' + textoHoras_(cfg.horas) + '.\n\nEscribe la hora que quieres quitar (hh:mm) o «todas».', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var txt = String(r.getResponseText() || '').trim().toLowerCase();
  if (txt === 'todas') { aplicarHoras_([]); return; }
  var quitar = leerHoras_(txt);
  if (!quitar.length) { ui.alert('Hora no válida. Usa el formato hh:mm o escribe «todas».'); return; }
  var horas = cfg.horas.filter(function (x) { return !quitar.some(function (y) { return y.h === x.h && y.m === x.m; }); });
  if (horas.length === cfg.horas.length) { ui.alert('Esa hora no está instalada (instaladas: ' + textoHoras_(cfg.horas) + ').'); return; }
  aplicarHoras_(horas);
}

// Reinstala exactamente las horas indicadas y las anota en «Configuración».
function aplicarHoras_(horas) {
  horas.sort(function (a, b) { return ((a.h + 8) % 24) * 60 + a.m - (((b.h + 8) % 24) * 60 + b.m); }); // tarde → madrugada
  quitarActivadores_();
  horas.forEach(function (x) {
    ScriptApp.newTrigger(EMG.FUNCION_DIARIA).timeBased().everyDays(1)
      .atHour(x.h).nearMinute(x.m).inTimezone(EMG.ZONA).create();
  });
  if (horas.length) escribirHorasConfig_(textoHoras_(horas));
  var txt = !horas.length ? 'Actualización diaria quitada.' :
            (horas.length > 1 ? 'Actualizaciones diarias instaladas: ' : 'Actualización diaria instalada: ') +
            textoHoras_(horas).replace(/, ([^,]*)$/, ' y $1') + ' (hora de Lima, ±15 min).';
  registrarLog_('Configuración', 'OK', '', '', '', '', txt);
  SpreadsheetApp.getActive().toast(txt, 'Emergencias', 8);
}

function leerHoras_(v) {
  var horas = [];
  String(v || '').replace(/(\d{1,2}):(\d{2})/g, function (_, h, m) {
    if (+h < 24 && +m < 60) horas.push({ h: +h, m: +m });
  });
  return horas;
}
function textoHoras_(horas) { return horas.map(function (x) { return pad_(x.h) + ':' + pad_(x.m); }).join(', '); }
function hayActivadores_() {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === EMG.FUNCION_DIARIA; });
}
function escribirHorasConfig_(texto) {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_CONFIG);
  var v = h.getRange(1, 1, h.getLastRow(), 1).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() === 'Hora de actualización automática') {
      h.getRange(i + 1, 2).setNumberFormat('@').setValue(texto);
      return;
    }
  }
}

function quitarActivadores_() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === EMG.FUNCION_DIARIA) {
      ScriptApp.deleteTrigger(t); n++;
    }
  });
  return n;
}

// ── CARGA ──────────────────────────────────────────────────────────────────
function actualizar_(origen, enviarCorreo) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { ok: false, mensaje: 'Hay otra actualización en curso. Intente en un minuto.' };
  }
  var ahora = new Date(), cfg = null, hallado = null, fuente = null;
  try {
    cfg = leerConfig_();
    if (!cfg.carpetaOrigen) throw new Error('Falta el ID de la carpeta de origen en «Configuración».');
    if (!cfg.nombreOrigen) throw new Error('Falta el nombre del archivo de origen en «Configuración».');

    // 1. Leer la fuente (Google Sheet o Excel en Drive)
    hallado = buscarArchivo_(cfg.carpetaOrigen, cfg.nombreOrigen);
    fuente = leerFuente_(hallado.id, cfg.pestanaOrigen);
    var valores = fuente.valores;
    if (valores.length < 2) throw new Error('La pestaña de origen no tiene datos.');

    var cab = valores[0].map(function (h) { return String(h).trim(); });
    var faltan = EMG.COLUMNAS_OBLIGATORIAS.filter(function (c) { return cab.indexOf(c) < 0; });
    if (faltan.length) {
      throw new Error('Faltan columnas en la fuente: ' + faltan.join(', ') +
                      '. No se actualizó «Datos»; el Hub sigue con la última carga.');
    }

    // 2. Normalizar (sin corregir el contenido)
    var idx = {};
    cab.forEach(function (h, i) { idx[h] = i; });
    var iCod = idx.CODIGO_REPORTE;
    var filas = [];
    for (var r = 1; r < valores.length; r++) {
      var fila = valores[r];
      var vacia = fila.every(function (v) { return v === '' || v === null; });
      if (vacia) continue;
      fila = fila.map(function (v) { return typeof v === 'string' ? v.trim() : v; });
      EMG.COLUMNAS_FECHA.forEach(function (c) { fila[idx[c]] = aFecha_(fila[idx[c]]); });
      EMG.COLUMNAS_NUMERO.forEach(function (c) { fila[idx[c]] = aNumero_(fila[idx[c]]); });
      EMG.COLUMNAS_ESTADO.forEach(function (c) { fila[idx[c]] = String(fila[idx[c]] || '').toUpperCase(); });
      filas.push(fila);
    }

    // 3. ¿Cambió la data?
    var hash = huella_(cab, filas);
    var props = PropertiesService.getScriptProperties();
    var cambio = props.getProperty(EMG.PROP_HASH) !== hash;

    var nuevos = 0, cambiosEstado = 0;
    if (cambio) {
      var previo = estadosPrevios_();
      var iEst = idx.ESTADO_ACTUAL;
      filas.forEach(function (f) {
        var cod = String(f[iCod]);
        if (!(cod in previo)) nuevos++;
        else if (previo[cod] !== f[iEst]) cambiosEstado++;
      });
      escribirDatos_(cab, filas);
      props.setProperty(EMG.PROP_HASH, hash);
    }

    // 4. Calidad
    var obs = revisarCalidad_(cab, idx, filas, ahora);
    escribirCalidad_(obs);

    // 5. Estado y Log
    var resultado = cambio ? 'Datos actualizados' : 'Sin cambios en la fuente';
    escribirEstado_({
      actualizados: cambio ? (fuente.modificado || ahora) : null,
      verificacion: ahora,
      resultado: resultado,
      filas: filas.length,
      origen: fuente.nombre + ' › ' + cfg.pestanaOrigen
    });
    var detalle = hallado.aviso, avisoCorreo = '';
    // En la carga automática el correo sale solo si hay datos nuevos (con varias cargas al día no se repite);
    // «Enviar correo de observaciones ahora» lo envía siempre.
    if (enviarCorreo && (cambio || origen !== 'Automática') && obs.length && cfg.correoCalidad) {
      try {
        enviarCorreoCalidad_(cfg.correoCalidad, ahora, hallado, fuente, obs);
        avisoCorreo = 'Correo de observaciones enviado a ' + cfg.correoCalidad + '.';
      } catch (eCorreo) { avisoCorreo = 'No se pudo enviar el correo de observaciones: ' + eCorreo.message; }
    }
    if (avisoCorreo) detalle = (detalle ? detalle + ' ' : '') + avisoCorreo;
    // 6. Indicadores de la portada del Hub (no detiene la carga si fallan)
    var avisoKpis = '';
    try {
      var fDatos = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_ESTADO).getRange('B2').getValue();
      if (fDatos instanceof Date) actualizarKpisHub_(calcularKpis_(idx, filas, cfg, fDatos), fDatos);
      else avisoKpis = 'Indicadores del Hub no actualizados: falta la fecha de los datos en «Estado».';
    } catch (eKpis) { avisoKpis = 'No se pudieron actualizar los indicadores del Hub: ' + eKpis.message; }
    if (avisoKpis) detalle = (detalle ? detalle + ' ' : '') + avisoKpis;
    registrarLog_(origen, resultado, filas.length, cambio ? nuevos : '',
                  cambio ? cambiosEstado : '', obs.length, detalle);
    return { ok: true, mensaje: resultado + ': ' + filas.length + ' filas, ' +
             obs.length + ' observaciones de calidad.' + (avisoCorreo ? ' ' + avisoCorreo : '') };

  } catch (e) {
    escribirEstado_({ actualizados: null, verificacion: ahora, resultado: 'Error: ' + e.message });
    var det = e.message;
    if (enviarCorreo) {
      try {
        if (!cfg) cfg = leerConfig_();
        if (cfg.correoCalidad) { enviarCorreoError_(cfg.correoCalidad, ahora, hallado, fuente, e.message); det += ' Correo de aviso enviado a ' + cfg.correoCalidad + '.'; }
      } catch (eCorreo) { det += ' No se pudo enviar el correo de aviso: ' + eCorreo.message; }
    }
    registrarLog_(origen, 'Error', '', '', '', '', det);
    return { ok: false, mensaje: 'Error: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── BÚSQUEDA DEL ARCHIVO POR NOMBRE EN LA CARPETA ──────────────────────────
// Compara el nombre sin extensión y sin distinguir mayúsculas («Emergencias.xlsx»
// también encuentra «Emergencias» si lo convierten a Google Sheet). Ignora la papelera.
function buscarArchivo_(idCarpeta, nombre) {
  var carpeta;
  try {
    carpeta = DriveApp.getFolderById(idCarpeta);
  } catch (e) {
    throw new Error('No se pudo abrir la carpeta de origen. Revise el ID y que la cuenta OGAME tenga acceso.');
  }
  var base = function (n) { return String(n).replace(/\.(xlsx|xls|xlsm)$/i, '').replace(/\s+/g, ' ').trim().toLowerCase(); };
  var buscado = base(nombre), hallados = [], it = carpeta.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (!f.isTrashed() && base(f.getName()) === buscado) hallados.push(f);
  }
  if (!hallados.length) {
    throw new Error('No se encontró «' + nombre + '» en la carpeta «' + carpeta.getName() +
                    '». No se actualizó «Datos»; el Hub sigue con la última carga.');
  }
  hallados.sort(function (a, b) { return b.getLastUpdated() - a.getLastUpdated(); });
  var aviso = hallados.length > 1
    ? 'Aviso: hay ' + hallados.length + ' archivos llamados «' + nombre + '» en la carpeta de origen; se usó el modificado más recientemente (' +
      Utilities.formatDate(hallados[0].getLastUpdated(), EMG.ZONA, 'dd/MM/yyyy HH:mm') + ').'
    : '';
  return { id: hallados[0].getId(), url: hallados[0].getUrl(), aviso: aviso };
}

// ── LECTURA DE LA FUENTE ───────────────────────────────────────────────────
// Devuelve { valores, nombre, modificado }. Si es Excel, lo convierte a una copia
// temporal de Google Sheet (en la carpeta del Consolidado) y la envía a la papelera.
function leerFuente_(id, pestana) {
  var archivo;
  try {
    archivo = DriveApp.getFileById(id);
  } catch (e) {
    throw new Error('No se pudo abrir el archivo de origen. Revise el ID y que la cuenta OGAME tenga acceso.');
  }
  var nombre = archivo.getName(), modificado = archivo.getLastUpdated();
  var tipo = archivo.getMimeType(), libro, idTemporal = null;
  try {
    if (tipo === MimeType.GOOGLE_SHEETS) {
      libro = SpreadsheetApp.openById(id);
    } else if (/spreadsheetml|ms-excel/.test(tipo)) {
      if (typeof Drive === 'undefined') {
        throw new Error('El origen es un Excel: active el servicio avanzado «Drive API» en Apps Script (Servicios → + → Drive API).');
      }
      var carpeta = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
      var recurso = { name: 'TEMP – ' + nombre + ' (conversión automática)', mimeType: MimeType.GOOGLE_SHEETS };
      if (carpeta.hasNext()) recurso.parents = [carpeta.next().getId()];
      idTemporal = Drive.Files.copy(recurso, id, { supportsAllDrives: true }).id;
      libro = SpreadsheetApp.openById(idTemporal);
    } else {
      throw new Error('El archivo de origen no es un Google Sheet ni un Excel (' + tipo + ').');
    }
    var hoja = libro.getSheetByName(pestana);
    if (!hoja) throw new Error('El archivo de origen no tiene la pestaña «' + pestana + '».');
    // getValues: las fechas reales llegan como fecha y las de texto (dd/mm/aaaa,
    // como vienen hoy en el Excel) se interpretan después en aFecha_.
    var valores = hoja.getDataRange().getValues();
    return { valores: valores, nombre: nombre, modificado: modificado, version: versionArchivo_(id) };
  } finally {
    if (idTemporal) { try { DriveApp.getFileById(idTemporal).setTrashed(true); } catch (e) {} }
  }
}

// Versión del archivo en Drive (número de versión y fecha de última modificación)
function versionArchivo_(id) {
  try {
    if (typeof Drive === 'undefined') return null;
    var f = Drive.Files.get(id, { fields: 'version,modifiedTime', supportsAllDrives: true });
    return { numero: f.version, modificado: f.modifiedTime ? new Date(f.modifiedTime) : null };
  } catch (e) { return null; }
}

// ── CORREOS ────────────────────────────────────────────────────────────────
function textoArchivo_(hallado, fuente) {
  if (!fuente) return '';
  var v = fuente.version, partes = [fuente.nombre];
  if (v && v.numero) partes.push('versión ' + v.numero);
  var mod = (v && v.modificado) || fuente.modificado;
  if (mod) partes.push('modificado el ' + Utilities.formatDate(mod, EMG.ZONA, 'dd/MM/yyyy HH:mm'));
  return partes.join(' · ');
}

function enviarCorreoCalidad_(destino, ahora, hallado, fuente, obs) {
  var cuando = Utilities.formatDate(ahora, EMG.ZONA, 'dd/MM/yyyy HH:mm');
  var esc = function (t) { return String(t === null || t === undefined ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var th = 'style="background:#0055A5;color:#fff;text-align:left;padding:6px 8px;font-size:12px"';
  var td = 'style="border-bottom:1px solid #D5DDEA;padding:6px 8px;font-size:12px;vertical-align:top"';
  var filas = obs.map(function (o) {
    return '<tr><td ' + td + '>' + esc(o[0]) + '</td><td ' + td + '>' + esc(o[5]) + '</td><td ' + td + '>' + esc(o[6]) + '</td><td ' + td + '>' + esc(o[7]) +
           '</td><td ' + td + '><b>' + esc(o[1]) + '</b></td><td ' + td + '>' + esc(o[2]) + '</td><td ' + td + '>' + (o[3] === '' ? '(vacío)' : esc(o[3])) + '</td></tr>';
  }).join('');
  var archivo = textoArchivo_(hallado, fuente);
  var html = '<div style="font-family:Arial,sans-serif;font-size:13px;color:#1a1a1a">' +
    '<p><b>Descarga de la información:</b> ' + cuando + '<br><b>Archivo:</b> ' +
    (hallado && hallado.url ? '<a href="' + hallado.url + '">' + esc(archivo) + '</a>' : esc(archivo)) + '</p>' +
    '<p><b>' + obs.length + (obs.length === 1 ? ' observación' : ' observaciones') + ' de calidad:</b></p>' +
    '<table style="border-collapse:collapse"><tr><th ' + th + '>Código</th><th ' + th + '>Departamento</th><th ' + th + '>Distrito</th><th ' + th + '>Vía</th>' +
    '<th ' + th + '>Inconsistencia</th><th ' + th + '>Campo</th><th ' + th + '>Valor en la fuente</th></tr>' + filas + '</table>' +
    '<p style="color:#5A6472;font-size:11px">Correo automático del Consolidado de emergencias viales (OGAME). Los datos se muestran en el Hub tal como vienen de la fuente; estas observaciones deben corregirse en el archivo de origen.</p></div>';
  var texto = 'Descarga de la información: ' + cuando + '\nArchivo: ' + archivo + '\n\n' +
    obs.map(function (o) { return o[0] + ' | ' + o[5] + ' | ' + o[6] + ' | ' + o[7] + ' | ' + o[1] + ' | ' + o[2] + ': ' + (o[3] === '' ? '(vacío)' : o[3]); }).join('\n');
  MailApp.sendEmail({ to: destino, subject: 'Emergencias viales: ' + obs.length + (obs.length === 1 ? ' observación' : ' observaciones') + ' de calidad (' + cuando + ')',
                      htmlBody: html, body: texto, name: 'Consolidado de emergencias viales – OGAME' });
}

function enviarCorreoError_(destino, ahora, hallado, fuente, mensaje) {
  var cuando = Utilities.formatDate(ahora, EMG.ZONA, 'dd/MM/yyyy HH:mm');
  var archivo = textoArchivo_(hallado, fuente);
  var texto = 'La carga de las ' + cuando + ' no se completó.\n\nMotivo: ' + mensaje + (archivo ? '\nArchivo: ' + archivo : '') +
              '\n\nEl Hub sigue mostrando la última carga correcta.';
  MailApp.sendEmail({ to: destino, subject: 'Emergencias viales: la carga no se completó (' + cuando + ')', body: texto, name: 'Consolidado de emergencias viales – OGAME' });
}

// ── LECTURA DE CONFIGURACIÓN ───────────────────────────────────────────────
function leerConfig_() {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_CONFIG);
  var v = h.getDataRange().getValues();
  var mapa = {}, priorizados = [], enLista = false;
  v.forEach(function (f) {
    var a = String(f[0] || '').trim();
    if (!a) return;
    if (a === 'Departamentos priorizados') { enLista = true; return; }
    if (enLista) priorizados.push(a.toUpperCase());
    else mapa[a] = f[1];
  });
  // Una o varias horas separadas por coma (p. ej. «16:30, 00:00»); por defecto 16:30
  var hora = mapa['Hora de actualización automática'], horas = [];
  if (hora instanceof Date) horas.push({ h: hora.getHours(), m: hora.getMinutes() });
  else horas = leerHoras_(hora);
  if (!horas.length) horas.push({ h: 16, m: 30 });
  var hh = horas[0].h, mm = horas[0].m;
  return {
    carpetaOrigen: String(mapa['Carpeta de origen (ID)'] || '').trim(),
    nombreOrigen: String(mapa['Nombre del archivo de origen'] || '').trim(),
    pestanaOrigen: String(mapa['Pestaña de origen'] || '').trim(),
    hora: hh, minuto: mm, horas: horas,
    plazo: Number(mapa['Plazo de atención por defecto (días)']) || 2,
    inicioPeriodo: aFecha_(mapa['Inicio del periodo por defecto']),
    nombrePeriodo: String(mapa['Nombre del periodo por defecto'] || '').trim(),
    notaPeriodo: String(mapa['Nota del inicio del periodo'] || '').trim(),
    umbralDias: Number(mapa['Días sin resolver para resaltar']) || 30,
    correoCalidad: String(mapa['Correo para observaciones de calidad'] || '').trim(),
    priorizados: priorizados
  };
}

// ── ESCRITURA ──────────────────────────────────────────────────────────────
function escribirDatos_(cab, filas) {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_DATOS);
  // Hoja limpia (contenido, formatos y validaciones) antes de escribir.
  h.clear();
  h.getDataRange().clearDataValidations();
  var necesarias = filas.length + 1;
  if (h.getMaxRows() < necesarias) h.insertRowsAfter(h.getMaxRows(), necesarias - h.getMaxRows());
  if (h.getMaxColumns() < cab.length) h.insertColumnsAfter(h.getMaxColumns(), cab.length - h.getMaxColumns());

  // Las fechas se graban como número de fecha (serial de hoja de cálculo), no como objeto Date.
  var colsFecha = EMG.COLUMNAS_FECHA.map(function (c) { return cab.indexOf(c); }).filter(function (i) { return i >= 0; });
  var esperadas = 0;
  var salida = filas.map(function (f) {
    return f.map(function (v, i) {
      if (colsFecha.indexOf(i) >= 0 && v instanceof Date && !isNaN(v.getTime())) { esperadas++; return serialFecha_(v); }
      return v;
    });
  });

  h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
  if (salida.length) h.getRange(2, 1, salida.length, cab.length).setValues(salida);
  colsFecha.forEach(function (i) {
    h.getRange(2, i + 1, Math.max(salida.length, 1), 1).setNumberFormat('dd/mm/yyyy');
  });
  h.setFrozenRows(1);
  SpreadsheetApp.flush();

  // Verificación: deben quedar grabadas todas las fechas que se leyeron.
  var grabadas = 0;
  colsFecha.forEach(function (i) {
    if (!salida.length) return;
    h.getRange(2, i + 1, salida.length, 1).getValues().forEach(function (x) {
      if (x[0] instanceof Date || typeof x[0] === 'number') grabadas++;
    });
  });
  if (grabadas !== esperadas) {
    throw new Error('Se leyeron ' + esperadas + ' fechas pero solo quedaron grabadas ' + grabadas +
                    ' en «Datos». La carga no se dio por buena; se reintentará en la siguiente ejecución.');
  }
}

// Número de fecha de hoja de cálculo (días desde el 30/12/1899) del día calendario de la fecha.
function serialFecha_(d) {
  var y = +Utilities.formatDate(d, EMG.ZONA, 'yyyy'), m = +Utilities.formatDate(d, EMG.ZONA, 'MM'), dd = +Utilities.formatDate(d, EMG.ZONA, 'dd');
  return (Date.UTC(y, m - 1, dd) - Date.UTC(1899, 11, 30)) / 864e5;
}

function escribirEstado_(e) {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_ESTADO);
  if (e.actualizados) h.getRange('B2').setValue(e.actualizados).setNumberFormat('dd/mm/yyyy hh:mm');
  h.getRange('B3').setValue(e.verificacion).setNumberFormat('dd/mm/yyyy hh:mm');
  h.getRange('B4').setValue(e.resultado);
  if (e.filas !== undefined) h.getRange('B5').setValue(e.filas);
  if (e.origen) h.getRange('B6').setValue(e.origen);
}

function escribirCalidad_(obs) {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_CALIDAD);
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 5).clearContent();
  if (!obs.length) return;
  if (h.getMaxRows() < obs.length + 1) h.insertRowsAfter(h.getMaxRows(), obs.length + 1 - h.getMaxRows());
  h.getRange(2, 1, obs.length, 5).setValues(obs.map(function (o) { return o.slice(0, 5); }));
}

function registrarLog_(origen, resultado, filas, nuevos, cambios, calidad, detalle) {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_LOG);
  h.appendRow([new Date(), origen, resultado, filas, nuevos, cambios, calidad, detalle]);
}

function estadosPrevios_() {
  var h = SpreadsheetApp.getActive().getSheetByName(EMG.HOJA_DATOS);
  var m = {};
  if (h.getLastRow() < 2) return m;
  var v = h.getDataRange().getValues();
  var c = v[0].map(String), iC = c.indexOf('CODIGO_REPORTE'), iE = c.indexOf('ESTADO_ACTUAL');
  if (iC < 0 || iE < 0) return m;
  for (var r = 1; r < v.length; r++) m[String(v[r][iC])] = String(v[r][iE]).toUpperCase();
  return m;
}

// ── CALIDAD (se reporta, no se corrige) ────────────────────────────────────
function revisarCalidad_(cab, idx, filas, ahora) {
  var obs = [], vistos = {};
  var hoy = new Date(ahora); hoy.setHours(23, 59, 59, 999);
  var actual = {};
  var add = function (cod, txt, campo, valor) {
    obs.push([cod, txt, campo, valor instanceof Date ? fmt_(valor) : (valor === null ? '' : valor), ahora,
              actual.dep || '', actual.dis || '', actual.via || '']);
  };
  filas.forEach(function (f) {
    actual = { dep: f[idx.DEPARTEMENTO], dis: f[idx.DISTRITO], via: f[idx.RED_AFECTADA] };
    var cod = String(f[idx.CODIGO_REPORTE] || '');
    var fe = f[idx.FECHA], fc = f[idx.FECHA_CIERRE];
    var ei = f[idx.ESTADO_INICIAL], ea = f[idx.ESTADO_ACTUAL];
    var lat = f[idx.LATITUD], lon = f[idx.LONGITUD];

    if (!cod) add('(sin código)', 'Fila sin código de reporte', 'CODIGO_REPORTE', '');
    else if (vistos[cod]) add(cod, 'Código repetido', 'CODIGO_REPORTE', cod);
    vistos[cod] = true;

    if (!(fe instanceof Date)) add(cod, 'Fecha del evento vacía o no válida', 'FECHA', fe);
    else if (fe > hoy) add(cod, 'Fecha del evento futura', 'FECHA', fe);

    if (fc !== '' && fc !== null && !(fc instanceof Date)) add(cod, 'Fecha de cierre no válida', 'FECHA_CIERRE', fc);
    if (fc instanceof Date) {
      if (fc > hoy) add(cod, 'Fecha de cierre futura', 'FECHA_CIERRE', fc);
      if (fe instanceof Date && fc < fe) add(cod, 'Fecha de cierre anterior a la fecha del evento', 'FECHA_CIERRE', fc);
    }

    if (EMG.ESTADOS_VALIDOS.indexOf(ea) < 0) add(cod, 'Estado actual fuera de la lista (INTERRUMPIDO, RESTRINGIDO, NORMAL)', 'ESTADO_ACTUAL', ea);
    if (EMG.ESTADOS_VALIDOS.indexOf(ei) < 0) add(cod, 'Estado inicial fuera de la lista (INTERRUMPIDO, RESTRINGIDO, NORMAL)', 'ESTADO_INICIAL', ei);
    else if (ei === 'NORMAL') add(cod, '¿Es correcto que una emergencia inicie con estado NORMAL?', 'ESTADO_INICIAL', ei);   // consulta, no error evidente

    if (ea === 'NORMAL' && !(fc instanceof Date)) add(cod, 'Estado NORMAL sin fecha de cierre', 'FECHA_CIERRE', '');
    if ((ea === 'RESTRINGIDO' || ea === 'INTERRUMPIDO') && fc instanceof Date) add(cod, 'Emergencia sin resolver (restringida o interrumpida) con fecha de cierre', 'FECHA_CIERRE', fc);

    if (!f[idx.DEPARTEMENTO]) add(cod, 'Departamento vacío', 'DEPARTEMENTO', '');

    if (typeof lat !== 'number' || typeof lon !== 'number') add(cod, 'Coordenadas vacías o no numéricas', 'LATITUD / LONGITUD', String(lat) + ' / ' + String(lon));
    else if (lat < EMG.LAT_MIN || lat > EMG.LAT_MAX || lon < EMG.LON_MIN || lon > EMG.LON_MAX)
      add(cod, 'Coordenadas fuera del Perú', 'LATITUD / LONGITUD', lat + ' / ' + lon);
  });
  return obs;
}

// ── INDICADORES DE LA PORTADA DEL HUB ──────────────────────────────────────
// Día calendario en Lima como número de días (para restar fechas sin problemas de hora)
function diaNum_(d) {
  return Date.UTC(+Utilities.formatDate(d, EMG.ZONA, 'yyyy'), +Utilities.formatDate(d, EMG.ZONA, 'MM') - 1,
                  +Utilities.formatDate(d, EMG.ZONA, 'dd')) / 864e5;
}
// Mismo criterio que el módulo del Hub: ocurridas entre el inicio del periodo y la fecha de los datos;
// sin resolver = estado actual distinto de NORMAL; días sin resolver contados hasta la fecha de los datos.
function calcularKpis_(idx, filas, cfg, fDatos) {
  var hasta = diaNum_(fDatos);
  var ini = cfg.inicioPeriodo instanceof Date ? cfg.inicioPeriodo : new Date(+Utilities.formatDate(fDatos, EMG.ZONA, 'yyyy'), 0, 1, 12);
  var desde = diaNum_(ini), U = cfg.umbralDias;
  var n = 0, pe = 0, interr = 0, largas = 0;
  filas.forEach(function (f) {
    var fe = f[idx.FECHA];
    if (!(fe instanceof Date)) return;
    var d = diaNum_(fe);
    if (d < desde || d > hasta) return;
    n++;
    var est = String(f[idx.ESTADO_ACTUAL] || '').trim();
    if (est === 'NORMAL') return;
    pe++;
    if (est === 'INTERRUMPIDO') interr++;
    if (hasta - d > U) largas++;
  });
  var dm = Utilities.formatDate(ini, EMG.ZONA, 'dd/MM');
  return [
    { variable: cfg.inicioPeriodo instanceof Date && cfg.nombrePeriodo ? 'Emergencias desde el inicio del ' + cfg.nombrePeriodo + ' (' + dm + ')' : 'Emergencias desde el ' + dm,
      valor: n, unidad: 'Número', icono: 'emergencia-vial.png' },
    { variable: 'Sin resolver', valor: pe, unidad: 'Número', icono: 'ALERTA.png' },
    { variable: 'Tramos interrumpidos', valor: interr, unidad: 'Número', icono: 'via-interrumpida.png' },
    { variable: 'Más de ' + U + ' días sin resolver', valor: largas, unidad: 'Número', icono: 'reloj.png' }
  ];
}
// Escribe la sección en KPIS (Sección | Periodicidad | Corte | Variable | Valor | Unidad | Icono | Celda).
// Los indicadores se escriben por orden dentro de la sección (así un cambio de texto, p. ej. del umbral,
// no duplica filas); si faltan filas se insertan; no borra filas de otras secciones.
function actualizarKpisHub_(kpis, fDatos) {
  var corte = Utilities.formatDate(fDatos, EMG.ZONA, 'dd') + '-' + MESES_KPI[+Utilities.formatDate(fDatos, EMG.ZONA, 'M') - 1] + '-' +
              Utilities.formatDate(fDatos, EMG.ZONA, 'yy');
  var h = SpreadsheetApp.openById(KPIS_HUB.ID).getSheetByName(KPIS_HUB.PESTANA);
  if (!h) throw new Error('No existe la pestaña ' + KPIS_HUB.PESTANA + ' en la hoja de configuración del Hub');
  var vals = h.getDataRange().getDisplayValues();
  var ini = -1, fin = vals.length;
  for (var r = 0; r < vals.length; r++) {
    var sec = String(vals[r][0] || '').trim();
    if (ini < 0 && sec === KPIS_HUB.SECCION) { ini = r; continue; }
    if (ini >= 0 && sec) { fin = r; break; }
  }
  var filas = kpis.map(function (k, i) {
    return [i === 0 ? KPIS_HUB.SECCION : '', i === 0 ? KPIS_HUB.PERIODICIDAD : '', i === 0 ? corte : '', k.variable, k.valor, k.unidad, k.icono];
  });
  if (ini < 0) {   // la sección no existe: se agrega al final
    h.getRange(h.getLastRow() + 1, 1, filas.length, 7).setValues(filas);
    return;
  }
  var ultima = fin;   // fila (base 0) después de la última con contenido de la sección
  for (var r2 = fin - 1; r2 > ini && !vals[r2].join('').trim(); r2--) ultima = r2;
  var existentes = ultima - ini;
  if (existentes < filas.length) h.insertRowsAfter(ultima, filas.length - existentes);
  h.getRange(ini + 1, 2, 1, 2).setValues([[KPIS_HUB.PERIODICIDAD, corte]]);
  h.getRange(ini + 1, 4, filas.length, 4).setValues(filas.map(function (f) { return f.slice(3); }));
}

// ── PUBLICACIÓN PARA EL HUB ────────────────────────────────────────────────
function doGet() {
  var ss = SpreadsheetApp.getActive();
  var cfg = leerConfig_();
  var est = ss.getSheetByName(EMG.HOJA_ESTADO).getRange('B2:B6').getValues();
  var datos = [];
  var h = ss.getSheetByName(EMG.HOJA_DATOS);
  if (h.getLastRow() > 1) {
    var v = h.getDataRange().getValues();
    var cab = v[0].map(String);
    var pos = EMG.COLUMNAS_HUB.map(function (c) { return cab.indexOf(c); });
    for (var r = 1; r < v.length; r++) {
      var o = {};
      EMG.COLUMNAS_HUB.forEach(function (c, i) {
        var x = pos[i] < 0 ? '' : v[r][pos[i]];
        o[c] = x instanceof Date ? iso_(x) : x;
      });
      datos.push(o);
    }
  }
  var calidad = Math.max(ss.getSheetByName(EMG.HOJA_CALIDAD).getLastRow() - 1, 0);
  var salida = {
    estado: {
      datosActualizadosAl: est[0][0] instanceof Date ? isoHora_(est[0][0]) : '',
      ultimaVerificacion: est[1][0] instanceof Date ? isoHora_(est[1][0]) : '',
      resultado: String(est[2][0] || ''),
      filas: est[3][0]
    },
    configuracion: {
      plazoDias: cfg.plazo,
      inicioPeriodo: cfg.inicioPeriodo instanceof Date ? iso_(cfg.inicioPeriodo) : '',
      nombrePeriodo: cfg.nombrePeriodo,
      notaPeriodo: cfg.notaPeriodo,
      umbralDias: cfg.umbralDias,
      departamentosPriorizados: cfg.priorizados
    },
    observacionesCalidad: calidad,
    datos: datos
  };
  return ContentService.createTextOutput(JSON.stringify(salida))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── UTILIDADES ─────────────────────────────────────────────────────────────
// Fechas de texto: se asume día/mes/año (formato peruano) o año-mes-día.
function aFecha_(v) {
  if (v instanceof Date) return v;
  if (v === '' || v === null || v === undefined) return '';
  var s = String(v).trim(), m;
  // Al mediodía, para que el día calendario no cambie con la zona horaria.
  if ((m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1], 12);
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return new Date(+m[1], +m[2] - 1, +m[3], 12);
  return s; // se deja tal cual y se reporta en Calidad
}

function aNumero_(v) {
  if (typeof v === 'number') return v;
  var s = String(v || '').trim().replace(',', '.');
  if (s === '') return '';
  var n = Number(s);
  return isNaN(n) ? String(v) : n;
}

function huella_(cab, filas) {
  var txt = JSON.stringify([cab, filas.map(function (f) {
    return f.map(function (x) { return x instanceof Date ? x.getTime() : x; });
  })]);
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, txt, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(d);
}

function iso_(d) { return Utilities.formatDate(d, EMG.ZONA, 'yyyy-MM-dd'); }
function isoHora_(d) { return Utilities.formatDate(d, EMG.ZONA, "yyyy-MM-dd'T'HH:mm"); }
function fmt_(d) { return Utilities.formatDate(d, EMG.ZONA, 'dd/MM/yyyy'); }
function pad_(n) { return (n < 10 ? '0' : '') + n; }
