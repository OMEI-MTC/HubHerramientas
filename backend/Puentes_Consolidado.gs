/**
 * ═══════════════════════════════════════════════════════════════════════════
 * PUENTES DEL MTC — Inventario nacional unificado (OGAME)          versión 2
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * CÓMO FUNCIONA
 *   1. El inventario llega en UN solo Excel que unifica las tres fuentes (PVN, DGPPT y PVD),
 *      con las columnas: Departamento, N°, Nombre del puente, Longitud (m), Tipo, Condición,
 *      Situación, Responsable y Unidad Reportante.
 *   2. Se deja, tal como llegó, en la subcarpeta del Drive:
 *        Puentes – Fuentes / Inventario unificado
 *   3. En esta hoja: menú Puentes → Actualizar inventario desde Drive.
 *   4. El script toma el archivo más reciente de esa subcarpeta, lo normaliza (departamentos,
 *      mayúsculas, guiones, longitudes con coma) y reescribe la pestaña "Inventario".
 *   5. La pestaña "Control" registra fecha, archivo, puentes leídos por unidad y observaciones.
 *      Si el archivo no se puede leer, la pestaña "Inventario" NO se modifica.
 *
 * NORMALIZACIÓN
 *   · Departamento: los 25 departamentos con su escritura oficial (PIURA, Piura → Piura).
 *     Vacío o "-" → "Sin departamento". Varios separados por coma → "Huancavelica / Ayacucho".
 *   · Condición: Bueno, Regular, Malo, Crítico; vacío o "-" → "Sin dato", salvo los puentes En estudio o
 *     En ejecución, que van como "No corresponde" (no se mezclan con los que no tienen dato).
 *   · Tipo: Definitivo, Temporal, Obras de drenaje, Artesanal, Modular; vacío o "-" → "Sin dato".
 *   · Situación: ESTUDIO → En estudio; EJECUCION → En ejecución; vacío o "-" → "Sin dato".
 *   · Longitud: número con punto decimal ("241,00" → "241"); "-" → vacío.
 *   · Observaciones de la carga (columna por puente): sin departamento, sin tipo, sin condición,
 *     sin longitud. Los puentes con el mismo nombre (y longitud) en una misma unidad y departamento se
 *     marcan como "Registrado por separado": la unidad los reporta como registros independientes
 *     (p. ej. dos calzadas o una misma progresiva) y se cuentan por separado. Los valores no reconocidos
 *     se conservan y se avisan en Control.
 *
 * ESTADO SITUACIONAL POR CORTES — solo para los puentes en condición Mala o Crítica
 *   · Usuarios: los de la pestaña Accesos de la Hoja de Ruta (ver ACCESOS). Registran los "Registrador"
 *     de los órganos PVN, PVD y DGPPT (cada uno ve solo sus puentes malos o críticos); los usuarios
 *     "OGAME" ven todos. La contraseña se verifica aquí: la página nunca recibe la pestaña Accesos.
 *     Sesión de 6 horas (token en la caché del script).
 *   · Pestaña "Cortes": un usuario OGAME abre el corte ingresando solo el plazo de actualización, que es la
 *     fecha de corte (desde el 21-dic-2026); la apertura es el día en que se abre. Solo con
 *     un corte abierto las unidades registran (en la tabla o con la plantilla); lo registrado queda en
 *     "Estado del corte en curso" (por publicar). OGAME revisa y puede corregir un texto.
 *   · Publicar el corte (OGAME): lo registrado pasa a "Estado situacional" (publicado) con su "Fecha de
 *     corte"; el publicado anterior pasa a "Estado situacional anterior"; lo no actualizado conserva su
 *     último estado. Se copia a "Histórico de estados", se cierra el corte y se actualizan los
 *     indicadores de la portada. Se puede publicar aunque no se hayan actualizado todos.
 *   · Columnas al final de Inventario: Clave, Estado situacional, Fecha de actualización, Actualizado por,
 *     Estado situacional anterior, Fecha de corte (publicado) y Estado del corte en curso, Registrado el,
 *     Registrado por (por publicar).
 *   Clave del puente = unidad reportante + departamento + nombre + longitud (con #2, #3 si se repite).
 *   Al recargar el inventario:
 *     · los puentes que siguen conservan su estado (misma clave o, si no, mismo nombre en la misma
 *       unidad y departamento cuando es el único candidato);
 *     · los nuevos entran sin estado; los que ya no vienen se copian a "Eliminados en la última carga";
 *     · si coincide menos de la mitad de los puentes, la pestaña no se modifica.
 *   PRIMERA CARGA: si la pestaña "Inventario" no existe, se crea y todos los puentes empiezan sin estado
 *   situacional (no se recupera nada de versiones anteriores).
 *
 * INDICADORES DE LA PORTADA DEL HUB (automáticos)
 *   Después de cada carga del inventario y de cada publicación de corte, el script escribe en la hoja
 *   "Configuración Hub OMEI" › pestaña KPIS, sección "Puentes MTC": Puentes en operación, Malo o crítico,
 *   En estudio o ejecución y Malo o crítico con estado situacional ("n de m"), y el corte (fecha del día).
 *   Si la sección no existe, la agrega al final de la pestaña. Solo cambia las columnas Corte y Valor
 *   de esas filas (Periodicidad, Unidad, Icono y Celda se pueden editar a mano).
 *   La primera vez, Google pide autorizar el acceso a esa hoja.
 *
 * PUBLICACIÓN
 *   · El Hub lee las pestañas "Inventario" y "Control" publicadas en la web (CSV): Archivo →
 *     Compartir → Publicar en la web; el número gid de cada pestaña se pone en puentes.html.
 *   · El Hub guarda los estados con la aplicación web de este script. Tras cambiar el código:
 *     Implementar → Gestionar implementaciones → editar → Nueva versión (no "Nueva implementación").
 *
 * REQUISITO: servicio avanzado "Drive API" activado (Servicios → + → Drive API), para leer Excel.
 */

// ── CONFIGURACIÓN ──────────────────────────────────────────────────────────
// ID de la carpeta "Puentes – Fuentes" (la parte de la URL después de /folders/)
var CARPETA_FUENTES_ID = '11b2cDDj6yGQAbCvSbp6Euvi4V10KFXEt';
var SUBCARPETA = 'Inventario unificado';
var PESTANA = 'Inventario';
var PESTANA_CONTROL = 'Control';
var PESTANA_ELIMINADOS = 'Eliminados en la última carga';
var UNIDADES = ['PVN', 'DGPPT', 'PVD'];
var MIN_COINCIDENCIA = 0.5;   // protección: si coincide menos de la mitad, no se actualiza
var TZ = 'America/Lima';
var PRIORIDAD = ['Malo', 'Crítico'];   // condiciones con registro de estado situacional
// Indicadores de la portada del Hub (hoja "Configuración Hub OMEI", pestaña KPIS)
var CONFIG_HUB_ID = '1o9a-eKu8FqNb-OcsihkGDkBFQpnhXOgPXhpI61vadJA';
var KPIS_PESTANA = 'KPIS';
var KPIS_SECCION = 'Puentes MTC';
var KPIS_PERIODICIDAD = 'Mensual';

// Columnas de la pestaña Inventario (el Hub las lee por nombre)
var CAB_INVENTARIO = ['N°', 'Unidad reportante', 'Responsable', 'Departamento', 'Nombre del puente',
  'Longitud (m)', 'Tipo', 'Condición', 'Situación', 'Observaciones de la carga'];
var COL_CLAVE = 'Clave';
var COLS_ESTADO = ['Estado situacional', 'Fecha de actualización', 'Actualizado por', 'Estado situacional anterior',
  'Fecha de corte', 'Estado del corte en curso', 'Registrado el', 'Registrado por'];
var E_ = { pub: 0, fecha: 1, autor: 2, ant: 3, corte: 4, borr: 5, regEl: 6, regPor: 7 };   // posición en COLS_ESTADO

// ── ACCESOS (usuarios del registro) ─────────────────────────────────────────
// Hoy: pestaña "Accesos" del Sheet de la Hoja de Ruta (Órgano | Contraseña | Usuario | Tipo de Usuario).
// Al unificar los accesos del Hub: en Configuración del proyecto → Propiedades del script, poner
// ACCESOS_FUENTE = PILOTO y ACCESOS_ID = id del Sheet «Accesos del Hub OGAME» (pestañas Usuarios y
// Permisos; en Permisos, la columna "Puentes MTC" con las funciones Registrar / Gestionar corte / Administrar;
// se aceptan también los nombres anteriores Abrir corte / Publicar).
var ACCESOS_HR = { id: '1Bjp130MWeO7sQx-EzrXh_hOs8GlGc2qg9Kq17WNLdcY', pestana: 'Accesos' };
var ACCESOS_MODULO = 'Puentes MTC';
var PESTANA_CORTES = 'Cortes';
var PESTANA_HISTORICO = 'Histórico de estados';
var HORAS_SESION = 6;
// Ingreso con la sesión del Hub (etapa 3 del ingreso único, 21-dic-2026). Propiedades del script:
//   MODO_ACCESO = HUB      → «Edición Mensual» entra con la sesión del Hub (sin pedir contraseña).
//                            Cualquier otro valor (o vacío) → ingreso anterior con usuario y contraseña.
//   HUB_SECRETO            → el mismo valor del Apps Script «Acceso al Hub».
//   ACCESOS_ID             → id del Sheet «Accesos del Hub OGAME (piloto)» (Usuarios y Permisos).
// Permisos (columna «Puentes MTC»): Registrar → registra; Gestionar corte → abre, corrige y publica el corte;
// Administrar → todo. Todo dentro del «Alcance de edición»: Propia (su unidad; un órgano → sus unidades),
// Todas, Asignadas (Puentes no tiene asignaciones: con «Edita sin asignación» = SI son todas), Ninguno.
var ORGANO_DE_UNIDAD = { PVN: 'VMT', PVD: 'VMT', DGPPT: 'VMT' };

// ── MENÚ ───────────────────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Puentes')
    .addItem('Actualizar inventario desde Drive', 'actualizarInventario')
    .addToUi();
}

function actualizarInventario() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);   // evita que una carga y un registro desde el Hub escriban a la vez
  var reg;
  try { reg = procesar_(); } finally { lock.releaseLock(); }
  SpreadsheetApp.getUi().alert('Resultado de la actualización',
    reg.resultado === 'Actualizado' ? reg.puentes + ' puentes (' + reg.porUnidad + ')\n\n' + reg.avisos : reg.resultado,
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function procesar_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var reg = { archivo: '', modificado: '', hoja: '', puentes: 0, porUnidad: '', avisos: '', resultado: '' };
  try {
    var archivo = archivoMasReciente_(DriveApp.getFolderById(CARPETA_FUENTES_ID), SUBCARPETA);
    reg.archivo = archivo.getName();
    reg.modificado = Utilities.formatDate(archivo.getLastUpdated(), TZ, 'dd/MM/yyyy HH:mm');
    var hojas = leerHojas_(archivo), mejor = null, error = '';
    // se usa la hoja del archivo que produce más puentes válidos (el resumen por departamento no califica)
    Object.keys(hojas).forEach(function (nombre) {
      var r = leerInventario(hojas[nombre]);
      if (r.ok && (!mejor || r.filas.length > mejor.r.filas.length)) mejor = { nombre: nombre, r: r };
      if (!r.ok && !error) error = nombre + ': ' + r.error;
    });
    if (!mejor) throw new Error(error || 'No se encontró una hoja con el formato esperado');
    var res = escribirConEstado_(ss, mejor.r.filas);
    reg.hoja = mejor.nombre;
    reg.puentes = mejor.r.filas.length;
    reg.porUnidad = mejor.r.porUnidad;
    reg.avisos = [res.resumen].concat(mejor.r.avisos).join(' · ');
    reg.resultado = 'Actualizado';
    try { actualizarKpisHub_(ss); } catch (e) { reg.avisos += ' · Indicadores del Hub NO actualizados: ' + e.message; }
  } catch (e) {
    reg.resultado = 'NO actualizado: ' + e.message;
  }
  registrarControl_(ss, reg);
  return reg;
}

function archivoMasReciente_(raiz, nombreSub) {
  var subs = raiz.getFoldersByName(nombreSub);
  if (!subs.hasNext()) throw new Error('No existe la subcarpeta "' + nombreSub + '" en "Puentes – Fuentes"');
  var it = subs.next().getFiles(), mejor = null;
  while (it.hasNext()) {
    var f = it.next(), tipo = f.getMimeType(), nombre = f.getName().toLowerCase();
    var esHoja = tipo === MimeType.GOOGLE_SHEETS || /\.(xlsx|xlsm|xls)$/.test(nombre);
    if (esHoja && (!mejor || f.getLastUpdated() > mejor.getLastUpdated())) mejor = f;
  }
  if (!mejor) throw new Error('No hay archivos Excel en la subcarpeta "' + nombreSub + '"');
  return mejor;
}

// Devuelve { nombreHoja: [[textos]] }. Los Excel se convierten a una copia temporal de Google Sheets.
function leerHojas_(archivo) {
  var temporal = null, id = archivo.getId();
  if (archivo.getMimeType() !== MimeType.GOOGLE_SHEETS) {
    temporal = Drive.Files.create({ name: 'tmp_puentes_' + archivo.getName(), mimeType: MimeType.GOOGLE_SHEETS }, archivo.getBlob());
    id = temporal.id;
  }
  try {
    var salida = {};
    SpreadsheetApp.openById(id).getSheets().forEach(function (h) {
      if (h.getLastRow() > 1) salida[h.getName()] = h.getDataRange().getDisplayValues();
    });
    return salida;
  } finally {
    if (temporal) DriveApp.getFileById(temporal.id).setTrashed(true);
  }
}

// ── ESCRITURA CONSERVANDO EL ESTADO SITUACIONAL ────────────────────────────
function completarEstado_(a) { a = (a || []).slice(0, COLS_ESTADO.length); while (a.length < COLS_ESTADO.length) a.push(''); return a; }
function tieneEstado_(e) { return e.some(function (x) { return String(x || '').trim(); }); }

// Lee la pestaña Inventario actual: [{ datos, clave, estado }]
function leerPrevio_(h) {
  if (!h || h.getLastRow() < 2) return [];
  var vals = h.getDataRange().getDisplayValues(), cab = vals[0];
  var iC = cab.indexOf(COL_CLAVE), iE = cab.indexOf(COLS_ESTADO[0]);
  return vals.slice(1).map(function (fila) {
    return { datos: CAB_INVENTARIO.map(function (c) { var i = cab.indexOf(c); return i >= 0 ? fila[i] : ''; }),
      clave: iC >= 0 ? fila[iC] : '', estado: completarEstado_(iE >= 0 ? fila.slice(iE, iE + COLS_ESTADO.length) : []) };
  });
}

function escribirConEstado_(ss, filas) {
  var h = ss.getSheetByName(PESTANA);
  var primera = !h;
  var viejas = primera ? [] : leerPrevio_(h);
  var nuevas = conClaves_(filas);
  var porClave = {}, porAlterna = {};
  viejas.forEach(function (v, k) {
    porClave[v.clave] = k;
    var alt = claveAlterna_(v.datos);
    (porAlterna[alt] = porAlterna[alt] || []).push(k);
  });
  var usada = {}, coinciden = 0;
  var salida = nuevas.map(function (n) {
    var k = porClave[n.clave];
    if (k === undefined || usada[k]) {   // segundo intento: mismo nombre, unidad y departamento, si es el único
      var cand = (porAlterna[claveAlterna_(n.datos)] || []).filter(function (x) { return !usada[x]; });
      k = cand.length === 1 ? cand[0] : undefined;
    }
    var estado = completarEstado_([]);
    if (k !== undefined) { usada[k] = true; coinciden++; estado = viejas[k].estado; }
    return n.datos.concat([n.clave]).concat(estado);
  });
  var eliminados = viejas.filter(function (v, k) { return !usada[k]; });
  // protección ante un archivo equivocado
  if ( viejas.length >= 10 && coinciden / viejas.length < MIN_COINCIDENCIA) {
    throw new Error('Solo ' + coinciden + ' de ' + viejas.length + ' puentes coinciden con la carga anterior. ' +
      'Puede ser un archivo equivocado o con otro formato: no se modificó la pestaña.');
  }
  h = h || ss.insertSheet(PESTANA, 0);
  var cab = CAB_INVENTARIO.concat([COL_CLAVE]).concat(COLS_ESTADO);
  h.clearContents();
  var rango = h.getRange(1, 1, salida.length + 1, cab.length);
  rango.setNumberFormat('@');
  rango.setValues([cab].concat(salida));
  h.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#E8F0FA');
  h.getRange(1, CAB_INVENTARIO.length + 1, 1, COLS_ESTADO.length + 1).setBackground('#FFF4D6');
  h.setFrozenRows(1);
  registrarEliminados_(ss, eliminados);
  var conEstado = eliminados.filter(function (v) { return tieneEstado_(v.estado); }).length;
  var txt = primera
    ? 'Primera carga: ' + nuevas.length + ' puentes, todos sin estado situacional'
    : 'Coinciden ' + coinciden + ' · nuevos ' + (nuevas.length - coinciden) + ' · eliminados ' + eliminados.length +
      (conEstado ? ' (' + conEstado + (conEstado === 1 ? ' tenía' : ' tenían') + ' estado situacional; ver "' + PESTANA_ELIMINADOS + '")' : '');
  return { resumen: txt };
}

function registrarEliminados_(ss, eliminados) {
  var h = ss.getSheetByName(PESTANA_ELIMINADOS) || ss.insertSheet(PESTANA_ELIMINADOS);
  var cab = ['Clave', 'Unidad reportante', 'Nombre del puente', 'Departamento', 'Eliminado el'].concat(COLS_ESTADO);
  var hoy = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  var filas = eliminados.map(function (v) { return [v.clave, v.datos[1], v.datos[4], v.datos[3], hoy].concat(v.estado); });
  h.clearContents();
  var rango = h.getRange(1, 1, filas.length + 1, cab.length);
  rango.setNumberFormat('@');
  rango.setValues([cab].concat(filas));
  h.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#E8F0FA');
  h.setFrozenRows(1);
}

function registrarControl_(ss, reg) {
  var h = ss.getSheetByName(PESTANA_CONTROL) || ss.insertSheet(PESTANA_CONTROL);
  var cab = ['Fuente', 'Archivo', 'Modificado', 'Cargado', 'Hoja leída', 'Puentes', 'Por unidad', 'Advertencias', 'Resultado'];
  var fila = ['Inventario', reg.archivo, reg.modificado, Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'),
    reg.hoja, reg.puentes, reg.porUnidad, reg.avisos, reg.resultado];
  // Si la carga falla, se conserva la última carga exitosa y se informa el error en Resultado
  if (reg.resultado !== 'Actualizado' && h.getLastRow() > 1) {
    var prev = h.getRange(2, 1, 1, cab.length).getDisplayValues()[0];
    if (prev[cab.length - 1] === 'Actualizado' || /^Actualizado/.test(prev[cab.length - 1])) {
      prev[cab.length - 1] = 'Actualizado · último intento ' + fila[3] + ' falló: ' + reg.resultado.replace(/^NO actualizado: /, '');
      fila = prev;
    }
  }
  h.clearContents();
  h.getRange(1, 1, 2, cab.length).setNumberFormat('@').setValues([cab, fila.map(String)]);
  h.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#E8F0FA');
  h.setFrozenRows(1);
}

// ── APLICACIÓN WEB (la usa puentes.html) ─────────────────────────────────────
function doGet() { return responder_({ ok: true, mensaje: 'Puentes MTC – registro de estado situacional activo' }); }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return responder_({ ok: false, mensaje: 'Solicitud no válida.' }); }
  try {
    switch (d.accion) {
      case 'estado':   return responder_(estadoCortes_());
      case 'usuarios': return responder_({ ok: true, usuarios: leerUsuarios_().map(function (u) { return { oficina: u.oficina, usuario: u.usuario }; }) });
      case 'login':    return responder_(login_(d.usuario, d.clave));
      case 'loginHub': return responder_(loginHub_(d.pase));
      case 'cerrarSesion': try { CacheService.getScriptCache().remove('pses_' + d.token); } catch (x) {} return responder_({ ok: true });
    }
    var ses = sesion_(d.token);
    if (!ses) return responder_({ ok: false, sesion: false, mensaje: 'Tu sesión venció. Vuelve a ingresar en «Edición Mensual».' });
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      switch (d.accion) {
        case 'guardarEstado': return responder_(guardarEstados_(ses, [{ clave: d.clave, estado: d.estado }]));
        case 'cargaMasiva':   return responder_(guardarEstados_(ses, d.registros || []));
        case 'abrirCorte':    return responder_(abrirCorte_(ses, d));
        case 'publicarCorte': return responder_(publicarCorte_(ses));
      }
      return responder_({ ok: false, mensaje: 'Acción no reconocida: ' + d.accion });
    } finally { lock.releaseLock(); }
  } catch (err) {
    return responder_({ ok: false, mensaje: 'Error: ' + err.message });
  }
}

// ── Usuarios: Accesos de la Hoja de Ruta (o del piloto, cuando se unifique) ──
// Devuelve [{ usuario, clave, oficina, unidad, rol: 'UNIDAD' | 'OGAME' }], solo los habilitados para puentes.
function leerUsuarios_() {
  var props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ACCESOS_FUENTE') || '').toUpperCase() === 'PILOTO') return leerUsuariosPiloto_(props.getProperty('ACCESOS_ID'));
  var h = SpreadsheetApp.openById(ACCESOS_HR.id).getSheetByName(ACCESOS_HR.pestana);
  if (!h) throw new Error('No se encontró la pestaña de accesos');
  var v = h.getDataRange().getValues(), out = [];
  for (var r0 = 0; r0 < Math.min(5, v.length); r0++) {
    var enc = v[r0].map(function (x) { return limpio_(x); });
    var cU = enc.indexOf('Usuario'), cT = enc.indexOf('Tipo de Usuario'), cO = enc.indexOf('Órgano'), cK = enc.indexOf('Contraseña');
    if (cU < 0 || cT < 0) continue;
    for (var r = r0 + 1; r < v.length; r++) {
      var usr = limpio_(v[r][cU]), tipo = norm_(v[r][cT]), org = norm_(cO >= 0 ? v[r][cO] : '');
      if (!usr) continue;
      if (tipo === 'OGAME') out.push({ usuario: usr, clave: String(v[r][cK]), oficina: 'OGAME', unidad: '', rol: 'OGAME' });
      else if (tipo === 'REGISTRADOR' && UNIDADES.indexOf(org) >= 0) out.push({ usuario: usr, clave: String(v[r][cK]), oficina: org, unidad: org, rol: 'UNIDAD' });
    }
    return out;
  }
  throw new Error('La pestaña de accesos no tiene las columnas "Usuario" y "Tipo de Usuario"');
}
// Formato del piloto: Usuarios (Usuario, Contraseña, Unidad / Órgano, Rol, Activo) y Permisos (Unidad / Órgano, Rol, Puentes MTC)
function leerUsuariosPiloto_(id) {
  if (!id) throw new Error('Falta la propiedad ACCESOS_ID');
  var ss = SpreadsheetApp.openById(id);
  var tabla = function (n) {
    var h = ss.getSheetByName(n); if (!h) return [];
    var v = h.getDataRange().getValues(), enc = v[0].map(function (x) { return limpio_(x); });
    return v.slice(1).map(function (f) { var o = {}; enc.forEach(function (k, j) { if (k) o[k] = limpio_(f[j]); }); return o; });
  };
  var unidadDe = function (o) { return o['Unidad / Órgano'] || o['Unidad'] || o['Unidad reportante'] || ''; };
  var permisos = tabla('Permisos'), out = [];
  tabla('Usuarios').forEach(function (u) {
    if (!u['Usuario'] || norm_(u['Activo']) === 'NO') return;
    var p = permisos.filter(function (x) { return norm_(unidadDe(x)) === norm_(unidadDe(u)) && norm_(x['Rol']) === norm_(u['Rol']); })[0] || {};
    var fun = String(p[ACCESOS_MODULO] || '').split(/\s*,\s*/).map(norm_);
    var uni = norm_(unidadDe(u));
    if (fun.indexOf('ADMINISTRAR') >= 0 || fun.indexOf('GESTIONAR CORTE') >= 0 || fun.indexOf('ABRIR CORTE') >= 0 || fun.indexOf('PUBLICAR') >= 0) out.push({ usuario: u['Usuario'], clave: u['Contraseña'] || '', oficina: 'OGAME', unidad: '', rol: 'OGAME' });
    else if (fun.indexOf('REGISTRAR') >= 0 && UNIDADES.indexOf(uni) >= 0) out.push({ usuario: u['Usuario'], clave: u['Contraseña'] || '', oficina: uni, unidad: uni, rol: 'UNIDAD' });
  });
  return out;
}

function login_(usuario, clave) {
  var u = leerUsuarios_().filter(function (x) { return norm_(x.usuario) === norm_(usuario); })[0];
  if (!u || !String(u.clave) || String(u.clave) !== String(clave == null ? '' : clave)) return { ok: false, mensaje: 'Usuario o contraseña incorrectos.' };
  var token = Utilities.getUuid();
  var ses = { usuario: u.usuario, oficina: u.oficina, unidad: u.unidad, rol: u.rol };
  CacheService.getScriptCache().put('pses_' + token, JSON.stringify(ses), HORAS_SESION * 3600);
  return { ok: true, token: token, sesion: ses };
}
// ── Ingreso con la sesión del Hub ────────────────────────────────────────────
function loginHub_(pase) {
  var props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('MODO_ACCESO') || '').toUpperCase() !== 'HUB') return { ok: false, hubDesactivado: true, mensaje: 'Ingreso con la sesión del Hub no habilitado.' };
  var v = verificarPaseHub_(pase);
  if (!v.ok) return { ok: false, mensaje: v.mensaje };
  var ses = sesionPiloto_(v.usuario, props.getProperty('ACCESOS_ID'));
  if (!ses.ok) return ses;
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put('pses_' + token, JSON.stringify(ses.sesion), HORAS_SESION * 3600);
  return { ok: true, token: token, sesion: ses.sesion };
}
// Permisos del usuario en «Puentes MTC» según el piloto (por nombre de columna)
function sesionPiloto_(usuario, id) {
  if (!id) throw new Error('Falta la propiedad ACCESOS_ID');
  var ss = SpreadsheetApp.openById(id);
  var tabla = function (n) {
    var h = ss.getSheetByName(n); if (!h) return [];
    var v = h.getDataRange().getDisplayValues(), enc = v[0].map(function (x) { return limpio_(x); });
    return v.slice(1).map(function (f) { var o = {}; enc.forEach(function (k, j) { if (k) o[k] = limpio_(f[j]); }); return o; });
  };
  var unidadDe = function (o) { return o['Unidad / Órgano'] || o['Unidad'] || ''; };
  var u = tabla('Usuarios').filter(function (x) { return norm_(x['Usuario']) === norm_(usuario) && norm_(x['Activo']) === 'SI'; })[0];
  if (!u) return { ok: false, mensaje: 'Tu usuario no está activo.' };
  var p = tabla('Permisos').filter(function (x) { return norm_(unidadDe(x)) === norm_(unidadDe(u)) && norm_(x['Rol']) === norm_(u['Rol']); })[0];
  if (!p) return { ok: false, mensaje: 'Tu usuario no tiene permisos asignados.' };
  var alias = { 'ABRIR CORTE': 'GESTIONAR CORTE', 'PUBLICAR': 'GESTIONAR CORTE' };
  var fun = String(p[ACCESOS_MODULO] || '').split(/\s*,\s*/).map(function (f) { f = norm_(f); return alias[f] || f; });
  var admin = fun.indexOf('ADMINISTRAR') >= 0;
  var gestiona = admin || fun.indexOf('GESTIONAR CORTE') >= 0, registra = admin || fun.indexOf('REGISTRAR') >= 0;
  if (!gestiona && !registra) return { ok: false, sinPermiso: true, mensaje: 'Tu usuario no tiene funciones de edición en Puentes MTC.' };
  // Unidades dentro del alcance
  var uni = norm_(unidadDe(u)), sinAsig = norm_(p['Edita sin asignación'] || p['Ve intervenciones sin asignación']) === 'SI';
  var alc = String(p['Alcance de edición'] || p['Ve datos de'] || '').split(/\s*,\s*/).map(norm_).filter(Boolean);
  var unidades = [];
  alc.forEach(function (a) {
    if (a === 'TODAS' || (a === 'ASIGNADAS' && sinAsig)) unidades = unidades.concat(UNIDADES);
    else if (a === 'PROPIA') UNIDADES.forEach(function (x) { if (x === uni || ORGANO_DE_UNIDAD[x] === uni) unidades.push(x); });
    else if (UNIDADES.indexOf(a) >= 0) unidades.push(a);
  });
  if (admin) unidades = UNIDADES.slice();
  unidades = unidades.filter(function (x, i) { return unidades.indexOf(x) === i; });
  var sesion = { usuario: u['Usuario'], nombre: u['Nombre'] || u['Usuario'], oficina: gestiona ? 'OGAME' : uni, unidad: unidades.length === 1 ? unidades[0] : '',
    rol: gestiona ? 'OGAME' : 'UNIDAD', gestiona: gestiona, registra: registra, unidades: unidades, hub: true };
  return { ok: true, sesion: sesion };
}
// Verifica el pase firmado por el Apps Script «Acceso al Hub» (misma clave HUB_SECRETO)
function verificarPaseHub_(token) {
  var NO = { ok: false, mensaje: 'Inicia sesión en el Hub.' };
  var secreto = PropertiesService.getScriptProperties().getProperty('HUB_SECRETO');
  if (!secreto) return { ok: false, mensaje: 'Falta la propiedad HUB_SECRETO en el Apps Script de Puentes.' };
  var partes = String(token || '').split('.');
  if (partes.length !== 2) return NO;
  var b64 = function (x) { return Utilities.base64EncodeWebSafe(x).replace(/=+$/, ''); };
  var a = b64(Utilities.computeHmacSha256Signature(partes[0], secreto)), b = partes[1], r = a.length ^ b.length;
  for (var k = 0; k < Math.max(a.length, b.length); k++) r |= (a.charCodeAt(k) || 0) ^ (b.charCodeAt(k) || 0);
  if (r !== 0) return NO;
  var pase;
  try { pase = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString()); } catch (x) { return NO; }
  if (!pase || !pase.u || !pase.exp) return NO;
  if (Date.now() > pase.exp) return { ok: false, mensaje: 'Tu sesión venció, vuelve a ingresar.' };
  return { ok: true, usuario: String(pase.u) };
}
function sesion_(token) {
  if (!token) return null;
  try { var t = CacheService.getScriptCache().get('pses_' + token); return t ? JSON.parse(t) : null; } catch (x) { return null; }
}

// ── Cortes ─────────────────────────────────────────────────────────────────
var CAB_CORTES = ['Fecha de apertura', 'Plazo', 'Abierto por', 'Abierto el', 'Estado', 'Publicado por', 'Publicado el', 'Puentes publicados'];
function hojaCortes_(crear) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(PESTANA_CORTES);
  if (!h && crear) {
    h = ss.insertSheet(PESTANA_CORTES);
    h.getRange(1, 1, 1, CAB_CORTES.length).setValues([CAB_CORTES]).setFontWeight('bold').setBackground('#E8F0FA');
    h.setFrozenRows(1);
  }
  return h;
}
function leerCortes_() {
  var h = hojaCortes_(false), r = { actual: null, ultimoPublicado: null };
  if (!h || h.getLastRow() < 2) return r;
  h.getRange(2, 1, h.getLastRow() - 1, CAB_CORTES.length).getDisplayValues().forEach(function (f, i) {
    if (!f[0]) return;
    var c = { fila: i + 2, apertura: f[0], plazo: f[1], abiertoPor: f[2], abiertoEl: f[3], estado: f[4], publicadoPor: f[5], publicadoEl: f[6], publicados: f[7] };
    r.actual = c;
    if (c.estado === 'Publicado') r.ultimoPublicado = c;
  });
  return r;
}
// Fecha de corte de un corte: su plazo de actualización (sin plazo, su apertura)
function fechaCorte_(c) { return c ? (c.plazo || c.apertura) : ''; }
function corteJSON_(c) { if (!c) return null; var o = {}; for (var k in c) if (k !== 'fila') o[k] = c[k]; o.fechaCorte = fechaCorte_(c); return o; }
function corteAbierto_(c) { return c && c.estado === 'Abierto'; }
function estadoCortes_() {
  var c = leerCortes_();
  return { ok: true, corte: corteAbierto_(c.actual) ? corteJSON_(c.actual) : null, ultimoPublicado: corteJSON_(c.ultimoPublicado) };
}
// 'dd/MM/yyyy' o 'yyyy-MM-dd' → Date a las 00:00; null si no se reconoce
function aFecha_(v) {
  var t = String(v || '').trim(), m;
  if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  return null;
}
function fmtFecha_(d) { return Utilities.formatDate(d, TZ, 'dd/MM/yyyy'); }
function hoy_() { return aFecha_(Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy')); }

function abrirCorte_(ses, d) {
  if (ses.rol !== 'OGAME') return { ok: false, mensaje: 'Tu usuario no gestiona el corte (función «Gestionar corte»).' };
  // Solo se ingresa el plazo (= fecha de corte). La apertura la pone el sistema: al abrir, hoy;
  // al corregir, se mantiene la del corte abierto.
  var plazo = aFecha_(d.plazo);
  if (!plazo) return { ok: false, mensaje: 'Indica el plazo de actualización (fecha de corte).' };
  var c = leerCortes_();
  var apertura = corteAbierto_(c.actual) ? (aFecha_(c.actual.apertura) || hoy_()) : hoy_();
  if (plazo < apertura) return { ok: false, mensaje: 'El plazo no puede ser anterior a la apertura del corte (' + fmtFecha_(apertura) + ').' };
  var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  var fila = [fmtFecha_(apertura), fmtFecha_(plazo), ses.usuario, ahora, 'Abierto', '', '', ''];
  var h = hojaCortes_(true);
  var n = corteAbierto_(c.actual) ? c.actual.fila : h.getLastRow() + 1;   // si ya hay uno abierto, se corrige
  h.getRange(n, 1, 1, fila.length).setNumberFormat('@').setValues([fila]);
  return { ok: true, corte: corteJSON_(leerCortes_().actual) };
}

// ── Registro del estado situacional (queda por publicar) ─────────────────────
function leerInventarioHoja_() {
  var h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PESTANA);
  if (!h || h.getLastRow() < 2) throw new Error('No hay inventario cargado');
  var vals = h.getDataRange().getDisplayValues(), cab = vals[0];
  var i = { clave: cab.indexOf(COL_CLAVE), est: cab.indexOf(COLS_ESTADO[0]), cond: cab.indexOf('Condición'), uni: cab.indexOf('Unidad reportante') };
  if (i.clave < 0 || i.est < 0 || cab.indexOf(COLS_ESTADO[COLS_ESTADO.length - 1]) !== i.est + COLS_ESTADO.length - 1) {
    throw new Error('La pestaña Inventario no tiene las columnas del registro por cortes: ejecute Puentes → Actualizar inventario desde Drive.');
  }
  return { h: h, vals: vals, i: i };
}

function guardarEstados_(ses, registros) {
  var c = leerCortes_();
  if (!corteAbierto_(c.actual)) return { ok: false, mensaje: 'No hay un corte abierto: el registro se habilita cuando OGAME abra el corte.' };
  var inv = leerInventarioHoja_(), vals = inv.vals, i = inv.i;
  var fila = {};
  for (var r = 1; r < vals.length; r++) fila[vals[r][i.clave]] = r;
  var fecha = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  var autor = ses.rol === 'OGAME' ? ses.usuario + ' (OGAME)' : ses.usuario;
  var guardados = 0, noEncontradas = [], repetidas = [], noAplica = [], ajenas = [];
  var veces = {};   // una clave repetida en el mismo envío no se guarda
  registros.forEach(function (x) { veces[x.clave] = (veces[x.clave] || 0) + 1; });
  registros.forEach(function (x) {
    if (veces[x.clave] > 1) { if (repetidas.indexOf(x.clave) < 0) repetidas.push(x.clave); return; }
    var n = fila[x.clave];
    if (n === undefined) { noEncontradas.push(x.clave); return; }
    if (PRIORIDAD.indexOf(vals[n][i.cond]) < 0) { noAplica.push(x.clave); return; }            // solo malo o crítico
    // Fuera del alcance: con la sesión del Hub, las unidades de su alcance; con el ingreso anterior, su unidad (OGAME: todas)
    if (ses.unidades ? ses.unidades.indexOf(vals[n][i.uni]) < 0 : (ses.rol !== 'OGAME' && vals[n][i.uni] !== ses.unidad)) { ajenas.push(x.clave); return; }
    var texto = String(x.estado == null ? '' : x.estado).trim().slice(0, 5000);
    if (!texto) return;
    inv.h.getRange(n + 1, i.est + E_.borr + 1, 1, 3).setNumberFormat('@').setValues([[texto, fecha, autor]]);
    guardados++;
  });
  return { ok: true, guardados: guardados, noEncontradas: noEncontradas, repetidas: repetidas, noAplica: noAplica, ajenas: ajenas, fecha: fecha, autor: autor };
}

// ── Publicación del corte ─────────────────────────────────────────────────
function publicarCorte_(ses) {
  if (ses.rol !== 'OGAME') return { ok: false, mensaje: 'Tu usuario no gestiona el corte (función «Gestionar corte»).' };
  var c = leerCortes_();
  if (!corteAbierto_(c.actual)) return { ok: false, mensaje: 'No hay un corte abierto.' };
  var inv = leerInventarioHoja_(), vals = inv.vals, i = inv.i, cab = vals[0];
  var col = function (n) { return cab.indexOf(n); };
  var ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  var bloque = [], hist = [], publicados = 0, prior = 0;
  for (var r = 1; r < vals.length; r++) {
    var e = vals[r].slice(i.est, i.est + COLS_ESTADO.length);
    while (e.length < COLS_ESTADO.length) e.push('');
    if (PRIORIDAD.indexOf(vals[r][i.cond]) >= 0) prior++;
    var nuevo = String(e[E_.borr] || '').trim();
    if (nuevo) {
      if (String(e[E_.pub] || '').trim()) e[E_.ant] = e[E_.pub] + ' [' + [e[E_.corte] ? 'corte ' + e[E_.corte] : e[E_.fecha], e[E_.autor]].filter(String).join(' · ') + ']';
      e[E_.pub] = nuevo; e[E_.fecha] = e[E_.regEl]; e[E_.autor] = e[E_.regPor]; e[E_.corte] = fechaCorte_(c.actual);
      hist.push([fechaCorte_(c.actual), vals[r][i.clave], vals[r][col('Unidad reportante')], vals[r][col('Responsable')], vals[r][col('Departamento')],
        vals[r][col('Nombre del puente')], vals[r][i.cond], nuevo, e[E_.regPor], e[E_.regEl], ses.usuario, ahora]);
      e[E_.borr] = ''; e[E_.regEl] = ''; e[E_.regPor] = '';
      publicados++;
    }
    bloque.push(e);
  }
  inv.h.getRange(2, i.est + 1, bloque.length, COLS_ESTADO.length).setNumberFormat('@').setValues(bloque);
  if (hist.length) {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), hh = ss.getSheetByName(PESTANA_HISTORICO);
    if (!hh) {
      hh = ss.insertSheet(PESTANA_HISTORICO);
      var cabH = ['Fecha de corte', 'Clave', 'Unidad reportante', 'Responsable', 'Departamento', 'Nombre del puente', 'Condición',
        'Estado situacional', 'Registrado por', 'Registrado el', 'Publicado por', 'Publicado el'];
      hh.getRange(1, 1, 1, cabH.length).setValues([cabH]).setFontWeight('bold').setBackground('#E8F0FA');
      hh.setFrozenRows(1);
    }
    hh.getRange(hh.getLastRow() + 1, 1, hist.length, hist[0].length).setNumberFormat('@').setValues(hist);
  }
  hojaCortes_(true).getRange(c.actual.fila, 5, 1, 4).setNumberFormat('@').setValues([['Publicado', ses.usuario, ahora, String(publicados)]]);
  var kpis = '';
  try { actualizarKpisHub_(SpreadsheetApp.getActiveSpreadsheet()); } catch (x) { kpis = 'No se actualizaron los indicadores del Hub: ' + x.message; }
  return { ok: true, publicados: publicados, sinActualizar: prior - publicados, publicadoEl: ahora, kpis: kpis };
}

// ── INDICADORES DE LA PORTADA DEL HUB ──────────────────────────────────────
var MESES_ = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'set', 'oct', 'nov', 'dic'];
// Corte de los indicadores: fecha de corte del último corte publicado; si aún no hay, hoy (día de la carga)
function corteHoy_() {
  var up = leerCortes_().ultimoPublicado, f = up ? aFecha_(fechaCorte_(up)) : null;
  if (f) return Utilities.formatDate(f, TZ, 'dd') + '-' + MESES_[f.getMonth()] + '-' + Utilities.formatDate(f, TZ, 'yy');
  var d = new Date(), dia = Utilities.formatDate(d, TZ, 'dd'), mes = Number(Utilities.formatDate(d, TZ, 'M')) - 1;
  return dia + '-' + MESES_[mes] + '-' + Utilities.formatDate(d, TZ, 'yy');
}
// Cuenta los indicadores en la pestaña Inventario
function calcularKpis_(ss) {
  var h = ss.getSheetByName(PESTANA);
  if (!h || h.getLastRow() < 2) throw new Error('No hay inventario cargado');
  var vals = h.getDataRange().getDisplayValues(), cab = vals[0];
  var iK = cab.indexOf('Condición'), iS = cab.indexOf('Situación'), iE = cab.indexOf(COLS_ESTADO[0]);
  var total = 0, prior = 0, interv = 0, conEstado = 0;
  for (var r = 1; r < vals.length; r++) {
    var f = vals[r];
    if (!f.join('').trim()) continue;
    total++;
    if (PRIORIDAD.indexOf(f[iK]) >= 0) { prior++; if (String(f[iE] || '').trim()) conEstado++; }
    if (f[iS] === 'En estudio' || f[iS] === 'En ejecución') interv++;
  }
  return [
    { variable: 'Puentes en operación', valor: total, unidad: 'Número', icono: 'puente.png' },
    { variable: 'Malo o crítico', valor: prior, unidad: 'Número', icono: 'ALERTA.png' },
    { variable: 'En estudio o ejecución', valor: interv, unidad: 'Número', icono: 'proyectos1.png' },
    { variable: 'Malo o crítico con estado situacional', valor: conEstado + ' de ' + prior, unidad: 'Texto', icono: 'estado-situacional.png' }
  ];
}
// Escribe los indicadores en la sección "Puentes MTC" de la pestaña KPIS (Sección | Periodicidad | Corte | Variable | Valor | Unidad | Icono | Celda)
function actualizarKpisHub_(ss) {
  var kpis = calcularKpis_(ss), corte = corteHoy_();
  var h = SpreadsheetApp.openById(CONFIG_HUB_ID).getSheetByName(KPIS_PESTANA);
  if (!h) throw new Error('No existe la pestaña ' + KPIS_PESTANA + ' en la hoja de configuración del Hub');
  var vals = h.getDataRange().getDisplayValues();
  var ini = -1, fin = vals.length;   // filas (base 0) de la sección
  for (var r = 0; r < vals.length; r++) {
    var sec = String(vals[r][0] || '').trim();
    if (ini < 0 && sec === KPIS_SECCION) { ini = r; continue; }
    if (ini >= 0 && sec) { fin = r; break; }
  }
  if (ini < 0) {   // la sección no existe: se agrega al final
    var filas = kpis.map(function (k, i) {
      return [i === 0 ? KPIS_SECCION : '', i === 0 ? KPIS_PERIODICIDAD : '', i === 0 ? corte : '', k.variable, k.valor, k.unidad, k.icono, ''];
    });
    h.getRange(h.getLastRow() + 1, 1, filas.length, 8).setValues(filas);
    return;
  }
  h.getRange(ini + 1, 3).setValue(corte);
  var ultima = fin;   // fila (base 0) después de la última de la sección
  for (var r2 = fin - 1; r2 > ini && !vals[r2].join('').trim(); r2--) ultima = r2;
  kpis.forEach(function (k) {
    var fila = -1;
    for (var r3 = ini; r3 < ultima; r3++) if (String(vals[r3][3] || '').trim() === k.variable) { fila = r3; break; }
    if (fila >= 0) { h.getRange(fila + 1, 5).setValue(k.valor); return; }
    h.insertRowAfter(ultima);   // indicador nuevo dentro de la sección
    h.getRange(ultima + 1, 1, 1, 8).setValues([['', '', '', k.variable, k.valor, k.unidad, k.icono, '']]);
    vals.splice(ultima, 0, ['', '', '', k.variable, String(k.valor), k.unidad, k.icono, '']);
    ultima++;
  });
}

function responder_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ═══════════════════════════════════════════════════════════════════════════
// LECTURA Y NORMALIZACIÓN (funciones puras: reciben una tabla de textos y devuelven filas)
// Flexibles: buscan la fila de encabezados, reconocen columnas por su nombre
// (sin importar mayúsculas, tildes ni espacios) y no fallan ante columnas nuevas.
// ═══════════════════════════════════════════════════════════════════════════

function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/[−–—]/g, '-').replace(/\s+/g, ' ').trim();
}
function limpio_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
function vacio_(s) { var t = limpio_(s); return !t || /^[-–—.]+$/.test(t) || /^(S\/D|SD|N\/A|NA)$/i.test(t); }

var DEPTOS_ = ['Amazonas', 'Áncash', 'Apurímac', 'Arequipa', 'Ayacucho', 'Cajamarca', 'Callao', 'Cusco',
  'Huancavelica', 'Huánuco', 'Ica', 'Junín', 'La Libertad', 'Lambayeque', 'Lima', 'Loreto', 'Madre de Dios',
  'Moquegua', 'Pasco', 'Piura', 'Puno', 'San Martín', 'Tacna', 'Tumbes', 'Ucayali'];
var DEPTO_IDX_ = {};
DEPTOS_.forEach(function (d) { DEPTO_IDX_[norm_(d)] = d; });
DEPTO_IDX_['CUZCO'] = 'Cusco';
DEPTO_IDX_['LIMA PROVINCIAS'] = 'Lima';
DEPTO_IDX_['LIMA METROPOLITANA'] = 'Lima';
function deptoUno_(s) {
  var k = norm_(s);
  if (!k) return '';
  if (DEPTO_IDX_[k]) return DEPTO_IDX_[k];
  return limpio_(s).toLowerCase().replace(/(^|\s)\S/g, function (m) { return m.toUpperCase(); })
    .replace(/ (De|Del|La|Y) /g, function (m) { return m.toLowerCase(); });
}
// "HUANCAVELICA, AYACUCHO" → "Huancavelica / Ayacucho"
function depto_(s) {
  if (vacio_(s)) return '';
  return String(s).split(/\s*[,;\/]\s*|\s+-\s+/).filter(function (p) { return limpio_(p); }).map(deptoUno_).join(' / ');
}
function esDeptoConocido_(d) { return d.split(' / ').every(function (p) { return DEPTOS_.indexOf(p) >= 0; }); }

var CONDICION_ = { 'BUENO': 'Bueno', 'BUENA': 'Bueno', 'BUEN ESTADO': 'Bueno', 'REGULAR': 'Regular', 'MALO': 'Malo',
  'MALA': 'Malo', 'MAL ESTADO': 'Malo', 'CRITICO': 'Crítico', 'CRITICA': 'Crítico', 'MUY MALO': 'Crítico',
  'NO CORRESPONDE': 'No corresponde', 'NO APLICA': 'No corresponde' };
var EN_INTERVENCION_ = ['En estudio', 'En ejecución'];
var TIPO_ = { 'DEFINITIVO': 'Definitivo', 'TEMPORAL': 'Temporal', 'OBRAS DE DRENAJE': 'Obras de drenaje',
  'OBRA DE DRENAJE': 'Obras de drenaje', 'ARTESANAL': 'Artesanal', 'MODULAR': 'Modular' };
var SITUACION_ = { 'ESTUDIO': 'En estudio', 'EN ESTUDIO': 'En estudio', 'ESTUDIOS': 'En estudio',
  'EJECUCION': 'En ejecución', 'EN EJECUCION': 'En ejecución' };

function deLista_(raw, mapa, siVacio, desconocidos) {
  if (vacio_(raw)) return siVacio;
  var v = mapa[norm_(raw)];
  if (v) return v;
  desconocidos.push(limpio_(raw));
  return limpio_(raw);
}
// "177.5" → "177.5"; "241,00" → "241"; "1.234,5" → "1234.5"; "-" → ""
function longitud_(s) {
  if (vacio_(s)) return '';
  var t = String(s).replace(/\s|m$/gi, '');
  if (/,/.test(t) && /\./.test(t)) t = t.lastIndexOf(',') > t.lastIndexOf('.') ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, '');
  else t = t.replace(',', '.');
  var n = parseFloat(t);
  return isNaN(n) ? limpio_(s) : String(Math.round(n * 100) / 100);
}

// Busca la fila (o grupo de hasta 3 filas) de encabezados que mejor calza con los campos.
// defs: [{ key, pats: [RegExp], req: true|false }] en orden de prioridad.
function buscarEncabezado_(valores, defs, maxFilas) {
  var mejor = null;
  var lim = Math.min(maxFilas || 25, valores.length);
  for (var r = 0; r < lim; r++) {
    for (var span = 1; span <= 3 && r + span <= valores.length; span++) {
      var ncol = 0;
      for (var k = 0; k < span; k++) ncol = Math.max(ncol, valores[r + k].length);
      var cab = [];
      for (var c = 0; c < ncol; c++) {
        var partes = [];
        for (var k2 = 0; k2 < span; k2++) { var t = norm_(valores[r + k2][c]); if (t) partes.push(t); }
        cab.push(partes.join(' '));
      }
      var mapa = {}, usadas = {}, req = 0, total = 0;
      defs.forEach(function (d) {
        for (var c2 = 0; c2 < cab.length; c2++) {
          if (usadas[c2] || !cab[c2]) continue;
          if (d.pats.some(function (p) { return p.test(cab[c2]); })) {
            mapa[d.key] = c2; usadas[c2] = true; total++; if (d.req) req++; break;
          }
        }
      });
      var puntaje = req * 100 + total * 10 - span;
      if (!mejor || puntaje > mejor.puntaje) mejor = { fila: r, span: span, mapa: mapa, puntaje: puntaje, req: req };
    }
  }
  return mejor;
}
function faltantes_(enc, defs) {
  return defs.filter(function (d) { return d.req && enc.mapa[d.key] === undefined; }).map(function (d) { return d.key; });
}
function celda_(fila, enc, key) { var c = enc.mapa[key]; return c === undefined ? '' : limpio_(fila[c]); }
function esRepeticionEncabezado_(fila, enc, defs) {
  var coincide = 0;
  defs.forEach(function (d) {
    var v = norm_(celda_(fila, enc, d.key));
    if (v && d.pats.some(function (p) { return p.test(v); })) coincide++;
  });
  return coincide >= 2;
}
function contarValores_(lista) {
  var m = {};
  lista.forEach(function (v) { m[v] = (m[v] || 0) + 1; });
  return Object.keys(m).map(function (k) { return k + ' (' + m[k] + ')'; }).join(', ');
}

// ── CLAVES: identifican al mismo puente entre una carga y la siguiente ─────
// Posición de cada campo en la fila normalizada (ver CAB_INVENTARIO)
var I_ = { num: 0, unidad: 1, resp: 2, depto: 3, nombre: 4, long: 5, tipo: 6, cond: 7, sit: 8, obs: 9 };
function normClave_(s) { return norm_(s).replace(/[^A-Z0-9+.]/g, ''); }
function clavePrincipal_(f) {
  return [f[I_.unidad], normClave_(f[I_.depto]), normClave_(f[I_.nombre]), f[I_.long]].join('|');
}
function claveAlterna_(f) { return [f[I_.unidad], normClave_(f[I_.depto]), normClave_(f[I_.nombre])].join('|'); }
// Asigna la clave de cada fila; si una clave se repite, agrega #2, #3…
function conClaves_(filas) {
  var vistas = {};
  return filas.map(function (f) {
    var c = clavePrincipal_(f);
    vistas[c] = (vistas[c] || 0) + 1;
    return { datos: f, clave: vistas[c] > 1 ? c + '#' + vistas[c] : c };
  });
}

// ── LECTOR DEL INVENTARIO UNIFICADO ────────────────────────────────────────
var DEF_INV_ = [
  { key: 'unidad', pats: [/UNIDAD REPORTANTE/, /^UNIDAD/, /ORGANO/], req: true },
  { key: 'nombre', pats: [/NOMBRE/, /^PUENTE$/], req: true },
  { key: 'depto', pats: [/DEPARTAMENTO/, /REGION/], req: true },
  { key: 'cond', pats: [/CONDICION/, /^ESTADO$/], req: true },
  { key: 'num', pats: [/^N\s*[°ºO]?\.?$/, /^NRO/, /^ITEM/], req: false },
  { key: 'long', pats: [/LONGITUD/, /^LONG/], req: false },
  { key: 'tipo', pats: [/^TIPO/], req: false },
  { key: 'sit', pats: [/SITUACION/], req: false },
  { key: 'resp', pats: [/RESPONSABLE/, /CONCESION/], req: false }
];

function leerInventario(valores) {
  var enc = buscarEncabezado_(valores, DEF_INV_);
  var falta = faltantes_(enc, DEF_INV_);
  if (falta.length) return { ok: false, error: 'No se encontraron las columnas: ' + falta.join(', ') };
  var filas = [], avisos = [];
  var dCond = [], dTipo = [], dSit = [], dUni = [], dDep = [];
  var cuenta = { sinDepto: 0, sinTipo: 0, sinCond: 0, sinLong: 0, varios: 0 };
  for (var r = enc.fila + enc.span; r < valores.length; r++) {
    var f = valores[r];
    var nombre = celda_(f, enc, 'nombre');
    if (vacio_(nombre) || esRepeticionEncabezado_(f, enc, DEF_INV_)) continue;
    if (/^TOTAL/i.test(norm_(nombre))) continue;
    var uni = norm_(celda_(f, enc, 'unidad'));
    if (!uni) { dUni.push('(vacía)'); continue; }
    if (UNIDADES.indexOf(uni) < 0) dUni.push(uni);
    var dep = depto_(celda_(f, enc, 'depto'));
    if (dep && !esDeptoConocido_(dep)) dDep.push(dep);
    var obs = [];
    if (!dep) { cuenta.sinDepto++; obs.push('Sin departamento'); }
    else if (dep.indexOf(' / ') >= 0) { cuenta.varios++; obs.push('Varios departamentos'); }
    var tipo = deLista_(celda_(f, enc, 'tipo'), TIPO_, 'Sin dato', dTipo);
    var cond = deLista_(celda_(f, enc, 'cond'), CONDICION_, 'Sin dato', dCond);
    var sit = deLista_(celda_(f, enc, 'sit'), SITUACION_, 'Sin dato', dSit);
    var lon = longitud_(celda_(f, enc, 'long'));
    // en estudio o en ejecución: la condición no aplica (no es un dato faltante)
    if (cond === 'Sin dato' && EN_INTERVENCION_.indexOf(sit) >= 0) cond = 'No corresponde';
    if (tipo === 'Sin dato') { cuenta.sinTipo++; obs.push('Sin tipo'); }
    if (cond === 'Sin dato') { cuenta.sinCond++; obs.push('Sin condición'); }
    if (!lon) { cuenta.sinLong++; obs.push('Sin longitud'); }
    var resp = limpio_(celda_(f, enc, 'resp'));
    filas.push([celda_(f, enc, 'num'), uni, vacio_(resp) ? uni : resp, dep || 'Sin departamento', nombre, lon, tipo, cond, sit, obs]);
  }
  // registros con el mismo nombre: misma unidad, departamento, nombre y longitud (o mismo proyecto en PVD).
  // La unidad confirmó que son registros independientes: se informan, no se tratan como error.
  var grupos = {};
  filas.forEach(function (f, i) {
    var k = f[I_.unidad] === 'PVD' ? claveAlterna_(f) : clavePrincipal_(f);
    (grupos[k] = grupos[k] || []).push(i);
  });
  var nSep = 0, gSep = 0;
  Object.keys(grupos).forEach(function (k) {
    var g = grupos[k];
    if (g.length < 2) return;
    gSep++; nSep += g.length;
    g.forEach(function (i) { filas[i][I_.obs].push('Registrado por separado (' + g.length + ' con el mismo nombre)'); });
  });
  filas.forEach(function (f) { f[I_.obs] = f[I_.obs].join('; '); });
  // resumen por unidad
  var porU = {};
  filas.forEach(function (f) { porU[f[I_.unidad]] = (porU[f[I_.unidad]] || 0) + 1; });
  var porUnidad = Object.keys(porU).sort(function (a, b) { return UNIDADES.indexOf(a) - UNIDADES.indexOf(b); })
    .map(function (u) { return u + ' ' + porU[u]; }).join(' · ');
  if (cuenta.sinDepto) avisos.push(cuenta.sinDepto + ' sin departamento');
  if (cuenta.varios) avisos.push(cuenta.varios + ' en varios departamentos');
  if (cuenta.sinTipo) avisos.push(cuenta.sinTipo + ' sin tipo');
  if (cuenta.sinCond) avisos.push(cuenta.sinCond + ' sin condición');
  if (cuenta.sinLong) avisos.push(cuenta.sinLong + ' sin longitud');
  if (gSep) avisos.push(gSep + ' grupos de puentes con el mismo nombre registrados por separado por la unidad (' + nSep + ' registros)');
  if (dUni.length) avisos.push('Unidades no reconocidas: ' + contarValores_(dUni));
  if (dDep.length) avisos.push('Departamentos no reconocidos: ' + contarValores_(dDep));
  if (dCond.length) avisos.push('Condiciones no reconocidas, se conservan tal cual: ' + contarValores_(dCond));
  if (dTipo.length) avisos.push('Tipos no reconocidos, se conservan tal cual: ' + contarValores_(dTipo));
  if (dSit.length) avisos.push('Situaciones no reconocidas, se conservan tal cual: ' + contarValores_(dSit));
  return { ok: filas.length > 0, error: filas.length ? '' : 'No se encontraron filas de datos', filas: filas, avisos: avisos, porUnidad: porUnidad };
}

// Para pruebas fuera de Apps Script (Node). No afecta al script en Google.
if (typeof module !== 'undefined') module.exports = { leerInventario: leerInventario, conClaves_: conClaves_, depto_: depto_, longitud_: longitud_ };
