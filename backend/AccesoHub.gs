/**
 * ════════════════════════════════════════════════════════════════════════════
 *  ACCESO AL HUB OGAME — ingreso único (usuario y contraseña) para todos los módulos
 * ════════════════════════════════════════════════════════════════════════════
 * Lee el Sheet «Accesos del Hub OGAME (piloto)» (pestañas Usuarios, Permisos y Módulos),
 * verifica la contraseña EN EL SERVIDOR y entrega un «pase» firmado (HMAC-SHA256) válido
 * por HORAS_SESION horas. Las contraseñas nunca salen de este script.
 *
 * El pase lo comprueban los Apps Script de cada módulo con la misma clave (HUB_SECRETO),
 * sin llamar a este script: ver backend/HubSesion_verificar.gs.
 *
 * Instalación (no toca ninguna página del Hub):
 *  1. Crear un proyecto de Apps Script (independiente o desde el Sheet del piloto) y pegar este archivo.
 *  2. Propiedades del script: ACCESOS_ID = ID del Sheet «Accesos del Hub OGAME (piloto)».
 *  3. Ejecutar una vez generarSecreto() → crea HUB_SECRETO (no se muestra completo en el registro).
 *  4. Ejecutar diagnosticoAccesos() → revisa usuarios repetidos, sin fila de Permisos, funciones fuera de lista.
 *  5. Implementar → Nueva implementación → Aplicación web: Ejecutar como «Yo», acceso «Cualquier usuario».
 *     Para cambios posteriores: Gestionar implementaciones → Nueva versión (nunca otra implementación).
 *
 * Reglas de permisos (contexto del sistema, §7b):
 *  · Fila de Permisos por Unidad / Órgano + Rol; sin fila → no entra.
 *  · Alcance de edición (Ninguno, Propia, Asignadas, Todas; siglas a mano) rige TODAS las funciones.
 *  · Funciones independientes; «Administrar» incluye todas las del módulo y valida en cualquier nivel.
 *  · Módulos «Todos»: los ve cualquier usuario activo; «Restringido»: solo quien tenga algo en su columna.
 * ════════════════════════════════════════════════════════════════════════════
 */

var HORAS_SESION = 8;
var MAX_INTENTOS = 5;          // intentos fallidos seguidos por usuario…
var MINUTOS_BLOQUEO = 10;      // …antes de bloquearlo este tiempo
var MODULOS_PERMISOS = ['Intervenciones MTC', 'Hoja de Ruta', 'Cartera Priorizada', 'Puentes MTC', 'Emergencias'];
var FUNCIONES = ['Consulta', 'Registrar', 'Solicitar', 'Validar N1', 'Validar N2', 'Asignar', 'Gestionar corte', 'Cargar financiera', 'Editar universo', 'Administrar'];
var INCLUYE_ADMIN = ['Consulta', 'Registrar', 'Solicitar', 'Asignar', 'Gestionar corte', 'Cargar financiera', 'Editar universo'];
var ALIAS_FUNCIONES = { 'Ver': 'Consulta', 'Abrir corte': 'Gestionar corte', 'Publicar': 'Gestionar corte' };
var ALCANCES = ['Ninguno', 'Propia', 'Asignadas', 'Todas'];

// ── Web app ────────────────────────────────────────────────────────────────
function doGet() { return responder_({ ok: true, mensaje: 'Acceso al Hub OGAME activo' }); }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return responder_({ ok: false, mensaje: 'Solicitud no válida.' }); }
  try {
    switch (d.accion) {
      case 'login':  return responder_(login_(d.usuario, d.clave));
      case 'sesion': return responder_(refrescar_(d.token));
      case 'salir':  return responder_(salir_(d.token));
      default:       return responder_({ ok: false, mensaje: 'Acción no reconocida.' });
    }
  } catch (err) {
    console.error(err);
    return responder_({ ok: false, mensaje: 'Error del servidor de acceso: ' + (err && err.message || err) });
  }
}
function responder_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ── Ingreso ────────────────────────────────────────────────────────────────
function login_(usuario, clave) {
  var u = txt_(usuario);
  if (!u || !txt_(clave)) return { ok: false, mensaje: 'Escribe tu usuario y tu contraseña.' };
  var cache = CacheService.getScriptCache(), kInt = 'int_' + norm_(u);
  var intentos = Number(cache.get(kInt) || 0);
  if (intentos >= MAX_INTENTOS) return { ok: false, mensaje: 'Demasiados intentos fallidos. Vuelve a intentarlo en ' + MINUTOS_BLOQUEO + ' minutos.' };

  var acc = leerAccesos_();
  // Primera fila ACTIVA con ese usuario (las filas repetidas posteriores no se leen)
  var fila = acc.usuarios.filter(function (x) { return norm_(x['Usuario']) === norm_(u) && norm_(x['Activo']) === 'SI'; })[0];
  if (!fila || !txt_(fila['Contraseña']) || String(fila['Contraseña']).trim() !== String(clave)) {
    // Usuario inactivo: solo se avisa si la contraseña es la suya (así no se revela qué usuarios existen)
    var inactivo = acc.usuarios.some(function (x) { return norm_(x['Usuario']) === norm_(u) && norm_(x['Activo']) !== 'SI' && txt_(x['Contraseña']) && String(x['Contraseña']).trim() === String(clave); });
    if (inactivo) return { ok: false, mensaje: 'Tu usuario está inactivo. Comunícate con el administrador del Hub.' };
    cache.put(kInt, String(intentos + 1), MINUTOS_BLOQUEO * 60);
    return { ok: false, mensaje: 'Usuario o contraseña incorrectos.' };
  }
  cache.remove(kInt);
  var ses = sesionDe_(fila, acc);
  if (!ses.ok) return ses;
  var ahora = Date.now();
  var pase = { u: ses.sesion.usuario, iat: ahora, exp: ahora + HORAS_SESION * 3600 * 1000, n: Utilities.getUuid().slice(0, 8) };
  return { ok: true, token: firmar_(pase), sesion: ses.sesion, avisos: ses.avisos, vence: pase.exp };
}

// Revalida un pase (firma, vencimiento, salida) y devuelve la sesión con los permisos ACTUALES del Sheet
function refrescar_(token) {
  var p = verificarPase_(token);
  if (!p.ok) return p;
  var acc = leerAccesos_();
  var fila = acc.usuarios.filter(function (x) { return norm_(x['Usuario']) === norm_(p.pase.u) && norm_(x['Activo']) === 'SI'; })[0];
  if (!fila) return { ok: false, sesion: false, motivo: 'inactivo', mensaje: 'Tu usuario ya no está activo. Comunícate con el administrador del Hub.' };
  var ses = sesionDe_(fila, acc);
  if (!ses.ok) return ses;
  return { ok: true, sesion: ses.sesion, avisos: ses.avisos, vence: p.pase.exp };
}

// «Salir»: el pase queda anulado en el servidor (la página además lo borra)
function salir_(token) {
  var p = verificarPase_(token, true);
  if (p.ok) {
    var resta = Math.max(60, Math.min(21600, Math.floor((p.pase.exp - Date.now()) / 1000)));
    try { CacheService.getScriptCache().put('rev_' + p.pase.n + '_' + p.pase.iat, '1', resta); } catch (x) {}
    // Más de 6 h restantes: se guarda también en las propiedades (se limpian solas al vencer)
    if ((p.pase.exp - Date.now()) / 1000 > 21600) {
      var props = PropertiesService.getScriptProperties();
      props.setProperty('rev_' + p.pase.n + '_' + p.pase.iat, String(p.pase.exp));
    }
  }
  return { ok: true };
}

// ── Sesión: datos del usuario, alcance y funciones por módulo ──────────────
function sesionDe_(fila, acc) {
  var unidad = txt_(fila['Unidad / Órgano'] || fila['Unidad'] || ''), rol = txt_(fila['Rol']);
  var perm = acc.permisos.filter(function (p) { return norm_(p['Unidad / Órgano'] || p['Unidad']) === norm_(unidad) && norm_(p['Rol']) === norm_(rol); })[0];
  if (!perm) return { ok: false, mensaje: 'Tu usuario (' + unidad + ' · ' + rol + ') no tiene permisos asignados. Comunícate con el administrador del Hub.' };
  var avisos = [];
  var alcance = listaComas_(perm['Alcance de edición'] || perm['Ve datos de']);
  alcance.forEach(function (a) { if (ALCANCES.indexOf(a) < 0 && !/^[A-ZÁÉÍÓÚÑ0-9_-]+$/.test(a)) avisos.push('Alcance «' + a + '» no reconocido'); });
  alcance = alcance.filter(function (a) { return norm_(a) !== 'NINGUNO'; });
  var sinAsig = norm_(perm['Edita sin asignación'] || perm['Ve intervenciones sin asignación']) === 'SI';
  var funciones = {}, visibles = [];
  MODULOS_PERMISOS.forEach(function (m) {
    var r = funcionesDe_(perm[m]);
    r.fuera.forEach(function (f) { avisos.push('«' + f + '» no es una función reconocida (' + m + ')'); });
    funciones[m] = r.lista;
    var restringido = norm_((acc.modulos[norm_(m)] || {})['Acceso']) === 'RESTRINGIDO';
    if (!restringido || r.lista.length) visibles.push(m);
  });
  return { ok: true, avisos: avisos, sesion: {
    usuario: txt_(fila['Usuario']), nombre: txt_(fila['Nombre']) || txt_(fila['Usuario']), saludo: primerNombre_(fila['Nombre']),
    unidad: unidad, rol: rol, alcance: alcance, editaSinAsignacion: sinAsig,
    funciones: funciones, modulos: visibles
  } };
}
function funcionesDe_(celda) {
  var lista = [], fuera = [];
  listaComas_(celda).forEach(function (f) {
    var g = ALIAS_FUNCIONES[f] || f;
    if (FUNCIONES.indexOf(g) >= 0 || /^Validar N\d+$/.test(g)) { if (lista.indexOf(g) < 0) lista.push(g); }
    else fuera.push(f);
  });
  if (lista.indexOf('Administrar') >= 0) INCLUYE_ADMIN.forEach(function (f) { if (lista.indexOf(f) < 0) lista.push(f); });
  return { lista: lista, fuera: fuera };
}

// ── Lectura del Sheet de accesos (por nombre de columna) ───────────────────
function leerAccesos_() {
  var id = PropertiesService.getScriptProperties().getProperty('ACCESOS_ID');
  if (!id) throw new Error('Falta la propiedad ACCESOS_ID');
  var ss = SpreadsheetApp.openById(id);
  var tabla = function (n) {
    var h = ss.getSheetByName(n); if (!h) return [];
    var v = h.getDataRange().getDisplayValues(); if (!v.length) return [];
    var enc = v[0].map(txt_);
    return v.slice(1).filter(function (f) { return f.some(function (c) { return txt_(c); }); })
      .map(function (f) { var o = {}; enc.forEach(function (k, j) { if (k) o[k] = f[j]; }); return o; });
  };
  var modulos = {}; tabla('Módulos').forEach(function (m) { modulos[norm_(m['Módulo'])] = m; });
  return { usuarios: tabla('Usuarios'), permisos: tabla('Permisos'), modulos: modulos };
}

// ── Pase firmado: base64url(JSON) + "." + base64url(HMAC-SHA256) ───────────
function firmar_(obj) {
  var cuerpo = b64_(JSON.stringify(obj));
  return cuerpo + '.' + b64_(Utilities.computeHmacSha256Signature(cuerpo, secreto_()));
}
function verificarPase_(token, permitirVencido) {
  var partes = String(token || '').split('.');
  if (partes.length !== 2) return { ok: false, sesion: false, motivo: 'invalida', mensaje: 'Inicia sesión en el Hub.' };
  var esperada = b64_(Utilities.computeHmacSha256Signature(partes[0], secreto_()));
  if (!igualSeguro_(esperada, partes[1])) return { ok: false, sesion: false, motivo: 'invalida', mensaje: 'Inicia sesión en el Hub.' };
  var pase; try { pase = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString()); } catch (x) { return { ok: false, sesion: false, motivo: 'invalida', mensaje: 'Inicia sesión en el Hub.' }; }
  if (!permitirVencido && Date.now() > pase.exp) return { ok: false, sesion: false, motivo: 'vencida', mensaje: 'Tu sesión venció, vuelve a ingresar.' };
  var k = 'rev_' + pase.n + '_' + pase.iat;
  if (CacheService.getScriptCache().get(k) || PropertiesService.getScriptProperties().getProperty(k)) return { ok: false, sesion: false, motivo: 'cerrada', mensaje: 'Cerraste sesión. Vuelve a ingresar.' };
  return { ok: true, pase: pase };
}
function secreto_() {
  var s = PropertiesService.getScriptProperties().getProperty('HUB_SECRETO');
  if (!s || s.length < 32) throw new Error('Falta la propiedad HUB_SECRETO (ejecuta generarSecreto)');
  return s;
}
function b64_(x) { return Utilities.base64EncodeWebSafe(x).replace(/=+$/, ''); }
function igualSeguro_(a, b) { a = String(a); b = String(b); var r = a.length ^ b.length; for (var i = 0; i < Math.max(a.length, b.length); i++) r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0); return r === 0; }

// ── Utilidades ─────────────────────────────────────────────────────────────
// Para «Bienvenida/o, …»: la primera palabra del Nombre, sin signos; se salta abreviaturas con punto (Ing., Dr.)
function primerNombre_(nombre) {
  var p = txt_(nombre).split(' ').filter(function (w) { return w && !/\.$/.test(w); })[0] || '';
  p = p.replace(/[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ'-]/g, '');
  return p ? p.charAt(0).toUpperCase() + p.slice(1).toLowerCase() : '';
}
function txt_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
function norm_(v) { return txt_(v).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }
function listaComas_(v) { return txt_(v).split(/\s*,\s*/).map(txt_).filter(Boolean); }

// ── Para ejecutar desde el editor ──────────────────────────────────────────
// Crea la clave común del Hub. Ejecutar UNA vez; luego copiar el mismo valor como propiedad
// HUB_SECRETO en cada Apps Script de módulo (Configuración del proyecto → Propiedades).
function generarSecreto() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('HUB_SECRETO')) { Logger.log('HUB_SECRETO ya existe; no se cambió (cambiarla cierra todas las sesiones).'); return; }
  var s = (Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props.setProperty('HUB_SECRETO', s);
  Logger.log('HUB_SECRETO creada (' + s.length + ' caracteres). Cópiala desde Configuración del proyecto → Propiedades del script.');
}

// Revisión de los datos del piloto antes de activar el ingreso único (no muestra contraseñas)
function diagnosticoAccesos() {
  var acc = leerAccesos_(), out = [];
  var vistos = {};
  acc.usuarios.forEach(function (u, i) {
    var k = norm_(u['Usuario']); if (!k) return;
    (vistos[k] = vistos[k] || []).push({ fila: i + 2, activo: norm_(u['Activo']), clave: txt_(u['Contraseña']) });
  });
  Object.keys(vistos).forEach(function (k) {
    var l = vistos[k];
    if (l.length > 1) {
      var claves = l.map(function (x) { return x.clave; });
      var distintas = claves.some(function (c) { return c !== claves[0]; });
      out.push('Usuario repetido ' + k + ' (filas ' + l.map(function (x) { return x.fila; }).join(', ') + ')' + (distintas ? ': CONTRASEÑAS DISTINTAS, solo entra la primera fila activa' : ''));
    }
  });
  acc.usuarios.forEach(function (u, i) {
    if (!txt_(u['Usuario'])) return;
    var activo = norm_(u['Activo']) === 'SI';
    if (activo && !txt_(u['Contraseña'])) out.push('Fila ' + (i + 2) + ' (' + u['Usuario'] + '): activo sin contraseña');
    var r = sesionDe_(u, acc);
    if (!r.ok) out.push('Fila ' + (i + 2) + ' (' + u['Usuario'] + '): ' + r.mensaje);
    else r.avisos.forEach(function (a) { out.push('Fila ' + (i + 2) + ' (' + u['Usuario'] + '): ' + a); });
  });
  var activos = acc.usuarios.filter(function (u) { return norm_(u['Activo']) === 'SI'; }).length;
  Logger.log('Usuarios: ' + acc.usuarios.length + ' (activos: ' + activos + ')\n' + (out.length ? out.join('\n') : 'Sin observaciones.'));
}

// Prueba de ingreso desde el editor: muestra la sesión que recibiría el usuario (sin su contraseña)
function probarSesion() {
  var usuario = 'A.DIAZ';   // cambiar por el usuario a revisar
  var acc = leerAccesos_();
  var fila = acc.usuarios.filter(function (x) { return norm_(x['Usuario']) === norm_(usuario); })[0];
  if (!fila) { Logger.log('No existe ' + usuario); return; }
  Logger.log(JSON.stringify(sesionDe_(fila, acc), null, 2));
}
