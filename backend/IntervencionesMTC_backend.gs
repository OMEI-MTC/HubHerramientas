/**
 * ═══════════════════════════════════════════════════════════════════════════
 * INTERVENCIONES MTC — REGISTRO DEL CORTE (módulo beta, paralelo al Hub)
 * Backend Apps Script del Sheet «Base de Intervenciones MTC»
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * Un solo universo de intervenciones (pestaña Universo) como fuente de datos.
 * Las unidades reportantes registran el estado situacional del corte desde el
 * Hub (página beta/registro-intervenciones.html); el especialista OMEI valida,
 * o corrige y valida; el administrador carga la información financiera y
 * publica el corte, que genera la pestaña Actual con las mismas columnas que la
 * base de datos de la Carpeta Departamental (criterio único del monto).
 *
 * FLUJO (directiva v2, en el Hub):
 *   1. Administrador / Dirección abre el corte: solo ingresa el plazo de entrega, que es la fecha
 *      de corte (desde el 21-dic-2026); la fecha de apertura es el momento en que se abre.
 *   2. Punto focal: actualiza el reporte de cada intervención de su unidad,
 *      propone altas, bajas y correcciones, y envía.
 *   3. Especialista: valida, o corrige y valida con sustento (sin devolver);
 *      devolver a la unidad es la excepción. Aprueba altas (asigna COD INTERNO).
 *   4. Administrador: carga la consulta masiva del MEF (pestaña «base»).
 *   5. Administrador: publica (100 % validado, sin solicitudes pendientes):
 *      respalda Actual como «dd-mm», escribe Actual, CUI vigentes y KPIs.
 *
 * SEGURIDAD: la pestaña Accesos NUNCA se publica en la web. Las contraseñas se
 * verifican aquí; la página solo recibe un token de sesión (6 horas).
 *
 * PUBLICAR: Implementar → Nueva implementación → Aplicación web
 *   (Ejecutar como: yo · Quién tiene acceso: cualquier usuario).
 *   Cambios posteriores: Gestionar implementaciones → lápiz → Nueva versión.
 *
 * Este archivo también corre en el navegador en el modo demo de la página
 * (beta/demo/), sobre un simulador de Sheets. No usar APIs fuera de:
 * SpreadsheetApp, CacheService, LockService, Utilities, ContentService.
 */

// ── CONFIGURACIÓN ──────────────────────────────────────────────────────────
var CONFIG_INT = {
  SPREADSHEET_ID: '',          // vacío = el Sheet donde está este script
  ZONA: 'America/Lima',
  HORAS_SESION: 6,
  INTENTOS_LOGIN: 5            // intentos fallidos antes de bloquear 10 minutos
};

var H = {
  UNIVERSO: 'Universo', REPORTES: 'Reporte abierto', ULTIMO: 'Último reporte', HIST: 'Histórico de reportes',
  SOLICITUDES: 'Solicitudes', CORTES: 'Cortes', FINANCIERA: 'Financiera', ASIGNACIONES: 'Asignaciones',
  BITACORA: 'Bitácora', ACTUAL: 'Actual', CUIS: 'CUI vigentes', KPIS: 'KPIs',
  CAT_UNIDADES: 'Cat_Unidades', CAT_TIPOS: 'Cat_Tipos', CAT_MF: 'Cat_ModalidadFase', CAT_LISTAS: 'Cat_Listas',
  CARGA_UNIVERSO: 'Carga_Universo', CARGA_ACTUAL: 'Carga_Actual', CARGA_MAESTRO: 'Carga_Maestro',
  CARGA_FINANCIERA: 'Carga_Financiera', CARGA_CREDITO: 'Carga_Credito'
};

var COLS_REPORTE = ['ID reporte', 'Corte', 'COD INTERNO', 'ID solicitud', 'Unidad reportante', 'Monto reportado S/',
  'Beneficiarios', 'Modalidad de ejecución', 'Fase', 'Financiamiento (SI/NO)', 'Estado situacional',
  'Cambios de identificación', 'Motivo de los cambios', 'Estado', 'Observación', 'Registrado por',
  'Fecha de registro', 'Revisado por', 'Fecha de revisión', 'Correcciones OMEI', 'Sustento OMEI',
  'Nivel pendiente', 'Validaciones',   // niveles de validación: salen de la matriz de Permisos
  'Nivel de alerta'];   // al final: las pestañas existentes ganan la columna sin mover las demás

var ENC = {};
ENC[H.UNIVERSO] = ['COD INTERNO', 'Tipo', 'Vigente', 'Unidad reportante',   // Órgano y Grupo salen de la unidad (Cat_Unidades)
   'Nombre de la intervención',
  'Área de influencia', 'Tipo de Código', 'Código', 'Tipo de Infraestructura', 'Tipo de Órgano ejecutor',
  'Crédito suplementario', 'Monto del crédito S/', 'Hoja de Ruta', 'Cartera Priorizada', 'Relevancia sectorial',
  'Incluida en', 'Fecha de alta', 'Registrado por', 'Última modificación', 'Modificado por',
  'Modalidad de ejecución'];   // al final: la pestaña existente gana la columna sin mover las demás
ENC[H.REPORTES] = COLS_REPORTE;
ENC[H.ULTIMO] = COLS_REPORTE;
ENC[H.HIST] = COLS_REPORTE;
ENC[H.SOLICITUDES] = ['ID solicitud', 'Tipo', 'Corte', 'COD INTERNO', 'Unidad reportante', 'Datos', 'Motivo', 'Estado',
  'Solicitado por', 'Fecha de solicitud', 'Resuelto por', 'Fecha de resolución', 'COD asignado', 'Sustento OMEI'];
ENC[H.CORTES] = ['Corte', 'Plazo', 'Estado', 'Abierto por', 'Fecha de apertura', 'Financiera cargada', 'Fecha financiera',
  'Publicado por', 'Fecha de publicación', 'Intervenciones', 'Monto total S/'];
ENC[H.FINANCIERA] = ['CUI', 'Costo de Inversión', 'PIA', 'PIM', 'Devengado Anual', 'Fuente del costo', 'Fecha de consulta'];
ENC[H.ASIGNACIONES] = ['Ámbito', 'Clave', 'Especialista', 'Desde', 'Hasta', 'Asignado por'];
ENC[H.BITACORA] = ['Fecha', 'Usuario', 'Acción', 'Detalle'];
ENC[H.CUIS] = ['COD INTERNO', 'CUI'];
ENC[H.KPIS] = ['Indicador', 'Valor', 'Unidad', 'Corte', 'Calculado el'];
ENC[H.CAT_UNIDADES] = ['Sigla', 'Nombre', 'Grupo', 'Órgano'];   // Grupo y Órgano: datos de la unidad (Maestro_interv)
ENC[H.CAT_TIPOS] = ['Tipo', 'Tipos de código', 'Datos de intervención', 'Módulo Intervenciones MTC'];
ENC[H.CAT_MF] = ['Modalidad', 'N°', 'Fase', 'Etapa'];
ENC[H.CAT_LISTAS] = ['Lista', 'Valor'];

// ── ACCESOS DEL HUB ────────────────────────────────────────────────────────
// Los usuarios y permisos viven en el Sheet «Accesos del Hub OGAME» (pestañas Usuarios y Permisos),
// común a todos los módulos. Su ID va en las propiedades del script (ACCESOS_ID); sin ella se buscan
// esas pestañas en este mismo Sheet (modo demo).
// Permisos: una fila por «Unidad / Órgano» + «Rol»; la columna del módulo lista sus funciones.
var MODULO = 'Intervenciones MTC';
// Funciones del módulo (columna «Intervenciones MTC» de Permisos). Regla (16-dic-2026):
//  · cada función es independiente: ninguna incluye a otra (Consulta va implícita en todas);
//  · «Administrar» incluye todas las funciones del módulo y valida en cualquier nivel, pero no cuenta
//    como validador regular (los niveles y su cobertura salen solo de «Validar Nk»);
//  · solo «Ver como» y el reinicio de datos de prueba son exclusivos de «Administrar».
var FUNCIONES = ['Consulta', 'Registrar', 'Solicitar', 'Validar N1', 'Validar N2', 'Asignar', 'Gestionar corte', 'Cargar financiera', 'Editar universo', 'Administrar'];
var INCLUYE_ADMIN = ['Consulta', 'Registrar', 'Solicitar', 'Asignar', 'Gestionar corte', 'Cargar financiera', 'Editar universo'];
// Nombres anteriores que se siguen aceptando mientras se actualiza la matriz
var ALIAS_FUNCIONES = { 'Ver': 'Consulta', 'Abrir corte': 'Gestionar corte', 'Publicar': 'Gestionar corte' };
function funcionesDe(celda) {
  var out = [];
  listaComas(celda).forEach(function (f) {
    f = ALIAS_FUNCIONES[f] || f;
    if ((FUNCIONES.indexOf(f) >= 0 || /^Validar N\d+$/.test(f)) && out.indexOf(f) < 0) out.push(f);
  });
  if (out.indexOf('Administrar') >= 0) INCLUYE_ADMIN.forEach(function (f) { if (out.indexOf(f) < 0) out.push(f); });
  return out;
}
// Perfil de pantalla que se deriva de las funciones (qué vistas muestra la página)
var ROLES = { PF: 'Punto focal', ESP: 'Especialista', ADMIN: 'Administrador', DIR: 'Dirección', CONS: 'Consulta' };
function libroAccesos() {
  var id = '';
  try { id = PropertiesService.getScriptProperties().getProperty('ACCESOS_ID') || ''; } catch (e) { id = ''; }
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function leerTablaDe(ss, nombre) {
  var h = ss.getSheetByName(nombre); if (!h) return [];
  var v = h.getDataRange().getValues(); if (!v.length) return [];
  var enc = v[0].map(txt), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i].some(function (c) { return txt(c) !== ''; })) continue;
    var o = {}; for (var j = 0; j < enc.length; j++) if (enc[j]) o[enc[j]] = txt(v[i][j]);
    out.push(o);
  }
  return out;
}
function listaComas(v) { return txt(v).split(/\s*,\s*/).map(txt).filter(Boolean); }
function unidadDe(r) { return r['Unidad / Órgano'] || r['Unidad'] || r['Unidad reportante'] || ''; }
// Lee Usuarios y Permisos y arma el perfil de cada usuario activo para este módulo
// Rendimiento: abrir el Sheet de Accesos es lento. Se lee una vez por llamada (MEMO) y se guarda
// en caché 5 minutos SIN contraseñas; el login siempre lee el Sheet (y refresca la caché).
var MEMO = {};
var CACHE_ACCESOS = 'accesos_v1', CACHE_CAT = 'catalogos_v1', MIN_CACHE = 300;
function leerAccesos(conClaves) {
  if (!conClaves && MEMO.accesos) return MEMO.accesos;
  if (!conClaves) {
    var c = cacheLeer(CACHE_ACCESOS);
    if (c) { MEMO.accesos = c.usuarios; MEMO.niveles = c.niveles; return MEMO.accesos; }
  }
  var leido = leerAccesosHoja(), lista = leido.usuarios;
  MEMO.accesos = lista.map(function (a) { var o = {}; for (var k in a) if (k !== 'clave') o[k] = a[k]; o.conClave = !!txt(a.clave); return o; });
  MEMO.niveles = leido.niveles;
  cacheGuardar(CACHE_ACCESOS, { usuarios: MEMO.accesos, niveles: MEMO.niveles });
  return conClaves ? lista : MEMO.accesos;
}
function cacheLeer(k) { try { var v = CacheService.getScriptCache().get(k); return v ? JSON.parse(v) : null; } catch (e) { return null; } }
function cacheGuardar(k, v) { try { var t = JSON.stringify(v); if (t.length < 95000) CacheService.getScriptCache().put(k, t, MIN_CACHE); } catch (e) {} }
function limpiarCaches() { try { CacheService.getScriptCache().removeAll([CACHE_ACCESOS, CACHE_CAT]); } catch (e) {} MEMO = { tiempos: MEMO.tiempos || {} }; }
function leerAccesosHoja() {
  var ss = libroAccesos();
  var permisos = leerTablaDe(ss, 'Permisos');
  var set = {};
  permisos.forEach(function (p) {
    listaComas(p[MODULO]).forEach(function (f) { var m = f.match(/^Validar N(\d+)$/); if (m) set[Number(m[1])] = true; });
  });
  var niveles = Object.keys(set).map(Number).sort(function (a, b) { return a - b; }).map(function (k) { return 'N' + k; });
  return { niveles: niveles.length ? niveles : ['N1'], usuarios: leerTablaDe(ss, 'Usuarios').map(function (a) {
    var p = permisos.filter(function (x) { return clave(unidadDe(x)) === clave(unidadDe(a)) && clave(x['Rol']) === clave(a['Rol']); })[0] || {};
    var fun = funcionesDe(p[MODULO]);
    return {
      usuario: a['Usuario'], clave: a['Contraseña'], activo: clave(a['Activo']) !== 'NO', nombre: a['Nombre'] || a['Usuario'],
      unidad: unidadDe(a), rolHub: a['Rol'], funciones: fun, alcance: alcanceDe(p, fun),
      veSinAsignar: esSi(colPermisos(p, 'Edita sin asignación', 'Ve intervenciones sin asignación'))
    };
  }) };
}
// Columnas de Permisos con nombre nuevo (16-dic-2026); se aceptan los nombres anteriores.
function colPermisos(p, nuevo, anterior) { return (nuevo in p) ? p[nuevo] : p[anterior]; }
// «Alcance de edición» limita solo los procesos (registrar, validar, solicitar…). Lo publicado lo ven todos.
// En este módulo (corte en curso): con funciones de edición se ve solo el alcance; un usuario que solo
// consulta (alcance «Ninguno» o vacío) ve todo en modo lectura.
function alcanceDe(p, fun) {
  var alc = listaComas(colPermisos(p, 'Alcance de edición', 'Ve datos de')).filter(function (x) { return clave(x) !== 'NINGUNO'; });
  var soloConsulta = !fun.some(function (f) { return f !== 'Consulta' && f !== 'Ver'; });
  if (soloConsulta && !alc.length) return ['Todas'];
  return alc;
}
function perfilDe(fun) {
  if (fun.indexOf('Administrar') >= 0) return ROLES.ADMIN;
  if (fun.indexOf('Gestionar corte') >= 0) return ROLES.DIR;
  if (fun.indexOf('Validar N1') >= 0) return ROLES.ESP;
  if (fun.indexOf('Registrar') >= 0 || fun.indexOf('Solicitar') >= 0) return ROLES.PF;
  return ROLES.CONS;
}
function puede(u, f) { return (u.funciones || []).indexOf(f) >= 0; }
function esValidador(u) { return (u.funciones || []).some(function (f) { return /^Validar N\d+$/.test(f); }); }

// ── NIVELES DE VALIDACIÓN (salen de la matriz, no del código) ──────────────
// Los niveles del módulo son los «Validar Nk» que aparezcan en su columna de Permisos, en orden.
// Cada nivel lo valida cualquier usuario activo con esa función que vea la unidad de la intervención.
// Si para una intervención un nivel no tiene validador, se salta; el último nivel nunca se salta.
// El administrador (Administrar) puede validar o devolver en cualquier nivel.
function nivelesValidacion() {
  if (!MEMO.niveles) leerAccesos();
  return MEMO.niveles.slice();
}
function coberturaValidacion(niveles, cat, asign) {
  var cob = {}; niveles.forEach(function (n) { cob[n] = {}; });
  leerAccesos().forEach(function (a) {
    if (!a.activo || !a.conClave) return;
    niveles.forEach(function (n) {
      if (a.funciones.indexOf('Validar ' + n) < 0) return;
      unidadesVisibles({ usuario: a.usuario, unidad: a.unidad, alcance: a.alcance, veSinAsignar: a.veSinAsignar }, cat, asign)
        .forEach(function (s) { cob[n][s] = true; });
    });
  });
  return cob;
}
// Dónde está un reporte enviado: nivel pendiente, niveles saltados y si nadie puede validar el pendiente
function situacionValidacion(rep, unidad, niveles, cob) {
  var hechos = jsonSeguro(rep['Validaciones'], []).filter(function (h) { return !h.saltado; }).map(function (h) { return h.nivel; });
  var desde = 0; niveles.forEach(function (n, i) { if (hechos.indexOf(n) >= 0) desde = i + 1; });
  var saltados = [];
  for (var i = desde; i < niveles.length; i++) {
    var n = niveles[i];
    if (i === niveles.length - 1) return { pendiente: n, saltados: saltados, sinValidador: !cob[n][unidad] };
    if (!cob[n][unidad]) { saltados.push(n); continue; }
    return { pendiente: n, saltados: saltados, sinValidador: false };
  }
  return { pendiente: null, saltados: saltados, sinValidador: false };
}
// Especialistas a los que se puede asignar: alcance «Asignadas» y alguna función más que ver en el módulo
function asignables() {
  return leerAccesos().filter(function (a) {
    return a.activo && a.alcance.indexOf('Asignadas') >= 0 && a.funciones.some(function (f) { return f !== 'Ver' && f !== 'Consulta'; });
  });
}
var AMBITO_CARPETA = 'Carpeta Departamental', AMBITO_HR = 'Hoja de Ruta';
var TIPOS_CODIGO = ['CUI', 'IDEA', 'PENDIENTE', 'No aplica'];
// Ningún dato de identificación (código, CUI, crédito suplementario…) se cambia desde el reporte del corte:
// todos se cambian por «Solicitar corrección», que aprueba OMEI. Así no hay dos vías que se crucen.
var CAMPOS_CAMBIO_DIRECTO = [];
// Datos de identificación que se cambian por solicitud de corrección
var CAMPOS_IDENTIDAD = ['Tipo', 'Nombre de la intervención', 'Área de influencia', 'Tipo de Código', 'Código',
  'Tipo de Infraestructura', 'Tipo de Órgano ejecutor', 'Modalidad de ejecución', 'Crédito suplementario', 'Monto del crédito S/',
  'Hoja de Ruta', 'Cartera Priorizada', 'Relevancia sectorial', 'Incluida en'];
// Campos que se piden por «Solicitar corrección»: la identificación (sin el nombre, que no se modifica por esta vía)
// más el traspaso a otra unidad reportante (intervenciones que cambian de unidad según la fase).
var CAMPOS_CORRECCION = CAMPOS_IDENTIDAD.filter(function (k) { return k !== 'Nombre de la intervención'; }).concat(['Unidad reportante']);
// Catálogo fijo del Tipo de Órgano ejecutor (nivel de gobierno del ejecutor; verificable en el Banco de Inversiones para los CUI)
var FINANCIAMIENTO = ['SI', 'NO', 'NO REQUIERE'];   // financiamiento del año
var ORGANOS_EJECUTORES = ['NACIONAL', 'REGIONAL', 'PROVINCIAL', 'DISTRITAL'];
// La modalidad de ejecución no se reporta: es un dato fijo del universo y cambia solo por solicitud de corrección.
// Cada reporte guarda una copia (ver modalidadEnReporte) para el histórico y para comprobar la fase.
var CAMPOS_REPORTE = ['Monto reportado S/', 'Beneficiarios', 'Fase',
  'Financiamiento (SI/NO)', 'Estado situacional', 'Nivel de alerta'];
// Nivel de alerta: reporte libre de la unidad (sin reglas de coherencia con fase ni financiamiento)
var NIVELES_ALERTA = ['POR INICIAR', 'NORMAL', 'EN OBSERVACIÓN', 'EN ALERTA', 'CRÍTICO', 'CONCLUIDO / EN OPERACIÓN'];
function nivelAlertaDe(v) { var c = clave(v); for (var i = 0; i < NIVELES_ALERTA.length; i++) if (clave(NIVELES_ALERTA[i]) === c) return NIVELES_ALERTA[i]; return ''; }
var DEPARTAMENTOS = ['AMAZONAS', 'ÁNCASH', 'APURÍMAC', 'AREQUIPA', 'AYACUCHO', 'CAJAMARCA', 'CALLAO', 'CUSCO',
  'HUANCAVELICA', 'HUÁNUCO', 'ICA', 'JUNÍN', 'LA LIBERTAD', 'LAMBAYEQUE', 'LIMA', 'LORETO', 'MADRE DE DIOS',
  'MOQUEGUA', 'PASCO', 'PIURA', 'PUNO', 'SAN MARTÍN', 'TACNA', 'TUMBES', 'UCAYALI'];
var MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'setiembre', 'octubre', 'noviembre', 'diciembre'];


// ── ENTRADA WEB ────────────────────────────────────────────────────────────
function doPost(e) {
  var datos;
  try { datos = JSON.parse(e.postData.contents); }
  catch (err) { return responder({ ok: false, mensaje: 'Solicitud no válida' }); }
  return responder(procesar(datos));
}

function doGet() {
  return responder({ ok: true, mensaje: 'Web App Intervenciones MTC (beta) activo' });
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Punto único de entrada (también lo usa el modo demo)
// Registro por etapas (se ve en Apps Script → Ejecuciones → clic en la fila): si una ejecución
// se traba, la última etapa registrada indica dónde se quedó.
var T0 = 0;
// Si una operación no alcanzó a escribir en 30 s, se cancela sin grabar nada: el navegador deja de esperar
// a los 40 s y avisa que no se registró. Así nunca se graba «tarde» algo que el usuario ya dio por fallido.
var LIMITE_ESCRITURA = 30000;
function antesDeEscribir() {
  if (MEMO.escribiendo || !MEMO.limite) { MEMO.escribiendo = true; return; }
  if (Date.now() > MEMO.limite) throw new Error('VENCIDO');
  MEMO.escribiendo = true;   // una vez que empieza a escribir, la operación se completa entera
}
function marca(etapa) { if (!T0 || typeof window !== 'undefined') return; console.log('[' + (Date.now() - T0) + ' ms] ' + etapa); }
function procesar(d) {
  var t0 = Date.now(); T0 = t0; MEMO = { tiempos: {}, limite: t0 + LIMITE_ESCRITURA };
  marca('inicio · ' + (d && d.accion) + (d && d.items ? ' · ' + d.items.length + ' ítems' : ''));
  if (d && ['datos', 'verComo'].indexOf(d.accion) >= 0 || (d && (d.accion === 'login' || d.accion === 'loginHub') && d.conDatos)) { precargar(); marca('lectura en lote'); }   // las que escriben leen dentro de su turno
  var r = procesarAccion(d);
  marca('acción terminada · ok=' + (r && r.ok));
  // 2) La acción devuelve los datos ya actualizados: el navegador no hace un segundo viaje al servidor
  try {
    if (r && r.ok && d && d.conDatos && r.token !== undefined) r.datos = accDatos(r.usuario, { token: r.token });
    else if (r && r.ok && d && d.conDatos && d.accion !== 'datos' && d.accion !== 'salir' && !d.soloVerificar) { var u2 = sesion(d.token); if (u2) r.datos = accDatos(u2, d); }
  } catch (e) { console.error(e && e.stack || e); }
  var tm = MEMO.tiempos || {};
  marca('fin');
  if (r && typeof r === 'object') { compactar(r, 0); r._ms = { total: Date.now() - t0, lote: tm.lote === undefined ? 'no' : tm.lote, lecturas: tm.lecturas || 0, msLecturas: tm.msLecturas || 0 }; }
  return r;
}
// Las listas grandes viajan como tabla (encabezados una vez + filas), no como objetos con
// los nombres de columna repetidos en cada fila: el paquete pesa menos de la mitad.
// El navegador las vuelve a armar (expandir) apenas llegan.
function compactar(o, prof) {
  if (!o || typeof o !== 'object' || prof > 3) return;
  Object.keys(o).forEach(function (k) {
    var v = o[k];
    if (Array.isArray(v) && v.length >= 20 && v.every(function (x) { return x && typeof x === 'object' && !Array.isArray(x); })) {
      var claves = [], ix = {};
      v.forEach(function (x) { for (var c in x) if (!(c in ix)) { ix[c] = claves.length; claves.push(c); } });
      if (claves.some(function (c) { return v.some(function (x) { return x[c] && typeof x[c] === 'object'; }); })) return;
      o[k] = { __tabla: 1, k: claves, f: v.map(function (x) { return claves.map(function (c) { return x[c] === undefined ? null : x[c]; }); }) };
    } else if (v && typeof v === 'object' && !Array.isArray(v)) compactar(v, prof + 1);
  });
}
function procesarAccion(d) {
  try {
    if (!d || !d.accion) return { ok: false, mensaje: 'Falta la acción' };
    if (d.accion === 'login') return login(d.usuario, d.clave);
    if (d.accion === 'loginHub') return loginHub_(d.pase);
    var u = sesion(d.token);
    if (!u) return { ok: false, sesion: false, mensaje: 'La sesión expiró. Vuelve a ingresar.' };
    var acciones = {
      datos: accDatos, guardarReportes: accGuardarReportes, registrarAlta: accRegistrarAlta,
      solicitar: accSolicitar, revisarReportes: accRevisarReportes, resolverSolicitud: accResolverSolicitud,
      abrirCorte: accAbrirCorte, cargarFinanciera: accCargarFinanciera, publicarCorte: accPublicarCorte,
      guardarAsignaciones: accGuardarAsignaciones, editarUniverso: accEditarUniverso, salir: accSalir,
      verComo: accVerComo, restaurarPrueba: accRestaurarPrueba
    };
    var fn = acciones[d.accion];
    if (!fn) return { ok: false, mensaje: 'Acción no reconocida: ' + d.accion };
    if (d.accion === 'datos' || d.accion === 'salir' || d.accion === 'verComo') return fn(u, d);
    // Acciones que escriben: una a la vez. Lo que se leyó antes de obtener el turno se descarta y se
    // vuelve a leer, para no trabajar sobre datos que otro usuario acaba de cambiar.
    var lock = LockService.getScriptLock();
    marca('esperando turno');
    if (!lock.tryLock(20000)) return { ok: false, mensaje: 'El sistema está ocupado con otra operación. Intenta de nuevo en unos segundos.' };
    marca('turno obtenido');
    try { MEMO.hojas = {}; MEMO.posiciones = {}; precargar(); marca('lectura en lote'); var res = fn(u, d); marca('acción ejecutada'); return res; }
    finally { try { SpreadsheetApp.flush(); marca('escritura confirmada'); } catch (e) { marca('flush falló: ' + e); } lock.releaseLock(); }
  } catch (err) {
    if (err && err.message === 'VENCIDO') { marca('cancelada por demora: no se grabó nada'); return { ok: false, vencido: true, mensaje: 'El servidor demoró más de lo normal y la operación se canceló sin registrar nada. Vuelve a intentarlo.' }; }
    console.error(err && err.stack || err);
    return { ok: false, mensaje: 'Error: ' + (err && err.message || err) };
  }
}


// ── UTILIDADES ─────────────────────────────────────────────────────────────
function libro() {
  return CONFIG_INT.SPREADSHEET_ID ? SpreadsheetApp.openById(CONFIG_INT.SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}
function hoja(nombre, crear) {
  var ss = libro(); var h = ss.getSheetByName(nombre);
  if (!h && crear) h = ss.insertSheet(nombre);
  if (!h) throw new Error('No existe la pestaña «' + nombre + '». Ejecuta «Preparar base».');
  return h;
}
function txt(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function nombreNormal(v) { return txt(v).replace(/\s+/g, ' ').toUpperCase(); }
function clave(v) { return txt(v).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').toUpperCase(); }
function esSi(v) { return clave(v) === 'SI'; }
function ahora() { return Utilities.formatDate(new Date(), CONFIG_INT.ZONA, 'dd/MM/yyyy HH:mm'); }
function hoyTxt() { return Utilities.formatDate(new Date(), CONFIG_INT.ZONA, 'dd/MM/yyyy'); }
// ID reporte legible y único: intervención + fecha del corte (un reporte por intervención y corte)
function idReporte(cod, corte) { return cod + ' · ' + corte; }
// ID solicitud correlativo por año: SOL-2026-0001, SOL-2026-0002…
function idSolicitud() {
  var anio = hoyTxt().slice(-4), max = 0, re = new RegExp('^SOL-' + anio + '-(\\d+)$');
  leer(H.SOLICITUDES).forEach(function (x) { var m = txt(x['ID solicitud']).match(re); if (m && Number(m[1]) > max) max = Number(m[1]); });
  return 'SOL-' + anio + '-' + ('000' + (max + 1)).slice(-4);
}
function uuid() { return Utilities.getUuid().slice(0, 8).toUpperCase(); }

// "1,250,000.50" | "1 250 000" | 1250000 → número; '' → NaN
function num(v) {
  if (typeof v === 'number') return v;
  var t = txt(v).replace(/[S\/\s]/g, '').replace(/,/g, '');
  if (t === '' || t === '-') return NaN;
  var n = Number(t); return isNaN(n) ? NaN : n;
}
// "2167707 , 2167708; 2167715" → ['2167707','2167708','2167715']
function partirCodigos(v) {
  return txt(v).split(/[,;\/\n]+/).map(function (p) { return p.trim().replace(/\.0+$/, ''); })
    .filter(function (p) { return p && clave(p) !== 'NO APLICA' && clave(p) !== 'PENDIENTE'; });
}
// 1234567.8 → "1,234,568" (o con decimales)
function miles(n, dec) {
  var p = Number(n || 0).toFixed(dec || 0).split('.');
  p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return p.join('.');
}
function unirCodigos(lista) { return lista.join(', '); }
function normTipoCodigo(v) {
  var k = clave(v);
  if (k === 'CUI') return 'CUI'; if (k === 'IDEA') return 'IDEA'; if (k === 'PENDIENTE') return 'PENDIENTE';
  if (k === 'NO APLICA' || k === '') return 'No aplica';
  return txt(v);
}
// dd/mm/yyyy → número ordenable
function ordenFecha(s) {
  var m = txt(s).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? Number(m[3]) * 10000 + Number(m[2]) * 100 + Number(m[1]) : 0;
}
function textoCorte(corte) {
  var m = txt(corte).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? 'Corte del ' + Number(m[1]) + ' de ' + MESES[Number(m[2]) - 1] + ' de ' + m[3] : 'Corte del ' + corte;
}
function etiquetaCorte(corte) { var m = txt(corte).match(/^(\d{1,2})\/(\d{1,2})/); return m ? ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) : txt(corte); }
function anioCorte(corte) { var m = txt(corte).match(/(\d{4})$/); return m ? m[1] : Utilities.formatDate(new Date(), CONFIG_INT.ZONA, 'yyyy'); }
function jsonSeguro(s, def) { try { return s ? JSON.parse(s) : def; } catch (e) { return def; } }

// Tabla con encabezado en la fila 1. Devuelve objetos {encabezado: valor}.
function leer(nombre) {
  MEMO.hojas = MEMO.hojas || {};
  if (!MEMO.hojas[nombre]) MEMO.hojas[nombre] = leerSinMemo(nombre);
  return MEMO.hojas[nombre].map(function (o) { var c = {}; for (var k in o) c[k] = o[k]; return c; });   // copia: quien la modifique no altera la memoria
}
function olvidar(nombre) {
  if (MEMO.hojas) delete MEMO.hojas[nombre];
  if (MEMO.posiciones) delete MEMO.posiciones[nombre];
  if (/^Cat_/.test(nombre)) { MEMO.cat = null; try { CacheService.getScriptCache().remove(CACHE_CAT); } catch (e) {} }
}
function leerSinMemo(nombre) {
  var t0 = Date.now();
  var h = hoja(nombre); var v = h.getDataRange().getValues();
  if (MEMO.tiempos) { MEMO.tiempos.lecturas = (MEMO.tiempos.lecturas || 0) + 1; MEMO.tiempos.msLecturas = (MEMO.tiempos.msLecturas || 0) + Date.now() - t0; }
  return filasDe(v, nombre);
}
// Lee varias pestañas en UNA sola llamada (servicio avanzado «Google Sheets API»).
// Si el servicio no está activado, no hace nada y cada pestaña se lee como antes.
var HOJAS_LOTE = function () { return [H.CORTES, H.UNIVERSO, H.REPORTES, H.ULTIMO, H.SOLICITUDES, H.ASIGNACIONES, H.FINANCIERA]; };
function precargar() {
  if (typeof Sheets === 'undefined' || !Sheets.Spreadsheets) return;
  var t0 = Date.now();
  try {
    var nombres = HOJAS_LOTE();
    var res = Sheets.Spreadsheets.Values.batchGet(libro().getId(), {
      ranges: nombres.map(function (n) { return "'" + n.replace(/'/g, "''") + "'"; }),
      valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'FORMATTED_STRING' });
    MEMO.hojas = MEMO.hojas || {};
    (res.valueRanges || []).forEach(function (vr, i) { MEMO.hojas[nombres[i]] = filasDe(vr.values || [], nombres[i]); });
    MEMO.tiempos.lote = Date.now() - t0;
  } catch (e) { console.warn('Lectura en lote no disponible: ' + (e && e.message || e)); }
}
// Convierte la matriz de una pestaña en filas; recuerda en qué fila del Sheet está cada una
// (para poder actualizar solo las filas que cambian)
function filasDe(v, nombre) {
  if (!v.length) return [];
  var enc = v[0].map(txt);
  var filas = [], pos = [];
  for (var i = 1; i < v.length; i++) {
    var f = v[i] || [];
    if (!f.some(function (c) { return txt(c) !== ''; })) continue;
    var o = {}; for (var j = 0; j < enc.length; j++) if (enc[j]) o[enc[j]] = txt(f[j]);
    filas.push(o); pos.push(i + 1);
  }
  if (nombre) { MEMO.posiciones = MEMO.posiciones || {}; MEMO.posiciones[nombre] = { enc: enc, filas: pos }; }
  return filas;
}
// Escribe solo las filas indicadas (por su posición en lo leído) y agrega las nuevas al final.
// Si la pestaña no tiene el formato esperado o son muchas filas, la reescribe completa.
function completarEncabezado(nombre) {
  var enc = ENC[nombre]; if (!enc) return;
  var h = hoja(nombre, true); var n = h.getLastColumn();
  var act = n ? h.getRange(1, 1, 1, n).getValues()[0].map(txt) : [];
  while (act.length && !act[act.length - 1]) act.pop();
  if (act.length >= enc.length) return;
  if (act.join('|') !== enc.slice(0, act.length).join('|')) return;   // formato distinto: no se toca
  asegurarAncho(h, enc.length);
  h.getRange(1, act.length + 1, 1, enc.length - act.length).setValues([enc.slice(act.length)]);
}
// Si la cuadrícula tiene menos columnas que el encabezado, se agregan al final
function asegurarAncho(h, n) { var f = n - h.getMaxColumns(); if (f > 0) h.insertColumnsAfter(h.getMaxColumns(), f); }
function actualizarFilas(nombre, todas, indices) {
  antesDeEscribir();
  marca('actualizar filas · ' + nombre + ' · ' + indices.length);
  var p = (MEMO.posiciones || {})[nombre]; var enc = ENC[nombre];
  var encHoja = p ? p.enc.slice(0, enc.length).join('|') : '';
  if (!p || encHoja !== enc.join('|') || indices.length > 15) return escribir(nombre, todas);
  var h = hoja(nombre); var nuevos = [];
  indices.forEach(function (i) {
    if (i < p.filas.length) { var r = h.getRange(p.filas[i], 1, 1, enc.length); r.setNumberFormat('@'); r.setValues(aMatriz(nombre, [todas[i]])); }
    else nuevos.push(todas[i]);
  });
  olvidar(nombre);
  if (nuevos.length) agregar(nombre, nuevos);
}
function aMatriz(nombre, filas) {
  var enc = ENC[nombre];
  return filas.map(function (o) { return enc.map(function (k) { var x = o[k]; return x === undefined || x === null ? '' : String(x); }); });
}
// Reescribe la tabla completa (solo pestañas chicas)
function escribir(nombre, filas) {
  antesDeEscribir();
  marca('reescribir pestaña · ' + nombre + ' · ' + filas.length + ' filas');
  olvidar(nombre);
  var h = hoja(nombre, true); var enc = ENC[nombre];
  h.clearContents(); asegurarAncho(h, enc.length);
  h.getRange(1, 1, 1, enc.length).setValues([enc]);
  if (filas.length) {
    var r = h.getRange(2, 1, filas.length, enc.length);
    r.setNumberFormat('@');
    r.setValues(aMatriz(nombre, filas));
  }
}
function agregar(nombre, filas) {
  if (!filas.length) return;
  antesDeEscribir();
  completarEncabezado(nombre);
  olvidar(nombre);
  var h = hoja(nombre, true); var enc = ENC[nombre];
  if (h.getLastRow() === 0) h.getRange(1, 1, 1, enc.length).setValues([enc]);
  var r = h.getRange(h.getLastRow() + 1, 1, filas.length, enc.length);
  r.setNumberFormat('@');
  r.setValues(aMatriz(nombre, filas));
}
function anotar(usuario, accion, detalle) {
  agregar(H.BITACORA, [{ 'Fecha': ahora(), 'Usuario': usuario, 'Acción': accion, 'Detalle': detalle }]);
}


// ── CATÁLOGOS Y REGLAS ─────────────────────────────────────────────────────
function leerCatalogos() {
  if (MEMO.cat) return MEMO.cat;
  var c = cacheLeer(CACHE_CAT); if (c) { MEMO.cat = c; return c; }
  MEMO.cat = leerCatalogosHoja(); cacheGuardar(CACHE_CAT, MEMO.cat); return MEMO.cat;
}
function leerCatalogosHoja() {
  var cat = { unidades: {}, tipos: {}, modalidades: {}, ordenModalidades: [], listas: {} };
  leer(H.CAT_UNIDADES).forEach(function (r) {
    if (r['Sigla']) cat.unidades[r['Sigla']] = { sigla: r['Sigla'], nombre: r['Nombre'] || r['Sigla'], grupo: r['Grupo'] || '', organo: r['Órgano'] || '' };
  });
  leer(H.CAT_TIPOS).forEach(function (r) {
    if (!r['Tipo']) return;
    cat.tipos[r['Tipo']] = {
      tipo: r['Tipo'],
      codigos: txt(r['Tipos de código']).split(';').map(normTipoCodigo).filter(Boolean),
      datos: esSi(r['Datos de intervención']),
      modulo: esSi(r['Módulo Intervenciones MTC'])
    };
  });
  leer(H.CAT_MF).sort(function (a, b) { return Number(a['N°']) - Number(b['N°']); }).forEach(function (r) {
    var m = r['Modalidad']; if (!m) return;
    if (!cat.modalidades[m]) { cat.modalidades[m] = []; cat.ordenModalidades.push(m); }
    cat.modalidades[m].push({ fase: r['Fase'], etapa: r['Etapa'] });
  });
  leer(H.CAT_LISTAS).forEach(function (r) {
    if (!r['Lista'] || !r['Valor']) return;
    (cat.listas[r['Lista']] = cat.listas[r['Lista']] || []).push(r['Valor']);
  });
  if (!cat.listas['Departamento']) cat.listas['Departamento'] = DEPARTAMENTOS.slice();
  return cat;
}
function enLista(cat, lista, valor) {
  var k = clave(valor);
  return (cat.listas[lista] || []).some(function (v) { return clave(v) === k; });
}
function valorCatalogo(cat, lista, valor) {
  var k = clave(valor); var l = cat.listas[lista] || [];
  for (var i = 0; i < l.length; i++) if (clave(l[i]) === k) return l[i];
  return txt(valor);
}
function tipoDe(cat, tipo) { return cat.tipos[tipo] || null; }
function enModulo(cat, fila) {
  var t = tipoDe(cat, fila['Tipo']);
  return !!(t && t.modulo && esSi(fila['Vigente']));
}

// Reglas de la identificación (universo). Devuelve una lista de errores.
function validarIdentidad(d, cat) {
  var e = [];
  var t = tipoDe(cat, d['Tipo']);
  if (!t) { e.push('Tipo no válido'); return e; }
  if (!cat.unidades[d['Unidad reportante']]) e.push('Unidad reportante no válida');
  if (txt(d['Nombre de la intervención']).length < 10) e.push('Nombre de la intervención: mínimo 10 caracteres');
  var areas = txt(d['Área de influencia']).split(',').map(txt).filter(Boolean);
  if (!areas.length) e.push('Área de influencia obligatoria');
  else if (areas.some(function (a) { return clave(a) === 'NACIONAL'; })) { if (areas.length > 1) e.push('Área: «NACIONAL» va sola'); }
  else areas.forEach(function (a) { if (!enLista(cat, 'Departamento', a)) e.push('Departamento no válido: ' + a); });
  var tc = normTipoCodigo(d['Tipo de Código']);
  if (t.codigos.indexOf(tc) < 0) e.push('Tipo de Código «' + tc + '» no corresponde al tipo ' + t.tipo);
  var cods = partirCodigos(d['Código']);
  if (tc === 'CUI') {
    if (!cods.length) e.push('Ingresa al menos un CUI');
    cods.forEach(function (c) { if (!/^\d{7}$/.test(c)) e.push('CUI no válido (7 dígitos): ' + c); });
    if (cods.length !== new Set(cods).size) e.push('Hay CUI repetidos');
  } else if (tc === 'IDEA') {
    if (!cods.length) e.push('Ingresa al menos un código IDEA');
    cods.forEach(function (c) { if (!/^\d{5,7}$/.test(c)) e.push('Código IDEA no válido: ' + c); });
  }
  if (t.datos) {
    if (!enLista(cat, 'Tipo de Infraestructura', d['Tipo de Infraestructura'])) e.push('Tipo de Infraestructura no válido');
    if (!enLista(cat, 'Tipo de Órgano ejecutor', d['Tipo de Órgano ejecutor'])) e.push('Tipo de Órgano ejecutor no válido');
    if (!cat.modalidades[d['Modalidad de ejecución']]) e.push('Modalidad de ejecución no válida');
  }
  if (t.datos) {   // código, monto y crédito solo para los tipos con datos de intervención (Proyecto, Servicio)
    if (['SI', 'NO'].indexOf(clave(d['Crédito suplementario'])) < 0) e.push('Indica si tiene crédito suplementario');
    if (esSi(d['Crédito suplementario']) && !(num(d['Monto del crédito S/']) > 0)) e.push('Monto del crédito obligatorio (mayor que 0)');
  }
  if (['SI', 'NO'].indexOf(clave(d['Hoja de Ruta'])) < 0) e.push('Indica si forma parte de la Hoja de Ruta');
  if (esSi(d['Hoja de Ruta'])) {
    if (['SI', 'NO'].indexOf(clave(d['Cartera Priorizada'])) < 0) e.push('Indica si es Cartera Priorizada');
    if (txt(d['Relevancia sectorial']).length < 20) e.push('Relevancia sectorial: describe por qué es relevante (mínimo 20 caracteres)');
    txt(d['Incluida en']).split(';').map(txt).filter(Boolean).forEach(function (v) {
      if (!enLista(cat, 'Incluida en', v)) e.push('«Incluida en» no válido: ' + v);
    });
  }
  return e;
}
// Limpia los campos que no aplican y normaliza valores al catálogo
function normalizarIdentidad(d, cat) {
  var o = {}; CAMPOS_IDENTIDAD.forEach(function (k) { o[k] = txt(d[k]); });
  o['Unidad reportante'] = txt(d['Unidad reportante']);
  o['Nombre de la intervención'] = nombreNormal(o['Nombre de la intervención']);   // siempre en mayúsculas y sin saltos ni espacios dobles
  var t = tipoDe(cat, o['Tipo']);
  o['Tipo de Código'] = normTipoCodigo(o['Tipo de Código']);
  o['Código'] = (o['Tipo de Código'] === 'CUI' || o['Tipo de Código'] === 'IDEA') ? unirCodigos(partirCodigos(o['Código'])) : '';
  var areas = o['Área de influencia'].split(',').map(txt).filter(Boolean);
  o['Área de influencia'] = areas.some(function (a) { return clave(a) === 'NACIONAL'; }) ? 'NACIONAL'
    : areas.map(function (a) { return valorCatalogo(cat, 'Departamento', a); }).join(', ');
  if (t && !t.datos) { o['Tipo de Infraestructura'] = ''; o['Tipo de Órgano ejecutor'] = ''; o['Modalidad de ejecución'] = ''; }
  else {
    o['Tipo de Infraestructura'] = valorCatalogo(cat, 'Tipo de Infraestructura', o['Tipo de Infraestructura']);
    o['Tipo de Órgano ejecutor'] = valorCatalogo(cat, 'Tipo de Órgano ejecutor', o['Tipo de Órgano ejecutor']);
    o['Modalidad de ejecución'] = normModalidad(o['Modalidad de ejecución']);
  }
  if (t && !t.datos) { o['Crédito suplementario'] = ''; o['Monto del crédito S/'] = ''; }
  else {
    o['Crédito suplementario'] = esSi(o['Crédito suplementario']) ? 'SI' : 'NO';
    o['Monto del crédito S/'] = o['Crédito suplementario'] === 'SI' ? String(num(o['Monto del crédito S/'])) : '';
  }
  o['Hoja de Ruta'] = esSi(o['Hoja de Ruta']) ? 'SI' : 'NO';
  if (o['Hoja de Ruta'] === 'SI') {
    o['Cartera Priorizada'] = esSi(o['Cartera Priorizada']) ? 'SI' : 'NO';
    o['Relevancia sectorial'] = txt(o['Relevancia sectorial']);
    o['Incluida en'] = o['Incluida en'].split(';').map(txt).filter(Boolean)
      .map(function (v) { return valorCatalogo(cat, 'Incluida en', v); }).join('; ');
  } else { o['Cartera Priorizada'] = ''; o['Relevancia sectorial'] = ''; o['Incluida en'] = ''; }
  return o;
}

// Reglas del reporte del corte. tipoCodigo = el que quedará vigente (actual o propuesto).
function validarReporte(r, tipo, tipoCodigo, cat) {
  var e = []; var t = tipoDe(cat, tipo);
  if (txt(r['Estado situacional']).length < 15) e.push('Estado situacional: mínimo 15 caracteres');
  if (!t || !t.datos) return e;
  var fases = cat.modalidades[r['Modalidad de ejecución']];
  if (!fases) e.push('Falta la modalidad de ejecución en el universo: pídela con «Solicitar corrección»');
  else if (!fases.some(function (f) { return f.fase === r['Fase']; })) e.push('La fase no corresponde a la modalidad ' + r['Modalidad de ejecución']);
  if (FINANCIAMIENTO.indexOf(clave(r['Financiamiento (SI/NO)'])) < 0) e.push('Financiamiento: SI, NO o NO REQUIERE');
  if (!nivelAlertaDe(r['Nivel de alerta'])) e.push('Nivel de alerta: elige uno de la lista');
  // Monto y beneficiarios: pueden quedar vacíos (se avisa al registrar); solo se rechaza un valor inválido
  var b = num(r['Beneficiarios']); if (txt(r['Beneficiarios']) !== '' && (isNaN(b) || b < 0)) e.push('Beneficiarios: número no válido');
  var m = num(r['Monto reportado S/']); if (txt(r['Monto reportado S/']) !== '' && (isNaN(m) || m < 0)) e.push('Monto: número no válido');
  return e;
}
// modalidad: la del universo; no se toma de lo que envía la unidad
function normalizarReporte(r, tipo, cat, modalidad) {
  var o = {}; CAMPOS_REPORTE.forEach(function (k) { o[k] = txt(r[k]); });
  o['Modalidad de ejecución'] = txt(modalidad);
  var t = tipoDe(cat, tipo);
  if (!t || !t.datos) { ['Monto reportado S/', 'Beneficiarios', 'Modalidad de ejecución', 'Fase', 'Financiamiento (SI/NO)', 'Nivel de alerta'].forEach(function (k) { o[k] = ''; }); return o; }
  o['Nivel de alerta'] = nivelAlertaDe(o['Nivel de alerta']);
  var m = num(o['Monto reportado S/']); o['Monto reportado S/'] = isNaN(m) ? '' : String(m);
  var b = num(o['Beneficiarios']); o['Beneficiarios'] = isNaN(b) ? '' : String(b);
  var fz = clave(o['Financiamiento (SI/NO)']); o['Financiamiento (SI/NO)'] = FINANCIAMIENTO.indexOf(fz) >= 0 ? fz : '';
  return o;
}

// Cambios directos de identificación propuestos en el reporte {campo: valor}
function aplicarCambios(fila, cambios) {
  var o = {}; for (var k in fila) o[k] = fila[k];
  for (var c in cambios) o[c] = cambios[c];
  return o;
}


// ── SESIÓN ─────────────────────────────────────────────────────────────────
function login(usuario, claveTxt) {
  usuario = txt(usuario);
  var cache = CacheService.getScriptCache();
  var kInt = 'int_' + clave(usuario);
  var intentos = Number(cache.get(kInt) || 0);
  if (intentos >= CONFIG_INT.INTENTOS_LOGIN) return { ok: false, mensaje: 'Demasiados intentos. Espera 10 minutos.' };
  var acc = leerAccesos(true).filter(function (a) { return clave(a.usuario) === clave(usuario) && a.activo; })[0];
  if (!acc || !txt(acc.clave) || txt(acc.clave) !== txt(claveTxt)) {   // sin contraseña registrada no se ingresa
    cache.put(kInt, String(intentos + 1), 600);
    return { ok: false, mensaje: 'Usuario o contraseña incorrectos' };
  }
  cache.remove(kInt);
  if (!acc.funciones.length) return { ok: false, mensaje: 'Tu perfil (' + acc.unidad + ' · ' + acc.rolHub + ') no tiene acceso a ' + MODULO + '. Comunícate con el administrador de la plataforma.' };
  return abrirSesion(sesionDe(acc));
}
// Ingreso con la sesión del Hub (etapa 5 del ingreso único, 21-dic-2026). Propiedades del script:
//   MODO_ACCESO = HUB → la página entra con el pase del Hub (sin pedir contraseña); otro valor → ingreso anterior.
//   HUB_SECRETO       → el mismo valor del Apps Script «Acceso al Hub».
// Los permisos son los mismos del ingreso con contraseña (Usuarios y Permisos del piloto).
function loginHub_(pase) {
  var props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('MODO_ACCESO') || '').toUpperCase() !== 'HUB') return { ok: false, hubDesactivado: true, mensaje: 'Ingreso con la sesión del Hub no habilitado.' };
  var v = verificarPaseHub_(pase);
  if (!v.ok) return { ok: false, paseInvalido: true, mensaje: v.mensaje };
  // Al entrar se lee el piloto sin caché (y se renueva la caché): un cambio de permisos rige en el siguiente ingreso
  var acc = leerAccesos(true).filter(function (a) { return clave(a.usuario) === clave(v.usuario) && a.activo; })[0];
  if (!acc) return { ok: false, mensaje: 'Tu usuario no está activo.' };
  if (!acc.funciones.length) return { ok: false, mensaje: 'Tu perfil (' + acc.unidad + ' · ' + acc.rolHub + ') no tiene acceso a ' + MODULO + '. Comunícate con el administrador de la plataforma.' };
  return abrirSesion(sesionDe(acc));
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

function sesionDe(acc) {
  return { usuario: acc.usuario, nombre: acc.nombre, unidad: acc.unidad, rolHub: acc.rolHub, rol: perfilDe(acc.funciones),
    funciones: acc.funciones, alcance: acc.alcance, veSinAsignar: acc.veSinAsignar };
}
function abrirSesion(u) {
  var cache = CacheService.getScriptCache(); var token = Utilities.getUuid();
  cache.put('tok_' + token, JSON.stringify(u), CONFIG_INT.HORAS_SESION * 3600);
  return { ok: true, token: token, usuario: u };
}
function sesion(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var s = cache.get('tok_' + token); if (!s) return null;
  cache.put('tok_' + token, s, CONFIG_INT.HORAS_SESION * 3600);
  return JSON.parse(s);
}
// «Ver como»: el administrador entra con la perspectiva de otro perfil para probar el módulo.
// Lo que haga se registra con el usuario elegido y la marca «por <administrador>».
function accVerComo(u, d) {
  var admin = u.verComoDe || u.usuario;
  var real = leerAccesos().filter(function (a) { return clave(a.usuario) === clave(admin); })[0];
  if (!real || real.funciones.indexOf('Administrar') < 0) return { ok: false, mensaje: 'Solo el administrador puede ver como otro usuario' };
  if (d.volver) return abrirSesion(sesionDe(real));
  var acc = leerAccesos().filter(function (a) { return clave(a.usuario) === clave(d.usuario); })[0];
  if (!acc) return { ok: false, mensaje: 'Usuario no encontrado' };
  if (!acc.funciones.length) return { ok: false, mensaje: 'Ese perfil (' + acc.unidad + ' · ' + acc.rolHub + ') no tiene funciones en ' + MODULO };
  var s2 = sesionDe(acc); s2.verComoDe = admin;
  return abrirSesion(s2);   // la sesión anterior no se cierra: puede tener confirmaciones pendientes y vence sola
}
function perfilesParaVerComo() {
  var rep = {}; leer(H.UNIVERSO).forEach(function (r) { rep[txt(r['Unidad reportante'])] = true; });
  return leerAccesos().filter(function (a) { return a.funciones.length; })
    .map(function (a) { return { usuario: a.usuario, nombre: a.nombre, unidad: a.unidad, rol: a.rolHub, activo: a.activo, reporta: !!rep[a.unidad] }; });
}

// ── PUNTO DE RESTAURACIÓN (pruebas) ────────────────────────────────────────
// Guarda una copia de las pestañas de trabajo; restaurar las devuelve a ese estado y borra
// las pestañas creadas después (respaldos de cortes publicados en la prueba).
var PREFIJO_RESP = 'Respaldo · ';
function hojasDeTrabajo() { return [H.UNIVERSO, H.ULTIMO, H.REPORTES, H.HIST, H.SOLICITUDES, H.CORTES, H.FINANCIERA, H.ASIGNACIONES, H.ACTUAL, H.CUIS, H.KPIS, H.BITACORA]; }
function copiarHoja(ss, de, a) {
  var o = ss.getSheetByName(de); if (!o) return;
  var d = ss.getSheetByName(a) || ss.insertSheet(a); d.clearContents();
  var v = o.getDataRange().getValues();
  if (v.length && v[0].length) { var r = d.getRange(1, 1, v.length, v[0].length); r.setNumberFormat('@'); r.setValues(v); }
  return d;
}
function guardarPuntoRestauracion() {
  var ss = libro();
  hojasDeTrabajo().forEach(function (n) { var h = copiarHoja(ss, n, PREFIJO_RESP + n); if (h) h.hideSheet(); });
  var lista = ss.getSheets().map(function (h) { return [h.getName()]; });
  var hl = ss.getSheetByName(PREFIJO_RESP + 'hojas') || ss.insertSheet(PREFIJO_RESP + 'hojas'); hl.clearContents();
  hl.getRange(1, 1, lista.length, 1).setValues(lista); hl.hideSheet();
  return 'Punto de restauración guardado (' + hojasDeTrabajo().length + ' pestañas).';
}
function restaurarPuntoRestauracion() {
  var ss = libro(); var hl = ss.getSheetByName(PREFIJO_RESP + 'hojas');
  if (!hl) return 'No hay punto de restauración guardado.';
  hojasDeTrabajo().forEach(function (n) { if (ss.getSheetByName(PREFIJO_RESP + n)) copiarHoja(ss, PREFIJO_RESP + n, n); });
  limpiarCaches();
  completarEncabezado(H.UNIVERSO); olvidar(H.UNIVERSO); completarModalidad();   // por si el punto es anterior a la columna
  var antes = {}; hl.getDataRange().getValues().forEach(function (r) { antes[txt(r[0])] = true; });
  ss.getSheets().forEach(function (h) { var n = h.getName(); if (!antes[n] && n.indexOf(PREFIJO_RESP) !== 0) ss.deleteSheet(h); });
  return 'Datos de prueba reiniciados: la base volvió al punto de restauración.';
}
function accRestaurarPrueba(u, d) {
  if (!puede(u, 'Administrar') || u.verComoDe) return { ok: false, mensaje: 'Solo el administrador (con su propio usuario) puede reiniciar los datos' };
  if (txt(d.confirmar) !== 'REINICIAR') return { ok: false, mensaje: 'Escribe REINICIAR para confirmar' };
  var m = restaurarPuntoRestauracion(); anotar(u.usuario, 'Reinicio de datos de prueba', m);
  return { ok: /reiniciados/.test(m), mensaje: m };
}
function accSalir(u, d) { CacheService.getScriptCache().remove('tok_' + d.token); return { ok: true }; }
function esGestor(u) { return ['Gestionar corte', 'Administrar', 'Asignar'].some(function (f) { return puede(u, f); }); }
function puedeRevisar(u) { return esValidador(u) || esGestor(u); }

// Unidades que ve el usuario según «Alcance de edición» (antes «Ve datos de»):
//  Todas · Propia (la unidad o el órgano coincide con su Unidad / Órgano) · siglas de unidades ·
//  Asignadas: solo lo que tiene asignado (Carpeta Departamental por unidad); sin asignaciones no ve nada.
//  Con «Edita sin asignación» = SI, ve además todo lo que no tiene especialista asignado.
function unidadesVisibles(u, cat, asign) {
  var todas = Object.keys(cat.unidades);
  var alc = u.alcance || [];
  if (alc.indexOf('Todas') >= 0) return todas;
  var propia = function (s) { return clave(s) === clave(u.unidad) || clave((cat.unidades[s] || {}).organo) === clave(u.unidad); };
  var vis = {};
  todas.forEach(function (s) { if ((alc.indexOf('Propia') >= 0 && propia(s)) || alc.indexOf(s) >= 0) vis[s] = true; });
  if (alc.indexOf('Asignadas') >= 0) {
    var vig = asign.filter(function (a) { return a['Ámbito'] === AMBITO_CARPETA && !a['Hasta']; });
    vig.forEach(function (a) { if (clave(a['Especialista']) === clave(u.usuario)) vis[a['Clave']] = true; });
    if (u.veSinAsignar) todas.forEach(function (s) { if (!vig.some(function (a) { return a['Clave'] === s; })) vis[s] = true; });
  }
  return todas.filter(function (s) { return vis[s]; });
}
// Alertas del corte (solo para el administrador, que es quien tiene acceso a los Sheets)
function alertasCorte(corte, cat, universo, reportes, niveles, cob) {
  var rep = {}; reportes.forEach(function (r) { rep[r['COD INTERNO']] = r; });
  var alcance = universo.filter(function (r) { return enModulo(cat, r); });
  var sinValidador = [], saltados = [], sinEnviar = {};
  alcance.forEach(function (r) {
    var x = rep[r['COD INTERNO']]; var un = r['Unidad reportante'];
    if (!x || ['Pendiente', 'Borrador', 'Devuelto'].indexOf(x['Estado']) >= 0) { sinEnviar[un] = (sinEnviar[un] || 0) + 1; return; }
    var org = txt((cat.unidades[un] || {}).organo);
    var previsto = !org || org === '-';
    var sal = jsonSeguro(x['Validaciones'], []).filter(function (h) { return h.saltado; }).map(function (h) { return h.nivel; });
    if (x['Estado'] === 'Enviado') {
      var sit = situacionValidacion(x, un, niveles, cob);
      sal = sal.concat(sit.saltados);
      if (sit.sinValidador) sinValidador.push({ cod: r['COD INTERNO'], unidad: un, nivel: sit.pendiente });
    }
    if (sal.length) saltados.push({ cod: r['COD INTERNO'], unidad: un, niveles: sal.join(', '), previsto: previsto });
  });
  // Unidades con intervenciones en el corte y sin ningún usuario activo (con contraseña) que pueda registrar
  var registran = {};
  leerAccesos().forEach(function (a) {
    if (!a.activo || !a.conClave || a.funciones.indexOf('Registrar') < 0 || a.funciones.indexOf('Administrar') >= 0) return;   // el administrador no cuenta como usuario de la unidad
    unidadesVisibles({ usuario: a.usuario, unidad: a.unidad, alcance: a.alcance, veSinAsignar: a.veSinAsignar }, cat, []).forEach(function (s) { registran[s] = true; });
  });
  var unidades = {}; alcance.forEach(function (r) { unidades[r['Unidad reportante']] = true; });
  return {
    sinValidador: sinValidador, saltados: saltados,
    sinRegistrador: Object.keys(unidades).filter(function (s) { return !registran[s]; }).sort(),
    sinEnviar: Object.keys(sinEnviar).sort().map(function (s) { return { unidad: s, n: sinEnviar[s] }; })
  };
}
// Unidades dentro del «Alcance de edición» del usuario (rige todas sus funciones: registrar, solicitar, validar…)
function alcanceUnidades(u, cat, asign) {
  var vis = {}; unidadesVisibles(u, cat || leerCatalogos(), asign || leer(H.ASIGNACIONES)).forEach(function (s) { vis[s] = true; });
  return vis;
}
function corteAbierto() {
  return leer(H.CORTES).filter(function (c) { return c['Estado'] === 'Abierto'; })[0] || null;
}


// ── ACCIÓN: DATOS (carga inicial de la página) ─────────────────────────────
function accDatos(u) {
  var cat = leerCatalogos();
  var asign = leer(H.ASIGNACIONES);
  var visibles = unidadesVisibles(u, cat, asign);
  var vis = {}; visibles.forEach(function (s) { vis[s] = true; });
  var universo = leer(H.UNIVERSO);
  var cortes = leer(H.CORTES);
  var abierto = cortes.filter(function (c) { return c['Estado'] === 'Abierto'; })[0] || null;
  var publicados = cortes.filter(function (c) { return c['Estado'] === 'Publicado'; })
    .sort(function (a, b) { return ordenFecha(b['Corte']) - ordenFecha(a['Corte']); });
  var res = {
    ok: true, usuario: u, catalogos: cat, corte: abierto, ultimoPublicado: publicados[0] || null, unidadesAlcance: visibles,
    universo: universo.filter(function (r) { return vis[r['Unidad reportante']]; }),
    reportes: abierto ? leer(H.REPORTES).filter(function (r) { return r['Corte'] === abierto['Corte'] && vis[r['Unidad reportante']]; }) : [],
    ultimos: leer(H.ULTIMO).filter(function (r) { return vis[r['Unidad reportante']]; }),
    // El punto focal también ve los cambios de unidad que le van a llegar (solo lectura; los resuelve OMEI)
    solicitudes: leer(H.SOLICITUDES).filter(function (s) {
      return vis[s['Unidad reportante']] || (puede(u, 'Registrar') && s['Tipo'] === 'Corrección' && vis[jsonSeguro(s['Datos'], {})['Unidad reportante']]);
    }).map(function (s) {
      if (vis[s['Unidad reportante']]) return s;
      var o = {}; for (var k in s) o[k] = s[k];
      var f = universo.filter(function (r) { return r['COD INTERNO'] === s['COD INTERNO']; })[0];
      o['Nombre'] = f ? f['Nombre de la intervención'] : ''; return o;
    }),
    // Para avisos de duplicados en todo el universo vigente (nombre y CUI), sin datos sensibles
    indice: universo.filter(function (r) { return esSi(r['Vigente']); }).map(function (r) {
      return [r['COD INTERNO'], r['Unidad reportante'], r['Nombre de la intervención'], r['Tipo de Código'] === 'CUI' ? r['Código'] : ''];
    })
  };
  if (u.rol !== ROLES.PF) res.asignaciones = asign.filter(function (a) { return !a['Hasta']; });   // quién tiene cada unidad (lectura)
  // Validación por niveles: dónde está cada reporte enviado y si este usuario puede validarlo
  if (abierto && (puedeRevisar(u) || puede(u, 'Administrar'))) {
    var niveles = nivelesValidacion(); var cob = coberturaValidacion(niveles, cat, asign); var esAdm = puede(u, 'Administrar');
    res.niveles = niveles;
    res.reportes.forEach(function (r) {
      if (r['Estado'] !== 'Enviado') return;
      var sit = situacionValidacion(r, r['Unidad reportante'], niveles, cob);
      r['Nivel pendiente'] = sit.pendiente || ''; r['Sin validador'] = sit.sinValidador ? 'SI' : '';
      r['Puedo validar'] = (esAdm || puede(u, 'Validar ' + sit.pendiente)) ? 'SI' : 'NO';
    });
    if (esAdm || puede(u, 'Gestionar corte')) res.alertas = alertasCorte(abierto, cat, universo, res.reportes, niveles, cob);   // quien gestiona el corte
    if (esGestor(u)) { var estP = estadoPublicacion(abierto, cat, universo, leer(H.REPORTES), leer(H.SOLICITUDES)); res.publicacion = { ok: true, listo: estP.listo, faltan: estP.faltan }; }
  }
  // Herramientas de prueba del administrador: «Ver como» y punto de restauración
  if (puede(u, 'Administrar') || u.verComoDe) {
    res.perfiles = perfilesParaVerComo();
    res.puntoRestauracion = !!libro().getSheetByName(PREFIJO_RESP + 'hojas');
  }
  if (puedeRevisar(u)) {
    res.especialistas = asignables().map(function (a) { return { usuario: a.usuario, nombre: a.nombre, unidad: a.unidad }; });
  }
  if (esGestor(u)) {
    var fin = leer(H.FINANCIERA);
    res.financiera = { n: fin.length, fecha: fin.length ? fin[0]['Fecha de consulta'] : '',
      cuis: fin.map(function (f) { return f['CUI']; }) };
    res.cortes = cortes;
    res.hojaDeRuta = universo.filter(function (r) { return esSi(r['Vigente']) && esSi(r['Hoja de Ruta']); })
      .map(function (r) { return { cod: r['COD INTERNO'], nombre: r['Nombre de la intervención'], unidad: r['Unidad reportante'], cartera: r['Cartera Priorizada'] }; });
  }
  return res;
}


// ── ACCIÓN: GUARDAR REPORTES (punto focal; también carga de la matriz) ──────
// d.items = [{cod, campos:{...CAMPOS_REPORTE}, cambios:{campo:valor}, motivo, enviar:bool}]
function accGuardarReportes(u, d) {
  var corte = corteAbierto(); if (!corte) return { ok: false, mensaje: 'No hay un corte abierto' };
  var cat = leerCatalogos();
  var universo = leer(H.UNIVERSO); var porCod = {}; universo.forEach(function (r) { porCod[r['COD INTERNO']] = r; });
  var reportes = leer(H.REPORTES); var idx = {};
  reportes.forEach(function (r, i) { if (r['Corte'] === corte['Corte'] && r['COD INTERNO']) idx[r['COD INTERNO']] = i; });
  var errores = [], guardados = 0, cambiados = [], salida = [];
  var alc = alcanceUnidades(u, cat);
  (d.items || []).forEach(function (it) {
    var fila = porCod[it.cod];
    if (!fila) { errores.push(it.cod + ': no existe en el universo'); return; }
    if (!puede(u, 'Registrar')) { errores.push('Tu perfil no registra reportes; las correcciones se hacen al validar'); return; }
    if (!alc[fila['Unidad reportante']]) { errores.push(it.cod + ': no está dentro de tu alcance'); return; }
    if (!enModulo(cat, fila)) { errores.push(it.cod + ': no forma parte del módulo'); return; }
    var previo = idx[it.cod] !== undefined ? reportes[idx[it.cod]] : null;
    if (previo && previo['Estado'] === 'Validado') { errores.push(it.cod + ': ya fue validado'); return; }
    // Lo enviado no se modifica por ningún medio: queda así hasta que OMEI lo valide o lo devuelva
    if (previo && previo['Estado'] === 'Enviado') { errores.push(it.cod + ': ya fue enviado; no se puede modificar mientras esté en validación'); return; }
    if (Object.keys(it.cambios || {}).some(function (k) { return txt(it.cambios[k]) !== txt(fila[k]); })) {
      errores.push(it.cod + ': el código y el crédito se cambian con «Solicitar corrección»'); return;
    }
    var cambios = {};
    Object.keys(it.cambios || {}).forEach(function (k) {
      if (CAMPOS_CAMBIO_DIRECTO.indexOf(k) >= 0 && txt(it.cambios[k]) !== txt(fila[k])) cambios[k] = txt(it.cambios[k]);
    });
    if (Object.keys(cambios).length && txt(it.motivo).length < 5) { errores.push(it.cod + ': indica el motivo del cambio de código o crédito'); return; }
    var propuesta = normalizarIdentidad(aplicarCambios(fila, cambios), cat);
    var rep = normalizarReporte(it.campos || {}, fila['Tipo'], cat, fila['Modalidad de ejecución']);
    var err = Object.keys(cambios).length ? validarIdentidad(aplicarCambios(propuesta, { 'Unidad reportante': fila['Unidad reportante'] }), cat) : [];
    if (it.enviar) err = err.concat(validarReporte(rep, fila['Tipo'], propuesta['Tipo de Código'], cat));
    if (err.length) { errores.push(it.cod + ': ' + err.join('; ')); return; }
    var cambiosNorm = {}; Object.keys(cambios).forEach(function (k) { cambiosNorm[k] = propuesta[k]; });
    var o = previo || { 'ID reporte': idReporte(it.cod, corte['Corte']), 'Corte': corte['Corte'], 'COD INTERNO': it.cod, 'Unidad reportante': fila['Unidad reportante'] };
    CAMPOS_REPORTE.concat(['Modalidad de ejecución']).forEach(function (k) { o[k] = rep[k]; });
    o['Cambios de identificación'] = Object.keys(cambiosNorm).length ? JSON.stringify(cambiosNorm) : '';
    o['Motivo de los cambios'] = Object.keys(cambiosNorm).length ? txt(it.motivo) : '';
    o['Estado'] = it.enviar ? 'Enviado' : 'Borrador';
    o['Validaciones'] = ''; o['Nivel pendiente'] = '';   // un reenvío empieza la validación desde el primer nivel
    o['Registrado por'] = u.usuario; o['Fecha de registro'] = ahora();
    if (previo) reportes[idx[it.cod]] = o; else { idx[it.cod] = reportes.length; reportes.push(o); }
    if (cambiados.indexOf(idx[it.cod]) < 0) cambiados.push(idx[it.cod]);
    salida.push(o); guardados++;
  });
  if (guardados) { actualizarFilas(H.REPORTES, reportes, cambiados); anotar(u.usuario, 'Guardar reportes', guardados + ' reportes del corte ' + corte['Corte']); }
  return { ok: errores.length === 0, guardados: guardados, errores: errores, filas: salida,
    mensaje: errores.length ? 'Se guardaron ' + guardados + '. Revisa: ' + errores.slice(0, 5).join(' | ') + (errores.length > 5 ? ' …' : '') : 'Se guardaron ' + guardados };
}


// ── ACCIÓN: ALTA DE INTERVENCIÓN (función «Solicitar», dentro del alcance) ─────────────────────────────
// d.identidad = {CAMPOS_IDENTIDAD}, d.reporte = {CAMPOS_REPORTE}
function accRegistrarAlta(u, d) {
  if (!puede(u, 'Solicitar')) return { ok: false, mensaje: 'Tu perfil no registra altas; las registra la unidad y OMEI las valida' };
  var cat = leerCatalogos(); var corte = corteAbierto();
  // Unidad del alta: la elegida (si el alcance abarca varias) o la única del alcance
  var alc = alcanceUnidades(u, cat), unidades = Object.keys(alc);
  var unidad = txt((d.identidad || {})['Unidad reportante']) || (unidades.length === 1 ? unidades[0] : '');
  if (!unidad) return { ok: false, mensaje: 'Elige la unidad reportante de la nueva intervención' };
  if (!alc[unidad]) return { ok: false, mensaje: 'La unidad ' + unidad + ' no está dentro de tu alcance' };
  var ident = normalizarIdentidad(aplicarCambios(d.identidad || {}, { 'Unidad reportante': unidad }), cat);
  ident['Unidad reportante'] = unidad;
  var rep = normalizarReporte(d.reporte || {}, ident['Tipo'], cat, ident['Modalidad de ejecución']);
  var err = validarIdentidad(ident, cat).concat(validarReporte(rep, ident['Tipo'], ident['Tipo de Código'], cat));
  if (err.length) return { ok: false, mensaje: err.join('; '), errores: err };
  var datos = { identidad: ident, reporte: rep };
  var s = { 'ID solicitud': idSolicitud(), 'Tipo': 'Alta', 'Corte': corte ? corte['Corte'] : '', 'COD INTERNO': '',
    'Unidad reportante': unidad, 'Datos': JSON.stringify(datos), 'Motivo': txt(d.motivo), 'Estado': 'Pendiente',
    'Solicitado por': u.usuario, 'Fecha de solicitud': ahora() };
  agregar(H.SOLICITUDES, [s]);
  anotar(u.usuario, 'Alta solicitada', s['ID solicitud'] + ' · ' + ident['Nombre de la intervención']);
  return { ok: true, id: s['ID solicitud'], mensaje: 'Alta registrada y enviada a OMEI' };
}


// ── ACCIÓN: SOLICITAR BAJA O CORRECCIÓN (función «Solicitar», dentro del alcance) ──────────────────────
function accSolicitar(u, d) {
  if (!puede(u, 'Solicitar')) return { ok: false, mensaje: 'Tu perfil no registra solicitudes' };
  if (['Baja', 'Corrección'].indexOf(d.tipo) < 0) return { ok: false, mensaje: 'Tipo de solicitud no válido' };
  var fila = leer(H.UNIVERSO).filter(function (r) { return r['COD INTERNO'] === d.cod; })[0];
  if (!fila || !alcanceUnidades(u)[fila['Unidad reportante']]) return { ok: false, mensaje: 'La intervención no está dentro de tu alcance' };
  if (txt(d.motivo).length < 5) return { ok: false, mensaje: 'Indica el motivo' };
  var datos = {};
  if (d.tipo === 'Corrección') {
    var cat = leerCatalogos();
    var cambios = {};
    if (d.cambios && 'Nombre de la intervención' in d.cambios && nombreNormal(d.cambios['Nombre de la intervención']) !== nombreNormal(fila['Nombre de la intervención']))
      return { ok: false, mensaje: 'El nombre de la intervención no se modifica por solicitud de corrección' };
    Object.keys(d.cambios || {}).forEach(function (k) { if (CAMPOS_CORRECCION.indexOf(k) >= 0 && txt(d.cambios[k]) !== txt(fila[k])) cambios[k] = d.cambios[k]; });
    if (!Object.keys(cambios).length) return { ok: false, mensaje: 'No hay cambios' };
    var prop = normalizarIdentidad(aplicarCambios(fila, cambios), cat);
    var err = validarIdentidad(prop, cat); if (err.length) return { ok: false, mensaje: err.join('; ') };
    Object.keys(cambios).forEach(function (k) { datos[k] = prop[k]; });
    ['Cartera Priorizada', 'Relevancia sectorial', 'Incluida en', 'Monto del crédito S/', 'Código'].forEach(function (k) { if (prop[k] !== fila[k]) datos[k] = prop[k]; });
  }
  var pend = leer(H.SOLICITUDES).some(function (s) { return s['COD INTERNO'] === d.cod && s['Estado'] === 'Pendiente' && s['Tipo'] === d.tipo; });
  if (pend) return { ok: false, mensaje: 'Ya hay una solicitud de ' + d.tipo.toLowerCase() + ' pendiente para ' + d.cod };
  var corte = corteAbierto();
  var s = { 'ID solicitud': idSolicitud(), 'Tipo': d.tipo, 'Corte': corte ? corte['Corte'] : '', 'COD INTERNO': d.cod,
    'Unidad reportante': fila['Unidad reportante'], 'Datos': JSON.stringify(datos), 'Motivo': txt(d.motivo), 'Estado': 'Pendiente',
    'Solicitado por': u.usuario, 'Fecha de solicitud': ahora() };
  agregar(H.SOLICITUDES, [s]);
  anotar(u.usuario, d.tipo + ' solicitada', s['ID solicitud'] + ' · ' + d.cod);
  return { ok: true, id: s['ID solicitud'], mensaje: 'Solicitud enviada a OMEI' };
}


// ── ACCIÓN: REVISAR REPORTES (especialista) ────────────────────────────────
// d.items = [{cod, accion:'validar'|'devolver', campos:{...} (finales), cambios:{...} (finales), sustento, observacion}]
// Si el especialista modifica algo frente a lo que envió la unidad, se guarda como corrección y el sustento es obligatorio.
function accRevisarReportes(u, d) {
  var esAdmin = puede(u, 'Administrar');
  if (!esAdmin && !esValidador(u)) return { ok: false, mensaje: 'Tu perfil no valida reportes' };
  var corte = corteAbierto(); if (!corte) return { ok: false, mensaje: 'No hay un corte abierto' };
  var cat = leerCatalogos(); var asign = leer(H.ASIGNACIONES);
  var niveles = nivelesValidacion(); var cob = coberturaValidacion(niveles, cat, asign);
  var vis = {}; unidadesVisibles(u, cat, asign).forEach(function (s) { vis[s] = true; });
  var universo = leer(H.UNIVERSO); var porCod = {}; universo.forEach(function (r, i) { porCod[r['COD INTERNO']] = i; });
  var reportes = leer(H.REPORTES); var idx = {};
  reportes.forEach(function (r, i) { if (r['Corte'] === corte['Corte'] && r['COD INTERNO']) idx[r['COD INTERNO']] = i; });
  var errores = [], hechos = 0, univCambio = false, cambiados = [], univCambiados = [];
  var marcar = function (i) { if (cambiados.indexOf(i) < 0) cambiados.push(i); };
  (d.items || []).forEach(function (it) {
    var iu = porCod[it.cod]; var fila = iu !== undefined ? universo[iu] : null;
    if (!fila) { errores.push(it.cod + ': no existe'); return; }
    if (!vis[fila['Unidad reportante']]) { errores.push(it.cod + ': no está a tu cargo'); return; }
    var ir = idx[it.cod];
    if (ir === undefined) { errores.push(it.cod + ': la unidad aún no registra su reporte'); return; }
    var rep = reportes[ir];
    if (rep['Estado'] === 'Validado') { errores.push(it.cod + ': ya validado'); return; }
    var sit = situacionValidacion(rep, fila['Unidad reportante'], niveles, cob);
    if (rep['Estado'] === 'Enviado' && !esAdmin && !puede(u, 'Validar ' + sit.pendiente)) {
      errores.push(it.cod + ': está pendiente de validación en ' + sit.pendiente); return;
    }
    if (it.accion === 'devolver') {
      if (txt(it.observacion).length < 5) { errores.push(it.cod + ': escribe la observación para la unidad'); return; }
      // Vuelve a la unidad y empieza de cero
      rep['Estado'] = 'Devuelto'; rep['Observación'] = txt(it.observacion) + (sit.pendiente ? ' (' + sit.pendiente + ')' : '');
      rep['Validaciones'] = ''; rep['Nivel pendiente'] = '';
      rep['Revisado por'] = u.usuario; rep['Fecha de revisión'] = ahora(); marcar(ir); hechos++; return;
    }
    if (it.accion !== 'validar') { errores.push(it.cod + ': acción no válida'); return; }
    if (rep['Estado'] !== 'Enviado') { errores.push(it.cod + ': solo se valida un reporte enviado por la unidad'); return; }
    // Valores de la unidad
    var cambiosUnidad = jsonSeguro(rep['Cambios de identificación'], {});
    var repUnidad = { 'Modalidad de ejecución': fila['Modalidad de ejecución'] }; CAMPOS_REPORTE.forEach(function (k) { repUnidad[k] = rep[k]; });
    // Valores finales (OMEI puede corregir)
    var camposFin = it.campos ? normalizarReporte(it.campos, fila['Tipo'], cat, fila['Modalidad de ejecución']) : repUnidad;
    var cambiosFin = it.cambios ? it.cambios : cambiosUnidad;
    var limpios = {}; Object.keys(cambiosFin).forEach(function (k) {
      if (CAMPOS_CAMBIO_DIRECTO.indexOf(k) >= 0 && txt(cambiosFin[k]) !== txt(fila[k])) limpios[k] = cambiosFin[k];
    });
    var ident = normalizarIdentidad(aplicarCambios(fila, limpios), cat); ident['Unidad reportante'] = fila['Unidad reportante'];
    var err = (Object.keys(limpios).length ? validarIdentidad(ident, cat) : [])
      .concat(validarReporte(camposFin, fila['Tipo'], ident['Tipo de Código'], cat));
    if (err.length) { errores.push(it.cod + ': ' + err.join('; ')); return; }
    // Correcciones OMEI = diferencias entre lo enviado por la unidad y lo validado
    var corr = [];
    CAMPOS_REPORTE.forEach(function (k) { if (txt(repUnidad[k]) !== txt(camposFin[k])) corr.push({ campo: k, unidad: repUnidad[k], omei: camposFin[k], nivel: sit.pendiente }); });
    CAMPOS_CAMBIO_DIRECTO.forEach(function (k) {
      var vu = k in cambiosUnidad ? txt(cambiosUnidad[k]) : txt(fila[k]); var vf = txt(ident[k]);
      if (vu !== vf) corr.push({ campo: k, unidad: vu, omei: vf });
    });
    if (corr.length && txt(it.sustento).length < 5) { errores.push(it.cod + ': indica el sustento de la corrección'); return; }
    CAMPOS_REPORTE.concat(['Modalidad de ejecución']).forEach(function (k) { rep[k] = camposFin[k]; });
    var corrPrev = jsonSeguro(rep['Correcciones OMEI'], []);
    if (corr.length) { rep['Correcciones OMEI'] = JSON.stringify(corrPrev.concat(corr)); rep['Sustento OMEI'] = [rep['Sustento OMEI'], txt(it.sustento)].filter(Boolean).join(' | '); }
    // Rastro: niveles saltados y el nivel validado (con marca si lo validó el administrador sin tener la función)
    var val = jsonSeguro(rep['Validaciones'], []);
    sit.saltados.forEach(function (n) { val.push({ nivel: n, saltado: true, fecha: ahora() }); });
    val.push({ nivel: sit.pendiente, por: u.usuario, fecha: ahora(), admin: !puede(u, 'Validar ' + sit.pendiente) });
    rep['Validaciones'] = JSON.stringify(val);
    var sig = situacionValidacion(rep, fila['Unidad reportante'], niveles, cob);
    rep['Estado'] = sig.pendiente ? 'Enviado' : 'Validado'; rep['Nivel pendiente'] = sig.pendiente || ''; rep['Observación'] = '';
    rep['Revisado por'] = u.usuario; rep['Fecha de revisión'] = ahora();
    // Aplica al universo los cambios de identificación validados
    var aplicados = {};
    CAMPOS_CAMBIO_DIRECTO.forEach(function (k) { if (txt(ident[k]) !== txt(fila[k])) aplicados[k] = ident[k]; });
    if (Object.keys(aplicados).length) {
      Object.keys(aplicados).forEach(function (k) { fila[k] = aplicados[k]; });
      fila['Última modificación'] = ahora(); fila['Modificado por'] = u.usuario; univCambio = true; univCambiados.push(iu);
      anotar(u.usuario, 'Cambio de identificación', it.cod + ' · ' + JSON.stringify(aplicados));
    }
    marcar(ir); hechos++;
  });
  // Orden pensado por si la ejecución se corta: primero el universo (repetirlo no hace daño), luego el
  // reporte (lo que cambia el estado) y al final la bitácora
  if (univCambio) actualizarFilas(H.UNIVERSO, universo, univCambiados);
  if (hechos) actualizarFilas(H.REPORTES, reportes, cambiados);
  if (hechos) anotar(u.usuario, 'Revisión', hechos + ' reportes del corte ' + corte['Corte']);
  // Filas resultantes, con la misma anotación que en «datos», para que la pantalla se actualice sin recargar todo
  var filas = cambiados.map(function (i) { var r = {}; for (var k in reportes[i]) r[k] = reportes[i][k]; return r; });
  filas.forEach(function (r) {
    r['Nivel pendiente'] = ''; r['Sin validador'] = ''; r['Puedo validar'] = '';
    if (r['Estado'] !== 'Enviado') return;
    var sit = situacionValidacion(r, r['Unidad reportante'], niveles, cob);
    r['Nivel pendiente'] = sit.pendiente || ''; r['Sin validador'] = sit.sinValidador ? 'SI' : '';
    r['Puedo validar'] = (esAdmin || puede(u, 'Validar ' + sit.pendiente)) ? 'SI' : 'NO';
  });
  return { ok: errores.length === 0, hechos: hechos, errores: errores, filas: filas, universo: univCambiados.map(function (i) { return universo[i]; }),
    mensaje: errores.length ? 'Listo: ' + hechos + '. Revisa: ' + errores.slice(0, 5).join(' | ') : 'Listo: ' + hechos };
}


// ── ACCIÓN: RESOLVER SOLICITUD (especialista) ──────────────────────────────
// d = {id, decision:'aprobar'|'rechazar', identidad?, reporte?, cambios?, codAsignado?, sustento}
function accResolverSolicitud(u, d) {
  var nivs = nivelesValidacion();
  if (!puede(u, 'Administrar') && !puede(u, 'Validar ' + nivs[nivs.length - 1])) return { ok: false, mensaje: 'Las solicitudes las resuelve el último nivel de validación (' + nivs[nivs.length - 1] + ')' };
  var cat = leerCatalogos(); var asign = leer(H.ASIGNACIONES);
  var vis = {}; unidadesVisibles(u, cat, asign).forEach(function (s) { vis[s] = true; });
  var sols = leer(H.SOLICITUDES); var s = null, is = -1;
  sols.forEach(function (x, i) { if (x['ID solicitud'] === d.id) { s = x; is = i; } });
  if (!s) return { ok: false, mensaje: 'Solicitud no encontrada' };
  if (s['Estado'] !== 'Pendiente') return { ok: false, mensaje: 'La solicitud ya fue resuelta' };
  if (!vis[s['Unidad reportante']]) return { ok: false, mensaje: 'La unidad no está a tu cargo' };
  if (d.decision === 'rechazar') {
    if (txt(d.sustento).length < 5) return { ok: false, mensaje: 'Indica el motivo del rechazo' };
    s['Estado'] = 'Rechazada'; s['Resuelto por'] = u.usuario; s['Fecha de resolución'] = ahora(); s['Sustento OMEI'] = txt(d.sustento);
    escribir(H.SOLICITUDES, sols); anotar(u.usuario, 'Solicitud rechazada', s['ID solicitud']);
    return { ok: true, mensaje: 'Solicitud rechazada' };
  }
  if (d.decision !== 'aprobar') return { ok: false, mensaje: 'Acción no válida' };
  var universo = leer(H.UNIVERSO);
  var datos = jsonSeguro(s['Datos'], {});
  var corte = corteAbierto();
  if (s['Tipo'] === 'Alta') {
    var identU = datos.identidad || {}, repU = datos.reporte || {};
    if (!identU['Modalidad de ejecución']) identU['Modalidad de ejecución'] = txt(repU['Modalidad de ejecución']);   // altas pedidas cuando la modalidad iba en el reporte
    var ident = normalizarIdentidad(aplicarCambios(d.identidad || identU, { 'Unidad reportante': s['Unidad reportante'] }), cat);
    ident['Unidad reportante'] = s['Unidad reportante'];
    var rep = normalizarReporte(d.reporte || repU, ident['Tipo'], cat, ident['Modalidad de ejecución']);
    var err = validarIdentidad(ident, cat).concat(validarReporte(rep, ident['Tipo'], ident['Tipo de Código'], cat));
    var cod = txt(d.codAsignado) || sugerirCodigo(s['Unidad reportante'], universo, corte ? anioCorte(corte['Corte']) : null);
    if (!/^[A-Z]+-\d+(-\d+)?$/.test(cod)) err.push('COD INTERNO no válido: ' + cod);
    if (universo.some(function (r) { return clave(r['COD INTERNO']) === clave(cod); })) err.push('El COD INTERNO ' + cod + ' ya existe');
    if (err.length) return { ok: false, mensaje: err.join('; ') };
    var corr = diferencias(identU, ident, CAMPOS_IDENTIDAD).concat(diferencias(repU, rep, CAMPOS_REPORTE));
    if (corr.length && txt(d.sustento).length < 5) return { ok: false, mensaje: 'Indica el sustento de la corrección' };
    var nueva = { 'COD INTERNO': cod, 'Vigente': 'SI',
      'Fecha de alta': ahora(), 'Registrado por': s['Solicitado por'] + ' / ' + u.usuario };
    CAMPOS_IDENTIDAD.forEach(function (k) { nueva[k] = ident[k]; });
    nueva['Unidad reportante'] = ident['Unidad reportante'];
    universo.push(nueva); escribir(H.UNIVERSO, universo);
    if (corte) {
      var reps = leer(H.REPORTES);
      var o = { 'ID reporte': idReporte(cod, corte['Corte']), 'Corte': corte['Corte'], 'COD INTERNO': cod, 'ID solicitud': s['ID solicitud'], 'Unidad reportante': nueva['Unidad reportante'],
        'Estado': 'Validado', 'Registrado por': s['Solicitado por'], 'Fecha de registro': s['Fecha de solicitud'],
        'Revisado por': u.usuario, 'Fecha de revisión': ahora(),
        'Correcciones OMEI': corr.length ? JSON.stringify(corr) : '', 'Sustento OMEI': corr.length ? txt(d.sustento) : '' };
      CAMPOS_REPORTE.concat(['Modalidad de ejecución']).forEach(function (k) { o[k] = rep[k]; });
      reps.push(o); escribir(H.REPORTES, reps);
    }
    s['COD INTERNO'] = cod; s['COD asignado'] = cod;
    s['Sustento OMEI'] = corr.length ? txt(d.sustento) : '';
  } else {
    var iu = -1; universo.forEach(function (r, i) { if (r['COD INTERNO'] === s['COD INTERNO']) iu = i; });
    if (iu < 0) return { ok: false, mensaje: 'La intervención ya no existe' };
    var fila = universo[iu];
    if (s['Tipo'] === 'Baja') {
      fila['Vigente'] = 'NO';
      if (corte) {   // deja de exigirse en el corte en curso
        var rs = leer(H.REPORTES).filter(function (r) { return !(r['Corte'] === corte['Corte'] && r['COD INTERNO'] === fila['COD INTERNO']); });
        escribir(H.REPORTES, rs);
      }
    } else {
      var cambios = {}; var fuente = d.cambios || datos;
      Object.keys(fuente).forEach(function (k) { if (CAMPOS_CORRECCION.indexOf(k) >= 0) cambios[k] = fuente[k]; });   // el nombre no cambia por esta vía
      var prop = normalizarIdentidad(aplicarCambios(fila, cambios), cat);
      var e2 = validarIdentidad(prop, cat); if (e2.length) return { ok: false, mensaje: e2.join('; ') };
      var c2 = diferencias(datos, prop, Object.keys(datos));
      if (c2.length && txt(d.sustento).length < 5) return { ok: false, mensaje: 'Indica el sustento de la corrección' };
      var modAntes = txt(fila['Modalidad de ejecución']);
      CAMPOS_IDENTIDAD.forEach(function (k) { fila[k] = prop[k]; });
      if (txt(prop['Modalidad de ejecución']) !== modAntes) modalidadEnReporte(fila, cat, corte);
      if (prop['Unidad reportante'] !== fila['Unidad reportante']) traspasarUnidad(fila, prop['Unidad reportante'], cat, corte);
      s['Sustento OMEI'] = txt(d.sustento);
    }
    fila['Última modificación'] = ahora(); fila['Modificado por'] = u.usuario;
    escribir(H.UNIVERSO, universo);
  }
  s['Estado'] = 'Aprobada'; s['Resuelto por'] = u.usuario; s['Fecha de resolución'] = ahora();
  escribir(H.SOLICITUDES, sols);
  anotar(u.usuario, 'Solicitud aprobada', s['ID solicitud'] + ' · ' + s['Tipo'] + ' · ' + s['COD INTERNO']);
  return { ok: true, cod: s['COD INTERNO'], mensaje: s['Tipo'] === 'Alta' ? 'Alta aprobada: ' + s['COD INTERNO'] : 'Solicitud aprobada' };
}
// Cambió la modalidad de una intervención: el reporte del corte abierto toma la nueva. Si su fase no existe en ella,
// queda vacía y, si ya se había enviado, vuelve a la unidad para que elija la que corresponde.
function modalidadEnReporte(fila, cat, corte) {
  if (!corte) return;
  var reps = leer(H.REPORTES), i = -1;
  reps.forEach(function (r, k) { if (r['Corte'] === corte['Corte'] && r['COD INTERNO'] === fila['COD INTERNO']) i = k; });
  if (i < 0) return;
  var r = reps[i], m = fila['Modalidad de ejecución'];
  r['Modalidad de ejecución'] = m;
  if (txt(r['Fase']) && !(cat.modalidades[m] || []).some(function (f) { return f.fase === r['Fase']; })) {
    r['Fase'] = '';
    if (r['Estado'] !== 'Borrador') { r['Estado'] = 'Devuelto'; r['Observación'] = 'La modalidad cambió a ' + m + ': elige la fase que corresponde y vuelve a enviar.'; r['Validaciones'] = ''; r['Nivel pendiente'] = ''; }
  }
  actualizarFilas(H.REPORTES, reps, [i]);
}
// Llena la modalidad de las filas del universo que no la tienen, con lo último reportado o, si no hay, con la carga inicial
function completarModalidad() {
  var cat = leerCatalogos(), universo = leer(H.UNIVERSO), rep = {}, ult = {}, ini = {}, n = 0, faltan = [];
  leer(H.REPORTES).forEach(function (r) { rep[r['COD INTERNO']] = r['Modalidad de ejecución']; });
  leer(H.ULTIMO).forEach(function (r) { ult[r['COD INTERNO']] = r['Modalidad de ejecución']; });
  if (libro().getSheetByName(H.CARGA_UNIVERSO)) leerCarga(H.CARGA_UNIVERSO, 'COD INTERNO').forEach(function (r) { ini[campo(r, ['COD INTERNO'])] = campo(r, ['Modalidad de ejecución']); });
  universo.forEach(function (f) {
    var t = tipoDe(cat, f['Tipo']), c = f['COD INTERNO']; if (!t || !t.datos || txt(f['Modalidad de ejecución'])) return;
    var m = [rep[c], ult[c], ini[c]].map(normModalidad).filter(function (x) { return cat.modalidades[x]; })[0];
    if (m) { f['Modalidad de ejecución'] = m; n++; } else if (esSi(f['Vigente'])) faltan.push(c);
  });
  if (n) escribir(H.UNIVERSO, universo);
  return { n: n, faltan: faltan };
}
// Traspaso de una intervención a otra unidad reportante: conserva el COD INTERNO y su historial;
// el reporte del corte en curso y el último reporte publicado pasan a la nueva unidad.
function traspasarUnidad(fila, nueva, cat, corte) {
  fila['Unidad reportante'] = nueva;
  if (corte) {
    var rs = leer(H.REPORTES); var cambio = false;
    rs.forEach(function (r) { if (r['Corte'] === corte['Corte'] && r['COD INTERNO'] === fila['COD INTERNO']) { r['Unidad reportante'] = nueva; cambio = true; } });
    if (cambio) escribir(H.REPORTES, rs);
  }
  var ul = leer(H.ULTIMO); var c2 = false;
  ul.forEach(function (r) { if (r['COD INTERNO'] === fila['COD INTERNO']) { r['Unidad reportante'] = nueva; c2 = true; } });
  if (c2) escribir(H.ULTIMO, ul);
}
function diferencias(a, b, campos) {
  var out = [];
  campos.forEach(function (k) { if (txt(a[k]) !== txt(b[k])) out.push({ campo: k, unidad: txt(a[k]), omei: txt(b[k]) }); });
  return out;
}
// Siguiente correlativo SIGLA-AAAANNN (p. ej. PVN-2026254)
function sugerirCodigo(sigla, universo, anio) {
  anio = anio || Utilities.formatDate(new Date(), CONFIG_INT.ZONA, 'yyyy');
  var pref = sigla + '-' + anio; var max = 0;
  universo.forEach(function (r) {
    var c = txt(r['COD INTERNO']);
    if (c.indexOf(pref) === 0) { var n = Number(c.slice(pref.length).split('-')[0]); if (!isNaN(n) && n > max) max = n; }
  });
  var sig = String(max + 1); while (sig.length < 3) sig = '0' + sig;
  return pref + sig;
}


// ── ACCIÓN: ABRIR CORTE (Dirección o administrador) ────────────────────────
function accAbrirCorte(u, d) {
  if (!puede(u, 'Gestionar corte')) return { ok: false, mensaje: 'Tu perfil no gestiona cortes (función «Gestionar corte»)' };
  if (corteAbierto()) return { ok: false, mensaje: 'Ya hay un corte abierto' };
  // Fecha de corte = plazo de entrega (vencimiento del plazo de reporte)
  var plazo = txt(d.plazo), corte = plazo;
  if (!ordenFecha(plazo)) return { ok: false, mensaje: 'Plazo de entrega en formato dd/mm/aaaa' };
  var cortes = leer(H.CORTES);
  if (cortes.some(function (c) { return c['Corte'] === corte; })) return { ok: false, mensaje: 'Ese corte ya existe' };
  var ult = cortes.filter(function (c) { return c['Estado'] === 'Publicado'; }).sort(function (a, b) { return ordenFecha(b['Corte']) - ordenFecha(a['Corte']); })[0];
  if (ult && ordenFecha(corte) <= ordenFecha(ult['Corte'])) return { ok: false, mensaje: 'La fecha de corte debe ser posterior al último publicado (' + ult['Corte'] + ')' };
  agregar(H.CORTES, [{ 'Corte': corte, 'Plazo': plazo, 'Estado': 'Abierto', 'Abierto por': u.usuario, 'Fecha de apertura': ahora(), 'Financiera cargada': 'NO' }]);
  escribir(H.REPORTES, []);
  anotar(u.usuario, 'Abrir corte', corte + ' · plazo ' + plazo);
  return { ok: true, mensaje: 'Corte del ' + corte + ' abierto' };
}


// ── ACCIÓN: CARGAR FINANCIERA (función «Cargar financiera») ──────────────────────────────
// d.filas = [{CUI, costo, pia, pim, dev, fuente}], d.fechaConsulta
function accCargarFinanciera(u, d) {
  if (!puede(u, 'Cargar financiera')) return { ok: false, mensaje: 'Tu perfil no carga la financiera (función «Cargar financiera»)' };
  var corte = corteAbierto(); if (!corte) return { ok: false, mensaje: 'Abre el corte antes de cargar la financiera' };
  var vistos = {}, filas = [], errores = [];
  (d.filas || []).forEach(function (f, i) {
    var cui = txt(f.CUI).replace(/\.0+$/, '');
    if (!/^\d{7}$/.test(cui)) { errores.push('Fila ' + (i + 2) + ': CUI no válido «' + cui + '»'); return; }
    if (vistos[cui]) return; vistos[cui] = true;
    var n = function (v) { var x = num(v); return isNaN(x) ? 0 : x; };
    filas.push({ 'CUI': cui, 'Costo de Inversión': String(n(f.costo)), 'PIA': String(n(f.pia)), 'PIM': String(n(f.pim)),
      'Devengado Anual': String(n(f.dev)), 'Fuente del costo': txt(f.fuente), 'Fecha de consulta': txt(d.fechaConsulta) || hoyTxt() });
  });
  if (!filas.length) return { ok: false, mensaje: 'El archivo no tiene CUI válidos. ' + errores.slice(0, 3).join(' | ') };
  escribir(H.FINANCIERA, filas);
  var cortes = leer(H.CORTES);
  cortes.forEach(function (c) { if (c['Corte'] === corte['Corte']) { c['Financiera cargada'] = 'SI'; c['Fecha financiera'] = ahora(); } });
  escribir(H.CORTES, cortes);
  anotar(u.usuario, 'Cargar financiera', filas.length + ' CUI · consulta ' + (txt(d.fechaConsulta) || hoyTxt()));
  return { ok: true, n: filas.length, errores: errores, mensaje: 'Financiera cargada: ' + filas.length + ' CUI' + (errores.length ? ' (' + errores.length + ' filas descartadas)' : '') };
}


// ── PUBLICACIÓN ────────────────────────────────────────────────────────────
// Verifica si el corte se puede publicar. Devuelve {listo, faltan:[...], ...}
function estadoPublicacion(corte, cat, universo, reportes, sols) {
  var enCorte = {}; reportes.forEach(function (r) { if (r['Corte'] === corte['Corte']) enCorte[r['COD INTERNO']] = r; });
  var alcance = universo.filter(function (r) { return enModulo(cat, r); });
  var sinValidar = alcance.filter(function (r) { var x = enCorte[r['COD INTERNO']]; return !x || x['Estado'] !== 'Validado'; });
  var pendientes = sols.filter(function (s) { return s['Estado'] === 'Pendiente'; });
  var faltan = [];
  if (sinValidar.length) {
    var niveles = nivelesValidacion(); var cob = coberturaValidacion(niveles, cat, leer(H.ASIGNACIONES));
    var sinEnviar = 0, porNivel = {}, sinVal = 0;
    sinValidar.forEach(function (r) {
      var x = enCorte[r['COD INTERNO']];
      if (!x || x['Estado'] !== 'Enviado') { sinEnviar++; return; }
      var sit = situacionValidacion(x, r['Unidad reportante'], niveles, cob);
      if (sit.sinValidador) sinVal++; else porNivel[sit.pendiente] = (porNivel[sit.pendiente] || 0) + 1;
    });
    if (sinEnviar) faltan.push(sinEnviar + ' intervenciones que la unidad aún no envía (o están devueltas)');
    Object.keys(porNivel).sort().forEach(function (n) { faltan.push(porNivel[n] + ' pendientes de validación en ' + n); });
    if (sinVal) faltan.push(sinVal + ' pendientes sin ningún validador (las puede validar el administrador)');
  }
  if (pendientes.length) faltan.push(pendientes.length + ' solicitudes pendientes');
  if (!esSi(corte['Financiera cargada'])) faltan.push('Falta cargar la información financiera del corte');
  return { listo: !faltan.length, faltan: faltan, alcance: alcance, enCorte: enCorte };
}

// Calcula Actual con el criterio único del monto (directiva v2, 7.6.4)
function calcularActual(corte, alcance, enCorte, financiera, ultimos) {
  var cat = leerCatalogos();
  var fin = {}; financiera.forEach(function (f) { fin[f['CUI']] = f; });
  var ult = {}; (ultimos || []).forEach(function (r) { ult[r['COD INTERNO']] = r; });
  var usoCui = {};
  var base = alcance.map(function (r) {
    var cuis = r['Tipo de Código'] === 'CUI' ? partirCodigos(r['Código']) : [];
    var valido = cuis.length > 0 && cuis.every(function (c) { return /^\d+$/.test(c); });
    if (valido) cuis.forEach(function (c) { (usoCui[c] = usoCui[c] || {})[r['COD INTERNO']] = true; });
    return { r: r, cuis: cuis, valido: valido, rep: enCorte[r['COD INTERNO']] || ult[r['COD INTERNO']] || {} };
  });
  var anio = anioCorte(corte);
  var filas = [], vistos = {}, totalMef = 0, totalUnidad = 0, cuiVig = [];
  base.forEach(function (b) {
    var r = b.r, rep = b.rep;
    var reportado = num(rep['Monto reportado S/']);
    var monto, fuente, compartido = 'No', detalle = '';
    if (b.valido) {
      monto = 0; var maxUso = 1;
      b.cuis.forEach(function (c) {
        var costo = fin[c] ? (num(fin[c]['Costo de Inversión']) || 0) : 0;
        monto += costo;
        if (!vistos[c]) { vistos[c] = true; totalMef += costo; }
        var n = Object.keys(usoCui[c]).length; if (n > maxUso) maxUso = n;
        cuiVig.push({ 'COD INTERNO': r['COD INTERNO'], 'CUI': c });
      });
      fuente = 'MEF';
      if (maxUso > 1) compartido = 'Sí (' + maxUso + ' intervenciones)';
      detalle = b.cuis.map(function (c) {
        var costo = fin[c] ? (num(fin[c]['Costo de Inversión']) || 0) : 0;
        return 'CUI ' + c + ' = ' + miles(costo);
      }).join(' | ');
    } else {
      monto = isNaN(reportado) ? 0 : reportado; fuente = 'Reportado por la unidad'; totalUnidad += monto;
    }
    var fila = {
      'Corte': corte, 'Órgano': (cat.unidades[r['Unidad reportante']] || {}).organo || '', 'COD INTERNO': r['COD INTERNO'],
      'Entidad Reportante': r['Unidad reportante'], 'Nombre de la intervención': r['Nombre de la intervención'],
      'Área de influencia': r['Área de influencia'], 'Tipo de Código': r['Tipo de Código'],
      'Código': r['Código'], 'Proyecto / Servicio': clave(r['Tipo']),
      'Tipo de Infraestructura': r['Tipo de Infraestructura'], 'Tipo de Órgano ejecutor': r['Tipo de Órgano ejecutor'],
      'Monto reportado por la unidad S/': isNaN(reportado) ? '' : reportado,
      'Monto de la intervención S/': monto, 'Fuente del monto': fuente, 'CUI compartido': compartido,
      'Detalle del monto por CUI': detalle,
      'Beneficiarios': isNaN(num(rep['Beneficiarios'])) ? '' : num(rep['Beneficiarios']),
      'Modalidad de ejecución': r['Modalidad de ejecución'] || rep['Modalidad de ejecución'] || '', 'Fase (Depende de la Modalidad)': rep['Fase'] || '',
      'Crédito suplementario': r['Crédito suplementario'], 'Monto del crédito S/': r['Monto del crédito S/'] === '' ? '' : num(r['Monto del crédito S/']),
      'Hoja de Ruta': r['Hoja de Ruta'], 'Cartera Priorizada': r['Cartera Priorizada'],
      'Estado Situacional': rep['Estado situacional'] || '',
      'Grupo': (cat.unidades[r['Unidad reportante']] || {}).grupo || '',
      'Nivel de alerta': rep['Nivel de alerta'] || ''
    };
    fila['Financiamiento ' + anio + ' (SI/NO)'] = rep['Financiamiento (SI/NO)'] || '';
    filas.push(fila);
  });
  var enc = ['Corte', 'Órgano', 'COD INTERNO', 'Entidad Reportante', 'Nombre de la intervención', 'Área de influencia',
    'Tipo de Código', 'Código', 'Proyecto / Servicio', 'Tipo de Infraestructura', 'Tipo de Órgano ejecutor',
    'Monto reportado por la unidad S/', 'Monto de la intervención S/', 'Fuente del monto', 'CUI compartido',
    'Detalle del monto por CUI', 'Beneficiarios', 'Modalidad de ejecución', 'Fase (Depende de la Modalidad)',
    'Financiamiento ' + anio + ' (SI/NO)', 'Estado Situacional', 'Crédito suplementario', 'Monto del crédito S/',
    'Hoja de Ruta', 'Cartera Priorizada', 'Grupo', 'Nivel de alerta'];
  var kpis = {
    intervenciones: filas.length,
    proyectos: filas.filter(function (f) { return f['Proyecto / Servicio'] === 'PROYECTO'; }).length,
    servicios: filas.filter(function (f) { return f['Proyecto / Servicio'] === 'SERVICIO'; }).length,
    totalMef: totalMef, totalUnidad: totalUnidad, total: totalMef + totalUnidad,
    cuis: Object.keys(vistos).length,
    cuisSinCosto: Object.keys(vistos).filter(function (c) { return !fin[c]; })
  };
  return { enc: enc, filas: filas, kpis: kpis, cuis: cuiVig };
}

// Escribe Actual: fila 1 «Corte del …», fila 2 encabezados, luego datos
function escribirActual(nombre, enc, filas, corte) {
  var h = hoja(nombre, true); h.clearContents();
  h.getRange(1, 1, 1, 1).setValues([[textoCorte(corte)]]);
  h.getRange(2, 1, 1, enc.length).setValues([enc]);
  if (filas.length) {
    var m = filas.map(function (f) { return enc.map(function (k) { var v = f[k]; return v === undefined || v === null ? '' : v; }); });
    var r = h.getRange(3, 1, m.length, enc.length);
    r.setNumberFormat('@');
    ['Monto reportado por la unidad S/', 'Monto de la intervención S/', 'Beneficiarios', 'Monto del crédito S/'].forEach(function (k) {
      var j = enc.indexOf(k); if (j >= 0) h.getRange(3, j + 1, m.length, 1).setNumberFormat('#,##0');
    });
    r.setValues(m);
  }
}

function accPublicarCorte(u, d) {
  if (!esGestor(u)) return { ok: false, mensaje: 'Sin permiso' };
  var corte = corteAbierto(); if (!corte) return { ok: false, mensaje: 'No hay un corte abierto' };
  var cat = leerCatalogos(); var universo = leer(H.UNIVERSO); var reportes = leer(H.REPORTES);
  var est = estadoPublicacion(corte, cat, universo, reportes, leer(H.SOLICITUDES));
  if (d.soloVerificar) return { ok: true, listo: est.listo, faltan: est.faltan };
  if (!puede(u, 'Gestionar corte')) return { ok: false, mensaje: 'Tu perfil no publica el corte (función «Gestionar corte»)' };
  if (!est.listo) return { ok: false, mensaje: 'Aún no se puede publicar: ' + est.faltan.join('; '), faltan: est.faltan };
  var calc = calcularActual(corte['Corte'], est.alcance, est.enCorte, leer(H.FINANCIERA), []);
  // 1) Respaldo de Actual anterior con la etiqueta de su corte
  var cortes = leer(H.CORTES);
  var previo = cortes.filter(function (c) { return c['Estado'] === 'Publicado'; }).sort(function (a, b) { return ordenFecha(b['Corte']) - ordenFecha(a['Corte']); })[0];
  var ss = libro(); var hAct = ss.getSheetByName(H.ACTUAL);
  if (hAct && hAct.getLastRow() > 1) {
    var nombre = previo ? etiquetaCorte(previo['Corte']) : 'Actual anterior'; var n = nombre, k = 2;
    while (ss.getSheetByName(n)) n = nombre + ' (' + (k++) + ')';
    var vals = hAct.getDataRange().getValues();
    var hc = ss.insertSheet(n); var rr = hc.getRange(1, 1, vals.length, vals[0].length); rr.setNumberFormat('@'); rr.setValues(vals);
  }
  // 2) Actual, CUI vigentes y KPIs
  escribirActual(H.ACTUAL, calc.enc, calc.filas, corte['Corte']);
  escribir(H.CUIS, calc.cuis);
  var t = ahora();
  escribir(H.KPIS, [
    { 'Indicador': 'Intervenciones', 'Valor': calc.kpis.intervenciones, 'Unidad': 'Número', 'Corte': corte['Corte'], 'Calculado el': t },
    { 'Indicador': 'Costo de inversión', 'Valor': (calc.kpis.total / 1e6).toFixed(1), 'Unidad': 'Millones de soles', 'Corte': corte['Corte'], 'Calculado el': t },
    { 'Indicador': 'Proyectos', 'Valor': calc.kpis.proyectos, 'Unidad': 'Número', 'Corte': corte['Corte'], 'Calculado el': t },
    { 'Indicador': 'Servicios', 'Valor': calc.kpis.servicios, 'Unidad': 'Número', 'Corte': corte['Corte'], 'Calculado el': t }
  ]);
  // 3) Reportes del corte → histórico y último reporte por intervención
  var delCorte = reportes.filter(function (r) { return r['Corte'] === corte['Corte']; });
  agregar(H.HIST, delCorte);
  var ult = {}; leer(H.ULTIMO).forEach(function (r) { ult[r['COD INTERNO']] = r; });
  delCorte.forEach(function (r) { ult[r['COD INTERNO']] = r; });
  escribir(H.ULTIMO, Object.keys(ult).map(function (k) { return ult[k]; }));
  escribir(H.REPORTES, []);
  // 4) Corte publicado
  cortes.forEach(function (c) {
    if (c['Corte'] === corte['Corte']) {
      c['Estado'] = 'Publicado'; c['Publicado por'] = u.usuario; c['Fecha de publicación'] = t;
      c['Intervenciones'] = String(calc.kpis.intervenciones); c['Monto total S/'] = String(Math.round(calc.kpis.total));
    }
  });
  escribir(H.CORTES, cortes);
  anotar(u.usuario, 'Publicar corte', corte['Corte'] + ' · ' + calc.kpis.intervenciones + ' intervenciones · S/ ' + (calc.kpis.total / 1e6).toFixed(1) + ' MM');
  return { ok: true, kpis: calc.kpis, mensaje: 'Corte del ' + corte['Corte'] + ' publicado: ' + calc.kpis.intervenciones + ' intervenciones, S/ ' + miles(calc.kpis.total / 1e6, 1) + ' MM' };
}


// ── ACCIÓN: ASIGNACIONES (administrador) ───────────────────────────────────
// d.cambios = [{ambito, clave, especialista}] ; especialista '' = quitar asignación
function accGuardarAsignaciones(u, d) {
  if (!puede(u, 'Asignar')) return { ok: false, mensaje: 'Tu perfil no asigna especialistas' };
  var asign = leer(H.ASIGNACIONES); var t = ahora(); var n = 0;
  var esp = {}; asignables().forEach(function (a) { esp[clave(a.usuario)] = a.usuario; });
  var errores = [];
  (d.cambios || []).forEach(function (c) {
    if ([AMBITO_CARPETA, AMBITO_HR].indexOf(c.ambito) < 0) { errores.push('Ámbito no válido'); return; }
    var nuevo = txt(c.especialista);
    if (nuevo && !esp[clave(nuevo)]) { errores.push(nuevo + ' no es especialista'); return; }
    var vig = asign.filter(function (a) { return a['Ámbito'] === c.ambito && a['Clave'] === c.clave && !a['Hasta']; });
    if (vig.length === 1 && clave(vig[0]['Especialista']) === clave(nuevo)) return;
    vig.forEach(function (a) { a['Hasta'] = t; });
    if (nuevo) asign.push({ 'Ámbito': c.ambito, 'Clave': c.clave, 'Especialista': esp[clave(nuevo)], 'Desde': t, 'Hasta': '', 'Asignado por': u.usuario });
    n++;
  });
  if (n) { escribir(H.ASIGNACIONES, asign); anotar(u.usuario, 'Asignaciones', n + ' cambios'); }
  return { ok: !errores.length, n: n, mensaje: n + ' asignaciones actualizadas' + (errores.length ? '. ' + errores.join('; ') : '') };
}


// ── ACCIÓN: EDITAR UNIVERSO (función «Editar universo») ────────────────────────────────
function accEditarUniverso(u, d) {
  if (!puede(u, 'Editar universo')) return { ok: false, mensaje: 'Tu perfil no edita el universo (función «Editar universo»)' };
  if (txt(d.sustento).length < 5) return { ok: false, mensaje: 'Indica el sustento del cambio' };
  var cat = leerCatalogos(); var universo = leer(H.UNIVERSO);
  var fila = universo.filter(function (r) { return r['COD INTERNO'] === d.cod; })[0];
  if (!fila) return { ok: false, mensaje: 'No existe ' + d.cod };
  var prop = normalizarIdentidad(aplicarCambios(fila, d.cambios || {}), cat); prop['Unidad reportante'] = fila['Unidad reportante'];
  var err = validarIdentidad(prop, cat); if (err.length) return { ok: false, mensaje: err.join('; ') };
  var dif = diferencias(fila, prop, CAMPOS_IDENTIDAD);
  if (d.cambios && 'Vigente' in d.cambios) { var v = esSi(d.cambios['Vigente']) ? 'SI' : 'NO'; if (v !== fila['Vigente']) { dif.push({ campo: 'Vigente', unidad: fila['Vigente'], omei: v }); fila['Vigente'] = v; } }
  if (!dif.length) return { ok: true, mensaje: 'Sin cambios' };
  var modAntes = txt(fila['Modalidad de ejecución']);
  CAMPOS_IDENTIDAD.forEach(function (k) { fila[k] = prop[k]; });
  fila['Última modificación'] = ahora(); fila['Modificado por'] = u.usuario;
  escribir(H.UNIVERSO, universo);
  if (txt(fila['Modalidad de ejecución']) !== modAntes) modalidadEnReporte(fila, cat, corteAbierto());
  anotar(u.usuario, 'Editar universo', d.cod + ' · ' + JSON.stringify(dif) + ' · ' + txt(d.sustento));
  return { ok: true, mensaje: 'Universo actualizado' };
}


// ═══════════════════════════════════════════════════════════════════════════
// PREPARACIÓN DE LA BASE Y CARGA INICIAL (se ejecutan desde el menú del Sheet)
// ═══════════════════════════════════════════════════════════════════════════
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Intervenciones')
    .addItem('1. Preparar base (crear pestañas y catálogos)', 'prepararBase')
    .addItem('2. Importar carga inicial (pestañas Carga_*)', 'importarCargaInicial')
    .addSeparator()
    .addItem('Actualizar desde IntervencionesMTC y Carpeta Departamental', 'menuActualizar')
    .addItem('Aplicar ya los cambios de Accesos y catálogos', 'menuLimpiarCaches')
    .addSeparator()
    .addItem('Guardar punto de restauración (antes de probar)', 'menuGuardarPunto')
    .addItem('Reiniciar datos de prueba (volver al punto guardado)', 'menuRestaurarPunto')
    .addToUi();
}

function menuLimpiarCaches() { limpiarCaches(); SpreadsheetApp.getUi().alert('Listo: el módulo leerá de nuevo Accesos y catálogos en la próxima operación.'); }
function menuGuardarPunto() { SpreadsheetApp.getUi().alert(guardarPuntoRestauracion()); }
function menuRestaurarPunto() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Se borrará todo lo registrado después del punto guardado. ¿Continuar?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert(restaurarPuntoRestauracion());
}
function prepararBase() {
  var ss = libro();
  Object.keys(ENC).forEach(function (n) {
    if (!ss.getSheetByName(n)) { var h = ss.insertSheet(n); h.getRange(1, 1, 1, ENC[n].length).setValues([ENC[n]]); h.setFrozenRows(1); }
  });
  if (!ss.getSheetByName(H.ACTUAL)) ss.insertSheet(H.ACTUAL);
  if (!leer(H.CAT_TIPOS).length) escribir(H.CAT_TIPOS, [
    { 'Tipo': 'Proyecto', 'Tipos de código': 'CUI; IDEA; PENDIENTE; No aplica', 'Datos de intervención': 'SI', 'Módulo Intervenciones MTC': 'SI' },
    { 'Tipo': 'Servicio', 'Tipos de código': 'CUI; IDEA; PENDIENTE; No aplica', 'Datos de intervención': 'SI', 'Módulo Intervenciones MTC': 'SI' },
    { 'Tipo': 'Política / Normativa', 'Tipos de código': 'No aplica', 'Datos de intervención': 'NO', 'Módulo Intervenciones MTC': 'NO' },
    { 'Tipo': 'Supervisión', 'Tipos de código': 'No aplica', 'Datos de intervención': 'NO', 'Módulo Intervenciones MTC': 'NO' },
    { 'Tipo': 'Acción', 'Tipos de código': 'No aplica', 'Datos de intervención': 'NO', 'Módulo Intervenciones MTC': 'NO' }
  ]);
  if (!leer(H.CAT_MF).length) escribir(H.CAT_MF, catalogoModalidadFase());
  var listas = leer(H.CAT_LISTAS);
  if (!listas.some(function (l) { return l['Lista'] === 'Departamento'; })) {
    agregar(H.CAT_LISTAS, DEPARTAMENTOS.map(function (d) { return { 'Lista': 'Departamento', 'Valor': d }; }));
  }
  var organos = listas.filter(function (l) { return l['Lista'] === 'Tipo de Órgano ejecutor'; }).map(function (l) { return clave(l['Valor']); });
  var faltan = ORGANOS_EJECUTORES.filter(function (o) { return organos.indexOf(clave(o)) < 0; });
  if (faltan.length) agregar(H.CAT_LISTAS, faltan.map(function (o) { return { 'Lista': 'Tipo de Órgano ejecutor', 'Valor': o }; }));
  if (!listas.some(function (l) { return l['Lista'] === 'Incluida en'; })) {
    agregar(H.CAT_LISTAS, ['Discurso 28', 'Discurso Premier', 'Plan de Gobierno'].map(function (d) { return { 'Lista': 'Incluida en', 'Valor': d }; }));
  }
  [H.CARGA_UNIVERSO, H.CARGA_ACTUAL, H.CARGA_MAESTRO, H.CARGA_FINANCIERA, H.CARGA_CREDITO].forEach(function (n) {
    if (!ss.getSheetByName(n)) ss.insertSheet(n);
  });
  completarEncabezado(H.UNIVERSO); olvidar(H.UNIVERSO);
  var m = completarModalidad(), msg = 'Base preparada · Modalidad completada en ' + m.n + ' intervenciones' +
    (m.faltan.length ? ' · Vigentes sin modalidad: ' + m.faltan.join(', ') : '');
  console.log(msg);
  return msg;
}

// Catálogo Modalidades-Fase (Anexo N° 04 de la directiva)
function catalogoModalidadFase() {
  var def = {
    'OBRA PÚBLICA': [['Perfil', 'Preinversión'], ['Factibilidad', 'Preinversión'], ['Adjudicación de Expediente Técnico', 'Expediente técnico'],
      ['Con contrato de ET', 'Expediente técnico'], ['Elaboración del ET', 'Expediente técnico'], ['ET aprobado', 'Expediente técnico'],
      ['Adjudicación de Obra', 'Actos previos'], ['Con contrato de Obra', 'Actos previos'], ['Ejecución Contractual de Obra', 'En ejecución'],
      ['Ejecución Suspendida', 'Ejecución suspendida'], ['Gestión Predial', 'Actos previos'], ['Entrega de Obra', 'Concluida u operando'],
      ['Funcionamiento', 'Concluida u operando'], ['Liquidación', 'Concluida u operando']],
    'APP': [['Código Idea', 'Preinversión'], ['Formulación (Preinversión)', 'Preinversión'], ['Estructuración', 'Preinversión'],
      ['Planeamiento y Programación', 'Preinversión'], ['Proceso de Selección (concurso de licitación)', 'Actos previos'],
      ['Ejecución Contractual', 'En ejecución'], ['Elaboración del ET', 'Expediente técnico'], ['Gestión Predial', 'Actos previos'],
      ['Ejecución Suspendida', 'Ejecución suspendida'], ['Operación', 'Concluida u operando'], ['Concluido', 'Concluida u operando']],
    'APP PA': [['Formulación (Preinversión)', 'Preinversión'], ['Estructuración', 'Preinversión'], ['Planeamiento y Programación', 'Preinversión'],
      ['Ejecución Contractual', 'En ejecución'], ['Ejecución Suspendida', 'Ejecución suspendida'], ['Operación', 'Concluida u operando'], ['Concluido', 'Concluida u operando']],
    'ACUERDO GOBIERNO A GOBIERNO (GTOG)': [['Formulación (Preinversión)', 'Preinversión'], ['Evaluación de la modalidad G2G', 'Preinversión'],
      ['Selección de Gob y suscripción del acuerdo', 'Actos previos'], ['Diseño de la contratación', 'Expediente técnico'],
      ['Procura internacional', 'Actos previos'], ['Ejecución del contrato', 'En ejecución'], ['ET', 'Expediente técnico'],
      ['ET y construcción', 'En ejecución'], ['Construcción', 'En ejecución'], ['Finalización', 'Concluida u operando']],
    'OBRAS POR IMPUESTOS': [['Preinversión', 'Preinversión'], ['Priorización', 'Actos previos'], ['Informe previo de la CGR', 'Actos previos'],
      ['Aprobación de las bases', 'Actos previos'], ['Selección', 'Actos previos'], ['Firma de Convenio', 'Actos previos'], ['Concluido', 'Concluida u operando']],
    'ADM. DIRECTA - POR CONTRATA': [['Actos previos', 'Actos previos'], ['Fase de consentimiento', 'Actos previos'], ['Programado', 'Actos previos'],
      ['Ejecución Contractual de Obra', 'En ejecución'], ['Funcionamiento', 'Concluida u operando'], ['Desactivado', 'Desactivado']],
    'CANON/TASA POR COBERTURA': [['Implementación', 'En ejecución'], ['Concluido', 'Concluida u operando']],
    'INVERSIÓN PRIVADA': [['Implementación', 'En ejecución'], ['Concluido', 'Concluida u operando']],
    'POR DEFINIR': [['No iniciado', 'No iniciado'], ['IDEA', 'Preinversión'], ['Formulación (Preinversión)', 'Preinversión']]
  };
  var out = [];
  Object.keys(def).forEach(function (m) { def[m].forEach(function (f, i) { out.push({ 'Modalidad': m, 'N°': String(i + 1), 'Fase': f[0], 'Etapa': f[1] }); }); });
  return out;
}

// Lee una pestaña Carga_* buscando la fila de encabezados (la que contiene «COD INTERNO» o «CUI»)
function leerCarga(nombre, claveEnc) {
  var h = typeof nombre === 'string' ? libro().getSheetByName(nombre) : nombre; if (!h || h.getLastRow() < 2) return [];   // nombre de la pestaña o la hoja de otro Sheet
  var v = h.getDataRange().getValues(); var iH = -1;
  for (var i = 0; i < Math.min(8, v.length); i++) if (v[i].some(function (c) { return clave(c) === clave(claveEnc); })) { iH = i; break; }
  if (iH < 0) return [];
  var enc = v[iH].map(function (c) { return clave(c); });
  var out = [];
  for (var r = iH + 1; r < v.length; r++) {
    if (!v[r].some(function (c) { return txt(c) !== ''; })) continue;
    var o = {}; enc.forEach(function (k, j) { if (k) o[k] = txt(v[r][j]); }); out.push(o);
  }
  return out;
}
function campo(o, nombres) { for (var i = 0; i < nombres.length; i++) { var k = clave(nombres[i]); if (o[k] !== undefined && o[k] !== '') return o[k]; } return ''; }

// ── DE LAS FUENTES EN USO AL FORMATO DE ESTE MÓDULO ────────────────────────
// Mientras el módulo esté en prueba mandan los Sheets en uso: la información fija es la de IntervencionesMTC
// y el último reporte, el de «Carpeta Departamental» › Actual.
var FUENTE_UNIVERSO = { id: '1Bjp130MWeO7sQx-EzrXh_hOs8GlGc2qg9Kq17WNLdcY', hoja: 'IntervencionesMTC' };
var FUENTE_REPORTE = { id: '17nD83Qr1sAJWHKJMFp-81dYNDRvwP-zEA4-NCiiiaRo', hoja: 'Actual' };
var MAPA_TIPO = { 'PROYECTO': 'Proyecto', 'SERVICIO': 'Servicio', 'SUPERVISION': 'Supervisión', 'POLITICAS': 'Política / Normativa', 'POLITICA': 'Política / Normativa', 'ACCIONES': 'Acción', 'ACCION': 'Acción' };
function datosTipo(tipo) { return tipo === 'Proyecto' || tipo === 'Servicio'; }
// r = fila de IntervencionesMTC · a = fila de Actual (de ella sale el órgano ejecutor, que el universo no tiene)
function identidadVigente(r, a) {
  var tipo = MAPA_TIPO[clave(campo(r, ['Proyecto / Servicio', 'Tipo']))] || 'Proyecto', conDatos = datosTipo(tipo);
  // Tipo de Código coherente con el código: solo códigos válidos; si no queda ninguno, PENDIENTE
  var tc = normTipoCodigo(campo(r, ['Tipo de Código'])), cods = partirCodigos(campo(r, ['Código']));
  if (!conDatos) { tc = 'No aplica'; cods = []; }
  else if (tc === 'CUI' || tc === 'IDEA') {
    var forma = tc === 'CUI' ? /^\d{7}$/ : /^\d{5,7}$/;
    cods = cods.filter(function (c) { return forma.test(c); }); if (!cods.length) tc = 'PENDIENTE';
  } else cods = [];
  var organo = conDatos ? campo(a, ['Tipo de Órgano ejecutor']) : '';
  ORGANOS_EJECUTORES.forEach(function (o) { if (clave(o) === clave(organo)) organo = o; });   // «Nacional» y «NACIONAL» → NACIONAL
  return {
    'Tipo': tipo, 'Vigente': esSi(campo(r, ['Vigente'])) ? 'SI' : 'NO',
    'Unidad reportante': campo(r, ['Entidad Reportante', 'Unidad reportante']), 'Nombre de la intervención': nombreNormal(campo(r, ['Nombre de la intervención'])),
    'Área de influencia': normArea(campo(r, ['Área de influencia'])), 'Tipo de Código': tc, 'Código': unirCodigos(cods),
    'Tipo de Infraestructura': conDatos ? (campo(r, ['Tipo de Infraestructura']) || campo(a, ['Tipo de Infraestructura'])).toUpperCase() : '',
    'Tipo de Órgano ejecutor': organo,
    'Modalidad de ejecución': conDatos ? normModalidad(campo(r, ['Modalidad de ejecución']) || campo(a, ['Modalidad de ejecución'])) : ''
  };
}
function reporteVigente(cod, a, id, quien, t) {
  var cifra = function (v) { var n = num(v); return isNaN(n) ? '' : String(n); }, corte = normalizarFecha(campo(a, ['Corte']));
  return {
    'ID reporte': idReporte(cod, corte), 'Corte': corte, 'COD INTERNO': cod, 'Unidad reportante': id['Unidad reportante'],
    'Monto reportado S/': cifra(campo(a, ['Monto reportado por la unidad S/', 'Monto de la intervención S/', 'Monto'])),
    'Beneficiarios': cifra(campo(a, ['Beneficiarios'])), 'Modalidad de ejecución': id['Modalidad de ejecución'],
    'Fase': campo(a, ['Fase (Depende de la Modalidad)', 'Fase']),
    'Financiamiento (SI/NO)': financiamientoDe(campo(a, ['Financiamiento 2026 (SI/NO)', 'Financiamiento 2025 (SI/NO)', 'Financiamiento (SI/NO)'])),
    'Nivel de alerta': nivelAlertaDe(campo(a, ['Nivel de alerta'])), 'Estado situacional': campo(a, ['Estado Situacional']), 'Estado': 'Validado',
    'Registrado por': quien, 'Fecha de registro': t
  };
}
/**
 * Actualiza este Sheet con lo vigente. Ejecutar después de cambiar IntervencionesMTC o de publicar un corte en la
 * Carpeta Departamental, hasta que el módulo entre en funcionamiento (desde entonces este universo es el que manda).
 *   Universo        ← IntervencionesMTC: altas y todo dato fijo distinto. No toca crédito, Hoja de Ruta ni Cartera.
 *   Último reporte  ← Carpeta Departamental › Actual, de las intervenciones que figuran ahí.
 *   Reporte abierto ← solo los borradores que eran copia del último reporte anterior; lo escrito por las unidades queda.
 */
function actualizarDesdeVigentes() {
  limpiarCaches(); prepararBase();
  var fuente = function (f) {
    var h = SpreadsheetApp.openById(f.id).getSheetByName(f.hoja), filas = h ? leerCarga(h, 'COD INTERNO') : [];
    if (!filas.length) throw new Error('No se pudo leer ' + f.hoja + ': no se cambió nada.');
    return filas;
  };
  var QUIEN = 'Actualización desde vigentes', t = ahora(), cat = leerCatalogos(), corte = corteAbierto(), act = {}, enU = {}, visto = {}, altas = [], cambios = [], fases = [], corteAct = '';
  var mtc = fuente(FUENTE_UNIVERSO);
  fuente(FUENTE_REPORTE).forEach(function (a) { act[campo(a, ['COD INTERNO'])] = a; });
  var universo = leer(H.UNIVERSO), previo = {}, reps = leer(H.REPORTES), modal = [];
  universo.forEach(function (f) { enU[f['COD INTERNO']] = f; });
  leer(H.ULTIMO).forEach(function (r) { previo[r['COD INTERNO']] = r; });
  var ultimo = Object.assign({}, previo);
  mtc.forEach(function (r) {
    var cod = campo(r, ['COD INTERNO']); if (!cod || visto[cod]) return; visto[cod] = true;
    var a = act[cod], id = identidadVigente(r, a || {}), f = enU[cod];
    if (!f) {
      f = Object.assign({ 'COD INTERNO': cod }, id, { 'Crédito suplementario': 'NO', 'Hoja de Ruta': 'NO', 'Fecha de alta': t, 'Registrado por': QUIEN });
      universo.push(f); enU[cod] = f; altas.push(cod);
    } else {
      var dif = Object.keys(id).filter(function (k) { return id[k] !== txt(f[k]) && !(k === 'Tipo de Órgano ejecutor' && !id[k]); });
      if (dif.length) {
        if (dif.indexOf('Modalidad de ejecución') >= 0) modal.push(f);
        dif.forEach(function (k) { f[k] = id[k]; }); f['Última modificación'] = t; f['Modificado por'] = QUIEN;
        cambios.push(cod + ' (' + dif.join(', ') + ')');
      }
    }
    if (a && datosTipo(id['Tipo'])) {
      var u = reporteVigente(cod, a, id, QUIEN, t), fase = (cat.modalidades[u['Modalidad de ejecución']] || []).filter(function (x) { return clave(x.fase) === clave(u['Fase']); })[0];
      if (fase) u['Fase'] = fase.fase; else fases.push(cod);
      if (id['Tipo de Código'] !== 'CUI' && u['Monto reportado S/'] === '') u['Monto reportado S/'] = '0';
      ultimo[cod] = u; corteAct = u['Corte'];
    }
  });
  escribir(H.UNIVERSO, universo);
  modal.forEach(function (f) { modalidadEnReporte(f, cat, corte); });
  escribir(H.ULTIMO, Object.keys(ultimo).map(function (k) { return ultimo[k]; }));
  var copias = [], campos = CAMPOS_REPORTE.filter(function (k) { return k !== 'Nivel de alerta'; });   // la alerta que marcó la unidad se respeta
  reps = leer(H.REPORTES);
  reps.forEach(function (r, i) {
    var c = r['COD INTERNO'], p = previo[c], u = ultimo[c]; if (r['Estado'] !== 'Borrador' || !p || !u) return;
    if (!campos.every(function (k) { return txt(r[k]) === txt(p[k]); }) || campos.every(function (k) { return txt(u[k]) === txt(p[k]); })) return;
    campos.concat(['Modalidad de ejecución']).forEach(function (k) { r[k] = u[k]; }); if (!txt(r['Nivel de alerta'])) r['Nivel de alerta'] = u['Nivel de alerta'];
    copias.push(i);
  });
  if (copias.length) actualizarFilas(H.REPORTES, reps, copias);
  var fuera = universo.filter(function (f) { return !visto[f['COD INTERNO']]; }).map(function (f) { return f['COD INTERNO']; });
  var msg = 'Altas: ' + (altas.join(', ') || 'ninguna') + '\nCorregidas: ' + cambios.length + (cambios.length ? ' · ' + cambios.join('; ') : '') +
    '\nÚltimo reporte: ' + Object.keys(act).length + ' intervenciones del corte ' + corteAct + '\nBorradores actualizados: ' + copias.length +
    (fuera.length ? '\nSolo en este Sheet (no están en IntervencionesMTC): ' + fuera.join(', ') : '') + (fases.length ? '\nFase fuera del catálogo: ' + fases.join(', ') : '');
  anotar(QUIEN, 'Actualizar desde vigentes', msg.replace(/\n/g, ' · ').slice(0, 2000)); console.log(msg);
  return msg;
}
function menuActualizar() { SpreadsheetApp.getUi().alert(actualizarDesdeVigentes()); }

/**
 * Carga inicial desde las pestañas (pegar valores, con su fila de encabezados):
 *   Carga_Universo   ← pestaña IntervencionesMTC (universo) de la Hoja de Ruta
 *   Carga_Actual     ← pestaña Actual del Sheet Carpeta_Departamental (último corte publicado)
 *   Carga_Maestro    ← pestaña Maestro_interv de la Hoja de Ruta
 *   Carga_Financiera ← tabla Financiera del consolidador (CUI, Costo de Inversión, PIA, PIM, Devengado Anual)
 *   Carga_Credito    ← hoja del crédito suplementario (COD INTERNO y/o CUI, Monto asignado) — opcional
 * Reescribe Universo, Último reporte, Financiera, catálogos derivados y el corte inicial publicado.
 */
function financiamientoDe(v) { var c = clave(v); return FINANCIAMIENTO.indexOf(c) >= 0 ? c : (esSi(v) ? 'SI' : 'NO'); }
function importarCargaInicial() {
  limpiarCaches(); prepararBase();
  var cu = leerCarga(H.CARGA_UNIVERSO, 'COD INTERNO');
  if (!cu.length) throw new Error('Carga_Universo está vacía');
  var ca = leerCarga(H.CARGA_ACTUAL, 'COD INTERNO');
  var cm = leerCarga(H.CARGA_MAESTRO, 'COD INTERNO');
  var cf = leerCarga(H.CARGA_FINANCIERA, 'CUI');
  var cc = leerCarga(H.CARGA_CREDITO, 'COD INTERNO'); if (!cc.length) cc = leerCarga(H.CARGA_CREDITO, 'CUI');
  var resumen = [];
  var act = {}; ca.forEach(function (r) { act[campo(r, ['COD INTERNO'])] = r; });
  var mae = {}; cm.forEach(function (r) { var k = campo(r, ['COD INTERNO']); if (k && !mae[k]) mae[k] = r; });
  // Grupo y Órgano son datos de la unidad: se toman del Maestro (cada unidad tiene uno solo)
  var uniMae = {}; cm.forEach(function (r) { var u = campo(r, ['Unidad']); if (u && !uniMae[u]) uniMae[u] = { grupo: campo(r, ['Grupo']), organo: campo(r, ['Órgano']) }; });
  var cred = { cod: {}, cui: {} };
  cc.forEach(function (r) {
    var m = campo(r, ['Monto asignado', 'Monto']); var k = campo(r, ['COD INTERNO']); var c = campo(r, ['CUI', 'Código']);
    if (k) cred.cod[k] = m || '0'; if (c) partirCodigos(c).forEach(function (x) { cred.cui[x] = m || '0'; });
  });
  var unidades = {}, listas = { 'Tipo de Infraestructura': {}, 'Tipo de Órgano ejecutor': {}, 'Incluida en': {} };
  var vistos = {}, universo = [], ultimos = [], corteIni = '', difHR = 0;
  var t = ahora();
  cu.forEach(function (r) {
    var cod = campo(r, ['COD INTERNO']); if (!cod || vistos[cod]) { if (cod) resumen.push('Duplicado omitido: ' + cod); return; }
    vistos[cod] = true;
    var a = act[cod] || {}; var m = mae[cod] || {};
    var sigla = campo(r, ['Entidad Reportante', 'Unidad reportante']);
    if (sigla) unidades[sigla] = unidades[sigla] || campo(r, ['Viceministerio', 'Órgano']);   // solo de respaldo si la unidad no está en el Maestro
    var id = identidadVigente(r, a), conDatos = datosTipo(id['Tipo']), cods = partirCodigos(id['Código']);
    var infra = id['Tipo de Infraestructura'], organo = id['Tipo de Órgano ejecutor'];
    if (infra) listas['Tipo de Infraestructura'][infra] = 1;
    if (organo) listas['Tipo de Órgano ejecutor'][organo] = 1;
    ORGANOS_EJECUTORES.forEach(function (o) { listas['Tipo de Órgano ejecutor'][o] = 1; });
    // Hoja de Ruta y Cartera Priorizada: la fuente oficial es el Maestro_interv
    var hr = (mae[cod] && clave(campo(m, ['Vigente'])) !== 'NO') ? 'SI' : 'NO';
    if (hr !== (esSi(campo(r, ['HOJA DE RUTA'])) ? 'SI' : 'NO')) difHR++;
    var cartera = '', relev = '', incl = '';
    if (hr === 'SI') {
      var perMae = clave(campo(m, ['Periodicidad'])), vigMae = clave(campo(m, ['Vigente'])), tipoMae = clave(campo(m, ['Tipo']));
      cartera = (perMae === 'SEMANAL' && vigMae !== 'NO' && tipoMae === 'INTERVENCIONES') ? 'SI' : 'NO';
      relev = campo(m, ['Relevancia sectorial']);
      incl = campo(m, ['Incluida en', 'Priorizadas']).split(';').map(txt).filter(function (x) { return x && clave(x) !== 'NO PRIORIZADA'; }).join('; ');
      incl.split(';').map(txt).filter(Boolean).forEach(function (x) { listas['Incluida en'][x] = 1; });
    }
    var mc = cred.cod[cod]; if (mc === undefined) cods.forEach(function (c) { if (cred.cui[c] !== undefined) mc = cred.cui[c]; });
    if (!conDatos) mc = undefined;
    universo.push(Object.assign({ 'COD INTERNO': cod }, id, {
      'Crédito suplementario': mc !== undefined ? 'SI' : 'NO', 'Monto del crédito S/': mc !== undefined ? String(num(mc) || 0) : '',
      'Hoja de Ruta': hr, 'Cartera Priorizada': cartera, 'Relevancia sectorial': relev, 'Incluida en': incl,
      'Fecha de alta': t, 'Registrado por': 'Carga inicial', 'Última modificación': '', 'Modificado por': ''
    }));
    if (a && Object.keys(a).length) {
      var corte = campo(a, ['Corte']);
      if (corte && ordenFecha(normalizarFecha(corte)) > ordenFecha(corteIni)) corteIni = normalizarFecha(corte);
      ultimos.push(reporteVigente(cod, a, id, 'Carga inicial', t));
    }
  });
  // Catálogos derivados de la data vigente
  Object.keys(uniMae).forEach(function (s) { if (!(s in unidades)) unidades[s] = ''; });   // unidades que solo están en la Hoja de Ruta
  // Grupo y Órgano de cada unidad: del Maestro; si la unidad no figura allí, el órgano sale del universo de origen
  escribir(H.CAT_UNIDADES, Object.keys(unidades).sort().map(function (s) {
    var m = uniMae[s] || {};
    return { 'Sigla': s, 'Nombre': s, 'Grupo': m.grupo || '', 'Órgano': m.organo || unidades[s] || '' };
  }));
  var otras = leer(H.CAT_LISTAS).filter(function (l) { return !listas[l['Lista']] || !Object.keys(listas[l['Lista']]).length; });
  var nuevas = [];
  Object.keys(listas).forEach(function (n) {
    var vals = Object.keys(listas[n]).sort();
    if (n === 'Tipo de Órgano ejecutor') vals = ORGANOS_EJECUTORES.concat(vals.filter(function (v) { return ORGANOS_EJECUTORES.indexOf(v) < 0; }));   // orden del catálogo
    vals.forEach(function (v) { nuevas.push({ 'Lista': n, 'Valor': v }); });
  });
  escribir(H.CAT_LISTAS, otras.concat(nuevas));
  // Fases fuera del catálogo: se informa para corregir en el primer corte
  var mf = {}; catalogoModalidadFase().forEach(function (f) { mf[f['Modalidad'] + '|' + clave(f['Fase'])] = f['Fase']; });
  var fueraCat = 0;
  ultimos.forEach(function (u) {
    var k = u['Modalidad de ejecución'] + '|' + clave(u['Fase']);
    if (mf[k]) u['Fase'] = mf[k]; else if (u['Modalidad de ejecución'] || u['Fase']) fueraCat++;
  });
  // Una sola fecha de corte para el último reporte; sin CUI válido y sin monto → 0
  var porCod = {}; universo.forEach(function (u) { porCod[u['COD INTERNO']] = u; });
  ultimos.forEach(function (u) {
    u['Corte'] = corteIni; u['ID reporte'] = idReporte(u['COD INTERNO'], corteIni);
    var f = porCod[u['COD INTERNO']] || {};
    if (f['Tipo de Código'] !== 'CUI' && u['Monto reportado S/'] === '') u['Monto reportado S/'] = '0';
  });
  escribir(H.UNIVERSO, universo);
  escribir(H.ULTIMO, ultimos);
  if (cf.length) {
    escribir(H.FINANCIERA, cf.map(function (f) {
      return { 'CUI': campo(f, ['CUI']).replace(/\.0+$/, ''), 'Costo de Inversión': String(num(campo(f, ['Costo de Inversión', 'costo_inversion'])) || 0),
        'PIA': String(num(campo(f, ['PIA'])) || 0), 'PIM': String(num(campo(f, ['PIM'])) || 0),
        'Devengado Anual': String(num(campo(f, ['Devengado Anual', 'Devengado'])) || 0), 'Fuente del costo': campo(f, ['fuente_costo', 'Fuente del costo']),
        'Fecha de consulta': 'Carga inicial' };
    }));
  }
  // Actual, CUI vigentes y KPIs del corte inicial (mismo cálculo que la publicación), para comparar con la Carpeta Departamental
  var cat0 = leerCatalogos();
  var alcance0 = universo.filter(function (u) { return u['Vigente'] === 'SI' && enModulo(cat0, u); });
  var calc0 = calcularActual(corteIni, alcance0, {}, leer(H.FINANCIERA), ultimos);
  escribirActual(H.ACTUAL, calc0.enc, calc0.filas, corteIni);
  escribir(H.CUIS, calc0.cuis);
  escribir(H.KPIS, [
    { 'Indicador': 'Intervenciones', 'Valor': calc0.kpis.intervenciones, 'Unidad': 'Número', 'Corte': corteIni, 'Calculado el': t },
    { 'Indicador': 'Costo de inversión', 'Valor': (calc0.kpis.total / 1e6).toFixed(1), 'Unidad': 'Millones de soles', 'Corte': corteIni, 'Calculado el': t },
    { 'Indicador': 'Proyectos', 'Valor': calc0.kpis.proyectos, 'Unidad': 'Número', 'Corte': corteIni, 'Calculado el': t },
    { 'Indicador': 'Servicios', 'Valor': calc0.kpis.servicios, 'Unidad': 'Número', 'Corte': corteIni, 'Calculado el': t }
  ]);
  if (corteIni && !leer(H.CORTES).some(function (c) { return c['Corte'] === corteIni; })) {
    agregar(H.CORTES, [{ 'Corte': corteIni, 'Plazo': corteIni, 'Estado': 'Publicado', 'Abierto por': 'Carga inicial', 'Fecha de apertura': t,
      'Financiera cargada': cf.length ? 'SI' : 'NO', 'Publicado por': 'Carga inicial', 'Fecha de publicación': t,
      'Intervenciones': String(calc0.kpis.intervenciones), 'Monto total S/': String(Math.round(calc0.kpis.total)) }]);
  }
  // Responsable OGAME del maestro → asignaciones de la Hoja de Ruta (por intervención)
  var asign = leer(H.ASIGNACIONES); var nA = 0;
  universo.forEach(function (u) {
    if (u['Hoja de Ruta'] !== 'SI') return;
    var resp = campo(mae[u['COD INTERNO']] || {}, ['Responsable OGAME']);
    if (!resp || clave(resp) === 'NO APLICA') return;
    if (asign.some(function (a) { return a['Ámbito'] === AMBITO_HR && a['Clave'] === u['COD INTERNO'] && !a['Hasta']; })) return;
    asign.push({ 'Ámbito': AMBITO_HR, 'Clave': u['COD INTERNO'], 'Especialista': resp, 'Desde': t, 'Hasta': '', 'Asignado por': 'Carga inicial' }); nA++;
  });
  escribir(H.ASIGNACIONES, asign);
  var sinMaestro = universo.filter(function (u) { return u['Hoja de Ruta'] === 'SI' && !mae[u['COD INTERNO']]; }).length;
  var maestroFuera = cm.filter(function (m) { var k = campo(m, ['COD INTERNO']); return k && !vistos[k] && clave(campo(m, ['Vigente'])) !== 'NO'; }).length;
  var msg = 'Universo: ' + universo.length + ' (' + universo.filter(function (u) { return u['Vigente'] === 'SI'; }).length + ' vigentes) · Último reporte: ' + ultimos.length +
    ' (corte ' + (corteIni || '—') + ') · Financiera: ' + cf.length + ' CUI · Asignaciones HR: ' + nA +
    ' · Hoja de Ruta distinta entre universo y maestro (se usó el maestro): ' + difHR + ' · Hoja de Ruta sin dato en el maestro: ' + sinMaestro + ' · Maestro vigente fuera del universo (pendiente de alinear): ' + maestroFuera +
    ' · Actual: ' + calc0.kpis.intervenciones + ' intervenciones, S/ ' + miles(calc0.kpis.total / 1e6, 1) + ' MM (MEF ' + miles(calc0.kpis.totalMef / 1e6, 1) + ' en ' + calc0.kpis.cuis + ' CUI + unidad ' + miles(calc0.kpis.totalUnidad / 1e6, 1) + ')' +
    ' · Reportes con fase fuera del catálogo: ' + fueraCat + (resumen.length ? ' · ' + resumen.slice(0, 5).join('; ') : '');
  anotar('Carga inicial', 'Importar carga inicial', msg);
  return msg;
}
function normalizarFecha(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, CONFIG_INT.ZONA, 'dd/MM/yyyy');
  var s = txt(v); var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if (m) { var y = m[3].length === 2 ? '20' + m[3] : m[3]; return ('0' + m[1]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + y; }
  var d = new Date(s); return isNaN(d) ? s : Utilities.formatDate(d, CONFIG_INT.ZONA, 'dd/MM/yyyy');
}
// Área de influencia: NACIONAL o departamentos del catálogo (mayúsculas con tilde), separados por «, »
function normArea(v) {
  var partes = txt(v).split(/\s*(?:,|;|\/|\n|\s+Y\s+)\s*/i).map(txt).filter(Boolean);
  if (partes.some(function (p) { return clave(p) === 'NACIONAL'; })) return 'NACIONAL';
  var out = [];
  partes.forEach(function (p) {
    var d = DEPARTAMENTOS.filter(function (x) { return clave(x) === clave(p); })[0] || p.toUpperCase();
    if (out.indexOf(d) < 0) out.push(d);
  });
  return out.join(', ');
}
function normModalidad(v) {
  var k = clave(v);
  var mapa = { 'OBRA PUBLICA': 'OBRA PÚBLICA', 'APP': 'APP', 'APP PA': 'APP PA', 'ACUERDO GOBIERNO A GOBIERNO (GTOG)': 'ACUERDO GOBIERNO A GOBIERNO (GTOG)',
    'OBRAS POR IMPUESTOS': 'OBRAS POR IMPUESTOS', 'ADM. DIRECTA - POR CONTRATA': 'ADM. DIRECTA - POR CONTRATA',
    'CANON/TASA POR COBERTURA': 'CANON/TASA POR COBERTURA', 'INVERSION PRIVADA': 'INVERSIÓN PRIVADA', 'POR DEFINIR': 'POR DEFINIR' };
  return mapa[k] || txt(v);
}
