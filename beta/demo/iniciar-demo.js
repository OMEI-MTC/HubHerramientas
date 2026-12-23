/**
 * Arranque del MODO DEMO: arma una base de ejemplo en el simulador de Sheets con el
 * mismo backend real (backend/IntervencionesMTC_backend.gs) y expone DEMO_API(payload).
 * Requiere cargar antes: simulador-sheets.js y datos-demo.js, y haber definido window.BACKEND_DEMO
 * con las funciones del backend (ver cargarBackendDemo en la página), aisladas del resto de la página.
 */
(function (global) {
  'use strict';
  const CLAVE_DEMO = 'demo';
  // Accesos del Hub (pestañas Usuarios y Permisos), igual estructura que el Sheet de accesos real
  const USUARIOS_DEMO = [
    ['admin', 'OMEI', 'Administrador', 'Administrador de la plataforma (demo)'],
    ['direccion', 'OMEI', 'Director', 'Dirección OMEI (demo)'],
    ['esp.omei', 'OMEI', 'Especialista 1', 'Especialista OMEI (demo)'],
    ['esp.omei2', 'OMEI', 'Especialista 1', 'Especialista OMEI 2 (demo)'],
    ['esp.vmt', 'VMT', 'Especialista 1', 'Validador VMT (demo)']
  ];
  const PERMISOS_DEMO = [
    ['Unidad / Órgano', 'Rol', 'Alcance de edición', 'Edita sin asignación', 'Intervenciones MTC', 'Hoja de Ruta', 'Cartera Priorizada', 'Puentes MTC', 'Emergencias'],
    ['DESPACHO', 'Especialista 1', 'Propia', 'NO', 'Consulta', 'Validar N1', 'Validar N1', 'Consulta', 'Consulta'],
    ['DESPACHO', 'Usuario', 'Ninguno', 'NO', 'Consulta', 'Consulta', 'Consulta', 'Consulta', 'Consulta'],
    ['VMT', 'Especialista 1', 'Propia', 'NO', 'Consulta', 'Validar N1', 'Validar N1', 'Consulta', 'Consulta'],
    ['VMT', 'Usuario', 'Ninguno', 'NO', 'Consulta', 'Consulta', 'Consulta', 'Consulta', 'Consulta'],
    ['VMC', 'Especialista 1', 'Propia', 'NO', 'Consulta', 'Validar N1', 'Validar N1', 'Consulta', 'Consulta'],
    ['VMC', 'Usuario', 'Ninguno', 'NO', 'Consulta', 'Consulta', 'Consulta', 'Consulta', 'Consulta'],
    ['SG', 'Especialista 1', 'Propia', 'NO', 'Consulta', 'Validar N1', 'Validar N1', 'Consulta', 'Consulta'],
    ['OGAME', 'Usuario', 'Ninguno', 'NO', 'Consulta', 'Consulta', 'Consulta', 'Consulta', 'Consulta'],
    ['OMEI', 'Director', 'Todas', 'NO', 'Gestionar corte, Asignar, Validar N1', 'Consulta', 'Consulta', 'Consulta', 'Consulta'],
    ['OMEI', 'Administrador', 'Todas', 'NO', 'Administrar', 'Administrar', 'Administrar', 'Administrar', 'Administrar'],
    ['OMEI', 'Especialista 1', 'Asignadas', 'SI', 'Validar N1', 'Consulta', 'Validar N2', 'Consulta', 'Consulta'],
    ['OAI', 'Especialista 1', 'Asignadas', 'SI', 'Consulta', 'Consulta', 'Consulta', 'Consulta', 'Consulta']
  ];

  const B = () => global.BACKEND_DEMO;
  function escribirMatriz(nombre, filas) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const h = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
    const ancho = filas.reduce((m, f) => Math.max(m, f.length), 0);
    h.clearContents();
    h.getRange(1, 1, filas.length, ancho).setValues(filas.map(f => f.concat(Array(ancho - f.length).fill(''))));
  }

  function construirBase() {
    SimuladorSheets.reiniciar();
    Object.entries(global.DEMO_CARGA).forEach(([n, filas]) => escribirMatriz(n, filas));
    B().prepararBase();
    const msg = B().importarCargaInicial();
    const unidades = B().leer(B().H.CAT_UNIDADES).map(u => u['Sigla']);
    const usuarios = [['Usuario', 'Contraseña', 'Nombre', 'Unidad / Órgano', 'Rol', 'Activo']]
      .concat(USUARIOS_DEMO.map(([u, un, r, n]) => [u, CLAVE_DEMO, n, un, r, 'SI']))
      .concat(unidades.map(s => ['pf.' + s.toLowerCase(), CLAVE_DEMO, 'Punto focal ' + s + ' (demo)', s, 'Especialista 1', 'SI']));
    escribirMatriz('Usuarios', usuarios);
    escribirMatriz('Permisos', PERMISOS_DEMO.concat(unidades.map(s => [s, 'Especialista 1', 'Propia', 'NO', 'Registrar, Solicitar', 'Registrar', 'Registrar', 'Consulta', 'Consulta'])));
    const t = B().ahora();
    const asign = B().leer(B().H.ASIGNACIONES).concat(
      ['PVN', 'DGPPT', 'PVD'].filter(s => unidades.includes(s)).map(s => ({ 'Ámbito': 'Carpeta Departamental', 'Clave': s, 'Especialista': 'esp.omei', 'Desde': t, 'Hasta': '', 'Asignado por': 'Demo' })));
    B().escribir(B().H.ASIGNACIONES, asign);
    B().agregar(B().H.CORTES, [{ 'Corte': '26/11/2026', 'Plazo': '01/12/2026', 'Estado': 'Abierto', 'Abierto por': 'direccion', 'Fecha de apertura': t, 'Financiera cargada': 'NO' }]);
    SimuladorSheets.guardar();
    return msg;
  }

  function asegurarBase() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss.getSheetByName('Universo') || !ss.getSheetByName('Usuarios') || !ss.getSheetByName('Reporte abierto') ||
        ss.getSheetByName('Universo').getDataRange().getValues()[0].indexOf('Modalidad de ejecución') < 0) return construirBase();   // demo de una versión anterior → se rehace
    return null;
  }

  // Ejecuta el código del backend en un ámbito propio (sus nombres no chocan con los de la página)
  global.cargarBackendDemo = src => {
    global.BACKEND_DEMO = new Function(src + '\n;return { procesar, prepararBase, importarCargaInicial, guardarPuntoRestauracion, restaurarPuntoRestauracion, leer, escribir, agregar, ahora, H };')();
  };
  // Igual que el navegador: rearma las listas que el servidor envía como tabla
  function expandir(o) {
    if (!o || typeof o !== 'object') return o;
    if (o.__tabla) return o.f.map(f => { const x = {}; o.k.forEach((k, i) => { if (f[i] !== null) x[k] = f[i]; }); return x; });
    if (Array.isArray(o)) return o.map(expandir);
    for (const k in o) o[k] = expandir(o[k]);
    return o;
  }
  global.DEMO = {
    usuarios: () => { const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios'); const v = h ? h.getDataRange().getValues() : [];
      return v.slice(1).filter(r => r[0]).map(r => ({ usuario: r[0], rol: r[3] + ' · ' + r[4], unidad: r[3] })); },
    reiniciar: () => { try { CacheService.getScriptCache().removeAll(['accesos_v1', 'catalogos_v1']); } catch (e) {} return construirBase(); },
    asegurar: asegurarBase,
    // Simula la red: copia profunda de ida y vuelta, como JSON por HTTP
    api: payload => {
      const r = B().procesar(JSON.parse(JSON.stringify(payload)));
      SimuladorSheets.guardar();
      return expandir(JSON.parse(JSON.stringify(r)));
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
