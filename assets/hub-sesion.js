/**
 * Sesión única del Hub OGAME (ingreso con usuario y contraseña para todos los módulos).
 * La contraseña la verifica el Apps Script «Acceso al Hub» (backend/AccesoHub.gs); aquí solo se
 * guarda el pase firmado que devuelve (8 horas), en este navegador, para todas las páginas del Hub.
 *
 * Uso:
 *  · Portada:   HubSesion.ingresar(usuario, clave), HubSesion.actual(), HubSesion.salir()
 *  · Módulos:   HubSesion.exigir('Hoja de Ruta')  → si no hay sesión, vuelve a la portada y, al
 *               ingresar, regresa a la página. HubSesion.franja() dibuja nombre · unidad · rol · Salir.
 */
(function (global) {
  'use strict';
  var URL_ACCESO = 'https://script.google.com/macros/s/AKfycbyAmKMdhn5rhRAZeJ3LWLVHiVtftxV1MEOWPpaYEnXAUE4qcUdyFbUmYS5iH_IsAVLO/exec';
  var CLAVE = 'hub_ogame_pase';
  var PORTADA = 'index.html';
  // Página del Hub → columna de Permisos que la gobierna (pestaña Módulos del piloto)
  var MODULO_DE_PAGINA = {
    'intervenciones-mtc.html': 'Intervenciones MTC',
    'departamentales.html': 'Intervenciones MTC',
    'registro-intervenciones.html': 'Intervenciones MTC',
    'hoja-de-ruta.html': 'Hoja de Ruta',
    'visor-cartera-priorizada.html': 'Cartera Priorizada',
    'puentes.html': 'Puentes MTC',
    'emergencias.html': 'Emergencias'
  };

  function leer() { try { return JSON.parse(localStorage.getItem(CLAVE) || 'null'); } catch (e) { return null; } }
  function guardar(o) { try { localStorage.setItem(CLAVE, JSON.stringify(o)); } catch (e) {} }
  function borrar() { try { localStorage.removeItem(CLAVE); } catch (e) {} }

  async function llamar(payload) {
    var resp;
    try {
      resp = await fetch(URL_ACCESO, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, redirect: 'follow', body: JSON.stringify(payload) });
    } catch (e) { throw new Error('No se pudo conectar con el servidor de acceso. Revisa tu conexión e inténtalo de nuevo.'); }
    var t = await resp.text();
    try { return JSON.parse(t); } catch (e) { throw new Error('El servidor de acceso respondió algo inesperado.'); }
  }

  // Sesión vigente o null (sin consultar al servidor)
  function actual() {
    var s = leer();
    if (!s || !s.token || !s.sesion) return null;
    if (s.vence && Date.now() > s.vence) return null;
    return s;
  }
  function vencida() { var s = leer(); return !!(s && s.vence && Date.now() > s.vence); }

  async function ingresar(usuario, clave) {
    var r = await llamar({ accion: 'login', usuario: usuario, clave: clave });
    if (!r.ok) throw new Error(r.mensaje || 'Usuario o contraseña incorrectos.');
    var s = { token: r.token, sesion: r.sesion, vence: r.vence };
    guardar(s);
    return s;
  }

  // Revalida con el servidor y actualiza permisos (p. ej. si cambiaron en el Sheet). Devuelve null si ya no vale.
  async function refrescar() {
    var s = actual(); if (!s) return null;
    try {
      var r = await llamar({ accion: 'sesion', token: s.token });
      if (r.ok) { s.sesion = r.sesion; s.vence = r.vence || s.vence; guardar(s); return s; }
      if (r.sesion === false) { borrar(); return null; }
    } catch (e) { /* sin conexión: se mantiene la sesión local hasta que venza */ }
    return s;
  }

  async function salir(irAPortada) {
    var s = leer(); borrar();
    if (s && s.token) { try { await llamar({ accion: 'salir', token: s.token }); } catch (e) {} }
    if (irAPortada === false) return;
    // Desde una portada (index o la de prueba) se queda en ella y muestra el ingreso; desde un módulo, va a la portada
    if (!moduloDePagina(paginaActual())) location.replace(location.pathname);
    else location.href = rutaPortada();
  }

  function paginaActual() { return (location.pathname.split('/').pop() || PORTADA).toLowerCase(); }
  function rutaPortada(extra) {
    var base = /\/beta\//.test(location.pathname) ? '../' + PORTADA : PORTADA;
    return base + (extra ? '?' + extra : '');
  }
  // Destino seguro tras ingresar: solo una página .html del propio Hub, nunca otra dirección
  function destinoSeguro(v) {
    v = String(v || '');
    return /^(beta\/)?[a-z0-9_-]+\.html(\?[^#]*)?$/i.test(v) && v.toLowerCase().indexOf(PORTADA) !== 0 ? v : '';
  }
  function moduloDePagina(pagina) { return MODULO_DE_PAGINA[String(pagina || '').toLowerCase()] || null; }

  // ¿Puede ver el módulo? (los módulos «Restringido» solo aparecen en sesion.modulos a quien tiene funciones)
  function puedeVer(modulo, s) {
    s = s || actual(); if (!s) return false;
    return !modulo || (s.sesion.modulos || []).indexOf(modulo) >= 0;
  }
  function funciones(modulo, s) { s = s || actual(); return s ? ((s.sesion.funciones || {})[modulo] || []) : []; }
  function tiene(modulo, funcion, s) { return funciones(modulo, s).indexOf(funcion) >= 0; }

  // Para las páginas de módulos: sin sesión → portada (y vuelve aquí al ingresar)
  function exigir(modulo) {
    var s = actual();
    // Ruta de esta página relativa a la portada (p. ej. «hoja-de-ruta.html» o «beta/registro-intervenciones.html»)
    var rel = (/\/beta\//.test(location.pathname) ? 'beta/' : '') + paginaActual();
    var volver = encodeURIComponent(rel + location.search);
    if (!s) { location.replace(rutaPortada((vencida() ? 'expirada=1&' : '') + 'volver=' + volver)); return null; }
    modulo = modulo || moduloDePagina(paginaActual());
    if (modulo && !puedeVer(modulo, s)) { location.replace(rutaPortada()); return null; }
    refrescar().then(function (n) { if (!n) location.replace(rutaPortada('expirada=1&volver=' + volver)); });
    return s;
  }

  // Franja de sesión para los módulos: nombre (usuario) · unidad · rol, y «Salir»
  function franja(contenedor) {
    var s = actual(); if (!s || !contenedor) return;
    var x = s.sesion, esc = function (t) { return String(t == null ? '' : t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
    contenedor.innerHTML = '<div style="background:#EEF4FF;border-bottom:1px solid #D5E2F5;display:flex;align-items:center;gap:12px;padding:8px 28px;font-size:13.5px;color:#1F3B63;font-family:inherit">' +
      '<svg aria-hidden="true" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#0055A5" stroke-width="2"><path d="M20 21v-2a4 4 0 00-4-4H8a4 4 0 00-4 4v2"></path><circle cx="12" cy="7" r="4"></circle></svg>' +
      '<span><b>' + esc(x.nombre) + '</b> (' + esc(x.usuario) + ') · ' + esc(x.unidad) + ' · ' + esc(x.rol) + '</span>' +
      '<span style="margin-left:auto"></span>' +
      '<button type="button" id="hub-salir" style="font-family:inherit;font-size:13px;font-weight:700;color:#0055A5;background:#fff;border:1.5px solid #0055A5;border-radius:20px;padding:4px 14px;cursor:pointer">Salir</button></div>';
    contenedor.querySelector('#hub-salir').onclick = function () { salir(); };
  }

  // Sesión en el encabezado rojo del módulo, igual que en la portada: iniciales, nombre, unidad · rol y
  // «Salir», junto a «Regresar a página principal». Devuelve false si el encabezado no tiene ese botón.
  function enCabecera(cab) {
    var s = actual(); if (!s) return false;
    var volver = cab.querySelector('a[href="index.html"], a[href="../index.html"], .btn-back');
    if (!volver) return false;
    if (!document.getElementById('hub-sesion-css')) {
      var st = document.createElement('style'); st.id = 'hub-sesion-css';
      st.textContent =
        '.hub-acciones{display:flex;align-items:center;gap:10px;margin-left:auto;flex-shrink:0}' +
        '.hub-chip{display:flex;align-items:center;gap:10px;background:rgba(0,0,0,0.18);border-radius:24px;padding:6px 14px 6px 6px}' +
        '.hub-ini{width:34px;height:34px;border-radius:50%;background:#fff;color:#C8102E;font-weight:800;font-size:13px;display:flex;align-items:center;justify-content:center}' +
        '.hub-nom{font-size:14px;font-weight:700;color:#fff;line-height:1.25}' +
        '.hub-det{font-size:12px;color:rgba(255,255,255,0.9);line-height:1.25}' +
        '.hub-salir{background:transparent;color:#fff;border:2px solid #fff;border-radius:24px;padding:7px 16px;font-family:inherit;font-size:14px;font-weight:700;cursor:pointer}' +
        '.hub-salir:hover{background:rgba(255,255,255,0.12)}' +
        // «Regresar a página principal» con el mismo estilo en todos los módulos (azul relleno)
        '.hub-acciones .btn-back{display:flex;align-items:center;gap:7px;margin:0;background:#003F7D !important;color:#fff !important;' +
        'border:2px solid #003F7D !important;border-radius:24px !important;padding:7px 16px !important;font-family:inherit;font-size:14px !important;' +
        'font-weight:700 !important;text-decoration:none;box-shadow:none !important;white-space:nowrap}' +
        '.hub-acciones .btn-back:hover{background:#00305f !important;border-color:#00305f !important}' +
        '@media (max-width:900px){.hub-chip .hub-txt{display:none}.hub-chip{padding:6px}}';
      document.head.appendChild(st);
    }
    var x = s.sesion;
    var ini = String(x.nombre || x.usuario).split(/\s+/).filter(function (w) { return w && !/\.$/.test(w); })
      .slice(0, 2).map(function (w) { return w[0]; }).join('').toUpperCase();
    var caja = document.createElement('div'); caja.className = 'hub-acciones'; caja.id = 'hub-sesion';
    var chip = document.createElement('div'); chip.className = 'hub-chip';
    chip.title = (x.nombre || x.usuario) + ' (' + x.usuario + ')';
    var bIni = document.createElement('div'); bIni.className = 'hub-ini'; bIni.setAttribute('aria-hidden', 'true'); bIni.textContent = ini;
    var txt = document.createElement('div'); txt.className = 'hub-txt';
    var nom = document.createElement('div'); nom.className = 'hub-nom'; nom.textContent = x.nombre || x.usuario;
    var det = document.createElement('div'); det.className = 'hub-det'; det.textContent = [x.unidad, x.rol].filter(Boolean).join(' · ');
    txt.appendChild(nom); txt.appendChild(det); chip.appendChild(bIni); chip.appendChild(txt);
    var bs = document.createElement('button'); bs.type = 'button'; bs.className = 'hub-salir'; bs.textContent = 'Salir';
    bs.onclick = function () { salir(); };
    volver.parentNode.insertBefore(caja, volver);
    caja.appendChild(chip); caja.appendChild(bs); caja.appendChild(volver);
    return true;
  }

  // Para el <head> de cada módulo: oculta la página mientras comprueba la sesión (sin sesión → portada)
  // y, si hay sesión, agrega la franja con el usuario y «Salir» debajo del encabezado.
  function proteger(modulo) {
    var raiz = document.documentElement;
    raiz.classList.add('hub-verificando');
    var st = document.createElement('style');
    st.textContent = 'html.hub-verificando body{visibility:hidden}';
    (document.head || raiz).appendChild(st);
    var s = exigir(modulo);
    if (!s) return null;
    var poner = function () {
      var cab = document.querySelector('header.topbar, header.header, header');
      if (!(cab && enCabecera(cab))) {   // sin encabezado rojo: franja debajo, como antes
        var cont = document.createElement('div'); cont.id = 'hub-franja';
        if (cab && cab.parentNode) cab.parentNode.insertBefore(cont, cab.nextSibling);
        else document.body.insertBefore(cont, document.body.firstChild);
        franja(cont);
      }
      raiz.classList.remove('hub-verificando');
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', poner); else poner();
    return s;
  }

  global.HubSesion = { actual: actual, vencida: vencida, ingresar: ingresar, refrescar: refrescar, salir: salir, exigir: exigir, proteger: proteger,
    franja: franja, destinoSeguro: destinoSeguro, puedeVer: puedeVer, funciones: funciones, tiene: tiene, moduloDePagina: moduloDePagina };
})(window);
