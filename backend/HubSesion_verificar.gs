/**
 * ════════════════════════════════════════════════════════════════════════════
 *  VERIFICACIÓN DEL PASE DEL HUB — para pegar en el Apps Script de cada módulo
 * ════════════════════════════════════════════════════════════════════════════
 * Comprueba, sin llamar a nadie, que el pase que envía la página lo firmó el Apps Script
 * «Acceso al Hub» (backend/AccesoHub.gs) y que no venció. Devuelve el usuario; los permisos
 * se leen en el momento del Sheet de accesos (como ya lo hacen el beta y Puentes), así un
 * cambio en Permisos o «Activo = NO» rige de inmediato, aunque el pase siga vigente.
 *
 * Requiere en Propiedades del script del módulo:
 *   HUB_SECRETO = el mismo valor que en el Apps Script «Acceso al Hub».
 *
 * Uso:
 *   var p = verificarPaseHub_(d.token);
 *   if (!p.ok) return responder({ ok: false, sesion: false, mensaje: p.mensaje });
 *   var usuario = p.usuario;   // luego buscar su fila en Usuarios / Permisos del piloto
 *
 * Nota: «Salir» borra el pase en la página y lo anula en el Apps Script de acceso. Los
 * módulos no consultan esa anulación (para no hacer una llamada por cada acción); el pase
 * igual vence a las 8 horas y «Activo = NO» lo corta de inmediato.
 * ════════════════════════════════════════════════════════════════════════════
 */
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
