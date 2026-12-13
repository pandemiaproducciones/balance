/**
 * Balance – servidor para varios usuarios con datos cifrados.
 *
 * Instalación (una sola vez, la hace el administrador):
 *  1) Pega este código en Extensiones → Apps Script de tu hoja de administración.
 *  2) Ejecuta la función "configurar" y acepta los permisos.
 *  3) Implementar → Nueva implementación → Aplicación web
 *     (Ejecutar como: yo · Quién tiene acceso: cualquier usuario).
 *  4) En la hoja aparece el menú "Balance" → "Nuevo usuario".
 *     También basta con escribir un nombre en la columna A de "Usuarios":
 *     en un minuto aparece su link en la columna E.
 *
 * Los datos de cada usuario llegan cifrados desde la app: el administrador
 * no puede leerlos. Solo el texto dictado a Siri llega legible y se borra
 * apenas la app lo procesa.
 */

const APP_URL = 'https://pandemiaproducciones.github.io/balance/';
const CARPETA = 'Balance – usuarios';
const TROZO = 40000;
const COPIAS = 8; // copias de seguridad que se conservan por usuario
// URL de tu aplicación web (termina en /exec). Si la dejas vacía, se detecta sola.
const URL_FIJA = '';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Balance')
    .addItem('Nuevo usuario', 'nuevoUsuario')
    .addItem('Ver link de un usuario', 'verLink')
    .addItem('Configurar', 'configurar')
    .addItem('Hacer copia de seguridad ahora', 'respaldoSemanal')
    .addToUi();
}

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName('Usuarios');
  if (!h) {
    h = ss.insertSheet('Usuarios', 0);
    h.appendRow(['usuario', 'token', 'hojaId', 'creado', 'link']);
    h.setFrozenRows(1);
  }
  if (h.getRange(1, 5).getValue() !== 'link') h.getRange(1, 5).setValue('link');
  const ya = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'procesarPendientes'; });
  if (!ya) ScriptApp.newTrigger('procesarPendientes').timeBased().everyMinutes(1).create();
  instalarRespaldos();
  carpeta();
  try {
    SpreadsheetApp.getUi().alert('Balance quedó configurado. Ahora implementa la aplicación web y luego usa el menú Balance → Nuevo usuario.');
  } catch (e) {
    Logger.log('Balance quedó configurado.');
  }
}

function carpeta() {
  const it = DriveApp.getFoldersByName(CARPETA);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA);
}

function urlServicio() {
  if (URL_FIJA) return URL_FIJA;
  const u = ScriptApp.getService().getUrl();
  if (!u) throw new Error('Primero implementa la aplicación web (Implementar → Nueva implementación).');
  return u.replace(/\/dev$/, '/exec');
}

function linkMagico(usuario, token) {
  const crudo = JSON.stringify({ u: urlServicio(), n: usuario, t: token });
  const b64 = Utilities.base64EncodeWebSafe(Utilities.newBlob(crudo).getBytes()).replace(/=+$/, '');
  return APP_URL + '?conectar=' + b64;
}

function nuevoUsuario() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Nuevo usuario de Balance', 'Nombre de la persona:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const nombre = r.getResponseText().trim();
  if (!nombre) return;
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  if (!h) { ui.alert('Primero ejecuta Balance → Configurar.'); return; }
  const ya = h.getDataRange().getValues().slice(1).some(function (f) { return String(f[0]).toLowerCase() === nombre.toLowerCase(); });
  if (ya) { ui.alert('Ya existe un usuario con ese nombre.'); return; }
  const token = crearUsuario(h, nombre, 0);
  mostrarLink(nombre, token);
}

/** Crea la hoja y el token de un usuario. fila = 0 agrega una fila nueva. */
function crearUsuario(h, nombre, fila) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const hojaUsuario = SpreadsheetApp.create('Balance – ' + nombre);
  DriveApp.getFileById(hojaUsuario.getId()).moveTo(carpeta());
  const d = hojaUsuario.getSheets()[0];
  d.setName('Datos');
  d.appendRow(['clave', 'valor']);
  hojaUsuario.insertSheet('Bandeja').appendRow(['id', 'fecha', 'texto']);
  const datos = [nombre, token, hojaUsuario.getId(), new Date(), linkMagico(nombre, token)];
  if (fila) h.getRange(fila, 1, 1, 5).setValues([datos]); else h.appendRow(datos);
  return token;
}

/** Disparador cada minuto: crea los usuarios escritos a mano en la columna A. */
function procesarPendientes() {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  if (!h) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const filas = h.getDataRange().getValues();
    for (let i = 1; i < filas.length; i++) {
      const nombre = String(filas[i][0]).trim();
      if (!nombre) continue;
      if (!filas[i][1]) crearUsuario(h, nombre, i + 1);
      else if (!filas[i][4]) h.getRange(i + 1, 5).setValue(linkMagico(nombre, String(filas[i][1])));
    }
  } finally {
    lock.releaseLock();
  }
}

function verLink() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Link de Balance', 'Nombre del usuario:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const u = buscarPorNombre(r.getResponseText().trim());
  if (!u) { ui.alert('No encontré ese usuario.'); return; }
  mostrarLink(u.usuario, u.token);
}

function mostrarLink(nombre, token) {
  const link = linkMagico(nombre, token);
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:14px">' +
    '<p>Envía este link a <b>' + nombre + '</b> (por ejemplo por WhatsApp). Al abrirlo en su celular, Balance queda conectado y le pide crear su contraseña.</p>' +
    '<textarea style="width:100%;height:120px" onclick="this.select()">' + link + '</textarea>' +
    '<p style="color:#a33">Este link es la llave de acceso de esa persona: no lo publiques.</p></div>'
  ).setWidth(460).setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Link de ' + nombre);
}

function usuarios() {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  if (!h) return [];
  return h.getDataRange().getValues().slice(1).filter(function (f) { return f[0]; })
    .filter(function (f) { return f[1]; })
    .map(function (f) { return { usuario: String(f[0]), token: String(f[1]), hojaId: String(f[2]) }; });
}
function buscarPorNombre(n) { return usuarios().filter(function (u) { return u.usuario.toLowerCase() === n.toLowerCase(); })[0]; }
function buscarPorToken(t) { return t ? usuarios().filter(function (u) { return u.token === t; })[0] : null; }

/* ---------- servicio web ---------- */

function doGet(e) { return atender(e.parameter || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = e.parameter || {}; }
  return atender(p);
}

function atender(p) {
  const u = buscarPorToken(p.t || p.token);
  if (!u) return p.accion === 'anotar' ? texto('No pude anotar: el atajo no tiene un código válido.') : json({ ok: false, error: 'Acceso no válido' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(u.hojaId);
    if (p.accion === 'leer') return json(leer(ss, u));
    if (p.accion === 'guardar') { guardar(ss, p); return json({ ok: true }); }
    if (p.accion === 'anotar') return texto(anotar(ss, p.texto));
    if (p.accion === 'respaldos') return json({ ok: true, lista: listaRespaldos(ss) });
    if (p.accion === 'traerRespaldo') return json(traerRespaldo(ss, p.id));
    if (p.accion === 'bandejaOk') { borrarBandeja(ss, p.ids || []); return json({ ok: true }); }
    return json({ ok: false, error: 'Acción desconocida' });
  } finally {
    lock.releaseLock();
  }
}

function leer(ss, u) {
  const filas = ss.getSheetByName('Datos').getDataRange().getValues().slice(1);
  let llaves = null, datos = '';
  filas.forEach(function (f) {
    if (f[0] === 'llaves') llaves = JSON.parse(f[1]);
    else if (String(f[0]).indexOf('datos') === 0) datos += String(f[1]);
  });
  const bandeja = ss.getSheetByName('Bandeja').getDataRange().getValues().slice(1).filter(function (f) { return f[0]; })
    .map(function (f) { return { id: String(f[0]), fecha: f[1] instanceof Date ? Utilities.formatDate(f[1], 'America/Bogota', 'yyyy-MM-dd HH:mm') : String(f[1]), texto: String(f[2]) }; });
  return { ok: true, usuario: u.usuario, llaves: llaves, datos: datos ? JSON.parse(datos) : null, bandeja: bandeja };
}

function guardar(ss, p) {
  const h = ss.getSheetByName('Datos');
  const actual = h.getDataRange().getValues().slice(1);
  let llaves = p.llaves ? JSON.stringify(p.llaves) : null;
  if (!llaves) actual.forEach(function (f) { if (f[0] === 'llaves') llaves = String(f[1]); });
  const cifrado = JSON.stringify(p.datos || null);
  const filas = [['clave', 'valor']];
  if (llaves) filas.push(['llaves', llaves]);
  for (let i = 0, k = 0; i < cifrado.length; i += TROZO, k++) filas.push(['datos' + ('000' + k).slice(-4), cifrado.slice(i, i + TROZO)]);
  h.clearContents();
  h.getRange(1, 1, filas.length, 2).setValues(filas);
}

function anotar(ss, t) {
  t = String(t || '').trim();
  if (!t) return 'No escuché nada para anotar.';
  if (/^\s*(SMS|WALLET)\s*:/i.test(t)) { ss.getSheetByName('Bandeja').appendRow([Utilities.getUuid().slice(0, 8), "'" + Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd HH:mm'), t]); return 'Compra recibida para confirmar en Balance.'; }
  const ahora = Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd HH:mm');
  ss.getSheetByName('Bandeja').appendRow([Utilities.getUuid().slice(0, 8), "'" + ahora, t]);
  return 'Listo, anotado: ' + t + '.';
}

function borrarBandeja(ss, ids) {
  const h = ss.getSheetByName('Bandeja');
  const datos = h.getDataRange().getValues();
  for (let i = datos.length - 1; i >= 1; i--) {
    if (ids.indexOf(String(datos[i][0])) >= 0) h.deleteRow(i + 1);
  }
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function texto(s) { return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT); }

/* ---------- copias de seguridad ---------- */

/** Ejecútala una vez: programa la copia de cada domingo y hace la primera. */
function instalarRespaldos() {
  const ya = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'respaldoSemanal'; });
  if (!ya) ScriptApp.newTrigger('respaldoSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  respaldoSemanal();
}

/** Cada domingo: guarda una copia cifrada de cada usuario y deja solo las últimas COPIAS. */
function respaldoSemanal() {
  usuarios().forEach(function (u) {
    try { respaldarUsuario(SpreadsheetApp.openById(u.hojaId)); } catch (e) { Logger.log('Copia de ' + u.usuario + ': ' + e); }
  });
}

function hojaRespaldos(ss) {
  let h = ss.getSheetByName('Respaldos');
  if (!h) { h = ss.insertSheet('Respaldos'); h.appendRow(['fecha', 'partes', 'datos']); h.setFrozenRows(1); }
  return h;
}

function respaldarUsuario(ss) {
  const trozos = ss.getSheetByName('Datos').getDataRange().getValues().slice(1)
    .filter(function (f) { return String(f[0]).indexOf('datos') === 0; }).map(function (f) { return String(f[1]); });
  if (!trozos.length) return;
  const h = hojaRespaldos(ss);
  const filas = h.getDataRange().getValues().slice(1);
  const ultima = filas.length ? filas[filas.length - 1] : null;
  if (ultima && ultima.slice(2, 2 + Number(ultima[1])).map(String).join('') === trozos.join('')) return; // sin cambios desde la última copia
  const fecha = Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd HH:mm');
  h.appendRow(["'" + fecha, trozos.length].concat(trozos));
  const sobran = h.getLastRow() - 1 - COPIAS;
  if (sobran > 0) h.deleteRows(2, sobran); // se van las más viejas
}

function listaRespaldos(ss) {
  const h = ss.getSheetByName('Respaldos');
  if (!h) return [];
  return h.getDataRange().getValues().slice(1).filter(function (f) { return f[0]; })
    .map(function (f) { return { id: String(f[0]), fecha: String(f[0]) }; }).reverse();
}

function traerRespaldo(ss, id) {
  const h = ss.getSheetByName('Respaldos');
  const f = h ? h.getDataRange().getValues().slice(1).filter(function (r) { return String(r[0]) === String(id); })[0] : null;
  if (!f) return { ok: false, error: 'No encontré esa copia' };
  return { ok: true, datos: JSON.parse(f.slice(2, 2 + Number(f[1])).map(String).join('')) };
}
