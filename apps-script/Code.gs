/**
 * Balance – conexión con Google Sheets.
 * 1) Pega este código en Extensiones → Apps Script.
 * 2) Ejecuta la función "configurar" una vez (te pide permisos).
 * 3) Implementa como aplicación web (Ejecutar como: yo · Acceso: cualquier usuario).
 * La clave se guarda en las propiedades del script, nunca en el código.
 */

const HOJAS = {
  movs: ['id', 'fecha', 'tipo', 'monto', 'eje', 'nota', 'imprevisto'],
  estado: ['clave', 'valor'],
  bandeja: ['id', 'fecha', 'texto', 'procesado']
};

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(function (n) {
    const nombre = nombreHoja(n);
    let h = ss.getSheetByName(nombre);
    if (!h) h = ss.insertSheet(nombre);
    if (h.getLastRow() === 0) h.appendRow(HOJAS[n]);
  });
  const sobra = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (sobra && ss.getSheets().length > 1) ss.deleteSheet(sobra);
  const props = PropertiesService.getScriptProperties();
  let clave = props.getProperty('CLAVE');
  if (!clave) {
    clave = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('CLAVE', clave);
  }
  Logger.log('TU CLAVE PARA BALANCE: ' + clave);
  return clave;
}

function nombreHoja(n) {
  return { movs: 'Movimientos', estado: 'Estado', bandeja: 'Bandeja' }[n];
}

function doGet(e) { return atender(e.parameter || {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = e.parameter || {}; }
  return atender(p);
}

function atender(p) {
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
  if (!clave || p.clave !== clave) return json({ ok: false, error: 'Clave incorrecta' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.accion === 'leer') return json(Object.assign({ ok: true }, leerTodo()));
    if (p.accion === 'guardar') { guardarTodo(typeof p.datos === 'string' ? JSON.parse(p.datos) : p.datos); return json({ ok: true }); }
    if (p.accion === 'anotar') return texto(anotarEnBandeja(p.texto));
    if (p.accion === 'bandejaOk') { marcarBandeja(p.ids || []); return json({ ok: true }); }
    return json({ ok: false, error: 'Acción desconocida' });
  } finally {
    lock.releaseLock();
  }
}

function hoja(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombreHoja(n)); }

function leerTodo() {
  const est = {};
  hoja('estado').getDataRange().getValues().slice(1).forEach(function (f) {
    if (f[0]) { try { est[f[0]] = JSON.parse(f[1]); } catch (err) {} }
  });
  const movs = hoja('movs').getDataRange().getValues().slice(1).filter(function (f) { return f[0]; }).map(function (f) {
    return {
      id: String(f[0]),
      fecha: f[1] instanceof Date ? Utilities.formatDate(f[1], 'America/Bogota', 'yyyy-MM-dd') : String(f[1]),
      tipo: String(f[2]), monto: Number(f[3]), eje: f[4] ? String(f[4]) : null,
      nota: String(f[5] || ''), imprevisto: f[6] === true || f[6] === 'TRUE' || f[6] === 'si'
    };
  });
  const bandeja = hoja('bandeja').getDataRange().getValues().slice(1).filter(function (f) { return f[0] && !f[3]; }).map(function (f) {
    return { id: String(f[0]), fecha: f[1] instanceof Date ? Utilities.formatDate(f[1], 'America/Bogota', 'yyyy-MM-dd') : String(f[1]), texto: String(f[2]) };
  });
  return { estado: est, movs: movs, bandeja: bandeja, vacio: movs.length === 0 && !est.config };
}

function guardarTodo(d) {
  const he = hoja('estado');
  he.clearContents();
  he.appendRow(HOJAS.estado);
  ['config', 'ajustes', 'pactos', 'metas'].forEach(function (k) {
    he.appendRow([k, JSON.stringify(d[k] || (k === 'config' ? {} : []))]);
  });
  const hm = hoja('movs');
  hm.clearContents();
  const filas = [HOJAS.movs].concat((d.movs || []).map(function (m) {
    return [m.id, m.fecha, m.tipo, m.monto, m.eje || '', m.nota || '', m.imprevisto ? 'si' : 'no'];
  }));
  hm.getRange(1, 1, filas.length, HOJAS.movs.length).setValues(filas);
  hm.getRange(2, 2, Math.max(1, filas.length - 1), 1).setNumberFormat('@');
}

function anotarEnBandeja(t) {
  t = String(t || '').trim();
  if (!t) return 'No escuché nada para anotar.';
  const hoy = Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd');
  hoja('bandeja').appendRow([Utilities.getUuid().slice(0, 8), hoy, t, '']);
  return 'Listo, anotado: ' + t + '. Lo verás en Balance.';
}

function marcarBandeja(ids) {
  const h = hoja('bandeja');
  const datos = h.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (ids.indexOf(String(datos[i][0])) >= 0) h.getRange(i + 1, 4).setValue('si');
  }
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function texto(s) { return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT); }
