/**
 * SIXCO · Operación YPF — Receptor de solicitudes de alta
 * Cada envío de la landing agrega una fila en "Solicitudes" y una fila por unidad en "Unidades".
 */
const FIJAS = [
  ['fecha', 'Fecha'],
  ['razonSocial', 'Razón social'],
  ['cuit', 'CUIT'],
  ['pais', 'País'],
  ['direccion', 'Dirección'],
  ['provincia', 'Provincia'],
  ['localidad', 'Localidad'],
  ['codigoPostal', 'Código postal'],
  ['telefono', 'Teléfono'],
  ['referente', 'Nombre del referente'],
  ['emailReferente', 'Email referente'],
  ['cantTractores', 'Cant. tractores'],
  ['cantEnganches', 'Cant. enganches'],
  ['detalleTractores', 'Tractores'],
  ['detalleEnganches', 'Enganches'],
  ['faltantes', 'Documentación que falta'],
];
const UNIDADES = ['Fecha', 'Razón social', 'CUIT', 'Unidad', 'Tipo', 'Dominio', 'Potencia (HP)', 'Capacidad de carga', 'Año', '0 km'];

function hoja_(ss, nombre, encabezados) {
  const sh = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  if (!sh.getLastColumn()) {
    sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fecha = new Date();
    const tr = d.tractores || [], en = d.enganches || [];

    // Solicitudes
    const sh = hoja_(ss, 'Solicitudes', FIJAS.map(x => x[1]));
    let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const docs = d.documentacion || {};
    const nuevas = Object.keys(docs).filter(k => head.indexOf(k) === -1);
    if (nuevas.length) {
      sh.getRange(1, head.length + 1, 1, nuevas.length).setValues([nuevas]).setFontWeight('bold');
      head = head.concat(nuevas);
    }
    const v = Object.assign({}, d, {
      fecha: fecha,
      cantTractores: tr.length,
      cantEnganches: en.length,
      detalleTractores: tr.map(t => [t.dominio, t.potencia && t.potencia + ' HP', t.anio, t.ceroKm === 'Sí' ? '0 km' : ''].filter(String).join(' · ')).join('\n'),
      detalleEnganches: en.map(t => [t.tipo, t.dominio, t.capacidad, t.anio].filter(String).join(' · ')).join('\n'),
    });
    const porTitulo = {};
    FIJAS.forEach(x => porTitulo[x[1]] = v[x[0]] !== undefined ? v[x[0]] : '');
    Object.keys(docs).forEach(k => porTitulo[k] = docs[k]);
    sh.appendRow(head.map(h => porTitulo[h] !== undefined ? porTitulo[h] : ''));

    // Unidades (una fila por unidad)
    const su = hoja_(ss, 'Unidades', UNIDADES);
    tr.forEach((t, i) => su.appendRow([fecha, d.razonSocial, d.cuit, 'Tractor ' + (i + 1), 'Tractor', t.dominio, t.potencia, '', t.anio, t.ceroKm]));
    en.forEach((t, i) => su.appendRow([fecha, d.razonSocial, d.cuit, 'Enganche ' + (i + 1), t.tipo, t.dominio, '', t.capacidad, t.anio, '']));

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
