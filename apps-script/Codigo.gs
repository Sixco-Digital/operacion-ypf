/**
 * SIXCO · Operación YPF — Receptor de solicitudes de alta
 * Cada envío de la landing agrega una fila en "Solicitudes", una fila por unidad en "Unidades"
 * y manda un email con los datos al área documental.
 * Las visitas a la landing (empresa + teléfono) se registran en la pestaña "Visitas".
 */
const AVISAR_A = 'documentacion@sixco.com.ar'; // Para sumar destinatarios: 'a@sixco.com.ar,b@sixco.com.ar'
const ASUNTO = 'YPF - Pedido de alta nuevo transporte';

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

const txtTractor_ = t => [t.dominio, t.potencia && t.potencia + ' HP', t.anio, t.ceroKm === 'Sí' ? '0 km' : ''].filter(String).join(' · ');
const txtEnganche_ = t => [t.tipo, t.dominio, t.capacidad, t.anio].filter(String).join(' · ');

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fecha = new Date();

    // Visitas a la landing (acceso con empresa + teléfono): solo se registran, sin email
    if (d.tipo === 'visita') {
      hoja_(ss, 'Visitas', ['Fecha', 'Empresa', 'Teléfono', 'Página']).appendRow([fecha, d.empresa, d.telefono, d.pagina]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
    }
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
      detalleTractores: tr.map(txtTractor_).join('\n'),
      detalleEnganches: en.map(txtEnganche_).join('\n'),
    });
    const porTitulo = {};
    FIJAS.forEach(x => porTitulo[x[1]] = v[x[0]] !== undefined ? v[x[0]] : '');
    Object.keys(docs).forEach(k => porTitulo[k] = docs[k]);
    sh.appendRow(head.map(h => porTitulo[h] !== undefined ? porTitulo[h] : ''));

    // Unidades (una fila por unidad)
    const su = hoja_(ss, 'Unidades', UNIDADES);
    tr.forEach((t, i) => su.appendRow([fecha, d.razonSocial, d.cuit, 'Tractor ' + (i + 1), 'Tractor', t.dominio, t.potencia, '', t.anio, t.ceroKm]));
    en.forEach((t, i) => su.appendRow([fecha, d.razonSocial, d.cuit, 'Enganche ' + (i + 1), t.tipo, t.dominio, '', t.capacidad, t.anio, '']));

    // Aviso por email al área documental (si falla, la solicitud igual queda guardada)
    try { avisar_(d, tr, en, fecha, ss.getUrl()); } catch (mailErr) { console.error(mailErr); }

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function esc_(t) {
  return String(t == null ? '' : t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

function avisar_(d, tr, en, fecha, urlPlanilla) {
  if (!AVISAR_A) return;
  const fila = (k, v) => '<tr><td style="padding:6px 10px;color:#5E6062;border-bottom:1px solid #DDE4E7">' + k + '</td><td style="padding:6px 10px;border-bottom:1px solid #DDE4E7">' + esc_(v === '' || v == null ? '—' : v) + '</td></tr>';
  const cuando = Utilities.formatDate(fecha, 'America/Argentina/Buenos_Aires', 'dd/MM/yyyy HH:mm');
  const unidades = tr.map((t, i) => 'Tractor ' + (i + 1) + ': ' + txtTractor_(t))
    .concat(en.map((t, i) => 'Enganche ' + (i + 1) + ': ' + txtEnganche_(t)));
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:14px;color:#231F20">' +
    '<p>Ingresó un nuevo pedido de alta para la <b>Operación YPF</b> desde la landing.</p>' +
    '<table style="border-collapse:collapse;min-width:360px">' +
    fila('Fecha', cuando) + fila('Razón social', d.razonSocial) + fila('CUIT', d.cuit) +
    fila('Referente', d.referente) + fila('Teléfono', d.telefono) + fila('Email', d.emailReferente) +
    fila('Dirección', d.direccion) + fila('Localidad', d.localidad) + fila('Provincia', d.provincia) +
    fila('Código postal', d.codigoPostal) + fila('País', d.pais) +
    fila('Tractores', tr.length) + fila('Enganches', en.length) +
    '</table>' +
    (unidades.length ? '<p style="margin-top:14px"><b>Unidades</b><br>' + unidades.map(esc_).join('<br>') + '</p>' : '<p style="margin-top:14px;color:#5E6062">No cargó unidades.</p>') +
    '<p style="margin-top:14px"><a href="' + urlPlanilla + '">Ver todas las solicitudes en la planilla</a></p>' +
    '<p style="color:#5E6062;font-size:12px">Si respondés este correo, le escribís directamente al referente.</p></div>';
  const texto = 'Nuevo pedido de alta YPF\n' + d.razonSocial + ' (CUIT ' + d.cuit + ')\nReferente: ' + d.referente + ' · ' + d.telefono + ' · ' + d.emailReferente +
    '\nUnidades: ' + tr.length + ' tractores, ' + en.length + ' enganches\n' + unidades.join('\n') + '\n\nPlanilla: ' + urlPlanilla;
  const opts = { htmlBody: html, name: 'Landing Operación YPF' };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.emailReferente || '')) opts.replyTo = d.emailReferente;
  MailApp.sendEmail(AVISAR_A, ASUNTO, texto, opts);
}

/** Ejecutar una vez desde el editor para autorizar el envío de emails (manda un email de prueba). */
function probarAviso() {
  avisar_({ razonSocial: 'PRUEBA - Aviso por email', cuit: '30-00000000-0', referente: 'Prueba', telefono: '-', emailReferente: '', direccion: '-', localidad: '-', provincia: '-', codigoPostal: '-', pais: 'Argentina' },
    [{ dominio: 'AA000AA', potencia: '420', anio: '2020', ceroKm: 'No' }], [], new Date(), SpreadsheetApp.getActiveSpreadsheet().getUrl());
}
