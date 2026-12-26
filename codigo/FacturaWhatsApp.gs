/****************************************************************
 *  FACTURAS POR WHATSAPP
 *  Al cliente que pidió la factura también por WhatsApp se le manda
 *  un mensaje con un enlace directo para descargarla (sin RFC ni código).
 *
 *  - Cada noche (20:00, hora de México) llega a la dueña un correo con
 *    las facturas subidas ese día cuyos clientes pidieron WhatsApp: en
 *    cada una, un botón que abre su chat con el mensaje y el enlace de
 *    descarga ya escritos (solo hay que tocar Enviar) y el PDF adjunto.
 *  - El enlace de descarga lleva una firma: solo abre esa factura.
 *  - El activador se crea solo (desde revisarFacturasProveedores, cada hora).
 ****************************************************************/

const HORA_RESUMEN_WA_ = 20;
const PR_WA_HASTA_ = 'WA_RESUMEN_HASTA';

/** Firma del enlace de descarga de una solicitud (24 caracteres hex). */
function firmaFacturaWa_(id) {
  const pr = PropertiesService.getScriptProperties();
  let clave = pr.getProperty('CLAVE_FACTURA_WA');
  if (!clave) { clave = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); pr.setProperty('CLAVE_FACTURA_WA', clave); }
  return Utilities.computeHmacSha256Signature(String(id), clave)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('').slice(0, 24);
}

/** Enlace directo para descargar la factura de esa solicitud. */
function enlaceDescargaWa_(id) {
  const u = urlWeb_();
  if (!u) return '';
  return u + (u.indexOf('?') < 0 ? '?' : '&') + 'v=fw&id=' + encodeURIComponent(id) + '&t=' + firmaFacturaWa_(id);
}

/** wa.me con el mensaje y, si hay factura, el enlace de descarga. */
function enlaceWhatsAppFactura_(s) {
  const tel = tel10_(s['WhatsApp']);
  if (!tel) return '';
  const link = enlaceDescargaWa_(s['ID']);
  const msg = 'Hola, aquí tiene su factura del ticket ' + s['Folio ticket'] + ' de ' + cfg_().NOMBRE_NEGOCIO + '.' +
    (link ? '\nDescárguela aquí (PDF y XML): ' + link : '') + '\nTambién se la mandamos a su correo. ¡Gracias por su preferencia!';
  return 'https://wa.me/52' + tel + '?text=' + encodeURIComponent(msg);
}

function firmaOk_(id, t) { return !!id && /^[a-f0-9]{24}$/.test(String(t || '')) && String(t) === firmaFacturaWa_(id); }

/** Datos de la página de descarga (sin sesión: vale la firma del enlace). */
function facturaWaDatos(id, t) {
  if (!firmaOk_(id, t)) return { ok: false, error: 'Este enlace no es válido. Pide tu factura en el restaurante.' };
  const f = facturasMap_()[String(id)];
  if (!f) return { ok: false, error: 'Tu factura todavía no está lista. Te avisaremos en cuanto la tengamos.' };
  return { ok: true, negocio: cfg_().NOMBRE_NEGOCIO, folio: String(f['Folio ticket'] || ''), serie: String(f['Serie-Folio'] || ''),
    pdf: !!f['PDF'], xml: !!f['XML'] };
}

/** Descarga del PDF o XML desde la página del enlace. */
function facturaWaDescargar(id, t, tipo) {
  if (!firmaOk_(id, t)) return { ok: false, error: 'Este enlace no es válido.' };
  const f = facturasMap_()[String(id)];
  if (!f) return { ok: false, error: 'Tu factura todavía no está lista.' };
  const b = blobDeUrl_(tipo === 'xml' ? f['XML'] : f['PDF'], 'Factura_' + (f['Serie-Folio'] || f['Folio ticket'] || id));
  if (!b) return { ok: false, error: 'No se pudo abrir el archivo. Escríbenos a ' + cfg_().RESPONDER_A + '.' };
  return { ok: true, tipo: b.getContentType(), nombre: b.getName(), base64: Utilities.base64Encode(b.getBytes()) };
}

/** Lo llama la revisión de cada hora: crea el activador diario si falta. */
function asegurarResumenWhatsApp_() {
  // Primera vez tras publicar: manda ya el resumen (las de las dos últimas semanas), sin esperar a las 20:00.
  if (!PropertiesService.getScriptProperties().getProperty(PR_WA_HASTA_)) resumenFacturasWhatsApp();
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'resumenFacturasWhatsApp')) return;
  ScriptApp.newTrigger('resumenFacturasWhatsApp').timeBased().everyDays(1).atHour(HORA_RESUMEN_WA_).nearMinute(0).inTimezone(TZ_MX_).create();
}

/** Correo diario a la dueña con las facturas subidas desde el último resumen que van por WhatsApp. */
function resumenFacturasWhatsApp() {
  const pr = PropertiesService.getScriptProperties();
  const ahora = new Date();
  // La primera vez se incluyen las de las dos últimas semanas.
  const desde = Number(pr.getProperty(PR_WA_HASTA_) || (ahora.getTime() - 14 * 86400000));
  const sols = {};
  leerTabla_(hoja_(HOJAS.SOLICITUDES)).forEach(s => { if (s['ID'] && tel10_(s['WhatsApp'])) sols[String(s['ID'])] = s; });
  const lista = leerTabla_(hojaFacturas_()).filter(f => {
    const sub = f['Subida'] instanceof Date ? f['Subida'].getTime() : 0;
    return sols[String(f['ID solicitud'])] && sub > desde && sub <= ahora.getTime();
  });
  if (!lista.length) { pr.setProperty(PR_WA_HASTA_, String(ahora.getTime())); return 'Sin facturas por WhatsApp'; }
  const adj = [], max = 20 * 1024 * 1024;
  let total = 0;
  const filas = lista.map(f => {
    const s = sols[String(f['ID solicitud'])];
    const nombre = 'Factura_' + (f['Serie-Folio'] || f['Folio ticket']) + '_' + String(f['Cliente'] || f['RFC']).replace(/[^A-Za-z0-9Ñ&]+/g, '_').slice(0, 30);
    const b = blobDeUrl_(f['PDF'], nombre);
    let pdf = 'sin PDF';
    if (b && total + b.getBytes().length < max) { total += b.getBytes().length; adj.push(b); pdf = '📎 ' + esc_(b.getName()); }
    return '<div style="border:1px solid #ddd;border-radius:12px;padding:14px;margin:12px 0">' +
      '<b style="font-size:18px">' + esc_(f['Cliente'] || s['Nombre o razón social'] || f['RFC']) + '</b><br>' +
      '<span style="color:#555">Ticket ' + esc_(f['Folio ticket']) + (f['Serie-Folio'] ? ' · factura ' + esc_(f['Serie-Folio']) : '') +
      ' · WhatsApp ' + esc_(tel10_(s['WhatsApp'])) + ' · ' + pdf + '</span><br>' +
      '<a href="' + esc_(enlaceWhatsAppFactura_(s)) + '" style="display:inline-block;margin-top:10px;background:#1e8a4c;color:#fff;' +
      'text-decoration:none;font-weight:bold;font-size:18px;padding:12px 22px;border-radius:10px">💬 Mandar por WhatsApp</a></div>';
  }).join('');
  const html = '<p>Facturas de hoy que el cliente pidió <b>también por WhatsApp</b> (' + lista.length + '):</p>' +
    '<p style="color:#555">Toca <b>Mandar por WhatsApp</b>: se abre su chat con el mensaje y el enlace para descargar la factura ya escritos. ' +
    'Solo toca Enviar. El PDF va adjunto por si prefieres mandarlo tú.</p>' + filas;
  const ok = enviarCorreo_(String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_), '💬 Facturas para mandar por WhatsApp: ' + lista.length, html, adj);
  if (ok) pr.setProperty(PR_WA_HASTA_, String(ahora.getTime()));
  return ok ? 'Enviado: ' + lista.length : 'No se pudo enviar';
}
