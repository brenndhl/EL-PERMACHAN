/****************************************************************
 * FACTURAS EN PAPEL DE PROVEEDORES (foto del código QR)
 *  La cajera sube la foto en Caja → Pagos. El teléfono lee el QR (Caja.html) y aquí se comprueba con el servicio
 *  público del SAT si la factura existe y está vigente, se apunta en «Facturas proveedores» con el estado «En papel»
 *  y se manda por correo, con la foto, a la dueña y a la contadora (Brenndh, 23/12/2026). La contadora contesta a su
 *  correo con el XML y la revisión de cada hora lo une a la factura (revisarFacturasProveedores).
 *  El QR trae folio fiscal, RFC de los dos y total: NO trae el XML ni el IVA, y el SAT solo da el XML entrando con la
 *  contraseña del restaurante. Por eso queda como «falta el XML». Cuando el XML llega por correo, la fila en papel se
 *  da por resuelta sola (cerrarPapel_).
 ****************************************************************/

const EST_PAPEL_ = 'En papel';
const ASUNTO_PAPEL_ = 'Factura en papel';   // así empiezan los correos; por él se reconoce la respuesta de la contadora
const URL_SAT_QR_ = 'https://verificacfdi.facturaelectronica.sat.gob.mx/default.aspx';
const URL_SAT_WS_ = 'https://consultaqr.facturaelectronica.sat.gob.mx/ConsultaCFDIService.svc';

/** Datos del QR de una factura: {uuid, emisor, receptor, total, fe, totalTxt} o null si no es de una factura del SAT. */
function leerQrFactura_(texto) {
  const t = String(texto || '').trim().slice(0, 1000);
  if (!/^https:\/\/verificacfdi\.facturaelectronica\.sat\.gob\.mx\//i.test(t) && !/^\?/.test(t)) return null;
  const o = {};
  t.slice(t.indexOf('?') + 1).split('&').forEach(p => {
    const i = p.indexOf('=');
    if (i < 1) return;
    let v = p.slice(i + 1);
    try { v = decodeURIComponent(v); } catch (e) { /* se queda como viene */ }
    o[p.slice(0, i).toLowerCase()] = v.trim();
  });
  const uuid = String(o.id || '').toUpperCase(), rfc = /^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$/;
  const re = String(o.re || '').toUpperCase(), rr = String(o.rr || '').toUpperCase(), tt = String(o.tt || '');
  if (!/^[0-9A-F]{8}-([0-9A-F]{4}-){3}[0-9A-F]{12}$/.test(uuid) || !rfc.test(re) || !rfc.test(rr) || !/^\d{1,18}(\.\d{1,6})?$/.test(tt)) return null;
  return { uuid: uuid, emisor: re, receptor: rr, total: num_(Number(tt)), totalTxt: tt, fe: /^[A-Za-z0-9+\/=]{8}$/.test(o.fe || '') ? o.fe : '' };
}

/** Pregunta al SAT por la factura: 'Vigente', 'Cancelado', 'No Encontrado' o '' si el SAT no contesta. */
function estadoSat_(q) {
  const expr = '?re=' + esc_(q.emisor) + '&rr=' + esc_(q.receptor) + '&tt=' + q.totalTxt + '&id=' + q.uuid + (q.fe ? '&fe=' + q.fe : '');
  const xml = '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/" xmlns:tem="http://tempuri.org/"><soapenv:Header/><soapenv:Body>' +
    '<tem:Consulta><tem:expresionImpresa><![CDATA[' + expr + ']]></tem:expresionImpresa></tem:Consulta></soapenv:Body></soapenv:Envelope>';
  try {
    const r = UrlFetchApp.fetch(URL_SAT_WS_, { method: 'post', contentType: 'text/xml;charset=utf-8', headers: { SOAPAction: 'http://tempuri.org/IConsultaCFDIService/Consulta' }, payload: xml, muteHttpExceptions: true });
    const m = /<(?:\w+:)?Estado>([^<]*)</.exec(r.getContentText());
    if (r.getResponseCode() === 200 && m) return m[1].trim();
    Logger.log('SAT ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  } catch (e) { Logger.log('SAT: ' + e); }
  return '';
}

/** La cajera sube una factura en papel. f = {qr, proveedor, foto:{base64,tipo}, cajera} */
function cajaFacturaPapel(k, f) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  f = f || {};
  const quien = quienCaja_(k, f.cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  const q = leerQrFactura_(f.qr);
  if (!q) return { ok: false, error: 'Ese QR no es de una factura del SAT. Si el papel no trae «Folio fiscal», es una nota: pide la factura al proveedor.' };
  if (q.emisor === rfcNegocio_()) return { ok: false, error: 'Esa factura la hicimos nosotros a un cliente: no es de un proveedor.' };
  if (q.receptor !== rfcNegocio_()) return { ok: false, error: 'Esa factura no está a nombre del restaurante (trae el RFC ' + q.receptor + '). Pide al proveedor que la haga con nuestros datos.' };
  if (!f.foto || !f.foto.base64) return { ok: false, error: 'Falta la foto.' };
  const sat = estadoSat_(q);
  if (sat === 'Cancelado') return { ok: false, error: 'El SAT dice que esa factura está CANCELADA: no sirve. Pide otra al proveedor.' };
  const lista = proveedoresBase_(), conocido = lista.filter(p => p.rfc === q.emisor)[0], elegido = String(f.proveedor || '').trim().slice(0, 100);
  if (!conocido && !elegido) return { ok: false, faltaProveedor: true, error: 'Elige de qué proveedor es: es la primera factura que vemos con el RFC ' + q.emisor + '.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let id, prov, foto;
  try {
    const sh = hojaFactProv_();
    const ya = leerTabla_(sh).filter(r => String(r['UUID'] || '').toUpperCase() === q.uuid && String(r['Estado']) !== 'Descartada')[0];
    if (ya) return { ok: false, error: 'Esa factura ya estaba apuntada (' + ya['ID'] + (ya['Estado'] === EST_PAPEL_ ? ', en papel' : ', y ya tenemos su XML') + ').' };
    id = sigId_('SIG_FACTPROV', 'FP-');
    prov = conocido ? conocido.nombre : nombreProveedor_(elegido);
    foto = guardarArchivo_(f.foto, 'factura_papel_' + id);
    agregarFila_(sh, COL_FACT_PROV, { 'ID': id, 'Recibida el': new Date(), 'Proveedor': prov, 'RFC emisor': q.emisor, 'Nombre emisor': '', 'UUID': q.uuid, 'Folio': '', 'Fecha factura': '',
      'Total': q.total, 'Estado': EST_PAPEL_, 'Errores': 'Factura en papel: falta el XML.' + (sat ? ' SAT: ' + sat + '.' : ' No se pudo comprobar con el SAT.'), 'Correo remitente': '', 'Mensaje ID': '', 'Archivos': foto, 'Llegó a': 'papel' });
  } finally { lock.releaseLock(); }
  actividad_(quien, 'Factura en papel', id + ' · ' + prov + ' · $' + q.total.toFixed(2));
  // Primero a la contadora, para poder decirle a la dueña si le llegó.
  let correo = false, contadora = false;
  try { contadora = avisarContadoraPapel_([{ id: id, prov: prov, rfc: q.emisor, total: q.total, uuid: q.uuid, sat: sat, foto: Utilities.newBlob(Utilities.base64Decode(f.foto.base64), f.foto.tipo, 'factura_' + id + '.jpg') }]); }
  catch (e) { Logger.log('Correo factura en papel a la contadora: ' + e); }   // lo reintenta papelPendienteContadora_()
  try { correo = avisarFacturaPapel_(id, prov, q, sat, quien, f.foto, contadora); } catch (e) { Logger.log('Correo factura en papel: ' + e); }
  return { ok: true, id: id, proveedor: prov, total: q.total, sat: sat, correo: correo };
}

/** Correo a la dueña con lo que dice el QR, el estado en el SAT, el pago con el que cuadra y la foto. */
function avisarFacturaPapel_(id, prov, q, sat, quien, foto, contadora) {
  let pago = null;
  try {
    const res = facturasProvResumen_();
    Object.keys(res).forEach(x => (res[x].hist || []).forEach(h => { if (h.id === id) pago = h.pago; }));
  } catch (e) { Logger.log(e); }
  const enlace = URL_SAT_QR_ + '?id=' + q.uuid + '&re=' + encodeURIComponent(q.emisor) + '&rr=' + encodeURIComponent(q.receptor) + '&tt=' + q.totalTxt + '&fe=' + encodeURIComponent(q.fe);
  const satTxt = sat === 'Vigente' ? '✅ Existe y está vigente' : sat === 'No Encontrado' ? '⚠️ El SAT no la encuentra (si es muy reciente, puede tardar hasta 3 días)' : sat ? '⚠️ ' + sat : '⚠️ No se pudo comprobar: ábrela con el enlace de abajo';
  const filas = [['Proveedor', esc_(prov)], ['RFC del proveedor', esc_(q.emisor)], ['Total', '<b>$' + q.total.toFixed(2) + '</b>'], ['Folio fiscal', q.uuid], ['En el SAT', satTxt],
    ['Pago', pago ? '✔ cuadra con ' + esc_(pago.id) : 'No cuadra con ningún pago apuntado'], ['La subió', esc_(quien)]];
  return enviarCorreo_(String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_), ASUNTO_PAPEL_ + ' de ' + prov + ' — $' + q.total.toFixed(2) + (sat === 'Vigente' ? '' : ' — revisar'),
    '<div style="font-family:Arial,sans-serif;font-size:15px"><p><b>' + (contadora ? '✅ Enviada también a Jovita' : '⏳ A Jovita todavía no le ha llegado: la app lo vuelve a intentar sola en una hora') + '</b></p><table cellpadding="6" style="border-collapse:collapse">' + filas.map(r => '<tr><td style="border-bottom:1px solid #e5dccb">' + r[0] + '</td><td style="border-bottom:1px solid #e5dccb">' + r[1] + '</td></tr>').join('') + '</table>' +
    '<p><a href="' + esc_(enlace) + '">Verla en el SAT</a></p><p><b>Falta el XML</b>, que es lo que sirve para restar el IVA. Se descarga en el portal del SAT, en «Consultar facturas recibidas», buscando ese folio fiscal. ' +
    'Se lo hemos pedido a Jovita: cuando conteste a su correo con el XML, la app lo une sola.</p></div>',
    [Utilities.newBlob(Utilities.base64Decode(foto.base64), foto.tipo, 'factura_' + id + '.jpg')]);
}

/** Correo a la contadora con una o varias facturas en papel: qué son y qué tiene que hacer. l = [{id, prov, rfc, total, uuid, sat, foto}] */
function avisarContadoraPapel_(l) {
  const para = correoContadora_();
  if (!para || !l.length) return false;
  const m = x => '$' + num_(x).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','), varias = l.length > 1;
  const provs = l.map(x => x.prov).filter((x, i, a) => a.indexOf(x) === i).join(', ');
  const td = 'style="border-bottom:1px solid #e5dccb"';
  const html = '<div style="font-family:Arial,sans-serif;font-size:16px;line-height:1.5"><p>Hola, Jovita:</p>' +
    '<p>' + (varias ? esc_(provs) + (provs.indexOf(', ') < 0 ? ' nos dio' : ' nos dieron') + ' estas ' + l.length + ' facturas solo en papel. Te mandamos las fotos.' : esc_(provs) + ' nos dio esta factura solo en papel. Te mandamos la foto.') + '</p>' +
    l.map(x => '<table cellpadding="6" style="border-collapse:collapse;margin:0 0 18px">' +
      [['Proveedor', esc_(x.prov)], ['RFC del proveedor', esc_(x.rfc)], ['Total', '<b>' + m(x.total) + '</b>'], ['Folio fiscal', '<b>' + esc_(x.uuid) + '</b>'],
        ['En el SAT', x.sat === 'Vigente' ? 'Vigente' : x.sat === 'No Encontrado' ? 'Todavía no aparece; puede tardar hasta 3 días' : 'Sin comprobar']]
        .map(r => '<tr><td ' + td + '>' + r[0] + '</td><td ' + td + '>' + r[1] + '</td></tr>').join('') + '</table>').join('') +
    '<p><b>Qué necesitamos de ti:</b></p><ol><li>Entra al portal del SAT con los datos del restaurante, en «Consultar facturas recibidas».</li>' +
    '<li>Busca ' + (varias ? 'cada folio fiscal' : 'el folio fiscal') + ' y descarga el <b>XML</b>.</li>' +
    '<li><b>Contesta a este correo</b> con ' + (varias ? 'los XML adjuntos' : 'el XML adjunto') + '.</li></ol>' +
    '<p>Así ' + (varias ? 'quedan guardadas' : 'queda guardada') + ' para la declaración del mes. Muchas gracias.<br>' + esc_(cfg_().NOMBRE_NEGOCIO) + '</p></div>';
  const ok = enviarCorreo_(para, ASUNTO_PAPEL_ + (varias ? ': ' + l.length + ' de ' + provs : ' de ' + provs + ' — ' + m(l[0].total)) + ' — falta el XML', html, l.map(x => x.foto).filter(Boolean));
  if (ok) {
    const sh = hojaFactProv_(), col = COL_FACT_PROV.indexOf('Enviada a contadora') + 1, ids = l.map(x => x.id);
    leerTabla_(sh).forEach((r, i) => { if (ids.indexOf(String(r['ID'])) >= 0) sh.getRange(i + 2, col).setValue(new Date()).setNumberFormat('dd/mm/yyyy hh:mm'); });
  }
  return ok;
}

/** Facturas en papel que la contadora aún no ha recibido (las de antes de este cambio, o si falló el correo): todas en
 *  un correo. Se dejan pasar 10 minutos para no cruzarse con la que se está subiendo. Cada hora. */
function papelPendienteContadora_() {
  const l = leerTabla_(hojaFactProv_()).filter(r => r['ID'] && r['UUID'] && r['Estado'] === EST_PAPEL_ && !r['Enviada a contadora'] &&
    r['Recibida el'] instanceof Date && Date.now() - r['Recibida el'].getTime() > 600000)
    .map(r => ({ id: String(r['ID']), prov: r['Proveedor'], rfc: r['RFC emisor'], total: r['Total'], uuid: r['UUID'],
      sat: (/SAT: ([^.]+)\./.exec(String(r['Errores'] || '')) || [])[1] || '', foto: blobDeUrl_(r['Archivos'], 'factura_' + r['ID']) }));
  return l.length ? avisarContadoraPapel_(l) : false;
}

/** Llegó el XML de una factura que estaba en papel: la fila en papel queda resuelta. */
function cerrarPapel_(sh, uuid, idNuevo) {
  const cE = COL_FACT_PROV.indexOf('Estado') + 1, cR = COL_FACT_PROV.indexOf('Errores') + 1;
  leerTabla_(sh).forEach((r, i) => {
    if (r['Estado'] !== EST_PAPEL_ || String(r['UUID'] || '').toUpperCase() !== String(uuid || '').toUpperCase()) return;
    sh.getRange(i + 2, cE).setValue('Descartada');
    sh.getRange(i + 2, cR).setValue('Factura en papel → Resuelto: llegó el XML (' + idNuevo + ').');
  });
}
