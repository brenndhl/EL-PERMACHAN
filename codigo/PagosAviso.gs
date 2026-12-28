/****************************************************************
 * AVISOS DE PAGOS A PROVEEDORES (para no pagar un importe equivocado)
 *  - Más de $10,000: la app pide confirmar el importe antes de guardar, y el correo a la
 *    administradora lo dice bien claro.
 *  - Si la cajera corrige o borra un pago, el aviso llega como RESPUESTA al mismo correo con el que
 *    se pidió (columna «Correo solicitud»: ID del mensaje de Gmail), no como un correo suelto.
 *  - Si se borra un pago y se vuelve a pedir, el correo nuevo avisa de que puede ser el mismo.
 ****************************************************************/

const IMPORTE_REVISAR_ = 10000;
const DIAS_PAGO_BORRADO_ = 3;

function pesos_(n) { return '$' + num_(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function importeAlto_(n) { return num_(n) > IMPORTE_REVISAR_; }

/** Respuesta para la pantalla cuando falta confirmar un importe alto; null si no hace falta. */
function pedirConfirmarImporte_(imp, confirmado) {
  if (!importeAlto_(imp) || confirmado) return null;
  return { ok: false, confirmar: true, importe: num_(imp),
    error: 'Son más de ' + pesos_(IMPORTE_REVISAR_).replace('.00', '') + ' pesos: ' + pesos_(imp) + '. ¿Está bien? Compáralo con el ticket y fíjate en el punto de los centavos.' };
}

function avisoAltoHtml_(imp) {
  return importeAlto_(imp) ? '<p style="background:#fde8e7;color:#b3261e;padding:12px;border-radius:8px;font-size:16px"><b>⚠️ Son más de ' + pesos_(IMPORTE_REVISAR_).replace('.00', '') +
    ' pesos: ' + pesos_(imp) + '.</b><br>Rectifica bien el dato antes de pagar.</p>' : '';
}

/** Último pago a ese proveedor que se borró hace poco (Papelera), o null. */
function pagoBorradoReciente_(prov) {
  const sh = hojaPapelera_(), n = sh.getLastRow();
  if (n < 2) return null;
  const desde = Math.max(2, n - 40), v = sh.getRange(desde, 1, n - desde + 1, COL_PAPELERA.length).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    const r = objeto_(COL_PAPELERA, v[i]);
    if (r['Qué'] !== 'Pago a proveedor' || !haceDias_(r['Borrado el'], DIAS_PAGO_BORRADO_) || String(r['Motivo']).indexOf('[restaurado]') >= 0) continue;
    let d = {};
    try { d = JSON.parse(String(r['Datos'] || '{}')); } catch (e) { continue; }
    if (claveNombre_(d['Proveedor']) === claveNombre_(prov)) return { id: String(r['ID']), importe: num_(d['Importe']), pagado: d['Estado'] === 'Pagado', cuando: fmtFecha_(r['Borrado el'], true) };
  }
  return null;
}

/** Correo de «Nuevo pago a proveedor». Devuelve el ID del mensaje (para responder ahí si cambia) o ''. */
function avisarPagoNuevo_(id, quien, prov, imp, lim, concepto) {
  const nombre = provConTipo_(prov);
  let borrado = null;
  try { borrado = pagoBorradoReciente_(prov); } catch (e) { Logger.log(e); }
  const html = avisoAltoHtml_(imp) +
    (borrado ? '<p style="background:#fff4d6;padding:12px;border-radius:8px"><b>👀 Puede ser el mismo pago pedido otra vez.</b><br>El ' + esc_(borrado.cuando) + ' se eliminó el pago ' + esc_(borrado.id) + ' de ' + esc_(nombre) +
      ' por ' + pesos_(borrado.importe) + (borrado.pagado ? ', que ya estaba marcado como pagado' : '') + '. Comprueba que no lo hayas pagado ya.</p>' : '') +
    '<p><b>' + esc_(nombre) + '</b> · ' + pesos_(imp) + (lim ? ' · antes del ' + fmtFecha_(lim) : '') + ' · ' + esc_(id) + '</p><p>' + esc_(concepto || '') + '</p><p>Ábrelo en la app, en Administración → Proveedores.</p>';
  return enviarConId_((importeAlto_(imp) ? '⚠️ MÁS DE $10,000 · ' : '') + 'Nuevo pago a proveedor pedido por ' + quien + ': ' + nombre + ' — ' + pesos_(imp), html);
}

/** Manda un correo a la administradora y devuelve el ID del mensaje ('' si no se pudo saber). */
function enviarConId_(asunto, html) {
  try { return GmailApp.createDraft(CORREO_CONTACTO_APPS_, asunto, textoDeHtml_(html), { htmlBody: html, name: String(cfg_().NOMBRE_NEGOCIO) }).send().getId(); }
  catch (e) { Logger.log(e); enviarCorreo_(CORREO_CONTACTO_APPS_, asunto, html); return ''; }
}
function textoDeHtml_(html) { return String(html).replace(/<br>|<\/p>/g, '\n').replace(/<[^>]+>/g, ''); }

/** Mensaje con el que se pidió el pago d (fila de la hoja), o null. */
function mensajeSolicitud_(d) {
  const id = String(d['Correo solicitud'] || '');
  if (id) { try { const m = GmailApp.getMessageById(id); if (m) return m; } catch (e) { Logger.log(e); } }
  // Pagos pedidos antes de guardar el ID: se busca por el asunto que llevaban.
  const h = GmailApp.search('from:me newer_than:20d subject:"Nuevo pago a proveedor pedido por" subject:"' + String(d['Proveedor']).replace(/"/g, '') + '" subject:"' + num_(d['Importe']).toFixed(2) + '"', 0, 1);
  return h.length ? h[0].getMessages()[0] : null;
}

/** La cajera corrigió o borró un pago: se responde al correo con el que se pidió.
 *  d = la fila como estaba antes; que = 'eliminado' o 'corregido'; info = {quien, motivo, cambios:[texto], proveedor, importe}. */
function avisarPagoCambiado_(d, que, info) {
  const pagado = d['Estado'] === 'Pagado', borrado = que === 'eliminado';
  let m = null;
  try { m = mensajeSolicitud_(d); } catch (e) { Logger.log(e); }
  // Un pago que la cajera apuntó ya pagado nunca se te pidió: si solo lo corrige, no hay nada que avisar.
  if (!m && pagado && !borrado) return false;
  const antes = num_(d['Importe']), ahora = borrado ? antes : num_(info.importe);
  const titulo = borrado ? '❌ ESTE PAGO FUE ELIMINADO: no lo pagues' :
    ahora !== antes ? '✏️ ESTE PAGO CAMBIÓ: ahora son ' + pesos_(ahora) + ' (antes ' + pesos_(antes) + ')' : '✏️ ESTE PAGO SE CORRIGIÓ';
  const html = '<p style="font-size:18px"><b>' + titulo + '</b></p>' +
    '<p><b>' + esc_(provConTipo_(borrado ? d['Proveedor'] : info.proveedor)) + '</b> · ' + pesos_(ahora) + ' · ' + esc_(d['ID']) + '</p>' +
    (pagado ? '<p style="background:#fde8e7;color:#b3261e;padding:12px;border-radius:8px"><b>⚠️ Ojo: ya estaba marcado como pagado' + (borrado || ahora !== antes ? ' por ' + pesos_(antes) : '') + '.</b> Si ya hiciste la transferencia, revísalo con el proveedor.</p>' : '') +
    (borrado ? '' : avisoAltoHtml_(ahora)) +
    '<p>Lo ' + (borrado ? 'eliminó' : 'corrigió') + ' ' + esc_(info.quien) + '.' + (info.motivo ? ' Motivo: ' + esc_(info.motivo) : '') + '</p>' +
    (info.cambios && info.cambios.length ? '<ul>' + info.cambios.map(c => '<li>' + esc_(c) + '</li>').join('') + '</ul>' : '') +
    (borrado ? '<p>Si fue un error, puedes restaurarlo en Administración → 🗑 Papelera.</p>' : '');
  if (m) {
    try { m.reply(textoDeHtml_(html), { htmlBody: html, name: String(cfg_().NOMBRE_NEGOCIO) }); return true; } catch (e) { Logger.log(e); }
  }
  return enviarCorreo_(CORREO_CONTACTO_APPS_, (borrado ? 'Pago eliminado: ' : 'Pago corregido: ') + provConTipo_(d['Proveedor']) + ' — ' + pesos_(ahora), html);
}

/** Tipo de los proveedores que ya conocemos, por si en la lista no lo tienen puesto. */
const TIPO_CONOCIDO_ = [[/HOGARYCOMERCIO/, 'Mercancía'], [/JESUS.*VAZQUEZ/, 'Gas'], [/POLLONOVA/, 'Pollo'], [/BAHIAKINO/, 'Marisco']];

/** «J. Jesús Vázquez (gas)»: el nombre y, entre paréntesis, qué vende. lista = proveedoresBase_() si ya se tiene. */
function provConTipo_(nombre, lista) {
  nombre = String(nombre || '');
  let tipo = '';
  try { const p = provPorNombre_(lista || proveedoresBase_(), nombre); if (p && p.tipo && p.tipo !== 'Otro') tipo = p.tipo; } catch (e) { Logger.log(e); }
  if (!tipo) { const k = claveNombre_(nombre), c = TIPO_CONOCIDO_.filter(x => x[0].test(k))[0]; if (c) tipo = c[1]; }
  return tipo && claveNombre_(nombre) !== claveNombre_(tipo) ? nombre + ' (' + tipo.toLowerCase() + ')' : nombre;
}
