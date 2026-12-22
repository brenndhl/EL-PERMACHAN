/****************************************************************
 * PAGOS A PROVEEDORES VALIDADOS CON SANTANDER
 * Cuando llega el aviso «Confirmación de transferencia» (de la cuenta ·6146 a un proveedor),
 * el pago que apuntó la cajera queda Pagado y validado con el banco:
 *   1. Busca un pago con el mismo importe, sin validar, de los últimos días (primero los pendientes).
 *   2. Si no hay ninguno, lo apunta como «Pagado» de «Banco» (el dinero ya salió); cuando la cajera
 *      lo apunte después con el mismo importe, se completa esa fila en vez de repetirlo.
 * Corre con confirmarTransferenciasSantander (cada 5 min).
 ****************************************************************/

const DIAS_PAGO_BANCO_ = 4;   // la cajera puede apuntarlo unos días antes o después

/** Los avisos nuevos de Santander (desde dic 2026) traen el HTML también en la parte de «texto», así que
 *  getPlainBody() devuelve etiquetas: «Importe:</p></td><td><p>$$2,300.26». Se quitan antes de leer los datos
 *  (sin esto no se validaba ningún pago: el importe salía 0). */
function textoPlano_(s) {
  return String(s || '')
    .replace(/<!--[\s\S]*?-->/g, ' ').replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>|<\/(p|tr|div|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&zwnj;/gi, '').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, (x, n) => String.fromCharCode(Number(n)))
    .replace(/\u00a0/g, ' ').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
}

/** «Confirmación de transferencia … Importe: $$3,062.00 MXP MXN  Fecha: 10/12/2026  Hora: 16:12 hrs  Referencia: 9484601 …
 *   a la cuenta terminación 1517 en BBVA MEXICO» */
function datosPagoSantander_(texto, fechaCorreo) {
  const t = textoPlano_(texto).replace(/\*/g, '');
  const im = /importe:?\s*\$*\s*([\d.,]+)/i.exec(t);
  const fm = /fecha:?\s*(\d{2})[\/-](\d{2})[\/-](\d{4})/i.exec(t);
  const hm = /hora:?\s*(\d{1,2}):(\d{2})/i.exec(t);
  const ref = /referencia:?\s*([A-Za-z0-9]{3,40})/i.exec(t);
  const cta = /a\s+la\s+cuenta\s+terminaci[oó]n\s+(\d{3,6})(?:\s+en\s+([^.\n]{2,40}))?/i.exec(t);
  const destino = cta ? cta[1] : '', banco = cta && cta[2] ? cta[2].trim() : '';
  const fecha = fm ? fm[3] + '-' + fm[2] + '-' + fm[1] : Utilities.formatDate(fechaCorreo, TZ_MX_, 'yyyy-MM-dd');
  const hora = hm ? ('0' + hm[1]).slice(-2) + ':' + hm[2] : '12:00';
  const cuando = Utilities.parseDate(fecha + ' ' + hora, TZ_MX_, 'yyyy-MM-dd HH:mm');
  return { importe: im ? num_(im[1].replace(/,/g, '')) : 0, fecha: fecha, hora: hora, cuando: cuando, referencia: ref ? ref[1] : '', destino: destino, banco: banco };
}

/** Fila de un pago puesto por el banco que la cajera todavía no ha apuntado (mismo importe, últimos días). */
function pagoBancoSinDueno_(importe) {
  const v = leerTabla_(hojaPagoProv_()), hoy = Date.now();
  for (let i = v.length - 1; i >= 0; i--) {
    const r = v[i];
    if (r['ID'] && String(r['Solicitado por']) === 'Banco' && Math.abs(num_(r['Importe']) - importe) < 0.005 &&
        r['Fecha pago'] instanceof Date && hoy - r['Fecha pago'].getTime() <= DIAS_PAGO_BANCO_ * 86400000) return { fila: i + 2, id: String(r['ID']) };
  }
  return null;
}

/** Nombre del proveedor al que ya se le pagó antes a esa cuenta (para los pagos que pone el banco). */
function proveedorPorCuenta_(filas, cuenta) {
  if (!cuenta) return '';
  for (let i = filas.length - 1; i >= 0; i--)
    if (String(filas[i]['Cuenta destino']) === String(cuenta) && String(filas[i]['Solicitado por']) !== 'Banco') return String(filas[i]['Proveedor']);
  return '';
}

/** Lee los avisos «Confirmación de transferencia» y valida los pagos. Devuelve cuántos tocó. */
function validarPagosSantander_(remitentes, diag) {
  const log = x => { if (diag) diag.push(x); };
  const hilos = GmailApp.search('{from:santander "' + SANTANDER_DE_ + '"} subject:("Confirmación de transferencia") newer_than:10d', 0, 40);
  if (!hilos.length) return 0;
  // Sin bloquear la app: solo los avisos nuevos (no leídos en otra pasada) y de confianza. Con diag se releen todos.
  const vistos = diag ? [] : msgsVistos_(VISTOS_PAGOS_);
  const nuevos = [];
  GmailApp.getMessagesForThreads(hilos).forEach(ms => ms.forEach(m => {
    if (vistos.indexOf(m.getId()) >= 0) return;
    if (!correoSantanderValido_(m, remitentes)) { log(m.getDate() + ' · ' + m.getFrom() + ' → no es de Santander ni de confianza'); return; }
    nuevos.push(m);
  }));
  if (!nuevos.length) return 0;   // lo normal: nada nuevo
  const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) return 0;
  let sh = null, n = 0;
  try {
    sh = hojaPagoProv_();
    nuevos.forEach(m => { if (tratar(m)) n++; vistos.push(m.getId()); });   // si falla, no se marca: se reintenta
  } finally {
    if (!diag) guardarMsgsVistos_(VISTOS_PAGOS_, vistos);
    lock.releaseLock();
  }
  return n;

  function tratar(m) {
    // Primero el texto; si de ahí no sale el importe, el HTML (Santander cambia el formato de sus avisos).
    let d = datosPagoSantander_(m.getPlainBody(), m.getDate());
    if (!(d.importe > 0)) d = datosPagoSantander_(m.getBody(), m.getDate());
    log(m.getDate() + ' · importe ' + d.importe + ' · ' + d.fecha + ' ' + d.hora + ' · ref ' + d.referencia + ' · cuenta ' + d.destino);
    if (!(d.importe > 0)) { log('   → sin importe. Texto: ' + textoPlano_(m.getPlainBody()).slice(0, 400)); return; }
    const filas = leerTabla_(sh);
    // La «Referencia» de Santander se repite en todas las transferencias del día (p. ej. 0131226 el 12/12):
    // la clave lleva también hora e importe. Las filas viejas guardaban solo «referencia|fecha».
    const claveVieja = d.referencia ? d.referencia + '|' + d.fecha : '';
    const clave = claveVieja ? claveVieja + '|' + d.hora + '|' + d.importe.toFixed(2) : '';
    if (filas.some(r => (clave && String(r['Referencia banco']) === clave) ||
        (claveVieja && String(r['Referencia banco']) === claveVieja && Math.abs(num_(r['Importe']) - d.importe) < 0.005) ||
        (!clave && r['Validado banco'] instanceof Date && Math.abs(num_(r['Importe']) - d.importe) < 0.005 && r['Fecha pago'] instanceof Date && ymd_(r['Fecha pago']) === d.fecha))) { log('   → ya leído antes'); return; }
    const ref = clave || (d.fecha + '|' + d.importe);
    const cerca = r => {
      const f = r['Fecha pago'] instanceof Date ? r['Fecha pago'] : r['Fecha solicitud'];
      return f instanceof Date && Math.abs(f.getTime() - d.cuando.getTime()) <= DIAS_PAGO_BANCO_ * 86400000;
    };
    const libres = filas.map((r, i) => ({ r: r, i: i })).filter(o => o.r['ID'] && !(o.r['Validado banco'] instanceof Date) &&
      Math.abs(num_(o.r['Importe']) - d.importe) < 0.005 && cerca(o.r));
    // Primero los pendientes, luego los ya marcados como pagados; el más cercano en fecha.
    libres.sort((a, b) => (a.r['Estado'] === 'Pagado') - (b.r['Estado'] === 'Pagado') ||
      Math.abs((a.r['Fecha solicitud'] || 0) - d.cuando) - Math.abs((b.r['Fecha solicitud'] || 0) - d.cuando));
    const ahora = new Date();
    if (libres.length) {
      const o = libres[0], cambios = { 'Validado banco': ahora, 'Referencia banco': ref, 'Cuenta destino': d.destino };
      if (o.r['Estado'] !== 'Pagado') { cambios['Estado'] = 'Pagado'; cambios['Fecha pago'] = d.cuando; }
      actualizarFila_(sh, COL_PAGOPROV, o.i + 2, cambios);
      actividad_('Banco', 'Pago validado con Santander', o.r['ID'] + ' · ' + o.r['Proveedor'] + ' · $' + d.importe.toFixed(2));
      log('   → valida ' + o.r['ID'] + ' (' + o.r['Proveedor'] + ', estado ' + o.r['Estado'] + ')');
    } else {
      const id = sigId_('SIG_PAGOPROV', 'P-');
      const prov = proveedorPorCuenta_(filas, d.destino) || ('Sin apuntar · cuenta ·' + (d.destino || '?') + (d.banco ? ' ' + d.banco : ''));
      agregarFila_(sh, COL_PAGOPROV, { 'ID': id, 'Fecha solicitud': d.cuando, 'Proveedor': prov, 'Correo proveedor': '', 'Concepto': 'Transferencia vista en Santander (falta apuntarla en caja)',
        'Importe': d.importe, 'Fecha límite': '', 'Adjunto': '', 'Solicitado por': 'Banco', 'Estado': 'Pagado', 'Fecha pago': d.cuando, 'Comprobante': '',
        'Correo al proveedor': '', 'Tipo': 'Proveedor', 'Validado banco': ahora, 'Referencia banco': ref, 'Cuenta destino': d.destino });
      actividad_('Banco', 'Pago sin apuntar', id + ' · $' + d.importe.toFixed(2) + ' a ·' + d.destino);
      const mismos = filas.filter(r => r['ID'] && Math.abs(num_(r['Importe']) - d.importe) < 0.005)
        .map(r => r['ID'] + ' [' + r['Estado'] + ', validado ' + (r['Validado banco'] instanceof Date) + ', solicitud ' + r['Fecha solicitud'] + ', pago ' + r['Fecha pago'] + ']');
      log('   → no encontré pago apuntado; creo ' + id + '. Filas con ese importe: ' + (mismos.join(' · ') || 'ninguna'));
    }
    return true;
  }
}

/** Ejecutable a mano (o sola una vez tras publicar): valida y manda a elpermachan qué leyó de cada aviso y por qué. */
function diagnosticoPagosSantander() {
  const diag = [];
  let err = '';
  try { validarPagosSantander_(remitentesReenvioSantander_(), diag); } catch (e) { err = String(e && e.stack || e); }
  const txt = (err ? 'ERROR: ' + err + '\n\n' : '') + (diag.join('\n') || 'No encontré avisos «Confirmación de transferencia» de los últimos 10 días.');
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Diagnóstico pagos Santander', '<pre style="font-size:12px;white-space:pre-wrap">' + esc_(txt) + '</pre>');
  return txt;
}
