/****************************************************************
 * PAGOS POR TRANSFERENCIA (#12) — la cajera apunta lo que los clientes pagan
 * por transferencia; Administración lo ve al momento, filtra por fechas,
 * corrige y borra. El total del día se ofrece también en el corte de caja.
 ****************************************************************/

const HOJA_TRANSF_ = 'Transferencias';
const COL_TRANSF = ['ID', 'Fecha pago', 'Monto', 'Nombre de quien paga', 'Registrado por', 'Registrado el', 'Confirmada', 'Fecha confirmación', 'Clave de rastreo', 'Origen'];

function hojaTransf_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_TRANSF_] && !ss_().getSheetByName(HOJA_TRANSF_);
  const sh = asegurarCols_(hojaCon_(HOJA_TRANSF_, COL_TRANSF), COL_TRANSF);
  if (nueva) {
    sh.getRange(2, 2, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 3, sh.getMaxRows() - 1, 1).setNumberFormat('$#,##0.00');
    sh.getRange(2, 6, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  }
  return sh;
}

/** 'yyyy-mm-dd' → fecha a mediodía (así no cambia de día por la zona horaria). */
function fechaMediodia_(t) { return new Date(String(t) + 'T12:00:00'); }

function transfFila_(r) {
  const f = r['Fecha pago'] instanceof Date ? ymd_(r['Fecha pago']) : String(r['Fecha pago'] || '');
  return { id: String(r['ID']), fecha: f, monto: num_(r['Monto']), nombre: String(r['Nombre de quien paga'] || ''),
    por: String(r['Registrado por'] || ''), registrado: fmtFecha_(r['Registrado el'], true),
    ts: r['Registrado el'] instanceof Date ? r['Registrado el'].getTime() : 0,
    estado: estadoTransf_(r), clave: String(r['Clave de rastreo'] || ''),
    editable: String(r['Confirmada']).toUpperCase() !== 'SI' && String(r['Origen']) !== 'Banco' && r['Registrado el'] instanceof Date && (Date.now() - r['Registrado el'].getTime()) <= 3 * 86400000 };
}

/** 'Confirmada' (apuntada y llegó el correo del banco), 'Sin confirmar' (apuntada, aún sin correo) o 'Sin registrar' (llegó del banco y nadie la apuntó). */
function estadoTransf_(r) {
  if (String(r['Confirmada']).toUpperCase() === 'SI') return 'Confirmada';
  return String(r['Origen']) === 'Banco' ? 'Sin registrar' : 'Sin confirmar';
}

function transfTodas_() { return leerTabla_(hojaTransf_()).filter(r => r['ID']).map(transfFila_); }

/** Total de transferencias por día {'yyyy-mm-dd': {total, n}} (últimos 62 días). */
function transfPorDia_() {
  const desde = Utilities.formatDate(new Date(Date.now() - 62 * 86400000), TZ_MX_, 'yyyy-MM-dd');
  const m = {};
  transfTodas_().forEach(t => {
    if (!t.fecha || t.fecha < desde) return;
    const d = m[t.fecha] || (m[t.fecha] = { total: 0, n: 0 });
    d.total = r2_(d.total + t.monto); d.n++;
  });
  return m;
}

function validarTransf_(t) {
  t = t || {};
  const monto = num_(t.monto);
  if (!(monto > 0)) return { error: 'Escribe el monto (por ejemplo 350 o 350,50).' };
  if (monto > 1000000) return { error: 'Revisa el monto: parece demasiado alto.' };
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(String(t.fecha || '')) ? String(t.fecha) : hoyMx_();
  if (fecha > hoyMx_()) return { error: 'La fecha del pago no puede ser futura.' };
  return { monto: monto, fecha: fecha, nombre: String(t.nombre || '').replace(/\s+/g, ' ').trim().slice(0, 100) };
}

/** Lista para la pantalla. Caja: últimos 30 días. Administración: con filtro de fechas f = {desde, hasta}. */
function transfDatos(k, f) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  f = f || {};
  const duena = esDuena_(k), hoy = hoyMx_();
  const ok = s => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
  let desde = ok(f.desde) ? f.desde : Utilities.formatDate(new Date(Date.now() - 29 * 86400000), TZ_MX_, 'yyyy-MM-dd');
  let hasta = ok(f.hasta) ? f.hasta : '';
  if (!duena) { desde = Utilities.formatDate(new Date(Date.now() - 29 * 86400000), TZ_MX_, 'yyyy-MM-dd'); hasta = ''; }
  const todas = transfTodas_();
  const lista = todas.filter(t => t.fecha && t.fecha >= desde && (!hasta || t.fecha <= hasta))
    .sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : b.ts - a.ts));
  const deHoy = todas.filter(t => t.fecha === hoy);
  const dias = {};
  lista.forEach(t => { const d = dias[t.fecha] || (dias[t.fecha] = { fecha: t.fecha, total: 0, n: 0 }); d.total = r2_(d.total + t.monto); d.n++; });
  return { ok: true, duena: duena, hoy: hoy, desde: desde, hasta: hasta,
    totalHoy: r2_(deHoy.reduce((a, t) => a + t.monto, 0)), nHoy: deHoy.length,
    total: r2_(lista.reduce((a, t) => a + t.monto, 0)), n: lista.length,
    dias: Object.keys(dias).sort().reverse().map(d => dias[d]),
    confirmadoHoy: r2_(deHoy.filter(t => t.estado === 'Confirmada').reduce((a, t) => a + t.monto, 0)),
    sinConfirmarHoy: r2_(deHoy.filter(t => t.estado !== 'Confirmada').reduce((a, t) => a + t.monto, 0)),
    lista: lista.slice(0, 400).map(t => ({ id: t.id, fecha: t.fecha, monto: t.monto, nombre: t.nombre, por: t.por, registrado: t.registrado, estado: t.estado, clave: t.clave, editable: t.editable })) };
}

/** La cajera (o la administradora) apunta un pago por transferencia. t = {monto, fecha:'yyyy-mm-dd', nombre} */
function transfNueva(k, t, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  const v = validarTransf_(t);
  if (v.error) return { ok: false, error: v.error };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rep = duplicadoReciente_(hojaTransf_(), d => Math.abs(num_(d['Monto']) - v.monto) < 0.005 && d['Fecha pago'] instanceof Date && ymd_(d['Fecha pago']) === v.fecha && String(d['Registrado por']) === quien, 'Registrado el', 3);
    if (rep) return { ok: true, id: rep, monto: v.monto, fecha: v.fecha, duplicado: true, mensaje: 'Esa transferencia ya estaba apuntada (' + rep + '): no se ha repetido.' };
    const sh = hojaTransf_();
    const ligada = ligarConBanco_(sh, v.monto, v.fecha, quien, v.nombre);   // ya había llegado el correo del banco
    if (ligada) { actividad_(quien, 'Transferencia', ligada + ' · ' + v.fecha + ' · $' + v.monto.toFixed(2) + ' (confirmada)'); return { ok: true, id: ligada, monto: v.monto, fecha: v.fecha, confirmada: true }; }
    const id = sigId_('SIG_TRANSF', 'T-');
    agregarFila_(sh, COL_TRANSF, { 'Origen': 'Caja', 'ID': id, 'Fecha pago': fechaMediodia_(v.fecha), 'Monto': v.monto, 'Nombre de quien paga': v.nombre,
      'Registrado por': quien, 'Registrado el': new Date() });
    actividad_(quien, 'Transferencia', id + ' · ' + v.fecha + ' · $' + v.monto.toFixed(2) + (v.nombre ? ' · ' + v.nombre : ''));
    return { ok: true, id: id, monto: v.monto, fecha: v.fecha };
  } finally { lock.releaseLock(); }
}

/** Corregir una transferencia (solo la administradora). */
function transfEditar(k, id, t) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede corregir transferencias.' };
  const v = validarTransf_(t);
  if (v.error) return { ok: false, error: v.error };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaTransf_(), ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) {
      actualizarFila_(sh, COL_TRANSF, i + 2, { 'Fecha pago': fechaMediodia_(v.fecha), 'Monto': v.monto, 'Nombre de quien paga': v.nombre });
      actividad_('Administración', 'Transferencia corregida', id + ' · ' + v.fecha + ' · $' + v.monto.toFixed(2));
      return { ok: true };
    }
    return { ok: false, error: 'No encuentro la transferencia ' + id + '.' };
  } finally { lock.releaseLock(); }
}

/** Borrar una transferencia (solo la administradora). */
function transfBorrar(k, id) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede borrar transferencias.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaTransf_(), v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
    for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
      actividad_('Administración', 'Transferencia borrada', id + ' · $' + num_(v[i][2]).toFixed(2));
      return { ok: true };
    }
    return { ok: false, error: 'No encuentro la transferencia ' + id + '.' };
  } finally { lock.releaseLock(); }
}


/* ===================== Confirmación con el correo de Santander (#21) ===================== */

const ETQ_TRANSF_ = 'Transferencias_Clientes';   // antes «Permachan/Transferencia leída»
const DIAS_CRUCE_ = 1;   // la fecha apuntada y la del banco pueden diferir hasta 1 día

function difDias_(a, b) { return Math.abs(Math.round((fechaMediodia_(a) - fechaMediodia_(b)) / 86400000)); }

/** Busca una transferencia del BANCO sin registrar con ese monto y la liga con lo que acaba de apuntar la cajera. */
function ligarConBanco_(sh, monto, fecha, quien, nombre) {
  const v = leerTabla_(sh);
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    if (r['ID'] && String(r['Origen']) === 'Banco' && String(r['Confirmada']).toUpperCase() !== 'SI' && Math.abs(num_(r['Monto']) - monto) < 0.005 &&
        r['Fecha pago'] instanceof Date && difDias_(ymd_(r['Fecha pago']), fecha) <= DIAS_CRUCE_) {
      actualizarFila_(sh, COL_TRANSF, i + 2, { 'Confirmada': 'SI', 'Registrado por': quien, 'Nombre de quien paga': nombre || r['Nombre de quien paga'] });
      return String(r['ID']);
    }
  }
  return '';
}

/** Saca monto, fecha, ordenante y clave de rastreo del texto de un correo de Santander.
 *  Correo real (asunto «Has recibido un depósito a tu cuenta», de notificacion@operaciones.santander.com.mx):
 *  «ABONO VÍA SPEI … recibiste vía SPEI un abono por $190.00 MXN a tu cuenta terminación 6146. Fecha: 10/12/2026
 *   Hora: 13:38 hrs  Banco emisor: BBVA MEXICO  Cuenta origen: 4975  Clave de rastreo: MBAN01…  Concepto de pago: coctel»
 *  Sirve igual si llega reenviado a mano («Fwd:», con la cabecera del reenvío delante). */
function datosCorreoSantander_(texto, fechaCorreo) {
  const t = textoPlano_(texto).replace(/\*/g, '');
  const campo = re => { const x = re.exec(t); return x ? x[1].trim() : ''; };
  const m = /abono\s+por\s+\$\s*([\d.,]+)/i.exec(t) || /\$\s*([\d.,]+)/.exec(t) || /(?:importe|monto)[^\d]{0,20}([\d.,]+)/i.exec(t);
  const monto = m ? num_(m[1].replace(/,/g, '')) : 0;
  const cr = /clave\s+de\s+rastreo[:\s]*([A-Za-z0-9]{8,40})/i.exec(t);
  const ord = campo(/(?:ordenante|de parte de|enviada? por|remitente|nombre del ordenante)[:\s]*([^\n\r|]{3,80})/i);
  const fm = /fecha:?\s*(\d{2})[\/-](\d{2})[\/-](\d{4})/i.exec(t) || /(\d{2})[\/-](\d{2})[\/-](\d{4})/.exec(t);
  const fecha = fm ? fm[3] + '-' + fm[2] + '-' + fm[1] : Utilities.formatDate(fechaCorreo, TZ_MX_, 'yyyy-MM-dd');
  const conc = campo(/concepto(?:\s+de\s+pago)?[:\s]*([^\n\r|]{2,80})/i);
  const banco = campo(/banco\s+emisor[:\s]*([^\n\r|]{2,60})/i);
  const origen = campo(/cuenta\s+origen[:\s]*(\d{3,20})/i);
  const extra = [banco && origen ? banco + ' ·' + origen.slice(-4) : banco, conc ? '«' + conc + '»' : ''].filter(String).join(' ');
  return { monto: monto, fecha: fecha, nombre: ord || extra, clave: cr ? cr[1] : '' };
}

/** Avisos de Santander que hay que leer: los que llegan directos o por el filtro de reenvío (conservan el remitente
 *  de Santander) y los que alguien de la casa reenvía a mano (el remitente es ella, pero el texto trae la cabecera
 *  «De: Santander <notificacion@operaciones.santander.com.mx>»). */
const SANTANDER_DE_ = 'notificacion@operaciones.santander.com.mx';
function remitentesReenvioSantander_() {
  const c = cfg_();
  if (c.CORREOS_REENVIO_SANTANDER === undefined && !hojaTieneClave_('CORREOS_REENVIO_SANTANDER')) setConfig_('CORREOS_REENVIO_SANTANDER', '');   // correos que reenvían avisos (separados por comas)
  const extra = String(c.CORREOS_REENVIO_SANTANDER || '').split(/[,;\s]+/);
  // Session.getEffectiveUser() necesita un permiso (userinfo.email) que el proyecto no tiene: lanzaba un error y
  // dejaba sin leer TODOS los avisos de Santander (pagos y depósitos). La cuenta de la app es elpermachan.
  let yo = ''; try { yo = Session.getEffectiveUser().getEmail(); } catch (e) { yo = CORREO_CONTACTO_APPS_; }
  return [String(c.CORREO_ADMIN || ''), yo, CORREO_CONTACTO_APPS_].concat(extra)
    .map(x => String(x).trim().toLowerCase()).filter(String);
}
function hojaTieneClave_(k) {
  const sh = hoja_(HOJAS.CONFIG), n = sh.getLastRow();
  return n > 1 && sh.getRange(2, 1, n - 1, 1).getValues().some(r => String(r[0]).trim() === k);
}
/** Huella SHA-256 de la cuenta de la dueña donde llegan los avisos de Santander (el repo es público: no se pone el correo). */
const REENVIO_SANTANDER_HUELLAS_ = ['d092d7817e11cf71fba15c836475bd48eea6ef75ddea5b9f5975d0c9bd10d5cb'];
function huellaCorreo_(c) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(c), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function correoSantanderValido_(m, remitentes) {
  const de = String(m.getFrom() || '').toLowerCase();
  if (/santander\.com\.mx/.test(de)) return true;
  const quien = (/<([^>]+)>/.exec(de) || [null, de])[1].trim();
  const deConfianza = remitentes.indexOf(quien) >= 0 || REENVIO_SANTANDER_HUELLAS_.indexOf(huellaCorreo_(quien)) >= 0;
  return deConfianza && m.getPlainBody().toLowerCase().indexOf(SANTANDER_DE_) >= 0;
}

/** Activador cada MIN_TRANSF_ min: lee los correos de Santander y confirma (o añade) las transferencias.
 *  Rápido (dic 2026): antes releía cada 5 min TODOS los avisos de 14 días (y los pagos de 10 días) con la app
 *  bloqueada; mientras, cualquier guardado de la cajera esperaba hasta 30 s. Ahora recuerda los mensajes ya
 *  leídos (msgsVistos_) y solo bloquea si hay avisos nuevos. Con diag (diagnóstico) se releen todos. */
function confirmarTransferenciasSantander(diag) {
  const log = x => { if (Array.isArray(diag)) diag.push(x); };
  const todos = Array.isArray(diag);
  const pr = PropertiesService.getScriptProperties();
  if (!todos && pr.getProperty('DIAG_DEPOSITOS') !== '20261214') {   // una vez tras publicar
    pr.setProperty('DIAG_DEPOSITOS', '20261214');
    try { diagnosticoDepositosSantander(); } catch (e) { Logger.log('Diagnóstico depósitos: ' + e); }
    return;
  }
  const remitentes = remitentesReenvioSantander_();
  try { validarPagosSantander_(remitentes); } catch (e) { Logger.log('Pagos Santander: ' + e); }
  try { unirPagosBanco_(); } catch (e) { Logger.log('Unir pagos del banco: ' + e); }   // en cada pasada; bloquea solo si hay algo que unir
  // Ya no se excluyen los hilos con la etiqueta Transferencias_Clientes: el aviso de $190 del 10/12 la tenía puesta
  // sin haberse leído nunca y quedaba fuera para siempre. Lo que evita repetir es la clave de rastreo.
  const hilos = GmailApp.search('{from:santander "' + SANTANDER_DE_ + '"} subject:("recibido un depósito" OR "recibiste" OR "has recibido" OR abono OR SPEI) newer_than:14d', 0, 30);
  if (!hilos.length) return;
  // Sin bloquear la app: qué mensajes son nuevos y de confianza.
  const vistos = todos ? [] : msgsVistos_(VISTOS_DEP_);
  const porHilo = GmailApp.getMessagesForThreads(hilos).map((ms, i) => ({ h: hilos[i], ms: ms.filter(m => {
    if (vistos.indexOf(m.getId()) >= 0) return false;
    // si nadie de confianza lo mandó, no se marca: se vuelve a mirar al añadir su correo en Config
    if (!correoSantanderValido_(m, remitentes)) { log(m.getDate() + ' · ' + m.getFrom() + ' → remitente no es de confianza'); return false; }
    return true;
  }) })).filter(x => x.ms.length);
  if (!porHilo.length) return;   // lo normal: nada nuevo, sale enseguida (corre cada 5 min)
  const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) return;
  try {
    const etq = GmailApp.getUserLabelByName(ETQ_TRANSF_) || GmailApp.createLabel(ETQ_TRANSF_);
    const sh = hojaTransf_();
    porHilo.forEach(x => {
      const h = x.h;
      const yaEtiquetado = h.getLabels().some(l => l.getName() === ETQ_TRANSF_);
      x.ms.forEach(m => { tratar(m); vistos.push(m.getId()); });   // si falla, no se marca: se reintenta en la siguiente pasada
      h.addLabel(etq);
      function tratar(m) {
        let d = datosCorreoSantander_(m.getPlainBody(), m.getDate());
        if (!(d.monto > 0)) d = datosCorreoSantander_(m.getBody(), m.getDate());
        log(m.getDate() + ' · monto ' + d.monto + ' · ' + d.fecha + ' · ' + d.nombre + ' · clave ' + d.clave);
        if (!(d.monto > 0)) { log('   → sin monto'); return; }
        if (!d.clave && yaEtiquetado) { log('   → sin clave de rastreo y ya leído antes'); return; }
        const filas = leerTabla_(sh);
        if (d.clave && filas.some(r => String(r['Clave de rastreo']) === d.clave)) { log('   → ya estaba (misma clave de rastreo)'); return; }
        let i = -1;
        for (let j = 0; j < filas.length; j++) {
          const r = filas[j];
          if (r['ID'] && String(r['Origen']) !== 'Banco' && String(r['Confirmada']).toUpperCase() !== 'SI' && Math.abs(num_(r['Monto']) - d.monto) < 0.005 &&
              r['Fecha pago'] instanceof Date && difDias_(ymd_(r['Fecha pago']), d.fecha) <= DIAS_CRUCE_) { i = j; break; }
        }
        const ahora = new Date();
        if (i >= 0) {
          actualizarFila_(sh, COL_TRANSF, i + 2, { 'Confirmada': 'SI', 'Fecha confirmación': ahora, 'Clave de rastreo': d.clave });
          actividad_('Banco', 'Transferencia confirmada', filas[i]['ID'] + ' · $' + d.monto.toFixed(2));
          log('   → confirma ' + filas[i]['ID']);
        } else {
          const id = sigId_('SIG_TRANSF', 'T-');
          agregarFila_(sh, COL_TRANSF, { 'ID': id, 'Fecha pago': fechaMediodia_(d.fecha), 'Monto': d.monto, 'Nombre de quien paga': d.nombre, 'Registrado por': 'Banco',
            'Registrado el': ahora, 'Confirmada': '', 'Fecha confirmación': ahora, 'Clave de rastreo': d.clave, 'Origen': 'Banco' });
          actividad_('Banco', 'Transferencia sin registrar', id + ' · $' + d.monto.toFixed(2));
          log('   → nadie la había apuntado: la añado como ' + id);
        }
      }
    });
  } finally {
    if (!todos) guardarMsgsVistos_(VISTOS_DEP_, vistos);
    lock.releaseLock();
  }
}

/** Mensajes de Gmail ya leídos por los activadores (por id), para no releerlos cada 5 min.
 *  Se guardan los últimos 300 (una propiedad admite ~9 KB); los avisos más viejos que eso ya no salen en la búsqueda. */
const VISTOS_DEP_ = 'MSG_VISTOS_DEPOSITOS', VISTOS_PAGOS_ = 'MSG_VISTOS_PAGOS';
function msgsVistos_(prop) {
  try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty(prop) || '[]'); return Array.isArray(v) ? v : []; }
  catch (e) { return []; }
}
function guardarMsgsVistos_(prop, ids) {
  try { PropertiesService.getScriptProperties().setProperty(prop, JSON.stringify(ids.filter((x, i) => ids.indexOf(x) === i).slice(-300))); }
  catch (e) { Logger.log('No se pudieron guardar los mensajes leídos: ' + e); }
}

/** Cada cuántos minutos se leen los avisos de Santander. Apps Script no puede reaccionar al instante a un correo:
 *  lo más parecido es un activador por tiempo (1, 5, 10, 15 o 30 min). 5 min = el aviso se valida como mucho
 *  5 minutos después de llegar, sin gastar demasiada cuota diaria de activadores. */
const MIN_TRANSF_ = 5;

/** Si el activador no existe o tiene otra frecuencia, lo (re)crea. Se llama desde la revisión horaria de facturas
 *  de proveedores, así no hace falta acordarse de ejecutar instalarConfirmacionTransferencias(). */
function asegurarActivadorTransf_() {
  const pr = PropertiesService.getScriptProperties();
  const hay = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'confirmarTransferenciasSantander');
  if (hay.length && pr.getProperty('TRANSF_ACTIVADOR_MIN') === String(MIN_TRANSF_)) return;
  instalarConfirmacionTransferencias();
  actividad_('Banco', 'Activador creado', 'Lectura de avisos de Santander cada ' + MIN_TRANSF_ + ' min');
}

/** Ejecutar una vez (o lo hace solo asegurarActivadorTransf_): activador cada MIN_TRANSF_ minutos. */
function instalarConfirmacionTransferencias() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'confirmarTransferenciasSantander') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('confirmarTransferenciasSantander').timeBased().everyMinutes(MIN_TRANSF_).create();
  PropertiesService.getScriptProperties().setProperty('TRANSF_ACTIVADOR_MIN', String(MIN_TRANSF_));
}


/** Ejecutable a mano (o sola una vez tras publicar): lee los avisos de depósito y manda a elpermachan qué hizo con cada uno. */
function diagnosticoDepositosSantander() {
  const diag = [];
  let err = '';
  try { confirmarTransferenciasSantander(diag); } catch (e) { err = String(e && e.stack || e); }
  const txt = (err ? 'ERROR: ' + err + '\n\n' : '') + (diag.join('\n') || 'No encontré avisos de depósito de Santander de los últimos 14 días en elpermachan.');
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Diagnóstico depósitos Santander', '<pre style="font-size:12px;white-space:pre-wrap">' + esc_(txt) + '</pre>');
  return txt;
}
