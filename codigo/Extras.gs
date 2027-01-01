/****************************************************************
 * EXTRAS — RESTAURANTE EL PERMACHAN
 *  · Correos por cliente (varios correos por RFC; añadir / quitar)
 *  · Gestión de clientes desde el panel (alta, edición, borrar)
 *  · Constancia (CSF): fecha y aviso de renovación cada 6 meses
 *  · Ayuda: comentarios (errores, mejoras, dudas), valoraciones y
 *    "¿Quieres tu propia app?"; validar → issue de GitHub
 *  · Caja: pagos a proveedores y pedidos (clave de la cajera)
 *
 * INSTALACIÓN: ejecutar instalarExtras() una vez. Luego enlaceAppCaja()
 * da el enlace para el móvil de la cajera.
 ****************************************************************/

const REPO_GITHUB_ = 'brenndhl/EL-PERMACHAN';
const CORREO_CONTACTO_APPS_ = 'elpermachan@gmail.com';
const DIAS_CSF_ = 182;   // la constancia se pide renovar cada ~6 meses

/* ============================ UTILIDADES ============================ */

const HOJAS_ABIERTAS_ = {};   // por ejecución: cada pestaña se busca una sola vez
function hojaCon_(nombre, cols) {
  if (HOJAS_ABIERTAS_[nombre]) return HOJAS_ABIERTAS_[nombre];
  const ss = ss_();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#1f4e5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return (HOJAS_ABIERTAS_[nombre] = sh);
}

function sigId_(prop, prefijo) {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty(prop) || 1);
  props.setProperty(prop, String(n + 1));
  return prefijo + ('0000' + n).slice(-4);
}

function fmtFecha_(d, conHora) {
  return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), conHora ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy') : String(d || '');
}

/** Columna de la hoja Clientes por nombre (la crea al final si no existe). */
function colCliente_(nombre) {
  const sh = hoja_(HOJAS.CLIENTES);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  let i = cab.indexOf(nombre);
  if (i < 0) {
    i = cab.length;
    sh.getRange(1, i + 1).setValue(nombre).setFontWeight('bold').setBackground('#1f4e5f').setFontColor('#ffffff');
  }
  return i + 1;
}

function setCliente_(fila, cambios) {
  const sh = hoja_(HOJAS.CLIENTES);
  Object.keys(cambios).forEach(k => sh.getRange(fila, colCliente_(k)).setValue(celda_(cambios[k])));
}

/** Datos del cliente con TODAS las columnas (también las añadidas: correos extra, fecha constancia…). */
function clienteCompleto_(rfc) {
  const c = buscarCliente_(rfc);
  if (!c) return null;
  const sh = hoja_(HOJAS.CLIENTES);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const fila = sh.getRange(c.fila, 1, 1, cab.length).getValues()[0];
  return { fila: c.fila, datos: objeto_(cab, fila) };
}

function listaCorreos_(txt) {
  return String(txt || '').split(/[,;\s]+/).map(e => e.trim().toLowerCase()).filter(emailValido_);
}

/* ============================ CORREOS DEL CLIENTE ============================ */

/** Correos válidos de un RFC: el registrado + los añadidos a mano + los usados en sus solicitudes, menos los quitados. */
function correosCliente_(rfc, datos) {
  if (!datos || datos['Correos extra'] === undefined) { const cc = clienteCompleto_(rfc); datos = cc ? cc.datos : (datos || {}); }
  const quitados = listaCorreos_(datos['Correos quitados']);
  const lista = [];
  const add = e => { e = String(e || '').trim().toLowerCase(); if (emailValido_(e) && lista.indexOf(e) < 0 && quitados.indexOf(e) < 0) lista.push(e); };
  add(datos['Email']);
  listaCorreos_(datos['Correos extra']).forEach(add);
  const sh = hoja_(HOJAS.SOLICITUDES);
  if (sh.getLastRow() > 1) {
    const iR = COL_SOLICITUDES.indexOf('RFC'), iE = COL_SOLICITUDES.indexOf('Email');
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, COL_SOLICITUDES.length).getValues();
    for (let i = vals.length - 1; i >= 0 && lista.length < 8; i--) if (normalizarRFC(vals[i][iR]) === rfc) add(vals[i][iE]);
  }
  return lista;
}

/* ============================ CONSTANCIA (CSF) ============================ */

/** Fecha de la constancia: la guardada o, si no hay, la de alta / última actualización. */
function fechaCSF_(d) {
  if (!d || !d['Constancia']) return null;
  const f = d['Fecha constancia'] || d['Última actualización'] || d['Fecha alta'];
  return f instanceof Date ? f : null;
}

function csfVencida_(d) {
  const f = fechaCSF_(d);
  return !f || (Date.now() - f.getTime()) > DIAS_CSF_ * 86400000;
}

/** Mensual: recuerda a los clientes activos (con solicitudes en los últimos 6 meses) que actualicen su constancia. Máx. 1 aviso cada 6 meses. */
function recordatorioCSF() {
  const limite = Date.now() - DIAS_CSF_ * 86400000;
  const activos = {};
  leerTabla_(hoja_(HOJAS.SOLICITUDES)).forEach(s => {
    if (s['Fecha solicitud'] instanceof Date && s['Fecha solicitud'].getTime() > limite) activos[normalizarRFC(s['RFC'])] = true;
  });
  const sh = hoja_(HOJAS.CLIENTES);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const filas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues() : [];
  const app = String(cfg_().URL_APP || 'https://brenndhl.github.io/EL-PERMACHAN/') + '?v=mis';
  let n = 0;
  filas.forEach((f, i) => {
    const d = objeto_(cab, f), rfc = normalizarRFC(d['RFC']);
    if (!activos[rfc] || !csfVencida_(d) || !emailValido_(d['Email'])) return;
    if (d['Aviso CSF'] instanceof Date && d['Aviso CSF'].getTime() > limite) return;
    if (MailApp.getRemainingDailyQuota() < 20) return;
    enviarCorreo_(d['Email'], 'Actualiza tu Constancia de Situación Fiscal — ' + cfg_().NOMBRE_NEGOCIO,
      '<p>Hola, para que tus facturas salgan siempre con tus datos correctos, te pedimos que actualices tu <b>Constancia de Situación Fiscal</b> (la pedimos cada 6 meses).</p>' +
      '<p>Es muy fácil: entra en la app, en <b>Mis facturas → Mis datos</b>, y sube la constancia nueva (foto o PDF).</p>' +
      '<p style="text-align:center;margin:22px 0"><a href="' + esc_(app) + '" style="background:#141110;color:#f3ead6;text-decoration:none;font-weight:bold;padding:12px 24px;border-radius:10px">Actualizar mi constancia</a></p>' +
      '<p>Gracias.<br>' + esc_(cfg_().NOMBRE_NEGOCIO) + '</p>');
    setCliente_(i + 2, { 'Aviso CSF': new Date() });
    n++;
  });
  Logger.log('Recordatorios de constancia enviados: ' + n);
  return n;
}

/* ============================ ÁREA DEL CLIENTE: MIS DATOS ============================ */

/** Datos fiscales del cliente que ha entrado (para la pantalla "Mis datos"). */
function clienteMisDatos(token) {
  const rfc = rfcDeToken_(token);
  if (!rfc) return { ok: false, sesion: false, error: 'Tu sesión caducó. Vuelve a entrar con tu RFC.' };
  const c = clienteCompleto_(rfc);
  if (!c) return { ok: false, error: 'No encontramos tu RFC.' };
  const d = c.datos, f = fechaCSF_(d);
  return { ok: true, datos: { rfc: rfc, nombre: d['Nombre o razón social'], cp: String(d['CP fiscal'] || ''), regimen: String(d['Régimen fiscal'] || ''),
    uso: d['Uso CFDI'] || 'G03', tieneCSF: !!d['Constancia'], fechaCSF: f ? fmtFecha_(f) : '', csfVencida: csfVencida_(d),
    correo: emailDeToken_(token) }, regimenes: REGIMENES, usos: USOS_CFDI, maxMb: Number(cfg_().TAMANO_MAX_MB) || 8 };
}

/** Guarda cambios de datos fiscales y/o una constancia nueva. Queda "Pendiente de revisar" y avisa a administración. */
function clienteGuardarDatos(token, n) {
  const rfc = rfcDeToken_(token);
  if (!rfc) return { ok: false, sesion: false, error: 'Tu sesión caducó. Vuelve a entrar con tu RFC.' };
  const c = clienteCompleto_(rfc);
  if (!c) return { ok: false, error: 'No encontramos tu RFC.' };
  n = n || {};
  const d = c.datos;
  const datos = { nombre: n.nombre || d['Nombre o razón social'], cp: n.cp || d['CP fiscal'], regimen: n.regimen || d['Régimen fiscal'],
    uso: n.uso || d['Uso CFDI'] || 'G03', email: emailValido_(d['Email']) ? d['Email'] : 'cliente@correo.mx' };
  const v = validarDatosCliente_(datos, false);
  if (v) return { ok: false, error: v };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const nuevos = { 'Nombre o razón social': limpiarNombre_(datos.nombre), 'CP fiscal': String(datos.cp).trim(), 'Régimen fiscal': datos.regimen, 'Uso CFDI': datos.uso };
    const cambios = [];
    Object.keys(nuevos).forEach(k => { if (String(d[k] || '') !== String(nuevos[k])) cambios.push([k, d[k], nuevos[k]]); });
    if (n.constancia && n.constancia.base64) {
      nuevos['Constancia'] = guardarArchivo_(n.constancia, rfc + '_constancia');
      nuevos['Fecha constancia'] = new Date();
      cambios.push(['Constancia', d['Constancia'] ? 'anterior' : '', 'nueva']);
    }
    if (!cambios.length) return { ok: true, mensaje: 'No había cambios.' };
    const hoy = new Date();
    cambios.forEach(ch => agregarFila_(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS,
      { 'Fecha': hoy, 'RFC': rfc, 'Campo': ch[0], 'Valor anterior': ch[1], 'Valor nuevo': ch[2], 'Estado': 'Pendiente de revisar', 'Origen': 'App' }));
    nuevos['Revisión'] = 'Pendiente de revisar';
    nuevos['Última actualización'] = hoy;
    setCliente_(c.fila, nuevos);
    enviarCorreo_(CORREO_CONTACTO_APPS_, 'Datos fiscales actualizados desde la app — ' + rfc,
      '<p>El cliente <b>' + esc_(rfc) + '</b> (' + esc_(emailDeToken_(token)) + ') ha actualizado: ' +
      esc_(cambios.map(ch => ch[0]).join(', ')) + '. Revísalo en el panel (Clientes) o en la hoja <i>Cambios</i>.</p>');
    return { ok: true, mensaje: 'Datos guardados. Los revisaremos antes de tu próxima factura.' };
  } finally { lock.releaseLock(); }
}

/* ============================ PANEL: CLIENTES ============================ */

function filaClientePanel_(d) {
  const f = fechaCSF_(d);
  return { rfc: normalizarRFC(d['RFC']), tipo: d['Tipo'], nombre: d['Nombre o razón social'], cp: String(d['CP fiscal'] || ''),
    regimen: String(d['Régimen fiscal'] || ''), uso: d['Uso CFDI'] || '', email: d['Email'] || '',
    extra: listaCorreos_(d['Correos extra']).join(', '), quitados: listaCorreos_(d['Correos quitados']).join(', '),
    constancia: !!d['Constancia'], fechaCSF: f ? fmtFecha_(f) : '', csfVencida: csfVencida_(d), revision: d['Revisión'] || '',
    alta: fmtFecha_(d['Fecha alta']) };
}

/** Buscar clientes (por nombre, RFC o correo). Sin texto: los últimos actualizados. */
function panelClientes(k, q) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const sh = hoja_(HOJAS.CLIENTES);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  let todos = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues().map(f => objeto_(cab, f)).filter(d => d['RFC']) : [];
  const t = sinAcentos_(q || '').toUpperCase().trim();
  if (t) todos = todos.filter(d => sinAcentos_([d['RFC'], d['Nombre o razón social'], d['Email'], d['Correos extra']].join(' ')).toUpperCase().indexOf(t) >= 0);
  const ts = d => (d['Última actualización'] instanceof Date ? d['Última actualización'].getTime() : 0);
  todos.sort((a, b) => ts(b) - ts(a));
  return { ok: true, total: todos.length, lista: todos.slice(0, 60).map(filaClientePanel_), regimenes: REGIMENES, usos: USOS_CFDI };
}

/** Alta o edición de un cliente desde el panel. c = {rfcOriginal?, rfc, nombre, cp, regimen, uso, email, extra, quitados} */
function panelClienteGuardar(k, c) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  c = c || {};
  const rfc = normalizarRFC(c.rfc);
  if (!rfcValido(rfc)) return { ok: false, error: 'RFC no válido.' };
  if (limpiarNombre_(c.nombre).length < 3) return { ok: false, error: 'Escribe el nombre o razón social.' };
  if (c.cp && !/^\d{5}$/.test(String(c.cp).trim())) return { ok: false, error: 'El CP fiscal debe tener 5 dígitos.' };
  if (c.email && !emailValido_(c.email)) return { ok: false, error: 'El correo principal no es válido.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const orig = normalizarRFC(c.rfcOriginal || '');
    const existente = buscarCliente_(rfc);
    if (existente && orig !== rfc) return { ok: false, error: 'Ya existe un cliente con el RFC ' + rfc + '.' };
    const datos = { 'RFC': rfc, 'Tipo': tipoRFC(rfc), 'Nombre o razón social': limpiarNombre_(c.nombre), 'CP fiscal': String(c.cp || '').trim(),
      'Régimen fiscal': c.regimen || '', 'Uso CFDI': c.uso || 'G03', 'Email': String(c.email || '').trim().toLowerCase(),
      'Correos extra': listaCorreos_(c.extra).join(', '), 'Correos quitados': listaCorreos_(c.quitados).join(', '),
      'Revisión': 'Revisado', 'Última actualización': new Date() };
    if (orig) {
      const ant = buscarCliente_(orig);
      if (!ant) return { ok: false, error: 'No encuentro el cliente ' + orig + '.' };
      setCliente_(ant.fila, datos);
      return { ok: true, mensaje: 'Cliente actualizado.' };
    }
    datos['Fecha alta'] = new Date(); datos['Origen'] = 'Panel';
    agregarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, datos);
    const nuevo = buscarCliente_(rfc);
    if (nuevo) setCliente_(nuevo.fila, { 'Correos extra': datos['Correos extra'], 'Correos quitados': datos['Correos quitados'] });
    return { ok: true, mensaje: 'Cliente dado de alta.' };
  } finally { lock.releaseLock(); }
}

/** Borrar un cliente (no borra sus solicitudes ni sus facturas). */
function panelClienteBorrar(k, rfcTexto) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede borrar clientes.' };
  const c = buscarCliente_(normalizarRFC(rfcTexto));
  if (!c) return { ok: false, error: 'No encuentro ese cliente.' };
  hoja_(HOJAS.CLIENTES).deleteRow(c.fila);
  return { ok: true, mensaje: 'Cliente borrado. Sus solicitudes y facturas se conservan.' };
}

/** Marcar como revisado (datos o constancia nuevos). */
function panelClienteRevisado(k, rfcTexto) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const c = buscarCliente_(normalizarRFC(rfcTexto));
  if (!c) return { ok: false, error: 'No encuentro ese cliente.' };
  setCliente_(c.fila, { 'Revisión': 'Revisado' });
  return { ok: true };
}

/** Ver la constancia de un cliente desde el panel. */
function panelClienteCSF(k, rfcTexto) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const c = buscarCliente_(normalizarRFC(rfcTexto));
  const b = c ? blobDeUrl_(c.datos['Constancia'], 'Constancia_' + c.datos['RFC']) : null;
  if (!b) return { ok: false, error: 'No hay constancia o no se pudo abrir.' };
  return { ok: true, tipo: b.getContentType(), nombre: b.getName(), base64: Utilities.base64Encode(b.getBytes()) };
}

/* ============================ AYUDA: COMENTARIOS ============================ */

const COL_COMENT = ['ID', 'Fecha', 'Tipo', 'Estrellas', 'Texto', 'Nombre', 'Contacto', 'RFC', 'Estado', 'Issue', 'Notas'];
function hojaComent_() { return hojaCon_('Comentarios', COL_COMENT); }

/** Desde la pestaña Ayuda. tipo: Error | Mejora | Duda | Valoración | Quiero mi app */
function enviarComentario(c, token) {
  c = c || {};
  const tipos = ['Error', 'Mejora', 'Duda', 'Valoración', 'Quiero mi app'];
  const tipo = tipos.indexOf(c.tipo) >= 0 ? c.tipo : 'Mejora';
  const texto = String(c.texto || '').trim().slice(0, 2000);
  const estrellas = Math.max(0, Math.min(5, Number(c.estrellas) || 0));
  const contacto = String(c.contacto || '').trim().slice(0, 120);
  if (tipo === 'Valoración' ? !estrellas : texto.length < 3) return { ok: false, error: tipo === 'Valoración' ? 'Elige de 1 a 5 estrellas.' : 'Escribe tu mensaje.' };
  if (tipo === 'Quiero mi app' && contacto.length < 6) return { ok: false, error: 'Déjanos un teléfono o correo para contactarte.' };
  const cache = CacheService.getScriptCache();
  const nHora = Number(cache.get('coment_hora') || 0);
  if (nHora > 60) return { ok: false, error: 'Hay muchos mensajes ahora mismo. Inténtalo en un rato.' };
  cache.put('coment_hora', String(nHora + 1), 3600);
  const rfc = token ? rfcDeToken_(token) : '';
  const fila = { 'ID': sigId_('SIG_COMENT', 'C-'), 'Fecha': new Date(), 'Tipo': tipo, 'Estrellas': estrellas || '', 'Texto': texto,
    'Nombre': String(c.nombre || '').trim().slice(0, 100), 'Contacto': contacto, 'RFC': rfc, 'Estado': 'Nuevo', 'Issue': '', 'Notas': '' };
  agregarFila_(hojaComent_(), COL_COMENT, fila);
  if (tipo === 'Quiero mi app') {
    enviarCorreo_(CORREO_CONTACTO_APPS_, '📲 Alguien quiere su propia app — ' + (fila['Nombre'] || contacto),
      '<p>Desde la app de El Permachan han pedido información para tener <b>su propia app</b>:</p><table border="1" cellpadding="6" style="border-collapse:collapse">' +
      [['Nombre', fila['Nombre']], ['Contacto', contacto], ['Mensaje', texto]].map(r => '<tr><td><b>' + r[0] + '</b></td><td>' + esc_(r[1]) + '</td></tr>').join('') + '</table>');
  }
  return { ok: true, mensaje: tipo === 'Valoración' ? '¡Gracias por tu valoración!' : tipo === 'Quiero mi app' ? '¡Gracias! Te contactaremos muy pronto.' : '¡Gracias! Lo revisaremos.' };
}

function panelComentarios(k) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const filas = leerTabla_(hojaComent_()).filter(r => r['ID']).reverse();
  const val = filas.filter(r => r['Tipo'] === 'Valoración' && Number(r['Estrellas']) > 0);
  const media = val.length ? Math.round(val.reduce((a, r) => a + Number(r['Estrellas']), 0) / val.length * 10) / 10 : 0;
  return { ok: true, media: media, valoraciones: val.length, nuevos: filas.filter(r => r['Estado'] === 'Nuevo').length,
    lista: filas.slice(0, 150).map(r => ({ id: r['ID'], fecha: fmtFecha_(r['Fecha'], true), tipo: r['Tipo'], estrellas: Number(r['Estrellas']) || 0,
      texto: r['Texto'], nombre: r['Nombre'], contacto: r['Contacto'], rfc: r['RFC'], estado: r['Estado'], issue: r['Issue'] })) };
}

/** Validar (→ prepara el issue de GitHub), descartar o marcar hecho. Devuelve el enlace para crear el issue. */
function panelComentarioEstado(k, id, estado) {
  if (!esPanel_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  if (['Validado', 'Descartado', 'Hecho', 'Nuevo'].indexOf(estado) < 0) return { ok: false, error: 'Estado no válido.' };
  const sh = hojaComent_();
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) !== String(id)) continue;
    const r = objeto_(COL_COMENT, v[i]);
    const cambios = { 'Estado': estado };
    let url = '';
    if (estado === 'Validado') {
      const titulo = '[' + r['Tipo'] + '] ' + String(r['Texto']).replace(/\s+/g, ' ').slice(0, 70);
      const cuerpo = '**' + r['Tipo'] + '** recibido desde la app (' + r['ID'] + ', ' + fmtFecha_(r['Fecha'], true) + ')\n\n' + r['Texto'] +
        (r['Estrellas'] ? '\n\nValoración: ' + r['Estrellas'] + '/5' : '');
      const etiqueta = r['Tipo'] === 'Error' ? 'bug' : 'enhancement';
      url = 'https://github.com/' + REPO_GITHUB_ + '/issues/new?title=' + encodeURIComponent(titulo) + '&body=' + encodeURIComponent(cuerpo) + '&labels=' + etiqueta;
      cambios['Issue'] = url;
    }
    actualizarFila_(sh, COL_COMENT, i + 1, cambios);
    return { ok: true, url: url };
  }
  return { ok: false, error: 'No encuentro el comentario ' + id + '.' };
}

/* ============================ CAJA: PAGOS Y PEDIDOS ============================ */

const COL_PAGOPROV = ['ID', 'Fecha solicitud', 'Proveedor', 'Correo proveedor', 'Concepto', 'Importe', 'Fecha límite', 'Adjunto',
  'Solicitado por', 'Estado', 'Fecha pago', 'Comprobante', 'Correo al proveedor', 'Tipo', 'Validado banco', 'Referencia banco', 'Cuenta destino', 'Correo solicitud'];
const TIPOS_PAGO_ = ['Proveedor', 'Compra de pedido'];
const COL_PEDIDOS = ['ID', 'Fecha', 'Proveedor', 'Producto', 'Cantidad', 'Notas', 'Solicitado por', 'Estado', 'Fecha pedido', 'Fecha recibido', 'Recibido por'];
function hojaPagoProv_() { return asegurarCols_(hojaCon_('Pagos proveedores', COL_PAGOPROV), COL_PAGOPROV); }
function hojaPedidos_() { return asegurarCols_(hojaCon_('Pedidos', COL_PEDIDOS), COL_PEDIDOS); }
/** Añade a la cabecera las columnas nuevas que falten (hojas creadas con una versión anterior). */
const COLS_VISTAS_ = new Map();   // por ejecución: la cabecera de cada pestaña se comprueba una sola vez
function asegurarCols_(sh, cols) {
  if ((COLS_VISTAS_.get(sh) || 0) >= cols.length) return sh;
  const n = sh.getLastColumn();
  if (n < cols.length) sh.getRange(1, n + 1, 1, cols.length - n).setValues([cols.slice(n)]).setFontWeight('bold').setBackground('#1f4e5f').setFontColor('#ffffff');
  COLS_VISTAS_.set(sh, cols.length);
  return sh;
}

function claveCaja_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('CLAVE_CAJA');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); props.setProperty('CLAVE_CAJA', k); }
  return k;
}
function esCaja_(k) { return !!k && String(k) === claveCaja_(); }
function esCajaODuena_(k) { return esCaja_(k) || esDuena_(k); }

/** Enlace para instalar la app con la pestaña de Caja en el móvil de la cajera (abrir una sola vez). */
function enlaceAppCaja() {
  const u = String(cfg_().URL_APP || 'https://brenndhl.github.io/EL-PERMACHAN/') + '#k=' + claveCaja_() + '&r=caja';
  Logger.log('App de la cajera (abrir una vez en su móvil): ' + u);
  return u;
}
function cambiarClaveCaja() { PropertiesService.getScriptProperties().deleteProperty('CLAVE_CAJA'); return enlaceAppCaja(); }

function guardarAdjuntoCaja_(archivo, nombre) {
  if (!archivo || !archivo.base64) return '';
  return guardarArchivo_(archivo, nombre);
}

/** Datos de Caja: pagos y pedidos (pendientes primero). */
function cajaDatos(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  // Arreglos únicos (ya aplicados casi siempre) antes de leer, para no leer datos de antes del arreglo.
  try { correccionesCaja_(); } catch (err) { Logger.log(err); }
  try { unirProveedoresConocidos_(); } catch (err) { Logger.log(err); }
  return conMemo_(() => cajaDatosLeer_(k));
}
function cajaDatosLeer_(k) {
  let baseProv = [];
  try { baseProv = proveedoresBase_(); } catch (err) { Logger.log(err); }
  const pagos = leerTabla_(hojaPagoProv_()).filter(r => r['ID']).reverse().slice(0, 150).map(r => ({
    nombre: provConTipo_(r['Proveedor'], baseProv), id: r['ID'], por: r['Solicitado por'], tipo: r['Tipo'] || 'Proveedor', fecha: fmtFecha_(r['Fecha solicitud'], true), proveedor: r['Proveedor'], correo: r['Correo proveedor'], concepto: r['Concepto'],
    importe: Number(r['Importe']) || 0, limite: fmtFecha_(r['Fecha límite']), adjunto: !!r['Adjunto'], estado: r['Estado'],
    pagado: fmtFecha_(r['Fecha pago'], true), comprobante: !!r['Comprobante'], aviso: r['Correo al proveedor'], banco: r['Validado banco'] instanceof Date }));
  const pedidos = leerTabla_(hojaPedidos_()).filter(r => r['ID']).reverse().slice(0, 300).map(r => ({
    id: r['ID'], por: r['Solicitado por'], fecha: fmtFecha_(r['Fecha'], true), proveedor: r['Proveedor'], producto: r['Producto'], cantidad: r['Cantidad'],
    notas: r['Notas'], estado: r['Estado'], pedido: fmtFecha_(r['Fecha pedido'], true), recibido: fmtFecha_(r['Fecha recibido'], true), recibidoPor: r['Recibido por'] || '' }));
  // Proveedores: primero la lista de la pestaña Proveedores (nombre bien escrito + correo), luego los que solo salen en pagos/pedidos.
  const proveedores = {}, nombres = {};
  const anadir = (nombre, correo, pisar) => {
    const c = claveNombre_(nombre); if (!c) return;
    if (!nombres[c]) { nombres[c] = String(nombre).trim(); proveedores[nombres[c]] = ''; }
    if (correo && (pisar || !proveedores[nombres[c]])) proveedores[nombres[c]] = String(correo);
  };
  try { proveedoresBase_().forEach(p => anadir(p.nombre, p.correo, true)); } catch (err) { Logger.log(err); }
  leerTabla_(hojaPagoProv_()).forEach(r => anadir(r['Proveedor'], r['Correo proveedor'], false));
  leerTabla_(hojaPedidos_()).forEach(r => anadir(r['Proveedor'], '', false));
  let transf = {};
  try { transf = transfPorDia_(); } catch (err) { Logger.log(err); }
  let cortes = { lista: [], mes: null };
  try { cortes = cortesDatos_(); } catch (err) { Logger.log(err); }
  const hoyYmd = ymd_(new Date());
  const corteHoy = diaCerrado_(hoyYmd) || (cortes.lista || []).some(c => c.fecha === hoyYmd);   // cerrado: no se avisa de que falta
  return { ok: true, duena: esDuena_(k), pagos: pagos, pedidos: pedidos, cortes: cortes, corteHoy: corteHoy, horaCorte: HORA_AVISO_CORTE_, hoy: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    hoyMx: hoyMx_(), transfPorDia: transf, provLista: provListaMenu_(), proveedores: Object.keys(proveedores).sort((a, b) => a.localeCompare(b, 'es')).map(p => [p, proveedores[p]]) };
}

/** «Nombre [TIPO]» para distinguir en los menús (sin corchetes si el tipo es «Otro»). */
function etiquetaProv_(nombre, tipo) { return tipo && tipo !== 'Otro' ? nombre + ' [' + String(tipo).toUpperCase() + ']' : nombre; }

/** Proveedores de la pestaña Proveedores para el menú desplegable de pagos: [[nombre, correo, etiqueta], …] */
function provListaMenu_() {
  try { unirProveedoresConocidos_(); } catch (e) { Logger.log(e); }
  try { return proveedoresBase_().sort((a, b) => a.nombre.localeCompare(b.nombre, 'es')).map(p => [p.nombre, p.correo, etiquetaProv_(p.nombre, p.tipo)]); }
  catch (e) { Logger.log(e); return []; }
}

/** La cajera pide un pago a proveedor. p = {proveedor, correo, concepto, importe, limite:'yyyy-mm-dd', adjunto:{base64,tipo}, confirmado: true si ya revisó un importe alto} */
function cajaNuevoPago(k, p) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  p = p || {};
  const quien = quienCaja_(k, p.cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  const prov = nombreProveedor_(String(p.proveedor || '').trim().slice(0, 100)), imp = num_(p.importe);
  if (prov.length < 2) return { ok: false, error: 'Escribe el proveedor.' };
  if (!(imp > 0)) return { ok: false, error: 'Escribe el importe.' };
  if (p.correo && !emailValido_(p.correo)) return { ok: false, error: 'El correo del proveedor no es válido.' };
  const alto = pedirConfirmarImporte_(imp, p.confirmado);
  if (alto) return alto;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rep = duplicadoReciente_(hojaPagoProv_(), d => claveNombre_(d['Proveedor']) === claveNombre_(prov) && Math.abs(num_(d['Importe']) - imp) < 0.005 && String(d['Solicitado por']) === quien, 'Fecha solicitud', 3);
    if (rep) return { ok: true, id: rep, duplicado: true, mensaje: 'Ese pago ya estaba apuntado (' + rep + '): no se ha repetido.' };
    const delBanco = pagoBancoSinDueno_(imp);   // el aviso de Santander llegó antes de que la cajera lo apuntara
    if (delBanco) {
      actualizarFila_(hojaPagoProv_(), COL_PAGOPROV, delBanco.fila, { 'Proveedor': prov, 'Correo proveedor': String(p.correo || '').trim().toLowerCase(),
        'Concepto': String(p.concepto || '').trim().slice(0, 300), 'Solicitado por': quien, 'Adjunto': guardarAdjuntoCaja_(p.adjunto, 'pago_' + delBanco.id) });
      actividad_(quien, 'Pago ligado con Santander', delBanco.id + ' · ' + prov + ' · $' + imp.toFixed(2));
      return { ok: true, id: delBanco.id, mensaje: 'Ese pago ya salió de Santander: queda como pagado y validado (' + delBanco.id + ').' };
    }
    const id = sigId_('SIG_PAGOPROV', 'P-');
    const lim = fechaDe_(p.limite);
    const yaPagado = p.estado === 'Pagado';
    const tipo = TIPOS_PAGO_.indexOf(p.tipo) >= 0 ? p.tipo : (yaPagado && esCaja_(k) ? 'Compra de pedido' : 'Proveedor');
    agregarFila_(hojaPagoProv_(), COL_PAGOPROV, { 'ID': id, 'Fecha solicitud': new Date(), 'Proveedor': prov,
      'Correo proveedor': String(p.correo || '').trim().toLowerCase(), 'Concepto': String(p.concepto || '').trim().slice(0, 300), 'Importe': imp,
      'Fecha límite': lim || '', 'Adjunto': guardarAdjuntoCaja_(p.adjunto, 'pago_' + id), 'Solicitado por': quien,
      'Estado': yaPagado ? 'Pagado' : 'Pendiente', 'Fecha pago': yaPagado ? new Date() : '', 'Comprobante': '', 'Correo al proveedor': '', 'Tipo': tipo });
    actividad_(quien, yaPagado ? 'Pago registrado (ya pagado)' : 'Pago pedido', id + ' · ' + prov + ' · $' + imp.toFixed(2));
    if (!esCaja_(k) || yaPagado) return { ok: true, id: id };
    const msgId = avisarPagoNuevo_(id, quien, prov, imp, lim, p.concepto);
    if (msgId) actualizarFila_(hojaPagoProv_(), COL_PAGOPROV, hojaPagoProv_().getLastRow(), { 'Correo solicitud': msgId });
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

/** La cajera pide productos. items = [{proveedor, producto, cantidad, notas}] */
function cajaNuevoPedido(k, items, cajera, estado) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  items = (items || []).filter(it => it && String(it.producto || '').trim()).slice(0, 60);
  if (!items.length) return { ok: false, error: 'Añade al menos un producto.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaPedidos_(), ahora = new Date();
    const primero = String(items[0].producto || '').trim();
    if (items.length === 1 && duplicadoReciente_(sh, d => claveNombre_(d['Producto']) === claveNombre_(primero) && String(d['Solicitado por']) === quien, 'Fecha', 3))
      return { ok: true, n: 0, duplicado: true, mensaje: 'Ese producto ya estaba pedido hace un momento: no se ha repetido.' };
    const est = ['Pedido', 'Recibido'].indexOf(estado) >= 0 && esDuena_(k) ? estado : 'Pendiente';
    const provs = {};
    items.forEach(it => { const n = String(it.proveedor || '').trim().slice(0, 100); if (n && !(n in provs)) provs[n] = nombreProveedor_(n); });
    items.forEach(it => agregarFila_(sh, COL_PEDIDOS, { 'ID': sigId_('SIG_PEDIDO', 'D-'), 'Fecha': ahora, 'Proveedor': provs[String(it.proveedor || '').trim().slice(0, 100)] || '',
      'Producto': String(it.producto).trim().slice(0, 150), 'Cantidad': String(it.cantidad || '').trim().slice(0, 40), 'Notas': String(it.notas || '').trim().slice(0, 200),
      'Solicitado por': quien, 'Estado': est, 'Fecha pedido': est !== 'Pendiente' ? ahora : '', 'Fecha recibido': est === 'Recibido' ? ahora : '', 'Recibido por': est === 'Recibido' ? quien : '' }));
    actividad_(quien, 'Pedido', items.length + ' productos: ' + items.map(it => it.producto).join(', ').slice(0, 200));
    return { ok: true, n: items.length };
  } finally { lock.releaseLock(); }
}

/** Marcar pago hecho: sube comprobante y lo manda al proveedor. Solo la administradora. */
function panelPagoHecho(k, id, comprobante, avisar) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede marcar pagos.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaPagoProv_(), v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) !== String(id)) continue;
      const r = objeto_(COL_PAGOPROV, v[i]);
      const url = comprobante && comprobante.base64 ? guardarArchivo_(comprobante, 'comprobante_' + id) : '';
      const cambios = { 'Estado': 'Pagado', 'Fecha pago': new Date() };
      if (url) cambios['Comprobante'] = url;
      let enviado = '';
      if (avisar !== false && emailValido_(r['Correo proveedor'])) {
        const b = url ? blobDeUrl_(url, 'Comprobante_pago_' + id) : null;
        const ok = enviarCorreo_(r['Correo proveedor'], 'Comprobante de pago — ' + cfg_().NOMBRE_NEGOCIO,
          '<p>Hola, les enviamos el comprobante del pago' + (r['Concepto'] ? ' de <b>' + esc_(r['Concepto']) + '</b>' : '') +
          ' por <b>$' + (Number(r['Importe']) || 0).toFixed(2) + '</b>.</p><p>Saludos,<br>' + esc_(cfg_().NOMBRE_NEGOCIO) + '</p>', b ? [b] : []);
        enviado = ok ? 'Enviado ' + fmtFecha_(new Date(), true) : 'No se pudo enviar';
        cambios['Correo al proveedor'] = enviado;
      }
      actualizarFila_(sh, COL_PAGOPROV, i + 1, cambios);
      return { ok: true, aviso: enviado };
    }
    return { ok: false, error: 'No encuentro el pago ' + id + '.' };
  } finally { lock.releaseLock(); }
}

/** Marcar pedidos como hechos (uno o varios). Solo la administradora. */
function panelPedidosHechos(k, ids) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede marcar pedidos.' };
  ids = (ids || []).map(String);
  const sh = hojaPedidos_(), v = sh.getDataRange().getValues(), ahora = new Date();
  let n = 0;
  for (let i = 1; i < v.length; i++) if (ids.indexOf(String(v[i][0])) >= 0 && v[i][7] === 'Pendiente') {
    actualizarFila_(sh, COL_PEDIDOS, i + 1, { 'Estado': 'Pedido', 'Fecha pedido': ahora }); n++;
  }
  return { ok: true, n: n };
}

/** La cajera (o la administradora) confirma que el pedido llegó. */
function cajaRecibido(k, ids, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  ids = (ids || []).map(String);
  const sh = hojaPedidos_(), v = sh.getDataRange().getValues(), ahora = new Date();
  const nombres = [];
  for (let i = 1; i < v.length; i++) if (ids.indexOf(String(v[i][0])) >= 0 && v[i][7] !== 'Recibido') {
    const c = { 'Estado': 'Recibido', 'Fecha recibido': ahora, 'Recibido por': quien };
    if (!v[i][8]) c['Fecha pedido'] = ahora;
    actualizarFila_(sh, COL_PEDIDOS, i + 1, c); nombres.push(v[i][3]);
  }
  if (nombres.length) actividad_(quien, 'Pedido recibido', nombres.join(', ').slice(0, 250));
  return { ok: true, n: nombres.length };
}

/** La administradora marca un pago como pagado sin comprobante ni correo (p. ej. pagos antiguos). */
function panelPagoEstado(k, id, estado) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const sh = hojaPagoProv_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) {
    actualizarFila_(sh, COL_PAGOPROV, i + 1, estado === 'Pendiente' ? { 'Estado': 'Pendiente', 'Fecha pago': '' } : { 'Estado': 'Pagado', 'Fecha pago': new Date() });
    return { ok: true };
  }
  return { ok: false, error: 'No encuentro el pago.' };
}

/** Ver adjunto o comprobante de un pago. */
function cajaArchivo(k, id, cual) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const r = leerTabla_(hojaPagoProv_()).filter(x => String(x['ID']) === String(id))[0];
  const b = r ? blobDeUrl_(cual === 'comprobante' ? r['Comprobante'] : r['Adjunto'], (cual === 'comprobante' ? 'Comprobante_' : 'Adjunto_') + id) : null;
  if (!b) return { ok: false, error: 'No hay archivo.' };
  return { ok: true, tipo: b.getContentType(), nombre: b.getName(), base64: Utilities.base64Encode(b.getBytes()) };
}

/** 9:00 diario: pagos pendientes. Lunes: pedidos pendientes de la semana. Correo a la administradora. */
function resumenCaja() {
  const pagos = leerTabla_(hojaPagoProv_()).filter(r => r['ID'] && r['Estado'] !== 'Pagado');
  const pedidos = leerTabla_(hojaPedidos_()).filter(r => r['ID'] && r['Estado'] === 'Pendiente');
  const lunes = new Date().getDay() === 1;
  let ultimoArqueo = 0;
  try { leerTabla_(hojaArqueos_()).forEach(r => { if (r['Fecha'] instanceof Date) ultimoArqueo = Math.max(ultimoArqueo, r['Fecha'].getTime()); }); } catch (err) { /* sin hoja */ }
  const tocaArqueo = lunes && Date.now() - ultimoArqueo > 5 * 86400000;
  if (!pagos.length && !(lunes && pedidos.length) && !tocaArqueo) return 'Nada pendiente';
  let html = tocaArqueo ? '<p style="font-size:16px">💳 <b>Toca comprobar el saldo de la tarjeta.</b> Mira en Santander cuánto hay y escríbelo en la app: Administración → 🧮 Cortes → «Comprobar el saldo». ' +
    'Ahora el sistema calcula <b>$' + saldoTarjeta_().total.toFixed(2) + '</b>.</p>' : '';
  if (pagos.length) html += '<h3>Pagos a proveedores pendientes (' + pagos.length + ')</h3><table border="1" cellpadding="6" style="border-collapse:collapse">' +
    pagos.map(r => '<tr><td>' + esc_(r['ID']) + '</td><td>' + esc_(provConTipo_(r['Proveedor'])) + '</td><td>' + (importeAlto_(r['Importe']) ? '⚠️ <b>Revisa:</b> ' : '') + pesos_(r['Importe']) + '</td><td>' +
      esc_(r['Concepto']) + '</td><td>' + (r['Fecha límite'] ? 'antes del ' + fmtFecha_(r['Fecha límite']) : '') + '</td></tr>').join('') + '</table>';
  if (lunes && pedidos.length) html += '<h3>Pedidos de la semana (' + pedidos.length + ')</h3><table border="1" cellpadding="6" style="border-collapse:collapse">' +
    pedidos.map(r => '<tr><td>' + esc_(r['Proveedor'] || '—') + '</td><td>' + esc_(r['Producto']) + '</td><td>' + esc_(r['Cantidad']) + '</td><td>' + esc_(r['Notas']) + '</td></tr>').join('') + '</table>';
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Caja: ' + pagos.length + ' pagos' + (lunes ? ' y ' + pedidos.length + ' pedidos' : '') + ' pendientes', html + '<p>Márcalos en la app, en Administración → Proveedores.</p>');
  return 'Resumen enviado';
}

/* ============================ COMPLEMENTOS DE PAGO ============================ */
// Cuando una factura "por definir" se marca pagada, se le pide a la contadora el complemento de pago.
// Ella lo sube igual que una factura (carpeta con el número de solicitud). El sistema lo reconoce
// (XML tipo "P"), lo manda al cliente y lo registra aquí.

const COL_COMPL = ['ID solicitud', 'RFC', 'Cliente', 'Folio ticket', 'UUID complemento', 'UUID factura', 'Monto', 'Fecha pago', 'PDF', 'XML', 'Subido', 'Enviado al cliente'];
function hojaCompl_() { return hojaCon_('Complementos', COL_COMPL); }
function complementosMap_() {
  const m = {};
  try { leerTabla_(hojaCompl_()).forEach(r => { if (r['ID solicitud']) m[String(r['ID solicitud'])] = r; }); } catch (e) { /* sin hoja */ }
  return m;
}

function procesarComplemento_(base, g, cfdi, procesadas, revisar) {
  if (Object.keys(complementosMap_()).some(k => String(complementosMap_()[k]['UUID complemento']).toUpperCase() === cfdi.uuid)) {
    return aRevisar_(g, revisar, base, 'Este complemento de pago (UUID ' + cfdi.uuid + ') ya se había subido.');
  }
  const facts = facturasMap_();
  let id = g.id || (g.carpeta ? idDeNombre_(g.carpeta.getName()) : idDeNombre_(base));
  if (!id) {
    const porUuid = Object.keys(facts).filter(k => cfdi.relacionados.indexOf(String(facts[k]['UUID']).toUpperCase()) >= 0);
    if (porUuid.length === 1) id = porUuid[0];
  }
  if (!id && cfdi.rfc) {
    // La factura original es anterior al sistema: la solicitud «por definir» más reciente de ese RFC que aún no tiene complemento.
    const compl = complementosMap_();
    const pd = leerTabla_(hoja_(HOJAS.SOLICITUDES)).filter(s => s['ID'] && normalizarRFC(s['RFC']) === cfdi.rfc && /definir/i.test(String(s['Forma de pago'] || '')) && !compl[String(s['ID'])] && s['Estado'] !== 'Rechazada')
      .sort((a, b) => (b['Fecha solicitud'] instanceof Date ? b['Fecha solicitud'].getTime() : 0) - (a['Fecha solicitud'] instanceof Date ? a['Fecha solicitud'].getTime() : 0));
    if (pd.length) id = String(pd[0]['ID']);
  }
  const f = id ? buscarSolicitud_(id) : null;
  if (!f) return aRevisar_(g, revisar, base, 'Es un complemento de pago pero no sé de qué solicitud: pon la carpeta con el número de solicitud.');
  try {   // si la contadora emitió el complemento, el pago está hecho: queda marcado como pagado (sin volver a escribirle)
    if (!pagosMap_()[String(id)]) agregarFila_(hojaPagos_(), COL_PAGOS, { 'ID': id, 'Fecha pago': cfdi.fechaPago ? new Date(cfdi.fechaPago.slice(0, 19)) : new Date(),
      'RFC': f.datos['RFC'], 'Cliente': f.datos['Nombre o razón social'], 'Folio ticket': f.datos['Folio ticket'], 'Nota': 'Complemento de pago recibido de la contadora',
      'Aviso a contadora': 'No (lo emitió ella)', 'Marcado el': new Date() });
  } catch (err) { Logger.log(err); }
  const s = f.datos;
  if (cfdi.rfc && normalizarRFC(s['RFC']) !== cfdi.rfc) {
    return aRevisar_(g, revisar, base, 'El complemento está a nombre de ' + cfdi.rfc + ' pero la solicitud ' + id + ' es de ' + s['RFC'] + '.');
  }
  const destino = subcarpeta_(procesadas, normalizarRFC(s['RFC']) || 'SIN_RFC');
  if (g.carpeta) { g.carpeta.setName(id + ' — complemento de pago'); g.carpeta.moveTo(destino); }
  else { if (g.pdf) g.pdf.moveTo(destino); if (g.xml) g.xml.moveTo(destino); }
  let enviado = false;
  const para = correoDestino_(s);
  if (emailValido_(para)) {
    const conf = cfg_(), adj = [];
    if (g.pdf) adj.push(g.pdf.getBlob().setName('Complemento_pago_' + s['Folio ticket'] + '.pdf'));
    if (g.xml) adj.push(g.xml.getBlob().setName('Complemento_pago_' + s['Folio ticket'] + '.xml'));
    enviado = enviarCorreo_(para, 'Complemento de pago — ' + conf.NOMBRE_NEGOCIO + ' — ticket ' + s['Folio ticket'],
      '<p>Hola, te enviamos el <b>complemento de pago</b> de tu factura del ticket <b>' + esc_(s['Folio ticket']) + '</b>' +
      (facts[id] && facts[id]['Serie-Folio'] ? ' (factura ' + esc_(facts[id]['Serie-Folio']) + ')' : '') + '. Lo tienes adjunto (PDF y XML) y también en la app, en <b>Mis facturas</b>.</p>' +
      '<p>Gracias por tu pago.<br>' + esc_(conf.NOMBRE_NEGOCIO) + '</p>', adj);
  }
  agregarFila_(hojaCompl_(), COL_COMPL, { 'ID solicitud': id, 'RFC': s['RFC'], 'Cliente': s['Nombre o razón social'], 'Folio ticket': s['Folio ticket'],
    'UUID complemento': cfdi.uuid, 'UUID factura': cfdi.relacionados.join(', '), 'Monto': Number(cfdi.montoPago) || cfdi.montoPago,
    'Fecha pago': cfdi.fechaPago ? new Date(cfdi.fechaPago.slice(0, 19)) : '', 'PDF': g.pdf ? g.pdf.getUrl() : '', 'XML': g.xml ? g.xml.getUrl() : '',
    'Subido': new Date(), 'Enviado al cliente': enviado ? 'Sí — ' + para : 'No se pudo enviar' });
  return base + ' → complemento de ' + id + (enviado ? ' enviado' : ' SIN correo');
}

/** Lunes: recuerda a la contadora los complementos que faltan (pagadas hace más de 3 días sin complemento). */
function recordarComplementos() {
  const compl = complementosMap_(), facts = facturasMap_();
  const limite = Date.now() - 3 * 86400000;
  const desde = Number(PropertiesService.getScriptProperties().getProperty('COMPL_DESDE') || 0);   // los pagos marcados antes no piden complemento
  const faltan = leerTabla_(hojaPagos_()).filter(p => p['ID'] && !compl[String(p['ID'])] && p['Marcado el'] instanceof Date && p['Marcado el'].getTime() < limite && p['Marcado el'].getTime() > desde);
  if (!faltan.length) return 'Nada pendiente';
  const tz = Session.getScriptTimeZone();
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Complementos de pago pendientes (' + faltan.length + ') — ' + cfg_().NOMBRE_NEGOCIO,
    '<p>Hola, faltan estos <b>complementos de pago</b>. Súbelos igual que las facturas: en la carpeta de siempre, dentro de una carpeta con el <b>número de solicitud</b>.</p>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>Carpeta</th><th>Cliente</th><th>RFC</th><th>Factura</th><th>Pagada el</th></tr>' +
    faltan.map(p => '<tr><td><b>' + esc_(String(p['ID']).replace(/^S-0*/, '')) + '</b></td><td>' + esc_(p['Cliente']) + '</td><td>' + esc_(p['RFC']) + '</td><td>' +
      esc_(facts[String(p['ID'])] ? facts[String(p['ID'])]['Serie-Folio'] || facts[String(p['ID'])]['UUID'] : '—') + '</td><td>' +
      (p['Fecha pago'] instanceof Date ? Utilities.formatDate(p['Fecha pago'], tz, 'dd/MM/yyyy') : '') + '</td></tr>').join('') + '</table>' +
    '<p>' + esc_(cfg_().NOMBRE_NEGOCIO) + '</p>');
  return 'Recordatorio enviado: ' + faltan.length;
}

/* ============================ CORTE DE CAJA DIARIO ============================ */
// La cajera lo llena al final del día con el cierre de la terminal Getnet (débito y crédito por separado).
// Getnet cobra una comisión (tasa de descuento) + IVA sobre cada venta con tarjeta: a la cuenta llega el NETO.
// Tasas por defecto: promedio de Getnet para restaurantes publicado por Banxico (débito 1.79 %, crédito 2.26 %).
// Cámbialas por las de vuestro contrato en la hoja Config: COMISION_DEBITO, COMISION_CREDITO (en %), IVA_COMISION (16).
// Opcional: SALDO_TARJETA_INICIAL = dinero que había en la cuenta de la tarjeta antes del primer corte.

const COL_CORTES = ['Fecha', 'Tarjeta débito', 'Tarjeta crédito', 'Tarjeta', 'Comisión Getnet', 'Neto tarjeta', 'Fondo inicial', 'Ventas totales',
  'Transferencias', 'Gastos en efectivo', 'Detalle gastos', 'Efectivo esperado', 'Efectivo contado', 'Diferencia', 'Notas', 'Foto', 'Registrado por', 'Registrado el',
  'Llegó en Santander', 'Validado el', 'Efectivo del día'];   // «Efectivo del día» solo se usa en el informe mensual de la contadora
function hojaCortes_() { return asegurarCols_(hojaCon_('Cortes de caja', COL_CORTES), COL_CORTES); }
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? Math.round(v * 100) / 100 : 0;
  let s = String(v == null ? '' : v).replace(/[^\d.,\-]/g, '');
  const c = s.lastIndexOf(','), d = s.lastIndexOf('.');
  if (c >= 0 && d >= 0) s = c > d ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');   // 8.056,86 o 8,056.86
  else if (c >= 0) s = /,\d{1,2}$/.test(s) && s.split(',').length === 2 ? s.replace(',', '.') : s.replace(/,/g, '');   // 8056,86 → decimal; 14,273 → miles
  const n = Number(s);
  return isFinite(n) ? Math.round(n * 100) / 100 : 0;
}
function r2_(n) { return Math.round(n * 100) / 100; }
function ymd_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

function tasasGetnet_() {
  const c = cfg_();
  const t = (k, d) => { const v = Number(String(c[k] == null ? '' : c[k]).replace(',', '.')); return isFinite(v) && v > 0 ? v : d; };
  return { debito: t('COMISION_DEBITO', 1.79), credito: t('COMISION_CREDITO', 2.26), iva: t('IVA_COMISION', 16) };
}
function comisionGetnet_(deb, cred) {
  const t = tasasGetnet_();
  return r2_((deb * t.debito / 100 + cred * t.credito / 100) * (1 + t.iva / 100));
}

function corteFila_(r) {
  const f = r['Fecha'] instanceof Date ? ymd_(r['Fecha']) : String(r['Fecha'] || '');
  return { fecha: f, debito: num_(r['Tarjeta débito']), credito: num_(r['Tarjeta crédito']), tarjeta: num_(r['Tarjeta']), comision: num_(r['Comisión Getnet']),
    neto: num_(r['Neto tarjeta']), fondo: num_(r['Fondo inicial']), ventas: num_(r['Ventas totales']), transf: num_(r['Transferencias']),
    gastos: num_(r['Gastos en efectivo']), detalle: r['Detalle gastos'] || '', esperado: num_(r['Efectivo esperado']),
    contado: r['Efectivo contado'] === '' ? null : num_(r['Efectivo contado']), diferencia: num_(r['Diferencia']), notas: r['Notas'] || '', foto: !!r['Foto'], por: r['Registrado por'] || '',
    registrado: fmtFecha_(r['Registrado el'], true), validado: r['Validado el'] instanceof Date, validadoEl: fmtFecha_(r['Validado el'], true),
    real: r['Validado el'] instanceof Date ? num_(r['Llegó en Santander']) : null,
    cuenta: r['Validado el'] instanceof Date ? num_(r['Llegó en Santander']) : num_(r['Neto tarjeta']) };
}

/** Guarda (o corrige) el corte de un día.
 *  c = {fecha:'yyyy-mm-dd', debito, credito, efectivo (solo para el informe de la contadora), fondo, ventas, transf, gastos, detalle, contado, notas, foto:{base64,tipo}} */
function cajaCorte(k, c) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  c = c || {};
  const quien = quienCaja_(k, c.cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  const fecha = fechaDe_(c.fecha) || new Date();
  const hoy = new Date(); hoy.setHours(23, 59, 59, 999);
  if (fecha > hoy) return { ok: false, error: 'La fecha del corte no puede ser futura.' };
  const v = { deb: num_(c.debito), cred: num_(c.credito), fondo: num_(c.fondo), ventas: num_(c.ventas), transf: num_(c.transf), gastos: num_(c.gastos), contado: num_(c.contado) };
  const tarjeta = r2_(v.deb + v.cred);
  if (!(tarjeta > 0) && !(v.ventas > 0)) return { ok: false, error: 'Escribe lo que entró con tarjeta (débito y crédito) o las ventas del día.' };
  if (v.ventas > 0 && tarjeta + v.transf > v.ventas) return { ok: false, error: 'Tarjeta + transferencias no pueden ser más que las ventas totales.' };
  const comision = comisionGetnet_(v.deb, v.cred), neto = r2_(tarjeta - comision);
  const hayEfectivo = v.ventas > 0 && String(c.contado == null ? '' : c.contado).trim() !== '';
  const esperado = v.ventas > 0 ? r2_(v.fondo + v.ventas - tarjeta - v.transf - v.gastos) : '';
  const dif = hayEfectivo ? r2_(v.contado - esperado) : '';
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaCortes_(), clave = ymd_(fecha);
    const fila = { 'Fecha': new Date(clave + 'T12:00:00'), 'Tarjeta débito': v.deb, 'Tarjeta crédito': v.cred, 'Tarjeta': tarjeta, 'Comisión Getnet': comision,
      'Neto tarjeta': neto, 'Fondo inicial': v.fondo, 'Ventas totales': v.ventas || '', 'Transferencias': v.transf, 'Gastos en efectivo': v.gastos,
      'Detalle gastos': String(c.detalle || '').trim().slice(0, 300), 'Efectivo esperado': esperado, 'Efectivo contado': hayEfectivo ? v.contado : '',
      'Diferencia': dif, 'Notas': String(c.notas || '').trim().slice(0, 300), 'Registrado por': quien, 'Registrado el': new Date(),
      'Efectivo del día': /\d/.test(String(c.efectivo == null ? '' : c.efectivo)) ? Math.max(0, num_(c.efectivo)) : '' };
    if (c.foto && c.foto.base64) fila['Foto'] = guardarArchivo_(c.foto, 'corte_' + clave);
    const vals = sh.getDataRange().getValues();
    let n = -1;
    for (let i = 1; i < vals.length; i++) if (vals[i][0] instanceof Date && ymd_(vals[i][0]) === clave) n = i + 1;
    // Un corte nuevo no pisa otro ya guardado (para corregir está «✏️ Corregir o borrar»): evita perder el del día anterior
    // si la app se quedó abierta con la fecha de ayer, y el correo repetido si se pulsa dos veces.
    if (n > 0 && !c.corregir) return { ok: false, error: 'Ya hay un corte guardado del ' + Utilities.formatDate(fila['Fecha'], Session.getScriptTimeZone(), 'dd/MM/yyyy') +
      '. Si es el de hoy, revisa la fecha; si quieres cambiarlo, usa «✏️ Corregir o borrar» en ese corte.' };
    if (n > 0) actualizarFila_(sh, COL_CORTES, n, fila); else agregarFila_(sh, COL_CORTES, fila);
    const saldo = saldoTarjeta_();
    const m = x => '$' + Number(x).toFixed(2);
    const t = tasasGetnet_();
    const filasCorreo = [['Débito', m(v.deb)], ['Crédito', m(v.cred)], ['Total tarjeta', '<b>' + m(tarjeta) + '</b>'],
      ['− Comisión Getnet + IVA', m(comision) + ' <small>(débito ' + t.debito + ' %, crédito ' + t.credito + ' %, IVA ' + t.iva + ' %)</small>'],
      ['= Llega a la cuenta', '<b>' + m(neto) + '</b>']];
    const pdia = pagosPorDia_()[clave];
    if (pdia) filasCorreo.push(['− Pagos a proveedores del día', m(pdia.total) + ' <small>(' + esc_(pdia.lista.join(', ')) + ')</small>'], ['= Queda del día', '<b>' + m(neto - pdia.total) + '</b>']);
    filasCorreo.push(['Dinero de tarjeta acumulado', '<b>' + m(saldo.total) + '</b>']);
    if (v.ventas > 0) filasCorreo.push(['Ventas totales', m(v.ventas)], ['Efectivo esperado', m(esperado)]);
    if (hayEfectivo) filasCorreo.push(['Efectivo contado', m(v.contado)], ['Diferencia', '<b style="color:' + (Math.abs(dif) < 0.5 ? '#1e6b3a' : '#b3261e') + '">' + (dif > 0 ? '+' : '') + m(dif) + '</b>']);
    if (fila['Notas']) filasCorreo.push(['Notas', esc_(fila['Notas'])]);
    enviarCorreo_(CORREO_CONTACTO_APPS_, 'Corte ' + Utilities.formatDate(fila['Fecha'], Session.getScriptTimeZone(), 'dd/MM/yyyy') + ' — tarjeta ' + m(tarjeta) + ', llegan ' + m(neto) +
      (hayEfectivo && Math.abs(dif) >= 0.5 ? ' — ' + (dif > 0 ? 'sobran ' : 'faltan ') + m(Math.abs(dif)) + ' en efectivo' : ''),
      '<table border="1" cellpadding="6" style="border-collapse:collapse">' + filasCorreo.map(r => '<tr><td>' + r[0] + '</td><td>' + r[1] + '</td></tr>').join('') + '</table>' +
      (n > 0 ? '<p>(Es una corrección de un corte que ya estaba guardado.)</p>' : ''));
    actividad_(quien, n > 0 ? 'Corte corregido' : 'Corte', clave + ' · tarjeta $' + tarjeta.toFixed(2));
    return { ok: true, tarjeta: tarjeta, comision: comision, neto: neto, pagos: pdia ? pdia.total : 0, saldo: saldo.total, esperado: esperado, diferencia: dif, corregido: n > 0 };
  } finally { lock.releaseLock(); }
}

/** Dinero de tarjeta acumulado = saldo inicial (Config) + netos de todos los cortes. */
/** Dinero de la cuenta de la tarjeta = saldo de partida (con su fecha) + lo que llega de los cortes desde esa fecha − pagos desde esa fecha.
 *  Si un corte está validado con lo que llegó de verdad a Santander, se usa esa cantidad en vez de la calculada. */
function baseTarjeta_() {
  const c = cfg_();
  const raw = String(c.SALDO_TARJETA_DESDE || '').trim();
  let desde = '2000-01-01';
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) desde = raw;
  else if (raw) { const dt = new Date(raw); if (!isNaN(dt.getTime())) desde = Utilities.formatDate(dt, hoja_(HOJAS.CONFIG).getParent().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }   // la hoja Config puede guardarlo como fecha
  // Pagos: si hay SALDO_TARJETA_PAGOS_DESDE (fecha y hora), solo cuentan los pagados DESPUÉS de ese momento
  // (los de antes ya están en el saldo de Santander que se escribió). Si no, los del día «desde» en adelante.
  // Se guarda en milisegundos (número) para que la hoja no lo convierta en fecha y pierda los segundos.
  const rp = c.SALDO_TARJETA_PAGOS_DESDE, ms = rp instanceof Date ? rp.getTime() : Number(String(rp == null ? '' : rp).trim());
  const pagosDesdeMs = String(rp == null ? '' : rp).trim() !== '' && isFinite(ms) && ms > 0 ? ms : null;
  // Transferencias de clientes (llegan a esta misma cuenta): cuentan las de SALDO_TARJETA_TRANSF_DESDE en adelante; si no está,
  // las del día siguiente a la comprobación (las de ese día ya salían en el saldo) o, sin comprobación, desde «desde».
  const rt = String(c.SALDO_TARJETA_TRANSF_DESDE || '').trim();
  let transfDesde = /^\d{4}-\d{2}-\d{2}$/.test(rt) ? rt : desde;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rt) && pagosDesdeMs !== null) { const t = new Date(pagosDesdeMs); t.setDate(t.getDate() + 1); transfDesde = ymd_(t); }
  return { monto: num_(c.SALDO_TARJETA_INICIAL), desde: desde, pagosDesdeMs: pagosDesdeMs, transfDesde: transfDesde, puesto: String(c.SALDO_TARJETA_INICIAL || '').trim() !== '' };
}
/** ¿Este pago ya sale en el saldo de partida? (para no restarlo dos veces) */
function pagoCuenta_(p, b) {
  if (b.pagosDesdeMs !== null && p.ts !== null) return p.ts > b.pagosDesdeMs;
  return p.dia >= b.desde;
}
/** Getnet deposita cada corte el siguiente día hábil (lun–vie) de madrugada. Devuelve el día del primer corte
 *  que todavía NO está en Santander hoy: los cortes de ese día en adelante se suman al saldo que se escribe hoy. */
function primerCorteSinDepositar_(hoy) {
  const d = new Date(hoy + 'T12:00:00');
  const sigHabil = x => { const n = new Date(x.getTime()); do { n.setDate(n.getDate() + 1); } while (n.getDay() === 0 || n.getDay() === 6); return ymd_(n); };
  for (let i = 0; i < 7; i++) {   // retrocede mientras el corte del día anterior aún no haya llegado
    const ant = new Date(d.getTime()); ant.setDate(ant.getDate() - 1);
    if (sigHabil(ant) > hoy) d.setDate(d.getDate() - 1); else break;
  }
  return ymd_(d);
}
function saldoTarjeta_() {
  const b = baseTarjeta_();
  const cortes = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && ymd_(r['Fecha']) >= b.desde).map(corteFila_);
  const pagos = pagosPagados_().filter(p => pagoCuenta_(p, b));
  const netos = cortes.reduce((a, c) => a + c.cuenta, 0), sp = pagos.reduce((a, p) => a + p.importe, 0);
  const prov = pagos.filter(p => p.tipo !== 'Compra de pedido').reduce((a, p) => a + p.importe, 0);
  // Transferencias de clientes que ya llegaron al banco (confirmadas, o leídas del aviso aunque nadie las apuntara)
  let tr = 0;
  try { tr = transfTodas_().filter(t => t.fecha && t.fecha >= b.transfDesde && t.estado !== 'Sin confirmar').reduce((a, t) => a + t.monto, 0); } catch (err) { Logger.log(err); }
  // Validado = lo que ya se ha visto en Santander (saldo de la comprobación, cortes validados, transferencias confirmadas
  // y pagos con aviso del banco). Por validar = cortes sin validar (lo que se calcula que llegará) − pagos sin aviso del banco.
  const cPend = cortes.filter(c => !c.validado), pPend = pagos.filter(p => !p.validado);
  const porValCortes = cPend.reduce((a, c) => a + c.cuenta, 0), porValPagos = pPend.reduce((a, p) => a + p.importe, 0);
  const total = r2_(b.monto + netos + tr - sp), porValidar = r2_(porValCortes - porValPagos);
  return { inicial: b.monto, desde: b.desde, puesto: b.puesto, netos: r2_(netos), pagos: r2_(sp), pagosProveedor: r2_(prov), pagosPedido: r2_(sp - prov),
    transferencias: r2_(tr), cortes: cortes.length, validados: cortes.filter(c => c.validado).length, total: total,
    validado: r2_(total - porValidar), porValidar: porValidar,
    porValidarCortes: { n: cPend.length, total: r2_(porValCortes) }, porValidarPagos: { n: pPend.length, total: r2_(porValPagos) } };
}

/** Pagos a proveedores ya pagados (salen de la cuenta de la tarjeta), con su día de pago. */
function pagosPagados_() {
  return leerTabla_(hojaPagoProv_()).filter(r => r['ID'] && r['Estado'] === 'Pagado')
    .map(r => ({ dia: r['Fecha pago'] instanceof Date ? ymd_(r['Fecha pago']) : (r['Fecha solicitud'] instanceof Date ? ymd_(r['Fecha solicitud']) : ''),
      ts: r['Fecha pago'] instanceof Date ? r['Fecha pago'].getTime() : null, validado: r['Validado banco'] instanceof Date,
      importe: num_(r['Importe']), proveedor: r['Proveedor'], concepto: r['Concepto'], tipo: r['Tipo'] || 'Proveedor', id: r['ID'], por: r['Solicitado por'] || '',
      pagado: fmtFecha_(r['Fecha pago'], true) }));
}
function pagosPorDia_() {
  const m = {};
  pagosPagados_().forEach(p => { if (!p.dia) return; (m[p.dia] = m[p.dia] || { total: 0, n: 0, lista: [] }); m[p.dia].total = r2_(m[p.dia].total + p.importe); m[p.dia].n++; m[p.dia].lista.push(p.proveedor + ' ' + p.importe.toFixed(2)); });
  return m;
}

/** Cortes recientes, resumen del mes y dinero de tarjeta acumulado (para Caja y para el panel). */
function cortesDatos_() {
  correccionesCaja_();
  const filas = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date).sort((a, b) => b['Fecha'].getTime() - a['Fecha'].getTime());
  const mes = ymd_(new Date()).slice(0, 7);
  const pd = pagosPorDia_();
  const conPagos = c => { const p = pd[c.fecha]; c.pagos = p ? p.total : 0; c.pagosDetalle = p ? p.lista.join(', ') : ''; c.queda = r2_(c.cuenta - c.pagos); return c; };
  const delMes = filas.filter(r => ymd_(r['Fecha']).slice(0, 7) === mes).map(corteFila_).map(conPagos);
  const sum = key => r2_(delMes.reduce((a, x) => a + (Number(x[key]) || 0), 0));
  const hoyP = pd[ymd_(new Date())];
  let arq = []; try { arq = arqueos_(); } catch (err) { arq = []; }
  return { lista: filas.slice(0, 62).map(corteFila_).map(conPagos), tasas: tasasGetnet_(), saldo: saldoTarjeta_(), pagosHoy: hoyP ? hoyP.total : 0, arqueos: arq, pagosHoyDetalle: hoyP ? hoyP.lista.join(', ') : '',
    mes: { dias: delMes.length, tarjeta: sum('tarjeta'), comision: sum('comision'), neto: sum('neto'), ventas: sum('ventas'), gastos: sum('gastos'), diferencia: sum('diferencia'),
      pagos: r2_(Object.keys(pd).filter(d => d.slice(0, 7) === mes).reduce((a, d) => a + pd[d].total, 0)) } };
}

/** Vista previa del cálculo (para la pantalla, sin guardar). */
function cajaTasas(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  return { ok: true, tasas: tasasGetnet_() };
}

function cajaCorteFoto(k, fecha) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const r = leerTabla_(hojaCortes_()).filter(x => x['Fecha'] instanceof Date && ymd_(x['Fecha']) === String(fecha))[0];
  const b = r ? blobDeUrl_(r['Foto'], 'Corte_' + fecha) : null;
  if (!b) return { ok: false, error: 'No hay foto.' };
  return { ok: true, tipo: b.getContentType(), nombre: b.getName(), base64: Utilities.base64Encode(b.getBytes()) };
}

const DIAS_CERRADO_ = [2];      // el restaurante no abre los martes (0 = domingo … 6 = sábado): esos días no se espera corte
/** Cierres de días sueltos (fiestas): no se espera corte, la web no toma reservas y avisa del cierre. */
const FECHAS_CERRADO_ = ['2026-12-24', '2026-12-25', '2027-01-01'];
/** f = 'yyyy-mm-dd' */
function diaCerrado_(f) { return FECHAS_CERRADO_.indexOf(f) >= 0 || DIAS_CERRADO_.indexOf(new Date(f + 'T12:00:00Z').getUTCDay()) >= 0; }

const HORA_AVISO_CORTE_ = 17;   // 5 de la tarde (hora de México): recordatorio del corte (se cierra a las 5:30)

/** La administradora escribe cuánto hay HOY en la cuenta de la tarjeta; desde ahí se va sumando cada corte. */
const COL_ARQUEOS = ['Fecha', 'Saldo en el banco', 'Saldo según el sistema', 'Diferencia', 'Nota'];
function hojaArqueos_() { return hojaCon_('Arqueos tarjeta', COL_ARQUEOS); }

/** Cada semana la administradora escribe el saldo real de la cuenta de la tarjeta (Santander).
 *  Se compara con lo que calcula el sistema (saldo anterior + lo que llega de los cortes − pagos a proveedores),
 *  se guarda la diferencia y desde ahí se sigue contando con el saldo real. */
function panelSaldoTarjeta(k, saldoHoy, nota) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (String(saldoHoy == null ? '' : saldoHoy).trim() === '') return { ok: false, error: 'Escribe el saldo que ves en Santander.' };
  const s = num_(saldoHoy);
  const primera = !baseTarjeta_().puesto;
  const calculado = saldoTarjeta_().total;
  const dif = primera ? 0 : r2_(s - calculado);
  agregarFila_(hojaArqueos_(), COL_ARQUEOS, { 'Fecha': new Date(), 'Saldo en el banco': s, 'Saldo según el sistema': primera ? '' : calculado,
    'Diferencia': primera ? '' : dif, 'Nota': String(nota || (primera ? 'Saldo inicial' : '')).slice(0, 200) });
  // El saldo de Santander ya incluye los pagos hechos hasta ahora, pero NO los cortes que Getnet todavía no ha depositado
  // (el de hoy, y en fin de semana también el del viernes): esos se siguen sumando.
  setConfig_('SALDO_TARJETA_INICIAL', s); setConfig_('SALDO_TARJETA_DESDE', primerCorteSinDepositar_(ymd_(new Date())));
  setConfig_('SALDO_TARJETA_PAGOS_DESDE', Date.now()); setConfig_('SALDO_TARJETA_TRANSF_DESDE', '');
  return { ok: true, primera: primera, real: s, calculado: calculado, diferencia: dif, saldo: saldoTarjeta_().total, historial: arqueos_() };
}

/** Saldo inicial con fecha: lo que había en la cuenta de la tarjeta al EMPEZAR ese día. */
function panelSaldoInicial(k, monto, fecha) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (String(monto == null ? '' : monto).trim() === '') return { ok: false, error: 'Escribe el saldo inicial.' };
  const f = fechaDe_(fecha);
  if (!f) return { ok: false, error: 'Elige la fecha.' };
  const s = num_(monto), d = ymd_(f);
  setConfig_('SALDO_TARJETA_INICIAL', s); setConfig_('SALDO_TARJETA_DESDE', d); setConfig_('SALDO_TARJETA_PAGOS_DESDE', ''); setConfig_('SALDO_TARJETA_TRANSF_DESDE', '');
  agregarFila_(hojaArqueos_(), COL_ARQUEOS, { 'Fecha': new Date(d + 'T08:00:00'), 'Saldo en el banco': s, 'Saldo según el sistema': '', 'Diferencia': '', 'Nota': 'Saldo inicial al empezar el ' + fmtFecha_(f) });
  return { ok: true, saldo: saldoTarjeta_() };
}

/** La administradora confirma lo que llegó de verdad a Santander por un corte (p. ej. la cajera escribió 14,237 y llegaron 14,273). */
function panelValidarCorte(k, fecha, real) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (String(real == null ? '' : real).trim() === '') return { ok: false, error: 'Escribe lo que llegó a Santander.' };
  const sh = hojaCortes_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] instanceof Date && ymd_(v[i][0]) === String(fecha)) {
    actualizarFila_(sh, COL_CORTES, i + 1, { 'Llegó en Santander': num_(real), 'Validado el': new Date() });
    const c = corteFila_(objeto_(COL_CORTES, sh.getRange(i + 1, 1, 1, COL_CORTES.length).getValues()[0]));
    return { ok: true, estimado: c.neto, real: c.real, diferencia: r2_(c.real - c.neto), saldo: saldoTarjeta_().total };
  }
  return { ok: false, error: 'No encuentro el corte de ese día.' };
}

/** Deshacer la validación de un corte (vuelve a contar lo que calculó la caja). */
function panelQuitarValidacion(k, fecha) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const sh = hojaCortes_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] instanceof Date && ymd_(v[i][0]) === String(fecha)) {
    actualizarFila_(sh, COL_CORTES, i + 1, { 'Llegó en Santander': '', 'Validado el': '' });
    return { ok: true, saldo: saldoTarjeta_().total };
  }
  return { ok: false, error: 'No encuentro el corte de ese día.' };
}

function panelPagoTipo(k, id, tipo) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (TIPOS_PAGO_.indexOf(tipo) < 0) return { ok: false, error: 'Tipo no válido.' };
  const sh = hojaPagoProv_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) { actualizarFila_(sh, COL_PAGOPROV, i + 1, { 'Tipo': tipo }); return { ok: true }; }
  return { ok: false, error: 'No encuentro el pago.' };
}

/** Informe de la cuenta de la tarjeta: desde el saldo de partida, cortes (validados o no), pagos a proveedores, compras de pedidos y comprobaciones. */
/** Informe de la cuenta de la tarjeta. f = {desde, hasta} ('yyyy-mm-dd', opcionales): sin fechas, desde el saldo inicial hasta hoy.
 *  El «Dinero en la tarjeta» siempre es el total acumulado; las tablas y el resumen del periodo usan solo las fechas elegidas. */
function informeCaja(k, f) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };   // también lo ve la cajera (app de caja)
  correccionesCaja_();
  const s = saldoTarjeta_(), hoy = ymd_(new Date());
  f = f || {};
  const ok = x => /^\d{4}-\d{2}-\d{2}$/.test(String(x || ''));
  let desde = ok(f.desde) ? String(f.desde) : s.desde, hasta = ok(f.hasta) ? String(f.hasta) : hoy;
  if (desde > hasta) { const t = desde; desde = hasta; hasta = t; }
  const enRango = d => d && d >= desde && d <= hasta;
  const cortes = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && enRango(ymd_(r['Fecha'])))
    .sort((a, b) => a['Fecha'].getTime() - b['Fecha'].getTime()).map(corteFila_);
  const pagos = pagosPagados_().filter(p => enRango(p.dia)).sort((a, b) => (a.dia < b.dia ? -1 : a.dia > b.dia ? 1 : 0));
  const sum = (l, fn) => r2_(l.reduce((a, x) => a + (Number(fn(x)) || 0), 0));
  const pProv = sum(pagos.filter(p => p.tipo !== 'Compra de pedido'), p => p.importe), pPed = sum(pagos.filter(p => p.tipo === 'Compra de pedido'), p => p.importe);
  const entro = sum(cortes, c => c.cuenta);
  let transfs = [];
  try { transfs = transfTodas_().filter(t => enRango(t.fecha) && t.estado !== 'Sin confirmar'); } catch (err) { Logger.log(err); }
  const tr = sum(transfs, t => t.monto);
  const periodo = { desde: desde, hasta: hasta, completo: desde === s.desde && hasta === hoy, cortes: cortes.length, validados: cortes.filter(c => c.validado).length,
    tarjeta: sum(cortes, c => c.tarjeta), comision: sum(cortes, c => c.comision), entro: entro, pagosProveedor: pProv, pagosPedido: pPed, pagos: r2_(pProv + pPed),
    transferencias: tr, nTransferencias: transfs.length, recibido: r2_(entro + tr), nPagos: pagos.length,
    resultado: r2_(entro + tr - pProv - pPed) };
  const pend = leerTabla_(hojaPagoProv_()).filter(r => r['ID'] && r['Estado'] !== 'Pagado');
  const ped = leerTabla_(hojaPedidos_()).filter(r => r['ID']);
  return { ok: true, saldo: s, periodo: periodo, desde: desde, hasta: hasta, cortes: cortes, pagos: pagos, arqueos: arqueos_(),
    pendientes: { n: pend.length, total: r2_(pend.reduce((a, r) => a + num_(r['Importe']), 0)) },
    pedidos: { porPedir: ped.filter(r => r['Estado'] === 'Pendiente').length, enCamino: ped.filter(r => r['Estado'] === 'Pedido').length, recibidos: ped.filter(r => r['Estado'] === 'Recibido').length },
    hoy: hoy };
}

function arqueos_() {
  return leerTabla_(hojaArqueos_()).filter(r => r['Fecha'] instanceof Date).reverse().slice(0, 12).map(r => ({
    fecha: fmtFecha_(r['Fecha']), real: num_(r['Saldo en el banco']), calculado: r['Saldo según el sistema'] === '' ? null : num_(r['Saldo según el sistema']),
    diferencia: r['Diferencia'] === '' ? null : num_(r['Diferencia']), nota: r['Nota'] || '' }));
}

/** Comisiones de vuestro contrato Getnet (en %). */
function panelTasas(k, debito, credito) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const d = num_(debito), c = num_(credito);
  if (!(d > 0 && d < 10 && c > 0 && c < 10)) return { ok: false, error: 'Escribe los porcentajes, por ejemplo 1.65 y 2.20.' };
  setConfig_('COMISION_DEBITO', d); setConfig_('COMISION_CREDITO', c);
  return { ok: true, tasas: tasasGetnet_() };
}

/** 17:00 (México): si todavía no hay corte de hoy, avisa a las cajeras por correo. En la app también sale el aviso. */
function recordatorioCorte() {
  correccionesCaja_();
  const hoy = ymd_(new Date());
  if (diaCerrado_(hoy)) return 'Hoy está cerrado';
  if (leerTabla_(hojaCortes_()).some(r => r['Fecha'] instanceof Date && ymd_(r['Fecha']) === hoy)) return 'Ya hay corte';
  const correos = leerTabla_(hojaCajeras_()).filter(r => r['Activa'] !== 'No' && emailValido_(r['Correo'])).map(r => r['Correo']);
  if (!correos.length) return 'Sin correos de cajeras';
  const app = String(cfg_().URL_APP || 'https://brenndhl.github.io/EL-PERMACHAN/');
  enviarCorreo_(correos.join(','), '⏰ Hora del corte de caja — ' + cfg_().NOMBRE_NEGOCIO,
    '<p style="font-size:18px">Hola, ya casi cerramos. Antes de irte haz el <b>corte del día</b>:</p>' +
    '<ol style="font-size:17px"><li>Saca el cierre de la terminal Getnet.</li><li>Abre la app → <b>Caja</b> → <b>🧮 Corte</b>.</li>' +
    '<li>Escribe lo de <b>débito</b> y lo de <b>crédito</b> y pulsa <b>Guardar corte</b>.</li></ol>' +
    '<p style="text-align:center;margin:22px 0"><a href="' + esc_(app) + '" style="background:#141110;color:#f3ead6;text-decoration:none;font-weight:bold;font-size:18px;padding:14px 26px;border-radius:10px">Abrir la app</a></p>');
  return 'Aviso enviado';
}

/** Enlace para que la administradora vea la app de la cajera (sin código de cajera). */
function panelUrlCaja(k) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  return { ok: true, url: urlWeb_() + '?k=' + encodeURIComponent(k) + '&v=caja' };
}

/** Enlace para que la administradora vea la app de clientes tal como la ve un cliente. */
function panelUrlClientes(k) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  return { ok: true, url: String(cfg_().URL_APP || 'https://brenndhl.github.io/EL-PERMACHAN/') + '?app=cliente' };
}

/* ============================ CAJA: CONSULTAR RFC ============================ */

/** La cajera consulta si un RFC es de persona física o moral y si ya es cliente. */
function cajaConsultarRFC(k, texto) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const rfc = normalizarRFC(texto);
  if (!rfc) return { ok: false, error: 'Escribe un RFC.' };
  const valido = rfcValido(rfc);
  const tipo = rfc.length === 12 ? 'Moral' : rfc.length === 13 ? 'Física' : '';
  const c = valido ? clienteCompleto_(rfc) : null;
  const d = c ? c.datos : null;
  const reg = d ? REGIMENES.filter(x => x[0] === String(d['Régimen fiscal']))[0] : null;
  return { ok: true, rfc: rfc, valido: valido, tipo: tipo, caracteres: rfc.length, generico: rfc === 'XAXX010101000' || rfc === 'XEXX010101000',
    cliente: d ? { nombre: d['Nombre o razón social'], cp: String(d['CP fiscal'] || ''), regimen: reg ? reg[0] + ' — ' + reg[1] : String(d['Régimen fiscal'] || '—'),
      constancia: !!d['Constancia'], csfVencida: csfVencida_(d) } : null };
}

/** Manda a elpermachan@gmail.com el enlace de la app con TU acceso de administradora (para tu móvil). */
function enviarEnlaceDuena() {
  const u = String(cfg_().URL_APP || 'https://brenndhl.github.io/EL-PERMACHAN/') + '#k=' + claveDuena_();
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Tu acceso de administradora a la app — ' + cfg_().NOMBRE_NEGOCIO,
    '<p>Abre este enlace <b>una vez en tu móvil</b> (no lo reenvíes a nadie). En Administración verás también <b>Pagos, pedidos y cortes</b>:</p>' +
    '<p style="font-size:16px"><a href="' + esc_(u) + '">' + esc_(u) + '</a></p>');
  return 'Enviado a ' + CORREO_CONTACTO_APPS_;
}

/** Manda a elpermachan@gmail.com el enlace de la app de la cajera (para reenviárselo por WhatsApp). */
function enviarEnlaceCaja() {
  const u = enlaceAppCaja();
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Enlace de la app para la cajera — ' + cfg_().NOMBRE_NEGOCIO,
    '<p>Este es el enlace de la cajera. Mándaselo por WhatsApp y que lo abra <b>una sola vez en su móvil</b> (luego que instale la app desde ahí):</p>' +
    '<p style="font-size:16px"><a href="' + esc_(u) + '">' + esc_(u) + '</a></p>' +
    '<p>En su móvil la última pestaña se llamará <b>🧾 Caja</b>: pagos a proveedores, pedidos, corte del día y consultar RFC.</p>' +
    '<p>Si algún día se reenvía por error, ejecuta <i>cambiarClaveCaja</i> y el enlace viejo deja de funcionar.</p>');
  return 'Enlace enviado a ' + CORREO_CONTACTO_APPS_;
}

/* ============================ CAJERAS ============================ */
// Cada cajera tiene su código de 4 cifras. Lo escribe una vez en su móvil y así queda registrado
// quién pide cada pago, cada pedido y cada corte. La administradora las da de alta en el panel.

const COL_CAJERAS = ['Código', 'Nombre', 'Activa', 'Alta', 'Último uso', 'Correo'];
const COL_ACTIV = ['Fecha', 'Cajera', 'Acción', 'Detalle'];
function hojaCajeras_() { return asegurarCols_(hojaCon_('Cajeras', COL_CAJERAS), COL_CAJERAS); }
function hojaActiv_() { return hojaCon_('Actividad caja', COL_ACTIV); }

function cajeraPorCodigo_(codigo) {
  codigo = String(codigo || '').replace(/\D/g, '');
  if (!codigo) return null;
  const sh = hojaCajeras_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).replace(/\D/g, '') === codigo && v[i][2] !== 'No') return { fila: i + 1, nombre: String(v[i][1]) };
  return null;
}

/** Nombre de quien hace la acción: la cajera por su código, o "Administración" si es la dueña. */
function quienCaja_(k, codigo) {
  const c = cajeraPorCodigo_(codigo);
  if (c) { try { hojaCajeras_().getRange(c.fila, 5).setValue(new Date()); } catch (e) { /* sin fecha */ } return c.nombre; }
  return esDuena_(k) ? 'Administración' : '';
}

function actividad_(quien, accion, detalle) {
  try { agregarFila_(hojaActiv_(), COL_ACTIV, { 'Fecha': new Date(), 'Cajera': quien, 'Acción': accion, 'Detalle': String(detalle || '').slice(0, 300) }); } catch (e) { Logger.log(e); }
}

/** La cajera escribe su código en el móvil. */
function cajaEntrar(k, codigo) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const cache = CacheService.getScriptCache(), n = Number(cache.get('cajint') || 0);
  if (n > 20) return { ok: false, error: 'Demasiados intentos. Espera 15 minutos.' };
  const c = cajeraPorCodigo_(codigo);
  if (!c) { cache.put('cajint', String(n + 1), 900); return { ok: false, error: 'Código incorrecto. Pídeselo a Brenda.' }; }
  hojaCajeras_().getRange(c.fila, 5).setValue(new Date());
  actividad_(c.nombre, 'Entró en la app', '');
  return { ok: true, nombre: c.nombre };
}

/** La cajera cierra su sesión en el móvil (queda apuntado en la actividad). */
function cajaSalir(k, codigo) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const c = cajeraPorCodigo_(codigo);
  if (c) actividad_(c.nombre, 'Cerró sesión', '');
  return { ok: true };
}

/** «Mi perfil» en la app de caja: quién está, si ya está el corte de hoy, qué hizo hoy y sus últimos cortes. */
function cajaPerfil(k, codigo) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const c = cajeraPorCodigo_(codigo);
  if (!c && !esDuena_(k)) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  const nombre = c ? c.nombre : 'Administración', hoy = ymd_(new Date());
  const hora = d => Utilities.formatDate(d, Session.getScriptTimeZone(), 'HH:mm');
  const deHoy = leerTabla_(hojaActiv_()).filter(a => a['Cajera'] === nombre && a['Fecha'] instanceof Date && ymd_(a['Fecha']) === hoy);
  const entradas = deHoy.filter(a => a['Acción'] === 'Entró en la app');
  const cortes = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date);
  const ch = cortes.filter(r => ymd_(r['Fecha']) === hoy)[0];
  return { ok: true, nombre: nombre, entro: entradas.length ? hora(entradas[entradas.length - 1]['Fecha']) : '',
    cerradoHoy: diaCerrado_(hoy),
    corteHoy: ch ? { por: String(ch['Registrado por'] || ''), mio: ch['Registrado por'] === nombre, hora: ch['Registrado el'] instanceof Date ? hora(ch['Registrado el']) : '', tarjeta: num_(ch['Tarjeta']) } : null,
    hoy: deHoy.filter(a => ['Entró en la app', 'Cerró sesión'].indexOf(a['Acción']) < 0).reverse().slice(0, 30)
      .map(a => ({ hora: hora(a['Fecha']), accion: a['Acción'], detalle: a['Detalle'] })),
    misCortes: cortes.filter(r => r['Registrado por'] === nombre).sort((a, b) => b['Fecha'] - a['Fecha']).slice(0, 7)
      .map(r => ({ fecha: fmtFecha_(r['Fecha']), tarjeta: num_(r['Tarjeta']) })) };
}

/** Panel: cajeras, qué ha hecho cada una (últimos 30 días) y actividad reciente. */
function panelCajeras(k) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const hace30 = Date.now() - 30 * 86400000;
  const act = leerTabla_(hojaActiv_()).filter(r => r['Fecha'] instanceof Date);
  const cajeras = leerTabla_(hojaCajeras_()).filter(r => r['Nombre']).map(r => {
    const suyas = act.filter(a => a['Cajera'] === r['Nombre'] && a['Fecha'].getTime() > hace30);
    const cuenta = t => suyas.filter(a => String(a['Acción']).indexOf(t) === 0).length;
    return { codigo: String(r['Código']), nombre: r['Nombre'], correo: r['Correo'] || '', activa: r['Activa'] !== 'No', alta: fmtFecha_(r['Alta']), ultimo: fmtFecha_(r['Último uso'], true),
      pagos: cuenta('Pago'), pedidos: cuenta('Pedido') - cuenta('Pedido recibido'), recibidos: cuenta('Pedido recibido'), cortes: cuenta('Corte'), entradas: cuenta('Entró') };
  });
  return { ok: true, cajeras: cajeras, actividad: act.slice(-80).reverse().map(a => ({ fecha: fmtFecha_(a['Fecha'], true), cajera: a['Cajera'], accion: a['Acción'], detalle: a['Detalle'] })) };
}

/** Alta o edición de una cajera. c = {codigo? (si se edita), nombre, activa} */
function panelCajeraGuardar(k, c) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  c = c || {};
  const nombre = String(c.nombre || '').trim().slice(0, 60);
  if (nombre.length < 2) return { ok: false, error: 'Escribe el nombre de la cajera.' };
  const correo = String(c.correo || '').trim().toLowerCase();
  if (correo && !emailValido_(correo)) return { ok: false, error: 'El correo no es válido.' };
  const sh = hojaCajeras_(), v = sh.getDataRange().getValues();
  if (c.codigo) {
    for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(c.codigo)) {
      sh.getRange(i + 1, 2, 1, 2).setValues([[nombre, c.activa === false ? 'No' : 'Sí']]);
      if (c.correo !== undefined) sh.getRange(i + 1, 6).setValue(correo);
      return { ok: true, codigo: String(c.codigo), mensaje: 'Guardado.' };
    }
    return { ok: false, error: 'No encuentro esa cajera.' };
  }
  const usados = v.slice(1).map(r => String(r[0]));
  let codigo;
  do { codigo = String(Math.floor(1000 + Math.random() * 9000)); } while (usados.indexOf(codigo) >= 0);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([["'" + codigo, nombre, 'Sí', new Date(), '', correo]]);
  return { ok: true, codigo: codigo, mensaje: nombre + ' dada de alta. Su código es ' + codigo + '.' };
}

/* ============================ FACTURAS POR CORREO DE LA CONTADORA ============================ */
// La contadora manda al final del día un correo a elpermachan@gmail.com con los PDF y XML (o un ZIP).
// Cada 30 minutos el sistema lee esos correos, guarda los archivos en la carpeta de facturas y los procesa
// igual que si ella los hubiera subido: se los manda al cliente y aparecen en «Mis facturas».

const ETIQUETA_IMPORTADO_ = 'Fact_Clientes';   // antes «EP facturas importadas»; ver Etiquetas.gs

function remitentesContadora_() {
  const l = listaCorreos_([cfg_().CORREO_CONTADORA, 'jovhys@hotmail.com', cfg_().CORREOS_FACTURAS_EXTRA].join(','));
  return l.filter((x, i) => l.indexOf(x) === i);
}

function importarCorreosContadora() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 'Ocupado';
  let guardados = 0, correos = 0;
  try {
    const etiqueta = GmailApp.getUserLabelByName(ETIQUETA_IMPORTADO_) || GmailApp.createLabel(ETIQUETA_IMPORTADO_);
    // Ojo: la contadora casi siempre RESPONDE al aviso «Nueva solicitud de factura» con el PDF y el XML, así que
    // esos hilos hay que leerlos también (del 11 al 14/12 se excluían y sus facturas no llegaban al cliente).
    // De esos hilos solo se leen los mensajes de la contadora, y no se les pone Fact_Clientes (son Solicitud_Factura):
    // la lista MSG_IMPORTADOS evita leer dos veces el mismo mensaje.
    const remitentes = remitentesContadora_();
    const q = '(' + remitentes.map(c => 'from:' + c).join(' OR ') + ') {filename:pdf filename:xml filename:zip} newer_than:10d -subject:"' + ASUNTO_PAPEL_ + '" -label:"' + ETIQUETA_IMPORTADO_ + '"';   // las de papel son de proveedores
    const props = PropertiesService.getScriptProperties();
    const hechos = JSON.parse(props.getProperty('MSG_IMPORTADOS') || '[]');
    const carpeta = carpetaSubida_();
    GmailApp.search(q, 0, 30).forEach(hilo => {
      hilo.getMessages().forEach(m => {
        if (hechos.indexOf(m.getId()) >= 0) return;
        const de = String(m.getFrom() || '').toLowerCase();
        if (!remitentes.some(c => de.indexOf(c) >= 0)) return;   // el aviso de la app (ticket, constancia) no es factura
        const archivos = [];
        m.getAttachments({ includeInlineImages: false }).forEach(a => {
          const n = String(a.getName() || '').toLowerCase();
          if (/\.zip$/.test(n)) { try { Utilities.unzip(a.copyBlob()).forEach(b => archivos.push(b)); } catch (err) { Logger.log('ZIP ' + n + ': ' + err); } }
          else if (/\.(pdf|xml)$/.test(n)) archivos.push(a.copyBlob());
        });
        emparejarYGuardar_(archivos, carpeta, m.getId()).forEach(() => guardados++);
        hechos.push(m.getId()); correos++;
      });
      if (!/nueva solicitud de factura|hacer complemento de pago/i.test(hilo.getFirstMessageSubject())) hilo.addLabel(etiqueta);
    });
    props.setProperty('MSG_IMPORTADOS', JSON.stringify(hechos.slice(-400)));
  } finally { lock.releaseLock(); }
  if (!guardados) return 'Sin facturas nuevas por correo';
  const res = procesarFacturasSubidas();
  const lineas = Array.isArray(res) ? res : [String(res)];
  enviarCorreo_(CORREO_CONTACTO_APPS_, 'Facturas recibidas por correo de la contadora: ' + guardados + ' archivos',
    '<p>He leído ' + correos + ' correo(s) de la contadora y he subido sus facturas a la app. Resultado:</p><ul>' +
    lineas.map(l => '<li>' + esc_(l) + '</li>').join('') + '</ul><p>Lo que no se pudo asignar está en la carpeta <b>Revisar</b> y en el panel.</p>');
  return guardados + ' archivos importados';
}

/** Junta cada PDF con su XML (por nombre, UUID o serie-folio) y los guarda con el mismo nombre en la carpeta. */
function emparejarYGuardar_(blobs, carpeta, idMsg) {
  const xmls = [], pdfs = [];
  blobs.forEach(b => { const n = String(b.getName() || '').toLowerCase(); if (/\.xml$/.test(n)) xmls.push(b); else if (/\.pdf$/.test(n)) pdfs.push(b); });
  const usados = [], guardados = [];
  const sufijo = String(idMsg).slice(-6);
  xmls.forEach((x, i) => {
    const c = leerCFDI_(x.getDataAsString('UTF-8'));
    const base = x.getName().replace(/\.xml$/i, '');
    const claves = [base.toLowerCase(), c && c.uuid ? c.uuid.toLowerCase() : '', c && c.folio ? String(c.folio).toLowerCase() : ''].filter(String);
    let p = pdfs.filter(q => usados.indexOf(q) < 0).filter(q => { const n = q.getName().toLowerCase(); return claves.some(k => k.length >= 3 && n.indexOf(k) >= 0); })[0];
    if (!p && xmls.length === 1 && pdfs.length === 1) p = pdfs[0];
    const nombre = 'correo_' + sufijo + '_' + (c && c.uuid ? c.uuid : base).replace(/[^A-Za-z0-9_-]/g, '_');
    guardados.push(carpeta.createFile(x.setName(nombre + '.xml')));
    if (p) { usados.push(p); guardados.push(carpeta.createFile(p.setName(nombre + '.pdf'))); }
  });
  // Los PDF sin XML (constancias, otros documentos) no se suben: sin XML no se sabe de qué factura son.
  return guardados;
}

/** Ejecutar UNA vez desde el editor (pide permiso para leer Gmail): activa la lectura cada 30 minutos. */
function instalarCorreosContadora() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'importarCorreosContadora') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('importarCorreosContadora').timeBased().everyMinutes(30).create();
  return 'Activado. Remitentes: ' + remitentesContadora_().join(', ') + ' · ' + importarCorreosContadora();
}

/* ============================ INSTALACIÓN ============================ */

function instalarExtras() {
  hojaComent_(); hojaPagoProv_(); hojaPedidos_(); hojaCompl_(); hojaCortes_(); hojaCajeras_(); hojaActiv_();
  const pr = PropertiesService.getScriptProperties(); if (!pr.getProperty('COMPL_DESDE')) pr.setProperty('COMPL_DESDE', String(Date.now()));
  ['Correos extra', 'Correos quitados', 'Fecha constancia', 'Aviso CSF'].forEach(colCliente_);
  ScriptApp.getProjectTriggers().forEach(t => { if (['resumenCaja', 'recordatorioCSF', 'recordarComplementos', 'recordatorioCorte'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('resumenCaja').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('recordatorioCSF').timeBased().onMonthDay(5).atHour(11).create();
  ScriptApp.newTrigger('recordatorioCorte').timeBased().everyDays(1).atHour(HORA_AVISO_CORTE_).nearMinute(0).inTimezone('America/Mexico_City').create();
  ScriptApp.newTrigger('recordarComplementos').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(10).create();
  const txt = 'Extras instalados. Enlace de la cajera: ' + enlaceAppCaja();
  Logger.log(txt);
  return txt;
}

/* ===================== Informe de caja en PDF (para compartir) ===================== */
function informePdfBlob_(k, f) {
  const r = informeCaja(k, f);
  if (!r.ok) throw new Error(r.error || 'Sin permiso');
  const s = r.saldo, P = r.periodo, neg = String(cfg_().NOMBRE_NEGOCIO || 'El Permachan');
  const m = n => '$' + Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' MXN';
  const fb = f => { const q = String(f || '').split('-'); return q.length === 3 ? q[2] + '/' + q[1] + '/' + q[0] : String(f || ''); };
  const e = esc_;
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  const ult = (r.arqueos || []).filter(a => a.calculado !== null)[0];
  const fila = (t, v, b) => '<tr' + (b ? ' class="tot"' : '') + '><td>' + t + '</td><td class="n">' + v + '</td></tr>';
  const css = 'body{font-family:Arial,sans-serif;color:#1d1a17;font-size:11px;margin:0}h1{font-size:18px;margin:0}h2{font-size:13px;margin:16px 0 6px;border-bottom:2px solid #a8774a;padding-bottom:3px}' +
    '.cab{background:#141110;color:#f3ead6;padding:12px 14px;border-bottom:3px solid #a8774a}.cab div{font-size:10px;opacity:.85;margin-top:3px}' +
    'table{width:100%;border-collapse:collapse}td,th{padding:4px 6px;border-bottom:1px solid #e5dccb;text-align:left;vertical-align:top}th{background:#f6f1e7;font-size:10px}' +
    '.n{text-align:right;white-space:nowrap}.tot td{font-weight:bold;background:#f6f1e7;border-top:2px solid #141110}.m{color:#6b625a;font-size:9px}.ok{color:#1f7a3a}.no{color:#b3261e}.pie{margin-top:18px;font-size:9px;color:#6b625a}';
  let h = '<html><head><meta charset="utf-8"><style>' + css + '</style></head><body>' +
    '<div class="cab"><h1>Informe de caja · ' + e(neg) + '</h1><div>Cuenta de la tarjeta (Santander) del ' + fb(P.desde) + ' al ' + fb(P.hasta) + ' · generado el ' + hoy + '</div></div>' +
    '<table style="margin-top:10px;border-collapse:separate;border-spacing:6px 0"><tr>' +
      [['Dinero en la tarjeta hoy', m(s.total), '#141110'], ['Por validar', m(s.porValidar), '#b7791f'], ['Dinero recibido', m(P.recibido), '#1f7a3a'], ['Pagos hechos', m(P.pagos), '#b3261e']]
        .map(x => '<td style="border:0;border-top:4px solid ' + x[2] + ';background:#f6f1e7;padding:8px"><div class="m">' + x[0] + '</div><div style="font-size:15px;font-weight:bold">' + x[1] + '</div></td>').join('') + '</tr></table>' +
    '<h2>Resumen del periodo</h2><table>' +
    fila('Ventas con tarjeta · ' + P.cortes + ' cortes (' + P.validados + ' validados en Santander)', m(P.tarjeta)) +
    fila('− Comisión Getnet', m(P.comision)) +
    fila('+ Entró a la cuenta', m(P.entro)) +
    (P.transferencias ? fila('+ Transferencias de clientes (' + P.nTransferencias + ')', m(P.transferencias)) : '') +
    fila('− Pagos a proveedores', m(P.pagosProveedor)) +
    fila('− Compras de pedidos (tickets)', m(P.pagosPedido)) +
    fila('= Resultado del periodo', m(P.resultado), true) + '</table>' +
    '<table style="margin-top:8px">' + fila('Dinero en la tarjeta hoy según el sistema (desde el saldo inicial del ' + fb(s.desde) + ')', m(s.total), true) +
      fila('· Validado con Santander', m(s.validado)) +
      fila('· Por validar (' + s.porValidarCortes.n + ' cortes + ' + m(s.porValidarCortes.total) + ', ' + s.porValidarPagos.n + ' pagos − ' + m(s.porValidarPagos.total) + ')', m(s.porValidar)) + '</table>' +
    '<table style="margin-top:8px">' +
    fila('Última comprobación con Santander', ult ? e(ult.fecha) + ' · ' + m(ult.real) + ' · ' + (Math.abs(ult.diferencia) < 1 ? '<span class="ok">cuadró</span>' : '<span class="no">' + (ult.diferencia > 0 ? 'sobraban ' : 'faltaban ') + m(Math.abs(ult.diferencia)) + '</span>') : 'todavía no') +
    fila('Pagos pendientes de pagar', r.pendientes.n + ' · ' + m(r.pendientes.total)) +
    fila('Pedidos', r.pedidos.porPedir + ' por pedir · ' + r.pedidos.enCamino + ' en camino · ' + r.pedidos.recibidos + ' recibidos') + '</table>' +
    (P.cortes > P.validados ? '<p class="no">Hay ' + (P.cortes - P.validados) + ' cortes sin validar con Santander en este periodo: se cuentan con lo que calculó la caja.</p>' : '');
  h += '<h2>Cortes de caja</h2>' + (r.cortes.length ? '<table><tr><th>Día</th><th>Registró</th><th class="n">Débito</th><th class="n">Crédito</th><th class="n">Comisión</th><th class="n">Debe llegar</th><th class="n">Llegó (Santander)</th></tr>' +
    r.cortes.map(c => '<tr><td><b>' + fb(c.fecha) + '</b></td><td>' + e(c.por) + '<div class="m">' + e(c.registrado) + '</div></td><td class="n">' + m(c.debito) + '</td><td class="n">' + m(c.credito) + '</td><td class="n">' + m(c.comision) + '</td><td class="n">' + m(c.neto) + '</td><td class="n">' +
      (c.validado ? '<b>' + m(c.real) + '</b> <span class="ok">✔</span>' + (Math.abs(c.real - c.neto) >= 0.5 ? '<div class="no">' + (c.real > c.neto ? '+' : '−') + m(Math.abs(c.real - c.neto)) + '</div>' : '') : '<span class="m">sin validar</span>') + '</td></tr>').join('') +
    '<tr class="tot"><td colspan="6">Total que cuenta</td><td class="n">' + m(P.entro) + '</td></tr></table>' : '<p class="m">Sin cortes en este periodo.</p>');
  h += '<h2>Pagos hechos</h2>' + (r.pagos.length ? '<table><tr><th>Pagado</th><th>Tipo</th><th>Proveedor</th><th>Concepto</th><th class="n">Importe</th></tr>' +
    r.pagos.map(q => '<tr><td>' + e(String(q.pagado).slice(0, 10)) + '</td><td>' + e(q.tipo) + '</td><td><b>' + e(q.proveedor) + '</b></td><td>' + e(q.concepto || '') + (q.por ? '<div class="m">' + e(q.por) + '</div>' : '') + '</td><td class="n">' + m(q.importe) + '</td></tr>').join('') +
    '<tr><td colspan="4">Proveedores</td><td class="n">' + m(P.pagosProveedor) + '</td></tr><tr><td colspan="4">Compras de pedidos</td><td class="n">' + m(P.pagosPedido) + '</td></tr>' +
    '<tr class="tot"><td colspan="4">Total pagado</td><td class="n">' + m(P.pagos) + '</td></tr></table>' : '<p class="m">Sin pagos en este periodo.</p>');
  if ((r.arqueos || []).length) h += '<h2>Comprobaciones con Santander</h2><table><tr><th>Fecha</th><th class="n">Santander</th><th class="n">Sistema</th><th>Resultado</th></tr>' +
    r.arqueos.map(a => '<tr><td>' + e(a.fecha) + (a.nota ? '<div class="m">' + e(a.nota) + '</div>' : '') + '</td><td class="n">' + m(a.real) + '</td><td class="n">' + (a.calculado === null ? '—' : m(a.calculado)) + '</td><td>' +
      (a.diferencia === null ? 'saldo inicial' : Math.abs(a.diferencia) < 1 ? '<span class="ok">cuadra</span>' : '<span class="no">' + (a.diferencia > 0 ? 'sobran ' : 'faltan ') + m(Math.abs(a.diferencia)) + '</span>') + '</td></tr>').join('') + '</table>';
  h += '<div class="pie">Importes en pesos mexicanos. Comisiones Getnet con IVA incluido. Informe generado automáticamente por la app de ' + e(neg) + '.</div></body></html>';
  const nombre = 'Informe_caja_' + neg.replace(/[^A-Za-z0-9]+/g, '_') + '_' + P.desde + '_a_' + P.hasta + '.pdf';
  return Utilities.newBlob(h, 'text/html', 'informe.html').getAs('application/pdf').setName(nombre);
}

/** Descarga: devuelve el PDF en base64 para que el navegador lo guarde. */
function informeCajaPdf(k, f) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const b = informePdfBlob_(k, f);
  return { ok: true, nombre: b.getName(), b64: Utilities.base64Encode(b.getBytes()) };
}

/** Enviar el PDF por correo (por ejemplo al jefe). El correo lo escribe la administradora. */
function informeCajaEnviar(k, correo, nota, f) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const lista = String(correo || '').split(/[,;\s]+/).map(x => x.trim()).filter(emailValido_);
  if (!lista.length) return { ok: false, error: 'Escribe un correo válido.' };
  const b = informePdfBlob_(k, f), neg = String(cfg_().NOMBRE_NEGOCIO || 'El Permachan');
  const per = (f && f.desde && f.hasta) ? ' (' + String(f.desde).split('-').reverse().join('/') + ' – ' + String(f.hasta).split('-').reverse().join('/') + ')' : '';
  enviarCorreo_(lista.join(','), 'Informe de caja — ' + neg + per, '<div style="font-family:Arial,sans-serif;font-size:15px">' +
    '<p>Hola, te comparto el informe de caja de ' + esc_(neg) + ' (cuenta de la tarjeta, cortes y pagos). Va adjunto en PDF.</p>' +
    (nota ? '<p>' + esc_(nota) + '</p>' : '') + '<p>Saludos.</p></div>', [b]);
  return { ok: true, enviado: lista.join(', ') };
}
