/****************************************************************
 * SOLICITUDES DE FACTURA — RESTAURANTE EL PERMACHAN
 * Google Sheets + Apps Script (gratis, sin licencias).
 *
 * INSTALACIÓN (una sola vez):
 *  1. Abre la HOJA DE RESPUESTAS del formulario > Extensiones > Apps Script.
 *     (Si ya estás en el proyecto "Facturas" ligado a esa hoja, vale.)
 *  2. Sustituye TODO el contenido de Código.gs por este archivo.
 *  3. Archivo + > HTML > nombre: Index  (pega Index.html).
 *  4. Elige la función "instalar" y pulsa Ejecutar. Acepta los permisos.
 *  5. Implementar > Nueva implementación > Aplicación web
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *  6. Copia la URL de la aplicación web y pégala en Config > URL_WEB.
 ****************************************************************/

// Solo si el script NO está ligado a la hoja: pega aquí el ID de la hoja.
const ID_HOJA = '1BSbGXinC51_KlZ17PzSAojHVK7DHtEOFlhzowRWOREU';

const CONFIG_DEFECTO = {
  NOMBRE_NEGOCIO: 'Restaurante El Permachan',
  CORREOS_AVISO: 'elpermachan@gmail.com, jovhys@hotmail.com',   // separados por comas
  RESPONDER_A: 'elpermachan@gmail.com',     // a dónde responde el cliente
  CORREO_CONTADORA: '',                      // si lo rellenas, se le comparte hoja y carpeta al reinstalar
  CONCEPTO_POR_DEFECTO: 'Consumo de alimentos',
  ESTADO_HISTORICO: 'Enviada',               // estado de las solicitudes antiguas del formulario
  TAMANO_MAX_MB: '8',
  URL_WEB: '',
  TPV: '1',                                  // número de caja que va delante del folio (#1-48349)
  ID_HOJA_RESPUESTAS: ''                     // enlace o ID de la hoja de respuestas si está en otra cuenta
};

const HOJAS = { CLIENTES: 'Clientes', SOLICITUDES: 'Solicitudes', CAMBIOS: 'Cambios', CONFIG: 'Config', RESUMEN: 'Resumen' };

const COL_CLIENTES = ['RFC', 'Tipo', 'Nombre o razón social', 'CP fiscal', 'Régimen fiscal', 'Uso CFDI',
  'Email', 'Constancia', 'Revisión', 'Fecha alta', 'Última actualización', 'Origen'];
const COL_SOLICITUDES = ['ID', 'Fecha solicitud', 'RFC', 'Nombre o razón social', 'Email', 'Folio ticket', 'Forma de pago', 'Concepto', 'Uso CFDI', 'Foto ticket', 'Constancia',
  'Comentario', 'Origen', 'Estado', 'Fecha estado', 'Fecha emitida', 'Notas / motivo', 'Último aviso'];
const COL_CAMBIOS = ['Fecha', 'RFC', 'Campo', 'Valor anterior', 'Valor nuevo', 'Estado', 'Origen'];
const ESTADOS = ['Pendiente', 'Emitida', 'Enviada', 'Rechazada'];
const REVISION = ['Pendiente de revisar', 'Revisado'];

const REGIMENES = [
  ['601', 'General de Ley Personas Morales'], ['603', 'Personas Morales con Fines no Lucrativos'],
  ['605', 'Sueldos y Salarios e Ingresos Asimilados a Salarios'], ['606', 'Arrendamiento'],
  ['607', 'Régimen de Enajenación o Adquisición de Bienes'], ['608', 'Demás ingresos'],
  ['610', 'Residentes en el Extranjero sin Establecimiento Permanente en México'],
  ['611', 'Ingresos por Dividendos (socios y accionistas)'],
  ['612', 'Personas Físicas con Actividades Empresariales y Profesionales'],
  ['614', 'Ingresos por intereses'], ['615', 'Régimen de los ingresos por obtención de premios'],
  ['616', 'Sin obligaciones fiscales'], ['620', 'Sociedades Cooperativas de Producción que optan por diferir sus ingresos'],
  ['621', 'Incorporación Fiscal'], ['622', 'Actividades Agrícolas, Ganaderas, Silvícolas y Pesqueras'],
  ['623', 'Opcional para Grupos de Sociedades'], ['624', 'Coordinados'],
  ['625', 'Régimen de las Actividades Empresariales con ingresos a través de Plataformas Tecnológicas'],
  ['626', 'Régimen Simplificado de Confianza']
];
// Catálogo c_UsoCFDI completo (CFDI 4.0). G03 primero porque es el más habitual en restaurantes.
const USOS_CFDI = [
  ['G03', 'Gastos en general'], ['G01', 'Adquisición de mercancías'], ['G02', 'Devoluciones, descuentos o bonificaciones'],
  ['I01', 'Construcciones'], ['I02', 'Mobiliario y equipo de oficina por inversiones'], ['I03', 'Equipo de transporte'],
  ['I04', 'Equipo de cómputo y accesorios'], ['I05', 'Dados, troqueles, moldes, matrices y herramental'],
  ['I06', 'Comunicaciones telefónicas'], ['I07', 'Comunicaciones satelitales'], ['I08', 'Otra maquinaria y equipo'],
  ['D01', 'Honorarios médicos, dentales y gastos hospitalarios'], ['D02', 'Gastos médicos por incapacidad o discapacidad'],
  ['D03', 'Gastos funerales'], ['D04', 'Donativos'],
  ['D05', 'Intereses reales efectivamente pagados por créditos hipotecarios (casa habitación)'],
  ['D06', 'Aportaciones voluntarias al SAR'], ['D07', 'Primas por seguros de gastos médicos'],
  ['D08', 'Gastos de transportación escolar obligatoria'],
  ['D09', 'Depósitos en cuentas para el ahorro, primas que tengan como base planes de pensiones'],
  ['D10', 'Pagos por servicios educativos (colegiaturas)'],
  ['S01', 'Sin efectos fiscales'], ['CP01', 'Pagos'], ['CN01', 'Nómina']
];
const FORMAS_PAGO = ['Efectivo', 'Tarjeta de crédito', 'Tarjeta de débito', 'Por definir'];
const TIPOS_ARCHIVO = ['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif', 'application/pdf'];

/* =============================== WEB =============================== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ping) { try { registrarUsoApp_(p); } catch (err) { Logger.log(err); } return ContentService.createTextOutput('ok'); }
  const negocio = cfg_().NOMBRE_NEGOCIO;
  const salida = (o, titulo) => o.setTitle(titulo + ' — ' + negocio).addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  if (p.v === 'web') return jsonWeb_(datosWeb_());
  if (p.v === 'mis') {
    const tm = HtmlService.createTemplateFromFile('MisFacturas');
    tm.disp = /^[a-z0-9]{8,40}$/.test(String(p.d || '')) ? String(p.d) : '';
    return salida(tm.evaluate(), 'Mis facturas');
  }
  if (p.v === 'ayuda') return salida(HtmlService.createHtmlOutputFromFile('Ayuda'), 'Ayuda');
  if (p.k && (esCaja_(p.k) || (p.v === 'caja' && esDuena_(p.k)))) {
    const tc = HtmlService.createTemplateFromFile('Caja');
    tc.clave = p.k;
    return salida(tc.evaluate(), 'Caja');
  }
  if (p.k) {
    const t = HtmlService.createTemplateFromFile('Admin');
    t.clave = p.k;
    t.id = p.id || '';
    t.accion = p.e === 'Rechazada' ? 'Rechazada' : (p.id ? 'Enviada' : '');
    return salida(t.evaluate(), 'Facturas');
  }
  // Los catálogos van ya dentro de la página: así no hace falta una segunda llamada al servidor al abrirla.
  const ti = HtmlService.createTemplateFromFile('Index');
  try { ti.catalogos = getCatalogos(); } catch (err) { ti.catalogos = null; }
  return salida(ti.evaluate(), 'Solicitar factura');
}

/* ===================== PANEL SENCILLO PARA LA CONTADORA ===================== */

/** Clave secreta de los enlaces de administración (se crea sola la primera vez). */
function claveAdmin_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('CLAVE_ADMIN');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); props.setProperty('CLAVE_ADMIN', k); }
  return k;
}

/** Si alguna vez se reenvía un correo por error: ejecuta esto para que los enlaces antiguos dejen de funcionar. */
function cambiarClaveAdmin() {
  PropertiesService.getScriptProperties().deleteProperty('CLAVE_ADMIN');
  return 'Clave nueva creada: los enlaces de los correos anteriores ya no sirven. Los nuevos correos llevan la clave nueva.';
}

/** Escribe en el registro el enlace del panel de pendientes (para guardarlo en favoritos o mandárselo a la contadora). */
function enlacePanel() {
  const u = urlAdmin_('', '');
  Logger.log('Enlace del panel de la contadora: ' + u);
  return u;
}

function urlWeb_() {
  const u = String(cfg_().URL_WEB || '').trim();
  if (u) return u;
  try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; }
}

function urlAdmin_(id, estado) {
  const base = urlWeb_();
  if (!base) return '';
  return base + '?k=' + encodeURIComponent(claveAdmin_()) + (id ? '&id=' + encodeURIComponent(id) : '') + (estado ? '&e=' + encodeURIComponent(estado) : '');
}

function claveOk_(k) { return !!k && String(k) === claveAdmin_(); }

function resumenSolicitud_(s) {
  const f = s['Fecha solicitud'];
  return { id: s['ID'], fecha: f instanceof Date ? Utilities.formatDate(f, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(f || ''),
    rfc: s['RFC'], nombre: s['Nombre o razón social'], email: s['Email'], folio: s['Folio ticket'], pago: s['Forma de pago'],
    uso: s['Uso CFDI'], foto: s['Foto ticket'], constancia: s['Constancia'], comentario: s['Comentario'], estado: s['Estado'],
    whatsapp: tel10_(s['WhatsApp']) };
}

/** Teléfono de México a 10 dígitos ('' si no lo es). Acepta +52 / 521 delante, espacios y guiones. */
function tel10_(v) {
  let d = String(v || '').replace(/\D/g, '');
  if (d.length === 13 && d.indexOf('521') === 0) d = d.slice(3);
  else if (d.length === 12 && d.indexOf('52') === 0) d = d.slice(2);
  return d.length === 10 ? d : '';
}

/** Columna (1-based) de la hoja Solicitudes con esa cabecera; si no existe, la añade al final.
 *  Se busca por nombre para no pisar columnas que se hayan añadido a mano en la hoja. */
function colSol_(sh, nombre) {
  const n = sh.getLastColumn();
  const cab = n ? sh.getRange(1, 1, 1, n).getValues()[0].map(String) : [];
  const i = cab.indexOf(nombre);
  if (i >= 0) return i + 1;
  sh.getRange(1, n + 1).setValue(nombre).setFontWeight('bold').setBackground('#1f4e5f').setFontColor('#ffffff');
  return n + 1;
}

/** Lista de solicitudes pendientes (más antiguas primero). */
function adminPendientes(k) {
  if (!claveOk_(k)) return { ok: false, error: 'Este enlace no es válido. Pide uno nuevo a administración.' };
  return { ok: true, lista: leerTabla_(hoja_(HOJAS.SOLICITUDES)).filter(s => s['Estado'] === 'Pendiente').map(resumenSolicitud_) };
}

/** Datos de una solicitud para la pantalla de confirmación. */
function adminDetalle(k, id) {
  if (!claveOk_(k)) return { ok: false, error: 'Este enlace no es válido. Pide uno nuevo a administración.' };
  const f = buscarSolicitud_(id);
  if (!f) return { ok: false, error: 'No encuentro la solicitud ' + id + '.' };
  return { ok: true, s: resumenSolicitud_(f.datos) };
}

/** Foto del ticket o constancia para verla en el panel, sin necesitar acceso a Drive (el panel se ejecuta como el dueño). */
function adminArchivo(k, id, cual) {
  if (!claveOk_(k)) return { ok: false, error: 'Este enlace no es válido. Pide uno nuevo a administración.' };
  const f = buscarSolicitud_(id);
  if (!f) return { ok: false, error: 'No encuentro la solicitud ' + id + '.' };
  const url = f.datos[cual === 'constancia' ? 'Constancia' : 'Foto ticket'];
  const b = blobDeUrl_(url, (cual === 'constancia' ? 'Constancia_' + f.datos['RFC'] : 'Ticket_' + f.datos['Folio ticket']));
  if (!b) return { ok: false, error: 'No se pudo abrir el archivo. Pide a administración que lo revise.' };
  return { ok: true, tipo: b.getContentType(), nombre: b.getName(), base64: Utilities.base64Encode(b.getBytes()) };
}

/** Archivo de Drive a partir de su enlace (null si no hay enlace o no hay permiso). */
function blobDeUrl_(url, nombre) {
  const m = /(?:\/d\/|[?&]id=)([A-Za-z0-9_-]{20,})/.exec(String(url || ''));
  if (!m) return null;
  try {
    const b = DriveApp.getFileById(m[1]).getBlob();
    const ext = (/\.([a-z0-9]{2,5})$/i.exec(b.getName() || '') || [])[1] || (b.getContentType() === 'application/pdf' ? 'pdf' : 'jpg');
    if (nombre) b.setName(String(nombre).replace(/[^A-Za-z0-9Ñ&_\-]/g, '_') + '.' + ext.toLowerCase());
    return b;
  } catch (e) { Logger.log('No se pudo abrir ' + url + ': ' + e); return null; }
}

/** Vuelve a mandar el aviso (con el ticket y la constancia adjuntos) de todas las solicitudes pendientes. */
function reenviarAvisosPendientes() {
  const pend = leerTabla_(hoja_(HOJAS.SOLICITUDES)).filter(s => s['Estado'] === 'Pendiente');
  pend.forEach(s => {
    const c = buscarCliente_(normalizarRFC(s['RFC']));
    avisarAdminNueva_(s, c ? c.datos : {}, ' (reenviada con adjuntos)');
  });
  const txt = 'Reenviados ' + pend.length + ' avisos de solicitudes pendientes.';
  Logger.log(txt);
  return txt;
}

/** Marca una solicitud como Emitida, Enviada o Rechazada y avisa al cliente. */
function adminCambiarEstado(k, id, estado, motivo) {
  if (!claveOk_(k)) return { ok: false, error: 'Este enlace no es válido. Pide uno nuevo a administración.' };
  if (['Emitida', 'Enviada', 'Rechazada'].indexOf(estado) < 0) return { ok: false, error: 'Estado no válido.' };
  motivo = String(motivo || '').trim().slice(0, 300);
  if (estado === 'Rechazada' && motivo.length < 3) return { ok: false, error: 'Escribe el motivo para que el cliente sepa qué corregir.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const f = buscarSolicitud_(id);
    if (!f) return { ok: false, error: 'No encuentro la solicitud ' + id + '.' };
    if (f.datos['Estado'] === estado) return { ok: true, yaEstaba: true, estado: estado };
    const cambios = { 'Estado': estado };
    if (motivo) cambios['Notas / motivo'] = motivo;
    actualizarFila_(hoja_(HOJAS.SOLICITUDES), COL_SOLICITUDES, f.fila, cambios);
    aplicarEstado_(hoja_(HOJAS.SOLICITUDES), f.fila);
    return { ok: true, estado: estado };
  } finally { lock.releaseLock(); }
}

function buscarSolicitud_(id) {
  const sh = hoja_(HOJAS.SOLICITUDES);
  if (sh.getLastRow() < 2 || !id) return null;
  const cab = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), COL_SOLICITUDES.length)).getValues()[0].map((h, i) => String(h) || COL_SOLICITUDES[i] || '');
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(id)) return { fila: i + 2, datos: objeto_(cab, vals[i]) };
  return null;
}

/** Fechas, último aviso y correo al cliente según el Estado de la fila (lo usan la hoja y el panel). */
function aplicarEstado_(sh, fila) {
  const s = objeto_(COL_SOLICITUDES, sh.getRange(fila, 1, 1, COL_SOLICITUDES.length).getValues()[0]);
  const estado = String(s['Estado'] || '').trim();
  if (ESTADOS.indexOf(estado) < 0 || estado === s['Último aviso']) return;
  const ahora = new Date();
  const cambios = { 'Fecha estado': ahora, 'Último aviso': estado };
  if ((estado === 'Emitida' || estado === 'Enviada') && !s['Fecha emitida']) cambios['Fecha emitida'] = ahora;
  actualizarFila_(sh, COL_SOLICITUDES, fila, cambios);
  if (estado !== 'Pendiente') avisarCliente_(s, estado);
}

/** Catálogos para la web. */
function getCatalogos() {
  const c = cfg_();
  return { negocio: c.NOMBRE_NEGOCIO, regimenes: REGIMENES, usos: USOS_CFDI, formasPago: FORMAS_PAGO,
    maxMb: Number(c.TAMANO_MAX_MB) || 8, tpv: String(c.TPV || '1') };
}

/** Paso 1: el cliente escribe su RFC. Solo devuelve datos enmascarados. */
function buscarRFC(rfcTexto) {
  const rfc = normalizarRFC(rfcTexto);
  if (!rfcValido(rfc)) return { ok: false, error: 'El RFC no tiene un formato válido (12 o 13 caracteres, p. ej. XAXX010101000).' };
  const c = buscarCliente_(rfc);
  if (!c) return { ok: true, encontrado: false, rfc: rfc, tipo: tipoRFC(rfc) };
  return { ok: true, encontrado: true, rfc: rfc, nombre: enmascararNombre(c.datos['Nombre o razón social']),
    email: enmascararEmail(c.datos['Email']), sinEmail: !emailValido_(c.datos['Email']), uso: c.datos['Uso CFDI'] || 'G03',
    correos: correosDe_(rfc, c.datos).map(enmascararEmail) };
}

/** Correos usados por ese RFC: el registrado + los de sus solicitudes anteriores (misma empresa, distintas personas).
 *  A la web solo salen enmascarados; el cliente elige por número y el servidor resuelve el correo real. */
function correosDe_(rfc, datos) {
  return correosCliente_(rfc).slice(0, 8);
}

/** Paso 2: alta (si es nuevo) + solicitud. */
function enviarSolicitud(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const conf = cfg_();
    const rfc = normalizarRFC(p && p.rfc);
    if (!rfcValido(rfc)) return { ok: false, error: 'RFC no válido.' };
    const t = p.ticket || {};
    const folio = normalizarFolio(t.folio);
    if (!folioValido(folio)) return { ok: false, error: 'El folio no es válido. Está abajo a la derecha del ticket, por ejemplo #1-48349.' };
    if (FORMAS_PAGO.indexOf(t.formaPago) < 0) return { ok: false, error: 'Elige la forma de pago.' };
    const hoy = new Date();
    if (!t.foto || !t.foto.base64) return { ok: false, error: 'Adjunta la foto del ticket.' };
    // WhatsApp (opcional): además del correo, la factura se le manda por WhatsApp a ese número.
    const whatsapp = t.porWhatsapp ? tel10_(t.whatsapp) : '';
    if (t.porWhatsapp && !whatsapp) return { ok: false, error: 'Escribe tu número de WhatsApp a 10 dígitos, por ejemplo 477 123 4567.' };
    if (folioDuplicado_(folio)) return { ok: false, error: 'Ya existe una solicitud para el ticket ' + folio + '. Si es un error, escríbenos a ' + conf.RESPONDER_A + '.' };

    let cliente = buscarCliente_(rfc);
    if (!cliente) {
      const v = validarDatosCliente_(p.nuevo, true);
      if (v) return { ok: false, error: v };
    } else if (p.nuevo) {
      return { ok: false, error: 'Este RFC ya está registrado. Usa "Actualizar mis datos" para cambiarlos.' };
    }
    let emailNuevo = String(t.email || '').trim().toLowerCase();
    if (cliente && !emailValido_(emailNuevo) && t.correoIdx !== undefined && t.correoIdx !== null && t.correoIdx !== '') {
      const elegido = correosDe_(rfc, cliente.datos)[Number(t.correoIdx)];
      if (elegido) emailNuevo = elegido;
    }
    if (cliente && !emailValido_(cliente.datos['Email']) && !emailValido_(emailNuevo)) {
      return { ok: false, error: 'Escribe el correo donde quieres recibir la factura.' };
    }
    const urlFoto = guardarArchivo_(t.foto, rfc + '_ticket_' + folio);
    if (cliente && !emailValido_(cliente.datos['Email'])) {
      actualizarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, cliente.fila, { 'Email': emailNuevo, 'Última actualización': hoy });
      agregarFila_(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS, { 'Fecha': hoy, 'RFC': rfc, 'Campo': 'Email', 'Valor anterior': '',
        'Valor nuevo': emailNuevo, 'Estado': 'Pendiente de revisar', 'Origen': 'Web' });
      cliente.datos['Email'] = emailNuevo;
    }
    // Misma razón social, distinta persona: el correo de ESTA solicitud puede ser otro (no cambia el registrado).
    const emailEnvio = emailValido_(emailNuevo) ? emailNuevo : String(cliente ? cliente.datos['Email'] : '').trim().toLowerCase();
    if (!cliente) {
      const n = p.nuevo;
      const urlConst = guardarArchivo_(n.constancia, rfc + '_constancia');
      const fila = {
        'RFC': rfc, 'Tipo': tipoRFC(rfc), 'Nombre o razón social': limpiarNombre_(n.nombre), 'CP fiscal': String(n.cp).trim(),
        'Régimen fiscal': n.regimen, 'Uso CFDI': n.uso, 'Email': String(n.email).trim().toLowerCase(), 'Constancia': urlConst,
        'Revisión': 'Pendiente de revisar', 'Fecha alta': hoy, 'Última actualización': hoy, 'Origen': 'Web'
      };
      agregarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, fila);
      cliente = buscarCliente_(rfc);
    }

    const d = cliente.datos;
    const uso = codigoValido_(t.uso, USOS_CFDI) ? t.uso : (d['Uso CFDI'] || 'G03');
    const sol = {
      'ID': nuevoId_(), 'Fecha solicitud': hoy, 'RFC': rfc, 'Nombre o razón social': d['Nombre o razón social'],
      'Email': emailEnvio || d['Email'], 'Folio ticket': folio, 'Forma de pago': t.formaPago,
      'Concepto': conf.CONCEPTO_POR_DEFECTO, 'Uso CFDI': uso, 'Foto ticket': urlFoto, 'Constancia': d['Constancia'],
      'Comentario': (emailEnvio && d['Email'] && emailEnvio !== String(d['Email']).trim().toLowerCase()
        ? '[Enviar a otro correo: ' + emailEnvio + ' — registrado: ' + d['Email'] + '] ' : '') + String(t.comentario || '').slice(0, 500), 'Origen': 'Web', 'Estado': 'Pendiente', 'Fecha estado': hoy,
      'Fecha emitida': '', 'Notas / motivo': '', 'Último aviso': 'Pendiente'
    };
    const shSol = hoja_(HOJAS.SOLICITUDES);
    agregarFila_(shSol, COL_SOLICITUDES, sol);
    if (whatsapp) {
      shSol.getRange(shSol.getLastRow(), colSol_(shSol, 'WhatsApp')).setNumberFormat('@').setValue(whatsapp);
      sol['WhatsApp'] = whatsapp;
    }
    avisarAdminNueva_(sol, d, !p.nuevo ? '' : ' (cliente nuevo)');
    avisarCliente_(sol, 'Pendiente');
    return { ok: true, id: sol.ID, email: enmascararEmail(sol['Email']) };
  } finally {
    lock.releaseLock();
  }
}

/** "No recuerdo mi RFC": por email (envía el RFC a ese correo) o por nombre (resultados enmascarados). */
function recuperarRFC(texto) {
  texto = String(texto || '').trim();
  if (texto.length < 3) return { ok: false, error: 'Escribe tu correo o tu nombre.' };
  const clientes = leerTabla_(hoja_(HOJAS.CLIENTES));
  if (texto.indexOf('@') > 0) {
    const em = texto.toLowerCase();
    const suyos = clientes.filter(c => String(c['Email']).toLowerCase() === em);
    if (suyos.length && permitirEnvio_('rec_' + em)) enviarRFCs_(em, suyos);
    return { ok: true, modo: 'email', mensaje: 'Si ese correo está registrado, te acabamos de enviar tu RFC. Revisa también la carpeta de spam.' };
  }
  const palabras = sinAcentos_(texto).toUpperCase().split(/\s+/).filter(w => w.length > 1);
  if (!palabras.length) return { ok: false, error: 'Escribe al menos un nombre o apellido.' };
  const res = clientes.filter(c => {
    const n = sinAcentos_(c['Nombre o razón social']).toUpperCase();
    return palabras.every(w => n.indexOf(w) >= 0);
  }).slice(0, 5).map(c => {
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put('tok_' + token, c['RFC'], 900);
    return { token: token, nombre: enmascararNombre(c['Nombre o razón social']), email: enmascararEmail(c['Email']) };
  });
  return { ok: true, modo: 'nombre', resultados: res };
}

/** Envía el RFC al correo registrado de un resultado de búsqueda por nombre. */
function enviarRFCaMiCorreo(token) {
  const rfc = CacheService.getScriptCache().get('tok_' + token);
  if (!rfc) return { ok: false, error: 'La búsqueda caducó. Vuelve a buscar.' };
  const c = buscarCliente_(rfc);
  if (!c || !c.datos['Email']) return { ok: false, error: 'No hay correo registrado. Escríbenos a ' + cfg_().RESPONDER_A + '.' };
  if (permitirEnvio_('rec_' + rfc)) enviarRFCs_(c.datos['Email'], [c.datos]);
  return { ok: true, mensaje: 'Te hemos enviado tu RFC a ' + enmascararEmail(c.datos['Email']) + '.' };
}

/** Actualizar datos, paso 1: código de 6 cifras al correo registrado. */
function pedirCodigo(rfcTexto) {
  const rfc = normalizarRFC(rfcTexto);
  const c = buscarCliente_(rfc);
  if (!c || !c.datos['Email']) return { ok: false, error: 'No encontramos ese RFC con un correo registrado. Escríbenos a ' + cfg_().RESPONDER_A + '.' };
  if (!permitirEnvio_('cod_' + rfc)) return { ok: false, error: 'Has pedido demasiados códigos. Espera una hora.' };
  const codigo = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('cod_' + rfc, codigo, 900);
  enviarCorreo_(c.datos['Email'], 'Tu código para actualizar tus datos',
    '<p>Tu código es: <b style="font-size:20px">' + codigo + '</b></p><p>Caduca en 15 minutos. Si no lo has pedido tú, ignora este correo.</p>');
  return { ok: true, email: enmascararEmail(c.datos['Email']) };
}

/** Actualizar datos, paso 2: con el código, el cliente ve SUS datos. */
function verMisDatos(rfcTexto, codigo) {
  const rfc = normalizarRFC(rfcTexto);
  const cache = CacheService.getScriptCache();
  const intentosKey = 'int_' + rfc;
  const intentos = Number(cache.get(intentosKey) || 0);
  if (intentos >= 5) return { ok: false, error: 'Demasiados intentos. Pide un código nuevo dentro de 15 minutos.' };
  if (!codigo || cache.get('cod_' + rfc) !== String(codigo).trim()) {
    cache.put(intentosKey, String(intentos + 1), 900);
    return { ok: false, error: 'Código incorrecto o caducado.' };
  }
  cache.remove('cod_' + rfc);
  const c = buscarCliente_(rfc);
  if (!c) return { ok: false, error: 'No encontramos ese RFC.' };
  const sesion = Utilities.getUuid();
  cache.put('ses_' + sesion, rfc, 1800);
  const d = c.datos;
  return { ok: true, sesion: sesion, datos: { rfc: rfc, nombre: d['Nombre o razón social'], cp: String(d['CP fiscal'] || ''),
    regimen: String(d['Régimen fiscal'] || ''), uso: d['Uso CFDI'] || 'G03', email: d['Email'], tieneConstancia: !!d['Constancia'] } };
}

/** Actualizar datos, paso 3: guarda cambios como "Pendiente de revisar" y avisa a administración. */
function actualizarDatos(sesion, n) {
  const rfc = CacheService.getScriptCache().get('ses_' + sesion);
  if (!rfc) return { ok: false, error: 'La sesión caducó. Pide un código nuevo.' };
  const v = validarDatosCliente_(n, false);
  if (v) return { ok: false, error: v };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const c = buscarCliente_(rfc);
    const nuevos = { 'Nombre o razón social': limpiarNombre_(n.nombre), 'CP fiscal': String(n.cp).trim(), 'Régimen fiscal': n.regimen,
      'Uso CFDI': n.uso, 'Email': String(n.email).trim().toLowerCase() };
    if (n.constancia && n.constancia.base64) nuevos['Constancia'] = guardarArchivo_(n.constancia, rfc + '_constancia');
    const cambios = [];
    Object.keys(nuevos).forEach(k => {
      if (String(c.datos[k] || '') !== String(nuevos[k])) cambios.push([k, c.datos[k], nuevos[k]]);
    });
    if (!cambios.length) return { ok: true, mensaje: 'No había cambios.' };
    const hoy = new Date();
    cambios.forEach(ch => agregarFila_(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS,
      { 'Fecha': hoy, 'RFC': rfc, 'Campo': ch[0], 'Valor anterior': ch[1], 'Valor nuevo': ch[2], 'Estado': 'Pendiente de revisar', 'Origen': 'Web' }));
    nuevos['Revisión'] = 'Pendiente de revisar';
    nuevos['Última actualización'] = hoy;
    actualizarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, c.fila, nuevos);
    const filas = cambios.map(ch => '<tr><td>' + esc_(ch[0]) + '</td><td>' + esc_(ch[1]) + '</td><td><b>' + esc_(ch[2]) + '</b></td></tr>').join('');
    enviarCorreo_(cfg_().CORREOS_AVISO, 'Cambio de datos fiscales pendiente de revisar — ' + rfc,
      '<p>El cliente <b>' + esc_(rfc) + '</b> ha actualizado sus datos. Revísalos en la hoja <i>Clientes</i> (columna Revisión).</p>' +
      '<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>Campo</th><th>Antes</th><th>Ahora</th></tr>' + filas + '</table>');
    return { ok: true, mensaje: 'Datos actualizados. Administración los revisará.' };
  } finally {
    lock.releaseLock();
  }
}

/* ======================= FORMULARIO ACTUAL ======================= */

/** Disparador al enviar el Google Form (sustituye al script anterior). */
function onFormSubmit(e) {
  if (!e || !e.namedValues) { Logger.log('onFormSubmit sin evento válido'); return; }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = filaFormulario_(e.namedValues);
    const conf = cfg_();
    const hoy = new Date();
    let nota = '';
    if (r.rfc && rfcValido(r.rfc)) {
      nota = upsertClienteFormulario_(r, hoy);
    } else {
      nota = r.rfcOriginal ? 'RFC no válido: ' + r.rfcOriginal : 'Sin RFC (cliente elegido de la lista)';
    }
    const c = r.rfc ? buscarCliente_(r.rfc) : null;
    const sol = {
      'ID': nuevoId_(), 'Fecha solicitud': hoy, 'RFC': r.rfc || r.rfcOriginal, 'Nombre o razón social': r.nombre, 'Email': r.email,
      'Folio ticket': r.folio, 'Forma de pago': r.formaPago, 'Concepto': conf.CONCEPTO_POR_DEFECTO,
      'Uso CFDI': c ? c.datos['Uso CFDI'] : '', 'Foto ticket': r.foto, 'Constancia': r.constancia || (c ? c.datos['Constancia'] : ''),
      'Comentario': r.comentario, 'Origen': 'Formulario', 'Estado': 'Pendiente', 'Fecha estado': hoy, 'Fecha emitida': '',
      'Notas / motivo': nota, 'Último aviso': 'Pendiente'
    };
    if (r.folio && folioDuplicado_(r.folio)) sol['Notas / motivo'] = (nota ? nota + ' · ' : '') + 'OJO: folio repetido';
    agregarFila_(hoja_(HOJAS.SOLICITUDES), COL_SOLICITUDES, sol);
    avisarAdminNueva_(sol, c ? c.datos : { 'Tipo': r.tipo }, ' (formulario)');
  } finally {
    lock.releaseLock();
  }
}

/* ===================== CAMBIOS DE ESTADO (hoja) ===================== */

/** Disparador instalable "Al editar": avisa al cliente cuando cambia el Estado. */
function alEditar(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() === HOJAS.CONFIG) { olvidarCfg_(); return; }   // la app ve el cambio al momento
  if (sh.getName() !== HOJAS.SOLICITUDES) return;
  const colEstado = COL_SOLICITUDES.indexOf('Estado') + 1;
  const c0 = e.range.getColumn(), c1 = c0 + e.range.getNumColumns() - 1;
  if (colEstado < c0 || colEstado > c1) return;
  const r0 = Math.max(2, e.range.getRow()), r1 = e.range.getRow() + e.range.getNumRows() - 1;
  if (r1 < r0) return;
  for (let f = r0; f <= r1; f++) aplicarEstado_(sh, f);
}

/* ============================ INSTALAR ============================ */

function instalar() {
  const ss = ss_();
  PropertiesService.getScriptProperties().setProperty('ID_HOJA', ss.getId());
  const log = [];

  crearHoja_(ss, HOJAS.CLIENTES, COL_CLIENTES);
  crearHoja_(ss, HOJAS.SOLICITUDES, COL_SOLICITUDES);
  crearHoja_(ss, HOJAS.CAMBIOS, COL_CAMBIOS);
  crearConfig_(ss);
  formatear_(ss);

  // Carpeta privada para tickets y constancias
  const props = PropertiesService.getScriptProperties();
  let carpeta = null;
  try { if (props.getProperty('ID_CARPETA')) carpeta = DriveApp.getFolderById(props.getProperty('ID_CARPETA')); } catch (err) { carpeta = null; }
  if (!carpeta) {
    carpeta = DriveApp.createFolder('El Permachan — tickets y constancias');
    props.setProperty('ID_CARPETA', carpeta.getId());
    log.push('Carpeta creada: ' + carpeta.getName());
  }

  // Migración desde las respuestas del formulario (solo la primera vez)
  if (props.getProperty('MIGRADO_' + ss.getId()) !== 'si') {
    const m = migrarFormulario_(ss);
    if (m.encontrada) props.setProperty('MIGRADO_' + ss.getId(), 'si');
    log.push(m.texto);
  } else {
    log.push('Migración ya hecha antes (no se repite).');
  }
  if (cfg_().ID_HOJA_RESPUESTAS) log.push(importarFormulario_());

  crearResumen_(ss);

  // Disparadores
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['onFormSubmit', 'alEditar'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('alEditar').forSpreadsheet(ss).onEdit().create();
  if (ss.getFormUrl()) {
    ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
    log.push('Disparadores: al enviar formulario + al editar.');
  } else {
    log.push('Disparador al editar creado. Esta hoja no está vinculada a un formulario: no se crea el del formulario.');
  }

  const contadora = cfg_().CORREO_CONTADORA;
  if (contadora) {
    contadora.split(',').map(s => s.trim()).filter(String).forEach(em => { ss.addEditor(em); carpeta.addViewer(em); });
    log.push('Compartido con: ' + contadora);
  }
  const txt = 'Instalación terminada.\n- ' + log.join('\n- ') +
    '\n\nSiguiente paso: Implementar > Nueva implementación > Aplicación web (Ejecutar como: Yo; Acceso: Cualquier usuario) y pega la URL en Config > URL_WEB.';
  Logger.log(txt);
  return txt;
}

/**
 * Importa las respuestas del formulario antiguo cuando están en OTRA cuenta.
 * 1) Desde la cuenta dueña, comparte la hoja de respuestas con esta cuenta (lector basta).
 * 2) Pega su enlace en Config > ID_HOJA_RESPUESTAS y ejecuta esta función. Solo importa una vez por hoja.
 */
function importarFormulario() {
  const txt = importarFormulario_();
  Logger.log(txt);
  return txt;
}

function importarFormulario_() {
  const ref = String(cfg_().ID_HOJA_RESPUESTAS || '').trim();
  if (!ref) return 'Config > ID_HOJA_RESPUESTAS está vacío.';
  const m = /\/d\/([A-Za-z0-9_-]{20,})/.exec(ref);
  const id = m ? m[1] : ref;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIGRADO_' + id) === 'si') return 'Esa hoja de respuestas ya se importó antes (no se repite).';
  let ext;
  try { ext = SpreadsheetApp.openById(id); } catch (e) {
    return 'No puedo abrir la hoja de respuestas: compártela con esta cuenta y vuelve a ejecutar importarFormulario().';
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = migrarFormulario_(ext);
    if (r.encontrada) props.setProperty('MIGRADO_' + id, 'si');
    Logger.log(r.texto);
    return r.texto;
  } finally { lock.releaseLock(); }
}

/**
 * Borra lo importado del formulario antiguo (solicitudes "Histórico", clientes e incidencias de "Migración")
 * y lo vuelve a importar. No toca las solicitudes de la web ni los clientes de la relación.
 */
function reimportarFormulario() {
  const ref = String(cfg_().ID_HOJA_RESPUESTAS || '').trim();
  const m = /\/d\/([A-Za-z0-9_-]{20,})/.exec(ref);
  const id = m ? m[1] : ref;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let quitadas;
  try {
    const filtrar = (sh, cols, campo, valor) => {
      const v = sh.getDataRange().getValues();
      if (v.length < 2) return 0;
      const i = cols.indexOf(campo);
      const quedan = v.slice(1).filter(r => String(r[i]) !== valor);
      sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
      if (quedan.length) sh.getRange(2, 1, quedan.length, v[0].length).setValues(quedan);
      return v.length - 1 - quedan.length;
    };
    quitadas = [filtrar(hoja_(HOJAS.SOLICITUDES), COL_SOLICITUDES, 'Origen', 'Histórico'),
      filtrar(hoja_(HOJAS.CLIENTES), COL_CLIENTES, 'Origen', 'Migración'),
      filtrar(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS, 'Origen', 'Migración')];
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty('MIGRADO_' + id);
    if (hoja_(HOJAS.SOLICITUDES).getLastRow() < 2) props.setProperty('SIG_ID', '1');
  } finally { lock.releaseLock(); }
  const txt = 'Quitado: ' + quitadas[0] + ' solicitudes, ' + quitadas[1] + ' clientes y ' + quitadas[2] + ' incidencias de la importación anterior.\n' +
    importarFormulario_();
  Logger.log(txt);
  return txt;
}

/** Prueba rápida de correo: ejecútala tras instalar para ver que llegan los avisos. */
function probarAvisos() {
  enviarCorreo_(cfg_().CORREOS_AVISO, 'Prueba de avisos', '<p>Si lees esto, los avisos funcionan. Correos restantes hoy: ' +
    MailApp.getRemainingDailyQuota() + '</p>');
}

/* ============================ MIGRACIÓN ============================ */

function migrarFormulario_(ss) {
  const hResp = ss.getSheets().filter(s => {
    if (Object.values(HOJAS).indexOf(s.getName()) >= 0) return false;
    try { if (s.getFormUrl && s.getFormUrl()) return true; } catch (e) { /* sin permiso sobre el formulario: se mira la cabecera */ }
    const a1 = String(s.getRange(1, 1).getValue()).toLowerCase();
    return a1.indexOf('marca temporal') >= 0 || a1.indexOf('timestamp') >= 0;
  })[0];
  if (!hResp || hResp.getLastRow() < 2) return { encontrada: false, texto: 'No hay hoja de respuestas del formulario en este archivo: nada que migrar.' };

  // Nombre → RFC: pestañas "Fisicas"/"Morales" de la hoja del formulario y clientes ya cargados (relación de clientes)
  const porNombre = {};
  ss.getSheets().forEach(s => {
    if (!/^(f[ií]sicas|morales)$/i.test(s.getName().trim()) || s.getLastRow() < 2) return;
    s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(r => {
      const rfc = normalizarRFC(r[1]);
      if (r[0] && rfcValido(rfc)) porNombre[claveNombre_(r[0])] = rfc;
    });
  });
  const shCli = hoja_(HOJAS.CLIENTES);
  const tablaCli = leerTabla_(shCli);
  const nombrePorRfc = {};
  Object.keys(porNombre).forEach(k => { nombrePorRfc[porNombre[k]] = nombrePorRfc[porNombre[k]] || ''; });
  tablaCli.forEach(c => {
    const rfc = normalizarRFC(c['RFC']), k = claveNombre_(c['Nombre o razón social']);
    if (k && rfcValido(rfc)) { porNombre[k] = rfc; nombrePorRfc[rfc] = c['Nombre o razón social']; }
  });

  // FACTURADO por folio (pestaña "FACTURAS", si existe)
  const facturadoPorFolio = {};
  const hF = ss.getSheets().filter(s => /^facturas$/i.test(s.getName().trim()))[0];
  if (hF && hF.getLastRow() > 1) {
    const v = hF.getDataRange().getValues();
    const c = v.shift().map(x => clave_(x));
    const iF = c.indexOf('folioticket'), iS = c.indexOf('facturado');
    if (iF >= 0 && iS >= 0) v.forEach(r => { const f = normalizarFolio(r[iF]); if (f) facturadoPorFolio[f] = String(r[iS]).trim().toUpperCase(); });
  }

  const valores = hResp.getDataRange().getValues();
  const cab = valores.shift().map(String);
  const filas = valores.map(v => {
    const nv = {};
    cab.forEach((h, i) => { nv[h] = [v[i] instanceof Date ? v[i] : String(v[i] == null ? '' : v[i])]; });
    const r = filaFormulario_(nv);
    r.marca = v[0] instanceof Date ? v[0] : new Date(v[0]);
    if (!rfcValido(r.rfc) && r.nombre && porNombre[claveNombre_(r.nombre)]) r.rfc = porNombre[claveNombre_(r.nombre)];
    if (rfcValido(r.rfc) && !r.nombre && nombrePorRfc[r.rfc]) r.nombre = limpiarNombre_(nombrePorRfc[r.rfc]);
    return r;
  }).filter(r => r.rfcOriginal || r.nombre || r.rfc);
  filas.sort((a, b) => (a.marca || 0) - (b.marca || 0));

  const conf = cfg_();
  const limitePendiente = Date.now() - 7 * 86400000;
  const clientes = {}; // rfc -> objeto
  const incidencias = [];
  const solicitudes = [];
  const sinRfc = {};
  filas.forEach(r => {
    if (!rfcValido(r.rfc)) {
      const k = claveNombre_(r.nombre) || r.email;
      if (!sinRfc[k]) {
        sinRfc[k] = true;
        incidencias.push({ 'Fecha': new Date(), 'RFC': r.rfcOriginal, 'Campo': r.rfcOriginal ? 'Migración: RFC no válido' : 'Migración: cliente sin RFC',
          'Valor anterior': '', 'Valor nuevo': r.nombre + (r.email ? ' · ' + r.email : ''), 'Estado': 'Pendiente de revisar', 'Origen': 'Migración' });
      }
    } else {
      const prev = clientes[r.rfc];
      if (!prev) {
        clientes[r.rfc] = { 'RFC': r.rfc, 'Tipo': tipoRFC(r.rfc), 'Nombre o razón social': r.nombre, 'CP fiscal': '', 'Régimen fiscal': '',
          'Uso CFDI': 'G03', 'Email': r.email, 'Constancia': r.constancia, 'Revisión': 'Pendiente de revisar',
          'Fecha alta': r.marca, 'Última actualización': r.marca, 'Origen': 'Migración' };
      } else {
        if (r.nombre && claveNombre_(r.nombre) !== claveNombre_(prev['Nombre o razón social']) && prev['Nombre o razón social']) {
          incidencias.push({ 'Fecha': new Date(), 'RFC': r.rfc, 'Campo': 'Migración: nombre distinto', 'Valor anterior': prev['Nombre o razón social'],
            'Valor nuevo': r.nombre, 'Estado': 'Pendiente de revisar', 'Origen': 'Migración' });
        }
        if (r.nombre) prev['Nombre o razón social'] = r.nombre;
        if (r.email) prev['Email'] = r.email;
        if (r.constancia) prev['Constancia'] = r.constancia;
        prev['Última actualización'] = r.marca;
      }
    }
    const fact = r.facturado || facturadoPorFolio[r.folio] || '';
    const reciente = r.marca instanceof Date && r.marca.getTime() >= limitePendiente;
    const estado = fact === 'NO' || (reciente && fact !== 'SI') ? 'Pendiente' : conf.ESTADO_HISTORICO;
    solicitudes.push({ 'ID': '', 'Fecha solicitud': r.marca, 'RFC': rfcValido(r.rfc) ? r.rfc : r.rfcOriginal, 'Nombre o razón social': r.nombre,
      'Email': r.email, 'Folio ticket': r.folio, 'Forma de pago': r.formaPago, 'Concepto': conf.CONCEPTO_POR_DEFECTO,
      'Uso CFDI': '', 'Foto ticket': r.foto, 'Constancia': r.constancia, 'Comentario': r.comentario, 'Origen': 'Histórico',
      'Estado': estado, 'Fecha estado': r.marca, 'Fecha emitida': '', 'Notas / motivo': estado === 'Pendiente' ? 'Importada del formulario' : '',
      'Último aviso': estado });
  });

  // Clientes ya existentes (p. ej. de la relación): solo se completan correo y constancia si estaban vacíos
  const filaDe = {};
  tablaCli.forEach((c, i) => { filaDe[normalizarRFC(c['RFC'])] = { fila: i + 2, datos: c }; });
  let completados = 0;
  Object.keys(clientes).forEach(k => {
    const ex = filaDe[k];
    if (!ex) return;
    const cambios = {};
    if (!emailValido_(ex.datos['Email']) && emailValido_(clientes[k]['Email'])) cambios['Email'] = clientes[k]['Email'];
    if (!ex.datos['Constancia'] && clientes[k]['Constancia']) cambios['Constancia'] = clientes[k]['Constancia'];
    if (Object.keys(cambios).length) { actualizarFila_(shCli, COL_CLIENTES, ex.fila, cambios); completados++; }
  });
  const nuevos = Object.keys(clientes).filter(k => !filaDe[k]).map(k => COL_CLIENTES.map(h => celda_(clientes[k][h])));
  if (nuevos.length) shCli.getRange(shCli.getLastRow() + 1, 1, nuevos.length, COL_CLIENTES.length).setValues(nuevos);

  if (solicitudes.length) {
    const props = PropertiesService.getScriptProperties();
    const n0 = Number(props.getProperty('SIG_ID') || 1);
    solicitudes.forEach((s, i) => { s['ID'] = 'S-' + ('00000' + (n0 + i)).slice(-5); });
    props.setProperty('SIG_ID', String(n0 + solicitudes.length));
    const sh = hoja_(HOJAS.SOLICITUDES);
    sh.getRange(sh.getLastRow() + 1, 1, solicitudes.length, COL_SOLICITUDES.length)
      .setValues(solicitudes.map(s => COL_SOLICITUDES.map(h => celda_(s[h]))));
  }
  if (incidencias.length) {
    const sh = hoja_(HOJAS.CAMBIOS);
    sh.getRange(sh.getLastRow() + 1, 1, incidencias.length, COL_CAMBIOS.length)
      .setValues(incidencias.map(s => COL_CAMBIOS.map(h => celda_(s[h]))));
  }
  const pend = solicitudes.filter(s => s['Estado'] === 'Pendiente').length;
  return { encontrada: true, texto: 'Migración desde "' + hResp.getName() + '": ' + filas.length + ' respuestas → ' + nuevos.length +
    ' clientes únicos, ' + completados + ' clientes existentes completados (correo/constancia), ' + solicitudes.length +
    ' solicitudes históricas (' + pend + ' pendientes), ' + incidencias.length + ' incidencias en la hoja Cambios.' };
}

/**
 * Lee una respuesta del formulario actual. Estructura real del formulario:
 * - "Personas Físicas" / "Personas Morales": lista de nombres (o "Otra").
 * - "NOMBRE y/o RFC:": texto libre cuando eligen "Otra" (puede traer el RFC).
 * También acepta los nombres que usaba el script antiguo (Nombre 1, RFC 1, ...).
 */
function filaFormulario_(nv) {
  const idx = {};
  Object.keys(nv).forEach(k => { idx[clave_(k)] = nv[k]; });
  const esError = t => /^#(N\/A|REF!|VALUE!|NAME\?|DIV\/0!|NULL!|NUM!|ERROR!)/i.test(t);
  const g = (...nombres) => {
    for (const n of nombres) {
      const v = idx[clave_(n)];
      if (v && v[0] != null) { const t = String(v[0]).trim(); if (t !== '' && !esError(t)) return t; }
    }
    return '';
  };
  let lista = g('Nombre 1', 'Personas Físicas', 'Nombre 2', 'Personas Morales', 'Nombre');
  if (/^otra$/i.test(lista)) lista = '';
  const libre = g('RFC 1', 'RFC 2', 'RFC', 'NOMBRE y/o RFC:', 'NOMBRE y/o RFC');
  const m = /([A-ZÑ&]{3,4})[\s.\-]*(\d{6})[\s.\-]*([A-Z0-9]{3})/.exec(libre.toUpperCase());
  // Si eligió un nombre de la lista y escribió algo con números, lo tomamos como intento de RFC
  const rfcOriginal = m ? m[0] : (lista && /\d/.test(libre) ? libre : '');
  const resto = !m && rfcOriginal ? '' : m ? libre.toUpperCase().replace(m[0], '').replace(/^[\s,;:\/\-]+|[\s,;:\/\-]+$/g, '') : libre;
  const nombre = limpiarNombre_(lista || resto);
  const rfc = normalizarRFC(rfcOriginal);
  return { rfcOriginal: rfcOriginal, rfc: rfc, nombre: nombre,
    tipo: g('Tipo RFC', '¿El RFC corresponde a una Persona Física o Moral?'),
    email: g('Email', 'e-mail', 'Dirección de correo electrónico', 'Correo electrónico', 'Email Address').toLowerCase(),
    folio: normalizarFolio(g('Folio Ticket', 'No Folio Ticket')), formaPago: normalizarPago_(g('Forma de Pago')),
    facturado: g('FACTURADO').toUpperCase(),
    foto: g('Foto del Ticket', 'Adjunta foto del Ticket'),
    constancia: g('Cédula', 'Adjunta Cédula de Situación fiscal', 'Constancia de Situación Fiscal', 'Constancia'),
    comentario: g('Comentario', 'Comentarios') };
}

function upsertClienteFormulario_(r, hoy) {
  const c = buscarCliente_(r.rfc);
  if (!c) {
    agregarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, { 'RFC': r.rfc, 'Tipo': tipoRFC(r.rfc), 'Nombre o razón social': r.nombre,
      'CP fiscal': '', 'Régimen fiscal': '', 'Uso CFDI': 'G03', 'Email': r.email, 'Constancia': r.constancia,
      'Revisión': 'Pendiente de revisar', 'Fecha alta': hoy, 'Última actualización': hoy, 'Origen': 'Formulario' });
    return 'Cliente nuevo';
  }
  const cambios = {};
  [['Nombre o razón social', r.nombre], ['Email', r.email], ['Constancia', r.constancia]].forEach(([k, v]) => {
    if (v && String(c.datos[k] || '') !== v) {
      cambios[k] = v;
      agregarFila_(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS, { 'Fecha': hoy, 'RFC': r.rfc, 'Campo': k, 'Valor anterior': c.datos[k],
        'Valor nuevo': v, 'Estado': 'Pendiente de revisar', 'Origen': 'Formulario' });
    }
  });
  if (Object.keys(cambios).length) {
    cambios['Revisión'] = 'Pendiente de revisar';
    cambios['Última actualización'] = hoy;
    actualizarFila_(hoja_(HOJAS.CLIENTES), COL_CLIENTES, c.fila, cambios);
    return 'Datos del cliente cambiados (ver Cambios)';
  }
  return '';
}

/* ============================== CORREOS ============================== */

function avisarAdminNueva_(s, cliente, extra) {
  const conf = cfg_();
  // El ticket y la constancia van ADJUNTOS: así se abren en cualquier navegador sin entrar a Google Drive.
  const adj = [], max = 20 * 1024 * 1024;
  let total = 0;
  const adjuntar = (u, nombre) => {
    if (!u) return '—';
    const b = blobDeUrl_(u, nombre);
    if (b && total + b.getBytes().length < max) { total += b.getBytes().length; adj.push(b); return '📎 adjunto a este correo (' + esc_(b.getName()) + ')'; }
    return '<a href="' + esc_(u) + '">abrir en Drive</a>';
  };
  const celdaFoto = adjuntar(s['Foto ticket'], 'Ticket_' + s['Folio ticket']);
  const celdaConst = adjuntar(s['Constancia'], 'Constancia_' + s['RFC']);
  const filas = [
    ['ID', s['ID']], ['RFC', s['RFC']], ['Nombre o razón social', s['Nombre o razón social']],
    ['Tipo', cliente['Tipo'] || ''], ['CP fiscal', cliente['CP fiscal'] || '—'],
    ['Régimen fiscal', nombreCatalogo_(cliente['Régimen fiscal'], REGIMENES)], ['Uso CFDI', nombreCatalogo_(s['Uso CFDI'], USOS_CFDI)],
    ['Enviar factura a', s['Email']], ['WhatsApp', s['WhatsApp'] ? s['WhatsApp'] + ' (mandarla también por WhatsApp)' : '—'], ['Folio ticket', s['Folio ticket']], ['Forma de pago', s['Forma de pago']],
    ['Comentario', s['Comentario'] || '—'], ['Notas', s['Notas / motivo'] || '—']
  ].map(([k, v]) => '<tr><td><b>' + esc_(k) + '</b></td><td>' + esc_(v) + '</td></tr>').join('');
  // Si el cliente pidió la factura en otro correo, se avisa bien grande para que no se mande al registrado.
  const otro = /\[Enviar a otro correo:\s*([^\s\]]+)\s*[—–-]+\s*registrado:\s*([^\]]*)\]/i.exec(String(s['Comentario'] || ''));
  const avisoOtro = otro ? '<p style="background:#fff3cd;border:3px solid #b3261e;border-radius:10px;padding:14px;font-size:20px">' +
    '⚠️ <b>Manda esta factura a: ' + esc_(otro[1]) + '</b><br><span style="font-size:16px">NO al correo registrado (' + esc_(otro[2]) + '). ' +
    'Si la mandas desde tu programa de facturación, cambia ahí el correo del cliente para esta factura.</span></p>' : '';
  const wa = tel10_(s['WhatsApp']);
  const avisoWa = wa ? '<p style="background:#e7f8ee;border:3px solid #1e8a4c;border-radius:10px;padding:14px;font-size:20px">' +
    '💬 <b>El cliente quiere su factura también por WhatsApp: ' + esc_(wa) + '</b><br><span style="font-size:16px">Mándala por correo como siempre y además ' +
    '<a href="' + esc_(enlaceWhatsApp_(wa, s)) + '">abre su WhatsApp aquí</a> y adjunta el PDF (📎).</span></p>' : '';
  const html = avisoOtro + avisoWa + '<p>Nueva solicitud de factura' + esc_(extra || '') + ':</p>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse">' + filas +
    '<tr><td><b>Foto ticket</b></td><td>' + celdaFoto + '</td></tr>' +
    '<tr><td><b>Constancia</b></td><td>' + celdaConst + '</td></tr></table>' +
    botonesAdmin_(s['ID']);
  enviarCorreo_(conf.CORREOS_AVISO, (otro ? '⚠️ OTRO CORREO — ' : '') + (wa ? '💬 WHATSAPP — ' : '') + 'Nueva solicitud de factura ' + s['ID'] + ' — ' + s['RFC'], html, adj);
}

/** Enlace wa.me al cliente con el mensaje ya escrito (el PDF se adjunta a mano en WhatsApp). */
function enlaceWhatsApp_(tel, s) {
  const msg = 'Hola, le enviamos su factura del ticket ' + s['Folio ticket'] + ' de ' + cfg_().NOMBRE_NEGOCIO +
    '. También se la mandamos a su correo. ¡Gracias por su preferencia!';
  return 'https://wa.me/52' + tel + '?text=' + encodeURIComponent(msg);
}

/** Botones grandes del correo de aviso: marcar como enviada / rechazar / ver pendientes. */
function botonesAdmin_(id) {
  const ok = urlAdmin_(id, 'Enviada'), no = urlAdmin_(id, 'Rechazada'), todas = urlAdmin_('', '');
  if (!ok) return '<p>Cambia el estado en la hoja <i>Solicitudes</i>; el cliente recibe un aviso automático.</p>';
  const boton = (url, texto, color) => '<a href="' + esc_(url) + '" style="display:inline-block;background:' + color +
    ';color:#ffffff;font-size:20px;font-weight:bold;text-decoration:none;padding:16px 26px;border-radius:10px;margin:8px 8px 8px 0">' + texto + '</a>';
  return '<p style="font-size:18px;margin-top:22px"><b>Cuando hayas enviado la factura al cliente, pulsa:</b></p>' +
    boton(ok, '✅ Ya envié la factura', '#1e6b3a') + '<br>' + boton(no, '❌ No se puede facturar', '#b3261e') +
    '<p style="font-size:16px;margin-top:18px"><a href="' + esc_(todas) + '">Ver todas las solicitudes pendientes</a></p>' +
    '<p style="font-size:13px;color:#777">No reenvíes este correo: los botones sirven para cambiar el estado de las facturas.</p>';
}

function avisarCliente_(s, estado) {
  if (!s['Email'] || String(s['Email']).indexOf('@') < 0) return;
  const conf = cfg_();
  const base = 'tu solicitud de factura <b>' + esc_(s['ID']) + '</b> (ticket ' + esc_(s['Folio ticket']) + ')';
  const textos = {
    'Pendiente': ['Hemos recibido tu solicitud de factura', '<p>Hola, hemos recibido ' + base + '. Te avisaremos cuando esté emitida.</p>' +
      (tel10_(s['WhatsApp']) ? '<p>Además de a este correo, te la mandaremos por WhatsApp al ' + esc_(tel10_(s['WhatsApp'])) + '.</p>' : '')],
    'Emitida': ['Tu factura está emitida', '<p>Hola, ' + base + ' ya está emitida. En breve recibirás el PDF y el XML en este correo.</p>'],
    'Enviada': ['Te hemos enviado tu factura', '<p>Hola, la factura de ' + base + ' se ha enviado a este correo. Si no la ves, revisa la carpeta de spam.</p>'],
    'Rechazada': ['No hemos podido emitir tu factura', '<p>Hola, no hemos podido emitir la factura de ' + base + '.</p><p>Motivo: ' +
      esc_(s['Notas / motivo'] || 'escríbenos para revisarlo') + '</p><p>Puedes responder a este correo.</p>']
  };
  const t = textos[estado];
  if (!t) return;
  enviarCorreo_(s['Email'], t[0] + ' — ' + conf.NOMBRE_NEGOCIO, t[1] + '<p>Gracias por tu preferencia.<br>' + esc_(conf.NOMBRE_NEGOCIO) + '</p>');
}

function enviarRFCs_(email, clientes) {
  const lista = clientes.map(c => '<li><b>' + esc_(c['RFC']) + '</b> — ' + esc_(c['Nombre o razón social']) + '</li>').join('');
  enviarCorreo_(email, 'Tu RFC registrado — ' + cfg_().NOMBRE_NEGOCIO,
    '<p>Estos son los RFC registrados con este correo:</p><ul>' + lista + '</ul><p>Si no lo has pedido tú, ignora este correo.</p>');
}

function enviarCorreo_(para, asunto, html, adjuntos, cc) {
  const conf = cfg_();
  try {
    if (MailApp.getRemainingDailyQuota() < 1) { Logger.log('Sin cuota de correo: ' + asunto); return false; }
    const m = { to: para, subject: asunto, htmlBody: html, name: conf.NOMBRE_NEGOCIO, replyTo: conf.RESPONDER_A };
    if (adjuntos && adjuntos.length) m.attachments = adjuntos;
    if (cc) m.cc = cc;
    MailApp.sendEmail(m);
    return true;
  } catch (err) {
    Logger.log('Error enviando a ' + para + ': ' + err);
    return false;
  }
}

/** Máximo 3 envíos por hora por clave (evita abusos de la web). */
function permitirEnvio_(clave) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('lim_' + clave) || 0);
  if (n >= 3) return false;
  cache.put('lim_' + clave, String(n + 1), 3600);
  return true;
}

/* ============================ HOJAS ============================ */

let SS_ = null;   // la hoja se abre una sola vez por ejecución (abrirla es lo más lento)
function ss_() {
  if (SS_) return SS_;
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (ss) return (SS_ = ss);
  const id = ID_HOJA || PropertiesService.getScriptProperties().getProperty('ID_HOJA');
  if (!id) throw new Error('No encuentro la hoja. Abre Apps Script desde la hoja (Extensiones > Apps Script) o rellena ID_HOJA.');
  return (SS_ = SpreadsheetApp.openById(id));
}

function hoja_(nombre) {
  const sh = ss_().getSheetByName(nombre);
  if (!sh) throw new Error('Falta la hoja "' + nombre + '". Ejecuta instalar().');
  return sh;
}

function crearHoja_(ss, nombre, columnas) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  sh.getRange(1, 1, 1, columnas.length).setValues([columnas]).setFontWeight('bold').setBackground('#1f4e5f').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}

function crearConfig_(ss) {
  let sh = ss.getSheetByName(HOJAS.CONFIG);
  if (!sh) sh = ss.insertSheet(HOJAS.CONFIG);
  const actual = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) actual[r[0]] = r[1]; });
  const filas = Object.keys(CONFIG_DEFECTO).map(k => [k, actual[k] !== undefined && actual[k] !== '' ? actual[k] : CONFIG_DEFECTO[k]]);
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([['Clave', 'Valor']]).setFontWeight('bold');
  sh.getRange(2, 1, filas.length, 2).setValues(filas);
  sh.setFrozenRows(1);
  olvidarCfg_();
}

function formatear_(ss) {
  const sol = ss.getSheetByName(HOJAS.SOLICITUDES);
  const col = h => COL_SOLICITUDES.indexOf(h) + 1;
  const reglaEstado = SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).setAllowInvalid(false).build();
  sol.getRange(2, col('Estado'), sol.getMaxRows() - 1, 1).setDataValidation(reglaEstado);
  ['Fecha solicitud', 'Fecha estado', 'Fecha emitida'].forEach(h => sol.getRange(2, col(h), sol.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm'));
  sol.getRange(2, col('Folio ticket'), sol.getMaxRows() - 1, 1).setNumberFormat('@');
  const rango = sol.getRange(2, col('Estado'), sol.getMaxRows() - 1, 1);
  const colores = { 'Pendiente': '#fff2cc', 'Emitida': '#cfe2f3', 'Enviada': '#d9ead3', 'Rechazada': '#f4cccc' };
  const reglas = Object.keys(colores).map(e => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(e).setBackground(colores[e]).setRanges([rango]).build());
  sol.setConditionalFormatRules(reglas);

  const cli = ss.getSheetByName(HOJAS.CLIENTES);
  const cc = h => COL_CLIENTES.indexOf(h) + 1;
  cli.getRange(2, cc('Revisión'), cli.getMaxRows() - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(REVISION, true).build());
  cli.getRange(2, cc('CP fiscal'), cli.getMaxRows() - 1, 1).setNumberFormat('@');
  ['Fecha alta', 'Última actualización'].forEach(h => cli.getRange(2, cc(h), cli.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy'));
  const cam = ss.getSheetByName(HOJAS.CAMBIOS);
  cam.getRange(2, COL_CAMBIOS.indexOf('Estado') + 1, cam.getMaxRows() - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(REVISION, true).build());
}

function crearResumen_(ss) {
  let sh = ss.getSheetByName(HOJAS.RESUMEN);
  if (!sh) sh = ss.insertSheet(HOJAS.RESUMEN);
  sh.clear();
  const S = HOJAS.SOLICITUDES;
  const L = h => String.fromCharCode(65 + COL_SOLICITUDES.indexOf(h));
  const ID = L('ID'), F = L('Fecha solicitud'), CLI = L('Nombre o razón social'), FOL = L('Folio ticket'),
    ORI = L('Origen'), EST = L('Estado'), EMI = L('Fecha emitida');
  const R = c => S + '!' + c + '2:' + c;
  const RV = String.fromCharCode(65 + COL_CLIENTES.indexOf('Revisión'));
  sh.getRange('A1').setValue('Cuadro de mando — solicitudes de factura').setFontWeight('bold').setFontSize(14);
  sh.getRange('A3').setValue('Pendientes ahora');
  sh.getRange('B3').setFormula('=COUNTIF(' + R(EST) + ',"Pendiente")');
  sh.getRange('A4').setValue('Tiempo medio hasta emitir (días, sin histórico)');
  sh.getRange('B4').setFormula('=IFERROR(ROUND(AVERAGE(FILTER(' + R(EMI) + '-' + R(F) + ',' + R(EMI) + '<>"",' + R(ORI) + '<>"Histórico")),1),"—")');
  sh.getRange('A5').setValue('Solicitudes este mes');
  sh.getRange('B5').setFormula('=COUNTIFS(' + R(F) + ',">="&EOMONTH(TODAY(),-1)+1,' + R(F) + ',"<"&EOMONTH(TODAY(),0)+1)');
  sh.getRange('A6').setValue('Clientes pendientes de revisar');
  sh.getRange('B6').setFormula('=COUNTIF(' + HOJAS.CLIENTES + '!' + RV + '2:' + RV + ',"Pendiente de revisar")');
  sh.getRange('A3:A6').setFontWeight('bold');

  const rango = S + '!A:' + EMI;
  sh.getRange('A8').setValue('Solicitudes por mes').setFontWeight('bold');
  sh.getRange('A9').setFormula('=IFERROR(QUERY(' + rango + ',"select year(' + F + '), month(' + F + ')+1, count(' + ID + ') where ' + ID +
    ' is not null and ' + F + ' is not null group by year(' + F + '), month(' + F + ')+1 label year(' + F + ') \'Año\', month(' + F +
    ')+1 \'Mes\', count(' + ID + ') \'Solicitudes\'",1),"Sin datos")');

  sh.getRange('E8').setValue('Por estado').setFontWeight('bold');
  sh.getRange('E9').setFormula('=IFERROR(QUERY(' + rango + ',"select ' + EST + ', count(' + ID + ') where ' + ID + ' is not null group by ' +
    EST + ' label ' + EST + ' \'Estado\', count(' + ID + ') \'Solicitudes\'",1),"Sin datos")');

  sh.getRange('H8').setValue('Pendientes (más antiguas primero)').setFontWeight('bold');
  sh.getRange('H9:K9').setValues([['ID', 'Fecha', 'Cliente', 'Folio']]).setFontWeight('bold');
  sh.getRange('H10').setFormula('=IFERROR(SORT(FILTER({' + R(ID) + ',' + R(F) + ',' + R(CLI) + ',' + R(FOL) + '},' + R(EST) + '="Pendiente"),2,TRUE),"Sin pendientes")');
  sh.getRange('I10:I200').setNumberFormat('dd/mm/yyyy');
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
}

/* ============================ UTILIDADES ============================ */

/** Config: se lee de la hoja una vez y se guarda 10 min en caché (antes se abría la hoja en cada llamada,
 *  varias veces por carga de página). Al editar Config (hoja o setConfig_) se borra la caché con olvidarCfg_(). */
let CFG_ = null;
const CFG_CACHE_ = 'cfg_v1';
function cfg_() {
  if (!CFG_) {
    let leido = null;
    try { const t = CacheService.getScriptCache().get(CFG_CACHE_); if (t) leido = JSON.parse(t); } catch (e) { leido = null; }
    if (!leido) {
      leido = {};
      let okHoja = false;
      try {
        const sh = ss_().getSheetByName(HOJAS.CONFIG);
        if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
          if (r[0] && r[1] !== '') leido[String(r[0]).trim()] = String(r[1]).trim();
        });
        okHoja = true;
      } catch (e) { /* usa valores por defecto */ }
      if (okHoja) try { CacheService.getScriptCache().put(CFG_CACHE_, JSON.stringify(leido), 600); } catch (e) { /* sin caché */ }
    }
    CFG_ = leido;
  }
  return Object.assign({}, CONFIG_DEFECTO, CFG_);
}

/** Borra la Config guardada en caché (llamar tras escribir en la hoja Config). */
function olvidarCfg_() {
  CFG_ = null;
  try { CacheService.getScriptCache().remove(CFG_CACHE_); } catch (e) { /* nada */ }
}

function normalizarRFC(s) {
  return String(s == null ? '' : s).toUpperCase().replace(/[ÁÀÄ]/g, 'A').replace(/[ÉÈË]/g, 'E').replace(/[ÍÌÏ]/g, 'I')
    .replace(/[ÓÒÖ]/g, 'O').replace(/[ÚÙÜ]/g, 'U').replace(/[^A-ZÑ&0-9]/g, '');
}

function rfcValido(rfc) {
  const m = /^([A-ZÑ&]{3,4})(\d{2})(\d{2})(\d{2})([A-Z0-9]{3})$/.exec(rfc || '');
  if (!m) return false;
  const mes = Number(m[3]), dia = Number(m[4]);
  return mes >= 1 && mes <= 12 && dia >= 1 && dia <= 31;
}

function tipoRFC(rfc) { return String(rfc).length === 12 ? 'Moral' : 'Física'; }

function enmascararNombre(n) {
  return String(n || '').split(/\s+/).filter(String).map(w => w.length <= 2 ? w : w[0] + '•'.repeat(Math.min(w.length - 1, 5))).join(' ');
}

function enmascararEmail(e) {
  e = String(e || '');
  const at = e.indexOf('@');
  if (at < 1) return '';
  return e.slice(0, Math.min(2, at)) + '•••' + e.slice(at);
}

function validarDatosCliente_(n, conConstancia) {
  if (!n) return 'Faltan tus datos fiscales.';
  const nombre = limpiarNombre_(n.nombre);
  if (nombre.length < 3) return 'Escribe tu nombre o razón social tal como aparece en la Constancia de Situación Fiscal.';
  if (!/^\d{5}$/.test(String(n.cp || '').trim())) return 'El código postal fiscal debe tener 5 dígitos.';
  if (!codigoValido_(n.regimen, REGIMENES)) return 'Elige tu régimen fiscal.';
  if (!codigoValido_(n.uso, USOS_CFDI)) return 'Elige el uso del CFDI.';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(n.email || '').trim())) return 'El correo no es válido.';
  if (conConstancia && (!n.constancia || !n.constancia.base64)) return 'Adjunta tu Constancia de Situación Fiscal (PDF o foto).';
  return '';
}

function emailValido_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e || '').trim()); }

/** Formas de pago del formulario antiguo → las de la web. */
function normalizarPago_(s) {
  const k = sinAcentos_(s).toLowerCase();
  if (/credito/.test(k)) return 'Tarjeta de crédito';
  if (/debito/.test(k)) return 'Tarjeta de débito';
  if (/efectivo/.test(k)) return 'Efectivo';
  if (/definir|ppd/.test(k)) return 'Por definir';
  return String(s || '');
}

/** Clave para comparar nombres: sin tildes, mayúsculas, sin espacios ni signos. */
function claveNombre_(s) { return sinAcentos_(s).toUpperCase().replace(/[^A-Z0-9&]/g, ''); }

function codigoValido_(cod, catalogo) { return catalogo.some(r => r[0] === String(cod)); }
function nombreCatalogo_(cod, catalogo) {
  const r = catalogo.filter(x => x[0] === String(cod))[0];
  return r ? r[0] + ' — ' + r[1] : (cod || '—');
}

function limpiarNombre_(s) {
  return String(s || '').replace(/\s+/g, ' ').trim().toUpperCase().slice(0, 200);
}

function sinAcentos_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function clave_(s) { return sinAcentos_(s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

/** Folio del ticket del TPV: "#1-48349" → "1-48349" (TPV - número, sin límite de cifras). */
function normalizarFolio(s) {
  return String(s == null ? '' : s).toUpperCase().replace(/[#\s]/g, '').replace(/[–—_]/g, '-').replace(/-+/g, '-');
}

function folioValido(f) { return /^\d{1,3}-\d{1,12}$/.test(f || ''); }

function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Evita que un texto del cliente se interprete como fórmula. */
function celda_(v) {
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v == null ? '' : v;
}

function objeto_(cols, fila) { const o = {}; cols.forEach((h, i) => { o[h] = fila[i]; }); return o; }

function leerTabla_(sh) {
  const memo = MEMO_TABLAS_ ? MEMO_TABLAS_[sh.getSheetId()] : null;
  if (memo) return memo.map(o => Object.assign({}, o));
  let filas = [];
  const n = sh.getLastRow();
  if (n >= 2) {
    const v = sh.getRange(1, 1, n, sh.getLastColumn()).getValues(), cols = v[0];
    filas = v.slice(1).map(f => objeto_(cols, f));
  }
  if (MEMO_TABLAS_) MEMO_TABLAS_[sh.getSheetId()] = filas.map(o => Object.assign({}, o));
  return filas;
}

/** Pantallas que leen la misma hoja varias veces (p. ej. Caja: Pagos proveedores 4 veces): dentro de conMemo_
 *  cada hoja se lee una sola vez. Cualquier escritura con agregarFila_/actualizarFila_ vacía lo guardado. */
let MEMO_TABLAS_ = null;
function conMemo_(fn) {
  const antes = MEMO_TABLAS_;
  if (!MEMO_TABLAS_) MEMO_TABLAS_ = {};
  try { return fn(); } finally { MEMO_TABLAS_ = antes; }
}
function olvidarTablas_() { if (MEMO_TABLAS_) Object.keys(MEMO_TABLAS_).forEach(k => { delete MEMO_TABLAS_[k]; }); }

function buscarCliente_(rfc) {
  const sh = hoja_(HOJAS.CLIENTES);
  if (sh.getLastRow() < 2) return null;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, COL_CLIENTES.length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (normalizarRFC(vals[i][0]) === rfc) return { fila: i + 2, datos: objeto_(COL_CLIENTES, vals[i]) };
  }
  return null;
}

function folioDuplicado_(folio) {
  const sh = hoja_(HOJAS.SOLICITUDES);
  if (sh.getLastRow() < 2) return false;
  const cF = COL_SOLICITUDES.indexOf('Folio ticket'), cE = COL_SOLICITUDES.indexOf('Estado');
  const f = String(folio).trim().toUpperCase();
  return sh.getRange(2, 1, sh.getLastRow() - 1, COL_SOLICITUDES.length).getValues()
    .some(r => String(r[cF]).trim().toUpperCase() === f && r[cE] !== 'Rechazada');
}

function agregarFila_(sh, cols, obj) {
  olvidarTablas_();
  sh.appendRow(cols.map(h => celda_(obj[h])));
}

function actualizarFila_(sh, cols, fila, cambios) {
  olvidarTablas_();
  Object.keys(cambios).forEach(k => {
    const c = cols.indexOf(k);
    if (c >= 0) sh.getRange(fila, c + 1).setValue(celda_(cambios[k]));
  });
}

function nuevoId_() {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('SIG_ID') || 1);
  props.setProperty('SIG_ID', String(n + 1));
  return 'S-' + ('00000' + n).slice(-5);
}

function carpeta_() {
  const id = PropertiesService.getScriptProperties().getProperty('ID_CARPETA');
  if (!id) throw new Error('Falta la carpeta. Ejecuta instalar().');
  return DriveApp.getFolderById(id);
}

function guardarArchivo_(f, nombreBase) {
  if (!f || !f.base64) return '';
  const tipo = String(f.tipo || '').toLowerCase();
  if (TIPOS_ARCHIVO.indexOf(tipo) < 0) throw new Error('Tipo de archivo no permitido. Usa foto (JPG/PNG) o PDF.');
  const bytes = Utilities.base64Decode(f.base64);
  const max = (Number(cfg_().TAMANO_MAX_MB) || 8) * 1024 * 1024;
  if (bytes.length > max) throw new Error('El archivo pesa demasiado (máximo ' + cfg_().TAMANO_MAX_MB + ' MB).');
  const ext = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif', 'application/pdf': 'pdf' }[tipo];
  const nombre = nombreBase.replace(/[^A-Za-z0-9Ñ&_\-]/g, '') + '_' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + '.' + ext;
  const archivo = carpeta_().createFile(Utilities.newBlob(bytes, tipo, nombre));
  return archivo.getUrl();
}
