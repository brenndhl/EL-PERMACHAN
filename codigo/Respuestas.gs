/****************************************************************
 * «¿QUÉ LE RESPONDO?» (#14) — Administración y Caja.
 *  1. Respuestas fijas (en RespuestasUI.html), con los datos de la hoja «Info restaurante».
 *  2. Si el mensaje trae RFC o número de ticket: estado REAL de la solicitud.
 *  3. IA opcional (API de Claude): solo si existe ANTHROPIC_API_KEY en
 *     Configuración del proyecto → Propiedades del script. Sin clave, todo funciona
 *     con las respuestas fijas. La clave nunca va al repositorio ni al HTML.
 *  4. Aprender: «👍 Sirvió» / «✏️ La cambié» guardan la respuesta en la hoja «Respuestas»;
 *     se usan como ejemplo la próxima vez (en la IA y en las sugerencias fijas).
 ****************************************************************/

const HOJA_INFO_ = 'Info restaurante';
const COL_INFO_ = ['Dato', 'Valor', 'Ayuda'];
const FICHA_CAMPOS_ = [
  ['Acerca de', '', 'Texto de presentación del restaurante para la página web (si se deja vacío, la web usa uno por defecto).'],
  ['Horario', '', 'Días y horas de apertura. Ej.: lunes a domingo de 8:00 a 17:30.'],
  ['Dirección', '', 'Calle, número, colonia y ciudad.'],
  ['Cómo llegar / estacionamiento', '', 'Referencias, enlace de Google Maps, si hay estacionamiento.'],
  ['Teléfono / WhatsApp', '', 'Número para reservaciones y dudas.'],
  ['Menú y precios', '', 'Enlace al menú o los platillos y precios principales.'],
  ['Reservaciones', '', 'Si se aceptan, cómo y con cuánta anticipación.'],
  ['Eventos y grupos', '', 'Si se atienden grupos o eventos, cupo, cómo cotizar.'],
  ['Formas de pago', 'Efectivo, tarjeta de débito y de crédito, y transferencia.', 'Cómo se puede pagar en el restaurante.'],
  ['Propinas', '', 'Si la propina va incluida o es voluntaria; si se puede dejar con tarjeta.'],
  ['Facturas', 'Se piden en la app https://brenndhl.github.io/EL-PERMACHAN/ con el RFC, el número del ticket (abajo a la derecha, p. ej. #1-48349), la forma de pago y una foto del ticket. Tardan de 1 a 3 días hábiles y llegan por correo; también se descargan en «Mis facturas». La Constancia de Situación Fiscal solo se pide la primera vez (y cada 6 meses se pide actualizarla). Los tickets de otro mes hay que consultarlos con la contadora.',
    'Política de facturas que usa la IA.'],
  ['Otros datos', '', 'Cualquier otra cosa útil (wifi, mascotas, área de niños…).']
];
const HOJA_RESP_ = 'Respuestas';
const COL_RESP_ = ['Fecha', 'Quién', 'Mensaje del cliente', 'Respuesta sugerida', 'Respuesta final', 'Fuente', 'Valoración'];
const APP_URL_RESP_ = 'https://brenndhl.github.io/EL-PERMACHAN/';

function hojaInfo_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_INFO_] && !ss_().getSheetByName(HOJA_INFO_);
  const sh = hojaCon_(HOJA_INFO_, COL_INFO_);
  if (nueva) {
    sh.getRange(2, 1, FICHA_CAMPOS_.length, 3).setValues(FICHA_CAMPOS_);
    sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 520); sh.setColumnWidth(3, 360);
    sh.getRange(2, 2, FICHA_CAMPOS_.length, 1).setWrap(true);
  } else if (sh.getLastRow() > 1) {   // campos nuevos de la ficha (p. ej. «Acerca de») en hojas ya creadas
    const ya = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim());
    FICHA_CAMPOS_.filter(f => ya.indexOf(f[0]) < 0).forEach(f => sh.appendRow(f));
  }
  return sh;
}
function hojaRespuestas_() { return hojaCon_(HOJA_RESP_, COL_RESP_); }

/** Ficha del restaurante como objeto {Dato: Valor} (solo los que tienen valor). */
function fichaRestaurante_() {
  const f = {};
  leerTabla_(hojaInfo_()).forEach(r => { const k = String(r['Dato'] || '').trim(), v = String(r['Valor'] || '').trim(); if (k && v) f[k] = v; });
  return f;
}

function claveIA_() { return String(PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY') || '').trim(); }

/** Respuestas guardadas (las que sirvieron o se corrigieron), más recientes primero. */
function respuestasAprendidas_(n) {
  return leerTabla_(hojaRespuestas_()).filter(r => r['Mensaje del cliente'] && r['Respuesta final'])
    .reverse().slice(0, n || 60).map(r => ({ m: String(r['Mensaje del cliente']).slice(0, 400), r: String(r['Respuesta final']).slice(0, 800), v: String(r['Valoración'] || '') }));
}

/** Datos para la pantalla: ficha, respuestas aprendidas y si la IA está activa. */
function respuestasDatos(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const filas = leerTabla_(hojaInfo_()).filter(r => r['Dato']).map(r => [String(r['Dato']), String(r['Valor'] || ''), String(r['Ayuda'] || '')]);
  return { ok: true, duena: esDuena_(k), ficha: fichaRestaurante_(), filas: filas, aprendidas: respuestasAprendidas_(60),
    ia: !!claveIA_(), modelo: String(cfg_().CLAUDE_MODELO || 'claude-haiku-5-5'), app: APP_URL_RESP_ };
}

/** La administradora guarda la ficha del restaurante. valores = {Dato: Valor} */
function respuestasFichaGuardar(k, valores) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  valores = valores || {};
  const sh = hojaInfo_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const dato = String(v[i][0] || '').trim();
    if (dato && Object.prototype.hasOwnProperty.call(valores, dato)) sh.getRange(i + 1, 2).setValue(celda_(String(valores[dato] || '').trim().slice(0, 1500)));
  }
  return { ok: true, ficha: fichaRestaurante_() };
}

/** Guarda una respuesta que sirvió o que se cambió. d = {mensaje, sugerida, final, fuente, valoracion, cajera} */
function respuestasGuardar(k, d) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  d = d || {};
  const final = String(d.final || '').trim();
  if (String(d.mensaje || '').trim().length < 3 || final.length < 3) return { ok: false, error: 'Falta el mensaje del cliente o la respuesta.' };
  const quien = quienCaja_(k, d.cajera) || 'Caja';
  agregarFila_(hojaRespuestas_(), COL_RESP_, { 'Fecha': new Date(), 'Quién': quien, 'Mensaje del cliente': String(d.mensaje).trim().slice(0, 1500),
    'Respuesta sugerida': String(d.sugerida || '').slice(0, 1500), 'Respuesta final': final.slice(0, 1500), 'Fuente': String(d.fuente || '').slice(0, 60),
    'Valoración': d.valoracion === 'Cambiada' ? 'Cambiada' : 'Sirvió' });
  return { ok: true };
}

/* ---------------- Estado real de la solicitud (RFC o ticket en el mensaje) ---------------- */

function buscarEnMensaje_(m) {
  const up = sinAcentos_(m).toUpperCase();
  const rfcs = [];
  (up.match(/[A-ZÑ&]{3,4}[\s.\-]?\d{6}[\s.\-]?[A-Z0-9]{3}/g) || []).forEach(x => { const r = normalizarRFC(x); if (rfcValido(r) && rfcs.indexOf(r) < 0) rfcs.push(r); });
  const tpv = String(cfg_().TPV || '1');
  const folios = [];
  const add = f => { f = normalizarFolio(f); if (folioValido(f) && folios.indexOf(f) < 0) folios.push(f); };
  (up.match(/#?\s?\d{1,3}\s?-\s?\d{3,12}/g) || []).forEach(add);
  let r; const re = /(?:TICKET|FOLIO|NOTA|#)\D{0,12}(\d{3,12})/g;
  while ((r = re.exec(up))) add(tpv + '-' + r[1]);
  return { rfcs: rfcs, folios: folios };
}

/** Busca las solicitudes del mensaje. Devuelve null si el mensaje no trae RFC ni ticket. */
function estadoDesdeMensaje_(m) {
  const b = buscarEnMensaje_(m);
  if (!b.rfcs.length && !b.folios.length) return null;
  const tz = Session.getScriptTimeZone();
  const sols = leerTabla_(hoja_(HOJAS.SOLICITUDES)).filter(s => s['ID'] &&
    (b.rfcs.indexOf(normalizarRFC(s['RFC'])) >= 0 || b.folios.indexOf(normalizarFolio(s['Folio ticket'])) >= 0));
  const t = s => (s['Fecha solicitud'] instanceof Date ? s['Fecha solicitud'].getTime() : 0);
  sols.sort((a, c) => t(c) - t(a));
  const que = [b.rfcs.length ? 'el RFC ' + b.rfcs.join(', ') : '', b.folios.length ? 'el ticket ' + b.folios.map(f => '#' + f).join(', ') : ''].filter(String).join(' ni ');
  if (!sols.length) {
    return { encontrado: false, resumen: 'No hay ninguna solicitud de factura con ' + que + '.',
      respuesta: 'Hola, no encuentro ninguna solicitud de factura con ' + que + '. ¿Me confirma por favor el número del ticket (abajo a la derecha, por ejemplo #1-48349) y su RFC? ' +
        'Si todavía no la ha pedido, puede hacerlo en nuestra app: ' + APP_URL_RESP_ + ' (RFC, número de ticket, forma de pago y foto del ticket).' };
  }
  const f = d => (d instanceof Date ? Utilities.formatDate(d, tz, 'dd/MM/yyyy') : '');
  const frases = [], lineas = [];
  sols.slice(0, 3).forEach(s => {
    const tk = 'del ticket #' + s['Folio ticket'] + (f(s['Fecha solicitud']) ? ' (solicitud del ' + f(s['Fecha solicitud']) + ')' : '');
    const correo = enmascararEmail(s['Email']);
    const dias = t(s) ? Math.floor((Date.now() - t(s)) / 86400000) : null;
    let fr;
    if (s['Estado'] === 'Pendiente') fr = 'la factura ' + tk + ' está en proceso' + (correo ? ' (le llegará a ' + correo + ')' : '') + (dias !== null && dias >= 3 ? '. Ya lleva ' + dias + ' días, así que la reviso con la contadora y le aviso en cuanto la tenga' : '; normalmente tarda de 1 a 3 días hábiles');
    else if (s['Estado'] === 'Enviada' || s['Estado'] === 'Emitida') fr = 'la factura ' + tk + ' ya se ' + (s['Estado'] === 'Enviada' ? 'envió' : 'emitió') + (f(s['Fecha emitida']) ? ' el ' + f(s['Fecha emitida']) : '') + (correo ? ' a ' + correo : '') + '. Si no la ve, revise spam o descárguela en la app, en «Mis facturas»';
    else if (s['Estado'] === 'Rechazada') fr = 'la factura ' + tk + ' no se pudo emitir' + (s['Notas / motivo'] ? ' por este motivo: ' + s['Notas / motivo'] : '') + '. Si lo corrige, puede volver a pedirla en la app';
    else fr = 'la solicitud ' + tk + ' está como «' + s['Estado'] + '»';
    frases.push(fr);
    lineas.push(s['ID'] + ' · ticket ' + s['Folio ticket'] + ' · ' + s['RFC'] + ' · ' + s['Estado'] + (f(s['Fecha emitida']) ? ' el ' + f(s['Fecha emitida']) : '') +
      (dias !== null ? ' · pedida hace ' + dias + ' día' + (dias === 1 ? '' : 's') : '') + (correo ? ' · a ' + correo : '') + (s['Notas / motivo'] ? ' · motivo: ' + s['Notas / motivo'] : ''));
  });
  const cuerpo = frases.length === 1 ? frases[0].charAt(0).toUpperCase() + frases[0].slice(1) + '.' : frases.map((x, i) => (i + 1) + ') ' + x.charAt(0).toUpperCase() + x.slice(1) + '.').join(' ');
  return { encontrado: true, resumen: lineas.join('\n'), respuesta: 'Hola, ya lo revisé: ' + (frases.length === 1 ? cuerpo.charAt(0).toLowerCase() + cuerpo.slice(1) : cuerpo) + ' ¡Gracias por su paciencia!' };
}

/* ---------------- IA (opcional) ---------------- */

function pedirIA_(clave, mensaje, ficha, estado, ejemplos) {
  const negocio = cfg_().NOMBRE_NEGOCIO || 'Restaurante El Permachan';
  const lineasFicha = Object.keys(ficha).map(k => '- ' + k + ': ' + ficha[k]).join('\n') || '(sin datos)';
  const sistema = 'Atiendes el WhatsApp del ' + negocio + ' (México). Escribe la respuesta que la cajera o la administradora pegará en WhatsApp.\n' +
    'Reglas: trato de usted, español de México, amable y concreto, 2 a 4 frases, como mucho un emoji. Responde exactamente a lo que pide el cliente. ' +
    'Usa SOLO los datos de la FICHA y del ESTADO; si falta un dato, dilo con naturalidad y ofrece confirmarlo en un momento. No inventes horarios, precios, direcciones ni plazos. ' +
    'Para pedir una factura, envía a la app ' + APP_URL_RESP_ + '. Si el cliente pide que le reenvíen la factura o que se la manden a otro correo, pide RFC, número de ticket y el correo (o confirma a qué correo se envió si viene en el ESTADO).\n' +
    'Devuelve SOLO un JSON: {"principal": "...", "alternativa": "..."} (la alternativa con otro enfoque o más corta).\n\n' +
    'FICHA DEL RESTAURANTE:\n' + lineasFicha + '\n\nESTADO REAL DE SUS SOLICITUDES DE FACTURA:\n' + (estado ? estado.resumen : '(el mensaje no trae RFC ni número de ticket)') +
    (ejemplos.length ? '\n\nEJEMPLOS DE RESPUESTAS QUE NOS GUSTARON:\n' + ejemplos.map(e => 'Cliente: ' + e.m + '\nRespuesta: ' + e.r).join('\n---\n') : '');
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': clave, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: String(cfg_().CLAUDE_MODELO || 'claude-haiku-5-5'), max_tokens: 700, system: sistema,
      messages: [{ role: 'user', content: 'Mensaje del cliente:\n"""\n' + mensaje + '\n"""' }] })
  });
  if (res.getResponseCode() !== 200) throw new Error('API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  const texto = (JSON.parse(res.getContentText()).content || []).filter(c => c.type === 'text').map(c => c.text).join('').trim();
  const j = /\{[\s\S]*\}/.exec(texto);
  try { const o = JSON.parse(j ? j[0] : texto); if (o.principal) return { principal: String(o.principal).trim(), alternativa: String(o.alternativa || '').trim() }; } catch (e) { /* texto libre */ }
  return { principal: texto, alternativa: '' };
}

/** Lo que devuelve el servidor al pulsar «¿Qué le respondo?»: estado real (si hay RFC/ticket) y respuesta de la IA (si está activa). */
function responderCliente(k, mensaje) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const m = String(mensaje || '').trim().slice(0, 2000);
  if (m.length < 3) return { ok: false, error: 'Escribe o pega primero lo que te dijo el cliente.' };
  let estado = null;
  try { estado = estadoDesdeMensaje_(m); } catch (e) { Logger.log(e); }
  const salida = { ok: true, estado: estado ? estado.respuesta : '', estadoResumen: estado ? estado.resumen : '', encontrado: !!(estado && estado.encontrado), ia: null, iaError: '' };
  const clave = claveIA_();
  if (clave) {
    try {
      const ej = respuestasAprendidas_(30).filter(e => e.v === 'Cambiada').slice(0, 6).concat(respuestasAprendidas_(30).filter(e => e.v !== 'Cambiada').slice(0, 3));
      salida.ia = pedirIA_(clave, m, fichaRestaurante_(), estado ? { resumen: estado.respuesta } : null, ej);
    } catch (e) { salida.iaError = String(e && e.message || e).slice(0, 200); Logger.log(e); }
  }
  return salida;
}
