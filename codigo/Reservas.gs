/****************************************************************
 * WEB DEL RESTAURANTE: MENÚ Y RESERVAS (#22)
 *  - La web pública (carpeta web/ en GitHub Pages) lee el menú con  EXEC?v=web  y manda reservas con POST.
 *  - Hoja «Menú»: Categoría, Platillo, Descripción, Precio, Disponible (SI/NO). Se edita directo en la hoja.
 *  - Hoja «Reservas»: las ve y gestiona Caja y Administración (pestaña Reservas).
 * Ajustes en Config (todos opcionales):
 *   RESERVA_HORA_APERTURA (08:00) · RESERVA_HORA_CIERRE (17:30) · RESERVA_ANTICIPO_MIN (60: última reserva 60 min antes del cierre
 *   y mínimo 60 min de anticipación) · RESERVA_MAX_PERSONAS (12 por reserva) · RESERVA_MAX_FRANJA (40 personas por hora; 0 = sin límite)
 *   RESERVA_CIERRE_DIAS (otra hora de cierre por día, p. ej. «0=16:30» para el domingo; es el valor por defecto)
 *   RESERVA_DIAS_CERRADO (días sin reservas, números 0=domingo … 6=sábado, separados por coma; vacío = abierto todos)
 ****************************************************************/

const HOJA_MENU_ = 'Menú';
const COL_MENU = ['Categoría', 'Platillo', 'Descripción', 'Precio', 'Disponible'];
const HOJA_RESERVAS_ = 'Reservas';
const COL_RESERVAS = ['ID', 'Creada el', 'Nombre', 'Teléfono', 'Fecha', 'Hora', 'Personas', 'Comentarios', 'Estado', 'Atendida por'];
const ESTADOS_RESERVA_ = ['Pendiente', 'Confirmada', 'Cancelada'];

function hojaMenu_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_MENU_] && !ss_().getSheetByName(HOJA_MENU_);
  const sh = hojaCon_(HOJA_MENU_, COL_MENU);
  if (nueva) {
    sh.getRange(2, 1, 1, 5).setValues([['Ejemplo', 'Platillo de ejemplo (bórralo y escribe el tuyo)', 'Descripción corta', 150, 'NO']]);
    sh.getRange(2, 4, sh.getMaxRows() - 1, 1).setNumberFormat('$#,##0.00');
  }
  return sh;
}
function hojaReservas_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_RESERVAS_] && !ss_().getSheetByName(HOJA_RESERVAS_);
  const sh = asegurarCols_(hojaCon_(HOJA_RESERVAS_, COL_RESERVAS), COL_RESERVAS);
  if (nueva) {
    sh.getRange(2, 2, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange(2, 4, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    sh.getRange(2, 6, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  }
  return sh;
}

function ajustesReserva_() {
  const c = cfg_(), n = (k, d) => { const v = Number(String(c[k] === undefined || c[k] === '' ? d : c[k]).replace(',', '.')); return isNaN(v) ? d : v; };
  const hm = (k, d) => { const m = /^(\d{1,2}):(\d{2})$/.exec(String(c[k] || d)); return m ? Number(m[1]) * 60 + Number(m[2]) : 0; };
  return { abre: hm('RESERVA_HORA_APERTURA', '08:00'), cierra: hm('RESERVA_HORA_CIERRE', '17:30'), anticipo: n('RESERVA_ANTICIPO_MIN', 60),
    maxPersonas: n('RESERVA_MAX_PERSONAS', 12), maxFranja: n('RESERVA_MAX_FRANJA', 40),
    cerrado: String(c.RESERVA_DIAS_CERRADO || '').split(',').map(x => x.trim()).filter(String).map(Number),
    cierreDia: cierresPorDia_(c.RESERVA_CIERRE_DIAS === undefined || c.RESERVA_CIERRE_DIAS === '' ? '0=16:30' : c.RESERVA_CIERRE_DIAS) };
}

/** RESERVA_CIERRE_DIAS: días con otra hora de cierre, «día=HH:MM» separados por coma (0=domingo … 6=sábado). Por defecto «0=16:30» (domingo). */
function cierresPorDia_(txt) {
  const o = {};
  String(txt || '').split(',').forEach(x => { const m = /^\s*([0-6])\s*=\s*(\d{1,2}):(\d{2})\s*$/.exec(x); if (m) o[Number(m[1])] = Number(m[2]) * 60 + Number(m[3]); });
  return o;
}
function cierreDe_(a, dia) { return a.cierreDia[dia] !== undefined ? a.cierreDia[dia] : a.cierra; }
function hhmm_(min) { return ('0' + Math.floor(min / 60)).slice(-2) + ':' + ('0' + (min % 60)).slice(-2); }

/** Datos públicos para la web: ficha, menú y reglas de reserva. */
function datosWeb_() {
  const ficha = fichaRestaurante_(), a = ajustesReserva_();
  const menu = leerTabla_(hojaMenu_()).filter(r => r['Platillo'] && String(r['Disponible']).toUpperCase() !== 'NO')
    .map(r => ({ categoria: String(r['Categoría'] || 'Menú'), platillo: String(r['Platillo']), descripcion: String(r['Descripción'] || ''), precio: num_(r['Precio']) }));
  return { negocio: String(cfg_().NOMBRE_NEGOCIO || ''), ficha: { horario: ficha['Horario'] || '', direccion: ficha['Dirección'] || '', telefono: ficha['Teléfono / WhatsApp'] || '',
      llegar: ficha['Cómo llegar / estacionamiento'] || '', acerca: ficha['Acerca de'] || '', pagos: ficha['Formas de pago'] || '', eventos: ficha['Eventos y grupos'] || '' }, menu: menu,
    reservas: { abre: hhmm_(a.abre), ultima: hhmm_(a.cierra - a.anticipo), maxPersonas: a.maxPersonas, cerrado: a.cerrado, hoy: hoyMx_(), fechasCerrado: FECHAS_CERRADO_.filter(f => f >= hoyMx_()),
      ultimaDia: Object.keys(a.cierreDia).reduce((o, d) => { o[d] = hhmm_(a.cierreDia[d] - a.anticipo); return o; }, {}) } };
}

function jsonWeb_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** POST de la web: cuerpo texto JSON {nombre, telefono, fecha, hora, personas, comentarios, web (trampa anti-spam)} */
function doPost(e) {
  let d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return jsonWeb_({ ok: false, error: 'Datos no válidos.' }); }
  if (d.accion === 'visita' || d.accion === 'evento') { try { return jsonWeb_(registrarVisita_(d)); } catch (err) { Logger.log(err); return jsonWeb_({ ok: true }); } }
  return jsonWeb_(reservaPublica_(d));
}

function reservaPublica_(d) {
  if (d.web) return { ok: true };                                    // campo trampa: los robots lo rellenan
  const a = ajustesReserva_();
  const nombre = String(d.nombre || '').replace(/\s+/g, ' ').trim().slice(0, 80);
  const tel = String(d.telefono || '').replace(/\D/g, '');
  const tel10 = tel.length >= 10 ? tel.slice(-10) : '';
  const fecha = String(d.fecha || ''), hora = String(d.hora || '');
  const personas = Math.floor(Number(d.personas));
  const com = String(d.comentarios || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  if (nombre.length < 2) return { ok: false, error: 'Escribe tu nombre.' };
  if (!tel10) return { ok: false, error: 'Escribe tu teléfono o WhatsApp (10 dígitos).' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha) || !/^\d{1,2}:\d{2}$/.test(hora)) return { ok: false, error: 'Elige la fecha y la hora.' };
  if (!(personas >= 1)) return { ok: false, error: 'Indica cuántas personas.' };
  if (personas > a.maxPersonas) return { ok: false, error: 'Para más de ' + a.maxPersonas + ' personas, escríbenos por WhatsApp.' };
  if (FECHAS_CERRADO_.indexOf(fecha) >= 0) return { ok: false, error: 'Ese día estaremos cerrados. Elige otra fecha.' };
  const dia = fechaMediodia_(fecha).getDay();
  if (a.cerrado.indexOf(dia) >= 0) return { ok: false, error: 'Ese día no tomamos reservas.' };
  const [h, m] = hora.split(':').map(Number), min = h * 60 + m;
  const cierra = cierreDe_(a, dia);
  if (min < a.abre || min > cierra - a.anticipo) return { ok: false, error: 'Ese día reservamos entre las ' + hhmm_(a.abre) + ' y las ' + hhmm_(cierra - a.anticipo) + '.' };
  const ahoraMx = new Date(Utilities.formatDate(new Date(), TZ_MX_, "yyyy-MM-dd'T'HH:mm:ss"));
  const cuando = new Date(fecha + 'T' + ('0' + h).slice(-2) + ':' + ('0' + m).slice(-2) + ':00');
  if (cuando - ahoraMx < a.anticipo * 60000) return { ok: false, error: 'Reserva con al menos ' + a.anticipo + ' minutos de anticipación.' };
  if (cuando - ahoraMx > 90 * 86400000) return { ok: false, error: 'Solo se puede reservar con hasta 90 días de anticipación.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaReservas_();
    if (a.maxFranja > 0) {
      const ya = leerTabla_(sh).filter(r => r['ID'] && r['Estado'] !== 'Cancelada' && ymd_(r['Fecha']) === fecha && String(r['Hora']).split(':')[0] === String(h)).reduce((s, r) => s + num_(r['Personas']), 0);
      if (ya + personas > a.maxFranja) return { ok: false, error: 'Esa hora ya está llena. Prueba con otra hora o escríbenos por WhatsApp.' };
    }
    const id = sigId_('SIG_RESERVA', 'R-');
    agregarFila_(sh, COL_RESERVAS, { 'ID': id, 'Creada el': new Date(), 'Nombre': nombre, 'Teléfono': tel10, 'Fecha': fechaMediodia_(fecha), 'Hora': hhmm_(min), 'Personas': personas, 'Comentarios': com, 'Estado': 'Pendiente' });
    try { enviarCorreo_(String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_), 'Reserva nueva: ' + nombre + ' · ' + fecha + ' ' + hhmm_(min), '<p>' + esc_(nombre) + ' · ' + personas + ' personas · ' + esc_(fecha) + ' ' + hhmm_(min) + '<br>Tel/WhatsApp: ' + tel10 + (com ? '<br>' + esc_(com) : '') + '</p><p>Confírmala en Caja o Administración → Reservas.</p>'); } catch (err) { Logger.log(err); }
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

function reservaFila_(r) {
  return { id: String(r['ID']), nombre: String(r['Nombre']), telefono: String(r['Teléfono']), fecha: r['Fecha'] instanceof Date ? ymd_(r['Fecha']) : String(r['Fecha']),
    hora: String(r['Hora']), personas: num_(r['Personas']), comentarios: String(r['Comentarios'] || ''), estado: String(r['Estado'] || 'Pendiente'), por: String(r['Atendida por'] || '') };
}

/** Lista para Caja y Administración: de hace 1 día en adelante. */
function reservasDatos(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const desde = Utilities.formatDate(new Date(Date.now() - 86400000), TZ_MX_, 'yyyy-MM-dd');
  const lista = leerTabla_(hojaReservas_()).filter(r => r['ID']).map(reservaFila_).filter(r => r.fecha >= desde)
    .sort((a, b) => (a.fecha + a.hora < b.fecha + b.hora ? -1 : 1));
  return { ok: true, hoy: hoyMx_(), lista: lista, pendientes: lista.filter(r => r.estado === 'Pendiente').length };
}

function reservaEstado(k, id, estado, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  if (ESTADOS_RESERVA_.indexOf(estado) < 0) return { ok: false, error: 'Estado no válido.' };
  const sh = hojaReservas_(), v = leerTabla_(sh);
  for (let i = 0; i < v.length; i++) if (String(v[i]['ID']) === String(id)) {
    actualizarFila_(sh, COL_RESERVAS, i + 2, { 'Estado': estado, 'Atendida por': quien });
    actividad_(quien, 'Reserva ' + estado.toLowerCase(), id + ' · ' + v[i]['Nombre']);
    return { ok: true };
  }
  return { ok: false, error: 'No encuentro esa reserva.' };
}
