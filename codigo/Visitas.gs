/****************************************************************
 * VISITAS DE LA WEB — contador anónimo de la página pública (web/)
 *  - La web manda un aviso al abrirse (accion «visita») y cuando alguien toca algo
 *    importante (accion «evento»: reservar, WhatsApp, Google Maps, pedir factura…).
 *  - No se guarda nada personal: un identificador al azar por navegador, la página,
 *    de dónde viene (Google, Instagram…) y si es móvil u ordenador.
 *  - Hoja «Visitas web». Se ve en Administración → 🌐 Web.
 ****************************************************************/

const HOJA_VISITAS_ = 'Visitas web';
const COL_VISITAS = ['Fecha', 'Tipo', 'Página / evento', 'Origen', 'Dispositivo', 'Visitante'];
const EVENTOS_WEB_ = { reserva: 'Reserva enviada', whatsapp: 'Tocó WhatsApp', maps: 'Abrió Google Maps', factura: 'Fue a pedir factura', instagram: 'Abrió Instagram', menu: 'Vio fotos del menú', telefono: 'Tocó llamar' };

function hojaVisitas_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_VISITAS_] && !ss_().getSheetByName(HOJA_VISITAS_);
  const sh = asegurarCols_(hojaCon_(HOJA_VISITAS_, COL_VISITAS), COL_VISITAS);
  if (nueva) sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  return sh;
}

/** De dónde viene la visita, a partir de utm_source y del referrer. */
function origenVisita_(d) {
  const u = String(d.utm || '').toLowerCase(), r = String(d.ref || '').toLowerCase();
  if (/maps|gmb|business/.test(u) || /google\.[a-z.]+\/maps|maps\.app\.goo\.gl|maps\.google/.test(r)) return 'Google Maps';
  if (/insta/.test(u) || /instagram\.com/.test(r)) return 'Instagram';
  if (/face|fb/.test(u) || /facebook\.com|fb\.com/.test(r)) return 'Facebook';
  if (/tiktok/.test(u) || /tiktok\.com/.test(r)) return 'TikTok';
  if (/whats|wa/.test(u) || /whatsapp|wa\.me/.test(r)) return 'WhatsApp';
  if (/qr|menu/.test(u)) return 'Código QR';
  if (/google\./.test(r)) return 'Google (búsqueda)';
  if (/bing\.|duckduckgo|yahoo/.test(r)) return 'Otros buscadores';
  if (/brenndhl\.github\.io/.test(r)) return 'App de facturas';
  if (u) return u.slice(0, 30);
  if (r) { const m = /^https?:\/\/([^\/]+)/.exec(r); return m ? m[1].replace(/^www\./, '').slice(0, 40) : 'Otro'; }
  return 'Directo';
}

/** Lo llama doPost. d = {accion:'visita'|'evento', v (id al azar), pag, ref, utm, mov, ev} */
function registrarVisita_(d) {
  const id = String(d.v || '').replace(/[^a-z0-9]/gi, '').slice(0, 24);
  if (!id) return { ok: true };
  const cache = CacheService.getScriptCache();
  if (d.accion === 'evento') {
    const ev = EVENTOS_WEB_[d.ev] ? d.ev : '';
    if (!ev) return { ok: true };
    const k = 'vwe_' + id + '_' + ev;
    if (cache.get(k)) return { ok: true };          // el mismo evento del mismo visitante cuenta 1 vez cada 30 min
    cache.put(k, '1', 1800);
    agregarFila_(hojaVisitas_(), COL_VISITAS, { 'Fecha': new Date(), 'Tipo': 'Evento', 'Página / evento': EVENTOS_WEB_[ev], 'Origen': '', 'Dispositivo': d.mov ? 'Móvil' : 'Ordenador', 'Visitante': id });
    return { ok: true };
  }
  const k = 'vwv_' + id;
  if (cache.get(k)) return { ok: true };            // una visita = una sesión de 30 min (recargar no suma)
  cache.put(k, '1', 1800);
  agregarFila_(hojaVisitas_(), COL_VISITAS, { 'Fecha': new Date(), 'Tipo': 'Visita', 'Página / evento': String(d.pag || 'Inicio').slice(0, 60),
    'Origen': origenVisita_(d), 'Dispositivo': d.mov ? 'Móvil' : 'Ordenador', 'Visitante': id });
  return { ok: true };
}

/** Panel de Administración → 🌐 Web. dias = 7, 30, 90 o 365. */
function panelVisitasWeb(k, dias) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  dias = [7, 30, 90, 365].indexOf(Number(dias)) >= 0 ? Number(dias) : 30;
  const tz = TZ_MX_, dia = f => Utilities.formatDate(f, tz, 'yyyy-MM-dd');
  const hoy = dia(new Date()), ayer = dia(new Date(Date.now() - 86400000));
  const desde = dia(new Date(Date.now() - (dias - 1) * 86400000)), d7 = dia(new Date(Date.now() - 6 * 86400000));
  const filas = leerTabla_(hojaVisitas_()).filter(r => r['Fecha'] instanceof Date).map(r => ({ d: dia(r['Fecha']), tipo: r['Tipo'], que: String(r['Página / evento'] || ''),
    origen: String(r['Origen'] || ''), disp: String(r['Dispositivo'] || ''), v: String(r['Visitante'] || '') }));
  const vis = filas.filter(x => x.tipo === 'Visita'), evs = filas.filter(x => x.tipo === 'Evento');
  const enRango = vis.filter(x => x.d >= desde);
  const unicos = l => new Set(l.map(x => x.v)).size;
  const contar = (l, f) => { const m = {}; l.forEach(x => { const c = f(x) || '—'; m[c] = (m[c] || 0) + 1; }); return Object.keys(m).map(c => [c, m[c]]).sort((a, b) => b[1] - a[1]); };
  const porDia = [];
  for (let i = dias - 1; i >= 0; i--) { const dd = dia(new Date(Date.now() - i * 86400000)); porDia.push({ d: dd, n: vis.filter(x => x.d === dd).length }); }
  const evR = evs.filter(x => x.d >= desde);
  let reservas = 0;
  try { reservas = leerTabla_(hojaReservas_()).filter(r => r['ID'] && r['Creada el'] instanceof Date && dia(r['Creada el']) >= desde).length; } catch (e) { /* sin hoja */ }
  return { ok: true, dias: dias, hoy: vis.filter(x => x.d === hoy).length, ayer: vis.filter(x => x.d === ayer).length,
    dias7: vis.filter(x => x.d >= d7).length, periodo: enRango.length, unicos: unicos(enRango), total: vis.length, totalUnicos: unicos(vis),
    desdeTotal: vis.length ? vis.reduce((a, x) => (x.d < a ? x.d : a), vis[0].d) : '',
    porDia: dias <= 90 ? porDia : [], origenes: contar(enRango, x => x.origen).slice(0, 8), dispositivos: contar(enRango, x => x.disp),
    eventos: contar(evR, x => x.que), reservas: reservas,
    conversion: enRango.length ? Math.round(reservas * 1000 / enRango.length) / 10 : 0 };
}
