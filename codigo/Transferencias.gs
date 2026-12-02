/****************************************************************
 * PAGOS POR TRANSFERENCIA (#12) — la cajera apunta lo que los clientes pagan
 * por transferencia; Administración lo ve al momento, filtra por fechas,
 * corrige y borra. El total del día se ofrece también en el corte de caja.
 ****************************************************************/

const HOJA_TRANSF_ = 'Transferencias';
const COL_TRANSF = ['ID', 'Fecha pago', 'Monto', 'Nombre de quien paga', 'Registrado por', 'Registrado el'];

function hojaTransf_() {
  const nueva = !ss_().getSheetByName(HOJA_TRANSF_);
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
    ts: r['Registrado el'] instanceof Date ? r['Registrado el'].getTime() : 0 };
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
    lista: lista.slice(0, 400).map(t => ({ id: t.id, fecha: t.fecha, monto: t.monto, nombre: t.nombre, por: t.por, registrado: t.registrado })) };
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
    const id = sigId_('SIG_TRANSF', 'T-');
    agregarFila_(hojaTransf_(), COL_TRANSF, { 'ID': id, 'Fecha pago': fechaMediodia_(v.fecha), 'Monto': v.monto, 'Nombre de quien paga': v.nombre,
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
