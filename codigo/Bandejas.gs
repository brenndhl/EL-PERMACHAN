/****************************************************************
 * CLIENTES: BANDEJAS DE TRABAJO (#13) — solo la app de Administración.
 *  · Por revisar        → Revisión = «Pendiente de revisar»
 *  · Por dar de alta    → RFC que piden factura pero no están en Clientes
 *  · Por modificar      → filas de la hoja Cambios pendientes (aplicar / descartar)
 *  · Correo nuevo       → solicitudes «[Enviar a otro correo: X — registrado: Y]»
 *  · Sin constancia / CSF de más de 6 meses
 *  · Datos incompletos  → sin CP, sin régimen o sin correo
 ****************************************************************/

const CAMPOS_CLIENTE_EDITABLES_ = ['Nombre o razón social', 'CP fiscal', 'Régimen fiscal', 'Uso CFDI', 'Email'];
const RE_OTRO_CORREO_ = /\[Enviar a otro correo:\s*([^\s\]]+)\s*[—–-]+\s*registrado:\s*([^\]]*)\]/i;
const RFC_GENERICOS_ = ['XAXX010101000', 'XEXX010101000'];

function clientesTodos_() {
  const sh = hoja_(HOJAS.CLIENTES);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  return sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues().map(f => objeto_(cab, f)).filter(d => d['RFC']) : [];
}

/** Correos que ya están decididos para el cliente (registrado, extra, quitado o ignorado). */
function correosDecididos_(d) {
  return [String(d['Email'] || '').trim().toLowerCase()].concat(listaCorreos_(d['Correos extra']), listaCorreos_(d['Correos quitados']), listaCorreos_(d['Correos ignorados']));
}

function panelBandejas(k) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const clientes = clientesTodos_();
  const porRfc = {};
  clientes.forEach(d => { porRfc[normalizarRFC(d['RFC'])] = d; });
  const sols = leerTabla_(hoja_(HOJAS.SOLICITUDES)).filter(s => s['ID']);
  const t = s => (s['Fecha solicitud'] instanceof Date ? s['Fecha solicitud'].getTime() : 0);
  const ultimaPorRfc = {};
  sols.forEach(s => { const r = normalizarRFC(s['RFC']); ultimaPorRfc[r] = Math.max(ultimaPorRfc[r] || 0, t(s)); });

  // Por dar de alta: RFC válidos en Solicitudes que no están en Clientes
  const alta = {};
  sols.forEach(s => {
    const r = normalizarRFC(s['RFC']);
    if (!rfcValido(r) || porRfc[r] || RFC_GENERICOS_.indexOf(r) >= 0) return;
    const a = alta[r] || (alta[r] = { rfc: r, n: 0, t: -1 });
    a.n++;
    if (t(s) >= a.t) {
      const m = RE_OTRO_CORREO_.exec(String(s['Comentario'] || ''));
      a.t = t(s); a.nombre = s['Nombre o razón social'] || ''; a.email = m ? '' : String(s['Email'] || ''); a.uso = s['Uso CFDI'] || 'G03';
      a.ultima = fmtFecha_(s['Fecha solicitud']); a.id = s['ID'];
    }
    if (!a.email && emailValido_(s['Email'])) a.email = String(s['Email']);
  });

  // Por modificar: hoja Cambios pendiente de revisar
  const shCam = hoja_(HOJAS.CAMBIOS);
  const vCam = shCam.getLastRow() > 1 ? shCam.getRange(2, 1, shCam.getLastRow() - 1, COL_CAMBIOS.length).getValues() : [];
  const modificar = [];
  vCam.forEach((f, i) => {
    const o = objeto_(COL_CAMBIOS, f);
    if (o['Estado'] !== 'Pendiente de revisar') return;
    const r = normalizarRFC(o['RFC']), d = porRfc[r];
    const campo = String(o['Campo'] || '');
    modificar.push({ fila: i + 2, fecha: fmtFecha_(o['Fecha'], true), rfc: r || String(o['RFC'] || ''), nombre: d ? d['Nombre o razón social'] : '',
      campo: campo, antes: String(o['Valor anterior'] == null ? '' : o['Valor anterior']), ahora: String(o['Valor nuevo'] == null ? '' : o['Valor nuevo']),
      origen: o['Origen'] || '', revertible: !!d && CAMPOS_CLIENTE_EDITABLES_.indexOf(campo) >= 0 });
  });
  modificar.reverse();

  // Correo nuevo por añadir
  const correo = {};
  sols.forEach(s => {
    const m = RE_OTRO_CORREO_.exec(String(s['Comentario'] || ''));
    if (!m) return;
    const x = m[1].trim().toLowerCase().replace(/[.,;]+$/, ''), r = normalizarRFC(s['RFC']), d = porRfc[r];
    if (!d || !emailValido_(x) || correosDecididos_(d).indexOf(x) >= 0) return;
    const key = r + '|' + x;
    const c = correo[key] || (correo[key] = { rfc: r, correo: x, nombre: d['Nombre o razón social'], registrado: d['Email'] || '', n: 0, ids: [], t: 0 });
    c.n++; c.ids.push(s['ID']);
    if (t(s) > c.t) { c.t = t(s); c.ultima = fmtFecha_(s['Fecha solicitud']); }
  });

  // Constancia e incompletos
  const conActividad = d => Object.assign(filaClientePanel_(d), { ultimaSolicitud: ultimaPorRfc[normalizarRFC(d['RFC'])] ? fmtFecha_(new Date(ultimaPorRfc[normalizarRFC(d['RFC'])])) : '',
    activo: (ultimaPorRfc[normalizarRFC(d['RFC'])] || 0) > Date.now() - DIAS_CSF_ * 86400000, t: ultimaPorRfc[normalizarRFC(d['RFC'])] || 0 });
  const ordenar = l => l.sort((a, b) => b.t - a.t);
  const revisar = ordenar(clientes.filter(d => d['Revisión'] === 'Pendiente de revisar').map(conActividad));
  const csf = ordenar(clientes.filter(d => !d['Constancia'] || csfVencida_(d)).map(conActividad));
  const incompletos = ordenar(clientes.filter(d => !/^\d{5}$/.test(String(d['CP fiscal'] || '').trim()) || !codigoValido_(String(d['Régimen fiscal'] || ''), REGIMENES) || !emailValido_(d['Email'])).map(conActividad));
  const listaAlta = Object.keys(alta).map(r => alta[r]).sort((a, b) => b.t - a.t);
  const listaCorreo = Object.keys(correo).map(x => correo[x]).sort((a, b) => b.t - a.t);

  return { ok: true,
    conteos: { revisar: revisar.length, alta: listaAlta.length, modificar: modificar.length, correo: listaCorreo.length,
      csf: csf.length, csfActivos: csf.filter(c => c.activo).length, incompletos: incompletos.length },
    revisar: revisar.slice(0, 150), alta: listaAlta.slice(0, 150), modificar: modificar.slice(0, 200), correo: listaCorreo.slice(0, 150),
    csf: csf.slice(0, 150), incompletos: incompletos.slice(0, 150), regimenes: REGIMENES, usos: USOS_CFDI };
}

/** Aplicar (dejar el valor nuevo) o descartar (volver al anterior) un cambio de la hoja Cambios. */
function panelCambio(k, fila, accion, ref) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (['aplicar', 'descartar'].indexOf(accion) < 0) return { ok: false, error: 'Acción no válida.' };
  ref = ref || {};
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hoja_(HOJAS.CAMBIOS);
    const coincide = o => normalizarRFC(o['RFC']) === normalizarRFC(ref.rfc) && String(o['Campo']) === String(ref.campo) && String(o['Valor nuevo']) === String(ref.ahora);
    let n = Number(fila), o = null;
    if (n >= 2 && n <= sh.getLastRow()) { o = objeto_(COL_CAMBIOS, sh.getRange(n, 1, 1, COL_CAMBIOS.length).getValues()[0]); if (!coincide(o)) o = null; }
    if (!o) {   // la hoja se movió: se busca la fila
      const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COL_CAMBIOS.length).getValues() : [];
      for (let i = v.length - 1; i >= 0 && !o; i--) { const x = objeto_(COL_CAMBIOS, v[i]); if (x['Estado'] === 'Pendiente de revisar' && coincide(x)) { o = x; n = i + 2; } }
    }
    if (!o) return { ok: false, error: 'No encuentro ese cambio. Recarga la bandeja.' };
    if (o['Estado'] !== 'Pendiente de revisar') return { ok: true, yaEstaba: true };
    const rfc = normalizarRFC(o['RFC']), campo = String(o['Campo']);
    const c = clienteCompleto_(rfc);
    let nota = '';
    if (c && CAMPOS_CLIENTE_EDITABLES_.indexOf(campo) >= 0) {
      const actual = String(c.datos[campo] == null ? '' : c.datos[campo]);
      const cambio = {};
      if (accion === 'aplicar' && actual !== String(o['Valor nuevo'])) cambio[campo] = o['Valor nuevo'];
      if (accion === 'descartar') {
        if (actual === String(o['Valor nuevo'])) cambio[campo] = o['Valor anterior'];
        else nota = 'El cliente ya tiene otro valor en ' + campo + ' (' + actual + '): no se ha tocado.';
      }
      if (Object.keys(cambio).length) { cambio['Última actualización'] = new Date(); setCliente_(c.fila, cambio); }
    }
    sh.getRange(n, COL_CAMBIOS.indexOf('Estado') + 1).setValue(accion === 'aplicar' ? 'Revisado' : 'Descartado');
    // Si ya no quedan cambios pendientes de ese RFC, el cliente queda revisado.
    if (c && c.datos['Revisión'] === 'Pendiente de revisar') {
      const quedan = sh.getRange(2, 1, sh.getLastRow() - 1, COL_CAMBIOS.length).getValues()
        .some(f => normalizarRFC(f[1]) === rfc && f[COL_CAMBIOS.indexOf('Estado')] === 'Pendiente de revisar');
      if (!quedan) setCliente_(c.fila, { 'Revisión': 'Revisado' });
    }
    return { ok: true, nota: nota };
  } finally { lock.releaseLock(); }
}

/** Correo nuevo de un cliente: añadirlo como extra, hacerlo principal o ignorarlo. */
function panelCorreoNuevo(k, rfcTexto, correo, accion) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (['extra', 'principal', 'ignorar'].indexOf(accion) < 0) return { ok: false, error: 'Acción no válida.' };
  const rfc = normalizarRFC(rfcTexto), x = String(correo || '').trim().toLowerCase();
  if (!emailValido_(x)) return { ok: false, error: 'Correo no válido.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const c = clienteCompleto_(rfc);
    if (!c) return { ok: false, error: 'No encuentro el cliente ' + rfc + '.' };
    const d = c.datos, hoy = new Date();
    const principal = String(d['Email'] || '').trim().toLowerCase();
    let extra = listaCorreos_(d['Correos extra']);
    const quitados = listaCorreos_(d['Correos quitados']).filter(e => e !== x);
    const log = (campo, antes, ahora) => agregarFila_(hoja_(HOJAS.CAMBIOS), COL_CAMBIOS,
      { 'Fecha': hoy, 'RFC': rfc, 'Campo': campo, 'Valor anterior': antes, 'Valor nuevo': ahora, 'Estado': 'Revisado', 'Origen': 'Panel' });
    if (accion === 'ignorar') {
      const ign = listaCorreos_(d['Correos ignorados']); if (ign.indexOf(x) < 0) ign.push(x);
      setCliente_(c.fila, { 'Correos ignorados': ign.join(', ') });
      return { ok: true, mensaje: 'Ignorado: ' + x + ' no se añade a ' + rfc + '.' };
    }
    if (accion === 'extra') {
      const antes = extra.join(', ');
      if (x !== principal && extra.indexOf(x) < 0) extra.push(x);
      setCliente_(c.fila, { 'Correos extra': extra.join(', '), 'Correos quitados': quitados.join(', '), 'Última actualización': hoy });
      log('Correos extra', antes, extra.join(', '));
      return { ok: true, mensaje: x + ' añadido a ' + rfc + '. Ya puede entrar en «Mis facturas» con ese correo.' };
    }
    const antesExtra = extra.join(', ');
    extra = extra.filter(e => e !== x);
    if (emailValido_(principal) && principal !== x && extra.indexOf(principal) < 0) extra.unshift(principal);
    setCliente_(c.fila, { 'Email': x, 'Correos extra': extra.join(', '), 'Correos quitados': quitados.join(', '), 'Última actualización': hoy });
    log('Email', principal, x);
    if (antesExtra !== extra.join(', ')) log('Correos extra', antesExtra, extra.join(', '));
    return { ok: true, mensaje: x + ' es ahora el correo principal de ' + rfc + (principal ? ' (' + principal + ' pasa a otros correos).' : '.') };
  } finally { lock.releaseLock(); }
}
