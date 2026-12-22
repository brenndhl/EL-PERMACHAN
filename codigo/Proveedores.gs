/****************************************************************
 * PROVEEDORES (#11) — quién nos factura y a quién escribir por temas de facturas.
 * Lo ven y lo mantienen Administración y Caja. Caja puede ver, añadir y editar;
 * solo la administradora puede borrar. La lista también alimenta el campo
 * «Proveedor» de los pagos y pedidos de Caja (así no se repiten nombres).
 ****************************************************************/

const HOJA_PROV_ = 'Proveedores';
const COL_PROV = ['ID', 'Nombre', 'Tipo', 'Correo facturas', 'Teléfono', 'Notas', 'Actualizado el', 'Actualizado por', 'RFC', 'Otros nombres'];
const RFC_RE_ = /^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$/;
const TIPOS_PROV_ = ['Gas', 'Pollo', 'Marisco', 'Mercancía', 'Internet', 'Otro'];
// Palabras con las que la cajera suele apuntar los pagos de cada tipo (si solo hay un proveedor de ese tipo, es él).
const PALABRAS_TIPO_ = { 'Gas': ['GAS'], 'Pollo': ['POLLO', 'POLLOS'], 'Marisco': ['MARISCO', 'MARISCOS', 'PESCADO'],
  'Mercancía': ['MERCANCIA', 'ABARROTES'], 'Internet': ['INTERNET', 'WIFI', 'WI FI', 'FIBRA', 'FIBRA OPTICA'] };

// Datos que ya teníamos (dic 2026). Los que faltan quedan apuntados para completarlos.
const PROV_INICIALES_ = [
  ['Distribuidora Bahía Kino', 'Marisco', 'informes@mariscosbahiakino.com.mx',
    'Ventas suc. 477 854 5000 (WhatsApp) · Oficina 477 641 5002 · Ruta 477 980 1234', ''],
  ['Pollo (nombre por confirmar)', 'Pollo', 'slpzpollonova@live.com.mx', '', 'Correo probable: confirmar que es el del proveedor del pollo y poner su nombre.'],
  ['Gas (por completar)', 'Gas', '', '', 'Faltan nombre, correo y teléfono para facturas.'],
  ['Mercancía (por completar)', 'Mercancía', '', '', 'Faltan nombre, correo y teléfono para facturas.'],
  ['Internet (por completar)', 'Internet', '', '', 'Faltan nombre, correo y teléfono para facturas.']
];

function hojaProveedores_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_PROV_] && !ss_().getSheetByName(HOJA_PROV_);
  const sh = asegurarCols_(hojaCon_(HOJA_PROV_, COL_PROV), COL_PROV);
  if (nueva) {
    sh.getRange(2, COL_PROV.indexOf('Teléfono') + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    const ahora = new Date();
    PROV_INICIALES_.forEach(p => agregarFila_(sh, COL_PROV, { 'ID': sigId_('SIG_PROV', 'PR-'), 'Nombre': p[0], 'Tipo': p[1], 'Correo facturas': p[2],
      'Teléfono': p[3], 'Notas': p[4], 'Actualizado el': ahora, 'Actualizado por': 'Datos iniciales' }));
  }
  return sh;
}

/** Teléfonos: uno o varios separados por «·», coma, punto y coma o «/». Cada uno con 10 dígitos (México);
 *  se acepta +52 delante. Puede llevar texto (Oficina, Ruta, WhatsApp…). */
function telefonosProv_(txt) {
  const partes = String(txt || '').split(/[·•;,|\/\n]+/).map(s => s.trim()).filter(String);
  const nums = [];
  for (let i = 0; i < partes.length; i++) {
    const p = partes[i];
    let d = p.replace(/\D/g, '');
    if (d.length === 12 && d.indexOf('52') === 0) d = d.slice(2);
    else if (d.length === 13 && d.indexOf('521') === 0) d = d.slice(3);
    if (d.length !== 10) return { error: 'El teléfono «' + p + '» debe tener 10 dígitos (México), por ejemplo 477 854 5000.' };
    nums.push({ num: d, texto: p, wa: /whats|\bwa\b/i.test(p) });
  }
  return { numeros: nums };
}

function filaProv_(r) {
  const t = telefonosProv_(r['Teléfono']);
  const nums = t.numeros || [];
  const wa = nums.filter(n => n.wa)[0] || nums[0];
  return { id: String(r['ID']), nombre: String(r['Nombre'] || ''), tipo: String(r['Tipo'] || 'Otro'), correo: String(r['Correo facturas'] || ''),
    telefono: String(r['Teléfono'] || ''), notas: String(r['Notas'] || ''), actualizado: fmtFecha_(r['Actualizado el'], true), por: String(r['Actualizado por'] || ''),
    whatsapp: wa ? '52' + wa.num : '', tels: nums.map(n => ({ num: n.num, texto: n.texto })), rfc: String(r['RFC'] || '').trim().toUpperCase(), alias: aliasProv_(r['Otros nombres']) };
}

/** «Otros nombres»: nombres con los que también se le conoce (separados por coma, punto y coma o «·»). */
function aliasProv_(txt) {
  const out = [], vistos = {};
  String(txt || '').split(/[,;·•\n]+/).map(s => s.replace(/\s+/g, ' ').trim()).forEach(a => {
    const k = claveNombre_(a); if (k && !vistos[k]) { vistos[k] = 1; out.push(a.slice(0, 80)); }
  });
  return out;
}

/** Proveedor de la lista que corresponde a un nombre escrito a mano (pago, pedido, factura):
 *  1) nombre u «otros nombres» iguales (sin mayúsculas ni acentos);
 *  2) el nombre es el tipo («Gas», «Wifi», «Marisco»…) y solo hay un proveedor de ese tipo;
 *  3) un nombre contiene al otro (más de 4 letras). */
function provPorNombre_(lista, nombre) {
  const limpio = String(nombre || '').replace(/^Proveedor nuevo:\s*/i, '');
  const k = claveNombre_(limpio);
  if (!k) return null;
  const claves = p => [p.nombre].concat(p.alias || []).map(claveNombre_).filter(String);
  const igual = lista.filter(p => claves(p).indexOf(k) >= 0)[0];
  if (igual) return igual;
  const pal = ' ' + normTxt_(limpio) + ' ';
  for (const t in PALABRAS_TIPO_) {
    if (!PALABRAS_TIPO_[t].some(w => pal.indexOf(' ' + w + ' ') >= 0)) continue;
    const delTipo = lista.filter(p => p.tipo === t);
    if (delTipo.length === 1) return delTipo[0];
  }
  if (k.length <= 4) return null;
  return lista.filter(p => claves(p).some(c => c.length > 4 && (c.indexOf(k) >= 0 || k.indexOf(c) >= 0)))[0] || null;
}

/** Pone en «Pagos proveedores» y «Pedidos» el nombre de la lista de proveedores
 *  (así «Marisco», «Mariscos Bahía» y «DISTRIBUIDORA BAHIA KINO» cuentan como uno solo). Devuelve cuántos cambió. */
function unificarNombresProv_(lista) {
  lista = lista || proveedoresBase_();
  if (!lista.length) return 0;
  let n = 0;
  [hojaPagoProv_(), hojaPedidos_()].forEach(sh => {
    if (sh.getLastRow() < 2) return;
    const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], c = cab.indexOf('Proveedor');
    if (c < 0) return;
    const rg = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1), v = rg.getValues();
    let cambio = false;
    v.forEach(f => {
      const actual = String(f[0] || '').trim(); if (!actual) return;
      const p = provPorNombre_(lista, actual);
      if (p && p.nombre !== actual) { f[0] = p.nombre; cambio = true; n++; }
    });
    if (cambio) rg.setValues(v);
  });
  return n;
}

/** Nombres de pagos y pedidos que no son de ningún proveedor de la lista (para unirlos a mano). */
function nombresSueltosProv_(lista) {
  const m = {};
  const ver = (nombre, imp) => {
    const n = String(nombre || '').trim(), k = claveNombre_(n);
    if (!k || provPorNombre_(lista, n)) return;
    const x = m[k] || (m[k] = { nombre: n, n: 0, total: 0 });
    x.n++; x.total = Math.round((x.total + (imp || 0)) * 100) / 100;
  };
  leerTabla_(hojaPagoProv_()).forEach(r => { if (r['ID']) ver(r['Proveedor'], num_(r['Importe'])); });
  leerTabla_(hojaPedidos_()).forEach(r => { if (r['ID']) ver(r['Proveedor'], 0); });
  return Object.keys(m).map(k => m[k]).sort((a, b) => b.n - a.n);
}

/** Proveedores tal cual están en la hoja (sin facturas). */
function proveedoresBase_() {
  return leerTabla_(hojaProveedores_()).filter(r => r['ID'] && r['Nombre']).map(filaProv_);
}

function proveedoresLista_() {
  try { unirProveedoresConocidos_(); } catch (e) { Logger.log('No se pudieron unir los repetidos: ' + e); }
  const lista = proveedoresBase_();
  try { unificarNombresProv_(lista); } catch (e) { Logger.log('No se pudieron unificar nombres: ' + e); }
  let fp = {};
  try { fp = facturasProvResumen_(lista); } catch (e) { Logger.log(e); }
  return lista
    .map(p => { const f = fp[p.id]; p.facturas = f ? { n: f.n, ultima: f.ultima, hist: f.hist, mes: f.mes || null } : null; return p; })
    .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
}

/** Nombre tal como está en la lista de proveedores (por nombre, otros nombres o tipo, ver provPorNombre_); si no, el escrito. */
function nombreProveedor_(nombre) {
  const k = claveNombre_(nombre);
  if (!k) return String(nombre || '').trim();
  try {
    const p = provPorNombre_(proveedoresBase_(), nombre);
    if (p) return p.nombre;
  } catch (e) { Logger.log(e); }
  return String(nombre || '').trim();
}

/** Lista para la pantalla (Caja y Administración). */
function proveedoresDatos(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const lista = proveedoresLista_();
  let sueltos = [];
  try { sueltos = nombresSueltosProv_(lista); } catch (e) { Logger.log(e); }
  return { ok: true, duena: esDuena_(k), tipos: TIPOS_PROV_, lista: lista, sueltos: sueltos };
}

/** Alta o edición. p = {id?, nombre, tipo, correo, telefono, notas} */
function proveedorGuardar(k, p, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  p = p || {};
  const nombre = String(p.nombre || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  if (nombre.length < 2) return { ok: false, error: 'Escribe el nombre del proveedor.' };
  const tipo = TIPOS_PROV_.indexOf(p.tipo) >= 0 ? p.tipo : 'Otro';
  const correo = String(p.correo || '').trim().toLowerCase();
  if (correo && !emailValido_(correo)) return { ok: false, error: 'El correo para facturas no es válido.' };
  const tel = String(p.telefono || '').replace(/\s+/g, ' ').trim().slice(0, 200);
  const t = telefonosProv_(tel);
  if (t.error) return { ok: false, error: t.error };
  const notas = String(p.notas || '').trim().slice(0, 500);
  const rfc = String(p.rfc || '').replace(/[\s-]/g, '').toUpperCase();
  if (rfc && !RFC_RE_.test(rfc)) return { ok: false, error: 'El RFC no es válido (12 o 13 caracteres, p. ej. VAJE530928PW5).' };
  const alias = aliasProv_(p.alias).filter(a => claveNombre_(a) !== claveNombre_(nombre));
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaProveedores_(), v = sh.getDataRange().getValues();
    const iN = COL_PROV.indexOf('Nombre'), iA = COL_PROV.indexOf('Otros nombres'), clave = claveNombre_(nombre);
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === String(p.id || '') || !v[i][0]) continue;
      if (claveNombre_(v[i][iN]) === clave)
        return { ok: false, error: 'Ya existe el proveedor «' + v[i][iN] + '». Edítalo en vez de crear otro.' };
      const suyas = [claveNombre_(v[i][iN])].concat(aliasProv_(iA >= 0 ? v[i][iA] : '').map(claveNombre_));
      const choca = alias.filter(a => suyas.indexOf(claveNombre_(a)) >= 0)[0] || (suyas.indexOf(clave) >= 0 ? nombre : '');
      if (choca) return { ok: false, error: '«' + choca + '» ya es otro nombre de «' + v[i][iN] + '». Si son el mismo proveedor, usa «Unir con otro proveedor».' };
    }
    const datos = { 'Nombre': nombre, 'Tipo': tipo, 'Correo facturas': correo, 'Teléfono': tel, 'Notas': notas, 'Actualizado el': new Date(), 'Actualizado por': quien, 'RFC': rfc, 'Otros nombres': alias.join(', ') };
    if (p.id) {
      for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(p.id)) {
        const antes = String(v[i][iN] || '');
        if (antes && claveNombre_(antes) !== clave && !alias.some(a => claveNombre_(a) === claveNombre_(antes))) { alias.push(antes); datos['Otros nombres'] = alias.join(', '); }
        actualizarFila_(sh, COL_PROV, i + 1, datos);
        actividad_(quien, 'Proveedor editado', p.id + ' · ' + nombre);
        try { unificarNombresProv_(); } catch (e) { Logger.log(e); }
        return { ok: true, id: String(p.id), mensaje: 'Proveedor guardado.' };
      }
      return { ok: false, error: 'No encuentro ese proveedor (¿lo borraron?). Recarga la lista.' };
    }
    datos['ID'] = sigId_('SIG_PROV', 'PR-');
    agregarFila_(sh, COL_PROV, datos);
    actividad_(quien, 'Proveedor nuevo', datos['ID'] + ' · ' + nombre);
    try { unificarNombresProv_(); } catch (e) { Logger.log(e); }
    return { ok: true, id: datos['ID'], mensaje: 'Proveedor dado de alta.' };
  } finally { lock.releaseLock(); }
}

/** Borrar: solo la administradora. */
function proveedorBorrar(k, id) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede borrar proveedores.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaProveedores_(), v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      actividad_('Administración', 'Proveedor borrado', id + ' · ' + v[i][1]);
      return { ok: true, mensaje: 'Proveedor borrado. Sus pagos y pedidos se conservan.' };
    }
    return { ok: false, error: 'No encuentro ese proveedor.' };
  } finally { lock.releaseLock(); }
}

/** Un nombre suelto de los pagos/pedidos (p. ej. «Coca») pasa a ser otro nombre de un proveedor de la lista. */
function proveedorAgregarNombre(k, id, nombre, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  nombre = String(nombre || '').replace(/\s+/g, ' ').trim().slice(0, 80);
  if (!claveNombre_(nombre)) return { ok: false, error: 'Falta el nombre.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaProveedores_(), v = sh.getDataRange().getValues(), iN = COL_PROV.indexOf('Nombre'), iA = COL_PROV.indexOf('Otros nombres');
    for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) {
      const alias = aliasProv_(v[i][iA]);
      if (claveNombre_(v[i][iN]) !== claveNombre_(nombre) && !alias.some(a => claveNombre_(a) === claveNombre_(nombre))) alias.push(nombre);
      actualizarFila_(sh, COL_PROV, i + 1, { 'Otros nombres': alias.join(', '), 'Actualizado el': new Date(), 'Actualizado por': quien });
      actividad_(quien, 'Proveedor: otro nombre', id + ' · ' + v[i][iN] + ' ← ' + nombre);
      const n = unificarNombresProv_();
      return { ok: true, mensaje: '«' + nombre + '» ahora cuenta como «' + v[i][iN] + '»' + (n ? ' (' + n + ' pago' + (n === 1 ? '' : 's') + '/pedido' + (n === 1 ? '' : 's') + ' actualizados).' : '.') };
    }
    return { ok: false, error: 'No encuentro ese proveedor. Recarga la lista.' };
  } finally { lock.releaseLock(); }
}

/** Une dos proveedores que son el mismo: «idSeVa» se borra (va a la Papelera) y sus nombres, RFC, correo y teléfono
 *  pasan a «idQueda». Pagos, pedidos y facturas quedan con el nombre de «idQueda». */
function proveedorUnir(k, idQueda, idSeVa, cajera) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  if (!idQueda || !idSeVa || String(idQueda) === String(idSeVa)) return { ok: false, error: 'Elige el otro proveedor.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const r = unirProv_(idQueda, idSeVa, quien);
    if (r.ok) try { unificarNombresProv_(); } catch (e) { Logger.log(e); }
    return r;
  } finally { lock.releaseLock(); }
}

/** Une «idSeVa» dentro de «idQueda» (sin permisos ni bloqueo: lo llaman proveedorUnir y unirProveedoresConocidos_). */
function unirProv_(idQueda, idSeVa, quien) {
  {
    const sh = hojaProveedores_(), v = sh.getDataRange().getValues(), cab = v[0];
    let iQ = -1, iV = -1;
    for (let i = 1; i < v.length; i++) { if (String(v[i][0]) === String(idQueda)) iQ = i; if (String(v[i][0]) === String(idSeVa)) iV = i; }
    if (iQ < 0 || iV < 0) return { ok: false, error: 'No encuentro uno de los dos proveedores. Recarga la lista.' };
    const q = objeto_(cab, v[iQ]), x = objeto_(cab, v[iV]);
    const rq = String(q['RFC'] || '').trim().toUpperCase(), rx = String(x['RFC'] || '').trim().toUpperCase();
    if (rq && rx && rq !== rx) return { ok: false, error: 'Tienen RFC distinto (' + rq + ' y ' + rx + '): son dos empresas, no se pueden unir.' };
    const alias = aliasProv_([q['Otros nombres'], x['Nombre'], x['Otros nombres']].join(', ')).filter(a => claveNombre_(a) !== claveNombre_(q['Nombre']));
    const tels = [q['Teléfono'], x['Teléfono']].map(t => String(t || '').trim()).filter(String);
    const notas = [q['Notas'], x['Notas']].map(t => String(t || '').trim()).filter(String);
    const cambios = { 'Otros nombres': alias.join(', '), 'RFC': rq || rx, 'Correo facturas': String(q['Correo facturas'] || '') || String(x['Correo facturas'] || ''),
      'Teléfono': tels.filter((t, j) => tels.indexOf(t) === j).join(' · ').slice(0, 200), 'Notas': notas.filter((t, j) => notas.indexOf(t) === j).join(' · ').slice(0, 500),
      'Tipo': String(q['Tipo'] || 'Otro') === 'Otro' && x['Tipo'] ? x['Tipo'] : q['Tipo'], 'Actualizado el': new Date(), 'Actualizado por': quien };
    actualizarFila_(sh, COL_PROV, iQ + 1, cambios);
    const datos = {}; cab.forEach((h, j) => { const c = v[iV][j]; datos[h] = c instanceof Date ? { fecha: c.toISOString() } : c; });
    agregarFila_(hojaPapelera_(), COL_PAPELERA, { 'Borrado el': new Date(), 'Qué': 'Proveedor', 'ID': String(idSeVa), 'Resumen': x['Nombre'] + ' (unido con ' + q['Nombre'] + ')',
      'Borrado por': quien, 'Motivo': 'Unido con ' + idQueda, 'Hoja': sh.getName(), 'Datos': JSON.stringify(datos) });
    sh.deleteRow(iV + 1);
    actividad_(quien, 'Proveedores unidos', idSeVa + ' · ' + x['Nombre'] + ' → ' + idQueda + ' · ' + q['Nombre']);
    return { ok: true, mensaje: '«' + x['Nombre'] + '» unido con «' + q['Nombre'] + '». Sus pagos y facturas ya cuentan juntos.' };
  }
}

/* -------- Repetidos que nos dijo Brenda (11/12/2026): se unen una sola vez, solos. -------- */
const PROV_MISMOS_ = [
  { tipo: 'Pollo', nombres: ['Pollo', 'Pollo Nova'] },
  { tipo: 'Gas', nombres: ['Gas', 'J. Jesús Vázquez', 'J. Jesús Vazques', 'Jesús Vázquez', 'Jesús Alejandro Vázquez Vargas'] },
  { tipo: 'Marisco', nombres: ['Marisco', 'Mariscos', 'Distribuidora Bahía Kino'] }
];
const MARCA_MISMOS_ = 'PROV_MISMOS_20261211';

function unirProveedoresConocidos_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(MARCA_MISMOS_)) return;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (props.getProperty(MARCA_MISMOS_)) return;
    const pal = s => ' ' + normTxt_(s) + ' ';
    PROV_MISMOS_.forEach(g => {
      const claves = g.nombres.map(claveNombre_);
      const esDelGrupo = p => [p.nombre].concat(p.alias || []).some(n => claves.indexOf(claveNombre_(n)) >= 0 ||
        g.nombres.some(m => pal(n).indexOf(pal(m)) >= 0));
      const miembros = proveedoresBase_().filter(esDelGrupo);
      if (!miembros.length) return;
      const puntos = p => (p.rfc ? 100 : 0) + (/por (completar|confirmar)/i.test(p.nombre) ? 0 : 10) + (claves.indexOf(claveNombre_(p.nombre)) >= 0 ? 0 : 5) + p.nombre.length / 100;
      miembros.sort((a, b) => puntos(b) - puntos(a));
      const queda = miembros[0];
      miembros.slice(1).forEach(m => { const r = unirProv_(queda.id, m.id, 'Automático (repetidos)'); if (!r.ok) Logger.log(r.error); });
      const sh = hojaProveedores_(), v = sh.getDataRange().getValues(), cab = v[0];
      for (let i = 1; i < v.length; i++) if (String(v[i][0]) === queda.id) {
        const fila = objeto_(cab, v[i]);
        const alias = aliasProv_([fila['Otros nombres']].concat(g.nombres).join(', ')).filter(a => claveNombre_(a) !== claveNombre_(fila['Nombre']));
        const cambios = { 'Otros nombres': alias.join(', ') };
        if (!fila['Tipo'] || fila['Tipo'] === 'Otro') cambios['Tipo'] = g.tipo;
        actualizarFila_(sh, COL_PROV, i + 1, cambios);
      }
    });
    props.setProperty(MARCA_MISMOS_, new Date().toISOString());
  } finally { lock.releaseLock(); }
  try { unificarNombresProv_(); } catch (e) { Logger.log(e); }
}
