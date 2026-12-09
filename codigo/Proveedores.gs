/****************************************************************
 * PROVEEDORES (#11) — quién nos factura y a quién escribir por temas de facturas.
 * Lo ven y lo mantienen Administración y Caja. Caja puede ver, añadir y editar;
 * solo la administradora puede borrar. La lista también alimenta el campo
 * «Proveedor» de los pagos y pedidos de Caja (así no se repiten nombres).
 ****************************************************************/

const HOJA_PROV_ = 'Proveedores';
const COL_PROV = ['ID', 'Nombre', 'Tipo', 'Correo facturas', 'Teléfono', 'Notas', 'Actualizado el', 'Actualizado por', 'RFC'];
const RFC_RE_ = /^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$/;
const TIPOS_PROV_ = ['Gas', 'Pollo', 'Marisco', 'Mercancía', 'Internet', 'Otro'];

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
  const nueva = !ss_().getSheetByName(HOJA_PROV_);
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
    whatsapp: wa ? '52' + wa.num : '', tels: nums.map(n => ({ num: n.num, texto: n.texto })), rfc: String(r['RFC'] || '').trim().toUpperCase() };
}

/** Proveedores tal cual están en la hoja (sin facturas). */
function proveedoresBase_() {
  return leerTabla_(hojaProveedores_()).filter(r => r['ID'] && r['Nombre']).map(filaProv_);
}

function proveedoresLista_() {
  const lista = proveedoresBase_();
  let fp = {};
  try { fp = facturasProvResumen_(lista); } catch (e) { Logger.log(e); }
  return lista
    .map(p => { const f = fp[p.id]; p.facturas = f ? { n: f.n, ultima: f.ultima, hist: f.hist, mes: f.mes || null } : null; return p; })
    .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
}

/** Nombre tal como está en la lista de proveedores (si coincide sin mayúsculas/acentos); si no, el escrito. */
function nombreProveedor_(nombre) {
  const k = claveNombre_(nombre);
  if (!k) return String(nombre || '').trim();
  try {
    const p = proveedoresBase_().filter(x => claveNombre_(x.nombre) === k)[0];
    if (p) return p.nombre;
  } catch (e) { Logger.log(e); }
  return String(nombre || '').trim();
}

/** Lista para la pantalla (Caja y Administración). */
function proveedoresDatos(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  return { ok: true, duena: esDuena_(k), tipos: TIPOS_PROV_, lista: proveedoresLista_() };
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
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaProveedores_(), v = sh.getDataRange().getValues();
    const iN = COL_PROV.indexOf('Nombre'), clave = claveNombre_(nombre);
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) !== String(p.id || '') && v[i][0] && claveNombre_(v[i][iN]) === clave)
        return { ok: false, error: 'Ya existe el proveedor «' + v[i][iN] + '». Edítalo en vez de crear otro.' };
    }
    const datos = { 'Nombre': nombre, 'Tipo': tipo, 'Correo facturas': correo, 'Teléfono': tel, 'Notas': notas, 'Actualizado el': new Date(), 'Actualizado por': quien, 'RFC': rfc };
    if (p.id) {
      for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(p.id)) {
        actualizarFila_(sh, COL_PROV, i + 1, datos);
        actividad_(quien, 'Proveedor editado', p.id + ' · ' + nombre);
        return { ok: true, id: String(p.id), mensaje: 'Proveedor guardado.' };
      }
      return { ok: false, error: 'No encuentro ese proveedor (¿lo borraron?). Recarga la lista.' };
    }
    datos['ID'] = sigId_('SIG_PROV', 'PR-');
    agregarFila_(sh, COL_PROV, datos);
    actividad_(quien, 'Proveedor nuevo', datos['ID'] + ' · ' + nombre);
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
