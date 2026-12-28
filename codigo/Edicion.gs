/****************************************************************
 * CORREGIR Y BORRAR — pagos, pedidos, transferencias, proveedores, cortes,
 * reservas y solicitudes de factura.
 *  - Un único editor para todo (EditarUI.html): la pantalla pide el registro con
 *    registroVer(), lo guarda con registroGuardar() o lo borra con registroBorrar().
 *  - Lo borrado no se pierde: va a la hoja «Papelera» y la administradora puede
 *    restaurarlo (Administración → 🗑 Papelera).
 *  - Cajera: puede corregir y borrar lo que todavía no está cerrado (pagos sin pagar
 *    o pagados hoy, pedidos sin recibir o recibidos hoy, transferencias de los
 *    últimos 3 días sin confirmar por el banco, cortes sin validar de los últimos
 *    3 días, reservas y proveedores). La administradora puede con todo.
 *  - Todo queda en «Actividad caja» y, si la cajera borra algo, le llega un aviso
 *    a la administradora. Los pagos corregidos o borrados se avisan en el mismo hilo (PagosAviso.gs).
 ****************************************************************/

const HOJA_PAPELERA_ = 'Papelera';
const COL_PAPELERA = ['Borrado el', 'Qué', 'ID', 'Resumen', 'Borrado por', 'Motivo', 'Hoja', 'Datos'];

function hojaPapelera_() { return asegurarCols_(hojaCon_(HOJA_PAPELERA_, COL_PAPELERA), COL_PAPELERA); }

function esDeHoy_(f) { return f instanceof Date && ymd_(f) === ymd_(new Date()); }
function haceDias_(f, n) { return f instanceof Date && (Date.now() - f.getTime()) <= n * 86400000; }

/** Campos: [clave, etiqueta, tipo, columna, opciones]. Tipos: texto, largo, dinero, fecha, hora, entero, email, tel, sel, prov */
const TIPOS_EDIT_ = {
  pago: {
    nombre: 'Pago a proveedor', hoja: () => hojaPagoProv_(),
    campos: [['proveedor', 'Proveedor', 'prov', 'Proveedor'], ['importe', 'Importe ($)', 'dinero', 'Importe'], ['concepto', 'Concepto', 'texto', 'Concepto'],
      ['correo', 'Correo del proveedor', 'email', 'Correo proveedor'], ['limite', 'Pagar antes del', 'fecha', 'Fecha límite'], ['tipo', 'Qué es', 'sel', 'Tipo', ['Proveedor', 'Compra de pedido']]],
    duena: [['estado', 'Estado', 'sel', 'Estado', ['Pendiente', 'Pagado']], ['pagado', 'Fecha de pago', 'fecha', 'Fecha pago']],
    cajaPuede: r => r['Estado'] !== 'Pagado' || esDeHoy_(r['Fecha pago']) || esDeHoy_(r['Fecha solicitud']),
    porQue: 'Este pago ya está pagado: solo la administradora puede cambiarlo.',
    resumen: r => r['Proveedor'] + ' · $' + num_(r['Importe']).toFixed(2) + (r['Concepto'] ? ' · ' + r['Concepto'] : '')
  },
  pedido: {
    nombre: 'Pedido', hoja: () => hojaPedidos_(),
    campos: [['producto', 'Producto', 'texto', 'Producto'], ['cantidad', 'Cantidad', 'texto', 'Cantidad'], ['proveedor', 'Proveedor', 'prov', 'Proveedor'], ['notas', 'Notas', 'texto', 'Notas']],
    duena: [['estado', 'Estado', 'sel', 'Estado', ['Pendiente', 'Pedido', 'Recibido']]],
    cajaPuede: r => r['Estado'] !== 'Recibido' || esDeHoy_(r['Fecha recibido']),
    porQue: 'Este pedido ya se recibió: solo la administradora puede cambiarlo.',
    resumen: r => r['Producto'] + (r['Cantidad'] ? ' · ' + r['Cantidad'] : '') + (r['Proveedor'] ? ' · ' + r['Proveedor'] : '')
  },
  transf: {
    nombre: 'Transferencia', hoja: () => hojaTransf_(),
    campos: [['monto', 'Monto ($)', 'dinero', 'Monto'], ['fecha', 'Fecha del pago', 'fecha', 'Fecha pago'], ['nombre', 'Nombre de quien paga', 'texto', 'Nombre de quien paga']],
    cajaPuede: r => String(r['Confirmada']).toUpperCase() !== 'SI' && String(r['Origen']) !== 'Banco' && haceDias_(r['Registrado el'], 3),
    porQue: 'Solo se pueden corregir las transferencias de los últimos 3 días que el banco aún no confirmó. Pídeselo a la administradora.',
    resumen: r => '$' + num_(r['Monto']).toFixed(2) + ' · ' + fmtFecha_(r['Fecha pago']) + (r['Nombre de quien paga'] ? ' · ' + r['Nombre de quien paga'] : '')
  },
  proveedor: {
    nombre: 'Proveedor', hoja: () => hojaProveedores_(),
    campos: [['nombre', 'Nombre', 'texto', 'Nombre'], ['tipo', 'Tipo', 'sel', 'Tipo', ['Gas', 'Pollo', 'Marisco', 'Mercancía', 'Internet', 'Otro']], ['correo', 'Correo para facturas', 'email', 'Correo facturas'],
      ['telefono', 'Teléfono / WhatsApp', 'tel', 'Teléfono'], ['notas', 'Notas', 'largo', 'Notas'],
      ['alias', 'Otros nombres (separados por coma)', 'texto', 'Otros nombres']],
    cajaPuede: () => true,
    resumen: r => r['Nombre'] + (r['Tipo'] ? ' · ' + r['Tipo'] : '')
  },
  corte: {
    nombre: 'Corte de caja', hoja: () => hojaCortes_(), id: r => r['Fecha'] instanceof Date ? ymd_(r['Fecha']) : '',
    campos: [['efectivo', 'Efectivo que entró ($)', 'dinero', 'Efectivo del día']],   // lo de tarjeta no se edita: se borra el corte y se guarda otra vez
    cajaPuede: r => !(r['Validado el'] instanceof Date) && r['Fecha'] instanceof Date && (Date.now() - r['Fecha'].getTime()) <= 3 * 86400000,
    porQue: 'Solo se pueden borrar los cortes de los últimos 3 días que aún no se validaron con Santander.',
    resumen: r => 'Corte del ' + fmtFecha_(r['Fecha']) + ' · tarjeta $' + num_(r['Tarjeta']).toFixed(2)
  },
  reserva: {
    nombre: 'Reserva', hoja: () => hojaReservas_(),
    campos: [['nombre', 'Nombre', 'texto', 'Nombre'], ['telefono', 'Teléfono / WhatsApp', 'tel', 'Teléfono'], ['fecha', 'Fecha', 'fecha', 'Fecha'], ['hora', 'Hora', 'hora', 'Hora'],
      ['personas', 'Personas', 'entero', 'Personas'], ['comentarios', 'Comentarios', 'texto', 'Comentarios'], ['estado', 'Estado', 'sel', 'Estado', ['Pendiente', 'Confirmada', 'Cancelada']]],
    cajaPuede: () => true,
    resumen: r => r['Nombre'] + ' · ' + fmtFecha_(r['Fecha']) + ' ' + r['Hora'] + ' · ' + r['Personas'] + ' pers.'
  },
  solicitud: {
    nombre: 'Solicitud de factura', hoja: () => hoja_(HOJAS.SOLICITUDES), soloPanel: true,
    campos: [['folio', 'Folio del ticket', 'folio', 'Folio ticket'], ['email', 'Correo donde se envía', 'email', 'Email'], ['whatsapp', 'WhatsApp del cliente (10 dígitos)', 'tel', 'WhatsApp'], ['pago', 'Forma de pago', 'sel', 'Forma de pago', FORMAS_PAGO],
      ['uso', 'Uso del CFDI', 'sel', 'Uso CFDI', USOS_CFDI.map(u => u[0])], ['comentario', 'Comentario', 'largo', 'Comentario'], ['notas', 'Notas / motivo', 'largo', 'Notas / motivo']],
    resumen: r => r['ID'] + ' · ' + r['Nombre o razón social'] + ' · ticket ' + r['Folio ticket']
  }
};

/** Fila del registro: {sh, fila, cab, d} o null. */
function filaRegistro_(t, id) {
  const sh = t.hoja(), v = sh.getDataRange().getValues(), cab = v[0].map(String);
  for (let i = 1; i < v.length; i++) {
    const d = objeto_(cab, v[i]);
    const rid = t.id ? t.id(d) : String(d['ID']);
    if (rid && String(rid) === String(id)) return { sh: sh, fila: i + 1, cab: cab, d: d, crudo: v[i] };
  }
  return null;
}

/** ¿Quién es y qué puede hacer? → {quien, editar, borrar, porQue} */
function permisoRegistro_(k, t, d, cajera) {
  const duena = esDuena_(k);
  if (t.soloPanel) {
    const ok = esPanel_(k);
    return { quien: ok ? (duena ? 'Administración' : 'Contadora') : '', editar: ok, borrar: ok, duena: duena };
  }
  if (!esCajaODuena_(k)) return { quien: '' };
  const quien = quienCaja_(k, cajera);
  if (!quien) return { quien: '', sinCajera: true };
  if (duena) return { quien: quien, editar: true, borrar: true, duena: true };
  const puede = t.cajaPuede ? !!t.cajaPuede(d) : false;
  return { quien: quien, editar: puede, borrar: puede, porQue: puede ? '' : (t.porQue || 'Solo la administradora puede cambiarlo.') };
}

function valorCampo_(tipo, v) {
  if (v instanceof Date) return tipo === 'hora' ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm') : ymd_(v);
  if (tipo === 'dinero' || tipo === 'entero') return v === '' ? '' : num_(v);
  return String(v == null ? '' : v);
}

/** Para abrir el editor. */
function registroVer(k, tipo, id, cajera) {
  const t = TIPOS_EDIT_[tipo];
  if (!t) return { ok: false, error: 'No se puede editar esto.' };
  const f = filaRegistro_(t, id);
  if (!f) return { ok: false, error: 'No lo encuentro: puede que ya se haya borrado. Actualiza la pantalla.' };
  const p = permisoRegistro_(k, t, f.d, cajera);
  if (p.sinCajera) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
  if (!p.quien) return { ok: false, error: 'Este enlace no es válido.' };
  const campos = t.campos.concat(p.duena && t.duena ? t.duena : []).map(c => ({ k: c[0], label: c[1], tipo: c[2], valor: valorCampo_(c[2], f.d[c[3]]), opciones: c[2] === 'prov' ? provListaMenu_().map(x => x[0]) : (c[4] || null), etiquetas: c[2] === 'prov' ? provListaMenu_().map(x => x[2]) : null }));
  return { ok: true, tipo: tipo, id: String(id), titulo: t.nombre, resumen: t.resumen(f.d), campos: campos, editar: !!p.editar && campos.length > 0, borrar: !!p.borrar, porQue: p.porQue || '' };
}

function normalizarCampo_(c, v) {
  const tipo = c[2], et = c[1];
  v = v == null ? '' : v;
  switch (tipo) {
    case 'dinero': { const n = num_(v); if (!(n > 0)) throw new Error(et + ': escribe un importe mayor que 0.'); if (n > 10000000) throw new Error(et + ': revisa el importe.'); return n; }
    case 'entero': { const n = Math.floor(Number(v)); if (!(n >= 1 && n <= 500)) throw new Error(et + ': escribe un número válido.'); return n; }
    case 'fecha': { const s = String(v).trim(); if (!s) return ''; if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error(et + ': fecha no válida.'); return fechaMediodia_(s); }
    case 'hora': { const s = String(v).trim(); if (!/^\d{1,2}:\d{2}$/.test(s)) throw new Error(et + ': hora no válida (ej. 14:30).'); return ('0' + s).slice(-5); }
    case 'email': { const s = String(v).trim().toLowerCase(); if (s && !emailValido_(s)) throw new Error(et + ': el correo no es válido.'); return s; }
    case 'tel': { const s = String(v).replace(/\s+/g, ' ').trim().slice(0, 200); return s; }
    case 'sel': { const s = String(v); if ((c[4] || []).indexOf(s) < 0) throw new Error(et + ': elige una opción.'); return s; }
    case 'prov': { const s = String(v).replace(/\s+/g, ' ').trim().slice(0, 100); return s ? nombreProveedor_(s) : ''; }
    case 'folio': { const s = normalizarFolio(v); if (!folioValido(s)) throw new Error(et + ': el folio no es válido (ej. 1-48349).'); return s; }
    case 'largo': return String(v).trim().slice(0, 500);
    default: return String(v).replace(/\s+/g, ' ').trim().slice(0, 200);
  }
}

/** Guarda los cambios. datos = {clave: valor}. confirmado: ya revisó un importe de pago alto. */
function registroGuardar(k, tipo, id, datos, cajera, confirmado) {
  const t = TIPOS_EDIT_[tipo];
  if (!t) return { ok: false, error: 'No se puede editar esto.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const f = filaRegistro_(t, id);
    if (!f) return { ok: false, error: 'No lo encuentro: puede que ya se haya borrado. Actualiza la pantalla.' };
    const p = permisoRegistro_(k, t, f.d, cajera);
    if (p.sinCajera) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
    if (!p.quien) return { ok: false, error: 'Este enlace no es válido.' };
    if (!p.editar) return { ok: false, error: p.porQue || 'No tienes permiso para cambiar esto.' };
    datos = datos || {};
    const campos = t.campos.concat(p.duena && t.duena ? t.duena : []);
    const cambios = {}, texto = [];
    try {
      campos.forEach(c => {
        if (!(c[0] in datos)) return;
        const nuevo = normalizarCampo_(c, datos[c[0]]);
        const antes = valorCampo_(c[2], f.d[c[3]]), despues = valorCampo_(c[2], nuevo);
        if (String(antes) !== String(despues)) { cambios[c[3]] = nuevo; texto.push(c[1] + ': ' + (antes === '' ? '—' : antes) + ' → ' + (despues === '' ? '—' : despues)); }
      });
    } catch (e) { return { ok: false, error: e.message }; }
    if (!texto.length) return { ok: true, sinCambios: true, mensaje: 'No había nada que cambiar.' };
    if (tipo === 'proveedor' && cambios['Teléfono'] !== undefined) { const tt = telefonosProv_(cambios['Teléfono']); if (tt.error) return { ok: false, error: tt.error }; }
    if (tipo === 'solicitud' && cambios['WhatsApp'] !== undefined) {
      const w = tel10_(cambios['WhatsApp']);
      if (String(cambios['WhatsApp']).trim() && !w) return { ok: false, error: 'WhatsApp: escribe 10 dígitos, por ejemplo 477 123 4567.' };
      cambios['WhatsApp'] = w;
      if (w && f.cab.indexOf('WhatsApp') < 0) { colSol_(f.sh, 'WhatsApp'); f.cab.push('WhatsApp'); }
    }
    if (tipo === 'pago' && cambios['Importe'] !== undefined) { const alto = pedirConfirmarImporte_(cambios['Importe'], confirmado); if (alto) return alto; }
    if (tipo === 'pago' && cambios['Estado'] === 'Pendiente') cambios['Fecha pago'] = '';
    if (tipo === 'pago' && cambios['Estado'] === 'Pagado' && !(f.d['Fecha pago'] instanceof Date) && !cambios['Fecha pago']) cambios['Fecha pago'] = new Date();
    if (tipo === 'pedido' && cambios['Estado'] === 'Recibido' && !(f.d['Fecha recibido'] instanceof Date)) { cambios['Fecha recibido'] = new Date(); cambios['Recibido por'] = p.quien; }
    if (tipo === 'pedido' && cambios['Estado'] === 'Pedido' && !(f.d['Fecha pedido'] instanceof Date)) cambios['Fecha pedido'] = new Date();
    if (tipo === 'proveedor') { cambios['Actualizado el'] = new Date(); cambios['Actualizado por'] = p.quien; }
    if (tipo === 'reserva') cambios['Atendida por'] = p.quien;
    Object.keys(cambios).forEach(col => { const c = f.cab.indexOf(col); if (c >= 0) f.sh.getRange(f.fila, c + 1).setValue(celda_(cambios[col])); });
    actividad_(p.quien, 'Corrigió ' + t.nombre.toLowerCase(), String(id) + ' · ' + texto.join(' · '));
    if (tipo === 'pago' && !p.duena) {
      try { avisarPagoCambiado_(f.d, 'corregido', { quien: p.quien, cambios: texto, proveedor: cambios['Proveedor'] || f.d['Proveedor'], importe: cambios['Importe'] === undefined ? f.d['Importe'] : cambios['Importe'] }); } catch (e) { Logger.log(e); }
    }
    return { ok: true, mensaje: 'Guardado. ' + texto.join(' · ') };
  } finally { lock.releaseLock(); }
}

/** Borra (lo manda a la Papelera). */
function registroBorrar(k, tipo, id, motivo, cajera) {
  const t = TIPOS_EDIT_[tipo];
  if (!t) return { ok: false, error: 'No se puede borrar esto.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const f = filaRegistro_(t, id);
    if (!f) return { ok: false, error: 'No lo encuentro: puede que ya se haya borrado. Actualiza la pantalla.' };
    const p = permisoRegistro_(k, t, f.d, cajera);
    if (p.sinCajera) return { ok: false, cajera: false, error: 'Escribe tu código de cajera.' };
    if (!p.quien) return { ok: false, error: 'Este enlace no es válido.' };
    if (!p.borrar) return { ok: false, error: p.porQue || 'No tienes permiso para borrar esto.' };
    motivo = String(motivo || '').trim().slice(0, 200);
    const resumen = t.resumen(f.d);
    const datos = {}; f.cab.forEach((h, i) => { const v = f.crudo[i]; datos[h] = v instanceof Date ? { fecha: v.toISOString() } : v; });
    agregarFila_(hojaPapelera_(), COL_PAPELERA, { 'Borrado el': new Date(), 'Qué': t.nombre, 'ID': String(id), 'Resumen': resumen, 'Borrado por': p.quien,
      'Motivo': motivo, 'Hoja': f.sh.getName(), 'Datos': JSON.stringify(datos) });
    f.sh.deleteRow(f.fila);
    actividad_(p.quien, 'Borró ' + t.nombre.toLowerCase(), String(id) + ' · ' + resumen + (motivo ? ' · motivo: ' + motivo : ''));
    if (tipo === 'pago' && !p.duena) {
      try { avisarPagoCambiado_(f.d, 'eliminado', { quien: p.quien, motivo: motivo }); } catch (e) { Logger.log(e); }
    } else if (!p.duena && !t.soloPanel) {
      try { enviarCorreo_(String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_), p.quien + ' borró: ' + t.nombre + ' ' + id,
        '<p><b>' + esc_(p.quien) + '</b> borró <b>' + esc_(t.nombre.toLowerCase()) + '</b>: ' + esc_(resumen) + '</p>' + (motivo ? '<p>Motivo: ' + esc_(motivo) + '</p>' : '') +
        '<p>Si fue un error, puedes restaurarlo en Administración → 🗑 Papelera.</p>'); } catch (e) { Logger.log(e); }
    }
    return { ok: true, mensaje: 'Borrado. Si fue un error, la administradora puede restaurarlo desde la Papelera.' };
  } finally { lock.releaseLock(); }
}

/** Papelera (solo administradora): lo último borrado. */
function papeleraDatos(k) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const sh = hojaPapelera_(), v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COL_PAPELERA.length).getValues() : [];
  const lista = v.map((r, i) => ({ fila: i + 2, fecha: fmtFecha_(r[0], true), que: r[1], id: r[2], resumen: r[3], por: r[4], motivo: r[5], restaurada: String(r[5]).indexOf('[restaurado]') >= 0 }))
    .filter(x => x.que).reverse().slice(0, 150);
  return { ok: true, lista: lista };
}

/** Devuelve un registro borrado a su hoja (al final). */
function papeleraRestaurar(k, fila) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hojaPapelera_(), r = sh.getRange(Number(fila), 1, 1, COL_PAPELERA.length).getValues()[0];
    if (!r[1] || String(r[5]).indexOf('[restaurado]') >= 0) return { ok: false, error: 'Ya estaba restaurado o no existe.' };
    const destino = ss_().getSheetByName(String(r[6]));
    if (!destino) return { ok: false, error: 'No existe la hoja «' + r[6] + '».' };
    const datos = JSON.parse(String(r[7] || '{}'));
    const cab = destino.getRange(1, 1, 1, destino.getLastColumn()).getValues()[0].map(String);
    destino.appendRow(cab.map(h => { const v = datos[h]; return v && typeof v === 'object' && v.fecha ? new Date(v.fecha) : celda_(v); }));
    sh.getRange(Number(fila), 6).setValue((r[5] ? r[5] + ' ' : '') + '[restaurado]');
    actividad_('Administración', 'Restauró ' + String(r[1]).toLowerCase(), r[2] + ' · ' + r[3]);
    return { ok: true, mensaje: 'Restaurado: ' + r[3] };
  } finally { lock.releaseLock(); }
}

/** ¿Acaba de guardarse lo mismo? (doble toque, conexión lenta). Devuelve el ID repetido o ''. */
function duplicadoReciente_(sh, igual, colFecha, minutos) {
  const n = sh.getLastRow();
  if (n < 2) return '';
  const desde = Math.max(2, n - 15), cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const v = sh.getRange(desde, 1, n - desde + 1, cab.length).getValues();
  const limite = Date.now() - (minutos || 3) * 60000;
  for (let i = v.length - 1; i >= 0; i--) {
    const d = objeto_(cab, v[i]);
    const f = d[colFecha];
    if (f instanceof Date && f.getTime() >= limite && igual(d)) return String(d['ID']);
  }
  return '';
}
