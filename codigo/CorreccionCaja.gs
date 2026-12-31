/**
 * Corrección única de la cuenta de la tarjeta (Santander), con los movimientos del banco del 1 al 9 de diciembre de 2026.
 * Se ejecuta sola UNA vez (la primera vez que se abre Caja, el panel o el informe tras subir este código) y deja constancia en
 * la propiedad CORR_CAJA_20261209. Se puede borrar este archivo cuando ya se haya aplicado.
 *
 *  1. Comisiones Getnet reales (calculadas con lo que cobró Getnet en diciembre): débito 1.57 %, crédito 1.87 % (+ IVA).
 *  2. Cortes del 30/11 al 7/12: comisión y neto reales, y validados con lo que de verdad quedó en Santander
 *     (Getnet deposita la venta completa y cobra la comisión aparte).
 *  3. Pagos que salieron de Santander y no estaban en la app: renta de la terminal Getnet (1/12, $464) y pago de la app (5/12, $5,000).
 *  4. Comprobación con Santander: saldo 53,521.67 tras los pagos del 9/12 (12:05). El corte del 9/12 aún no se ha depositado,
 *     así que se sigue contando desde ese corte; los pagos, desde las 15:20 del 9/12.
 */
const CORR_CAJA_20261209_ = 'CORR_CAJA_20261209';

function correccionCaja20261209_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(CORR_CAJA_20261209_)) return 'Ya aplicada';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'Ocupado';
  try {
    if (props.getProperty(CORR_CAJA_20261209_)) return 'Ya aplicada';
    const log = [];

    // 1. Comisiones
    setConfig_('COMISION_DEBITO', 1.57); setConfig_('COMISION_CREDITO', 1.87);
    log.push('Comisiones 1.57 / 1.87');

    // 2. Cortes: [fecha, venta con tarjeta (comprobación), comisión + IVA que cobró Getnet]
    const reales = [['2026-11-30', 1340, 25.49], ['2026-12-02', 1570.81, 28.92], ['2026-12-03', 6097.67, 129.47], ['2026-12-04', 8017.5, 162.69],
      ['2026-12-05', 6111.5, 113.98], ['2026-12-06', 13313, 249.79], ['2026-12-07', 3355, 58.97]];
    const sh = hojaCortes_(), v = sh.getDataRange().getValues();
    reales.forEach(([fecha, venta, com]) => {
      for (let i = 1; i < v.length; i++) if (v[i][0] instanceof Date && ymd_(v[i][0]) === fecha) {
        const c = corteFila_(objeto_(COL_CORTES, v[i]));
        if (Math.abs(c.tarjeta - venta) > 0.01) { log.push(fecha + ': no coincide la venta (' + c.tarjeta + ' ≠ ' + venta + '), no se toca'); return; }
        const neto = r2_(venta - com);
        actualizarFila_(sh, COL_CORTES, i + 1, { 'Comisión Getnet': com, 'Neto tarjeta': neto, 'Llegó en Santander': neto, 'Validado el': new Date() });
        log.push(fecha + ': neto ' + neto);
        return;
      }
      log.push(fecha + ': no hay corte');
    });

    // 3. Pagos que faltaban
    const faltan = [
      { prov: 'Getnet (renta terminal)', concepto: 'Renta mensual de la terminal ($400 + IVA), cobrada por Getnet en Santander', imp: 464, cuando: '2026-12-01T00:40:00-06:00' },
      { prov: 'Pago de la app', concepto: 'Transferencia a Brenda Leticia Calzada (pago de la app)', imp: 5000, cuando: '2026-12-05T14:38:00-06:00' }];
    const pagos = leerTabla_(hojaPagoProv_());
    faltan.forEach(f => {
      const dia = f.cuando.slice(0, 10);
      const ya = pagos.some(r => r['ID'] && Math.abs(num_(r['Importe']) - f.imp) < 0.005 && r['Fecha pago'] instanceof Date && ymd_(r['Fecha pago']) === dia);
      if (ya) { log.push(f.prov + ': ya estaba'); return; }
      const id = sigId_('SIG_PAGOPROV', 'P-'), fd = new Date(f.cuando);
      agregarFila_(hojaPagoProv_(), COL_PAGOPROV, { 'ID': id, 'Fecha solicitud': fd, 'Proveedor': f.prov, 'Correo proveedor': '', 'Concepto': f.concepto,
        'Importe': f.imp, 'Fecha límite': '', 'Adjunto': '', 'Solicitado por': 'Administración', 'Estado': 'Pagado', 'Fecha pago': fd,
        'Comprobante': '', 'Correo al proveedor': '', 'Tipo': 'Proveedor' });
      log.push(f.prov + ': ' + id);
    });

    // 4. Comprobación con Santander (lo que decía el sistema en ese momento, ya corregido)
    const banco = 53521.67, corte = new Date('2026-12-09T15:20:00-06:00').getTime();
    const b = baseTarjeta_();
    const cortes = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && ymd_(r['Fecha']) >= b.desde && ymd_(r['Fecha']) <= '2026-12-08').map(corteFila_);
    const pp = pagosPagados_().filter(p => pagoCuenta_(p, b) && (p.ts === null ? p.dia <= '2026-12-09' : p.ts <= corte));
    const sistema = r2_(b.monto + cortes.reduce((a, c) => a + c.cuenta, 0) - pp.reduce((a, p) => a + p.importe, 0));
    agregarFila_(hojaArqueos_(), COL_ARQUEOS, { 'Fecha': new Date(corte), 'Saldo en el banco': banco, 'Saldo según el sistema': sistema,
      'Diferencia': r2_(banco - sistema), 'Nota': 'Con los movimientos de Santander del 1 al 9/12 (ya con pagos y comisiones corregidos). La diferencia es de noviembre.' });
    setConfig_('SALDO_TARJETA_INICIAL', banco); setConfig_('SALDO_TARJETA_DESDE', '2026-12-09'); setConfig_('SALDO_TARJETA_PAGOS_DESDE', corte);
    log.push('Comprobación: banco ' + banco + ', sistema ' + sistema + ', diferencia ' + r2_(banco - sistema));

    props.setProperty(CORR_CAJA_20261209_, new Date().toISOString() + ' · ' + log.join(' | '));
    actividad_('Administración', 'Corrección caja Santander', log.join(' | '));
    return log.join('\n');
  } finally { lock.releaseLock(); }
}

/** Para verla a mano en Apps Script: qué hizo la corrección. */
function verCorreccionCaja() {
  const p = PropertiesService.getScriptProperties();
  return [CORR_CAJA_20261209_, CORR_CAJA_20261214_, CORR_CAJA_20261229_].map(k => k + ': ' + (p.getProperty(k) || 'todavía no')).join('\n');
}

/* ---------------------------------------------------------------------------------------------
 * Segunda corrección única (14/12/2026), con los movimientos de Santander del 9 al 14 de diciembre.
 * Propiedad CORR_CAJA_20261214. Deja la app igual que el banco: 53,356.44 el 14/12 a las 07:11.
 *  1. Pagos: los 7 que salieron de Santander quedan Pagados con la fecha y hora del banco; si falta alguno se apunta.
 *     Se borran los repetidos (p. ej. el Pollo de 3,062 apuntado dos veces, uno con centavos de diferencia).
 *  2. Cortes 9–13/12: venta, comisión y lo que llegó de verdad; los del 10 y 11/12 (borrados) se vuelven a meter.
 *  3. Comprobación con Santander: 53,356.44; desde ahí cuentan los cortes del 14/12, los pagos después de las 07:12
 *     y las transferencias de clientes del 14/12 en adelante.
 * Al terminar manda el resumen por correo a la administradora.
 * --------------------------------------------------------------------------------------------- */
const CORR_CAJA_20261214_ = 'CORR_CAJA_20261214';

function correccionesCaja_() {
  try { correccionCaja20261209_(); } catch (err) { Logger.log(err); }
  try { correccionCaja20261214_(); } catch (err) { Logger.log(err); }
  try { correccionCorte20261210_(); } catch (err) { Logger.log(err); }
  try { correccionCaja20261229_(); } catch (err) { Logger.log(err); }
}

function correccionCaja20261214_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(CORR_CAJA_20261214_)) return 'Ya aplicada';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'Ocupado';
  try {
    if (props.getProperty(CORR_CAJA_20261214_)) return 'Ya aplicada';
    const log = [], mx = s => new Date(s + '-06:00');
    const corte9 = new Date('2026-12-09T15:20:00-06:00').getTime(), corte14 = mx('2026-12-14T07:12:00');

    // 1. Pagos
    const esperados = [
      { prov: 'Marisco', imp: 4516, cuando: '2026-12-09T16:52:21' },
      { prov: 'Pollo', imp: 3062, cuando: '2026-12-10T16:12:20' },
      { prov: 'PLM190826H72', imp: 23274.70, cuando: '2026-12-11T11:35:21' },
      { prov: 'Pollo', imp: 3291, cuando: '2026-12-12T17:12:05' },
      { prov: 'Pollo', imp: 7118, cuando: '2026-12-12T17:12:49' },
      { prov: 'Gas', imp: 2300.26, cuando: '2026-12-12T17:13:34' },
      { prov: 'Mercado Pago', imp: 4310.89, cuando: '2026-12-14T07:11:52', concepto: 'Compra con la tarjeta de la cuenta (MERCADOPAGO *ME Juárez)' }];
    const sh = hojaPagoProv_(), filas = leerTabla_(sh);   // fila i de la tabla = fila i + 2 de la hoja
    // Para buscar un pago que ya está: cualquiera de sus fechas (solicitud o pago) entre el 25/11 y el 15/12.
    // Para borrar repetidos: solo los de estos días (pago o solicitud desde el 9/12), para no tocar pagos antiguos del mismo importe.
    const fechas = r => [r['Fecha pago'], r['Fecha solicitud']].filter(f => f instanceof Date).map(ymd_);
    const enVentana = r => fechas(r).some(d => d >= '2026-11-25' && d <= '2026-12-15');
    const deEstosDias = r => fechas(r).some(d => d >= '2026-12-09' && d <= '2026-12-15');
    const usadas = {}, borrar = [];
    esperados.forEach(e => {
      const cand = filas.map((r, i) => ({ r: r, i: i })).filter(o => o.r['ID'] && !usadas[o.i] && enVentana(o.r) && Math.abs(num_(o.r['Importe']) - e.imp) < 0.005)
        .sort((a, b) => deEstosDias(b.r) - deEstosDias(a.r) || (b.r['Validado banco'] instanceof Date) - (a.r['Validado banco'] instanceof Date) || (b.r['Estado'] === 'Pagado') - (a.r['Estado'] === 'Pagado'));
      if (cand.length) {
        const o = cand[0]; usadas[o.i] = true;
        actualizarFila_(sh, COL_PAGOPROV, o.i + 2, { 'Estado': 'Pagado', 'Fecha pago': mx(e.cuando) });
        log.push('Pago ' + o.r['ID'] + ' ' + o.r['Proveedor'] + ' $' + e.imp.toFixed(2) + ': ok');
        cand.slice(1).filter(x => deEstosDias(x.r)).forEach(x => { usadas[x.i] = true; borrar.push(x); log.push('Pago repetido ' + x.r['ID'] + ' $' + e.imp.toFixed(2) + ': borrado'); });
      } else {
        const id = sigId_('SIG_PAGOPROV', 'P-');
        agregarFila_(sh, COL_PAGOPROV, { 'ID': id, 'Fecha solicitud': mx(e.cuando), 'Proveedor': e.prov, 'Correo proveedor': '', 'Concepto': e.concepto || 'Transferencia Santander (añadida al cuadrar con el banco)',
          'Importe': e.imp, 'Fecha límite': '', 'Adjunto': '', 'Solicitado por': 'Administración', 'Estado': 'Pagado', 'Fecha pago': mx(e.cuando),
          'Comprobante': '', 'Correo al proveedor': '', 'Tipo': 'Proveedor' });
        log.push('Pago ' + id + ' ' + e.prov + ' $' + e.imp.toFixed(2) + ': no estaba, añadido');
      }
    });
    // Repetidos con centavos de diferencia del Pollo de 3,062 (solo hubo una transferencia)
    filas.forEach((r, i) => {
      const d = Math.abs(num_(r['Importe']) - 3062);
      if (r['ID'] && !usadas[i] && deEstosDias(r) && d >= 0.005 && d < 1) { usadas[i] = true; borrar.push({ r: r, i: i }); log.push('Pago repetido ' + r['ID'] + ' $' + num_(r['Importe']).toFixed(2) + ': borrado'); }
    });
    // Otros pagos «Pagado» de esos días que no salen en Santander: no se tocan (pueden ser en efectivo), solo se avisan.
    filas.forEach((r, i) => {
      if (!r['ID'] || usadas[i] || r['Estado'] !== 'Pagado' || !(r['Fecha pago'] instanceof Date)) return;
      const t = r['Fecha pago'].getTime();
      if (t > corte9 && t <= corte14.getTime()) log.push('OJO: ' + r['ID'] + ' ' + r['Proveedor'] + ' $' + num_(r['Importe']).toFixed(2) + ' (' + fmtFecha_(r['Fecha pago'], true) + ') está como pagado pero no sale en Santander');
    });
    borrar.sort((a, b) => b.i - a.i).forEach(x => sh.deleteRow(x.i + 2));

    // 2. Cortes: [fecha, venta con tarjeta, comisión + IVA que cobró Getnet]
    const reales = [['2026-12-09', 8572.93, 227.14], ['2026-12-10', 13739.38, 355.88], ['2026-12-11', 5949.89, 108.05],
      ['2026-12-12', 7299, 128.61], ['2026-12-13', 13057.5, 281.40]];
    const shc = hojaCortes_(), v = shc.getDataRange().getValues();
    reales.forEach(([fecha, venta, com]) => {
      const neto = r2_(venta - com);
      for (let i = 1; i < v.length; i++) if (v[i][0] instanceof Date && ymd_(v[i][0]) === fecha) {
        const c = corteFila_(objeto_(COL_CORTES, v[i]));
        if (Math.abs(c.tarjeta - venta) <= 0.01) {
          actualizarFila_(shc, COL_CORTES, i + 1, { 'Comisión Getnet': com, 'Neto tarjeta': neto, 'Llegó en Santander': neto, 'Validado el': new Date() });
          log.push('Corte ' + fecha + ': llegó ' + neto);
        } else {
          actualizarFila_(shc, COL_CORTES, i + 1, { 'Llegó en Santander': neto, 'Validado el': new Date() });
          log.push('Corte ' + fecha + ': OJO, la cajera puso ' + c.tarjeta + ' y Getnet depositó ' + venta + '; validado con lo que llegó (' + neto + ')');
        }
        return;
      }
      agregarFila_(shc, COL_CORTES, { 'Fecha': new Date(fecha + 'T12:00:00-06:00'), 'Tarjeta': venta, 'Comisión Getnet': com, 'Neto tarjeta': neto,
        'Notas': 'Vuelto a meter con el depósito de Getnet en Santander (falta separar débito y crédito)', 'Registrado por': 'Administración',
        'Registrado el': new Date(), 'Llegó en Santander': neto, 'Validado el': new Date() });
      log.push('Corte ' + fecha + ': no estaba, añadido (venta ' + venta + ', llegó ' + neto + ')');
    });

    // 3. Comprobación con Santander
    // Lo que decía el sistema a las 07:12 del 14/12: cortes hasta el 13/12, pagos hasta esa hora, transferencias hasta el 13/12.
    const banco = 53356.44, b = baseTarjeta_();
    const cs = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && ymd_(r['Fecha']) >= b.desde && ymd_(r['Fecha']) <= '2026-12-13').map(corteFila_);
    const ps = pagosPagados_().filter(p => pagoCuenta_(p, b) && (p.ts === null ? p.dia <= '2026-12-14' : p.ts <= corte14.getTime()));
    let ts = 0;
    try { ts = transfTodas_().filter(t => t.fecha && t.fecha >= b.transfDesde && t.fecha <= '2026-12-13' && t.estado !== 'Sin confirmar').reduce((a, t) => a + t.monto, 0); } catch (err) { Logger.log(err); }
    const sistema = r2_(b.monto + cs.reduce((a, c) => a + c.cuenta, 0) + ts - ps.reduce((a, p) => a + p.importe, 0));
    if (ts < 190) log.push('OJO: la transferencia «coctel» de $190 (10/12) todavía no está en la app; el saldo nuevo ya la incluye.');
    agregarFila_(hojaArqueos_(), COL_ARQUEOS, { 'Fecha': corte14, 'Saldo en el banco': banco, 'Saldo según el sistema': sistema,
      'Diferencia': r2_(banco - sistema), 'Nota': 'Con los movimientos de Santander del 9 al 14/12 (pagos, cortes y repetidos corregidos).' });
    setConfig_('SALDO_TARJETA_INICIAL', banco); setConfig_('SALDO_TARJETA_DESDE', '2026-12-14');
    setConfig_('SALDO_TARJETA_PAGOS_DESDE', corte14.getTime()); setConfig_('SALDO_TARJETA_TRANSF_DESDE', '2026-12-14');
    log.push('Comprobación: banco ' + banco + ', sistema ' + sistema + ', diferencia ' + r2_(banco - sistema) + '. Ahora: ' + saldoTarjeta_().total);

    props.setProperty(CORR_CAJA_20261214_, new Date().toISOString() + ' · ' + log.join(' | ').slice(0, 8000));
    actividad_('Administración', 'Corrección caja Santander 14/12', log.join(' | '));
    try { enviarCorreo_(CORREO_CONTACTO_APPS_, 'Caja cuadrada con Santander (14/12)', '<ul>' + log.map(l => '<li>' + esc_(l) + '</li>').join('') + '</ul>'); } catch (err) { Logger.log(err); }
    return log.join('\n');
  } finally { lock.releaseLock(); }
}

/* ---------------------------------------------------------------------------------------------
 * Corrección única del 22/12/2026: el corte del 10/12 se guardó con los importes del 11/12.
 * Lo real, igual que lo que depositó Getnet: débito 4,457.33 y crédito 9,282.05 (total 13,739.38).
 * «Llegó en Santander» ya estaba bien (se validó con el banco el 14/12) y no se toca: el saldo no cambia.
 * --------------------------------------------------------------------------------------------- */
const CORR_CORTE_20261210_ = 'CORR_CORTE_20261210';

function correccionCorte20261210_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(CORR_CORTE_20261210_)) return 'Ya aplicada';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'Ocupado';
  try {
    if (props.getProperty(CORR_CORTE_20261210_)) return 'Ya aplicada';
    const deb = 4457.33, cred = 9282.05, total = 13739.38, mal = 5949.89, com = 355.88;
    const sh = hojaCortes_(), v = sh.getDataRange().getValues();
    let msg = 'No encuentro el corte del 10/12: no se cambió nada.';
    for (let i = 1; i < v.length; i++) {
      if (!(v[i][0] instanceof Date) || ymd_(v[i][0]) !== '2026-12-10') continue;
      const c = corteFila_(objeto_(COL_CORTES, v[i]));
      if (Math.abs(c.tarjeta - mal) > 0.01) { msg = 'El corte del 10/12 ya tenía otro importe ($' + c.tarjeta.toFixed(2) + '): no se cambió nada.'; break; }
      const cambios = { 'Tarjeta débito': deb, 'Tarjeta crédito': cred, 'Tarjeta': total, 'Comisión Getnet': com, 'Neto tarjeta': r2_(total - com) };
      if (c.ventas > 0) {
        cambios['Efectivo esperado'] = r2_(c.fondo + c.ventas - total - c.transf - c.gastos);
        if (c.contado !== null) cambios['Diferencia'] = r2_(c.contado - cambios['Efectivo esperado']);
      }
      actualizarFila_(sh, COL_CORTES, i + 1, cambios);
      msg = 'Corte del 10/12 corregido: débito $4,457.33, crédito $9,282.05, total $13,739.38 (antes $' + c.tarjeta.toFixed(2) + ', que era lo del 11/12).';
      break;
    }
    props.setProperty(CORR_CORTE_20261210_, new Date().toISOString() + ' · ' + msg);
    actividad_('Administración', 'Corrección corte 10/12', msg);
    try { enviarCorreo_(CORREO_CONTACTO_APPS_, 'Corte del 10/12 corregido', '<p>' + esc_(msg) + '</p>'); } catch (err) { Logger.log(err); }
    return msg;
  } finally { lock.releaseLock(); }
}

/* ---------------------------------------------------------------------------------------------
 * Tercera corrección única, con los movimientos de Santander del 14 al 29 de diciembre de 2026.
 * Propiedad CORR_CAJA_20261229. Deja la app igual que el banco: 55,072.74 el 29/12 a las 14:22.
 *  1. Pagos del 21 al 29/12: Pagados con la fecha y hora del banco; si falta alguno se apunta.
 *     El pago equivocado de 61,793 (devuelto el mismo día) y los repetidos van a la Papelera: se pueden restaurar.
 *  2. Cortes del 14 al 28/12: comisión y lo que llegó de verdad. Los que no están se apuntan con el depósito de Getnet.
 *  3. Transferencia de cliente de 175 (28/12), si no está.
 *  4. Comprobación con Santander. Desde ahí cuentan los cortes y transferencias del 30/12 y los pagos posteriores.
 *     Si la administradora ya comprobó el saldo después, se respeta el suyo.
 * --------------------------------------------------------------------------------------------- */
const CORR_CAJA_20261229_ = 'CORR_CAJA_20261229';

function correccionCaja20261229_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(CORR_CAJA_20261229_)) return 'Ya aplicada';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'Ocupado';
  try {
    if (props.getProperty(CORR_CAJA_20261229_)) return 'Ya aplicada';
    const log = [], mx = s => new Date(s + '-06:00'), $ = n => '$' + num_(n).toFixed(2);
    const fin = mx('2026-12-29T14:23:00').getTime();

    // 1. Pagos
    const esperados = [
      { prov: 'Hogar y Comercio', imp: 6438.41, cuando: '2026-12-21T09:45:13' },
      { prov: 'Cerveza', imp: 4349.70, cuando: '2026-12-23T15:47:00' },
      { prov: 'Distribuidora Bahía Kino', imp: 9886.82, cuando: '2026-12-23T20:26:37' },
      { prov: 'Pollo Nova', imp: 6966, cuando: '2026-12-26T10:34:38' },
      { prov: 'Mercado Pago', imp: 2781.34, cuando: '2026-12-26T17:15:56', concepto: 'Compra con la tarjeta de la cuenta (MERCADOPAGO *PR, Ciudad de México). Por identificar' },
      { prov: 'Hogar y Comercio', imp: 9264.72, cuando: '2026-12-28T09:31:26' },
      { prov: 'J. Jesús Vázquez', imp: 2723.56, cuando: '2026-12-28T09:33:22' },
      { prov: 'Pollo Nova', imp: 6179.30, cuando: '2026-12-28T09:34:32' },
      { prov: 'Distribuidora Bahía Kino', imp: 2500, cuando: '2026-12-29T14:22:26' }];
    const sh = hojaPagoProv_(), cab = sh.getDataRange().getValues()[0].map(String), filas = leerTabla_(sh);   // fila i de la tabla = fila i + 2 de la hoja
    const enDias = r => [r['Fecha pago'], r['Fecha solicitud']].some(f => f instanceof Date && ymd_(f) >= '2026-12-20' && ymd_(f) <= '2026-12-30');
    const usadas = {}, borrar = [];
    esperados.forEach(e => {
      const cand = filas.map((r, i) => ({ r: r, i: i })).filter(o => o.r['ID'] && !usadas[o.i] && enDias(o.r) && Math.abs(num_(o.r['Importe']) - e.imp) < 0.005)
        .sort((a, b) => (String(a.r['Solicitado por']) === 'Banco') - (String(b.r['Solicitado por']) === 'Banco') || (b.r['Validado banco'] instanceof Date) - (a.r['Validado banco'] instanceof Date));
      if (cand.length) {
        const o = cand[0], cambios = { 'Estado': 'Pagado', 'Fecha pago': mx(e.cuando) }; usadas[o.i] = true;
        if (!(o.r['Validado banco'] instanceof Date)) cambios['Validado banco'] = new Date();
        actualizarFila_(sh, COL_PAGOPROV, o.i + 2, cambios);
        log.push('Pago ' + o.r['ID'] + ' ' + o.r['Proveedor'] + ' ' + $(e.imp) + ': ok');
        cand.slice(1).forEach(x => { usadas[x.i] = true; borrar.push({ i: x.i, r: x.r, motivo: 'Repetido: Santander lo cobró una sola vez' }); });
      } else {
        const id = sigId_('SIG_PAGOPROV', 'P-');
        agregarFila_(sh, COL_PAGOPROV, { 'ID': id, 'Fecha solicitud': mx(e.cuando), 'Proveedor': e.prov, 'Correo proveedor': '', 'Concepto': e.concepto || 'Transferencia Santander (añadida al cuadrar con el banco)',
          'Importe': e.imp, 'Fecha límite': '', 'Adjunto': '', 'Solicitado por': 'Administración', 'Estado': 'Pagado', 'Fecha pago': mx(e.cuando),
          'Comprobante': '', 'Correo al proveedor': '', 'Tipo': 'Proveedor', 'Validado banco': new Date() });
        log.push('Pago ' + id + ' ' + e.prov + ' ' + $(e.imp) + ': no estaba, añadido');
      }
    });
    filas.forEach((r, i) => {
      if (!r['ID'] || usadas[i] || !enDias(r)) return;
      if (Math.abs(num_(r['Importe']) - 61793) < 0.005) { usadas[i] = true; borrar.push({ i: i, r: r, motivo: 'Pago equivocado: Santander devolvió los $61,793.00 el 28/12' }); return; }
      // Otros pagados que no salen en Santander: no se tocan (pueden ser en efectivo), solo se avisan.
      const t = r['Fecha pago'] instanceof Date ? r['Fecha pago'].getTime() : 0;
      if (r['Estado'] === 'Pagado' && t > mx('2026-12-21T09:46:00').getTime() && t <= fin) log.push('OJO: ' + r['ID'] + ' ' + r['Proveedor'] + ' ' + $(r['Importe']) + ' está como pagado, pero no sale en Santander');
    });
    borrar.sort((a, b) => b.i - a.i).forEach(x => {
      const crudo = sh.getRange(x.i + 2, 1, 1, cab.length).getValues()[0], datos = {};
      cab.forEach((h, j) => { const v = crudo[j]; datos[h] = v instanceof Date ? { fecha: v.toISOString() } : v; });
      agregarFila_(hojaPapelera_(), COL_PAPELERA, { 'Borrado el': new Date(), 'Qué': TIPOS_EDIT_.pago.nombre, 'ID': String(x.r['ID']), 'Resumen': TIPOS_EDIT_.pago.resumen(x.r),
        'Borrado por': 'Administración', 'Motivo': x.motivo, 'Hoja': sh.getName(), 'Datos': JSON.stringify(datos) });
      sh.deleteRow(x.i + 2);
      log.push('Pago ' + x.r['ID'] + ' ' + x.r['Proveedor'] + ' ' + $(x.r['Importe']) + ': a la Papelera. ' + x.motivo);
    });
    olvidarTablas_();

    // 2. Cortes: [fecha, venta con tarjeta, comisión + IVA que cobró Getnet]
    const reales = [['2026-12-14', 2952.55, 54.67], ['2026-12-16', 713.83, 12.42], ['2026-12-17', 8094.35, 149.21], ['2026-12-18', 18902.76, 501.65],
      ['2026-12-19', 6650, 136.79], ['2026-12-20', 17346.5, 315.74], ['2026-12-21', 9596.05, 201.24], ['2026-12-23', 5339.19, 118.03],
      ['2026-12-26', 6684.5, 118.42], ['2026-12-27', 9925.5, 184.17], ['2026-12-28', 4511, 93.74]];
    const shc = hojaCortes_(), v = shc.getDataRange().getValues();
    reales.forEach(([fecha, venta, com]) => {
      const neto = r2_(venta - com);
      for (let i = 1; i < v.length; i++) if (v[i][0] instanceof Date && ymd_(v[i][0]) === fecha) {
        const c = corteFila_(objeto_(COL_CORTES, v[i])), cambios = { 'Llegó en Santander': neto, 'Validado el': new Date() };
        if (Math.abs(c.tarjeta - venta) <= 0.01) { cambios['Comisión Getnet'] = com; cambios['Neto tarjeta'] = neto; }
        actualizarFila_(shc, COL_CORTES, i + 1, cambios);
        log.push('Corte ' + fecha + ': llegó ' + $(neto) + (Math.abs(c.tarjeta - venta) > 0.01 ? ' (la caja apuntó ' + $(c.tarjeta) + ' y Getnet depositó ' + $(venta) + ')' : ''));
        return;
      }
      agregarFila_(shc, COL_CORTES, { 'Fecha': new Date(fecha + 'T12:00:00-06:00'), 'Tarjeta': venta, 'Comisión Getnet': com, 'Neto tarjeta': neto,
        'Notas': 'Apuntado con el depósito de Getnet en Santander (falta separar débito y crédito)', 'Registrado por': 'Administración',
        'Registrado el': new Date(), 'Llegó en Santander': neto, 'Validado el': new Date() });
      log.push('Corte ' + fecha + ': no estaba, añadido (venta ' + $(venta) + ', llegó ' + $(neto) + '). Falta separar débito y crédito');
    });

    // 3. Transferencia de cliente que no llegó por correo
    const sht = hojaTransf_();
    if (!leerTabla_(sht).some(r => r['ID'] && Math.abs(num_(r['Monto']) - 175) < 0.005 && r['Fecha pago'] instanceof Date && ymd_(r['Fecha pago']) >= '2026-12-27' && ymd_(r['Fecha pago']) <= '2026-12-29')) {
      const id = sigId_('SIG_TRANSF', 'T-');
      agregarFila_(sht, COL_TRANSF, { 'ID': id, 'Fecha pago': fechaMediodia_('2026-12-28'), 'Monto': 175, 'Nombre de quien paga': 'envio', 'Registrado por': 'Administración',
        'Registrado el': new Date(), 'Confirmada': 'SI', 'Fecha confirmación': new Date(), 'Clave de rastreo': '', 'Origen': 'Banco' });
      log.push('Transferencia ' + id + ' «envio» $175.00 (28/12): no estaba, añadida');
    }

    // 4. Comprobación con Santander
    const banco = 55072.74, b = baseTarjeta_();
    if (b.pagosDesdeMs !== null && b.pagosDesdeMs > fin) log.push('El saldo ya se comprobó con Santander después del 29/12: se respeta. Ahora: ' + $(saldoTarjeta_().total));
    else {
      // El sistema, ya corregido y con su saldo de partida anterior, a las 14:22 del 29/12
      const cs = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && ymd_(r['Fecha']) >= b.desde && ymd_(r['Fecha']) <= '2026-12-28').map(corteFila_);
      const ps = pagosPagados_().filter(p => pagoCuenta_(p, b) && (p.ts === null ? p.dia <= '2026-12-29' : p.ts <= fin));
      const ts = transfTodas_().filter(t => t.fecha && t.fecha >= b.transfDesde && t.fecha <= '2026-12-29' && t.estado !== 'Sin confirmar').reduce((a, t) => a + t.monto, 0);
      const sistema = r2_(b.monto + cs.reduce((a, c) => a + c.cuenta, 0) + ts - ps.reduce((a, p) => a + p.importe, 0));
      agregarFila_(hojaArqueos_(), COL_ARQUEOS, { 'Fecha': new Date(fin), 'Saldo en el banco': banco, 'Saldo según el sistema': sistema,
        'Diferencia': r2_(banco - sistema), 'Nota': 'Con los movimientos de Santander del 14 al 29/12 (ya con pagos y cortes corregidos).' });
      setConfig_('SALDO_TARJETA_INICIAL', banco); setConfig_('SALDO_TARJETA_DESDE', '2026-12-30');
      setConfig_('SALDO_TARJETA_PAGOS_DESDE', fin); setConfig_('SALDO_TARJETA_TRANSF_DESDE', '2026-12-30');
      log.push('Comprobación: banco ' + $(banco) + ', sistema ' + $(sistema) + ', diferencia ' + r2_(banco - sistema) + '. Ahora: ' + $(saldoTarjeta_().total));
    }

    props.setProperty(CORR_CAJA_20261229_, new Date().toISOString() + ' · ' + log.join(' | ').slice(0, 8000));
    actividad_('Administración', 'Corrección caja Santander 29/12', log.join(' | '));
    try { enviarCorreo_(CORREO_CONTACTO_APPS_, 'Caja cuadrada con Santander (29/12)', '<ul>' + log.map(l => '<li>' + esc_(l) + '</li>').join('') + '</ul>'); } catch (err) { Logger.log(err); }
    return log.join('\n');
  } finally { lock.releaseLock(); }
}
