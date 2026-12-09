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
  return PropertiesService.getScriptProperties().getProperty(CORR_CAJA_20261209_) || 'Todavía no se ha aplicado';
}
