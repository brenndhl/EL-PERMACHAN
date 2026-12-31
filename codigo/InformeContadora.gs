/****************************************************************
 * INFORME MENSUAL PARA LA CONTADORA (declaración del mes)
 *  - Sale solo al terminar cada mes: a las 12 de la noche (hora de México) del último día, con el mes completo.
 *    Va a la contadora con copia a los correos de Config > CORREOS_COPIA_INFORME (se ponen en Administración →
 *    Informe de facturas) y a la cuenta del restaurante. Le pide que conteste con la declaración presentada en el SAT.
 *    No hay que instalar nada: el activador se crea solo
 *    desde la revisión horaria de facturas de proveedores (asegurarInformeContadora_).
 *  - Hasta que la dueña dé el visto bueno en el panel, a la contadora no le llega nada: el informe del mes va solo a la dueña.
 *  - Si a esa hora falla, se reintenta cada hora hasta el día 5. Nunca se manda dos veces el mismo mes.
 *  - Lleva: facturas a clientes (con su ticket), complementos de pago, facturas de proveedores, pagos hechos,
 *    ventas con tarjeta y transferencias. Adjuntos: PDF para leer, Excel para trabajar y ZIP con los XML.
 *  - Efectivo: lo apunta la cajera cada día en el corte («Efectivo del día») y solo se usa aquí. La dueña puede escribir
 *    en Administración → Informe de facturas el total hasta un día: manda para esos días y desde el siguiente se suman los cortes. También puede escribir un
 *    porcentaje («20%»): se calcula sobre lo cobrado con tarjeta y sale marcado como estimado.
 *  - «Para revisar» (lo que falta en la app) solo va en la vista previa de la dueña: a la contadora no le sale.
 *  Los importes con IVA y retenciones se leen de cada XML; las notas de crédito restan.
 ****************************************************************/

const PR_INF_ENVIADO_ = 'INFORME_CONT_ENVIADO';     // último mes enviado a la contadora (yyyy-MM)
const PR_INF_PREVIA_ = 'INFORME_CONT_PREVIA';       // última vista previa automática a la dueña
const PR_INF_ACTIVO_ = 'INFORME_CONT_ACTIVO';       // 'SI' cuando la dueña da el visto bueno al envío automático
const PR_INF_EFECTIVO_ = 'INFORME_CONT_EFECTIVO';   // {'yyyy-MM': {v: ventas en efectivo del 1 al día «hasta», o '20%' de la tarjeta de esos días, hasta: 'yyyy-MM-dd'}}

/* ============================ ENVÍO AUTOMÁTICO ============================ */

/** Mes que ya terminó y toca enviar (yyyy-MM), o '' si no estamos en los primeros 5 días del mes. */
function mesPorEnviar_(ahora) {
  const p = Utilities.formatDate(ahora, TZ_MX_, 'yyyy-MM-dd').split('-').map(Number);
  if (p[2] > 5) return '';
  return p[1] === 1 ? (p[0] - 1) + '-12' : p[0] + '-' + ('0' + (p[1] - 1)).slice(-2);
}

/** Activador: día 1 a las 0:00 (= 12 de la noche del último día del mes). */
function informeMensualContadora() {
  const pr = PropertiesService.getScriptProperties(), mes = mesPorEnviar_(new Date());
  if (!mes || pr.getProperty(PR_INF_ENVIADO_) === mes) return 'Nada que enviar';
  const activo = pr.getProperty(PR_INF_ACTIVO_) === 'SI', marca = activo ? PR_INF_ENVIADO_ : PR_INF_PREVIA_, valor = activo ? mes : mes + '-completo';
  const antes = pr.getProperty(marca) || '';
  if (antes === valor) return 'Falta el visto bueno: ya se mandó la vista previa';
  pr.setProperty(marca, valor);   // primero la marca, para no mandarlo dos veces
  // Lo último que haya llegado al correo entra en el informe.
  try { importarCorreosContadora(); } catch (e) { Logger.log('Importar facturas: ' + e); }
  try { procesarFacturasSubidas(); } catch (e) { Logger.log('Procesar facturas: ' + e); }
  try { revisarFacturasProveedores(); } catch (e) { Logger.log('Facturas de proveedores: ' + e); }
  try {
    const r = enviarInformeContadora_(mes, !activo);
    actividad_('Sistema', activo ? 'Informe mensual enviado' : 'Vista previa del informe mensual', mes + ' · ' + r.para);
    return 'Enviado ' + mes;
  } catch (e) {
    pr.setProperty(marca, antes);   // se reintenta en la siguiente hora
    Logger.log('Informe mensual ' + mes + ': ' + (e && e.stack || e));
    if (pr.getProperty('INFORME_CONT_FALLO') !== mes) {
      pr.setProperty('INFORME_CONT_FALLO', mes);
      enviarCorreo_(correoDuenaInf_(), 'No salió el informe mensual de ' + nombreMes_(mes),
        '<p>El informe para la contadora no se pudo enviar. La app lo sigue intentando cada hora hasta el día 5.</p><p>Motivo: ' + esc_(String(e)) + '</p>');
    }
    return 'Falló: ' + e;
  }
}

/** Crea el activador si falta, reintenta el envío pendiente y manda una sola vez la vista previa a la dueña. */
function asegurarInformeContadora_() {
  const pr = PropertiesService.getScriptProperties();
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'informeMensualContadora')) {
    ScriptApp.newTrigger('informeMensualContadora').timeBased().onMonthDay(1).atHour(0).nearMinute(15).inTimezone(TZ_MX_).create();
  }
  const ahora = new Date(), dia = Number(Utilities.formatDate(ahora, TZ_MX_, 'd')), hora = Number(Utilities.formatDate(ahora, TZ_MX_, 'H'));
  const mes = mesPorEnviar_(ahora);
  if (mes && (dia > 1 || hora >= 2) && pr.getProperty(PR_INF_ENVIADO_) !== mes) informeMensualContadora();
  if (!pr.getProperty(PR_INF_PREVIA_)) {   // una vez tras publicar
    pr.setProperty(PR_INF_PREVIA_, hoyMx_());
    enviarInformeContadora_(hoyMx_().slice(0, 7), true);
  }
}

function correoDuenaInf_() { return String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_); }
function informeActivo_() { return PropertiesService.getScriptProperties().getProperty(PR_INF_ACTIVO_) === 'SI'; }
/** Quién recibe copia del informe (Config > CORREOS_COPIA_INFORME, separados por comas). */
function copiasInforme_() { return String(cfg_().CORREOS_COPIA_INFORME || '').split(/[,;\s]+/).map(x => x.trim().toLowerCase()).filter(emailValido_); }
function nombreMes_(mes) { return MESES_[Number(mes.slice(5)) - 1] + ' de ' + mes.slice(0, 4); }
function mesValido_(mes) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(mes || '')) && String(mes) <= hoyMx_().slice(0, 7); }

/* ============================ DATOS DEL MES ============================ */

/** Importes e impuestos de un CFDI. Las notas de crédito (tipo E) salen en negativo. null si no se puede leer. */
function importesCfdi_(texto) {
  let raiz;
  try { raiz = XmlService.parse(String(texto).replace(/^\uFEFF/, '')).getRootElement(); } catch (e) { return null; }
  if (raiz.getName() !== 'Comprobante') return null;
  const c = atributos_(raiz), signo = c.TipoDeComprobante === 'E' ? -1 : 1;
  const o = { tipo: c.TipoDeComprobante || 'I', metodo: c.MetodoPago || '', forma: c.FormaPago || '', moneda: c.Moneda || 'MXN',
    subtotal: r2_((Number(c.SubTotal) || 0) - (Number(c.Descuento) || 0)), iva: 0, ieps: 0, isrRet: 0, ivaRet: 0, local: 0, total: Number(c.Total) || 0 };
  const hijos = (el, n) => el.getChildren().filter(h => h.getName() === n);
  hijos(raiz, 'Impuestos').forEach(imp => {   // solo el resumen del comprobante, no el de cada concepto
    hijos(imp, 'Traslados').forEach(g => g.getChildren().forEach(t => { const a = atributos_(t), v = Number(a.Importe) || 0; if (a.Impuesto === '002') o.iva += v; else if (a.Impuesto === '003') o.ieps += v; }));
    hijos(imp, 'Retenciones').forEach(g => g.getChildren().forEach(t => { const a = atributos_(t), v = Number(a.Importe) || 0; if (a.Impuesto === '001') o.isrRet += v; else if (a.Impuesto === '002') o.ivaRet += v; }));
  });
  hijos(raiz, 'Complemento').forEach(k => hijos(k, 'ImpuestosLocales').forEach(l => { const a = atributos_(l); o.local += (Number(a.TotaldeRetenciones) || 0) - (Number(a.TotaldeTraslados) || 0); }));
  ['subtotal', 'iva', 'ieps', 'isrRet', 'ivaRet', 'local', 'total'].forEach(k => { o[k] = r2_(o[k] * signo) || 0; });
  return o;
}

const METODO_TXT_ = { PUE: 'PUE (pagada)', PPD: 'PPD (por pagar)' };

/** Todo lo del mes (yyyy-MM). Si el mes no ha terminado, llega hasta hoy. Junta también los XML para el ZIP. */
function datosInformeContadora_(mes) {
  return conMemo_(() => {
    const hoy = hoyMx_(), ultimo = mes + '-' + ('0' + new Date(Number(mes.slice(0, 4)), Number(mes.slice(5)), 0).getDate()).slice(-2);
    const hasta = hoy < ultimo ? hoy : ultimo;
    const dia = f => (f instanceof Date ? ymd_(f) : '');
    const delMes = d => String(d || '').slice(0, 7) === mes;
    const sum = (l, c) => r2_(l.reduce((a, x) => a + (Number(x[c]) || 0), 0));
    const porFecha = (a, b) => (a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0);
    const totales = l => { const t = { n: l.length }; ['subtotal', 'iva', 'ieps', 'isrRet', 'ivaRet', 'local', 'total'].forEach(k => { t[k] = sum(l, k); }); return t; };
    const conImportes = (base, imp, totalHoja) => Object.assign(base, imp || { tipo: '', metodo: '', forma: '', moneda: 'MXN', subtotal: '', iva: '', ieps: '', isrRet: '', ivaRet: '', local: '', total: totalHoja }, { leida: !!imp });
    const xmls = [];

    /* 1. Facturas a clientes, con su ticket */
    const sols = {};
    leerTabla_(hoja_(HOJAS.SOLICITUDES)).forEach(s => { if (s['ID']) sols[String(s['ID'])] = s; });
    const vistas = {}, emitidas = [], conFactura = {};
    leerTabla_(hojaFacturas_()).forEach(f => {
      if (!f['ID solicitud']) return;
      const id = String(f['ID solicitud']), uuid = String(f['UUID'] || '').toUpperCase();
      conFactura[id] = true;
      const fecha = dia(f['Fecha factura']) || dia(f['Subida']);
      if (!delMes(fecha) || (uuid && vistas[uuid])) return;
      if (uuid) vistas[uuid] = true;
      const b = blobDeUrl_(f['XML'], 'x.xml'), txt = b ? b.getDataAsString('UTF-8') : '', s = sols[id] || {};
      if (txt) xmls.push([txt, 'Facturas a clientes/' + fecha + ' ' + id + ' ' + (uuid || 'sin-uuid') + '.xml']);
      emitidas.push(conImportes({ fecha: fecha, id: id, ticket: String(f['Folio ticket'] || ''), rfc: String(f['RFC'] || ''), nombre: String(f['Cliente'] || ''),
        folio: String(f['Serie-Folio'] || ''), uuid: uuid, pago: String(s['Forma de pago'] || '') }, txt ? importesCfdi_(txt) : null, num_(f['Total'])));
    });
    emitidas.sort(porFecha);
    // Solicitudes del mes que no tienen la factura en la app: atendidas sin archivo, o todavía pendientes.
    const sinArchivo = [], pendientes = [];
    Object.keys(sols).forEach(id => {
      const s = sols[id], x = { fecha: dia(s['Fecha solicitud']), id: id, ticket: String(s['Folio ticket'] || ''), nombre: String(s['Nombre o razón social'] || s['RFC'] || '') };
      if (conFactura[id] || !delMes(x.fecha) || RFC_GENERICOS_.indexOf(normalizarRFC(s['RFC'])) >= 0) return;
      if (enviada_(s)) sinArchivo.push(x); else if (s['Estado'] === 'Pendiente') pendientes.push(x);
    });

    /* 2. Complementos de pago (facturas «por definir» que se cobraron este mes) */
    const complementos = leerTabla_(hojaCompl_()).filter(r => r['ID solicitud'] && delMes(dia(r['Fecha pago']) || dia(r['Subido']))).map(r => {
      const b = blobDeUrl_(r['XML'], 'x.xml'), fecha = dia(r['Fecha pago']) || dia(r['Subido']);
      if (b) xmls.push([b.getDataAsString('UTF-8'), 'Complementos de pago/' + fecha + ' ' + r['ID solicitud'] + ' ' + (r['UUID complemento'] || '') + '.xml']);
      return { fecha: fecha, id: String(r['ID solicitud']), rfc: String(r['RFC'] || ''), nombre: String(r['Cliente'] || ''), uuid: String(r['UUID complemento'] || ''), factura: String(r['UUID factura'] || ''), total: num_(r['Monto']) };
    }).sort(porFecha);

    /* 3. Facturas de proveedores */
    const provs = proveedoresBase_(), recibidas = [], atrasadasProv = [], soloPdf = [];
    leerTabla_(hojaFactProv_()).forEach(r => {
      const est = String(r['Estado'] || '');
      if (!r['ID'] || est === 'No es de proveedor' || est === 'Descartada') return;
      const fecha = dia(r['Fecha factura']) || dia(r['Recibida el']), llego = dia(r['Recibida el']);
      const atrasada = !delMes(fecha) && fecha < mes && delMes(llego);   // de otro mes, pero llegó en este
      if (!delMes(fecha) && !atrasada) return;
      const p = provDeFactura_(provs, r['RFC emisor'], r['Correo remitente'], r['Nombre emisor'], r['Proveedor']);
      const uuid = String(r['UUID'] || '').toUpperCase(), nombre = p ? p.nombre : String(r['Proveedor'] || r['Nombre emisor'] || '');
      if (!uuid) { soloPdf.push({ fecha: fecha, nombre: nombre }); return; }
      let txt = '';
      try {
        GmailApp.getMessageById(String(r['Mensaje ID'])).getAttachments().forEach(a => {
          if (txt || !/\.xml$/i.test(a.getName())) return;
          const t = a.getDataAsString('UTF-8'), d = leerCfdi_(t.replace(/^\uFEFF/, ''));
          if (!d.error && String(d.uuid).toUpperCase() === uuid) txt = t;
        });
      } catch (e) { Logger.log('XML de ' + r['ID'] + ': ' + e); }
      if (txt) xmls.push([txt, 'Facturas de proveedores/' + fecha + ' ' + String(r['RFC emisor'] || '') + ' ' + uuid + '.xml']);
      (atrasada ? atrasadasProv : recibidas).push(conImportes({ fecha: fecha, llego: llego, rfc: String(r['RFC emisor'] || ''), nombre: nombre + (est === EST_PAPEL_ ? ' (en papel, falta el XML)' : ''), folio: String(r['Folio'] || ''), uuid: uuid,
        errores: est === 'Con errores' ? String(r['Errores'] || 'Con errores') : '' }, txt ? importesCfdi_(txt) : null, num_(r['Total'])));
    });
    recibidas.sort(porFecha); atrasadasProv.sort(porFecha);

    /* 4. Pagos hechos */
    const pagos = pagosPagados_().filter(p => delMes(p.dia)).map(p => ({ fecha: p.dia, id: String(p.id), nombre: String(p.proveedor || ''), concepto: String(p.concepto || ''),
      tipo: p.tipo === 'Compra de pedido' ? 'Compra (ticket)' : 'Proveedor', banco: p.validado ? 'Sí' : 'No', total: p.importe })).sort(porFecha);
    let sinFactura = [];
    try { sinFactura = informeFacturasProv(claveDuena_(), mes).lista.filter(x => x.nPagos && !x.nFact).map(x => ({ nombre: x.nombre, total: x.pagado })); } catch (e) { Logger.log('Pagos sin factura: ' + e); }

    /* 5. Lo que entra: tarjeta, transferencias y efectivo */
    const cortes = leerTabla_(hojaCortes_()).filter(r => r['Fecha'] instanceof Date && delMes(ymd_(r['Fecha']))).map(r => Object.assign(corteFila_(r), { efectivo: efectivoDia_(r) })).sort(porFecha);
    const todasTr = transfTodas_().filter(t => delMes(t.fecha)).sort(porFecha);
    const transf = todasTr.filter(t => t.estado !== 'Sin confirmar'), trPend = todasTr.filter(t => t.estado === 'Sin confirmar');
    const conDia = {}; cortes.forEach(c => { conDia[c.fecha] = true; });
    const diasSinCorte = [];
    for (let d = 1; d <= Number(hasta.slice(8)); d++) { const f = mes + '-' + ('0' + d).slice(-2); if (!conDia[f] && f !== hoy && !diaCerrado_(f)) diasSinCorte.push(d); }
    const efPanel = efectivoMeses_()[mes] || null, efectivoTxt = efPanel ? efPanel.v : null, efHasta = efPanel ? efPanel.hasta : '';
    const conEfectivo = cortes.filter(c => c.efectivo !== null), efectivoDias = conEfectivo.length ? sum(conEfectivo, 'efectivo') : null;
    const efectivoResto = sum(conEfectivo.filter(c => c.fecha > efHasta), 'efectivo');   // cortes posteriores a lo escrito en el panel
    const efectivoPct = /%$/.test(String(efectivoTxt)) ? num_(efectivoTxt) : null;   // estimado sobre lo cobrado con tarjeta
    const efectivo = efectivoPct !== null ? r2_(sum(cortes.filter(c => c.fecha <= efHasta), 'tarjeta') * efectivoPct / 100 + efectivoResto)
      : efectivoTxt != null ? r2_(Number(efectivoTxt) + efectivoResto) : efectivoDias;

    const R = { debito: sum(cortes, 'debito'), credito: sum(cortes, 'credito'), tarjeta: sum(cortes, 'tarjeta'), comision: sum(cortes, 'comision'),
      transf: sum(transf, 'monto'), efectivo: efectivo, efectivoDias: efectivoDias, efectivoMes: efectivoTxt != null, efectivoPct: efectivoPct, efectivoHasta: efHasta, efectivoEstimado: r2_((efectivo || 0) - efectivoResto),
      diasSinEfectivo: efectivo !== null ? cortes.filter(c => c.efectivo === null && c.fecha > efHasta).map(c => Number(c.fecha.slice(8))) : [],
      pagosProv: sum(pagos.filter(p => p.tipo === 'Proveedor'), 'total'), compras: sum(pagos.filter(p => p.tipo !== 'Proveedor'), 'total'), gastosEfectivo: sum(cortes, 'gastos') };
    R.entro = r2_(R.tarjeta + R.transf + (efectivo || 0));
    R.salio = r2_(R.pagosProv + R.compras + R.comision + R.gastosEfectivo);
    R.diferencia = r2_(R.entro - R.salio);
    return { mes: mes, titulo: nombreMes_(mes), hasta: hasta, completo: hoy > ultimo, resumen: R,
      emitidas: emitidas, tEmitidas: totales(emitidas), recibidas: recibidas, tRecibidas: totales(recibidas), atrasadasProv: atrasadasProv,
      complementos: complementos, tComplementos: sum(complementos, 'total'), pagos: pagos, cortes: cortes, transf: transf,
      avisos: avisosInforme_({ emitidas: emitidas, sinArchivo: sinArchivo, pendientes: pendientes, recibidas: recibidas, soloPdf: soloPdf, atrasadasProv: atrasadasProv,
        sinFactura: sinFactura, trPend: trPend, diasSinCorte: diasSinCorte, R: R }), xmls: xmls };
  });
}

/** Efectivo de un corte: lo que apuntó la cajera o, si llenó las ventas totales, lo que queda al quitar tarjeta y transferencias. null si no se sabe. */
function efectivoDia_(r) {
  const v = r['Efectivo del día'];
  if (v !== '' && v != null) return num_(v);
  const ventas = num_(r['Ventas totales']);
  return ventas > 0 ? r2_(ventas - num_(r['Tarjeta']) - num_(r['Transferencias'])) : null;
}

function dinero_(n) { return n === '' || n == null ? '—' : (n < 0 ? '−$' : '$') + Math.abs(Number(n)).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
function diaMx_(f) { return String(f || '').split('-').reverse().join('/'); }

/** Lo que falta o hay que revisar, en frases sencillas. */
function avisosInforme_(x) {
  const a = [], lista = (l, f) => l.slice(0, 15).map(f).join('; ') + (l.length > 15 ? '; y ' + (l.length - 15) + ' más' : '');
  if (x.R.efectivo === null) a.push('Las ventas en efectivo no están incluidas: la app no las tiene apuntadas. Hay que pedirlas al restaurante.');
  if (x.R.efectivoPct !== null) a.push('El efectivo del 1 al ' + Number(x.R.efectivoHasta.slice(8)) + ' es un cálculo (' + x.R.efectivoPct + ' % de lo cobrado con tarjeta), no lo que se cobró de verdad. Antes de que le llegue a Jovita, cámbialo por el total real.');
  if (x.R.diasSinEfectivo.length) a.push('Días con corte, pero sin el efectivo apuntado (ese efectivo no está sumado): ' + x.R.diasSinEfectivo.join(', ') + '.');
  if (x.diasSinCorte.length) a.push('Días sin corte de tarjeta (sin contar los martes ni otros días de cierre): ' + x.diasSinCorte.join(', ') + '.');
  if (x.pendientes.length) a.push('Solicitudes de factura todavía pendientes: ' + lista(x.pendientes, s => s.id + ' ' + s.nombre + ' (ticket ' + s.ticket + ')') + '.');
  if (x.sinArchivo.length) a.push('Facturas marcadas como enviadas, pero sin su archivo en la app (no suman aquí): ' + lista(x.sinArchivo, s => s.id + ' ' + s.nombre + ' (ticket ' + s.ticket + ')') + '.');
  const sinLeer = x.emitidas.concat(x.recibidas).filter(f => !f.leida);
  if (sinLeer.length) a.push('Facturas sin desglose de IVA porque no se pudo abrir su XML (solo suman en el total): ' + lista(sinLeer, f => f.nombre + ' ' + dinero_(f.total)) + '.');
  const otraMoneda = x.emitidas.concat(x.recibidas).filter(f => f.moneda !== 'MXN' && f.moneda !== 'XXX');
  if (otraMoneda.length) a.push('Facturas en otra moneda (están sumadas sin convertir): ' + lista(otraMoneda, f => f.nombre + ' ' + dinero_(f.total) + ' ' + f.moneda) + '.');
  const err = x.recibidas.filter(f => f.errores);
  if (err.length) a.push('Facturas de proveedores con datos incorrectos (sí están sumadas): ' + lista(err, f => f.nombre + ' ' + (f.folio || '') + ' ' + dinero_(f.total)) + '.');
  if (x.soloPdf.length) a.push('Proveedores que mandaron solo el PDF, sin XML (no suman): ' + lista(x.soloPdf, f => f.nombre + ' ' + diaMx_(f.fecha)) + '.');
  if (x.sinFactura.length) a.push('Pagos sin factura del proveedor este mes: ' + lista(x.sinFactura, p => p.nombre + ' ' + dinero_(p.total)) + '.');
  if (x.atrasadasProv.length) a.push('Llegaron este mes facturas de proveedores con fecha de meses anteriores (van aparte, sin sumar): ' + lista(x.atrasadasProv, f => f.nombre + ' ' + (f.folio || '') + ' del ' + diaMx_(f.fecha) + ' ' + dinero_(f.total)) + '.');
  if (x.trPend.length) a.push('Transferencias de clientes sin confirmar con el banco (no suman): ' + lista(x.trPend, t => diaMx_(t.fecha) + ' ' + dinero_(t.monto)) + '.');
  return a;
}

/* ============================ PDF, EXCEL Y ZIP ============================ */

/** Nombre de la línea de efectivo: dice si es un estimado o si faltan días. */
function efectivoNombre_(R) {
  const n = R.diasSinEfectivo.length;
  const notas = (R.efectivoPct !== null ? ['estimado hasta el día ' + Number(R.efectivoHasta.slice(8)) + ': ' + R.efectivoPct + ' % de la tarjeta'] : []).concat(n ? [(n === 1 ? 'falta 1 día' : 'faltan ' + n + ' días') + ' por apuntar'] : []);
  return 'Ventas en efectivo' + (notas.length ? ' (' + notas.join('; ') + ')' : '');
}

function filasResumen_(d) {
  const R = d.resumen, sinSeparar = r2_(R.tarjeta - R.credito - R.debito);   // cortes apuntados solo con el total del banco
  return {
    entro: [['Ventas con tarjeta de crédito', R.credito], ['Ventas con tarjeta de débito', R.debito]].concat(Math.abs(sinSeparar) >= 0.5 ? [['Ventas con tarjeta sin separar crédito y débito', sinSeparar]] : []).concat([[efectivoNombre_(R), R.efectivo === null ? 'No apuntadas' : R.efectivo],
      ['Transferencias de clientes (' + d.transf.length + ')', R.transf], ['Total que entró', R.entro]]),
    salio: [['Pagos a proveedores', R.pagosProv], ['Compras con ticket', R.compras], ['Comisión de la terminal Getnet, con IVA (calculada)', R.comision]]
      .concat(R.gastosEfectivo ? [['Gastos en efectivo de los cortes', R.gastosEfectivo]] : []).concat([['Total que salió', R.salio]])
  };
}

/** PDF: portada con el resumen y cada apartado en su página. El conversor de Google entiende poco CSS (ni flex ni grid):
 *  todo va con tablas, y las barras son bordes para que salgan también si se imprime sin fondos. */
function informeContadoraPdf_(d) {
  const e = esc_, m = dinero_, R = d.resumen, neg = String(cfg_().NOMBRE_NEGOCIO || 'El Permachan');
  const css = 'body{font-family:Arial,sans-serif;color:#1d1a17;font-size:11px;margin:0}h1{font-size:30px;margin:6px 0 4px}h2{font-size:20px;margin:0 0 4px}h3{font-size:13px;margin:26px 0 8px;color:#6b4a2b}' +
    '.pag{page-break-before:always}.cab{border-bottom:1px solid #cfc4b2;margin-bottom:22px}.cab td{padding:0 0 6px;border:0;font-size:9px;color:#6b625a}.sub{color:#6b625a;font-size:12px;margin:0 0 18px;padding-bottom:12px;border-bottom:3px solid #a8774a}' +
    'table{width:100%;border-collapse:collapse}td,th{padding:8px 7px;border-bottom:1px solid #e5dccb;text-align:left;vertical-align:top;font-size:11px}th{background:#f6f1e7;border-top:1px solid #a8774a;border-bottom:1px solid #a8774a;font-size:10px}' +
    '.n{text-align:right;white-space:nowrap}.tot td{font-weight:bold;background:#f6f1e7;border-top:2px solid #1d1a17;border-bottom:2px solid #1d1a17}.m{color:#6b625a;font-size:9px;margin-top:2px}.g td{font-size:13px;padding:10px 7px}' +
    '.kpi td{width:33%;border:1px solid #cfc4b2;border-top:4px solid #a8774a;padding:14px 12px}.kpi b{display:block;font-size:20px;margin-top:6px;white-space:nowrap}.kpi span{font-size:11px;color:#6b625a}' +
    '.bar td{border:0;padding:7px 7px;font-size:12px;vertical-align:middle}tr{page-break-inside:avoid}thead{display:table-header-group}';
  const val = v => (typeof v === 'number' ? m(v) : e(v));
  const dos = f => '<table class="g">' + f.map((x, i) => '<tr' + (i === f.length - 1 ? ' class="tot"' : '') + '><td>' + e(x[0]) + '</td><td class="n">' + val(x[1]) + '</td></tr>').join('') + '</table>';
  // Barras horizontales, todas a la misma escala dentro de su gráfica
  const barras = f => { const l = f.filter(x => typeof x[1] === 'number' && x[1] > 0), max = Math.max.apply(null, l.map(x => x[1]).concat(1));
    return l.length ? '<table class="bar">' + l.map(x => '<tr><td style="width:36%">' + e(x[0]) + '</td><td style="width:44%"><div style="border-top:14px solid #a8774a;font-size:0;width:' + Math.max(1, Math.round(x[1] / max * 100)) + '%"></div></td><td class="n" style="width:20%">' + m(x[1]) + '</td></tr>').join('') + '</table>' : ''; };
  // cols: [título, función, ¿número?]; pie: celdas del total
  const tabla = (l, cols, pie) => (l.length ? '<table><thead><tr>' + cols.map(c => '<th' + (c[2] ? ' class="n"' : '') + '>' + c[0] + '</th>').join('') + '</tr></thead><tbody>' +
    l.map(x => '<tr>' + cols.map(c => '<td' + (c[2] ? ' class="n"' : '') + '>' + c[1](x) + '</td>').join('') + '</tr>').join('') +
    (pie ? '<tr class="tot">' + pie.map((p, i) => '<td' + (cols[i][2] ? ' class="n"' : '') + '>' + p + '</td>').join('') + '</tr>' : '') + '</tbody></table>' : '<p style="font-size:13px">Nada este mes.</p>');
  const F = filasResumen_(d), tE = d.tEmitidas, tR = d.tRecibidas, periodo = 'Del 01/' + d.mes.slice(5) + '/' + d.mes.slice(0, 4) + ' al ' + diaMx_(d.hasta);
  const ret = x => (x.leida ? m(r2_(x.isrRet + x.ivaRet + x.local)) : '—'), cuantos = (n, uno, varios) => n + ' ' + (n === 1 ? uno : varios);

  // [título, frase, lo que sale en el índice, contenido]
  const partes = [
    ['Dinero que entró', 'Todo lo cobrado en el mes.', m(R.entro), barras(F.entro.slice(0, -1)) + '<h3>Detalle</h3>' + dos(F.entro)],
    ['Dinero que salió', 'Pagos, compras y comisiones del mes.', m(R.salio), barras(F.salio.slice(0, -1)) + '<h3>Detalle</h3>' + dos(F.salio)],
    ['Resumen de facturas', 'Totales de los XML. Las notas de crédito restan.', cuantos(tE.n + tR.n, 'factura', 'facturas'),
      '<table class="g"><tr><th></th><th class="n">A clientes</th><th class="n">De proveedores</th></tr><tr><td>Cuántas</td><td class="n">' + tE.n + '</td><td class="n">' + tR.n + '</td></tr>' +
      [['Subtotal', 'subtotal'], ['IVA', 'iva'], ['IEPS', 'ieps'], ['ISR retenido', 'isrRet'], ['IVA retenido', 'ivaRet'], ['Cedular retenido', 'local'], ['Total', 'total']]
        .map(x => '<tr' + (x[1] === 'total' ? ' class="tot"' : '') + '><td>' + x[0] + '</td><td class="n">' + m(tE[x[1]]) + '</td><td class="n">' + m(tR[x[1]]) + '</td></tr>').join('') + '</table>'],
    ['Tickets facturados a clientes', cuantos(tE.n, 'factura', 'facturas') + ' por ' + m(tE.total), m(tE.total), tabla(d.emitidas, [['Fecha', x => diaMx_(x.fecha)], ['Ticket', x => e(x.ticket) + '<div class="m">' + e(x.id) + '</div>'],
      ['Cliente', x => e(x.nombre) + '<div class="m">' + e(x.rfc) + ' · ' + e(x.uuid.slice(0, 8)) + (x.tipo === 'E' ? ' · nota de crédito' : '') + '</div>'], ['Pago', x => e(x.pago) + '<div class="m">' + e(x.metodo) + '</div>'],
      ['Subtotal', x => m(x.subtotal), 1], ['IVA', x => m(x.iva), 1], ['Retenciones', ret, 1], ['Total', x => m(x.total), 1]],
      ['Total', '', '', '', m(tE.subtotal), m(tE.iva), m(r2_(tE.isrRet + tE.ivaRet + tE.local)), m(tE.total)])]
  ].concat(d.complementos.length ? [['Complementos de pago', 'Facturas «por definir» que se cobraron este mes.', m(d.tComplementos), tabla(d.complementos, [['Fecha pago', x => diaMx_(x.fecha)], ['Solicitud', x => e(x.id)],
    ['Cliente', x => e(x.nombre) + '<div class="m">' + e(x.rfc) + '</div>'], ['Cobrado', x => m(x.total), 1]], ['Total', '', '', m(d.tComplementos)])]] : [], [
    ['Facturas recibidas de proveedores', cuantos(tR.n, 'factura', 'facturas') + ' por ' + m(tR.total), m(tR.total), tabla(d.recibidas, [['Fecha', x => diaMx_(x.fecha)], ['Folio', x => e(x.folio) + '<div class="m">' + e(x.uuid.slice(0, 8)) + '</div>'],
      ['Proveedor', x => e(x.nombre) + '<div class="m">' + e(x.rfc) + (x.tipo === 'E' ? ' · <b>nota de crédito, resta</b>' : '') + (x.errores ? ' · datos incorrectos' : '') + '</div>'], ['Método', x => e(x.metodo)],
      ['Subtotal', x => m(x.subtotal), 1], ['IVA', x => m(x.iva), 1], ['Total', x => m(x.total), 1]], ['Total', '', '', '', m(tR.subtotal), m(tR.iva), m(tR.total)])],
    ['Pagos hechos', 'Pagos a proveedores y compras con ticket.', m(r2_(R.pagosProv + R.compras)), tabla(d.pagos, [['Fecha', x => diaMx_(x.fecha)], ['A quién', x => '<b>' + e(x.nombre) + '</b><div class="m">' + e(x.tipo) + '</div>'], ['Concepto', x => e(x.concepto)],
      ['Visto en Santander', x => x.banco], ['Importe', x => m(x.total), 1]], ['Total', '', '', '', m(r2_(R.pagosProv + R.compras))])],
    ['Ventas por día', 'Tarjeta y efectivo de cada corte de caja.', cuantos(d.cortes.length, 'día', 'días'), tabla(d.cortes, [['Día', x => diaMx_(x.fecha)], ['Crédito', x => m(x.credito), 1], ['Débito', x => m(x.debito), 1], ['Total tarjeta', x => m(x.tarjeta), 1],
      ['Comisión', x => m(x.comision), 1], ['Efectivo', x => m(x.efectivo), 1]], ['Total', m(R.credito), m(R.debito), m(R.tarjeta), m(R.comision), m(R.efectivoDias)]) +
      (R.efectivoMes && R.efectivo !== R.efectivoDias ? '<p class="m">En el resumen, el efectivo del 01 al ' + diaMx_(R.efectivoHasta) + ' es ' + (R.efectivoPct !== null ? 'un estimado (' + R.efectivoPct + ' % de la tarjeta): ' : 'el total que escribió la administración: ') + m(R.efectivoEstimado) + '; después se suma el de cada corte' + '.</p>' : '')],
    ['Transferencias de clientes', 'Solo las confirmadas.', m(R.transf), tabla(d.transf, [['Día', x => diaMx_(x.fecha)], ['Quién', x => e(x.nombre)], ['Importe', x => m(x.monto), 1]], ['Total', '', m(R.transf)])]
  ]);
  const cab = '<table class="cab"><tr><td>' + e(neg) + '</td><td class="n">Informe mensual · ' + e(d.titulo) + '</td></tr></table>';
  const h = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + css + '</style></head><body>' +
    '<div style="font-size:13px;color:#6b4a2b;font-weight:bold">' + e(neg) + '</div><h1>Informe mensual</h1><p class="sub"><b style="font-size:16px;color:#1d1a17">' + e(d.titulo.charAt(0).toUpperCase() + d.titulo.slice(1)) + '</b><br>' + periodo +
    (d.completo ? '' : ' · mes sin terminar') + '</p>' +
    '<table class="kpi"><tr>' + [['Entró', R.entro], ['Salió', R.salio], ['Diferencia', R.diferencia]].map(x => '<td><span>' + x[0] + '</span><b>' + m(x[1]) + '</b></td>').join('') + '</tr></table>' +
    (R.efectivo === null ? '<p class="m" style="font-size:11px">Falta sumar el efectivo: no está apuntado.</p>' : R.efectivoPct !== null ? '<p class="m" style="font-size:11px">El efectivo del 01 al ' + diaMx_(R.efectivoHasta) + ' es un estimado: ' + R.efectivoPct + ' % de lo cobrado con tarjeta (' + m(R.efectivoEstimado) + ').</p>' : '') +
    '<h3>Contenido</h3><table class="g">' + partes.map((p, i) => '<tr><td style="width:24px;color:#6b4a2b"><b>' + (i + 1) + '</b></td><td>' + p[0] + '</td><td class="n">' + p[2] + '</td></tr>').join('') + '</table>' +
    '<p class="m" style="margin-top:20px">Importes en pesos mexicanos. Hecho por la app de ' + e(neg) + ' con lo que hay apuntado en ella; no es la declaración, sino los datos para prepararla.</p>' +
    partes.map((p, i) => '<div class="pag">' + cab + '<h2>' + (i + 1) + '. ' + p[0] + '</h2><p class="sub">' + p[1] + '</p>' + p[3] + '</div>').join('') + '</body></html>';
  return Utilities.newBlob(h, 'text/html', 'informe.html').getAs('application/pdf').setName('Informe_' + d.mes + '.pdf');
}

/** Excel (.xlsx) hecho a mano: es un ZIP con XML dentro. hojas = [{nombre, anchos, filas}]; filas[0] es la cabecera.
 *  Los números van como números con formato de dinero; negrita en la cabecera y en las filas que empiezan por «Total». */
function xlsxBlob_(hojas, nombre) {
  const x = v => esc_(String(v)).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  const col = i => (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') + String.fromCharCode(65 + i % 26);
  const cab = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', ns = 'http://schemas.openxmlformats.org/', doc = ns + 'officeDocument/2006/relationships';
  const b = (ruta, txt) => Utilities.newBlob(cab + txt, 'application/xml', ruta);
  const partes = [
    b('[Content_Types].xml', '<Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      hojas.map((h, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') + '</Types>'),
    b('_rels/.rels', '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + doc + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'),
    b('xl/workbook.xml', '<workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + doc + '"><sheets>' + hojas.map((h, i) => '<sheet name="' + x(h.nombre) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>'),
    b('xl/_rels/workbook.xml.rels', '<Relationships xmlns="' + ns + 'package/2006/relationships">' + hojas.map((h, i) => '<Relationship Id="rId' + (i + 1) + '" Type="' + doc + '/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
      '<Relationship Id="rId' + (hojas.length + 1) + '" Type="' + doc + '/styles" Target="styles.xml"/></Relationships>'),
    // estilos: 0 normal · 1 dinero · 2 cabecera · 3 total texto · 4 total dinero
    b('xl/styles.xml', '<styleSheet xmlns="' + ns + 'spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00;[Red]-&quot;$&quot;#,##0.00"/></numFmts>' +
      '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E5F"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF6F1E7"/></patternFill></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
      '<xf numFmtId="164" fontId="2" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
  ].concat(hojas.map((h, i) => b('xl/worksheets/sheet' + (i + 1) + '.xml', '<worksheet xmlns="' + ns + 'spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
    '<cols>' + h.anchos.map((w, j) => '<col min="' + (j + 1) + '" max="' + (j + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols><sheetData>' +
    h.filas.map((f, n) => { const tot = /^(Total|Diferencia)/.test(String(f[0]));
      return '<row r="' + (n + 1) + '">' + f.map((v, j) => { const ref = col(j) + (n + 1);
        if (v === '' || v == null) return tot ? '<c r="' + ref + '" s="3"/>' : '';
        return typeof v === 'number' ? '<c r="' + ref + '" s="' + (tot ? 4 : 1) + '"><v>' + v + '</v></c>'
          : '<c r="' + ref + '" t="inlineStr" s="' + (n === 0 ? 2 : tot ? 3 : 0) + '"><is><t xml:space="preserve">' + x(v) + '</t></is></c>'; }).join('') + '</row>'; }).join('') + '</sheetData></worksheet>')));
  return Utilities.zip(partes, nombre).setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').setName(nombre);
}

function informeContadoraXlsx_(d) {
  const F = filasResumen_(d), T = d.tEmitidas, P = d.tRecibidas, imp = ['subtotal', 'iva', 'ieps', 'isrRet', 'ivaRet', 'local', 'total'];
  const cabImp = ['Subtotal', 'IVA', 'IEPS', 'ISR retenido', 'IVA retenido', 'Cedular retenido', 'Total'], anImp = [13, 12, 11, 13, 13, 16, 14];
  const tipo = x => (x.tipo === 'E' ? 'Nota de crédito (resta)' : x.tipo === 'P' ? 'Complemento de pago' : 'Factura');
  const filaProv = x => [diaMx_(x.fecha), diaMx_(x.llego), x.nombre, x.rfc, x.folio, x.uuid, tipo(x), METODO_TXT_[x.metodo] || x.metodo].concat(imp.map(k => x[k]), [x.errores]);
  const cabProv = ['Fecha', 'Llegó el', 'Proveedor', 'RFC', 'Folio', 'UUID', 'Tipo', 'Método de pago'].concat(cabImp, ['Datos incorrectos']), anProv = [12, 12, 32, 16, 14, 38, 22, 17].concat(anImp, [50]);
  const hojas = [
    { nombre: 'Resumen', anchos: [58, 18], filas: [['Informe de ' + d.titulo + (d.completo ? '' : ' (hasta el ' + diaMx_(d.hasta) + ')'), 'Importe']].concat(F.entro, [['', '']], F.salio, [['', ''], ['Diferencia (entró − salió)', d.resumen.diferencia], ['', ''],
      ['Facturas a clientes: subtotal', T.subtotal], ['Facturas a clientes: IVA', T.iva], ['Facturas a clientes: ISR retenido', T.isrRet], ['Facturas a clientes: IVA retenido', T.ivaRet], ['Facturas a clientes: cedular retenido', T.local], ['Total de facturas a clientes', T.total], ['', ''],
      ['Facturas de proveedores: subtotal', P.subtotal], ['Facturas de proveedores: IVA', P.iva], ['Total de facturas de proveedores', P.total]]) },
    { nombre: 'Facturas a clientes', anchos: [12, 11, 12, 34, 16, 38, 22, 17, 20].concat(anImp), filas: [['Fecha', 'Solicitud', 'Ticket', 'Cliente', 'RFC', 'UUID', 'Tipo', 'Método de pago', 'Forma de pago'].concat(cabImp)]
      .concat(d.emitidas.map(x => [diaMx_(x.fecha), x.id, x.ticket, x.nombre, x.rfc, x.uuid, tipo(x), METODO_TXT_[x.metodo] || x.metodo, x.pago].concat(imp.map(k => x[k]))), [['Total', '', '', '', '', '', '', '', ''].concat(imp.map(k => T[k]))]) },
    { nombre: 'Complementos de pago', anchos: [12, 11, 34, 16, 38, 38, 14], filas: [['Fecha de pago', 'Solicitud', 'Cliente', 'RFC', 'UUID del complemento', 'UUID de la factura', 'Cobrado']]
      .concat(d.complementos.map(x => [diaMx_(x.fecha), x.id, x.nombre, x.rfc, x.uuid, x.factura, x.total]), [['Total', '', '', '', '', '', d.tComplementos]]) },
    { nombre: 'Facturas de proveedores', anchos: anProv, filas: [cabProv].concat(d.recibidas.map(filaProv), [['Total', '', '', '', '', '', '', ''].concat(imp.map(k => P[k]), [''])]) },
    { nombre: 'Pagos hechos', anchos: [12, 11, 32, 17, 44, 19, 14], filas: [['Fecha', 'Número', 'A quién', 'Tipo', 'Concepto', 'Visto en Santander', 'Importe']]
      .concat(d.pagos.map(x => [diaMx_(x.fecha), x.id, x.nombre, x.tipo, x.concepto, x.banco, x.total]), [['Total', '', '', '', '', '', r2_(d.resumen.pagosProv + d.resumen.compras)]]) },
    { nombre: 'Ventas por día', anchos: [12, 14, 14, 14, 18, 14], filas: [['Día', 'Crédito', 'Débito', 'Total tarjeta', 'Comisión con IVA', 'Efectivo']]
      .concat(d.cortes.map(x => [diaMx_(x.fecha), x.credito, x.debito, x.tarjeta, x.comision, x.efectivo === null ? 'Sin apuntar' : x.efectivo]),
        [['Total', d.resumen.credito, d.resumen.debito, d.resumen.tarjeta, d.resumen.comision, d.resumen.efectivoDias === null ? '' : d.resumen.efectivoDias]]) },
    { nombre: 'Transferencias', anchos: [12, 40, 34, 14], filas: [['Día', 'Quién paga', 'Clave de rastreo', 'Importe']].concat(d.transf.map(x => [diaMx_(x.fecha), x.nombre, x.clave, x.monto]), [['Total', '', '', d.resumen.transf]]) }
  ];
  if (d.atrasadasProv.length) hojas.push({ nombre: 'Proveedores otros meses', anchos: anProv, filas: [cabProv].concat(d.atrasadasProv.map(filaProv)) });
  return xlsxBlob_(hojas, 'Informe_' + d.mes + '.xlsx');
}

/* ============================ CORREO ============================ */

/** Prepara y manda el informe a la contadora con sus copias. previa = va solo a la dueña, con un aviso arriba.
 *  Lanza error si no se pudo enviar. */
function enviarInformeContadora_(mes, previa) {
  const d = datosInformeContadora_(mes), m = dinero_, F = filasResumen_(d), neg = String(cfg_().NOMBRE_NEGOCIO), copias = copiasInforme_();
  const adj = [informeContadoraPdf_(d), informeContadoraXlsx_(d)];
  if (d.xmls.length) adj.push(Utilities.zip(d.xmls.map(x => Utilities.newBlob(x[0], 'application/xml', x[1].replace(/[\\:*?"<>|]/g, '-'))), 'Facturas_XML_' + mes + '.zip'));
  const tabla = (f, total) => '<table cellpadding="7" style="border-collapse:collapse;font-size:16px;width:100%">' + f.map((x, i) => {
    const t = total && i === f.length - 1 ? 'font-weight:bold;background:#f6f1e7;' : '';
    return '<tr><td style="' + t + 'border-bottom:1px solid #e5dccb">' + esc_(x[0]) + '</td><td align="right" style="' + t + 'border-bottom:1px solid #e5dccb;white-space:nowrap">' + (typeof x[1] === 'number' ? m(x[1]) : esc_(x[1])) + '</td></tr>'; }).join('') + '</table>';
  const h3 = t => '<h3 style="margin:22px 0 6px;color:#1f4e5f">' + t + '</h3>';
  const html = '<div style="font-family:Arial,sans-serif;font-size:16px;color:#1d1a17;max-width:620px">' +
    (previa ? '<p style="background:#fff2cc;padding:10px;border-radius:8px"><b>Vista previa solo para ti.</b> A Jovita no le ha llegado. ' +
      (copias.length ? 'Cuando se envíe, irá con copia a ' + esc_(copias.join(' y ')) + '. ' : '<b>Falta poner a quién va la copia</b>: Administración → Informe de facturas → «Con copia a». ') +
      (informeActivo_() ? 'Le llega solo el último día de cada mes, a las 12 de la noche.' : 'Para que le llegue sola cada fin de mes, revisa esto y pulsa «Dar el visto bueno» en Administración → Informe de facturas.') + '</p>' : '') +
    '<p>Hola, Jovita:</p><p>Te mandamos el informe de <b>' + esc_(d.titulo) + '</b> de ' + esc_(neg) + (d.completo ? '' : ' (hasta el ' + diaMx_(d.hasta) + ')') + ', con todo lo que entró y salió, para que hagas la declaración del mes.</p>' +
    '<p style="background:#e8f0f2;padding:12px;border-radius:8px"><b>Qué necesitamos de ti:</b> cuando lo hayas revisado y la declaración de ' + esc_(d.titulo) + ' esté presentada en el SAT, contesta a este correo («Responder a todos») con la <b>declaración</b> y el <b>acuse del SAT</b> adjuntos. Así los guardamos todos.</p>' +
    h3('Dinero que entró') + tabla(F.entro, true) + h3('Dinero que salió') + tabla(F.salio, true) +
    h3('Facturas') + tabla([['A clientes: ' + d.tEmitidas.n + ' (IVA ' + m(d.tEmitidas.iva) + ')', d.tEmitidas.total], ['De proveedores: ' + d.tRecibidas.n + ' (IVA ' + m(d.tRecibidas.iva) + ')', d.tRecibidas.total]], false) +
    (previa && d.avisos.length ? h3('Para revisar (solo te sale a ti, a Jovita no)') + '<ul style="padding-left:20px">' + d.avisos.map(a => '<li style="margin-bottom:6px">' + esc_(a) + '</li>').join('') + '</ul>' : '') +
    h3('Archivos adjuntos') + '<ul style="padding-left:20px"><li><b>PDF</b>: el informe completo, para leer o imprimir.</li><li><b>Excel</b>: las mismas listas, con el IVA y las retenciones de cada factura.</li>' +
    (d.xmls.length ? '<li><b>ZIP</b>: los XML de las facturas.</li>' : '') + '</ul><p>Muchas gracias.<br>' + esc_(neg) + '</p></div>';
  const para = previa ? correoDuenaInf_() : correoContadora_();
  const cc = previa ? [] : copias.concat(correoDuenaInf_().split(',').map(x => x.trim().toLowerCase())).filter((x, i, l) => x && x !== para.toLowerCase() && l.indexOf(x) === i);
  if (!enviarCorreo_(para, (previa ? '[Vista previa] ' : '') + 'Informe para la declaración del mes de ' + d.titulo + ' — ' + neg, html, adj, cc.join(','))) throw new Error('Gmail no aceptó el correo.');
  return { para: [para].concat(cc).join(', '), datos: d };
}

/* ============================ PANEL (Administración) ============================ */

function ultimoDia_(mes) { return mes + '-' + ('0' + new Date(Number(mes.slice(0, 4)), Number(mes.slice(5)), 0).getDate()).slice(-2); }
function efectivoMeses_() {
  let o = {};
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty(PR_INF_EFECTIVO_) || '{}') || {}; } catch (e) { return {}; }
  Object.keys(o).forEach(m => { if (o[m] === null || typeof o[m] !== 'object') o[m] = { v: o[m], hasta: ultimoDia_(m) }; });   // sin fecha = todo el mes
  return o;
}

/** Efectivo apuntado y si ya se envió, para pintar la tarjeta. */
function panelInfMensual(k, mes) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (!mesValido_(mes)) return { ok: false, error: 'Elige un mes.' };
  const ef = efectivoMeses_()[mes];
  return { ok: true, mes: mes, titulo: nombreMes_(mes), efectivo: ef ? ef.v : '', hasta: ef ? ef.hasta : '', contadora: correoContadora_(), copias: copiasInforme_().join(', '), activo: informeActivo_(), enviado: PropertiesService.getScriptProperties().getProperty(PR_INF_ENVIADO_) === mes };
}

/** Visto bueno de la dueña: activa (o para) el envío automático a la contadora cada fin de mes. */
function panelInfMensualActivar(k, si) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (si && !copiasInforme_().length) return { ok: false, error: 'Antes escribe a quién va la copia y pulsa Guardar.' };
  PropertiesService.getScriptProperties().setProperty(PR_INF_ACTIVO_, si ? 'SI' : 'NO');
  return { ok: true, activo: !!si };
}

/** Guarda quién recibe copia del informe (vacío = nadie). */
function panelInfMensualCopias(k, texto) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const l = String(texto || '').split(/[,;\s]+/).filter(String), mal = l.filter(x => !emailValido_(x));
  if (mal.length) return { ok: false, error: 'Este correo no parece válido: ' + mal[0] };
  setConfig_('CORREOS_COPIA_INFORME', l.join(', ').toLowerCase());
  return { ok: true, copias: copiasInforme_().join(', ') };
}

/** Guarda las ventas en efectivo del día 1 al día «hasta» (vacío = hoy o fin de mes): una cantidad o un porcentaje de la tarjeta, «20%» (monto vacío = quitar). */
function panelInfMensualEfectivo(k, mes, monto, hasta) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (!mesValido_(mes)) return { ok: false, error: 'Elige un mes.' };
  const o = efectivoMeses_(), vacio = String(monto == null ? '' : monto).trim() === '', n = num_(monto), pct = /%\s*$/.test(String(monto));
  if (!vacio && (n < 0 || !/\d/.test(String(monto)))) return { ok: false, error: 'Escribe una cantidad, por ejemplo 45000.' };
  if (pct && !(n > 0 && n <= 100)) return { ok: false, error: 'Escribe un porcentaje entre 1 y 100, por ejemplo 20%.' };
  const valor = pct ? n + '%' : n, hoy = hoyMx_(), fin = ultimoDia_(mes), dia = String(hasta || '') || (hoy < fin ? hoy : fin);
  if (!vacio && !(/^\d{4}-\d{2}-\d{2}$/.test(dia) && dia.slice(0, 7) === mes && dia <= fin)) return { ok: false, error: '«Hasta el día» tiene que ser un día de ese mes.' };
  if (vacio) delete o[mes]; else o[mes] = { v: valor, hasta: dia };
  PropertiesService.getScriptProperties().setProperty(PR_INF_EFECTIVO_, JSON.stringify(o));
  return { ok: true, efectivo: vacio ? '' : valor, hasta: vacio ? '' : dia };
}

function panelInfMensualPdf(k, mes) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (!mesValido_(mes)) return { ok: false, error: 'Elige un mes.' };
  const b = informeContadoraPdf_(datosInformeContadora_(mes));
  return { ok: true, nombre: b.getName(), b64: Utilities.base64Encode(b.getBytes()) };
}

/** aQuien: 'yo' (vista previa) o 'contadora' (con las copias). */
function panelInfMensualEnviar(k, mes, aQuien) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  if (!mesValido_(mes)) return { ok: false, error: 'Elige un mes.' };
  const ella = aQuien === 'contadora';
  const r = enviarInformeContadora_(mes, !ella);
  // Si el mes ya terminó, queda como enviado y no sale otra vez solo. Si se manda a medias, el completo sale igual.
  if (ella && r.datos.completo && mes === mesPorEnviar_(new Date())) PropertiesService.getScriptProperties().setProperty(PR_INF_ENVIADO_, mes);
  return { ok: true, para: r.para };
}
