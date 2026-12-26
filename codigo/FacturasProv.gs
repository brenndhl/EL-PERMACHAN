/****************************************************************
 * FACTURAS DE PROVEEDORES (#17 y #20)
 *  - Cada hora revisa en Gmail los correos con XML de CFDI que aún no tienen la etiqueta
 *    «Fact_Proveedores»: comprueba los datos del receptor y lo apunta en la hoja «Facturas proveedores».
 *    Solo lleva esa etiqueta lo que de verdad es factura de un proveedor (ver Etiquetas.gs).
 *  - Las correctas se mandan a la contadora en UN correo al día (~18:00, con PDF + XML).
 *  - Las que traen errores NO se mandan: aparecen en Administración → Proveedores y desde ahí se
 *    puede pedir al proveedor que las corrija.
 * Configuración (hoja Config; la crea instalarFacturasProveedores):
 *   RFC_NEGOCIO, NOMBRE_FISCAL, CP_FISCAL   datos fiscales que deben traer las facturas
 *   FACTURAS_PRUEBA = SI                    modo prueba: el resumen va a la dueña y no a la contadora
 ****************************************************************/

const HOJA_FACT_PROV_ = 'Facturas proveedores';
const COL_FACT_PROV = ['ID', 'Recibida el', 'Proveedor', 'RFC emisor', 'Nombre emisor', 'UUID', 'Folio', 'Fecha factura', 'Total',
  'Estado', 'Errores', 'Correo remitente', 'Mensaje ID', 'Archivos', 'Enviada a contadora', 'Aviso al proveedor', 'Llegó a'];
const ETQ_FACT_REV_ = 'Fact_Proveedores';   // antes «Permachan/Factura revisada» (Etiquetas.gs pasa los correos viejos)
const REGIMEN_RECEPTOR_ = '626';   // RESICO
const USO_CFDI_ = 'G03';           // Gastos en general

function hojaFactProv_() {
  const nueva = !HOJAS_ABIERTAS_[HOJA_FACT_PROV_] && !ss_().getSheetByName(HOJA_FACT_PROV_);
  const sh = asegurarCols_(hojaCon_(HOJA_FACT_PROV_, COL_FACT_PROV), COL_FACT_PROV);
  if (nueva) {
    sh.getRange(2, 2, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange(2, 9, sh.getMaxRows() - 1, 1).setNumberFormat('$#,##0.00');
  }
  return sh;
}

/** Ejecutar UNA vez: crea los datos de Config, la hoja y los dos activadores (cada hora y diario a las 18). */
function instalarFacturasProveedores() {
  const c = cfg_();
  ['RFC_NEGOCIO', 'NOMBRE_FISCAL', 'CP_FISCAL'].forEach(k => { if (c[k] === undefined) setConfig_(k, ''); });
  if (c.FACTURAS_PRUEBA === undefined) setConfig_('FACTURAS_PRUEBA', 'SI');
  hojaFactProv_();
  ScriptApp.getProjectTriggers().forEach(t => { if (['revisarFacturasProveedores', 'enviarResumenFacturasProveedores'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('revisarFacturasProveedores').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('enviarResumenFacturasProveedores').timeBased().atHour(18).everyDays(1).inTimezone(TZ_MX_).create();
  Logger.log('Listo. Rellena RFC_NEGOCIO, NOMBRE_FISCAL y CP_FISCAL en Config. FACTURAS_PRUEBA=SI manda los resúmenes solo a la dueña; cámbialo a NO para activarlos.');
}

/* ---------------------------- Lectura del CFDI ---------------------------- */

function atributos_(el) { const o = {}; el.getAttributes().forEach(a => { o[a.getName()] = a.getValue(); }); return o; }

/** Devuelve los datos relevantes de un XML de CFDI (3.3 o 4.0) o {error}. */
function leerCfdi_(xml) {
  let raiz;
  try { raiz = XmlService.parse(xml).getRootElement(); } catch (e) { return { error: 'El XML no se puede leer.' }; }
  if (raiz.getName() !== 'Comprobante') return { error: 'El XML no es un CFDI.' };
  const o = { comp: atributos_(raiz), emisor: {}, receptor: {}, uuid: '' };
  const visita = el => {
    const n = el.getName();
    if (n === 'Emisor') o.emisor = atributos_(el);
    else if (n === 'Receptor') o.receptor = atributos_(el);
    else if (n === 'TimbreFiscalDigital') o.uuid = atributos_(el).UUID || '';
    el.getChildren().forEach(visita);
  };
  visita(raiz);
  return o;
}

function normTxt_(s) { return String(s || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }

/** Lista de errores de una factura (vacía si está bien). */
function erroresFactura_(d, tienePdf) {
  const c = cfg_(), err = [];
  const rfc = String(c.RFC_NEGOCIO || '').trim().toUpperCase(), nom = normTxt_(c.NOMBRE_FISCAL), cp = String(c.CP_FISCAL || '').trim();
  if (!rfc) err.push('Falta configurar RFC_NEGOCIO en Config (no se pudo comprobar el receptor).');
  else if (String(d.receptor.Rfc || '').toUpperCase() !== rfc) err.push('RFC del receptor incorrecto: trae ' + (d.receptor.Rfc || '(vacío)') + ' y debe ser ' + rfc + '.');
  if (nom && normTxt_(d.receptor.Nombre) !== nom) err.push('Nombre del receptor incorrecto: trae «' + (d.receptor.Nombre || '') + '».');
  const reg = d.receptor.RegimenFiscalReceptor;
  if (reg !== REGIMEN_RECEPTOR_) err.push('Régimen fiscal del receptor: trae ' + (reg || '(vacío)') + ' y debe ser ' + REGIMEN_RECEPTOR_ + ' (RESICO).');
  if (d.receptor.UsoCFDI !== USO_CFDI_) err.push('Uso de CFDI: trae ' + (d.receptor.UsoCFDI || '(vacío)') + ' y debe ser ' + USO_CFDI_ + ' (Gastos en general).');
  if (cp && String(d.receptor.DomicilioFiscalReceptor || '') !== cp) err.push('Código postal del receptor: trae ' + (d.receptor.DomicilioFiscalReceptor || '(vacío)') + ' y debe ser ' + cp + '.');
  if (!d.uuid) err.push('La factura no está timbrada (no trae UUID).');
  if (!tienePdf) err.push('Falta el PDF de la factura.');
  return err;
}

/** Proveedor de la lista que corresponde a una factura o pago: 1) RFC, 2) correo remitente,
 *  3) nombre guardado o del XML (nombre, «otros nombres», tipo o parecido: ver provPorNombre_). */
function provDeFactura_(lista, rfcEmisor, remitente, nombreEmisor, nombreGuardado) {
  const rfc = String(rfcEmisor || '').trim().toUpperCase(), rem = String(remitente || '').toLowerCase();
  return (rfc && lista.filter(p => p.rfc === rfc)[0]) ||
    (rem && lista.filter(p => p.correo && p.correo.split(/[,;\s]+/).some(c => c && rem.indexOf(c.toLowerCase()) >= 0))[0]) ||
    provPorNombre_(lista, nombreGuardado) || provPorNombre_(lista, nombreEmisor) || null;
}

function esNoResponder_(correo) { return /no-?reply|no-?respon|notificaci|facturacion@.*(sat|pac)|mailer-daemon/i.test(String(correo || '')); }

/** Proveedor de la factura; si no existe en la lista, lo da de alta (Tipo «Otro», con RFC y el correo del remitente). */
function proveedorDeFactura_(rfcEmisor, remitente, nombreEmisor, idFactura) {
  let lista = [];
  try { lista = proveedoresBase_(); } catch (e) { Logger.log(e); }
  const p = provDeFactura_(lista, rfcEmisor, remitente, nombreEmisor, '');
  if (p) return p.nombre;
  const nombre = String(nombreEmisor || rfcEmisor || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  if (!nombre) return 'Proveedor nuevo';
  try {
    const correo = String(remitente || '').replace(/^.*<|>.*$/g, '').trim().toLowerCase();
    const id = sigId_('SIG_PROV', 'PR-');
    agregarFila_(hojaProveedores_(), COL_PROV, { 'ID': id, 'Nombre': nombre, 'Tipo': 'Otro',
      'Correo facturas': emailValido_(correo) && !esNoResponder_(correo) ? correo : '', 'Teléfono': '',
      'Notas': 'Alta automática por factura recibida' + (idFactura ? ' (' + idFactura + ')' : '') + '. Falta poner tipo y teléfono.',
      'Actualizado el': new Date(), 'Actualizado por': 'Automático (factura)', 'RFC': String(rfcEmisor || '').trim().toUpperCase() });
    actividad_('Automático', 'Proveedor nuevo', id + ' · ' + nombre);
    return nombre;
  } catch (e) { Logger.log('No se pudo dar de alta el proveedor: ' + e); return 'Proveedor nuevo: ' + nombre; }
}

/** Facturas ya registradas como «Proveedor nuevo: …»: las liga a su proveedor o lo da de alta. */
function altaProveedoresPendientes_(sh) {
  const cP = COL_FACT_PROV.indexOf('Proveedor') + 1;
  leerTabla_(sh).forEach((r, i) => {
    if (!r['ID'] || !/^Proveedor nuevo/i.test(String(r['Proveedor'])) || String(r['Estado']) === 'No es de proveedor') return;
    const n = proveedorDeFactura_(r['RFC emisor'], r['Correo remitente'], r['Nombre emisor'], r['ID']);
    if (!/^Proveedor nuevo/i.test(n)) sh.getRange(i + 2, cP).setValue(n);
  });
}

/* ---------------------------- Revisión (cada hora) ---------------------------- */

/** RFC del restaurante (Config > RFC_NEGOCIO). */
function rfcNegocio_() { return String(cfg_().RFC_NEGOCIO || 'CACL910204AJ0').trim().toUpperCase(); }

/** ¿La factura la emitimos nosotros? (facturas a clientes que manda la contadora, complementos de pago…) */
function esFacturaNuestra_(d) { return String((d.emisor || {}).Rfc || '').trim().toUpperCase() === rfcNegocio_(); }

/** Quita de la lista de proveedores las facturas que son nuestras (emitidas a clientes) y no se han mandado a la contadora. */
function limpiarFacturasNuestras_(sh) {
  const v = leerTabla_(sh), rfc = rfcNegocio_();
  const cE = COL_FACT_PROV.indexOf('Estado') + 1, cErr = COL_FACT_PROV.indexOf('Errores') + 1;
  v.forEach((r, i) => {
    if (String(r['RFC emisor'] || '').trim().toUpperCase() !== rfc) return;
    if (['Con errores', 'Correcta'].indexOf(String(r['Estado'])) < 0 || r['Enviada a contadora']) return;
    sh.getRange(i + 2, cE).setValue('No es de proveedor');
    sh.getRange(i + 2, cErr).setValue('Factura emitida por nosotros a un cliente: no es de proveedor.');
  });
}

/** Correos nuestros (no son de proveedor): la cuenta de la app, la de Brenda y lo de Config > CORREOS_PROPIOS. */
function correosPropios_() {
  let yo = ''; try { yo = Session.getEffectiveUser().getEmail(); } catch (e) { yo = ''; }
  return listaCorreos_([yo, 'elpermachan@gmail.com', 'calzadaleticia95@gmail.com', cfg_().CORREOS_PROPIOS, cfg_().CORREO_DUENA].join(','))
    .map(c => c.toLowerCase());
}
function soloCorreo_(s) { const m = String(s || '').match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/); return m ? m[0].toLowerCase() : ''; }

/** Remitente real de un correo: si lo reenvió a mano una cuenta nuestra («Fwd:»), el «De:» original del texto. */
function remitenteReal_(m, propios) {
  const from = m.getFrom();
  if (propios.indexOf(soloCorreo_(from)) < 0) return from;
  const cuerpo = String(m.getPlainBody() || '');
  const re = /^\s*(?:De|From)\s*:\s*(.+)$/gim;
  let x;
  while ((x = re.exec(cuerpo))) { const c = soloCorreo_(x[1]); if (c && propios.indexOf(c) < 0) return x[1].trim(); }
  return from;
}

/** A qué cuenta llegó: «calzadaleticia95» si se lo mandaron a ella (filtro de reenvío o reenvío a mano), si no «elpermachan». */
function cuentaDeLlegada_(m) {
  const txt = [m.getTo(), m.getCc(), m.getFrom(), (function () { try { return m.getHeader('X-Forwarded-For'); } catch (e) { return ''; } })()].join(' ').toLowerCase();
  return txt.indexOf('calzadaleticia95') >= 0 ? 'calzadaleticia95' : 'elpermachan';
}

function revisarFacturasProveedores() {
  try { asegurarActivadorTransf_(); } catch (e) { Logger.log('Activador transferencias: ' + e); }
  try { correccionesCaja_(); } catch (e) { Logger.log('Correcciones de caja: ' + e); }
  try { asegurarInformeContadora_(); } catch (e) { Logger.log('Informe mensual: ' + e); }
  try { asegurarResumenWhatsApp_(); } catch (e) { Logger.log('Resumen WhatsApp: ' + e); }
  try { ordenarEtiquetasCorreo(); } catch (e) { Logger.log('Etiquetas: ' + e); }
  const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) return;
  try {
    limpiarFacturasNuestras_(hojaFactProv_());
    altaProveedoresPendientes_(hojaFactProv_());
    const etq = GmailApp.getUserLabelByName(ETQ_FACT_REV_) || GmailApp.createLabel(ETQ_FACT_REV_);
    const sh = hojaFactProv_();
    const uuids = {}, msgs = {};
    leerTabla_(sh).forEach(r => { if (r['UUID'] && r['Estado'] !== EST_PAPEL_) uuids[String(r['UUID'])] = true; if (r['Mensaje ID']) msgs[String(r['Mensaje ID'])] = true; });
    const propios = correosPropios_(), contadora = remitentesContadora_();
    const vistos = hilosSinFactProv_();
    // Sin lo que manda la propia app (from:me) ni las facturas a clientes de la contadora (Fact_Clientes).
    // Se pasa página a página: los hilos que ya se vio que no son de proveedor no deben tapar a los nuevos.
    // Tampoco las solicitudes de factura (Jovita responde ahí con el XML de la factura al cliente) ni los complementos.
    const q = 'has:attachment filename:xml -from:me -label:"' + ETQ_FACT_REV_ + '" -label:"' + ETIQUETA_IMPORTADO_ + '" -label:"Solicitud_Factura" -label:"Complementos_Pago" ' +
      remitentesContadora_().map(c => '-from:' + c).join(' ') + ' newer_than:45d';
    // Y las respuestas de la contadora a «Factura en papel…» con el XML: puede contestar varias veces en el mismo hilo,
    // así que se miran aunque ya tenga etiqueta (lo ya apuntado se salta por su folio fiscal).
    const qPapel = 'has:attachment filename:xml subject:"' + ASUNTO_PAPEL_ + '" {' + contadora.map(c => 'from:' + c).join(' ') + '} newer_than:20d';
    [q, qPapel].forEach(busca => {
    const papel = busca === qPapel;
    let hechos = 0;
    for (let ini = 0; ini < 500 && hechos < 40; ini += 50) {
      const hilos = GmailApp.search(busca, ini, 50);
      hilos.forEach(h => {
        if (hechos >= 40 || (!papel && vistos.indexOf(h.getId()) >= 0)) return;
        hechos++;
        let deProv = false;   // solo se etiqueta Fact_Proveedores si trae una factura de proveedor
        const mensajes = h.getMessages();
        // PDF de todo el hilo: a veces el PDF y el XML llegan en correos distintos del mismo hilo.
        const pdfsHilo = [];
        mensajes.forEach(m => m.getAttachments({ includeInlineImages: false, includeAttachments: true }).forEach(a => { if (/\.pdf$/i.test(a.getName())) pdfsHilo.push(a.getName()); }));
        mensajes.forEach(m => {
          if (papel && contadora.indexOf(soloCorreo_(m.getFrom())) < 0) return;
          const adj = m.getAttachments({ includeInlineImages: false, includeAttachments: true });
          const xmls = adj.filter(a => /\.xml$/i.test(a.getName()));
          const pdfs = adj.filter(a => /\.pdf$/i.test(a.getName()));
          xmls.forEach(a => {
            const d = leerCfdi_(a.getDataAsString('UTF-8'));
            if (d.error) return;                                   // XML que no es factura: se ignora
            if (esFacturaNuestra_(d)) return;                      // la emitimos NOSOTROS (a un cliente o complemento): no es de proveedor
            deProv = true;
            if (d.uuid && uuids[d.uuid]) return;                   // ya registrada
            const err = erroresFactura_(d, papel || pdfs.length > 0 || pdfsHilo.length > 0);
            const remit = papel ? '' : remitenteReal_(m, propios);   // la contadora no es el proveedor
            const f = d.comp.Fecha ? new Date(d.comp.Fecha) : '';
            const idFP = sigId_('SIG_FACTPROV', 'FP-');
            agregarFila_(sh, COL_FACT_PROV, { 'ID': idFP, 'Recibida el': m.getDate(),
              'Proveedor': proveedorDeFactura_(d.emisor.Rfc, propios.indexOf(soloCorreo_(remit)) >= 0 ? '' : remit, d.emisor.Nombre, idFP), 'RFC emisor': d.emisor.Rfc || '', 'Nombre emisor': d.emisor.Nombre || '',
              'UUID': d.uuid, 'Folio': (d.comp.Serie || '') + (d.comp.Folio || ''), 'Fecha factura': f, 'Total': num_(d.comp.Total),
              'Estado': err.length ? 'Con errores' : 'Correcta', 'Errores': err.join(' | '), 'Correo remitente': remit, 'Mensaje ID': m.getId(),
              'Archivos': xmls.concat(pdfs).map(x => x.getName()).join(' | '), 'Enviada a contadora': papel ? m.getDate() : '', 'Llegó a': cuentaDeLlegada_(m) });
            if (d.uuid) uuids[d.uuid] = true;
            msgs[m.getId()] = true;
            try { cerrarPdfSinXml_(sh, idFP); cerrarPapel_(sh, d.uuid, idFP); } catch (e) { Logger.log(e); }
          });
        });
        if (deProv) h.addLabel(etq); else if (!papel) anotarHiloSinFactProv_(h.getId());
      });
      if (hilos.length < 50) break;
    }
    });
    try { papelPendienteContadora_(); } catch (e) { Logger.log('Papel a la contadora: ' + e); }
    try { revisarPdfSinXml_(sh, msgs, propios); } catch (e) { Logger.log('PDF sin XML: ' + e); }
    try { rellenarLlegada_(sh); } catch (e) { Logger.log('Llegó a: ' + e); }
    try { reclamarFacturasConErrores_(sh); } catch (e) { Logger.log('Reclamaciones: ' + e); }
  } finally { lock.releaseLock(); }
}

/** Facturas apuntadas antes de existir la columna «Llegó a»: se rellena mirando el correo (20 por vez). */
function rellenarLlegada_(sh) {
  const c = COL_FACT_PROV.indexOf('Llegó a') + 1;
  let n = 0;
  leerTabla_(sh).forEach((r, i) => {
    if (n >= 20 || !r['ID'] || r['Llegó a'] || !r['Mensaje ID']) return;
    n++;
    let v = '—';
    try { v = cuentaDeLlegada_(GmailApp.getMessageById(String(r['Mensaje ID']))); } catch (e) { v = '—'; }
    sh.getRange(i + 2, c).setValue(v);
  });
}

/** Al llegar el XML de un proveedor, se da por resuelto su aviso «solo PDF» de los 15 días anteriores o posteriores. */
function cerrarPdfSinXml_(sh, idNuevo) {
  const filas = leerTabla_(sh), nueva = filas.filter(r => String(r['ID']) === idNuevo)[0];
  if (!nueva) return;
  const t = r => (r['Recibida el'] instanceof Date ? r['Recibida el'].getTime() : 0);
  const cE = COL_FACT_PROV.indexOf('Estado') + 1, cR = COL_FACT_PROV.indexOf('Errores') + 1;
  filas.forEach((r, i) => {
    if (r['Estado'] !== 'Con errores' || r['UUID'] || !/solo el PDF/.test(String(r['Errores'])) || r['Proveedor'] !== nueva['Proveedor']) return;
    if (Math.abs(t(r) - t(nueva)) > 15 * 86400000) return;
    sh.getRange(i + 2, cE).setValue('Descartada');
    sh.getRange(i + 2, cR).setValue(String(r['Errores']) + ' → Resuelto: llegó el XML (' + idNuevo + ').');
  });
}

/** Proveedores conocidos que mandan solo el PDF (sin XML): se apunta como «Con errores — falta el XML»
 *  para que se vea en Proveedores y se le pueda pedir. Solo correos de proveedores de la lista. */
function revisarPdfSinXml_(sh, msgs, propios) {
  const lista = proveedoresBase_();
  const correos = [];
  lista.forEach(p => String(p.correo || '').split(/[,;\s]+/).forEach(c => { c = c.trim().toLowerCase(); if (c && propios.indexOf(c) < 0 && correos.indexOf(c) < 0) correos.push(c); }));
  if (!correos.length) return;
  const etq = GmailApp.getUserLabelByName(ETQ_FACT_REV_) || GmailApp.createLabel(ETQ_FACT_REV_);
  const q = '(' + correos.map(c => 'from:' + c).join(' OR ') + ') has:attachment filename:pdf -filename:xml -label:"' + ETQ_FACT_REV_ + '" newer_than:45d';
  GmailApp.search(q, 0, 30).forEach(h => {
    let alguno = false;
    h.getMessages().forEach(m => {
      if (msgs[m.getId()]) return;
      const adj = m.getAttachments({ includeInlineImages: false, includeAttachments: true });
      if (adj.some(a => /\.xml$/i.test(a.getName()))) return;
      const pdfs = adj.filter(a => /\.pdf$/i.test(a.getName()));
      if (!pdfs.length) return;
      const remit = m.getFrom(), p = provDeFactura_(lista, '', remit, '', '');
      if (!p) return;
      const idFP = sigId_('SIG_FACTPROV', 'FP-');
      agregarFila_(sh, COL_FACT_PROV, { 'ID': idFP, 'Recibida el': m.getDate(), 'Proveedor': p.nombre, 'RFC emisor': p.rfc || '', 'Nombre emisor': '',
        'UUID': '', 'Folio': '', 'Fecha factura': m.getDate(), 'Total': 0, 'Estado': 'Con errores',
        'Errores': 'Mandó solo el PDF: falta el XML de la factura (sin XML no se puede comprobar ni deducir).', 'Correo remitente': remit, 'Mensaje ID': m.getId(),
        'Archivos': pdfs.map(x => x.getName()).join(' | '), 'Llegó a': cuentaDeLlegada_(m) });
      msgs[m.getId()] = true; alguno = true;
    });
    if (alguno) h.addLabel(etq);
  });
}

/* ---------------------------- Resumen diario a la contadora ---------------------------- */

function enviarResumenFacturasProveedores() {
  try { avisarDuenaFacturasProv_(); } catch (e) { Logger.log('Aviso a la dueña: ' + e); }
  const c = cfg_(), prueba = String(c.FACTURAS_PRUEBA || 'SI').toUpperCase() !== 'NO';
  const sh = hojaFactProv_(), filas = leerTabla_(sh);
  const pend = filas.map((r, i) => ({ r: r, fila: i + 2 })).filter(x => x.r['ID'] && x.r['Estado'] === 'Correcta' && !x.r['Enviada a contadora']);
  if (!pend.length) return { enviadas: 0 };
  const para = prueba ? String(c.CORREO_DUENA || c.CORREOS_AVISO) : correoContadora_();
  if (!para) { Logger.log('No hay correo de la contadora.'); return { enviadas: 0 }; }
  const adj = [], lineas = [];
  pend.forEach(x => {
    const nombres = String(x.r['Archivos'] || '').split(' | ');
    try {
      GmailApp.getMessageById(String(x.r['Mensaje ID'])).getAttachments().forEach(a => { if (nombres.indexOf(a.getName()) >= 0 && !adj.some(y => y.getName() === a.getName())) adj.push(a.copyBlob()); });
    } catch (e) { Logger.log('Adjuntos de ' + x.r['ID'] + ': ' + e); }
    lineas.push('<tr><td>' + esc_(x.r['Proveedor']) + '</td><td>' + esc_(x.r['Folio']) + '</td><td align="right">' + esc_('$' + num_(x.r['Total']).toFixed(2)) + '</td></tr>');
  });
  const html = '<div style="font-family:Arial,sans-serif"><p>' + (prueba ? '<b>[PRUEBA — no se envió a la contadora]</b><br>' : '') +
    'Facturas de proveedores de ' + esc_(c.NOMBRE_NEGOCIO) + ' (' + pend.length + '), con PDF y XML adjuntos.</p>' +
    '<table cellpadding="6" style="border-collapse:collapse"><tr style="background:#e8f0f2"><th align="left">Proveedor</th><th align="left">Folio</th><th align="right">Total</th></tr>' + lineas.join('') + '</table></div>';
  GmailApp.sendEmail(para, 'Facturas de proveedores — ' + c.NOMBRE_NEGOCIO + ' — ' + hoyMx_(), 'Facturas de proveedores adjuntas.', { htmlBody: html, attachments: adj, name: String(c.NOMBRE_NEGOCIO) });
  if (!prueba) {   // en modo prueba no se marcan, para poder repetir el envío
    const col = COL_FACT_PROV.indexOf('Enviada a contadora') + 1, ahora = new Date();
    pend.forEach(x => sh.getRange(x.fila, col).setValue(ahora).setNumberFormat('dd/mm/yyyy hh:mm'));
  }
  return { enviadas: pend.length, para: para, prueba: prueba };
}

/** Regla de Brenda (14/12/2026): si la factura cuadra o no con lo pagado (un pago o la suma de varios) SOLO se le avisa
 *  a ella y en la app; no frena el envío a Jovita ni provoca reclamación. Un correo al día (18 h) con las facturas
 *  de proveedor que llegaron ese día. */
function avisarDuenaFacturasProv_() {
  const tz = Session.getScriptTimeZone(), hoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const filas = leerTabla_(hojaFactProv_()).filter(r => r['ID'] && r['Recibida el'] instanceof Date &&
    Utilities.formatDate(r['Recibida el'], tz, 'yyyy-MM-dd') === hoy && ['No es de proveedor', 'Descartada'].indexOf(String(r['Estado'])) < 0);
  if (!filas.length) return 0;
  const pagos = {};
  const res = facturasProvResumen_();
  Object.keys(res).forEach(k => (res[k].hist || []).forEach(h => { pagos[h.id] = h.pago; }));
  const m = x => '$' + num_(x).toFixed(2);
  const lin = filas.map(r => {
    const p = pagos[String(r['ID'])];
    const cuadra = p ? (p.varios ? '✔ suma de ' + p.varios + ' pagos (' + p.id + ')' : p.compartido ? '✔ un pago (' + p.id + ') cubre ' + p.compartido + ' facturas' : '✔ pago ' + p.id) + (p.pagado ? '' : ' — aún pendiente')
      : '⚠️ no cuadra con ningún pago';
    const est = String(r['Estado']) === 'Correcta' ? 'Correcta → a Jovita' : String(r['Estado']) === EST_PAPEL_ ? 'En papel → falta el XML' : 'Con errores → reclamación';
    return '<tr><td>' + esc_(r['Proveedor']) + '</td><td>' + esc_(r['Folio'] || '') + '</td><td align="right">' + m(r['Total']) + '</td><td>' + esc_(est) + '</td><td>' + esc_(cuadra) + '</td></tr>';
  });
  enviarCorreo_(String(cfg_().CORREO_DUENA || CORREO_CONTACTO_APPS_), 'Facturas de proveedores de hoy: ' + filas.length + ' — ¿cuadran con los pagos?',
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial,sans-serif"><tr><th>Proveedor</th><th>Folio</th><th>Total</th><th>Factura</th><th>Pagos</th></tr>' +
    lin.join('') + '</table><p>Lo mismo lo ves en la app, en Proveedores.</p>');
  return filas.length;
}

/* ---------------------------- Para la pantalla de Proveedores ---------------------------- */

/** Por proveedor (ID → última factura) para Administración y Caja.
 *  Liga cada factura con su proveedor por RFC (o correo / nombre) y, de paso, apunta el RFC en Proveedores
 *  y corrige el nombre «Proveedor nuevo: …» en la hoja de facturas para que la próxima vez cuadre directo. */
function facturasProvResumen_(lista) {
  lista = lista || proveedoresBase_();
  const out = {}, rfcNuevo = {}, nombreFix = [];
  const shF = hojaFactProv_();
  leerTabla_(shF).forEach((r, i) => {
    if (!r['ID'] || String(r['Estado']) === 'No es de proveedor') return;
    const p = provDeFactura_(lista, r['RFC emisor'], r['Correo remitente'], r['Nombre emisor'], r['Proveedor']);
    if (!p) return;
    const rfc = String(r['RFC emisor'] || '').trim().toUpperCase();
    if (!p.rfc && rfc && !lista.some(x => x.rfc === rfc)) rfcNuevo[p.id] = rfc;
    if (String(r['Proveedor']) !== p.nombre) nombreFix.push([i + 2, p.nombre]);
    const f = r['Fecha factura'] instanceof Date ? r['Fecha factura'] : (r['Recibida el'] instanceof Date ? r['Recibida el'] : null);
    const x = out[p.id] || (out[p.id] = { n: 0, ultima: null, hist: [] });
    x.n++;
    const item = { id: String(r['ID']), fecha: f ? ymd_(f) : '', ts: f ? f.getTime() : 0, total: num_(r['Total']), estado: String(r['Estado']), errores: String(r['Errores'] || ''), folio: String(r['Folio'] || ''), aviso: String(r['Aviso al proveedor'] || '') ? true : false };
    x.hist.push(item);
    if (!x.ultima || item.ts > x.ultima.ts) x.ultima = item;
  });
  try { cruzarPagosProv_(lista, out); } catch (e) { Logger.log('No se pudieron cruzar los pagos: ' + e); }
  Object.keys(out).forEach(k => { out[k].hist.sort((a, b) => b.ts - a.ts); out[k].hist = out[k].hist.slice(0, 12); });
  try {
    const cP = COL_FACT_PROV.indexOf('Proveedor') + 1;
    nombreFix.forEach(x => shF.getRange(x[0], cP).setValue(x[1]));
    const ids = Object.keys(rfcNuevo);
    if (ids.length) {
      const shP = hojaProveedores_(), v = shP.getDataRange().getValues(), cR = COL_PROV.indexOf('RFC') + 1;
      for (let i = 1; i < v.length; i++) if (rfcNuevo[String(v[i][0])]) {
        shP.getRange(i + 1, cR).setValue(rfcNuevo[String(v[i][0])]);
        lista.filter(p => p.id === String(v[i][0])).forEach(p => { p.rfc = rfcNuevo[p.id]; });
      }
    }
  } catch (e) { Logger.log('No se pudo actualizar RFC/nombre: ' + e); }
  return out;
}

/** Cruza las facturas de cada proveedor con «Pagos proveedores»: mismo importe (±$1) y fecha a ±45 días.
 *  Marca en cada factura el pago con el que cuadra (item.pago) y deja el resumen del mes (facturado / pagado). */
function cruzarPagosProv_(lista, out) {
  const tz = Session.getScriptTimeZone(), mes = Utilities.formatDate(new Date(), tz, 'yyyy-MM'), DIA = 86400000;
  const pagos = {};
  leerTabla_(hojaPagoProv_()).forEach(r => {
    if (!r['ID'] || !(num_(r['Importe']) > 0)) return;
    const p = provDeFactura_(lista, '', r['Correo proveedor'], r['Proveedor'], r['Proveedor']);
    if (!p) return;
    const f = r['Fecha pago'] instanceof Date ? r['Fecha pago'] : (r['Fecha solicitud'] instanceof Date ? r['Fecha solicitud'] : null);
    (pagos[p.id] = pagos[p.id] || []).push({ id: String(r['ID']), importe: num_(r['Importe']), ts: f ? f.getTime() : 0, fecha: f ? ymd_(f) : '',
      pagado: String(r['Estado']) === 'Pagado', usado: false });
  });
  lista.forEach(p => {
    const x = out[p.id] || (pagos[p.id] ? (out[p.id] = { n: 0, ultima: null, hist: [] }) : null);
    if (!x) return;
    const ps = pagos[p.id] || [];
    x.hist.filter(h => h.estado !== 'Descartada').sort((a, b) => a.ts - b.ts).forEach(h => {
      let mejor = null;
      ps.forEach(q => {
        if (q.usado || Math.abs(q.importe - h.total) > 1 || (h.ts && q.ts && Math.abs(q.ts - h.ts) > 45 * DIA)) return;
        if (!mejor || Math.abs(q.ts - h.ts) < Math.abs(mejor.ts - h.ts)) mejor = q;
      });
      if (mejor) { mejor.usado = true; h.pago = { id: mejor.id, fecha: mejor.fecha, pagado: mejor.pagado }; }
      else h.pago = null;
    });
    // Una factura que junta varios pagos (p. ej. el gas o el marisco de la semana): suma de pagos libres a ±45 días.
    x.hist.filter(h => h.estado !== 'Descartada' && !h.pago && h.total > 0).forEach(h => {
      const libres = ps.filter(q => !q.usado && (!h.ts || !q.ts || (q.ts <= h.ts + 10 * DIA && q.ts >= h.ts - 45 * DIA))).slice(0, 12);
      const combo = sumaExacta_(libres.map(q => q.importe), h.total, 1);
      if (!combo) return;
      combo.forEach(i => { libres[i].usado = true; });
      const usados = combo.map(i => libres[i]);
      h.pago = { id: usados.map(q => q.id).join(' + '), fecha: usados.map(q => q.fecha).sort().pop(), pagado: usados.every(q => q.pagado), varios: usados.length };
    });
    // Un pago que cubre varias facturas: suma de facturas sin pago.
    ps.filter(q => !q.usado).forEach(q => {
      const sin = x.hist.filter(h => h.estado !== 'Descartada' && !h.pago && h.total > 0 && (!h.ts || !q.ts || Math.abs(q.ts - h.ts) <= 45 * DIA)).slice(0, 12);
      const combo = sumaExacta_(sin.map(h => h.total), q.importe, 1);
      if (!combo || combo.length < 2) return;
      q.usado = true;
      combo.forEach(i => { sin[i].pago = { id: q.id, fecha: q.fecha, pagado: q.pagado, compartido: combo.length }; });
    });
    const m = { facturado: 0, pagado: 0, nFact: 0, nPagos: 0, pagosSinFactura: 0 };
    x.hist.forEach(h => { if (h.estado !== 'Descartada' && h.fecha.slice(0, 7) === mes) { m.facturado += h.total; m.nFact++; } });
    ps.forEach(q => {
      if (q.pagado && q.fecha.slice(0, 7) === mes) { m.pagado += q.importe; m.nPagos++; if (!q.usado) m.pagosSinFactura++; }
    });
    m.facturado = Math.round(m.facturado * 100) / 100; m.pagado = Math.round(m.pagado * 100) / 100;
    x.mes = m;
  });
}

/** Facturas con errores sin resolver (para el aviso de Administración). */
function facturasProvConErrores(k) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const lista = leerTabla_(hojaFactProv_()).filter(r => r['ID'] && r['Estado'] === 'Con errores').map(r => ({
    id: String(r['ID']), proveedor: String(r['Proveedor']), folio: String(r['Folio'] || ''), total: num_(r['Total']),
    fecha: r['Recibida el'] instanceof Date ? ymd_(r['Recibida el']) : '', errores: String(r['Errores'] || '').split(' | '), avisado: String(r['Aviso al proveedor'] || '') }));
  return { ok: true, lista: lista.sort((a, b) => (a.fecha < b.fecha ? 1 : -1)) };
}

/** Escribe al proveedor pidiendo que corrija sus datos fiscales (solo la administradora). */
function facturaProvAvisarProveedor(k, id) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora puede escribir al proveedor.' };
  const sh = hojaFactProv_(), v = leerTabla_(sh);
  for (let i = 0; i < v.length; i++) if (String(v[i]['ID']) === String(id)) {
    const res = reclamarFactura_(sh, i + 2, v[i], proveedoresBase_());
    if (res.ok) actividad_('Administración', 'Aviso a proveedor', v[i]['ID'] + ' · ' + v[i]['Proveedor']);
    return res;
  }
  return { ok: false, error: 'No encuentro esa factura.' };
}

/** Manda la reclamación de una factura con errores al proveedor y apunta la fecha en «Aviso al proveedor». */
function reclamarFactura_(sh, fila, r, lista) {
  const c = cfg_();
  {
    const prov = provDeFactura_(lista, r['RFC emisor'], r['Correo remitente'], r['Nombre emisor'], r['Proveedor']);
    const remit = soloCorreo_(r['Correo remitente']);
    let para = (prov && soloCorreo_(prov.correo)) || (esNoResponder_(remit) || correosPropios_().indexOf(remit) >= 0 ? '' : remit);
    if (!emailValido_(para)) return { ok: false, error: 'No tengo un correo válido de este proveedor. Añádelo en Proveedores.' };
    const errs = String(r['Errores'] || '').split(' | ').filter(String);
    const html = '<div style="font-family:Arial,sans-serif;font-size:15px"><p>Buen día. Revisamos la factura ' + esc_(r['Folio'] || r['UUID']) + ' y necesita corregirse:</p><ul>' +
      errs.map(e => '<li>' + esc_(e) + '</li>').join('') + '</ul><p><b>Nuestros datos fiscales:</b><br>Nombre: ' + esc_(c.NOMBRE_FISCAL) + '<br>RFC: ' + esc_(c.RFC_NEGOCIO) +
      '<br>Código postal: ' + esc_(c.CP_FISCAL) + '<br>Régimen fiscal: 626 – Régimen Simplificado de Confianza<br>Uso de CFDI: G03 – Gastos en general</p>' +
      '<p>Por favor cancele la anterior y envíe la nueva (PDF + XML) a este correo. Gracias.<br>' + esc_(c.NOMBRE_NEGOCIO) + '</p></div>';
    GmailApp.sendEmail(para, 'Corrección de factura — ' + c.NOMBRE_NEGOCIO, 'Su factura necesita corregirse.', { htmlBody: html, name: String(c.NOMBRE_NEGOCIO) });
    sh.getRange(fila, COL_FACT_PROV.indexOf('Aviso al proveedor') + 1).setValue(new Date()).setNumberFormat('dd/mm/yyyy hh:mm');
    return { ok: true, para: para };
  }
}

/** Regla de Brenda (14/12/2026): si la factura de un proveedor no está correcta, la reclamación sale sola y se avisa en la app.
 *  Solo facturas que llegan desde que existe esta regla (las anteriores se reclaman con el botón), una vez por factura,
 *  y nunca si el error es nuestro (falta configurar RFC_NEGOCIO). Lo que no se pudo enviar queda en el aviso de la app. */
function reclamarFacturasConErrores_(sh) {
  const pr = PropertiesService.getScriptProperties();
  let desde = Number(pr.getProperty('RECLAMO_AUTO_DESDE') || 0);
  if (!desde) { desde = Date.now(); pr.setProperty('RECLAMO_AUTO_DESDE', String(desde)); }
  const v = leerTabla_(sh), lista = proveedoresBase_();
  v.forEach((r, i) => {
    if (!r['ID'] || String(r['Estado']) !== 'Con errores' || String(r['Aviso al proveedor'] || '')) return;
    if (!(r['Recibida el'] instanceof Date) || r['Recibida el'].getTime() < desde) return;
    if (/RFC_NEGOCIO/.test(String(r['Errores'] || ''))) return;
    try {
      const res = reclamarFactura_(sh, i + 2, r, lista);
      if (res.ok) actividad_('Sistema', 'Reclamación enviada al proveedor', r['ID'] + ' · ' + r['Proveedor'] + ' · ' + res.para);   // si no, sigue en el aviso de la app
    } catch (e) { Logger.log('Reclamación ' + r['ID'] + ': ' + e); }
  });
}

/** La administradora marca una factura con errores como resuelta (p. ej. ya llegó la corregida). */
function facturaProvDescartar(k, id) {
  if (!esDuena_(k)) return { ok: false, error: 'Solo la administradora.' };
  const sh = hojaFactProv_(), v = leerTabla_(sh);
  for (let i = 0; i < v.length; i++) if (String(v[i]['ID']) === String(id)) {
    sh.getRange(i + 2, COL_FACT_PROV.indexOf('Estado') + 1).setValue('Descartada');
    return { ok: true };
  }
  return { ok: false, error: 'No encuentro esa factura.' };
}

/* ---------------------------- Informe: quién mandó factura y quién no ---------------------------- */

/** Informe de un mes (yyyy-MM; por defecto el actual): por proveedor, facturas recibidas y pagos hechos.
 *  estado: 'falta' (le pagamos y no ha mandado factura), 'ok' (mandó factura), 'errores' (solo facturas con errores), 'nada'. */
function informeFacturasProv(k, mes) {
  if (!esCajaODuena_(k)) return { ok: false, error: 'Este enlace no es válido.' };
  const tz = Session.getScriptTimeZone();
  mes = /^\d{4}-\d{2}$/.test(String(mes || '')) ? String(mes) : Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  try { unirProveedoresConocidos_(); } catch (e) { Logger.log(e); }
  const lista = proveedoresBase_(), filas = {}, llegada = { elpermachan: 0, calzadaleticia95: 0 };
  let ultCalzada = null;
  leerTabla_(hojaFactProv_()).forEach(r => { if (r['Llegó a'] === 'calzadaleticia95' && r['Recibida el'] instanceof Date && (!ultCalzada || r['Recibida el'] > ultCalzada)) ultCalzada = r['Recibida el']; });
  const fila = p => filas[p.id] || (filas[p.id] = { id: p.id, nombre: p.nombre, tipo: p.tipo, correo: p.correo, whatsapp: p.whatsapp,
    nFact: 0, facturado: 0, nErr: 0, folios: [], nPagos: 0, pagado: 0, nPend: 0, pendiente: 0 });
  lista.forEach(fila);
  leerTabla_(hojaFactProv_()).forEach(r => {
    const est = String(r['Estado'] || '');
    if (!r['ID'] || est === 'No es de proveedor' || est === 'Descartada') return;
    const f = r['Fecha factura'] instanceof Date ? r['Fecha factura'] : (r['Recibida el'] instanceof Date ? r['Recibida el'] : null);
    if (!f || ymd_(f).slice(0, 7) !== mes) return;
    const p = provDeFactura_(lista, r['RFC emisor'], r['Correo remitente'], r['Nombre emisor'], r['Proveedor']);
    if (!p) return;
    const x = fila(p);
    const via = String(r['Llegó a'] || '');
    if (via === 'calzadaleticia95' || via === 'elpermachan') llegada[via]++;
    if (est === 'Con errores') x.nErr++;
    else { x.nFact++; x.facturado += num_(r['Total']); }
    x.folios.push((r['Folio'] ? String(r['Folio']) + ' · ' : '') + ymd_(f).slice(8) + '/' + mes.slice(5) + ' · $' + num_(r['Total']).toFixed(2) + (est === 'Con errores' ? ' (con errores)' : ''));
  });
  const sinProv = {};
  leerTabla_(hojaPagoProv_()).forEach(r => {
    if (!r['ID'] || !(num_(r['Importe']) > 0)) return;
    const pagado = String(r['Estado']) === 'Pagado';
    const f = pagado && r['Fecha pago'] instanceof Date ? r['Fecha pago'] : (r['Fecha solicitud'] instanceof Date ? r['Fecha solicitud'] : null);
    if (!f || ymd_(f).slice(0, 7) !== mes) return;
    const p = provDeFactura_(lista, '', r['Correo proveedor'], r['Proveedor'], r['Proveedor']);
    if (!p) { const n = String(r['Proveedor'] || '—'); sinProv[n] = (sinProv[n] || 0) + num_(r['Importe']); return; }
    const x = fila(p);
    if (pagado) { x.nPagos++; x.pagado += num_(r['Importe']); } else { x.nPend++; x.pendiente += num_(r['Importe']); }
  });
  const r2 = n => Math.round(n * 100) / 100;
  const orden = { falta: 0, errores: 1, ok: 2, nada: 3 };
  const out = Object.keys(filas).map(id => {
    const x = filas[id];
    x.facturado = r2(x.facturado); x.pagado = r2(x.pagado); x.pendiente = r2(x.pendiente);
    x.estado = x.nFact ? 'ok' : x.nErr ? 'errores' : (x.nPagos || x.nPend) ? 'falta' : 'nada';
    return x;
  }).sort((a, b) => orden[a.estado] - orden[b.estado] || a.nombre.localeCompare(b.nombre, 'es'));
  const cuenta = e => out.filter(x => x.estado === e).length;
  return { ok: true, mes: mes, lista: out, resumen: { ok: cuenta('ok'), falta: cuenta('falta'), errores: cuenta('errores'), nada: cuenta('nada') },
    llegada: llegada, ultimaCalzada: ultCalzada ? fmtFecha_(ultCalzada, true) : '',
    sinProveedor: Object.keys(sinProv).map(n => ({ nombre: n, importe: r2(sinProv[n]) })) };
}

/** Índices de valores (2 o más, máx. 12) que suman «objetivo» ±tol; null si no hay. Primero las combinaciones más cortas. */
function sumaExacta_(vals, objetivo, tol) {
  const n = Math.min(vals.length, 12);
  let mejor = null;
  for (let m = 1; m < (1 << n); m++) {
    let s = 0, k = 0;
    for (let i = 0; i < n; i++) if (m & (1 << i)) { s += vals[i]; k++; }
    if (k < 2 || Math.abs(s - objetivo) > tol) continue;
    if (!mejor || k < mejor.k) mejor = { m: m, k: k };
  }
  if (!mejor) return null;
  const out = []; for (let i = 0; i < n; i++) if (mejor.m & (1 << i)) out.push(i);
  return out;
}
