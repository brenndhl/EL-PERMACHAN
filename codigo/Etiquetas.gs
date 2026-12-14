/****************************************************************
 * ETIQUETAS DE GMAIL
 * Nombres claros para no confundir clientes con proveedores:
 *
 *   Fact_Clientes            facturas a clientes: las que manda la contadora (se importan a la app)
 *                            y los «¡Ya está tu factura!» / complementos que la app manda al cliente
 *   Fact_Proveedores         facturas que nos mandan los proveedores (revisadas por la app)
 *                            y los resúmenes / avisos de corrección que la app manda sobre ellas
 *   Transferencias_Clientes  avisos de Santander de depósitos recibidos (los lee la app)
 *                            y comprobantes de pago que mandan los clientes (piden su complemento)
 *   Pagos_Proveedores        SOLO avisos de Santander de transferencias que el restaurante hace
 *                            (llegan a calzadaleticia95 y se reenvían a la cuenta del Permachan)
 *   Solicitud_Factura        avisos de «Nueva solicitud de factura» (y la respuesta de la contadora con la factura)
 *   Complementos_Pago        complementos de pago (solo de solicitudes con pago por definir): el aviso «Hacer complemento
 *                            de pago» a la contadora y el «Complemento de pago» que la app manda al cliente
 *   Solicitud_Pago           avisos de «Nuevo pago a proveedor pedido por …» (lo pide la cajera)
 *
 * Las tres primeras las pone cada proceso al leer el correo (ETIQUETA_IMPORTADO_, ETQ_FACT_REV_ y ETQ_TRANSF_).
 * El resto las pone ordenarEtiquetasCorreo(), que corre cada hora con la revisión de facturas de proveedores.
 * La primera vez pasa también los correos de las etiquetas viejas a las nuevas y borra las viejas.
 ****************************************************************/

/** Avisos de Santander: directos, por filtro de reenvío o reenviados a mano (llevan el remitente en el texto). */
const DE_SANTANDER_ = '{from:santander "notificacion@operaciones.santander.com.mx"}';
const NO_SANTANDER_ = '-from:santander -"notificacion@operaciones.santander.com.mx"';
const DEPOSITO_ = 'subject:("recibido un depósito" OR recibiste OR "has recibido" OR abono)';

/** [etiqueta, búsqueda de Gmail]. */
const REGLAS_ETQ_ = [
  ['Fact_Clientes', 'from:me subject:"Ya está tu factura"'],
  ['Complementos_Pago', 'subject:("Hacer complemento de pago" OR "Complemento de pago")'],
  ['Fact_Proveedores', 'from:me subject:("Facturas de proveedores" OR "Corrección de factura")'],
  ['Pagos_Proveedores', DE_SANTANDER_ + ' (SPEI OR transferencia OR envío OR enviaste OR enviada) -' + DEPOSITO_],
  ['Transferencias_Clientes', 'subject:"comprobante de pago" -subject:"Restaurante El Permachan" ' + NO_SANTANDER_],
  ['Solicitud_Factura', 'subject:"Nueva solicitud de factura"'],
  ['Solicitud_Pago', 'subject:"Nuevo pago a proveedor pedido por"']
];

const ETQ_VIEJAS_ = { importadas: 'EP facturas importadas', revisada: 'Permachan/Factura revisada', transf: 'Permachan/Transferencia leída' };

function etiqueta_(n) { return GmailApp.getUserLabelByName(n) || GmailApp.createLabel(n); }

/** Pone las etiquetas a los correos que manda la app. Cada hora (desde revisarFacturasProveedores). */
function ordenarEtiquetasCorreo() {
  const pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('ETQ_MIGRADAS') !== 'SI') migrarEtiquetasCorreo();
  let n = 0;
  quitarCruces_();
  REGLAS_ETQ_.forEach(r => {
    const etq = etiqueta_(r[0]);
    for (let vuelta = 0; vuelta < 5; vuelta++) {   // como mucho 500 por etiqueta y hora
      const hilos = GmailApp.search(r[1] + ' -label:"' + r[0] + '"', 0, 100);
      if (!hilos.length) break;
      etq.addToThreads(hilos); n += hilos.length;
    }
  });
  return n;
}

/** Pasa los correos de las etiquetas viejas a las nuevas y borra las viejas. Se ejecuta sola una vez;
 *  se puede volver a ejecutar a mano sin problema. */
function migrarEtiquetasCorreo() {
  const res = { Fact_Clientes: 0, Fact_Proveedores: 0, Transferencias_Clientes: 0, Solicitud_Factura: 0, sinEtiqueta: 0 };

  // Facturas de proveedores que la app sí apuntó en su hoja (por el ID del mensaje).
  const msgProv = {};
  leerTabla_(hojaFactProv_()).forEach(r => { if (r['Mensaje ID'] && String(r['Estado']) !== 'No es de proveedor') msgProv[String(r['Mensaje ID'])] = true; });

  pasarEtiqueta_(ETQ_VIEJAS_.transf, () => 'Transferencias_Clientes', res);
  pasarEtiqueta_(ETQ_VIEJAS_.importadas, h => /nueva solicitud de factura/i.test(h.getFirstMessageSubject()) ? 'Solicitud_Factura' : 'Fact_Clientes', res);
  pasarEtiqueta_(ETQ_VIEJAS_.revisada, h => {
    if (h.getMessages().some(m => msgProv[m.getId()])) return 'Fact_Proveedores';
    anotarHiloSinFactProv_(h.getId());   // no es de proveedor: que la revisión horaria no lo vuelva a abrir
    return '';                           // lo que mandó la app lo etiqueta ordenarEtiquetasCorreo()
  }, res);

  PropertiesService.getScriptProperties().setProperty('ETQ_MIGRADAS', 'SI');
  const txt = Object.keys(res).map(k => k + ': ' + res[k]).join(' · ');
  try { actividad_('Sistema', 'Etiquetas de Gmail renombradas', txt); } catch (e) { Logger.log(e); }
  Logger.log(txt);
  return txt;
}

/** Quita la etiqueta vieja a todos sus hilos, les pone la nueva que diga elegir(hilo) y borra la vieja si queda vacía. */
function pasarEtiqueta_(vieja, elegir, res) {
  const lv = GmailApp.getUserLabelByName(vieja);
  if (!lv) return;
  for (let vuelta = 0; vuelta < 20; vuelta++) {
    const hilos = lv.getThreads(0, 100);
    if (!hilos.length) break;
    const grupos = {};
    hilos.forEach(h => {
      const n = elegir(h) || '';
      (grupos[n] = grupos[n] || []).push(h);
      if (n) res[n] = (res[n] || 0) + 1; else res.sinEtiqueta++;
    });
    Object.keys(grupos).forEach(n => { if (n) etiqueta_(n).addToThreads(grupos[n]); });
    lv.removeFromThreads(hilos);
  }
  if (!lv.getThreads(0, 1).length) lv.deleteLabel();
}

/* Hilos con XML que no traen factura de proveedor (facturas nuestras, XML que no es CFDI): se recuerdan
 * para no abrirlos cada hora, sin ponerles una etiqueta que confunda. */
function hilosSinFactProv_() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('HILOS_SIN_FACTPROV') || '[]');
}
function anotarHiloSinFactProv_(id) {
  const l = hilosSinFactProv_();
  if (l.indexOf(id) >= 0) return;
  l.push(id);
  PropertiesService.getScriptProperties().setProperty('HILOS_SIN_FACTPROV', JSON.stringify(l.slice(-300)));
}

/** Un correo no puede ser de cliente y de proveedor a la vez: las solicitudes no son facturas, y lo que manda la app
 *  a un cliente (o lo de la contadora) no es de proveedor. */
function quitarCruces_() {
  // [la que se queda, la que se quita]
  [['Solicitud_Factura', 'Fact_Clientes'], ['Fact_Clientes', 'Fact_Proveedores'], ['Solicitud_Factura', 'Fact_Proveedores'],
   ['Complementos_Pago', 'Fact_Clientes'], ['Complementos_Pago', 'Solicitud_Factura'], ['Complementos_Pago', 'Fact_Proveedores']].forEach(p => {
    const hilos = GmailApp.search('label:"' + p[0] + '" label:"' + p[1] + '"', 0, 100);
    if (hilos.length) etiqueta_(p[1]).removeFromThreads(hilos);
  });
  // Pagos_Proveedores es solo para avisos de Santander de pagos que hacemos: lo demás (p. ej. un cliente que
  // manda su comprobante de pago) se le quita.
  const malos = GmailApp.search('label:"Pagos_Proveedores" ' + NO_SANTANDER_, 0, 100)
    .concat(GmailApp.search('label:"Pagos_Proveedores" ' + DEPOSITO_, 0, 100));
  if (malos.length) etiqueta_('Pagos_Proveedores').removeFromThreads(malos);
}
