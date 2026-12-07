/****************************************************************
 * NOVEDADES (dic 2026) — RESTAURANTE EL PERMACHAN
 *  · Proveedores.gs      → pestaña Proveedores (Administración y Caja)      #11
 *  · Transferencias.gs   → registro de pagos por transferencia              #12
 *  · Bandejas.gs         → bandejas de trabajo en Clientes (Administración)  #13
 *  · Respuestas.gs       → «¿Qué le respondo?» mejorado (+ IA opcional)      #14
 *  · ProveedoresUI.html, TransferenciasUI.html, RespuestasUI.html: pantallas
 *    compartidas por Caja.html y PanelAdmin.html (se incluyen con incluir_()).
 *
 * INSTALACIÓN: pega los archivos nuevos, sustituye Caja.html, PanelAdmin.html y
 * Extras.gs, ejecuta instalarNovedades() una vez y publica una versión nueva de
 * la implementación (Implementar → Gestionar implementaciones → lápiz → Nueva versión).
 ****************************************************************/

const TZ_MX_ = 'America/Mexico_City';

/** Fecha de hoy en México (el restaurante), aunque el script esté en otra zona horaria. */
function hoyMx_() { return Utilities.formatDate(new Date(), TZ_MX_, 'yyyy-MM-dd'); }

/** Para incluir un HTML dentro de otro: <?!= incluir_('RespuestasUI') ?> */
function incluir_(nombre) { return HtmlService.createHtmlOutputFromFile(nombre).getContent(); }

/** Ejecutar UNA vez: crea las hojas nuevas (Proveedores con sus datos iniciales, Transferencias,
 *  Info restaurante, Respuestas) y amplía los estados de la hoja Cambios. */
function instalarNovedades() {
  const log = [];
  hojaProveedores_(); log.push('Hoja Proveedores lista (' + (hojaProveedores_().getLastRow() - 1) + ' proveedores).');
  hojaTransf_(); log.push('Hoja Transferencias lista.');
  hojaInfo_(); log.push('Hoja «Info restaurante» lista: rellena horario, dirección, reservaciones… (o desde Administración → Respuestas → Ficha).');
  hojaRespuestas_(); log.push('Hoja Respuestas lista (aquí se guardan las respuestas que sirvieron o se cambiaron).');
  try {
    const cam = hoja_(HOJAS.CAMBIOS);
    cam.getRange(2, COL_CAMBIOS.indexOf('Estado') + 1, cam.getMaxRows() - 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Pendiente de revisar', 'Revisado', 'Descartado'], true).build());
    log.push('Hoja Cambios: estado «Descartado» añadido.');
  } catch (e) { log.push('Cambios: ' + e); }
  colCliente_('Correos ignorados');
  log.push(PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY')
    ? 'IA de respuestas: activada.'
    : 'IA de respuestas: desactivada (opcional: Configuración del proyecto → Propiedades del script → ANTHROPIC_API_KEY).');
  const txt = 'Novedades instaladas.\n- ' + log.join('\n- ');
  Logger.log(txt);
  return txt;
}
