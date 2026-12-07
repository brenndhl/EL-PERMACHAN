/****************************************************************
 * SINCRONIZACIÓN CON GITHUB — este proyecto se actualiza solo desde la carpeta codigo/ del repositorio
 * brenndhl/EL-PERMACHAN (rama main), sin clasp ni claves.
 *
 * Cada 10 minutos (activador) comprueba si hay cambios en GitHub; si los hay:
 *   1. guarda un respaldo del proyecto actual en tu Drive («respaldo-appsscript-…json»),
 *   2. sube los archivos .gs y .html de codigo/ (añade o reemplaza; NUNCA borra otros archivos
 *      del proyecto ni toca appsscript.json),
 *   3. crea una versión y actualiza la implementación de la app web (la URL no cambia).
 *
 * INSTALAR (una sola vez):
 *   a) Activa «Google Apps Script API» en https://script.google.com/home/usersettings
 *   b) Configuración del proyecto → marca «Mostrar el archivo appsscript.json» y añade a "oauthScopes"
 *      los permisos: script.projects, script.deployments y script.external_request (ver README).
 *   c) Pega este archivo en el proyecto y ejecuta  instalarSincronizacion()  (te pide autorizar).
 * Para forzar una actualización ahora: ejecuta  sincronizarConGitHub().
 * Este archivo NO se sobrescribe a sí mismo: si cambia en GitHub, pégalo a mano.
 ****************************************************************/

const SYNC_REPO_ = 'brenndhl/EL-PERMACHAN';
const SYNC_RAMA_ = 'main';
const SYNC_CARPETA_ = 'codigo';
// Codigo_cambios solo son instrucciones para pegar a mano en Código.gs (doGet y correosDe_): no es un archivo del proyecto.
const SYNC_NO_TOCAR_ = ['Sincronizar', 'appsscript', 'Codigo_cambios'];

function apiScript_(metodo, ruta, cuerpo) {
  const r = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + ruta, {
    method: metodo, contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, payload: cuerpo ? JSON.stringify(cuerpo) : undefined });
  const t = r.getContentText(), c = r.getResponseCode();
  if (c < 200 || c >= 300) throw new Error('Apps Script API ' + c + ': ' + t.slice(0, 300));
  return t ? JSON.parse(t) : {};
}

function ghJson_(url) {
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'permachan-sync', Accept: 'application/vnd.github+json' } });
  if (r.getResponseCode() !== 200) throw new Error('GitHub ' + r.getResponseCode() + ' en ' + url);
  return JSON.parse(r.getContentText());
}

function sincronizarConGitHub() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return 'ocupado';
  try {
    const props = PropertiesService.getScriptProperties();
    const commit = ghJson_('https://api.github.com/repos/' + SYNC_REPO_ + '/commits/' + SYNC_RAMA_).sha;
    // Se compara solo lo que hay en codigo/: el último commit que tocó esa carpeta
    const ult = ghJson_('https://api.github.com/repos/' + SYNC_REPO_ + '/commits?sha=' + SYNC_RAMA_ + '&path=' + SYNC_CARPETA_ + '&per_page=1')[0].sha;
    if (props.getProperty('SYNC_ULTIMO') === ult) return 'sin cambios';
    const lista = ghJson_('https://api.github.com/repos/' + SYNC_REPO_ + '/contents/' + SYNC_CARPETA_ + '?ref=' + commit);
    const nuevos = [];
    lista.forEach(f => {
      const m = /^(.+)\.(gs|html)$/.exec(f.name);
      if (f.type !== 'file' || !m || SYNC_NO_TOCAR_.indexOf(m[1]) >= 0) return;
      const src = UrlFetchApp.fetch(f.download_url, { muteHttpExceptions: true });
      if (src.getResponseCode() !== 200) throw new Error('No pude bajar ' + f.name);
      nuevos.push({ name: m[1], type: m[2] === 'gs' ? 'SERVER_JS' : 'HTML', source: src.getContentText('UTF-8') });
    });
    if (!nuevos.length) throw new Error('GitHub no devolvió archivos: no se cambia nada.');

    const id = ScriptApp.getScriptId();
    const actual = apiScript_('get', id + '/content');
    respaldo_(actual);
    const por = {}; actual.files.forEach(f => { por[f.name] = f; });
    nuevos.forEach(f => { por[f.name] = { name: f.name, type: f.type, source: f.source }; });
    apiScript_('put', id + '/content', { files: Object.keys(por).map(k => por[k]) });

    const v = apiScript_('post', id + '/versions', { description: 'GitHub ' + ult.slice(0, 7) });
    const dep = implementacionWeb_(id);
    apiScript_('put', id + '/deployments/' + dep, { deploymentConfig: { scriptId: id, versionNumber: v.versionNumber, manifestFileName: 'appsscript', description: 'GitHub ' + ult.slice(0, 7) } });
    props.setProperty('SYNC_ULTIMO', ult);
    Logger.log('Actualizado a ' + ult.slice(0, 7) + ' (versión ' + v.versionNumber + ', ' + nuevos.length + ' archivos).');
    return 'actualizado ' + ult.slice(0, 7);
  } catch (e) {
    Logger.log('Sincronización fallida: ' + e);
    avisarFalloSync_(e);
    throw e;
  } finally { lock.releaseLock(); }
}

/** ID de la implementación de la app web: el guardado en SYNC_DEPLOYMENT_ID o la más reciente con acceso web. */
function implementacionWeb_(id) {
  const fijo = PropertiesService.getScriptProperties().getProperty('SYNC_DEPLOYMENT_ID');
  if (fijo) return fijo;
  const ds = (apiScript_('get', id + '/deployments').deployments || []).filter(d => d.versionNumber !== undefined || (d.deploymentConfig && d.deploymentConfig.versionNumber))
    .filter(d => (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  if (!ds.length) throw new Error('No encuentro la implementación de la app web. Guarda su ID en la propiedad SYNC_DEPLOYMENT_ID.');
  ds.sort((a, b) => String(b.updateTime).localeCompare(String(a.updateTime)));
  return ds[0].deploymentId;
}

function respaldo_(contenido) {
  const nombre = 'respaldo-appsscript-' + Utilities.formatDate(new Date(), 'America/Mexico_City', 'yyyy-MM-dd_HHmm') + '.json';
  DriveApp.createFile(nombre, JSON.stringify(contenido), 'application/json');
  const it = DriveApp.searchFiles("title contains 'respaldo-appsscript-' and trashed = false"), todos = [];
  while (it.hasNext()) todos.push(it.next());
  todos.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(10).forEach(f => f.setTrashed(true));   // se guardan los 10 últimos
}

function avisarFalloSync_(e) {
  try {
    const p = PropertiesService.getScriptProperties(), clave = 'SYNC_AVISO_' + Utilities.formatDate(new Date(), 'America/Mexico_City', 'yyyyMMdd');
    if (p.getProperty(clave)) return;                                // un aviso al día como máximo
    p.setProperty(clave, '1');
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'La sincronización con GitHub falló', 'No se pudo actualizar la app desde GitHub:\n\n' + e + '\n\nLa app sigue funcionando con la versión anterior.');
  } catch (err) { Logger.log(err); }
}

/** Ejecutar UNA vez: activador cada 10 minutos. */
function instalarSincronizacion() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'sincronizarConGitHub') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sincronizarConGitHub').timeBased().everyMinutes(10).create();
  return sincronizarConGitHub();
}
