#!/usr/bin/env node
/*
 * Sube la carpeta codigo/ al proyecto de Google Apps Script y actualiza la app web (misma URL).
 *
 *   node herramientas/subir.mjs            → sube y publica una versión nueva
 *   node herramientas/subir.mjs --probar   → solo muestra qué cambiaría (no toca nada)
 *
 * Lo usa GitHub Actions en cada cambio de codigo/ en main, y también se puede ejecutar a mano
 * desde la terminal (hace falta Node y haber hecho «clasp login» con elpermachan@gmail.com).
 *
 * Seguridad: los archivos que están en Apps Script pero NO en codigo/ (p. ej. Catalogo, que tiene
 * datos de clientes y no debe estar en un repositorio público) se conservan: primero se bajan
 * y se vuelven a subir tal cual. Nunca se borra nada del proyecto.
 * Si no hay cambios, no se crea versión nueva (Apps Script permite unas 200).
 */
import { spawnSync } from 'node:child_process';
import { cpSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync, mkdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname, extname, basename } from 'node:path';
import { fileURLToPath } from 'node:url';

const SCRIPT_ID = '1dx2Il29T3F9nc47wTgV8pPfxXtG8EDQeoJrEOA8Of50bnvJFFTy1b_Ud';
const DEPLOYMENT_ID = 'AKfycbwhM2HebJoKMAueXn66luLed3XVVpFsgMWfH0P0aHFUUmvXursfEnXYI1NbM2L0etX3'; // la URL de la app
const CARPETA = join(dirname(fileURLToPath(import.meta.url)), '..', 'codigo');
const EXT = new Set(['.gs', '.js', '.html', '.json']);
const probar = process.argv.includes('--probar');

function clasp(args, cwd) {
  const r = spawnSync('clasp', args, { cwd, encoding: 'utf8', shell: process.platform === 'win32' });
  const out = (r.stdout || '') + (r.stderr || '');
  if (r.status !== 0) { console.error(out); throw new Error('Falló: clasp ' + args.join(' ')); }
  return out;
}
// Nombre en Apps Script: «Code.gs» y «Code.js» son el mismo archivo «Code».
const nombre = f => basename(f, extname(f));
function leer(dir) {
  const m = new Map();
  for (const f of readdirSync(dir)) if (EXT.has(extname(f)) && f !== '.clasp.json')
    m.set(nombre(f), { archivo: f, texto: readFileSync(join(dir, f), 'utf8').replace(/\r\n/g, '\n').trimEnd() });
  return m;
}

const tmp = mkdtempSync(join(tmpdir(), 'permachan-'));
try {
  // 1. Bajar lo que hay ahora en Apps Script
  const remoto = join(tmp, 'remoto');
  mkdirSync(remoto);
  writeFileSync(join(remoto, '.clasp.json'), JSON.stringify({ scriptId: SCRIPT_ID, rootDir: '.' }));
  clasp(['pull'], remoto);
  const enApps = leer(remoto), enRepo = leer(CARPETA);

  // 2. Preparar la subida: codigo/ + lo que solo está en Apps Script
  const subir = join(tmp, 'subir');
  mkdirSync(subir);
  writeFileSync(join(subir, '.clasp.json'), JSON.stringify({ scriptId: SCRIPT_ID, rootDir: '.' }));
  const cambios = [], conservados = [];
  for (const [n, f] of enRepo) {
    cpSync(join(CARPETA, f.archivo), join(subir, f.archivo));
    const a = enApps.get(n);
    if (!a) cambios.push('+ ' + n + ' (nuevo)');
    else if (a.texto !== f.texto) cambios.push('~ ' + n);
  }
  for (const [n, f] of enApps) if (!enRepo.has(n)) { cpSync(join(remoto, f.archivo), join(subir, f.archivo)); conservados.push(n); }

  if (conservados.length) console.log('Se conservan (solo están en Apps Script): ' + conservados.join(', '));
  if (!cambios.length) { console.log('Sin cambios: Apps Script ya tiene lo mismo que codigo/.'); process.exit(0); }
  console.log('Cambios:\n  ' + cambios.join('\n  '));
  if (probar) { console.log('(--probar: no se ha subido nada)'); process.exit(0); }

  // 3. Subir, crear versión y actualizar la implementación (la URL no cambia)
  console.log(clasp(['push', '--force'], subir).trim());
  const desc = (process.env.DESCRIPCION || 'Subida desde la terminal').split('\n')[0].slice(0, 100);
  console.log(clasp(['deploy', '-i', DEPLOYMENT_ID, '-d', desc], subir).trim());
  console.log('Listo: la app ya usa la versión nueva.');
} finally {
  rmSync(tmp, { recursive: true, force: true });
}
