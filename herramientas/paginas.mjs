// Genera administracion.html y caja.html a partir de index.html, cada una con su manifiesto, icono y nombre ya puestos.
// Uso: node herramientas/paginas.mjs   (después de cambiar index.html)
import { readFileSync, writeFileSync } from 'node:fs';

const raiz = new URL('../', import.meta.url);
const base = readFileSync(new URL('index.html', raiz), 'utf8');
const APPS = [
  { app: 'admin', archivo: 'administracion.html', titulo: 'Administración', corto: 'EP Admin', color: '#b26a00' },
  { app: 'caja', archivo: 'caja.html', titulo: 'Caja', corto: 'EP Caja', color: '#2e6b3a' }
];

for (const a of APPS) {
  const cambios = [
    ['<html lang="es">', `<!-- Generado desde index.html con herramientas/paginas.mjs: no editar a mano. -->\n<html lang="es" data-app="${a.app}">`],
    ['<title>El Permachan — Facturas</title>', `<title>${a.titulo} — El Permachan</title>\n<meta name="robots" content="noindex">`],
    [/<meta name="description"[^>]*>\n/, ''],
    ['<meta name="theme-color" content="#141110">', `<meta name="theme-color" content="${a.color}">`],
    ['name="apple-mobile-web-app-title" content="El Permachan"', `name="apple-mobile-web-app-title" content="${a.corto}"`],
    ['href="manifest.webmanifest"', `href="manifest-${a.app}.webmanifest"`],
    ['href="icono-192.png"', `href="${a.app}-192.png"`],
    ['href="icono-180.png"', `href="${a.app}-180.png"`]
  ];
  let html = base;
  for (const [de, por] of cambios) {
    const nuevo = html.replace(de, por);
    if (nuevo === html) throw new Error(`No encuentro en index.html: ${de}`);
    html = nuevo;
  }
  writeFileSync(new URL(a.archivo, raiz), html);
  console.log('Generado', a.archivo);
}
