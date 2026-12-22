# EL PERMACHAN — instrucciones para Claude

Sistema del Restaurante El Permachan (México): facturas de clientes, caja, proveedores, reservas y web.
Responde siempre en **español**, con frases sencillas: quien lo usa no es programadora y a menudo escribe desde el móvil.
Prefiere hacer las cosas a solo explicarlas.

## Estructura

- `codigo/` — el proyecto de **Google Apps Script** (cuenta elpermachan@gmail.com) completo: `.gs` y `.html` + `appsscript.json`.
  Es la fuente de verdad: los cambios se hacen aquí, **nunca** en el editor de Apps Script (la siguiente subida los pisaría).
- `index.html`, `admin.html`, `sw*.js`, `manifest*.webmanifest`, iconos — la PWA publicada con GitHub Pages (rama `main`, raíz).
  Abre la app web de Apps Script dentro de la PWA. Tres apps: clientes, caja (`?app=caja`) y administración (`?app=admin`).
  `administracion.html` y `caja.html` se generan desde `index.html`: tras cambiarlo, ejecuta `node herramientas/paginas.mjs`. No los edites a mano.
- `web/` — página pública del restaurante (menú, horario, reservas).
- `herramientas/subir.mjs` — sube `codigo/` a Apps Script y actualiza la implementación (misma URL).
- `Cliente.gs`, `Informe.gs`, `Panel.gs`, `MisFacturas.html`, `PanelAdmin.html` en la raíz son copias antiguas: no se usan.

## Publicar

- Al llegar a `main` un cambio en `codigo/`, GitHub Actions (`.github/workflows/apps-script.yml`) ejecuta `herramientas/subir.mjs`:
  sube, crea versión y actualiza la app web. Tarda 1–2 minutos. Usa el secreto `CLASPRC_JSON`.
- A mano: `node herramientas/subir.mjs --probar` (solo enseña qué cambiaría) y `node herramientas/subir.mjs` (necesita `clasp login` con elpermachan@gmail.com).
- Apps Script permite unas 200 versiones; el script no crea versión si no hay cambios.

## Cuidado

- El repositorio es **público**. Nunca subas claves, tokens ni datos de clientes.
  Las claves de acceso están en las Propiedades del script, no en el código.
- `Catalogo` y `Prueba` existen solo en Apps Script a propósito (Catalogo tiene RFC y nombres de clientes): `subir.mjs` los conserva. No los añadas a `codigo/`.
- Si añades una función nueva que se llama desde el HTML con `google.script.run`, no puede acabar en `_` (Apps Script oculta esas).
- La contadora (Jovita) solo debe recibir los correos que necesita: nada de correos de prueba hacia ella.
- Hora del restaurante: America/Mexico_City.
