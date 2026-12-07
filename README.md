# EL PERMACHAN

Apps instalables (PWA) del sistema de facturas del Restaurante El Permachan.

Una sola web (`index.html`) que funciona como **tres apps** según quién la abre:

- **Clientes** (sin clave): Pedir factura, Mis facturas y Ayuda. Se instala desde `./`.
- **Caja** (clave de caja, enlace `#k=…&r=caja`): solo el área de caja. Se instala como "EP Caja" (`manifest-caja.webmanifest`, `./?app=caja`).
- **Administración** (clave de administración, enlace `#k=…`): solo el panel completo. Se instala como "EP Admin" (`manifest-admin.webmanifest`, `./?app=admin`; `admin.html` redirige ahí).

Las claves **no** están en este repositorio: la app las recibe una vez por el enlace privado (o las pide) y las guarda solo en ese móvil. Para volver a la app de clientes en un móvil: abrir `./#salir`.

Publicado con GitHub Pages (rama `main`, carpeta raíz).

## Si la app no carga («No se puede abrir el archivo»)

Las pantallas vienen de Google Apps Script dentro de la app. En móviles con **varias cuentas de Google** abiertas en el navegador, Google a veces bloquea la página dentro de la app. A los 5 s aparece abajo a la derecha **«¿No carga? Toca aquí»**: abre la misma pantalla en una pestaña nueva, fuera de la app, y funciona igual (también Administración y Caja).

Recomendación: abrir e instalar la app desde un navegador sin varias cuentas de Google (Samsung Internet o una ventana de incógnito).

## Código de Apps Script (`codigo/`)

Novedades de diciembre 2026 (issues #10–#14):

| Archivo | Qué es |
|---|---|
| `Novedades.gs` | `instalarNovedades()`, `incluir_()` y la fecha de hoy en México |
| `Proveedores.gs` + `ProveedoresUI.html` | Pestaña 🚚 Proveedores en Administración y Caja (#11) |
| `Transferencias.gs` + `TransferenciasUI.html` | Pestaña 📲 Transferencias en Administración y Caja (#12) |
| `Bandejas.gs` | Bandejas de trabajo en Administración → Clientes (#13) |
| `Respuestas.gs` + `RespuestasUI.html` | «¿Qué le respondo?» con estado real, ficha del restaurante e IA opcional (#14) |

Instalación:

1. En Apps Script, crea los archivos nuevos con esos nombres (los `.html` como **HTML**, sin la extensión) y pega su contenido.
2. Sustituye `Caja.html`, `PanelAdmin.html`, `Extras.gs` y `Ayuda.html` por los de esta carpeta.
3. Ejecuta **`instalarNovedades()`** una vez: crea las hojas *Proveedores* (con los datos iniciales), *Transferencias*, *Info restaurante* y *Respuestas*.
4. Implementar → Gestionar implementaciones → lápiz → **Nueva versión** → Implementar.
5. (Opcional) IA en las respuestas: Configuración del proyecto → Propiedades del script → `ANTHROPIC_API_KEY` = tu clave de la API de Claude. Modelo en Config → `CLAUDE_MODELO` (por defecto `claude-haiku-5-5`). Sin clave todo funciona con las respuestas fijas.
6. Rellena la ficha del restaurante (horario, dirección, reservaciones, menú…) en Administración → 💬 Respuestas → 📇 Ficha, o en la hoja *Info restaurante*.

## Subir `codigo/` a Apps Script automáticamente

`.github/workflows/apps-script.yml` sube la carpeta `codigo/` a Google Apps Script y actualiza la implementación cada vez que se publica un cambio en `main` (la URL de la app no cambia). Configuración, una sola vez:

1. En <https://script.google.com/home/usersettings> activa **Google Apps Script API**.
2. En un ordenador con Node: `npm i -g @google/clasp@2` y `clasp login`. Abre `~/.clasprc.json` y copia todo su contenido.
3. En Apps Script → Configuración del proyecto copia el **ID de la secuencia de comandos**. En Implementar → Administrar implementaciones copia el **ID de la implementación** de la app web.
4. En GitHub → Settings → Secrets and variables → Actions crea los secretos `CLASPRC_JSON` (el contenido del paso 2), `SCRIPT_ID` y `DEPLOYMENT_ID`.
5. En GitHub → Actions → **Apps Script** → Run workflow → acción **traer**. Copia a `codigo/` los archivos del proyecto de Apps Script que aún no están aquí (sin pisar los que ya hay) y marca la carpeta como sincronizada. Hasta entonces las subidas están bloqueadas para no borrar nada.

A partir de ahí, un cambio en `codigo/` publicado en `main` queda en Apps Script en un par de minutos. Si Google caduca el acceso, repite los pasos 2 y 4 (`CLASPRC_JSON`).
