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

`codigo/Sincronizar.gs` hace que el propio Apps Script se actualice desde este repositorio (rama `main`, carpeta `codigo/`) cada 10 minutos, sin claves ni clasp. Si hay cambios: guarda un respaldo en tu Drive, sube los `.gs` y `.html` (añade o reemplaza; nunca borra otros archivos ni toca `appsscript.json`) y actualiza la implementación de la app web (la URL no cambia). Si falla, te manda un correo (como máximo uno al día) y la app sigue con la versión anterior.

Instalación, una sola vez:
1. Activa **Google Apps Script API** en <https://script.google.com/home/usersettings> (ya hecho).
2. En Apps Script → Configuración del proyecto, marca **Mostrar el archivo «appsscript.json»**. Ábrelo y añade en `oauthScopes` (si ya hay una lista, añade estas tres y deja las que hay): `https://www.googleapis.com/auth/script.projects`, `https://www.googleapis.com/auth/script.deployments` y `https://www.googleapis.com/auth/script.external_request`. Si el archivo no tiene `oauthScopes`, pégalo aquí en el chat y se completa con todos los permisos que usa la app.
3. Crea un archivo nuevo `Sincronizar` y pega el contenido de `codigo/Sincronizar.gs`.
4. Ejecuta `instalarSincronizacion` y autoriza. Hace la primera sincronización y deja el activador.

Notas: `Sincronizar.gs` no se actualiza a sí mismo y `Codigo_cambios.gs` (instrucciones para `doGet` en `Código.gs`) tampoco se sube; esos dos se pegan a mano. Apps Script permite unas 200 versiones por proyecto: cada sincronización con cambios usa una.
