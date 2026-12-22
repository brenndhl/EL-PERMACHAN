# EL PERMACHAN

Apps instalables (PWA) del sistema de facturas del Restaurante El Permachan.

Una sola web (`index.html`, y sus copias generadas `administracion.html` y `caja.html`) que funciona como **tres apps** según quién la abre:

- **Clientes** (sin clave): Pedir factura, Mis facturas y Ayuda. Se instala desde `./`.
- **Caja** (clave de caja, enlace `#k=…&r=caja`): solo el área de caja. Se instala como "EP Caja" (`manifest-caja.webmanifest`, `./caja.html`).
- **Administración** (clave de administración, enlace `#k=…`): solo el panel completo. Se instala como "EP Admin" (`manifest-admin.webmanifest`, `./administracion.html`; `./?app=admin` y `admin.html` redirigen ahí).

Las claves **no** están en este repositorio: la app las recibe una vez por el enlace privado (o las pide) y las guarda solo en ese móvil. Para volver a la app de clientes en un móvil: abrir `./#salir`.

`administracion.html` y `caja.html` no se editan a mano: se cambia `index.html` y se ejecuta `node herramientas/paginas.mjs`. Existen porque el iPhone y el iPad guardan en la pantalla de inicio lo que trae la página al cargar.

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

## Subir `codigo/` a Apps Script automáticamente (clasp)

Cada vez que cambia algo de `codigo/` en `main`, GitHub Actions (`.github/workflows/apps-script.yml`) ejecuta `herramientas/subir.mjs`, que:

1. baja lo que hay ahora en Apps Script,
2. sube los archivos de `codigo/` (los que solo están en Apps Script, como `Catalogo` con los datos de clientes, se conservan tal cual: nunca se borra nada),
3. crea una versión nueva y actualiza la implementación de la app web (**la URL no cambia**).

Si no hay cambios no crea versión (Apps Script permite unas 200 por proyecto). Se puede lanzar a mano en Actions → *Apps Script* → *Run workflow*. Si falla, GitHub te manda un correo y la app sigue con la versión anterior.

`codigo/` es ya la copia completa del proyecto (`Code.gs`, `Index.html`, `Admin.html`, `Informe.gs`, `appsscript.json`…): **los cambios se hacen aquí**, no en el editor de Apps Script, porque la siguiente subida pisaría lo editado allí.

Necesita el secreto `CLASPRC_JSON` (Settings → Secrets and variables → Actions) con la credencial de clasp de elpermachan@gmail.com.

### Desde la terminal (opcional)

Con Node instalado, en la carpeta del repositorio:

```
npm install -g @google/clasp
clasp login                              (elige elpermachan@gmail.com)
node herramientas/subir.mjs --probar     (solo enseña qué cambiaría)
node herramientas/subir.mjs              (sube y publica)
```
