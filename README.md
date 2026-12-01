# EL PERMACHAN

Apps instalables (PWA) del sistema de facturas del Restaurante El Permachan.

Una sola web (`index.html`) que funciona como **tres apps** según quién la abre:

- **Clientes** (sin clave): Pedir factura, Mis facturas y Ayuda. Se instala desde `./`.
- **Caja** (clave de caja, enlace `#k=…&r=caja`): solo el área de caja. Se instala como "EP Caja" (`manifest-caja.webmanifest`, `./?app=caja`).
- **Administración** (clave de administración, enlace `#k=…`): solo el panel completo. Se instala como "EP Admin" (`manifest-admin.webmanifest`, `./?app=admin`; `admin.html` redirige ahí).

Las claves **no** están en este repositorio: la app las recibe una vez por el enlace privado (o las pide) y las guarda solo en ese móvil. Para volver a la app de clientes en un móvil: abrir `./#salir`.

Publicado con GitHub Pages (rama `main`, carpeta raíz).
