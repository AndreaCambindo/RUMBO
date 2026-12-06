# Rumbo · Organizador de viajes

App web para organizar viajes en grupo: itinerario día por día, transportes, alojamientos, excursiones, reservas, presupuesto, enlaces y fotos de tiquetes.

- **Base de datos:** una Hoja de cálculo de Google en tu Drive. Puedes abrirla y verla como un Excel.
- **Archivos:** las fotos y PDF se guardan en la carpeta `Rumbo · Tiquetes y reservas`, en tu Drive.
- **Compartir:** se manda un enlace. Quien lo abra con su cuenta de Google puede ver y editar, sin tener que pedir acceso a la hoja.

## Archivos

| Archivo | Qué es |
|---|---|
| `Code.gs` | Servidor: lee y escribe en la hoja, sube archivos a Drive y arma la hoja *Resumen* |
| `Index.html` | La app que ven los viajeros |
| `appsscript.json` | Configuración del proyecto: zona horaria Bogotá y app web |

## Instalación (unos 10 minutos)

1. **Crea la hoja.** En Google Drive, ve a **Nuevo → Hojas de cálculo de Google** y ponle de nombre `Rumbo – Viajes`.
2. **Abre Apps Script.** En la hoja, ve a **Extensiones → Apps Script**.
3. **Pega el código.**
   - Borra lo que trae `Código.gs` y pega el contenido de `Code.gs`.
   - En **+ → HTML**, crea un archivo llamado exactamente `Index` y pega `Index.html`.
   - En ⚙️ *Configuración del proyecto*, activa **"Mostrar el archivo de manifiesto appsscript.json"**. Luego reemplaza su contenido por el de `appsscript.json`.
   - Guarda con 💾.
4. **Carga los datos.** Vuelve a la hoja y recárgala. Aparece el menú **Rumbo**.
   - Elige **Rumbo → 1. Instalar hojas**. La primera vez Google pide permisos: *Revisar permisos → tu cuenta → Configuración avanzada → Ir a … (no seguro) → Permitir*. El aviso sale porque el script es tuyo y no está verificado por Google.
   - Elige **Rumbo → 2. Cargar viaje Perú 2027**.
5. **Publica la app.** En Apps Script, ve a **Implementar → Nueva implementación**.
   - Tipo: **Aplicación web**.
   - Ejecutar como: **Yo**.
   - Quién tiene acceso: **Cualquier usuario con una cuenta de Google**.
   - Pulsa **Implementar** y copia la **URL de la aplicación web** (termina en `/exec`). Ese es el enlace para el grupo.

## Compartir por Gmail

Manda la URL `/exec` en un correo. Cada persona la abre con su cuenta de Google y ya puede agregar planes, marcar reservas y subir fotos.

> Cualquiera que tenga el enlace puede editar. Compártelo solo con el grupo.
> Las fotos subidas quedan visibles para quien tenga su enlace, porque así se pueden ver dentro de la app.

## Actualizar la app después de un cambio en el código

En Apps Script, ve a **Implementar → Administrar implementaciones → ✏️ → Versión: Nueva versión → Implementar**. La URL sigue siendo la misma.

## Subirlo a GitHub

1. En github.com, crea un repositorio nuevo, por ejemplo `rumbo-viajes`.
2. Pulsa **Add file → Upload files**, arrastra `Code.gs`, `Index.html`, `appsscript.json` y `README.md`, y confirma con **Commit changes**.

GitHub queda como respaldo y para que otros instalen su copia. La app que se usa siempre corre desde la URL de Apps Script.

Opcional, para desarrolladores: con [clasp](https://github.com/google/clasp) puedes sincronizar el repositorio con Apps Script (`clasp clone`, `clasp push`).

## Hojas que se crean

- **Resumen:** un renglón por día con fecha, ciudad, lugar, ruta Maps, entradas y tours, transporte, alimento, alojamiento y total. Se actualiza solo con cada cambio.
- **Viajes, Planes, Enlaces, Documentos:** los datos de la app. Puedes editarlos a mano con cuidado. No cambies la fila de títulos.
