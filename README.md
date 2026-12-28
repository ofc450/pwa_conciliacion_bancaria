# Conciliación Bancaria (PWA)

Frontend móvil instalable (Progressive Web App) listo para **GitHub Pages**, conectado a tu Web App `/exec` de Google Apps Script (`01_Setup.gs` + `02_Core.gs`).

## Archivos incluidos
- `index.html` — Interfaz de 4 pantallas (`Resumen`, `Precarga / Manual`, `Cierre diario`, `Auditoría`).
- `styles.css` — Estilos móviles responsivos.
- `app.js` — Cliente API (`text/plain` sin preflight CORS), compresión JPEG + `SHA-256` exacto, parser CSV nativo + SheetJS (`.xlsx/.xls`), conciliación y bandeja de excepciones.
- `manifest.json` y `sw.js` — Instalación en Android y recepción de capturas vía menú **Compartir** (*Web Share Target*).
- `icon-192.png` y `icon-512.png` — Iconos PWA.

## Despliegue en GitHub Pages
1. Crea un repositorio en GitHub (ej. `conciliacion-bancaria`).
2. Sube **todos** los archivos de esta carpeta en la raíz del repositorio (junto con los iconos PNG).
3. En **Settings → Pages → Build and deployment**, elige `Deploy from a branch`, rama `main` y carpeta `/ (root)`.
4. Abre la URL publicada en Chrome (Android o PC).
5. En la app, toca el engranaje (⚙) y pega tu URL `/exec` y tu `APP_API_TOKEN`. **No escribas tu token dentro de los archivos del repositorio.**
6. En Android Chrome, abre el menú **⋮ → Instalar aplicación** (o **Agregar a pantalla principal**).
