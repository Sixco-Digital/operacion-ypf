# Operación YPF · Landing de alta de subcontratistas

## Archivos
- `index.html` — la landing. Los datos editables están al final, en el script: `CONFIG`, `SAT` (satelitales), `CAPACIDAD`, `DOCS` (checklist de la solicitud).
- `assets/logo-sixco.png`, `assets/logo-ypf.png` — logos.
- `apps-script/Codigo.gs` — script que recibe las solicitudes en una Google Sheet.

## Conectar la planilla (una sola vez, 5 minutos)
1. Creá una Google Sheet nueva, por ejemplo "Operación YPF – Solicitudes de alta".
2. Menú **Extensiones > Apps Script**. Borrá lo que haya y pegá el contenido de `Codigo.gs`. Guardá.
4. **Implementar > Nueva implementación** > tipo **Aplicación web**.
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona**
5. Autorizá los permisos (solo la planilla) y copiá la **URL de la aplicación web** (termina en `/exec`).
6. En `index.html`, pegala en `CONFIG.endpoint`.
7. Publicá la landing (GitHub Pages) y hacé un envío de prueba.

Si después cambiás el script: **Implementar > Administrar implementaciones > Editar > Nueva versión** (la URL no cambia).

Para verlo en Excel: **Archivo > Descargar > Microsoft Excel (.xlsx)**.

## Qué guarda
- Pestaña **Solicitudes**: una fila por envío con datos de la empresa, cantidad y detalle de tractores y enganches,
  documentación que falta y una columna por documento (Tiene / Falta / Si corresponde).
- Pestaña **Unidades**: una fila por tractor o enganche (dominio, potencia, capacidad, año, 0 km).
- Drive: carpeta "Operación YPF - Adjuntos de altas", con una subcarpeta por solicitud.

Límites de adjuntos: 8 MB por archivo y 25 MB por envío (límite de Google Apps Script) (`CONFIG.maxMB`, `CONFIG.maxTotalMB`).
