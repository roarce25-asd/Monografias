# App de monografías de terreno

App web instalable (PWA) para levantar monografías de terreno sin señal y exportarlas a las planillas Excel originales.

- **Link:** https://roarce25-asd.github.io/Monografias/ (con M mayúscula; no renombrar el repositorio, los datos de los celulares quedan ligados a esta dirección)
- **Estructura en la app:** Proyecto → Días de terreno → elementos (25 tipos de monografía).

## Archivos
| Ruta | Qué es |
|---|---|
| `src/app.html` | Pantallas y lógica (IndexedDB, fotos, navegación, exportación) |
| `src/types.js` | Definición de cada planilla: campos en pantalla y celda donde se escribe cada uno |
| `src/export.js` | Llenado de las plantillas .xlsx con ExcelJS (repite páginas, ordena por Dm) |
| `plantillas/*.xlsx` | Planillas originales en blanco (convertidas desde .xls, sin logo al exportar) |
| `lib/` | ExcelJS y JSZip (se cargan solo al exportar) |
| `build.py` | Genera `index.html` y `sw.js` desde `src/` |
| `VERSION` | Versión de la caché; subirla en cada publicación para que los celulares se actualicen |

## Publicar un cambio
1. Editar `src/…`
2. Subir el número en `VERSION`
3. `python3 build.py`
4. Commit y push a `main` (GitHub Pages publica solo en ~1 min)

Las actualizaciones no borran los datos de los celulares. Si se cambia la forma de guardar los datos, agregar una migración en `src/app.html` (ver `migrate` y `migrateDays`).
