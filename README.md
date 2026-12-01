# NAM · Image & Copy

Consolida tres reportes (SSR/PIM, Cataligent e Inventory) en una hoja tipo Excel con filtros y un dashboard de estado de imagen y copy.

**Todo ocurre en el navegador.** Los archivos que subes no se envían a ningún servidor: se procesan en tu equipo y se guardan en el almacenamiento local del navegador (IndexedDB) para que la hoja y el dashboard sigan ahí la próxima vez.

## Uso

1. Abre la página y pulsa **Ver demo con datos simulados**, o **⤒ Subir 3 archivos** con tus descargas.
2. **Hoja**: filtros por columna (▾), orden, búsqueda, accesos rápidos (Imagen/Copy por flaggear, Falta orden, Change RID), marcas ⚑ y **Exportar vista** a Excel.
3. **Dashboard**: indicadores, estado de imagen y copy por categoría, lanzamientos por mes, Production Location, próximos lanzamientos con pendientes y distribuciones. Todo es clicable.
4. **Referencia + ↻ Recalcular**: cambia la fecha usada para Overdue / Risk Due Date (por defecto, hoy).
5. **⤓ Consolidado completo**: Excel con todas las filas, columnas en orden final y todas las columnas originales del SSR.
6. Menú **⋯**: exportar/importar marcas y borrar todos los datos del navegador.

## Reglas

Orden de evaluación: Inventory → PIM Image → PIM Copy → NOVA Image → Order in Cataligent → columnas de Cataligent → Image Due Date Status → Copy Due Date Status → Change RID → Image Status / Copy Status. `Not Bought` y `Order` tienen prioridad absoluta. Ver `engine.js`.

## Datos de demostración

`demo/` contiene archivos **100 % simulados** (temporada FW26, lanzamientos de enero a julio de 2026) con la misma estructura de columnas que las descargas reales. La demo usa la fecha de referencia fija 2026-03-16. Se regeneran con `python3 tools/make_demo.py <carpeta con plantillas>`.

## Archivos

`index.html`, `styles.css`, `app.js` (interfaz), `engine.js` (reglas), `xlsx.js` (lectura/escritura de Excel sin librerías). Requiere un navegador actual (Chrome, Edge, Safari 16.4+, Firefox 113+).
