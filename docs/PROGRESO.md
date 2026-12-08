# Progreso - Comparador Planillas

Fecha: 2026-11-26

## Guardado
- HTML regenerado: `salidas/Planillas_Excel_vs_Odoo.html`
- Copia Netlify actualizada: `netlify/index.html`
- Aprendidas embebibles: `datos/aprendidas.json` (creado si faltaba; actualmente `{}` salvo reglas guardadas manualmente)
- Regeneración: `python generar_app.py --datos datos/planillas/2026-11-25.json`

## Implementado en esta sesión
- Fix botón **Cargar archivos**: se eliminó referencia vieja `archivoOdoo` en `prepararCargaOdoo()`.
- Carga Odoo múltiple: input `multiple`, permite acumular varios archivos (también >25) y comparar todos juntos; botón “Quitar Odoo” limpia selección.
- Soporte Odoo XLSX matriz “Lista de Productos”: detecta encabezados, fila de unidades, celdas `n (eq)`, `-`; convierte a filas comparables con `cantidadEq`.
- Scroll panel carga: `#carga` con `max-height:45vh; overflow:auto`.
- “Todos los productos · Excel/Odoo”: muestra todos los productos cargados; tabla Odoo incluye columna **Estado** (emparejado/diferencias/sin emparejar).
- Fix `estKey` duplicada: se eliminó la segunda definición que pisaba la normalización correcta.
- Equivalencias de establecimientos: `JI MUNDO FELIZ`=`Jardin Mundo Feliz`; `JARDIN/JARDIN DE INFANTES 932/931/930/915`=`JI ...`; `E.P.B 73`=`EP 73`; normalización `EPB->EP`, `JARDIN->JI`.
- `compararMatriz`: fallback por `estKey` cuando no hay candidatos por `reparto+establecimiento`.
- Unidades gramos en matriz/PDF: `g/gr/grs` se convierten a KG (ej. HUEVO x gr `30000 g -> 30 KG`).
- Cuadro “Comparación de menús”: casilla **Ignorar** por fila (menú/cupo/solo Excel/solo Odoo).
- Persistencia de ignoradas: merge desde HTML embebido + localStorage (`planillas.aprendidas.v1`, `planillas.aprendidas.backup.v1`, legacy). `generar_app.py` embebe `datos/aprendidas.json`.
- Regla general al ignorar: marcar una diferencia aplica a todas las diferencias iguales (misma regla), no solo a la fila actual.
- Detalle por establecimiento separado en **un cuadro por menú** para evitar mezclar productos del mismo tipo en menús distintos (ej. fruta en DMCE y Comedor/Vianda).

## Limitación importante
- Un HTML local no puede escribir `datos/aprendidas.json` en disco. Las ignoradas persisten en el navegador/localStorage del mismo origen/archivo; para persistirlas entre regeneraciones/copias, usar **Descargar aprendidas** y guardar el JSON como `datos/aprendidas.json` antes de regenerar.

## Pendientes / a revisar
- Confirmar visualmente fusión completa ES 54 / E.E.S 54 (Ex SB 58) en todos los casos tras fix de `estKey`.
- Si el usuario quiere emparejado manual explícito (seleccionar producto Excel vs Odoo), agregar UI de vinculación manual; hoy hay auto-emparejado + estado + ignorar reglas.
- Validar con más archivos reales Odoo matriz/PDF que la equivalencia de unidades (`cantidadEq`) se muestre donde corresponda.
- No publicar en Netlify por decisión del usuario; solo preparar archivos.
