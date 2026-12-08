# 07_Comparador_Planillas

> Comparación diaria de planillas de Excel (SAE Brown) contra Odoo, con el mismo formato de vista del proyecto `Comparador Remitos` (Remitos SAE vs Odoo).

- **Estado:** funcional (vista + fechas embebidas + extracción local + comparación)
- **Resultado listo para usar:** `salidas/Planillas_Excel_vs_Odoo.html` (se abre con doble clic, sin servidor ni dependencias).
- **Sin chat:** elegir una fecha carga el JSON automáticamente. Vos sólo cargás el archivo de Odoo.
- **Dependencias:** ninguna para usar la app. Python 3 + `openpyxl` sólo para regenerar las fechas desde el Excel.

## Reglas fijas del proyecto

1. **La macro del Excel nunca se modifica.** La lectura se hace desde `BASE DE INFORMES` / `BasePedidos`, sin ejecutar VBA.
2. **Carga diaria de archivos.** Odoo se carga manualmente todos los días; la app no lo busca ni lo modifica.
3. **Menús rotativos.** No se asume un menú fijo.
4. **Fecha sin chat.** Todas las fechas del Excel vienen embebidas en el HTML. Para una fecha nueva o con filtros, la app lee el Excel en el navegador.
5. **Sin alterar el Excel original.** Todo se hace sobre `datos/ABM_Pedidos.xlsm` (copia del original) en modo solo lectura.
6. En Odoo, el campo **extra** equivale a las **observaciones** del Excel.
7. En la matriz de Odoo, **Lista de Materiales es el menú** y **Establecimiento es el colegio**. `Observación` se guarda aparte: nunca reemplaza al menú.
8. `WAVE AAAA-MM-DD` (en la línea `Ola:`) es la fecha real de la planilla; `Fecha:dd/mm/aaaa hh:mm` es sólo la fecha de impresión.

## Uso diario (lo que hacés vos)

1. Abrir `salidas/Planillas_Excel_vs_Odoo.html`.
2. En el encabezado, elegir la fecha en el selector **Fecha** (o clic en **Cambiar fecha**).
   - El JSON de esa fecha se carga **solo**, sin pedirlo por chat y sin elegir archivos.
   - Se abre el panel de carga con la fecha ya indicada.
3. Cargar **solamente el archivo de Odoo** (`.pdf`, `.xlsx`, `.xls` o `.csv`) y clic en **Comparar con Odoo**.
4. Listo: la vista queda con el estilo del comparador de remitos (repartos a la izquierda, detalle a la derecha, filtros, búsqueda, aprendidas, tema, impresión y descarga). Arriba del detalle hay un **Filtrar establecimiento** que muestra sólo los establecimientos/productos que coincidan dentro del reparto seleccionado.
5. Al final del detalle, **Productos del archivo de Odoo** lista todos los productos leídos de Odoo, incluso los que no coinciden con el filtro ni con ninguna planilla del Excel. Las filas **Solo en Odoo** también aparecen dentro de su reparto con el lado Excel en `—`.

### Fecha nueva o con filtros

En **Cambiar fecha** elegir **Otra fecha (leer el Excel)…**, seleccionar una vez la copia `datos/ABM_Pedidos.xlsm` y clic en **Traer del Excel**. El lector embebido (SheetJS) extrae la fecha sin ejecutar la macro y deja el JSON listo; después sólo resta cargar Odoo.

### Actualizar todas las fechas cuando cambie el Excel

Doble clic en **`Actualizar.bat`**. Ese script:

```powershell
python extraer_todas.py
python generar_app.py --datos datos/planillas/<fecha-a-activar>.json
```

`extraer_todas.py` lee el libro una sola vez y genera un JSON por fecha en `datos/planillas/`. `generar_app.py` los embebe todos en el HTML. No hace falta chat ni intervención manual.

La fecha que abre por defecto se guarda en `datos/fecha_activa.txt`; editá ese archivo si querés que el bat deje otra fecha activa.

Si se quiere generar una app liviana con una sola fecha:

```powershell
python generar_app.py --datos datos/planillas/2026-11-25.json --solo-activa
```

## Versión web (Railway) y botón "Traer planillas del día"

El repo se publica en Railway con el `Dockerfile`: arma la app sin fechas embebidas
(`generar_app.py --sin-datos`) y levanta `servidor.py`.

En la versión web, el botón **Traer planillas del día** pide **Desde / Hasta** y trae cada día del rango sin cargar archivos:

- **Pedidos (lado Excel):** `traer_directo.py` lee la base de pedidos con la misma
  consulta que llena `BASE DE INFORMES` (vista `base_pedidos`) y arma el mismo JSON
  que `extraer_todas.py` (`armar_planillas`). Incluye pedidos ya confirmados como
  entregados, así también sirve para días pasados.
- **Odoo:** lee la matriz "Lista de Productos" de cada ola no cancelada del día
  (campo `lista_productos_html` de `stock.picking.batch`), la misma del PDF.
- Cada día queda comparado con el motor de siempre y se elige en el selector **Fecha**.
- El producto de Odoo se toma con su **nombre completo** (la matriz lo trae en el
  `title` de cada columna); en el PDF sale cortado con `...` y productos distintos
  quedan con el mismo nombre.
- En la web con servidor se esconden los botones de la versión de escritorio
  (Cambiar fecha, Cargar archivos, Descargar HTML, Actualizar app, Actualizar ABM).
- Todo es **sólo lectura**: no modifica la base ni Odoo.

Variables que hay que cargar en Railway (nunca van en el repo):
`PG_HOST`, `PG_PORT`, `PG_DB`, `PG_USER`, `PG_PASSWORD`, `ODOO_URL`, `ODOO_DB`,
`ODOO_UID` y `ODOO_KEY`. El botón **no pide clave**: quien conozca la dirección
de la web puede leer las planillas (sólo lectura).

Para probar en la PC: `python servidor.py` (lee las variables de
`_temporales/variables_railway.env`, que no se sube).

## Qué se compara

- Fecha (del `WAVE` en el PDF de Odoo), reparto/ola, establecimiento, menú,
  cupo, producto, unidad, cantidad y `Extra` / observaciones.
- Cuando los nombres de producto no son equivalentes se agrega la marca
  **Producto**. Compartir una palabra no alcanza: `TARTA DE POLLO` y
  `SANDWICH DE PAN BLANCO DE POLLO` son productos distintos aunque tengan el
  mismo relleno, cupo y cantidad. Sí se ignoran rellenos (`DE`, `CON`, `SIN`) y
  palabras del menú pegadas al producto para no marcar truncamientos.
- Los `...` del PDF se limpian en ambos lados, pero **no** se baja a prefijos de
  3 letras. `Leche Fresca entera` y `LECHE LARGA VIDA ENT...` son productos
  distintos (fresca vs larga vida), así que la fila se **empareja** (para que
  veas la leche de la `ES 4`) pero queda marcada **Producto**: no se da por
  igual aunque tengan el mismo cupo y cantidad. Sí empareja sin marcas
  `Leche Larga Vida Entera` con `LECHE LARGA VIDA ENT...`.
- Los menús se comparan por **tipo + colegio + nivel + número**, no por texto
  literal. La `Lista de Materiales` del PDF se contrasta con el **Nombre Corto
  Menú** del Excel (`menu_corto`), no con el `Tipo Menú`. Ejemplo:
  `COMEDOR LANUS INV. PRIMARIA 2` = `COM 2 Primaria: Comedor/Vianda Lanus`.
  Se ignoran `INV`, `Comedor/Vianda` pegado, días de la semana y franjas como
  `6-8`; si un lado no trae nivel o número, ese campo no se marca.
- Las etiquetas dietéticas (`SIN`, `TACC`, `CELIACO`, `GLUTEN`) se ignoran al
  comparar productos. `TÉ SIN TACC` y `Budin de papa y acelga (Sin tacc)` no
  se emparejan: quedan como **Falta en Odoo** y **Solo en Odoo**. Sí se
  empareja `Té sin tacc` con `TÉ SIN TACC`, y el budín con su nombre real.
- `CEBOL LA 1KG` se reconoce como **KG** (antes `\bKG\b` fallaba porque el
  número estaba pegado y la cebolla del comedor aparecía como UN).
- `Pan de Salvado DMC` y `PAN NEGRO 50GR SC...` se emparejan como el mismo
  producto; si los cupos difieren se marcan **Cantidad** y **Cupo**, no
  **Producto**.
- Cada diferencia se puede marcar como *no importante* por separado: cada
  chip lleva su propio checkbox (por ejemplo **Cantidad** sin apagar **Cupo**
  ni **Producto**). La marca queda tachada, se guarda y los contadores se
  recalculan.
- El filtro de establecimiento entiende `ES 4` = `E.E.S 4` = `EES 4`, así que
  al buscar `ES 4` se ven también las filas del Excel con puntos.
- El PDF de "Lista de Productos" es una matriz Ola × establecimiento × producto;
  se reconstruye por posiciones X. Ver `docs/Odoo_PDF_Lista_Productos.md`.
- Si el PDF no es de ese tipo, se usa el parser de remitos del proyecto anterior.
- El reparto de la página del PDF (`Ola:`) manda; el Excel se usa sólo si la
  página no trae `Ola:` (comparando el colegio, incluso por nombre base sin
  prefijos ni números). El valor leído se conserva en `reparto_del_pdf` para
  ver cuándo se aplicó el respaldo. Así `E.E.S 4` / `EES 4` / `ES 4` del PDF
  con `Ola: R1` quedan en `R1`, pero una `ES 4` del `R13` (pág. 32) no se mete
  en `R1`: en esa planilla no aparece el `TÉ NORY` que sí está en el R13.
- `SAM1` (sin espacio), `SAM 1` y `R SAM 1` son el mismo reparto SAM; ninguno
  se confunde con `R1` (`repartoKey()` da `SAM-1` vs `1`). Por eso
  `Comedor Esperanza` nunca cae en el reparto 1. `SAM 4 - La Hora Feliz`
  pertenece a `R SAM 1`, no a `R SAM 4`.
- La fecha `WAVE` del PDF manda por encima de la fecha elegida en el selector;
  la fecha de impresión nunca sobrescribe la real.

## Estructura

- `datos/` — Excel fuente (copia, sin modificar la macro), planillas extraídas y exportaciones de Odoo
- `docs/` — documentación del Excel, de la macro, del formato de vista y del PDF de Odoo
- `_desarrollo/` — experimentos y diagnósticos
- `_temporales/` — artefactos descartables
- `salidas/` — HTML autocontenido listo para usar

## Archivos principales

| Archivo | Función |
| --- | --- |
| `extraer_todas.py` | Lee el Excel una vez y genera un JSON por fecha (todas las fechas disponibles) |
| `extraer_planillas.py` | Extrae una fecha puntual con filtros opcionales (mismo formato de JSON) |
| `generar_app.py` | Embebe todos los JSON, SheetJS, el extractor y los motores en el HTML |
| `Plantilla.html` | Vista con el estilo del comparador de remitos |
| `ExtraerPlanillas.js` | Extractor en el navegador: lee el `.xlsm` sin macro y reproduce el JSON de Python |
| `xlsx.full.min.js` | SheetJS embebido para leer el Excel en el navegador |
| `MotorPlanillas.js` | Comparación, filtros, paneles, cambio de fecha y parser de la grilla de Odoo |
| `MotorPdfLegacy.js` | Lector de PDF (agrega `celdas()` para obtener posiciones X/Y) |
| `Actualizar.bat` | Actualiza todas las fechas y regenera la app con un doble clic |
| `docs/Excel_ABM_Pedidos.md` | Estructura del libro y detalle de la macro |
| `docs/Formato_vista.md` | Referencia visual de la plantilla |
| `docs/Odoo_PDF_Lista_Productos.md` | Formato del PDF matriz de Odoo |

## Notas

- Logs y archivos de estado se escriben junto a los scripts (`Path(__file__).parent`).
- El HTML generado incluye las 28 fechas encontradas en el Excel (29/10/2026 a 12/12/2026); por eso pesa unos 23 MB y se abre igual sin conexión.
- El PDF de prueba de Odoo corresponde a `WAVE 2026-11-11`. Para compararlo sin
  diferencias de fecha, elegí `11/11/2026` en el selector **Fecha**.
- Verificado con ese PDF: 1393 filas de Odoo, 24 repartos y `ES 4` (`R1`) con
  sus productos DMC emparejados contra el Excel. Antes se leían 311 filas porque
  la descompresión `deflate-raw` entregaba streams parciales; ahora se intenta
  `deflate` primero cuando la cabecera es zlib.
