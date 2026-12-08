# PDF de Odoo: "Lista de Productos"

Este documento describe el segundo formato de PDF que puede cargar la app,
distinto del PDF de remitos usado por `Comparador Remitos`.

## Ejemplo analizado

- Archivo: `C:\Users\franc\OneDrive\Desktop\planilla odoo.pdf`
- 57 páginas, generado con `wkhtmltopdf 0.12.6.1`
- Encabezado de cada página: `Lista de Productos`
- Fecha de impresión: `Fecha: 20/11/2026 13:58` (no es la fecha del pedido)
- Ola: `Ola: <reparto> - MUNICIPALIDAD ... - WAVE AAAA-MM-DD`
  - De esa sola línea se obtienen **reparto**, **municipio** y **fecha** de la planilla.
  - La fecha real es la de `WAVE`, **nunca** la de impresión (`Fecha: 20/11/2026 13:58`).
  - Ejemplo: `Ola: R8 - MUNICIPALIDAD DE ALMIRANTE BROWN - WAVE 2026-11-11` →
    reparto `R8` (número `8`), municipio `MUNICIPALIDAD DE ALMIRANTE BROWN`, fecha `2026-11-11`.
  - El reparto también puede ser un nombre (`Solano`, `Ministro Rivadavia`, `Malvinas`, `Glew`).
  - En `WAVE 2026-11-` el día puede quedar en una línea aparte (`11`); el parser lo completa.
  - La app muestra la fecha detectada en el chip **WAVE Odoo** para poder elegir esa fecha en el selector.

## Estructura de cada página

Cada página es una matriz, no una lista de remitos:

```
Lista de Materiales | Observación | Establecimiento | Cupo | <producto 1> (1KG) | <producto 2> (300G) | ... | Extra (-)
```

- Las columnas fijas no se mueven, pero sus posiciones X cambian según la cantidad
  de columnas de producto que tenga esa ola.
- Los nombres de producto van en varias líneas, centrados bajo su unidad.
- Los valores están alineados a la derecha y pueden venir como `8.25 (55.00)`.
  Se toma el primer número; el paréntesis es el equivalente en unidades.
- `-` significa sin cantidad.
- `TOTAL GENERAL:` se ignora (es un total, no un establecimiento).
- La columna final `Extra` equivale a las "observaciones" del Excel.
  En el ejemplo solo aparece un valor (`1.00` en `R5 / EP 44`).

## Cómo lo lee la app

1. `MotorPdfLegacy.js` expone `celdas()`, que devuelve los fragmentos de texto
   con su posición X/Y, sin agruparlos en líneas.
2. `MotorPlanillas.js` → `lineasDeRuns()` reconstruye palabras y líneas.
3. `filasPdfPlanillas()`:
   - Detecta `Lista de Materiales` para saber que es este formato.
   - Ubica las columnas fijas por su texto.
   - Ubica las columnas de producto por la fila de unidades (`300G`, `1KG`, ...).
   - Asigna cada valor a su columna usando la posición X del encabezado.
   - `Lista de Materiales` es el **menú**; `Establecimiento` es el colegio;
     `Observación` se guarda aparte y no reemplaza al menú.
   - Usa `WAVE` como fecha de la fila.
   - Si la página trae `Ola:`, ese reparto manda. El Excel se usa sólo como
     respaldo cuando la página no trae `Ola:` (buscando el colegio, también
     por nombre base sin prefijos ni números). El valor original se guarda en
     `reparto_del_pdf`. Así `E.E.S 4` = `EES 4` = `ES 4` con `Ola: R1` queda
     en `R1` y no se arrastra el reparto anterior, pero una `ES 4` del `R13`
     (pág. 32) se queda en `R13`: no le aparece el `TÉ NORY` que ese colegio
     sí tiene en el PDF, y que el `ES 4` del `R1` no tiene.
   - `SAM1` sin espacio también es SAM: `repartoKey()` lo normaliza a `SAM-1`,
     separado de `R1` (`1`). Por eso `Comedor Esperanza` nunca cae en el
     reparto 1. `SAM 4 - La Hora Feliz` es `R SAM 1`, no `R SAM 4`.
4. `aplanarGrillaPdf()` convierte la matriz en filas comparables:
   `fecha | reparto | establecimiento | menú | cupo | producto | unidad | cantidad | extra`.

## Particularidades de la comparación

- El menú de la `Lista de Materiales` del PDF se compara contra el
  **Nombre Corto Menú** del Excel (`menu_corto`), no contra el `Tipo Menú`.
  Se comparan por **tipo + colegio + nivel + número**:
  `COMEDOR LANUS INV. PRIMARIA 2` (Excel) equivale a
  `COM 2 Primaria: Comedor/Vianda Lanus` (PDF). El prefijo antes de `:` manda
  (`COM` → comedor, `VIA` → vianda, `DMC`, `LCG`, `SAM`), así el
  `Comedor/Vianda` pegado en el texto del PDF no cambia el tipo. Se ignoran
  `INV`, días (`MARTES`), `VERANO` y franjas (`6-8`, `9-11`, `12 a 24`).
  Si un lado trae nivel/número y el otro no, ese campo se trata como comodín;
  si ambos lo traen y difieren, se marca **Menú**.
- La unidad del PDF es la presentación (`1KG`, `300G`, `Unidades`). El Excel solo
  usa `KG` y `UN`. Se marca `Unidad` cuando no coinciden, pero se igualan por
  similitud de producto para no perder la fila.
- Los nombres de producto del PDF están truncados (`LECHE LARGA VIDA ENT...`).
  Se usa similitud de tokens (prefijo + coincidencia) dentro del mismo reparto
  y establecimiento. Los `...` se limpian en ambos lados, pero un prefijo de
  3 letras **no** alcanza para declarar equivalencia: `Leche Fresca entera`
  del Excel y `LECHE LARGA VIDA ENT...` de Odoo son productos distintos
  (fresca vs larga vida), aunque en `ES 4` / `R1` tengan el mismo cupo (420)
  y cantidad (59). Se emparejan por **familia LECHE** para que la fila no
  desaparezca, pero se marca **Producto**. `Leche Larga Vida Entera` sí
  empareja sin marcas. Se ignoran rellenos (`DE`, `CON`, `SIN`) y palabras
  del menú pegadas al producto (`VIANDA`, `DMC`, ...).
- La unidad se detecta aunque el número esté pegado: `CEBOL LA 1KG` es **KG**,
  no UN. Antes `\bKG\b` no lo veía y la cebolla del comedor aparecía como
  unidades.
- `Pan de Salvado DMC` / `PAN NEGRO 50GR SC...` son el mismo producto: con
  cupos distintos se marcan **Cantidad** y **Cupo**, sin marca **Producto**.
- `SIN`, `TACC`, `CELIACO` y `GLUTEN` se descartan como tokens de producto:
  son etiquetas dietéticas, no el alimento. Por eso `TÉ SIN TACC` (PDF) y
  `Budin de papa y acelga (Sin tacc)` (Excel) ya no se emparejan aunque
  compartieran `SIN TACC`; quedan en filas separadas. `Té sin tacc` sí
  empareja con `TÉ SIN TACC`.
- La similitud no basta para declarar equivalencia: se comparan también los
  tipos de producto. `SANDWICH DE PAN BLANCO DE POLLO` (Excel) y
  `TARTA DE POLLO` (Odoo) comparten `POLLO` y la cantidad, pero son productos
  distintos: ahora se marca **Producto** en vez de darlos por iguales.
  Verificado con una comparación sintética: esa fila queda con `["Producto"]`,
  mientras `Pan Librito DMC` / `PAN LIBRITO UN 50GR` y `Mandarina` /
  `MANDARIN A KG` siguen sin marcas.
- El ejemplo descargado corresponde a `WAVE 2026-11-11`. Elegí `11/11/2026` en
  el selector **Fecha** para compararlo contra esa planilla del Excel.
- La descompresión de streams zlib intenta primero `deflate`: con
  `deflate-raw` algunas páginas devolvían salida parcial y parecían vacías
  (por eso antes se leían 311 filas; ahora se leen 1393).
- Verificado: `ES 4` del reparto `R1` trae `NARANJA KG`, `TARTA VERDURA`,
  `MANDARINA KG`, `MATE COCIDO PETIRIBI` y `PAN LIBRITO UN 50GR`, todos
  emparejados con el Excel aunque el nombre del colegio esté escrito distinto.
- Cada chip de diferencia tiene su propio checkbox *no importante*. Se guarda
  una clave por marca (`marca:<firma>|<tipo>`), no por fila: tachar
  **Cantidad** no apaga **Cupo** ni **Producto**. Los contadores de
  diferencias se recalculan al marcar o desmarcar.

## Otros formatos de Odoo

Si el PDF no contiene `Lista de Materiales`, la app cae automáticamente al
parser anterior de remitos (`filasPdf`). También se aceptan `.xlsx`, `.xls` y
`.csv`, que se normalizan con `filasTabulares()`.
