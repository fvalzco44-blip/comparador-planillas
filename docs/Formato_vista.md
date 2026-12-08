# Formato de vista a replicar

Basado en `C:\Users\franc\OneDrive\Desktop\Comparador Remitos\Plantilla.html` (proyecto "Remitos SAE vs Odoo").
La app HTML nueva debe conservar **el mismo formato de vista**, cambiando sólo el dominio de datos
(de remitos a planillas).

## Estructura general

```
body (flex column, overflow hidden, Segoe UI 13px)
├── header (azul oscuro #12314f)
│   ├── .fila-sup: título + buscador + filtro + orden + acciones
│   │   └── .acciones: Tema, Aprendidas, Cargar archivos, Imprimir, Descargar HTML, Actualizar
│   └── #chips: resumen (establecimientos, con diferencias, sin diferencias, etc.)
└── main (flex, min-height 0)
    ├── aside (#lista, 300px, panel blanco, scroll) → botones por establecimiento/planilla
    └── #detalle (scroll, padding 16px 20px) → meta, cupos, bloques lado a lado
```

## Variables CSS (tema claro)

```css
:root{
  --bg:#f3f5f8; --panel:#ffffff; --line:#dce2ea; --txt:#1c2733; --suave:#65707d;
  --azul:#0b6bcb; --azul-osc:#12314f; --rojo:#c0392b; --ambar:#a9741a; --verde:#1e7b3c;
  --cant:#c0392b; --uni:#a9741a; --desc:#0b6bcb;
}
```

Tema oscuro: `html[data-tema="oscuro"]` con `--bg:#12171d; --panel:#1a2028; --line:#2c3642;
--txt:#e4e9ef; --suave:#9aa7b4; --azul:#4a9eff; --azul-osc:#0e1a26` y `color-scheme:dark`.
Se aplica antes de pintar leyendo `localStorage('remitos.tema')` para evitar destello blanco
(en el proyecto nuevo la clave será `planillas.tema`).

## Componentes clave

- `.columnas` / `.fila` / `.celda`: grilla `1fr 112px 1fr` = **Excel | marcador de diferencia | Odoo**.
- `.cant` (Consolas), `.uni`, `.prod`: celdas con sufijo `.malo` para resaltar diferencias.
- `.m` badges: `c-cant` rojo, `c-uni` ámbar, `c-desc` azul, `fal` violeta, `igual` gris.
- `.chip`: píldoras de resumen; variantes `.rojo`, `.ambar`, `.malo`.
- `.tabla`: borde `1px solid var(--line)`, radio 8px, filas con `border-bottom:#edf1f6`,
  `.fila.con-dif` con fondo `#fffdf7`.
- `.meta`: tabla de 5 columnas para fecha/dirección/cupos.
- `aside .item`: botón con `.punto`, `.nom`, `.cod`, `.cuenta` y estado (activo/diferencia/sin nota).

## Datos embebidos

```html
<script type="application/json" id="todasFechas">__TODAS__</script>
<script type="application/json" id="datos">__DATOS__</script>
<script type="application/json" id="aprendidasGuardadas">{}</script>
<script>__XLSX__</script>
<script>__EXTRACTOR__</script>
<script>__MOTOR__</script>
```

El HTML es autocontenido: el motor JS procesa archivos en el navegador sin servidor ni internet.
`__TODAS__` trae un JSON por fecha del Excel; `__DATOS__` la fecha activa; `__XLSX__` es SheetJS
y `__EXTRACTOR__` reproduce en el navegador la lógica de `extraer_planillas.py`.
Placeholders reemplazados por `generar_app.py`: `__TODAS__`, `__DATOS__`, `__VERSION__`,
`__UPDATE_URL__`, `__XLSX__`, `__EXTRACTOR__`, `__MOTOR__`.

## Comportamiento a conservar

- Búsqueda, filtro y orden sobre el sidebar; navegación con `←` / `→`.
- `#barraEstablecimiento` filtra por establecimiento dentro del detalle del reparto activo; el botón **Limpiar** lo resetea. El filtro mira ambos lados (Excel y Odoo) y nunca oculta las filas **Solo en Odoo**.
- `#productosOdoo` es una lista desplegable al final del detalle con **todos** los productos del archivo de Odoo, aunque no coincidan con el filtro ni con el Excel.
- Reglas "no importante" guardadas en `localStorage` y dentro del HTML al descargar.
- Dropzone para el archivo de Odoo; las planillas del Excel se cargan solas al elegir la fecha.
- `Imprimir` → `window.print()`; `Descargar HTML` → `document.documentElement.outerHTML`.
- Actualización por `version.json` / `version.js` con URL configurable.

## Novedad del proyecto nuevo

Selector **Fecha** en `.acciones` (y botón **Cambiar fecha**): al elegir una fecha se carga el JSON embebido
directamente, sin chat y sin seleccionar archivos. Se abre el panel de carga con las planillas ya listas
y **sólo se pide el archivo de Odoo**. Si hace falta una fecha nueva o con filtros, la opción
**Otra fecha (leer el Excel)** usa `ExtraerPlanillas.js` + SheetJS sobre la copia `.xlsm`, sin ejecutar la macro.
