# Excel fuente: ABM_Pedidos

Ruta original (no modificada):
`C:\Users\franc\Real de Catorce\RealdeCatorce - Documentos\Compartido\Sistemas\Planillas\documento_maestro.xlam\ABM_Pedidos.xlsm`

> `documento_maestro.xlam` es una **carpeta** que contiene los ABM y el complemento.
> Copia en `datos/ABM_Pedidos.xlsm`, verificada por SHA-256 (idéntica al original).
> **La macro nunca se modifica.** Solo se ejecuta/ replica su comportamiento de impresión.

## Hojas

| Hoja | Uso |
|---|---|
| `DIARIO` | Pivote principal. Filtros: Reparto, Fecha Entrega, Tipo Menú, Agrupador TM, Razón Social. Filas: Nombre Corto Menú, Observación Pedido, Descripción Establecimiento, Cupo Pedido. Columnas: Unidad Medida Entrega, Nombre Largo Producto. Valor: Suma de Cantidad a Entregar. |
| `48 HS`, `QUINCENAL`, `PANIFICADO`, `SEMANAL` | Pivotes auxiliares con otros cortes (fecha, tipo producto, unidad de negocio). |
| `BASE DE INFORMES` (oculta) | Tabla `BasePedidos`: 49.375 filas, 31 columnas. Fuente del pivote `diario`. |
| `BASE DE INFORMES PAN` / `AYS` (ocultas) | Fuentes de `BasePedidosPan` / `BasePedidosAyS`. |
| `CONFIG` (oculta) | `A1` = ambiente Postgres (1=dev, 2=test, 3=prod). **No tocar.** |

## Macro de impresión (no modificar)

`Sub ImprimirTablaDinamicaRepartos()` (en `ModuloActualizarDiario`):

1. Activa `DIARIO` y toma su primera tabla dinámica (nombre `diario`).
2. Mueve el campo `Reparto` a filtros de página.
3. `ptTable.ShowPages pfRango` → crea una hoja por reparto (`R1`, `R12`, `R SAM 1`, …).
4. Aplica formato de impresión (A4, apaisado, ajustar a 1 página de ancho, repetir filas 1:5).
5. `ws.PrintOut` para cada hoja.
6. **Elimina las hojas temporales** `R*`.

Consecuencia: para obtener las planillas como datos hay que capturar el contenido de las hojas `R*`
antes de que se eliminen, o reproducir el mismo armado leyendo `BasePedidos` (sin tocar el VBA).

## Columnas de `BASE DE INFORMES` (fila 3)

`Fecha Entrega`, `Número Pedido`, `Observación Pedido`, `Observación Remito`, `Código Producto`,
`Nombre Corto Producto`, `Nombre Largo Producto`, `Descripción Producto`, `Tipo Producto`,
`Nombre Corto Menú`, `Nombre Largo Menú`, `Tipo Menú`, `Agrupador TM`, `Modalidad`,
`Unidad de Negocio`, `Código Establecimiento`, `Descripción Establecimiento`,
`Teléfono Establecimiento`, `Localidad`, `Dirección Establecimiento`, `Cliente`, `Razón Social`,
`Reparto`, `Cupo Pedido`, `Unidad Medida Pedido`, `Cantidad Base Pedido`,
`Cantidad Final Pedido`, `Cantidad a Entregar`, `Cantidad Menú`, `Cantidad Producto`,
`Unidad Medida Entrega`.

## Menús y fechas observados

- `DIARIO` tenía de ejemplo: Reparto `R12`, Fecha Entrega `29/10/2026`, Razón Social `BROWN`.
- Fechas con datos: 17/11, 18/11, 19/11, 20/11, 23/11, 24/11, 25/11, 26/11, 27/11, 29/10, 30/10, 30/11 (2026).
- Menús detectados: `SAM MENU INV 5`, `DEPORTE ADAPTADO DISCA`, panificados, etc.
- Carpetas hermanas: `Menu LANUS`, `Menu LOMAS`, `Menu SAM` (los menús que se alternan por día).

## Regla de oro

Nunca grabar el libro original. Toda extracción se hace sobre una copia o leyendo el ZIP en modo
solo lectura. Si se necesita recalcular el pivote, se usa una copia temporal con
`AutomationSecurity = 3` y sin guardar cambios.
