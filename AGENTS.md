# AGENTS.md — 07_Comparador_Planillas

## Qué es

Comparador diario de planillas SAE Brown (Excel) contra Odoo. Genera una app HTML autocontenida en `salidas/Planillas_Excel_vs_Odoo.html`. El `README.md` es la fuente de verdad: leerlo antes de tocar la lógica de comparación.

## Cómo se ejecuta

| Acción | Cómo |
|---|---|
| Uso diario | abrir `salidas/Planillas_Excel_vs_Odoo.html` y cargar solo el archivo de Odoo |
| Regenerar todas las fechas | doble clic `Actualizar.bat` (`extraer_todas.py` + `generar_app.py`) |
| Regenerar una fecha | `python generar_app.py --datos datos/planillas/<fecha>.json --solo-activa` |
| Monitor automático | `Monitorear_ABM.bat` / `Detener_Monitor_ABM.bat` |

## Mapa

| Ruta | Qué hay |
|---|---|
| `extraer_todas.py` | lee el xlsm una vez y genera un JSON por fecha |
| `extraer_planillas.py`, `extraer_diario.py`, `extraer_diario_cache.py` | extractores específicos |
| `generar_app.py` | embebe los JSON en el HTML |
| `monitorear_abm.py` | vigila el xlsm y regenera la app |
| `servidor.py`, `traer_directo.py`, `Dockerfile` | versión web (Railway): botón "Traer planillas del día" (base de pedidos + Odoo, solo lectura; credenciales por variables de entorno) |
| `datos/` | copia del xlsm, JSON por fecha, aprendidas y fecha activa |
| `salidas/` | HTML y JSON generados |
| `netlify/` | copia para publicar (no publica sola) |
| `docs/` | formato, progreso y reglas de Excel/Odoo |
| `MotorPlanillas.js`, `MotorPdfLegacy.js`, `ExtraerPlanillas.js` | lógica del lector en el navegador |

## Reglas

- No ejecutar ni modificar macros del `.xlsm`; solo lectura.
- No editar a mano `datos/planillas/`, `salidas/` ni `netlify/`: se regeneran.
- `datos/ABM_Pedidos.xlsm` es copia de trabajo; el original no se toca.
- `datos/fecha_activa.txt` define la fecha por defecto.
- Respetar las reglas de comparación del README (producto, menú, cupo, TACC, etc.): no "simplificar" el matching.
- Ignorar `_desarrollo/` y `_temporales/`.

## Verificación

- Tras regenerar, abrir el HTML y comparar una fecha conocida; confirmar que las fechas embebidas siguen estando.
- Si cambia el motor, probar los casos del README: leche fresca vs larga vida, TACC, `ES 4`.
