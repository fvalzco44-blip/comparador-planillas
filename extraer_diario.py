"""Lee la hoja DIARIO (pivote con filtros) y la usa como fuente preferente.

El pivote DIARIO es donde se plasman los cambios cuando se aprieta su botón
"Actualizar" en Excel. Este módulo SOLO lee celdas: no ejecuta macros ni
modifica el archivo. Lo que hace es superponer esas filas sobre las planillas
que ya se extraen de BASE DE INFORMES, para no perder las demás fechas.
"""
from __future__ import annotations

from collections import defaultdict

from extraer_planillas import (
    es_azucar_semanal, fecha_iso, fecha_txt, menu_desde_corto, norm, numero, texto,
)

HOJA_DIARIO = "DIARIO"


def _cupo_key(cupo):
    try:
        return round(float(cupo), 3)
    except (TypeError, ValueError):
        return None


def _agrupador(menu_corto: str) -> str:
    n = norm(menu_corto)
    if not n:
        return ""
    pref = n.split()[0]
    if pref == "COM":
        return "COMEDOR"
    if pref == "VIA":
        return "VIANDA"
    return pref


def leer_diario(wb, meta_base=None) -> dict | None:
    """Devuelve {'fecha', 'fecha_iso', 'reparto_filtro', 'por_reparto'} o None."""
    if HOJA_DIARIO not in wb.sheetnames:
        return None
    filas = list(wb[HOJA_DIARIO].iter_rows(values_only=True))
    if len(filas) < 11:
        return None

    def cel(r, c):
        return r[c] if c is not None and c < len(r) else None

    fecha = fecha_txt(cel(filas[1], 1))
    if len(fecha) != 10 or fecha[2] != "/" or fecha[5] != "/":
        return None
    iso = fecha_iso(fecha)
    reparto_filtro = texto(cel(filas[2], 1)) or "(Todas)"
    cabeceras = [texto(x) for x in filas[9]]
    unidades = [texto(x) for x in filas[8]] if len(filas) > 8 else []
    if not cabeceras or norm(cabeceras[0]) != "NOMBRE CORTO MENU":
        return None

    productos = []
    for i in range(4, len(cabeceras)):
        nombre = cabeceras[i]
        if not nombre or norm(nombre) == "TOTAL GENERAL":
            continue
        um = unidades[i] if i < len(unidades) else ""
        productos.append((i, nombre, um or "UN"))
    if not productos:
        return None

    meta_base = meta_base or {}
    por_reparto: dict[str, list[dict]] = defaultdict(list)

    for r in filas[10:]:
        menu_corto = texto(cel(r, 0))
        if not menu_corto or norm(menu_corto) in ("TOTAL GENERAL", "(EN BLANCO)"):
            continue
        est = texto(cel(r, 2))
        if not est:
            continue
        cupo = numero(cel(r, 3))
        obs = texto(cel(r, 1))
        if norm(obs) == "(EN BLANCO)":
            obs = ""

        meta = meta_base.get((iso, norm(est), _cupo_key(cupo))) or \
            meta_base.get((iso, norm(est), None)) or {}
        reparto = meta.get("reparto")
        if not reparto or reparto == "(Todas)" or \
                (reparto_filtro and reparto_filtro != "(Todas)"):
            reparto = reparto_filtro
        reparto = reparto or "(SIN REPARTO)"

        menu = menu_desde_corto(menu_corto)
        ag = _agrupador(menu_corto)
        for i, producto, um in productos:
            cant = numero(cel(r, i))
            if cant is None or cant == 0:
                continue
            if es_azucar_semanal(producto):
                # El azúcar de los martes se calcula lun-vie desde BASE/PEDIDOS.
                continue
            fila = {
                "pedido": meta.get("pedido", ""),
                "menu": menu,
                "menu_corto": menu_corto,
                "agrupador": ag,
                "modalidad": meta.get("modalidad", ""),
                "establecimiento": est,
                "codigo_establecimiento": meta.get("codigo_establecimiento", ""),
                "localidad": meta.get("localidad", ""),
                "direccion": meta.get("direccion", ""),
                "observacion_pedido": obs,
                "observacion_remito": "",
                "extra": obs,
                "cupo": cupo,
                "producto": producto,
                "tipo_producto": meta.get("tipo_producto", ""),
                "unidad": um,
                "cantidad": cant,
                "cantidad_txt": "" if cant is None else f"{cant:g}",
                "_origen": "DIARIO",
            }
            por_reparto[reparto].append(fila)

    return {
        "fecha": fecha,
        "fecha_iso": iso,
        "reparto_filtro": reparto_filtro,
        "por_reparto": dict(por_reparto),
        "filas": sum(len(v) for v in por_reparto.values()),
    }


def aplicar_diario(por_fecha: dict, diario: dict | None) -> bool:
    """Reemplaza las filas del reparto cubierto por DIARIO; conserva azúcar semanal."""
    if not diario:
        return False
    fecha = diario["fecha"]
    if fecha not in por_fecha:
        return False
    cubiertos = set(diario["por_reparto"])
    if not cubiertos:
        return False

    nuevos = []
    for reparto, fila in por_fecha[fecha]:
        if reparto in cubiertos and not fila.get("azucar_semanal"):
            continue
        nuevos.append((reparto, fila))
    for reparto, filas in diario["por_reparto"].items():
        for fila in filas:
            nuevos.append((reparto, fila))
    por_fecha[fecha] = nuevos
    return True
