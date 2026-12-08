"""Extrae TODAS las fechas del Excel en una sola lectura.

Genera un JSON por fecha en datos/planillas/, con el mismo formato que
extraer_planillas.py. La fuente principal es el CACHÉ de la tabla dinámica
DIARIO: contiene todos los registros de BasePedidos, sin importar los filtros
que estén puestos en la hoja. Las fechas que sólo existen en BASE DE INFORMES
se conservan. No ejecuta ni modifica el archivo.
"""
from __future__ import annotations

import json
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

from extraer_planillas import (
    BASE, COLUMNAS, COLUMNAS_PEDIDOS, FILA_ENCABEZADOS, HOJA_BASE, HOJA_PEDIDOS,
    RUTA_EXCEL, SALIDA, es_azucar_semanal, fecha_iso, fecha_txt,
    menu_desde_corto, norm, numero, texto,
)
from extraer_diario import _cupo_key
from extraer_diario_cache import get_valor, leer_cache_diario


def martes_de_iso(iso: str) -> str:
    """Devuelve el martes de la semana (lun-vie) de la fecha dada."""
    try:
        d = datetime.strptime(iso, "%Y-%m-%d").date()
    except ValueError:
        return ""
    return (d - timedelta(days=d.weekday() - 1)).strftime("%Y-%m-%d")


def main() -> None:
    wb = load_workbook(RUTA_EXCEL, read_only=True, data_only=True)

    # --- ÚNICA fuente: el caché de la tabla dinámica DIARIO.
    # No se lee BASE DE INFORMES ni se completan fechas con otras hojas.
    registros_diario = leer_cache_diario(RUTA_EXCEL)
    fechas_diario = {fecha_txt(get_valor(r, "fecha")) for r in registros_diario}

    # Volcado literal de DIARIO: filtros visibles, encabezados, unidades y
    # TODOS los registros del caché (sin importar los filtros puestos en Excel).
    if "DIARIO" in wb.sheetnames:
        cabeceras_diario = list(wb["DIARIO"].iter_rows(min_row=2, max_row=10, values_only=True))
    else:
        cabeceras_diario = []
    volcado = {
        "hoja": "DIARIO",
        "archivo": RUTA_EXCEL.name,
        "filtros_visibles": {
            "fecha_entrega": texto(cabeceras_diario[0][1]) if len(cabeceras_diario) > 0 else "",
            "reparto": texto(cabeceras_diario[1][1]) if len(cabeceras_diario) > 1 else "",
            "tipo_menu": texto(cabeceras_diario[2][1]) if len(cabeceras_diario) > 2 else "",
            "agrupador_tm": texto(cabeceras_diario[3][1]) if len(cabeceras_diario) > 3 else "",
            "razon_social": texto(cabeceras_diario[4][1]) if len(cabeceras_diario) > 4 else "",
        },
        "fila_unidades": cabeceras_diario[7] if len(cabeceras_diario) > 7 else [],
        "encabezados": cabeceras_diario[8] if len(cabeceras_diario) > 8 else [],
        "total_registros": len(registros_diario),
        "fechas": sorted(fechas_diario, key=fecha_iso),
        "repartos": sorted({texto(get_valor(r, "reparto")) for r in registros_diario}),
        "registros": registros_diario,
    }
    volcado_txt = json.dumps(volcado, ensure_ascii=False, separators=(",", ":"))
    (SALIDA.parent / "diario_completo.json").write_text(volcado_txt, encoding="utf-8")
    (BASE / "salidas" / "DIARIO_completo.json").write_text(volcado_txt, encoding="utf-8")

    wb.close()
    repartos_diario = {texto(get_valor(r, "reparto")) for r in registros_diario}
    print("DIARIO (caché completo): registros=%s fechas=%s repartos=%s" % (
        len(registros_diario), len(fechas_diario), len(repartos_diario)))

    # Todos los JSON salen exclusivamente de DIARIO.
    por_iso = armar_planillas(registros_diario, lambda r, k: get_valor(r, k), RUTA_EXCEL.name)
    SALIDA.mkdir(parents=True, exist_ok=True)
    for iso, datos in por_iso.items():
        dest = SALIDA / f"{iso}.json"
        dest.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"{iso}  planillas={datos['resumen']['planillas']}  filas={datos['resumen']['filas']}")


def armar_planillas(registros, get, nombre_excel: str) -> dict[str, dict]:
    """Arma el JSON de planillas de cada fecha a partir de registros de BasePedidos.

    `registros` puede venir del caché de DIARIO (Excel) o de la base de datos
    (misma consulta que llena BASE DE INFORMES). Devuelve {fecha_iso: datos}.
    """
    por_fecha: dict[str, list[tuple[str, dict]]] = defaultdict(list)
    razones: dict[str, set[str]] = defaultdict(set)
    azucar: dict[str, dict[tuple, dict]] = defaultdict(dict)
    cobertura: set[tuple] = set()
    meta_martes: dict[tuple, dict] = {}
    meta_base: dict[tuple, dict] = {}

    def procesar(filas_iter, get) -> None:
        for r in filas_iter:
            if not r:
                continue
            f = fecha_txt(get(r, "fecha"))
            if len(f) != 10 or f[2] != "/" or f[5] != "/":
                continue
            f_iso = fecha_iso(f)
            martes_iso = martes_de_iso(f_iso)
            producto = texto(get(r, "producto")) or texto(get(r, "prod_corto"))
            if not producto:
                continue
            rs = texto(get(r, "razon_social"))
            reparto = texto(get(r, "reparto")) or "(SIN REPARTO)"
            est = texto(get(r, "establecimiento"))
            cod = texto(get(r, "cod_est"))
            menu_corto = texto(get(r, "menu_corto"))
            tm = texto(get(r, "tipo_menu"))
            ag = texto(get(r, "agrupador"))
            cupo = numero(get(r, "cupo"))
            ident = norm(cod) or norm(est)
            es_az = es_azucar_semanal(producto)

            # Metadatos para completar las filas que vienen del pivote DIARIO.
            mk_base = (f_iso, norm(est), _cupo_key(cupo))
            if est and mk_base not in meta_base:
                meta_base[mk_base] = {
                    "pedido": texto(get(r, "pedido")),
                    "menu": tm,
                    "menu_corto": menu_corto,
                    "agrupador": ag,
                    "modalidad": texto(get(r, "modalidad")),
                    "razon_social": texto(get(r, "razon_social")),
                    "establecimiento": est,
                    "codigo_establecimiento": cod,
                    "localidad": texto(get(r, "localidad")),
                    "direccion": texto(get(r, "direccion")),
                    "observacion_pedido": texto(get(r, "obs_pedido")),
                    "observacion_remito": texto(get(r, "obs_remito")),
                    "cupo": cupo,
                    "tipo_producto": texto(get(r, "tipo_producto")),
                    "unidad": texto(get(r, "um_entrega")),
                    "reparto": reparto,
                }

            # Datos del martes para completar las filas de azúcar que sólo están
            # en PEDIDOS SIN ENTREGAR.
            if martes_iso and f_iso == martes_iso:
                mk = (martes_iso, norm(reparto), norm(est))
                if mk not in meta_martes:
                    meta_martes[mk] = {
                        "menu": tm,
                        "menu_corto": menu_corto,
                        "agrupador": ag,
                        "modalidad": texto(get(r, "modalidad")),
                        "establecimiento": est,
                        "codigo_establecimiento": cod,
                        "localidad": texto(get(r, "localidad")),
                        "direccion": texto(get(r, "direccion")),
                        "observacion_pedido": texto(get(r, "obs_pedido")),
                        "observacion_remito": texto(get(r, "obs_remito")),
                        "cupo": numero(get(r, "cupo")),
                        "tipo_producto": texto(get(r, "tipo_producto")),
                        "unidad": texto(get(r, "um_entrega")),
                    }

            if es_az and martes_iso:
                key = (norm(reparto), ident, norm(texto(get(r, "um_entrega"))))
                agg = azucar[martes_iso]
                if key not in agg:
                    obs_pedido = texto(get(r, "obs_pedido"))
                    obs_remito = texto(get(r, "obs_remito"))
                    agg[key] = {
                        "pedido": texto(get(r, "pedido")),
                        "menu": tm,
                        "menu_corto": menu_corto,
                        "agrupador": ag,
                        "modalidad": texto(get(r, "modalidad")),
                        "establecimiento": est,
                        "codigo_establecimiento": cod,
                        "localidad": texto(get(r, "localidad")),
                        "direccion": texto(get(r, "direccion")),
                        "observacion_pedido": obs_pedido,
                        "observacion_remito": obs_remito,
                        "extra": obs_pedido or obs_remito,
                        "cupo": numero(get(r, "cupo")),
                        "producto": producto,
                        "tipo_producto": texto(get(r, "tipo_producto")),
                        "unidad": texto(get(r, "um_entrega")),
                        "cantidad": 0.0,
                        "cantidad_txt": "0",
                        "_fechas": set(),
                        "_reparto": reparto,
                    }
                cant = numero(get(r, "cant_entregar"))
                if cant is not None:
                    agg[key]["cantidad"] += cant
                agg[key]["_fechas"].add(f_iso)
                cobertura.add((martes_iso, norm(reparto), ident, f_iso))
                cobertura.add((martes_iso, norm(reparto), norm(est), f_iso))
                if f_iso == martes_iso:
                    obs_pedido = texto(get(r, "obs_pedido"))
                    obs_remito = texto(get(r, "obs_remito"))
                    agg[key].update({
                        "pedido": texto(get(r, "pedido")),
                        "menu": tm,
                        "menu_corto": menu_corto,
                        "agrupador": ag,
                        "modalidad": texto(get(r, "modalidad")),
                        "establecimiento": est,
                        "codigo_establecimiento": cod,
                        "localidad": texto(get(r, "localidad")),
                        "direccion": texto(get(r, "direccion")),
                        "observacion_pedido": obs_pedido,
                        "observacion_remito": obs_remito,
                        "extra": obs_pedido or obs_remito,
                        "cupo": numero(get(r, "cupo")),
                        "producto": producto,
                        "tipo_producto": texto(get(r, "tipo_producto")),
                        "unidad": texto(get(r, "um_entrega")),
                    })

            # En el martes la fila diaria se reemplaza por la suma semanal.
            if es_az and f_iso == martes_iso:
                continue

            cant = numero(get(r, "cant_entregar"))
            obs_pedido = texto(get(r, "obs_pedido"))
            obs_remito = texto(get(r, "obs_remito"))
            fila = {
                "pedido": texto(get(r, "pedido")),
                "menu": tm,
                "menu_corto": menu_corto,
                "agrupador": ag,
                "modalidad": texto(get(r, "modalidad")),
                "establecimiento": est,
                "codigo_establecimiento": cod,
                "localidad": texto(get(r, "localidad")),
                "direccion": texto(get(r, "direccion")),
                "observacion_pedido": obs_pedido,
                "observacion_remito": obs_remito,
                "extra": obs_pedido or obs_remito,
                "cupo": numero(get(r, "cupo")),
                "producto": producto,
                "tipo_producto": texto(get(r, "tipo_producto")),
                "unidad": texto(get(r, "um_entrega")),
                "cantidad": cant,
                "cantidad_txt": "" if cant is None else f"{cant:g}",
            }
            por_fecha[f].append((reparto, fila))
            if rs:
                razones[f].add(rs)

    procesar(registros, get)

    for martes_iso, agg in azucar.items():
        f = fecha_txt(martes_iso)
        for v in agg.values():
            v["cantidad_txt"] = "" if v["cantidad"] is None else f"{v['cantidad']:g}"
            v["azucar_semanal"] = True
            v["semana_fechas"] = sorted(v.pop("_fechas", []))
            reparto = v.pop("_reparto")
            por_fecha[f].append((reparto, v))

    salida: dict[str, dict] = {}
    for f, items in sorted(por_fecha.items(), key=lambda kv: fecha_iso(kv[0])):
        iso = fecha_iso(f)
        por_reparto: dict[str, list[dict]] = defaultdict(list)
        for reparto, fila in items:
            por_reparto[reparto].append(fila)
        menus = sorted({fila["menu"] for _, fila in items if fila["menu"]})
        planes = []
        establecimientos: set[str] = set()
        total = 0
        for reparto in sorted(por_reparto):
            filas_r = por_reparto[reparto]
            total += len(filas_r)
            totales: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
            for fila in filas_r:
                establecimientos.add(norm(fila["establecimiento"]))
                if fila["cantidad"] is not None:
                    totales[fila["producto"]][fila["unidad"]] += fila["cantidad"]
            planes.append({
                "reparto": reparto,
                "hoja": reparto if reparto.startswith("R") else "R " + reparto,
                "fecha": f,
                "menus": menus,
                "filas": filas_r,
                "totales": {p: dict(u) for p, u in sorted(totales.items())},
            })
        datos = {
            "titulo": "Planillas Excel vs Odoo",
            "tipo": "excel",
            "fecha": iso,
            "fecha_txt": f,
            "generado": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "excel": nombre_excel,
            "filtros": {"razon_social": "(Todas)", "tipo_menu": "(Todas)", "agrupador": "(Todas)"},
            "razones_sociales": sorted(razones[f]),
            "resumen": {
                "planillas": len(planes),
                "establecimientos": len(establecimientos),
                "filas": total,
                "menus": menus,
            },
            "planillas": planes,
        }
        salida[iso] = datos
    return salida


if __name__ == "__main__":
    main()
