"""Extrae las planillas R* del pivote DIARIO para una fecha dada.

Trabaja SIEMPRE sobre una copia de ABM_Pedidos.xlsm y en modo solo lectura.
No ejecuta ni modifica ninguna macro: reproduce el armado que hace
ImprimirTablaDinamicaRepartos leyendo la tabla BasePedidos.

Uso:
  python extraer_planillas.py --listar-fechas
  python extraer_planillas.py --fecha 2026-11-20
  python extraer_planillas.py --fecha 20/11/2026 --razon-social BROWN --tipo-menu "SAM MENU INV 5"

Por defecto se incluyen TODAS las razones sociales, menús y agrupadores.
En Odoo el campo "extra" equivale a las "observaciones" del Excel.
"""
from __future__ import annotations

import argparse
import json
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from extraer_diario_cache import get_valor, leer_cache_diario

BASE = Path(__file__).resolve().parent
RUTA_EXCEL = BASE / "datos" / "ABM_Pedidos.xlsm"
SALIDA = BASE / "datos" / "planillas"
HOJA_BASE = "BASE DE INFORMES"
HOJA_PEDIDOS = "PEDIDOS SIN ENTREGAR"
FILA_ENCABEZADOS = 3

COLUMNAS = {
    "fecha": "Fecha Entrega",
    "pedido": "Número Pedido",
    "obs_pedido": "Observación Pedido",
    "obs_remito": "Observación Remito",
    "cod_producto": "Código Producto",
    "prod_corto": "Nombre Corto Producto",
    "producto": "Nombre Largo Producto",
    "desc_producto": "Descripción Producto",
    "tipo_producto": "Tipo Producto",
    "menu_corto": "Nombre Corto Menú",
    "menu_largo": "Nombre Largo Menú",
    "tipo_menu": "Tipo Menú",
    "agrupador": "Agrupador TM",
    "modalidad": "Modalidad",
    "unidad_negocio": "Unidad de Negocio",
    "cod_est": "Código Establecimiento",
    "establecimiento": "Descripción Establecimiento",
    "telefono": "Teléfono Establecimiento",
    "localidad": "Localidad",
    "direccion": "Dirección Establecimiento",
    "cliente": "Cliente",
    "razon_social": "Razón Social",
    "reparto": "Reparto",
    "cupo": "Cupo Pedido",
    "um_pedido": "Unidad Medida Pedido",
    "cant_base": "Cantidad Base Pedido",
    "cant_final": "Cantidad Final Pedido",
    "cant_entregar": "Cantidad a Entregar",
    "cant_menu": "Cantidad Menú",
    "cant_producto": "Cantidad Producto",
    "um_entrega": "Unidad Medida Entrega",
}

# El azúcar de algunos repartos (R1, etc.) no pasa por BASE DE INFORMES: queda en
# PEDIDOS SIN ENTREGAR con el detalle diario. Se agregaba a la planilla del
# martes cuando en la semana no hay una fila equivalente en BASE.
COLUMNAS_PEDIDOS = {
    "fecha": "Fecha Entrega",
    "pedido": "Número Pedido",
    "obs_pedido": "Observación Pedido",
    "obs_remito": "Observación Remito",
    "cliente": "Cliente",
    "establecimiento": "Establecimiento",
    "reparto": "Reparto",
    "menu_corto": "Nombre Corto Menú",
    "menu_largo": "Nombre Largo Menú",
    "producto": "Producto",
    "um": "Unidad de Medida",
    "cant_entregar": "Cantidad a Entregar",
    "cupo": "Cupo Pedido",
}


def norm(txt: object) -> str:
    if txt is None:
        return ""
    s = str(txt).upper()
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip()


def fecha_txt(v: object) -> str:
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    s = str(v or "").strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        a, m, d = s.split("-")
        return f"{d}/{m}/{a}"
    return s[:10]


def fecha_iso(s: str) -> str:
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else s


def es_martes_iso(iso: str) -> bool:
    try:
        return datetime.strptime(iso, "%Y-%m-%d").weekday() == 1
    except Exception:
        return False


def semana_lun_vie_iso(iso: str) -> list[str]:
    d = datetime.strptime(iso, "%Y-%m-%d").date()
    lunes = d - __import__("datetime").timedelta(days=d.weekday())
    return [(lunes + __import__("datetime").timedelta(days=i)).strftime("%Y-%m-%d") for i in range(5)]


def es_azucar_semanal(producto: str) -> bool:
    n = norm(producto)
    return ("AZUCAR" in n) and ("1 KG" in n or "1KG" in n or "X 1 KG" in n or "X1KG" in n) and ("SIN AZUCAR" not in n)


def menu_desde_corto(menu_corto: str) -> str:
    """Resume 'DMC 2 MARTES BROWN' como 'DMC BROWN' (tipo de menú usado por la app)."""
    n = norm(menu_corto)
    if not n:
        return ""
    tokens = n.split()
    pref = tokens[0]
    if pref in ("COM", "COMEDOR"):
        pref = "COMEDOR"
    elif pref == "VIA":
        pref = "VIANDA"
    elif pref == "LCG":
        pref = "LISTO CONSUMO"
    dias = {"LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES", "SABADO", "DOMINGO",
            "VERANO", "INV", "MENU", "MODIFICADO"}
    sufix = [t for t in tokens[1:] if not t.isdigit() and t not in dias]
    return " ".join([pref] + sufix[-1:]) if sufix else pref


def numero(v: object) -> float | None:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    # Notación científica del XML del caché: 8.2000000000000007E-3 = 0,0082 kg.
    # Quitar el punto aquí convertiría 8,2e-3 en 8,2e13.
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?[eE][+-]?\d+", s):
        try:
            return float(s)
        except ValueError:
            return None
    if "," in s:                      # formato argentino: 1.234,56
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1:            # 1.234.567 como separador de miles
        s = s.replace(".", "")
    # Un único punto se respeta como decimal (8.2, 6.3, etc.).
    try:
        return float(s)
    except ValueError:
        return None


def texto(v: object) -> str:
    return "" if v is None else str(v).strip()


def pedir_fechas() -> list[str]:
    """Sólo fechas que existen en la hoja DIARIO."""
    registros = leer_cache_diario(RUTA_EXCEL)
    fechas = {fecha_txt(get_valor(r, "fecha")) for r in registros}
    return sorted(fechas, key=lambda s: fecha_iso(s))


def extraer(fecha: str, razon_social: str, tipo_menu: str, agrupador: str) -> dict:
    """Extrae una fecha usando ÚNICAMENTE el caché de la hoja DIARIO."""
    registros = leer_cache_diario(RUTA_EXCEL)

    def get(r, clave):
        return get_valor(r, clave)

    fecha = fecha_txt(fecha)
    iso_fecha = fecha_iso(fecha)
    martes = es_martes_iso(iso_fecha)
    semana_iso = set(semana_lun_vie_iso(iso_fecha)) if martes else set()
    rs_filtro = norm(razon_social)
    tm_filtro = norm(tipo_menu)
    ag_filtro = norm(agrupador)

    por_reparto: dict[str, list[dict]] = defaultdict(list)
    fechas_vistas: set[str] = set()
    menus: set[str] = set()
    razones: set[str] = set()
    azucar_semana: dict[tuple, dict] = {}
    # Datos del propio martes para completar filas de azúcar que sólo aparecen
    # en PEDIDOS SIN ENTREGAR (menú, cupo, escuela, etc.).
    menu_meta: dict[tuple, dict] = {}
    menu_meta_est: dict[tuple, dict] = {}
    menu_meta_fecha: dict[tuple, dict] = {}

    for r in registros:
        if not r:
            continue
        f = fecha_txt(get(r, "fecha"))
        f_iso = fecha_iso(f)
        reparto_row = texto(get(r, "reparto")) or "(SIN REPARTO)"
        est_row = texto(get(r, "establecimiento"))
        cod_row = texto(get(r, "cod_est"))
        menu_corto_row = texto(get(r, "menu_corto"))
        if martes and f_iso == iso_fecha:
            meta_key = (norm(reparto_row), norm(cod_row) or norm(est_row), norm(menu_corto_row))
            if meta_key not in menu_meta:
                menu_meta[meta_key] = {
                    "menu": texto(get(r, "tipo_menu")),
                    "menu_corto": menu_corto_row,
                    "agrupador": texto(get(r, "agrupador")),
                    "modalidad": texto(get(r, "modalidad")),
                    "establecimiento": est_row,
                    "codigo_establecimiento": cod_row,
                    "localidad": texto(get(r, "localidad")),
                    "direccion": texto(get(r, "direccion")),
                    "observacion_pedido": texto(get(r, "obs_pedido")),
                    "observacion_remito": texto(get(r, "obs_remito")),
                    "cupo": numero(get(r, "cupo")),
                    "tipo_producto": texto(get(r, "tipo_producto")),
                    "unidad": texto(get(r, "um_entrega")),
                }
                meta_est_key = (norm(reparto_row), norm(est_row), norm(menu_corto_row))
                if meta_est_key not in menu_meta_est:
                    menu_meta_est[meta_est_key] = menu_meta[meta_key]
                meta_fecha_key = (norm(reparto_row), norm(est_row), f_iso)
                if meta_fecha_key not in menu_meta_fecha:
                    menu_meta_fecha[meta_fecha_key] = menu_meta[meta_key]
        producto_raw = texto(get(r, "producto")) or texto(get(r, "prod_corto"))
        es_az = es_azucar_semanal(producto_raw)
        if martes and es_az and f_iso in semana_iso:
            rs = texto(get(r, "razon_social"))
            tm = texto(get(r, "tipo_menu"))
            ag = texto(get(r, "agrupador"))
            if rs_filtro and rs_filtro != "(TODAS)" and norm(rs) != rs_filtro:
                pass
            elif tm_filtro and tm_filtro != "(TODAS)" and norm(tm) != tm_filtro:
                pass
            elif ag_filtro and ag_filtro != "(TODAS)" and norm(ag) != ag_filtro:
                pass
            else:
                reparto = reparto_row
                est = est_row
                cod_est = cod_row
                menu_corto = menu_corto_row
                unidad = texto(get(r, "um_entrega"))
                key = (norm(reparto), norm(cod_est) or norm(est), norm(menu_corto), norm(tm), norm(unidad))
                cant = numero(get(r, "cant_entregar"))
                if key not in azucar_semana:
                    obs_pedido = texto(get(r, "obs_pedido"))
                    obs_remito = texto(get(r, "obs_remito"))
                    azucar_semana[key] = {
                        "pedido": texto(get(r, "pedido")),
                        "menu": tm,
                        "menu_corto": menu_corto,
                        "agrupador": ag,
                        "modalidad": texto(get(r, "modalidad")),
                        "establecimiento": est,
                        "codigo_establecimiento": cod_est,
                        "localidad": texto(get(r, "localidad")),
                        "direccion": texto(get(r, "direccion")),
                        "observacion_pedido": obs_pedido,
                        "observacion_remito": obs_remito,
                        "extra": obs_pedido or obs_remito,
                        "cupo": numero(get(r, "cupo")),
                        "producto": producto_raw,
                        "tipo_producto": texto(get(r, "tipo_producto")),
                        "unidad": unidad,
                        "cantidad": 0.0,
                        "cantidad_txt": "0",
                        "_fechas": set(),
                        "_reparto": reparto,
                    }
                if cant is not None:
                    azucar_semana[key]["cantidad"] += cant
                azucar_semana[key]["_fechas"].add(f_iso)
                # Preferir datos del martes si existen
                if f_iso == iso_fecha:
                    obs_pedido = texto(get(r, "obs_pedido"))
                    obs_remito = texto(get(r, "obs_remito"))
                    azucar_semana[key].update({
                        "pedido": texto(get(r, "pedido")),
                        "menu": tm,
                        "menu_corto": menu_corto,
                        "agrupador": ag,
                        "modalidad": texto(get(r, "modalidad")),
                        "establecimiento": est,
                        "codigo_establecimiento": cod_est,
                        "localidad": texto(get(r, "localidad")),
                        "direccion": texto(get(r, "direccion")),
                        "observacion_pedido": obs_pedido,
                        "observacion_remito": obs_remito,
                        "extra": obs_pedido or obs_remito,
                        "cupo": numero(get(r, "cupo")),
                        "producto": producto_raw,
                        "tipo_producto": texto(get(r, "tipo_producto")),
                        "unidad": unidad,
                        "_reparto": reparto,
                    })
        if f != fecha:
            continue
        rs = texto(get(r, "razon_social"))
        tm = texto(get(r, "tipo_menu"))
        ag = texto(get(r, "agrupador"))
        if rs_filtro and rs_filtro != "(TODAS)" and norm(rs) != rs_filtro:
            continue
        if tm_filtro and tm_filtro != "(TODAS)" and norm(tm) != tm_filtro:
            continue
        if ag_filtro and ag_filtro != "(TODAS)" and norm(ag) != ag_filtro:
            continue
        reparto = reparto_row
        producto = texto(get(r, "producto")) or texto(get(r, "prod_corto"))
        if not producto:
            continue
        # El azúcar semanal se inyecta agregado lun-vie más abajo; evitar duplicado del martes.
        if martes and es_azucar_semanal(producto):
            continue
        cant = numero(get(r, "cant_entregar"))
        obs_pedido = texto(get(r, "obs_pedido"))
        obs_remito = texto(get(r, "obs_remito"))
        extra = obs_pedido or obs_remito  # en Odoo se llama "extra"
        fila = {
            "pedido": texto(get(r, "pedido")),
            "menu": tm,
            "menu_corto": texto(get(r, "menu_corto")),
            "agrupador": ag,
            "modalidad": texto(get(r, "modalidad")),
            "establecimiento": texto(get(r, "establecimiento")),
            "codigo_establecimiento": texto(get(r, "cod_est")),
            "localidad": texto(get(r, "localidad")),
            "direccion": texto(get(r, "direccion")),
            "observacion_pedido": obs_pedido,
            "observacion_remito": obs_remito,
            "extra": extra,
            "cupo": numero(get(r, "cupo")),
            "producto": producto,
            "tipo_producto": texto(get(r, "tipo_producto")),
            "unidad": texto(get(r, "um_entrega")),
            "cantidad": cant,
            "cantidad_txt": "" if cant is None else f"{cant:g}",
        }
        por_reparto[reparto].append(fila)
        fechas_vistas.add(f)
        if tm:
            menus.add(tm)
        if rs:
            razones.add(rs)

    # El azúcar semanal ya viene completo del caché de DIARIO.

    if martes and azucar_semana:
        for v in azucar_semana.values():
            reparto = v.pop("_reparto")
            fechas_usadas = sorted(v.pop("_fechas", []))
            cant = v.get("cantidad")
            v["cantidad_txt"] = "" if cant is None else f"{cant:g}"
            v["azucar_semanal"] = True
            v["semana_fechas"] = fechas_usadas
            por_reparto[reparto].append(v)
            if v.get("menu"):
                menus.add(v["menu"])
            rs_v = None
            # no tenemos rs directa aquí; ya fue filtrada. mantener consistencia mínima.

    planillas = []
    total_filas = 0
    establecimientos: set[str] = set()
    for reparto in sorted(por_reparto):
        filas_r = por_reparto[reparto]
        total_filas += len(filas_r)
        for f in filas_r:
            establecimientos.add(norm(f["establecimiento"]))
        totales: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
        for f in filas_r:
            if f["cantidad"] is not None:
                totales[f["producto"]][f["unidad"]] += f["cantidad"]
        planillas.append({
            "reparto": reparto,
            "hoja": reparto if re.match(r"^R", reparto) else "R " + reparto,
            "fecha": fecha,
            "menus": sorted(menus),
            "filas": filas_r,
            "totales": {p: dict(u) for p, u in sorted(totales.items())},
        })

    iso = fecha_iso(fecha)
    return {
        "titulo": "Planillas Excel vs Odoo",
        "tipo": "excel",
        "fecha": iso,
        "fecha_txt": fecha,
        "generado": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "excel": RUTA_EXCEL.name,
        "filtros": {
            "razon_social": razon_social,
            "tipo_menu": tipo_menu,
            "agrupador": agrupador,
        },
        "razones_sociales": sorted(razones),
        "resumen": {
            "planillas": len(planillas),
            "establecimientos": len(establecimientos),
            "filas": total_filas,
            "menus": sorted(menus),
        },
        "planillas": planillas,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--fecha", help="Fecha a extraer (AAAA-MM-DD o DD/MM/AAAA)")
    ap.add_argument("--razon-social", default="(Todas)")
    ap.add_argument("--tipo-menu", default="(Todas)")
    ap.add_argument("--agrupador", default="(Todas)")
    ap.add_argument("--salida", help="Ruta del JSON (por defecto datos/planillas/<fecha>.json)")
    ap.add_argument("--listar-fechas", action="store_true")
    args = ap.parse_args()

    if not RUTA_EXCEL.exists():
        raise SystemExit(f"No existe el Excel: {RUTA_EXCEL}")

    if args.listar_fechas:
        for f in pedir_fechas():
            print(f)
        return

    if not args.fecha:
        raise SystemExit("Indicá --fecha o usá --listar-fechas")

    datos = extraer(args.fecha, args.razon_social, args.tipo_menu, args.agrupador)
    if not datos["planillas"]:
        raise SystemExit(f"No hay datos para {datos['fecha_txt']} con esos filtros")

    SALIDA.mkdir(parents=True, exist_ok=True)
    dest = Path(args.salida) if args.salida else SALIDA / f"{datos['fecha']}.json"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    r = datos["resumen"]
    print(f"OK: {dest}")
    print(f"  fecha={datos['fecha_txt']}  planillas={r['planillas']}  "
          f"establecimientos={r['establecimientos']}  filas={r['filas']}")
    print("  menús:", ", ".join(r["menus"]) or "(ninguno)")


if __name__ == "__main__":
    main()
