"""Trae las planillas de un día sin cargar archivos (botón "Traer planillas del día").

- Lado Excel: lee la base de datos de pedidos con la misma consulta que llena
  BASE DE INFORMES en ABM_Pedidos.xlsm (vista `base_pedidos`) y arma el mismo
  JSON que `extraer_todas.py`. Sólo lectura.
- Lado Odoo: lee la matriz "Lista de Productos" de cada ola (campo
  `lista_productos_html` de `stock.picking.batch`), la misma que sale en el
  PDF, y la entrega en el formato de grilla que usa `MotorPlanillas.js`.
  Sólo lectura.

Las credenciales se toman de variables de entorno (nunca van en el repo):
  PG_HOST, PG_PORT, PG_DB, PG_USER, PG_PASSWORD
  ODOO_URL, ODOO_DB, ODOO_UID, ODOO_KEY
"""
from __future__ import annotations

import json
import os
import re
import urllib.request
from datetime import date, datetime, timedelta
from decimal import Decimal
from html.parser import HTMLParser

from extraer_planillas import COLUMNAS
from extraer_todas import armar_planillas

# Mismas columnas y mismo orden que la vista `base_pedidos`. A diferencia de la
# vista, no se filtra `fecha_confirmacion_entrega IS NULL`: así también se
# pueden traer días cuyos pedidos ya se confirmaron como entregados.
SQL_BASE_PEDIDOS = """
SELECT to_char(p.fecha_entrega, 'DD/MM/YYYY') AS fecha_entrega,
       p.numero_pedido, p.observacion_pedido, p.observacion_remito,
       p2.codigo AS codigo_producto, p2.nombre_corto, p2.nombre_largo, p2.descripcion,
       tp.nombre AS tipo_producto,
       m.nombre_corto AS nombre_corto_menu, m.nombre_largo AS nombre_largo_menu,
       tm.nombre AS tipo_menu, tm.agrupador AS agrupador_tm,
       m2.nombre AS modalidad, tm.unidad_de_negocio,
       e.codigo AS codigo_establecimiento, e.descripcion AS descripcion_establecimiento,
       e.telefono, e.localidad, e.direccion,
       c.nombre AS cliente, c.razon_social,
       r.nombre AS reparto,
       pp.cupo_pedido, um.nombre AS unidad_medida_pedido,
       pp.cantidad_base_pedido, pp.cantidad_final_pedido,
       pp.ratio AS cantidad_a_entregar,
       pp.cantidad_menu, pp.cantidad_producto,
       CASE WHEN pp.redondear = true THEN 'UN'
            WHEN um.nombre = 'GRS' THEN 'KG'
            WHEN um.nombre = 'CC' THEN 'LITRO'
            ELSE um.nombre END AS unidad_medida_entrega
  FROM pedido p
  JOIN pedido_producto pp ON pp.pedido_id = p.id
  JOIN producto p2 ON p2.id = pp.producto_id
  JOIN producto_base pb ON pb.id = p2.producto_base_id
  JOIN tipo_producto tp ON tp.id = pb.tipo_producto_id
  JOIN menu m ON m.id = p.menu_id
  JOIN tipo_menu tm ON tm.id = m.tipo_menu_id
  LEFT JOIN modalidad m2 ON m2.id = m.modalidad_id
  JOIN establecimiento e ON e.id = p.establecimiento_id
  JOIN cliente c ON c.id = e.cliente_id
  JOIN reparto r ON r.id = p.reparto_id
  JOIN unidad_medida um ON um.id = pp.unidad_medida_id
 WHERE pp.a_pedir = true AND tp.nombre <> 'SEMANAL'
   AND p.fecha_entrega >= %s AND p.fecha_entrega < %s
 ORDER BY r.nombre
"""

ENCABEZADOS = list(COLUMNAS.values())   # los 31 títulos de BASE DE INFORMES, en orden


class SinConfigurar(RuntimeError):
    """Faltan variables de entorno para conectarse."""


def _env(nombre: str) -> str:
    v = os.environ.get(nombre, "").strip()
    if not v:
        raise SinConfigurar(f"Falta configurar la variable {nombre}.")
    return v


def configurado() -> dict:
    def ok(nombres):
        return all(os.environ.get(n, "").strip() for n in nombres)
    return {
        "excel": ok(["PG_HOST", "PG_DB", "PG_USER", "PG_PASSWORD"]),
        "odoo": ok(["ODOO_URL", "ODOO_DB", "ODOO_UID", "ODOO_KEY"]),
    }


# ---------------------------------------------------------------- lado Excel
def _semana(d: date) -> tuple[date, date]:
    """Lunes de la semana de `d` y lunes siguiente (el azúcar semanal se suma por semana)."""
    lunes = d - timedelta(days=d.weekday())
    return lunes, lunes + timedelta(days=7)


def planillas_excel(fecha_iso: str) -> dict | None:
    """JSON de planillas del día (mismo formato que datos/planillas/<fecha>.json)."""
    import psycopg2

    d = datetime.strptime(fecha_iso, "%Y-%m-%d").date()
    desde, hasta = _semana(d)
    con = psycopg2.connect(
        host=_env("PG_HOST"), port=int(os.environ.get("PG_PORT", "5432") or 5432),
        dbname=_env("PG_DB"), user=_env("PG_USER"), password=_env("PG_PASSWORD"),
        connect_timeout=20,
    )
    try:
        con.set_session(readonly=True, autocommit=True)
        cur = con.cursor()
        cur.execute(SQL_BASE_PEDIDOS, (desde, hasta))
        filas = cur.fetchall()
    finally:
        con.close()

    registros = []
    for fila in filas:
        reg = {}
        for titulo, valor in zip(ENCABEZADOS, fila):
            reg[titulo] = float(valor) if isinstance(valor, Decimal) else valor
        registros.append(reg)

    por_iso = armar_planillas(registros, lambda r, k: r.get(COLUMNAS[k]), "Base de pedidos (directo)")
    return por_iso.get(fecha_iso)


# ----------------------------------------------------------------- lado Odoo
def _odoo(modelo: str, metodo: str, args: list, kwargs: dict | None = None, timeout: int = 90):
    payload = {
        "jsonrpc": "2.0", "method": "call",
        "params": {
            "service": "object", "method": "execute_kw",
            "args": [_env("ODOO_DB"), int(_env("ODOO_UID")), _env("ODOO_KEY"),
                     modelo, metodo, args, kwargs or {}],
        },
    }
    req = urllib.request.Request(
        _env("ODOO_URL").rstrip("/") + "/jsonrpc",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    if data.get("error"):
        err = data["error"]
        msg = (err.get("data") or {}).get("message") or err.get("message") or "error"
        raise RuntimeError("Odoo: " + str(msg))
    return data.get("result")


class _Tablas(HTMLParser):
    """Convierte el HTML de la matriz en tablas -> filas -> celdas."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tablas: list[list[dict]] = []
        self._fila = None
        self._celda = None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self.tablas.append([])
        elif tag == "tr" and self.tablas:
            self._fila = {"clase": a.get("class") or "", "celdas": []}
            self.tablas[-1].append(self._fila)
        elif tag in ("td", "th") and self._fila is not None:
            self._celda = {"clase": a.get("class") or "", "titulo": a.get("title") or "",
                           "colspan": int(a.get("colspan") or 1), "texto": []}
            self._fila["celdas"].append(self._celda)
        elif tag == "br" and self._celda is not None:
            self._celda["texto"].append("\n")

    def handle_endtag(self, tag):
        if tag in ("td", "th"):
            self._celda = None
        elif tag == "tr":
            self._fila = None

    def handle_data(self, data):
        if self._celda is not None:
            self._celda["texto"].append(data)


def _txt(celda: dict) -> str:
    lineas = [re.sub(r"\s+", " ", t).strip() for t in "".join(celda["texto"]).split("\n")]
    return "\n".join(t for t in lineas if t)


def _num(s: str) -> float | None:
    """Números de la matriz de Odoo: '8.25', '6,600.00'."""
    s = (s or "").strip().replace(" ", "")
    if not s or s == "-":
        return None
    try:
        return float(s.replace(",", ""))
    except ValueError:
        return None


def grilla_de_matriz(html: str, reparto: str, municipio: str, fecha_iso: str, ola: str) -> list[dict]:
    """Filas de la matriz de una ola, con la misma forma que devuelve el lector del PDF."""
    p = _Tablas()
    p.feed(html or "")
    out = []
    for tabla in p.tablas:
        columnas, cabeceras = [], 0
        for fila in tabla:
            celdas = fila["celdas"]
            if not celdas:
                continue
            clases = " ".join(c["clase"] for c in celdas)
            if "uom-header" in clases and not columnas:
                # 1er renglón del encabezado: unidad de cada producto ('-' = Extra)
                columnas = [{"unidad": _txt(c), "nombre": "", "completo": "",
                             "esExtra": "extra-header" in c["clase"] or _txt(c) == "-"}
                            for c in celdas[4:]]
                cabeceras += 1
                continue
            if "producto-header" in clases:
                # 2do renglón: nombre de cada producto (visible = igual que en el PDF)
                for col, c in zip(columnas, celdas[1:]):
                    if "producto-header" in c["clase"]:
                        col["nombre"] = _txt(c).replace("\n", " ")
                        col["completo"] = re.sub(r"\s*\([^()]*\)\s*$", "", c["titulo"]).strip()
                cabeceras += 1
                continue
            if "total-row" in fila["clase"] or len(celdas) < 5 or not columnas:
                continue
            materia = _txt(celdas[0]).replace("\n", " ")
            observa = _txt(celdas[1]).replace("\n", " ")
            estable = _txt(celdas[2]).replace("\n", " ")
            cupo = _num(_txt(celdas[3]))
            if not materia or not estable or cupo is None:
                continue
            fila_out = {
                "reparto": reparto,
                "reparto_num": (re.search(r"\d+", reparto or "") or [""])[0],
                "reparto_del_pdf": reparto,
                "municipio": municipio,
                "fecha": fecha_iso,
                "establecimiento": estable,
                "menu": materia,
                "observacion": observa,
                "material": materia,
                "cupo": cupo,
                "hoja": ola,
                "columnas": [],
            }
            for col, c in zip(columnas, celdas[4:]):
                t = _txt(c)
                if not t or t == "-":
                    continue
                if col["esExtra"]:
                    # "1.00" (cantidad extra) o uno o varios "Producto: cantidad"
                    for parte in t.split("\n"):
                        m = re.match(r"^\s*(.+?)\s*:\s*([\d.,]+)\s*$", parte)
                        if m and _num(m.group(2)) is not None:
                            fila_out["columnas"].append({
                                "producto": m.group(1).strip(), "columna": m.group(1).strip(),
                                "unidad": "", "cantidad": _num(m.group(2)),
                                "cantidadEq": None, "extra": False})
                        elif _num(parte) is not None:
                            fila_out["columnas"].append({
                                "producto": "Extra", "columna": "", "unidad": "",
                                "cantidad": _num(parte), "cantidadEq": None, "extra": True})
                    continue
                eq = re.search(r"\(([\d.,\s]+)\)", t)
                v = _num(re.sub(r"\s*\([^)]*\)", "", t))
                if v is None:
                    continue
                unidad = "" if col["unidad"] == "-" else col["unidad"]
                fila_out["columnas"].append({
                    "producto": col["nombre"] + (f" ({unidad})" if unidad else ""),
                    "columna": col["nombre"],
                    "producto_completo": col["completo"],
                    "unidad": unidad,
                    "cantidad": v,
                    "cantidadEq": _num(eq.group(1)) if eq else None,
                    "extra": False,
                })
            if fila_out["columnas"]:
                out.append(fila_out)
    return out


def planillas_odoo(fecha_iso: str) -> dict:
    """Matrices de todas las olas (no canceladas) con fecha de entrega `fecha_iso`."""
    dominio = [["fecha_entrega", "=", fecha_iso], ["state", "!=", "cancel"]]
    olas = _odoo("stock.picking.batch", "search_read", [dominio],
                 {"fields": ["name", "reparto", "municipio", "state", "lista_productos_html"],
                  "order": "name",
                  # Sin idioma, Odoo arma la lista con el nombre en inglés del producto, que
                  # puede ser otro (ej. "CARNE VACUNA FETEADA..." en vez de "CARNE VACUNA PALETA FM").
                  "context": {"lang": "es_AR"}})
    grilla, nombres = [], []
    for o in olas:
        reparto = (o.get("reparto") or "").strip() or str(o.get("name") or "").split(" - ")[0].strip()
        municipio = o["municipio"][1] if o.get("municipio") else ""
        filas = grilla_de_matriz(o.get("lista_productos_html") or "", reparto, municipio,
                                 fecha_iso, str(o.get("name") or ""))
        if filas:
            nombres.append(str(o.get("name") or ""))
            grilla.extend(filas)
    return {"olas": len(olas), "olas_con_datos": len(nombres), "nombres": nombres, "grilla": grilla}
