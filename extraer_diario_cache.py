"""Lee TODA la información de la hoja DIARIO desde el caché de su tabla dinámica.

La hoja DIARIO muestra sólo los registros que dejan sus filtros (B2:B6). El
caché de la tabla dinámica, en cambio, guarda TODOS los registros de
BasePedidos: todas las fechas, repartos, menús y razones sociales.

Este módulo SOLO lee el XML dentro del .xlsm (ZIP). No ejecuta macros, no
modifica el archivo y no depende de los filtros que estén puestos en Excel.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

NUMERICOS = {
    "cupo", "cant_base", "cant_final", "cant_entregar",
    "cant_menu", "cant_producto",
}


def _rid(node: ET.Element) -> str:
    for clave, valor in node.attrib.items():
        if clave.endswith("}id"):
            return valor
    return ""


def _ruta_zip(base: str, target: str) -> str:
    target = target.lstrip("/")
    if target.startswith("xl/"):
        return target
    return "xl/" + target


def _decode(valor: str | None, compartidos: list[str]) -> object:
    if valor is None:
        return None
    if compartidos and re.fullmatch(r"-?\d+", valor):
        i = int(valor)
        if 0 <= i < len(compartidos):
            return compartidos[i]
    return valor


def leer_cache_diario(ruta: Path) -> list[dict]:
    """Devuelve todos los registros del caché de la tabla dinámica `diario`.

    Cada registro es un dict con las mismas claves que COLUMNAS, listo para
    pasar por la misma lógica que usa BASE DE INFORMES.
    """
    from extraer_planillas import COLUMNAS, norm, texto  # import diferido: evita ciclo

    with zipfile.ZipFile(ruta) as z:
        nombres = set(z.namelist())

        # 1) Tabla dinámica llamada "diario" -> cacheId.
        cache_id = None
        for nombre in sorted(n for n in nombres if re.match(r"xl/pivotTables/pivotTable\d+\.xml$", n)):
            root = ET.fromstring(z.read(nombre))
            if norm(root.get("name")) == "DIARIO":
                cache_id = root.get("cacheId")
                break
        if cache_id is None:
            return []

        # 2) cacheId -> archivo pivotCacheDefinition.
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels}
        definicion = None
        for pc in wb.findall(".//{*}pivotCache"):
            if pc.get("cacheId") == cache_id:
                definicion = _ruta_zip("xl", targets.get(_rid(pc), ""))
                break
        if not definicion or definicion not in nombres:
            return []

        # 3) Campos y sus valores compartidos.
        root = ET.fromstring(z.read(definicion))
        campos = root.findall(".//{*}cacheField")
        nombres_campos = [texto(f.get("name")) for f in campos]
        compartidos = []
        for f in campos:
            si = f.find("{*}sharedItems")
            # Incluye <s> (texto), <n> (número), <d> (fecha) y <m> (vacío).
            # Los <m> cuentan en el índice: omitirlos corría todas las columnas.
            compartidos.append([] if si is None else [x.get("v") for x in si])

        # 4) Archivo de registros indicado en las relaciones de la definición.
        rel_path = definicion.replace("pivotCache/", "pivotCache/_rels/") + ".rels"
        records = None
        if rel_path in nombres:
            rrels = ET.fromstring(z.read(rel_path))
            base_dir = definicion.rsplit("/", 1)[0]
            for r in rrels:
                if "pivotCacheRecords" in (r.get("Type") or ""):
                    destino = (r.get("Target") or "").lstrip("/")
                    records = destino if destino.startswith("xl/") else base_dir + "/" + destino
                    break
        if not records or records not in nombres:
            return []

        # 5) Decodificar todos los registros (52 mil en el ABM actual).
        salida: list[dict] = []
        with z.open(records) as fh:
            for _evento, el in ET.iterparse(fh, events=("end",)):
                if not el.tag.endswith("}r"):
                    continue
                row = {}
                for j, x in enumerate(el):
                    if j >= len(campos):
                        break
                    valor = _decode(x.get("v"), compartidos[j])
                    # Los campos numéricos pueden venir en notación científica
                    # (por ejemplo "8.2000000000000007E-3" = 8,2 g en kg).
                    if isinstance(valor, str) and campos[j].get("name") in [COLUMNAS[k] for k in NUMERICOS]:
                        try:
                            valor = float(valor)
                        except ValueError:
                            pass
                    row[campos[j].get("name")] = valor
                salida.append(row)
                el.clear()
        return salida


def get_valor(fila: dict, clave: str) -> object:
    from extraer_planillas import COLUMNAS  # import diferido: evita ciclo
    return fila.get(COLUMNAS[clave])
