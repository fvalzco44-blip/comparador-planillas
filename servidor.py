"""Servidor web del comparador (Railway).

- `/`               -> la app (HTML generado por generar_app.py)
- `/api/estado`     -> si el botón "Traer planillas del día" está configurado
- `/api/traer?fecha=AAAA-MM-DD` -> planillas del día (base de pedidos + Odoo)

La API pide una clave de acceso (variable CLAVE_ACCESO) en el encabezado
`X-Clave`, porque la dirección web es pública y los datos no.
"""
from __future__ import annotations

import gzip
import hmac
import json
import os
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

from flask import Flask, Response, jsonify, request

import traer_directo

BASE = Path(__file__).resolve().parent


def _cargar_env_local() -> None:
    """Para probar en la PC: variables en _temporales/variables_railway.env (no va al repo)."""
    ruta = BASE / "_temporales" / "variables_railway.env"
    if not ruta.exists():
        return
    for linea in ruta.read_text(encoding="utf-8").splitlines():
        if "=" in linea and not linea.lstrip().startswith("#"):
            k, v = linea.split("=", 1)
            os.environ.setdefault(k.strip(), v.strip())


_cargar_env_local()

INDEX = Path(os.environ.get("WEB_INDEX") or "/srv/index.html")
if not INDEX.exists():
    INDEX = BASE / "_temporales" / "web" / "index.html"

app = Flask(__name__, static_folder=None)


def _json(datos, estado: int = 200) -> Response:
    cuerpo = json.dumps(datos, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    cabeceras = {"Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store"}
    if len(cuerpo) > 2048 and "gzip" in (request.headers.get("Accept-Encoding") or ""):
        cuerpo = gzip.compress(cuerpo, 5)
        cabeceras["Content-Encoding"] = "gzip"
    return Response(cuerpo, status=estado, headers=cabeceras)


def _clave_ok() -> bool:
    esperada = os.environ.get("CLAVE_ACCESO", "").strip()
    recibida = (request.headers.get("X-Clave") or "").strip()
    return bool(esperada) and hmac.compare_digest(esperada.encode(), recibida.encode())


@app.get("/")
def inicio():
    if not INDEX.exists():
        return Response("La app todavía no fue generada (generar_app.py).", status=503)
    cuerpo = INDEX.read_bytes()
    cabeceras = {"Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-cache"}
    if "gzip" in (request.headers.get("Accept-Encoding") or ""):
        cuerpo = gzip.compress(cuerpo, 5)
        cabeceras["Content-Encoding"] = "gzip"
    return Response(cuerpo, headers=cabeceras)


@app.get("/api/estado")
def estado():
    conf = traer_directo.configurado()
    conf["clave"] = bool(os.environ.get("CLAVE_ACCESO", "").strip())
    conf["listo"] = conf["clave"] and (conf["excel"] or conf["odoo"])
    return jsonify(conf)


@app.get("/api/traer")
def traer():
    if not os.environ.get("CLAVE_ACCESO", "").strip():
        return _json({"error": "El servidor no tiene configurada la clave de acceso (CLAVE_ACCESO)."}, 503)
    if not _clave_ok():
        return _json({"error": "Clave de acceso incorrecta."}, 401)
    fecha = (request.args.get("fecha") or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", fecha):
        return _json({"error": "Fecha inválida (usar AAAA-MM-DD)."}, 400)
    try:
        datetime.strptime(fecha, "%Y-%m-%d")
    except ValueError:
        return _json({"error": "Fecha inválida."}, 400)

    salida = {"fecha": fecha, "excel": None, "odoo": None, "avisos": []}
    try:
        datos = traer_directo.planillas_excel(fecha)
        if datos:
            ahora = datetime.now(timezone.utc) - timedelta(hours=3)   # hora de Argentina
            datos["generado"] = ahora.strftime("%d/%m/%Y %H:%M")
            salida["excel"] = datos
        else:
            salida["avisos"].append("No hay pedidos cargados para esa fecha.")
    except traer_directo.SinConfigurar as e:
        salida["avisos"].append("Pedidos: " + str(e))
    except Exception as e:   # noqa: BLE001 - se informa al usuario sin tumbar el pedido
        app.logger.exception("pedidos %s", fecha)
        salida["avisos"].append("No se pudieron leer los pedidos: " + type(e).__name__)

    try:
        salida["odoo"] = traer_directo.planillas_odoo(fecha)
        if not salida["odoo"]["grilla"]:
            salida["avisos"].append("Odoo no tiene olas con productos para esa fecha.")
    except traer_directo.SinConfigurar as e:
        salida["avisos"].append("Odoo: " + str(e))
    except Exception as e:   # noqa: BLE001
        app.logger.exception("odoo %s", fecha)
        salida["avisos"].append("No se pudo leer Odoo: " + type(e).__name__)

    return _json(salida)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8765")), debug=False)
