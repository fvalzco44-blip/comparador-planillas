"""Genera la app HTML autocontenida con las planillas extraídas."""
from __future__ import annotations

import argparse
import json
import re
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
PLANTILLA = BASE / "Plantilla.html"
MOTOR_PDF = BASE / "MotorPdfLegacy.js"
MOTOR = BASE / "MotorPlanillas.js"
XLSX = BASE / "xlsx.full.min.js"
EXTRACTOR = BASE / "ExtraerPlanillas.js"
TODAS = BASE / "datos" / "planillas"
SALIDAS = BASE / "salidas"


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--datos", help="JSON de planillas (por defecto el más reciente en datos/planillas)")
    ap.add_argument("--salida", help="Ruta del HTML generado")
    ap.add_argument("--url", default="", help="URL de actualizaciones (opcional)")
    ap.add_argument("--solo-activa", action="store_true",
                    help="Embeber sólo la fecha activa (por defecto se embeben todas)")
    ap.add_argument("--sin-datos", action="store_true",
                    help="Si no hay JSON, generar la app vacía (para publicar en la web)")
    args = ap.parse_args()

    ruta_datos = Path(args.datos) if args.datos else None
    if ruta_datos is None:
        candidatos = sorted(TODAS.glob("*.json"))
        if not candidatos and not args.sin_datos:
            raise SystemExit("No hay JSON de planillas. Ejecutá extraer_planillas.py primero.")
        # Descartamos fechas de prueba con poquísimas filas (por ejemplo 12/12).
        utiles = []
        for ruta in candidatos:
            try:
                d = json.loads(ruta.read_text(encoding="utf-8"))
            except (ValueError, OSError):
                continue
            if (d.get("resumen") or {}).get("filas", 0) >= 100:
                utiles.append(ruta)
        ruta_datos = (utiles or candidatos)[-1] if candidatos else None

    if ruta_datos is None:
        # Versión web sin fechas embebidas: el Excel se lee desde el navegador.
        datos = {
            "titulo": "Planillas Excel vs Odoo", "tipo": "excel", "fecha": "", "fecha_txt": "",
            "generado": "", "excel": "",
            "filtros": {"razon_social": "(Todas)", "tipo_menu": "(Todas)", "agrupador": "(Todas)"},
            "razones_sociales": [],
            "resumen": {"planillas": 0, "establecimientos": 0, "filas": 0, "menus": []},
            "planillas": [],
        }
    else:
        datos = json.loads(ruta_datos.read_text(encoding="utf-8"))
    datos_json = json.dumps(datos, ensure_ascii=False, separators=(",", ":"))
    datos_json = datos_json.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")

    if ruta_datos is None:
        archivos = []
    else:
        archivos = [ruta_datos] if args.solo_activa else sorted(TODAS.glob("*.json"))
    todas = {}
    for ruta in archivos:
        d = json.loads(ruta.read_text(encoding="utf-8"))
        todas[d.get("fecha") or ruta.stem] = d
    todas_json = json.dumps(todas, ensure_ascii=False, separators=(",", ":"))
    todas_json = todas_json.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")

    motor = (
        MOTOR_PDF.read_text(encoding="utf-8") + "\n" +
        MOTOR.read_text(encoding="utf-8") + "\n" +
        "window.MotorPlanillas.iniciar();\n"
    )
    version = datetime.now().strftime("%Y-%m-%d %H:%M")

    def js_seguro(ruta: Path) -> str:
        # Sólo neutralizamos "</script" para no romper regex o literales del JS.
        txt = ruta.read_text(encoding="utf-8")
        return re.sub(r"</(?=script)", lambda m: "<\\/", txt, flags=re.IGNORECASE)

    aprendidas = {}
    aprendidas_path = BASE / "datos" / "aprendidas.json"
    if aprendidas_path.exists():
        try:
            aprendidas = json.loads(aprendidas_path.read_text(encoding="utf-8")) or {}
        except Exception:
            aprendidas = {}
    aprendidas_json = json.dumps(aprendidas, ensure_ascii=False, separators=(",", ":"))
    aprendidas_json = aprendidas_json.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")

    html = PLANTILLA.read_text(encoding="utf-8")
    html = html.replace("__TODAS__", todas_json)
    html = html.replace("__DATOS__", datos_json)
    html = html.replace("__APRENDIDAS__", aprendidas_json)
    html = html.replace("__VERSION__", version)
    html = html.replace("__UPDATE_URL__", args.url)
    html = html.replace("__XLSX__", js_seguro(XLSX))
    html = html.replace("__EXTRACTOR__", js_seguro(EXTRACTOR))
    html = html.replace("__MOTOR__", motor)

    SALIDAS.mkdir(parents=True, exist_ok=True)
    dest = Path(args.salida) if args.salida else SALIDAS / "Planillas_Excel_vs_Odoo.html"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(html, encoding="utf-8")

    (SALIDAS / "version.json").write_text(
        json.dumps({"version": version}, ensure_ascii=False), encoding="utf-8"
    )
    (SALIDAS / "version.js").write_text(
        "window.PLANILLAS_VERSION=" + json.dumps(version) + ";\n", encoding="utf-8"
    )
    (BASE / "datos" / "fecha_activa.txt").write_text(datos.get("fecha", ""), encoding="utf-8")
    print(f"OK: {dest} ({len(html)} chars)  datos={ruta_datos.name if ruta_datos else '(sin datos)'}  "
          f"fechas_embebidas={len(todas)}  version={version}")


if __name__ == "__main__":
    main()
