"""Vigila ABM_Pedidos.xlsm y regenera la app automáticamente cuando cambia.

No ejecuta ni modifica macros. Solo:
  1) espera a que el archivo deje de cambiar,
  2) lo copia a datos/ABM_Pedidos.xlsm,
  3) corre extraer_todas.py,
  4) corre generar_app.py,
  5) actualiza netlify/index.html (sin publicar).

Uso:
  python monitorear_abm.py                 # queda corriendo
  python monitorear_abm.py --una-vez       # revisa una sola vez y sale
  python monitorear_abm.py --intervalo 10  # poll cada 10 segundos
"""
from __future__ import annotations

import argparse
import ctypes
import hashlib
import os
import shutil
import subprocess
import sys
import time
from ctypes import wintypes
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
ORIGEN = Path(r"C:\Users\franc\OneDrive\Desktop\rd14\ABM_Pedidos.xlsm")
DESTINO = BASE / "datos" / "ABM_Pedidos.xlsm"
PLANILLA_DEFECTO = BASE / "datos" / "planillas" / "2026-12-01.json"
SALIDA = BASE / "salidas" / "Planillas_Excel_vs_Odoo.html"
NETLIFY = BASE / "netlify" / "index.html"
LOG = BASE / "monitoreo_abm.log"
PID_FILE = BASE / "monitoreo_abm.pid"


def log(msg: str) -> None:
    linea = "[%s] %s" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg)
    print(linea, flush=True)
    try:
        with LOG.open("a", encoding="utf-8") as f:
            f.write(linea + "\n")
    except OSError:
        pass


def firma(p: Path) -> tuple[int, int]:
    st = p.stat()
    return st.st_size, st.st_mtime_ns


def _crear_handle(ruta: Path, acceso: int, creacion: int) -> int:
    k32 = ctypes.windll.kernel32
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD,
                                wintypes.HANDLE]
    k32.CreateFileW.restype = wintypes.HANDLE
    compartir = 0x1 | 0x2 | 0x4  # FILE_SHARE_READ | WRITE | DELETE
    h = k32.CreateFileW(str(ruta), acceso, compartir, None, creacion,
                        0x80, None)  # FILE_ATTRIBUTE_NORMAL
    if h == wintypes.HANDLE(-1).value:
        raise OSError(ctypes.get_last_error(), "No se pudo abrir %s" % ruta)
    return h


def _configurar_io() -> None:
    k32 = ctypes.windll.kernel32
    k32.ReadFile.argtypes = [wintypes.HANDLE, wintypes.LPVOID, wintypes.DWORD,
                             ctypes.POINTER(wintypes.DWORD), wintypes.LPVOID]
    k32.WriteFile.argtypes = [wintypes.HANDLE, wintypes.LPCVOID, wintypes.DWORD,
                              ctypes.POINTER(wintypes.DWORD), wintypes.LPVOID]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]


def iter_bloques(ruta: Path, tam: int = 1024 * 1024):
    """Lee el archivo con uso compartido (funciona aunque Excel lo tenga abierto)."""
    _configurar_io()
    k32 = ctypes.windll.kernel32
    h = _crear_handle(ruta, 0x80000000, 3)  # GENERIC_READ, OPEN_EXISTING
    buf = ctypes.create_string_buffer(tam)
    leidos = wintypes.DWORD(0)
    try:
        while True:
            if not k32.ReadFile(h, buf, tam, ctypes.byref(leidos), None):
                raise OSError(ctypes.get_last_error(), "Error leyendo %s" % ruta)
            if leidos.value == 0:
                break
            yield buf.raw[:leidos.value]
    finally:
        k32.CloseHandle(h)


def hash_archivo(p: Path) -> str:
    h = hashlib.sha256()
    for bloque in iter_bloques(p):
        h.update(bloque)
    return h.hexdigest()


def esperar_estable(p: Path, intentos: int = 12, espera: float = 1.0) -> bool:
    """Espera a que tamaño y fecha queden quietos (Excel terminó de guardar)."""
    anterior = None
    for _ in range(intentos):
        try:
            actual = firma(p)
            if anterior == actual and actual[0] > 0:
                return True
            anterior = actual
        except OSError:
            anterior = None
        time.sleep(espera)
    return False


def copiar_abm_abierto(origen: Path, destino: Path) -> None:
    """Copia el ABM aunque Excel lo tenga abierto (lectura con uso compartido)."""
    _configurar_io()
    k32 = ctypes.windll.kernel32
    h = _crear_handle(destino, 0x40000000, 2)  # GENERIC_WRITE, CREATE_ALWAYS
    escritos = wintypes.DWORD(0)
    try:
        for bloque in iter_bloques(origen):
            if not k32.WriteFile(h, bloque, len(bloque), ctypes.byref(escritos), None):
                raise OSError(ctypes.get_last_error(), "Error escribiendo la copia")
            if escritos.value != len(bloque):
                raise OSError("Copia incompleta del ABM")
    finally:
        k32.CloseHandle(h)


def copiar_y_regenerar(origen: Path, destino: Path) -> bool:
    if not esperar_estable(origen):
        log("El ABM sigue cambiando; lo reintento en el próximo ciclo.")
        return False
    try:
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            copiar_abm_abierto(origen, destino)
        except (OSError, AttributeError):
            shutil.copy2(origen, destino)  # respaldo fuera de Windows
        log("ABM copiado a datos/ABM_Pedidos.xlsm")
    except OSError as e:
        log("No pude copiar el ABM: %s" % e)
        return False

    pasos = [
        [sys.executable, str(BASE / "extraer_todas.py")],
        [sys.executable, str(BASE / "generar_app.py"),
         "--datos", "datos/planillas/2026-12-01.json"],
    ]
    for cmd in pasos:
        log("Ejecutando: " + " ".join(cmd))
        try:
            r = subprocess.run(cmd, cwd=BASE, capture_output=True, text=True)
        except OSError as e:
            log("ERROR al ejecutar: %s" % e)
            return False
        if r.returncode != 0:
            log("ERROR: %s" % (r.stderr.strip() or r.stdout.strip() or "código %s" % r.returncode))
            return False
        if r.stdout.strip():
            log(r.stdout.strip())

    try:
        NETLIFY.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(SALIDA, NETLIFY)
        completo = BASE / "salidas" / "DIARIO_completo.json"
        if completo.exists():
            shutil.copy2(completo, NETLIFY.parent / "DIARIO_completo.json")
        log("netlify/index.html actualizado (sin publicar)")
    except OSError as e:
        log("No pude actualizar netlify/index.html: %s" % e)

    log("LISTO: la app ya usa el ABM actualizado.")
    return True


def main() -> int:
    ap = argparse.ArgumentParser(description="Regenera la app cuando cambia el ABM.")
    ap.add_argument("--origen", type=Path, default=ORIGEN)
    ap.add_argument("--intervalo", type=float, default=5.0)
    ap.add_argument("--una-vez", action="store_true", help="revisa una vez y sale")
    args = ap.parse_args()

    origen = args.origen
    try:
        PID_FILE.write_text(str(os.getpid()), encoding="utf-8")
    except OSError:
        pass

    ultima = None
    if origen.exists():
        ultima = firma(origen)
        sincronizado = False
        try:
            sincronizado = DESTINO.exists() and hash_archivo(DESTINO) == hash_archivo(origen)
        except OSError:
            sincronizado = False
        if not sincronizado:
            log("El ABM de la app está distinto al original: sincronizando al iniciar…")
            if copiar_y_regenerar(origen, DESTINO):
                ultima = firma(origen)
    else:
        log("No existe el ABM: %s" % origen)
        log("Esperando a que aparezca…")

    if args.una_vez:
        log("Revisión única terminada.")
        return 0

    log("Monitoreando %s cada %g s" % (origen, args.intervalo))
    log("Log: %s" % LOG.name)
    while True:
        time.sleep(args.intervalo)
        if not origen.exists():
            if ultima is not None:
                log("El ABM desapareció; esperando a que vuelva.")
                ultima = None
            continue
        try:
            actual = firma(origen)
        except OSError:
            continue
        if ultima is None:
            ultima = actual
            log("ABM disponible otra vez.")
            continue
        if actual == ultima:
            continue
        log("Cambio detectado en el ABM.")
        if copiar_y_regenerar(origen, DESTINO):
            ultima = firma(origen)
        else:
            ultima = None


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    finally:
        try:
            PID_FILE.unlink(missing_ok=True)
        except OSError:
            pass
