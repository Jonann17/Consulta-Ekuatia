"""Actualizaciones automáticas desde las Releases de GitHub.

Al abrir la app se consulta la última Release del repositorio. Si su versión es mayor que la instalada, se
ofrece descargarla. Para instalarla, la app en uso se renombra (Windows y macOS lo permiten aunque esté
abierta), la nueva queda en su lugar con el mismo nombre y se abre. Si algo falla, vuelve la anterior.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from version import REPO, __version__

API = f"https://api.github.com/repos/{REPO}/releases/latest"
MAC = sys.platform == "darwin"
FINAL = "_mac.zip" if MAC else ".exe"  # archivo de la Release para este sistema


def _tupla(v: str) -> tuple[int, ...]:
    return tuple(int(x) for x in re.findall(r"\d+", v)[:3]) or (0,)


def es_mas_nueva(remota: str, local: str = __version__) -> bool:
    return _tupla(remota) > _tupla(local)


def es_ejecutable() -> bool:
    """True solo cuando corre como app generada por PyInstaller."""
    return bool(getattr(sys, "frozen", False))


def _instalada() -> Path:
    """Lo que hay que reemplazar: el .exe, o el paquete .app en Mac."""
    exe = Path(sys.executable).resolve()
    return exe.parents[2] if MAC else exe


def puede_instalar() -> bool:
    if not es_ejecutable() or not (MAC or os.name == "nt"):
        return False
    ruta = _instalada()
    # abierta desde Descargas, macOS la ejecuta en una copia de solo lectura: hay que pasarla a Aplicaciones
    return os.access(ruta.parent, os.W_OK) and (not MAC or (ruta.suffix == ".app" and "AppTranslocation" not in str(ruta)))


def buscar_actualizacion(timeout: int = 8) -> dict | None:
    """Devuelve {'version','notas','url','sha256','pagina'} si hay una versión nueva."""
    import requests

    r = requests.get(API, timeout=timeout, headers={"Accept": "application/vnd.github+json"})
    if r.status_code == 404:  # sin releases todavía, o repo privado
        return None
    r.raise_for_status()
    datos = r.json()
    tag = datos.get("tag_name", "")
    if not es_mas_nueva(tag):
        return None
    archivo = next((a for a in datos.get("assets", []) if a.get("name", "").lower().endswith(FINAL)), None) or {}
    huella = archivo.get("digest") or ""
    return {
        "version": tag.lstrip("vV"),
        "notas": (datos.get("body") or "").strip(),
        "url": archivo.get("browser_download_url"),
        "sha256": huella[7:] if huella.startswith("sha256:") else "",
        "pagina": datos.get("html_url"),
    }


def descargar(url: str, progreso=lambda hecho, total: None, sha256: str = "") -> str:
    import requests

    destino = os.path.join(tempfile.mkdtemp(prefix="rpa_ny_store_"), "nueva" + (".zip" if MAC else ".exe"))
    suma = hashlib.sha256()
    with requests.get(url, stream=True, timeout=60) as r:
        r.raise_for_status()
        total = int(r.headers.get("Content-Length") or 0)
        hecho = 0
        with open(destino, "wb") as f:
            for parte in r.iter_content(256 * 1024):
                f.write(parte)
                suma.update(parte)
                hecho += len(parte)
                progreso(hecho, total)
    if hecho < 1_000_000 or (total and hecho != total) or (sha256 and suma.hexdigest() != sha256):
        raise RuntimeError("La descarga llegó incompleta. Prueba otra vez.")
    return destino


def _renombrar(origen: Path, destino: Path):
    """El antivirus puede tener el archivo tomado un momento: se insiste unos segundos."""
    for intento in range(20):
        try:
            os.rename(origen, destino)
            return
        except PermissionError:
            if intento == 19:
                raise
            time.sleep(0.5)


def _borrar(ruta: Path):
    if ruta.is_dir():
        shutil.rmtree(ruta, ignore_errors=True)
    else:
        try:
            ruta.unlink(missing_ok=True)
        except OSError:
            pass


def reemplazar(descargado: str, actual: Path):
    """Pone la versión descargada en lugar de la actual. Si falla, la actual queda como estaba."""
    nueva, vieja = (actual.with_name(actual.stem + s + actual.suffix) for s in (".nueva", ".anterior"))
    _borrar(nueva)
    _borrar(vieja)
    if vieja.exists():
        raise RuntimeError(f"No pude borrar {vieja}. Cierra las otras ventanas de la app y prueba otra vez.")
    try:
        if MAC:
            carpeta = Path(tempfile.mkdtemp(prefix="rpa_ny_store_"))
            subprocess.run(["ditto", "-x", "-k", descargado, str(carpeta)], check=True)
            shutil.move(str(next(carpeta.glob("*.app"))), nueva)
        else:
            shutil.copyfile(descargado, nueva)
        _renombrar(actual, vieja)
        try:
            _renombrar(nueva, actual)
        except OSError:
            _renombrar(vieja, actual)
            raise
    except Exception:
        _borrar(nueva)
        raise
    if "rpa_ny_store_" in descargado:  # la carpeta temporal que creó descargar()
        shutil.rmtree(os.path.dirname(descargado), ignore_errors=True)


def abrir(ruta: Path):
    if MAC:
        subprocess.Popen(["open", "-n", str(ruta)])
        return
    # sin esto, la nueva hereda las variables de PyInstaller y usa los archivos temporales de la anterior
    entorno = {k: v for k, v in os.environ.items() if not k.upper().startswith(("_PYI", "_MEIPASS"))}
    entorno["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    subprocess.Popen([str(ruta)], env=entorno, cwd=str(ruta.parent), close_fds=True)


def instalar_y_reiniciar(descargado: str):
    """Reemplaza la app en uso y abre la nueva. Esta debe cerrarse después."""
    ruta = _instalada()
    reemplazar(descargado, ruta)
    abrir(ruta)


def limpiar():
    """Borra la versión anterior cuando termina de cerrarse. Se llama al abrir la app."""
    ruta = _instalada()
    vieja = ruta.with_name(ruta.stem + ".anterior" + ruta.suffix)
    for _ in range(30):
        _borrar(vieja)
        if not vieja.exists():
            return
        time.sleep(1)
