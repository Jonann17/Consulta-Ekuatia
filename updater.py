"""Actualizaciones automáticas desde las Releases de GitHub.

Al abrir la app se consulta la última Release del repositorio. Si su
versión es mayor que la instalada, se ofrece descargar el nuevo .exe;
un pequeño .bat espera a que la app se cierre, reemplaza el ejecutable
y la vuelve a abrir.
"""
from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile

from version import REPO, __version__

API = f"https://api.github.com/repos/{REPO}/releases/latest"
NOMBRE_EXE = "RPA_NY_STORE.exe"


def _tupla(v: str) -> tuple[int, ...]:
    return tuple(int(x) for x in re.findall(r"\d+", v)[:3]) or (0,)


def es_mas_nueva(remota: str, local: str = __version__) -> bool:
    return _tupla(remota) > _tupla(local)


def es_ejecutable() -> bool:
    """True solo cuando corre como app generada por PyInstaller."""
    return bool(getattr(sys, "frozen", False))


def puede_instalar() -> bool:
    """Reemplazarse sola, solo en Windows; en Mac se avisa y se descarga a mano."""
    return es_ejecutable() and os.name == "nt"


def buscar_actualizacion(timeout: int = 8) -> dict | None:
    """Devuelve {'version','notas','url','pagina'} si hay una versión nueva."""
    import requests

    r = requests.get(API, timeout=timeout, headers={"Accept": "application/vnd.github+json"})
    if r.status_code == 404:  # sin releases todavía, o repo privado
        return None
    r.raise_for_status()
    datos = r.json()
    tag = datos.get("tag_name", "")
    if not es_mas_nueva(tag):
        return None
    exe = next((a for a in datos.get("assets", []) if a.get("name", "").lower().endswith(".exe")), None)
    return {
        "version": tag.lstrip("vV"),
        "notas": (datos.get("body") or "").strip(),
        "url": exe["browser_download_url"] if exe else None,
        "pagina": datos.get("html_url"),
    }


def descargar(url: str, progreso=lambda hecho, total: None) -> str:
    import requests

    destino = os.path.join(tempfile.gettempdir(), "ConsultaEkuatia_nuevo.exe")
    with requests.get(url, stream=True, timeout=60) as r:
        r.raise_for_status()
        total = int(r.headers.get("Content-Length") or 0)
        hecho = 0
        with open(destino, "wb") as f:
            for parte in r.iter_content(256 * 1024):
                f.write(parte)
                hecho += len(parte)
                progreso(hecho, total)
    if os.path.getsize(destino) < 1_000_000:
        raise RuntimeError("La descarga parece incompleta.")
    return destino


def instalar_y_reiniciar(nuevo_exe: str):
    """Reemplaza el .exe en uso y lo reinicia. La app debe cerrarse después."""
    actual = sys.executable
    bat = os.path.join(tempfile.gettempdir(), "actualizar_consulta_ekuatia.bat")
    with open(bat, "w", encoding="mbcs" if os.name == "nt" else "utf-8") as f:
        f.write(
            "@echo off\r\n"
            f"set PID={os.getpid()}\r\n"
            ":esperar\r\n"
            'tasklist /FI "PID eq %PID%" | find "%PID%" >nul && (timeout /t 1 /nobreak >nul & goto esperar)\r\n'
            f'move /Y "{nuevo_exe}" "{actual}" >nul\r\n'
            f'start "" "{actual}"\r\n'
            'del "%~f0"\r\n'
        )
    subprocess.Popen(
        ["cmd", "/c", bat],
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0),
        close_fds=True,
    )
