"""Prueba real del actualizador con la app ya compilada (la corre GitHub en Windows y en Mac).

Uso: python tests/probar_actualizacion.py <app compilada> <archivo de la Release>
La app se abre desde una carpeta con espacios y acentos, se reemplaza a sí misma y abre la nueva. Que la nueva
arrancó se sabe porque borra la anterior.
"""
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

app, archivo = (Path(x).resolve() for x in sys.argv[1:3])
mac = sys.platform == "darwin"
carpeta = Path(tempfile.mkdtemp()).resolve() / "Área de prueba"
carpeta.mkdir()
if mac:
    actual = carpeta / "RPA NY STORE.app"
    subprocess.run(["ditto", str(app), str(actual)], check=True)
    exe, nuevo = actual / "Contents/MacOS/RPA NY STORE", archivo
else:
    actual = exe = carpeta / "ConsultaEkuatia.exe"  # quien actualiza conserva el nombre viejo
    shutil.copyfile(app, actual)
    nuevo = carpeta / "descargada.exe"
    nuevo.write_bytes(archivo.read_bytes() + bytes(16))  # distinta de la actual, para reconocerla
antes = (actual.stat().st_ino, 0 if mac else actual.stat().st_size)
anterior = actual.with_name(actual.stem + ".anterior" + actual.suffix)

abierta = subprocess.Popen([str(exe)])  # como en la vida real: la app está abierta
time.sleep(12)
assert abierta.poll() is None, "la app no abre"
abierta.kill() if mac else subprocess.run(["taskkill", "/F", "/T", "/PID", str(abierta.pid)], check=True)
time.sleep(2)

r = subprocess.run([str(exe), "--instalar", str(nuevo)], timeout=90)
assert r.returncode == 0, r.returncode
ahora = (actual.stat().st_ino, 0 if mac else actual.stat().st_size)
assert ahora != antes, "no se reemplazó"
for _ in range(45):
    if not anterior.exists():
        break
    time.sleep(1)
assert not anterior.exists(), "la versión nueva no arrancó"
time.sleep(5)
if mac:
    # sin el acento de la carpeta: macOS lo guarda de otra forma y pgrep no lo encuentra
    vivos = subprocess.run(["pgrep", "-fl", "de prueba/RPA NY STORE.app"], capture_output=True, text=True).stdout
else:
    vivos = subprocess.run(["powershell", "-NoProfile", "-Command", "(Get-Process ConsultaEkuatia).MainWindowTitle"],
                           capture_output=True, text=True).stdout
print("abierta:", vivos.strip())
assert vivos.strip() and (mac or "RPA NY STORE" in vivos), "la versión nueva no quedó abierta"
print("OK")
os._exit(0)
