"""Escribe datos_exe.txt: lo que Windows muestra en Propiedades › Detalles del .exe. Un .exe sin estos datos
le resulta más sospechoso al antivirus."""
from version import REPO, __version__

n = tuple(int(x) for x in __version__.split(".")) + (0,)
datos = {
    "CompanyName": "New York Store",
    "FileDescription": "RPA NY STORE",
    "FileVersion": __version__,
    "InternalName": "RPA_NY_STORE",
    "OriginalFilename": "RPA_NY_STORE.exe",
    "ProductName": "RPA NY STORE",
    "ProductVersion": __version__,
    "Comments": f"https://github.com/{REPO}",
}
filas = ", ".join(f"StringStruct({k!r}, {v!r})" for k, v in datos.items())
with open("datos_exe.txt", "w", encoding="utf-8") as f:
    f.write(f"VSVersionInfo(ffi=FixedFileInfo(filevers={n}, prodvers={n}, mask=0x3F, flags=0, OS=0x40004, fileType=1, "
            f"subtype=0, date=(0, 0)), kids=[StringFileInfo([StringTable('0C0A04B0', [{filas}])]), "
            "VarFileInfo([VarStruct('Translation', [0x0C0A, 1200])])])\n")
