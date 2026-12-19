"""Lógica del buscador de facturas SIFEN / e-Kuatia (sin interfaz gráfica).

Lee CDCs desde un CSV, obtiene el XML de cada factura electrónica
(desde el web service de SIFEN con el certificado de la empresa, o desde
una carpeta de XML ya descargados) y arma un Excel con los ítems.
"""
from __future__ import annotations

import csv
import os
import re
import tempfile
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from html import unescape
from pathlib import Path
from typing import Callable, Iterable

CDC_RE = re.compile(r"\b\d{44}\b")

SIFEN_URLS = {
    "Producción": "https://sifen.set.gov.py/de/ws/consultas/consulta.wsdl",
    "Test": "https://sifen-test.set.gov.py/de/ws/consultas/consulta.wsdl",
}


# --------------------------------------------------------------------- CSV
def leer_cdcs(ruta_csv: str) -> list[str]:
    """Devuelve los CDC (44 dígitos) del CSV, en orden y sin repetir.

    No depende del nombre de la columna: busca cualquier número de 44
    dígitos en cualquier celda, así funciona con el CSV de Marangatu.
    """
    raw = Path(ruta_csv).read_bytes()
    for enc in ("utf-8-sig", "latin-1"):
        try:
            texto = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialecto = csv.Sniffer().sniff(texto[:5000], delimiters=",;\t|")
    except csv.Error:
        dialecto = csv.excel
    vistos: dict[str, None] = {}
    for fila in csv.reader(texto.splitlines(), dialecto):
        for celda in fila:
            limpio = re.sub(r"[\s\"'=]", "", celda)
            for cdc in CDC_RE.findall(limpio):
                vistos.setdefault(cdc, None)
    return list(vistos)


# --------------------------------------------------------------------- XML
def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _buscar(nodo, nombre):
    if nodo is None:
        return None
    for el in nodo.iter():
        if _local(el.tag) == nombre:
            return el
    return None


def _texto(nodo, *ruta, default=""):
    actual = nodo
    for nombre in ruta:
        actual = _buscar(actual, nombre)
        if actual is None:
            return default
    return (actual.text or "").strip()


def _num(valor: str):
    if valor in ("", None):
        return None
    try:
        f = float(valor)
        return int(f) if f.is_integer() else f
    except ValueError:
        return valor


@dataclass
class Factura:
    cdc: str
    numero: str = ""
    fecha: str = ""
    ruc_cliente: str = ""
    cliente: str = ""
    total: object = None
    items: list[dict] = field(default_factory=list)


def parsear_de(xml_de: str | ET.Element, cdc: str = "") -> Factura:
    """Interpreta el XML de un Documento Electrónico (rDE/DE) de SIFEN."""
    raiz = ET.fromstring(xml_de) if isinstance(xml_de, str) else xml_de
    de = _buscar(raiz, "DE") or raiz
    cdc = de.get("Id") or cdc
    timb = _buscar(de, "gTimb")
    numero = "-".join(
        x for x in (_texto(timb, "dEst"), _texto(timb, "dPunExp"), _texto(timb, "dNumDoc")) if x
    )
    rec = _buscar(de, "gDatRec")
    ruc = _texto(rec, "dRucRec")
    dv = _texto(rec, "dDVRec")
    fac = Factura(
        cdc=cdc,
        numero=numero,
        fecha=_texto(de, "gDatGralOpe", "dFeEmiDE"),
        ruc_cliente=f"{ruc}-{dv}" if ruc and dv else (ruc or _texto(rec, "dNumIDRec")),
        cliente=_texto(rec, "dNomRec"),
        total=_num(_texto(de, "gTotSub", "dTotGralOpe")),
    )
    for item in (e for e in de.iter() if _local(e.tag) == "gCamItem"):
        valor = _buscar(item, "gValorItem")
        total_item = _texto(valor, "gValorRestaItem", "dTotOpeItem") or _texto(valor, "dTotBruOpeItem")
        fac.items.append({
            "codigo": _texto(item, "dCodInt"),
            "descripcion": _texto(item, "dDesProSer"),
            "cantidad": _num(_texto(item, "dCantProSer")),
            "unidad": _texto(item, "dDesUniMed"),
            "precio_unitario": _num(_texto(valor, "dPUniProSer")),
            "total_item": _num(total_item),
        })
    return fac


def extraer_de_de_respuesta(xml_resp: str) -> tuple[ET.Element | None, str]:
    """De la respuesta SOAP de siConsDE devuelve (elemento DE, mensaje)."""
    raiz = ET.fromstring(xml_resp)
    cod = _texto(raiz, "dCodRes")
    msg = _texto(raiz, "dMsgRes")
    estado = f"{cod} {msg}".strip()
    cont = _buscar(raiz, "xContenDE")
    if cont is None:
        return None, estado or "Respuesta sin xContenDE"
    de = _buscar(cont, "DE")
    if de is not None:
        return de, estado
    texto = (cont.text or "").strip()
    if not texto:
        return None, estado or "xContenDE vacío"
    if texto.startswith("&lt;"):
        texto = unescape(texto)
    texto = re.sub(r"^<\?xml[^>]*\?>", "", texto)
    try:
        interno = ET.fromstring(f"<x>{texto}</x>")
    except ET.ParseError:
        return None, "No se pudo leer el XML devuelto por SIFEN"
    return _buscar(interno, "DE"), estado


# ------------------------------------------------------------------- SIFEN
class ClienteSifen:
    """Consulta DE por CDC (siConsDE) con el certificado .p12/.pfx."""

    def __init__(self, ruta_cert: str, clave: str, url: str, timeout: int = 60):
        import requests
        from cryptography.hazmat.primitives.serialization import (
            Encoding, NoEncryption, PrivateFormat, pkcs12,
        )

        datos = Path(ruta_cert).read_bytes()
        key, cert, extras = pkcs12.load_key_and_certificates(datos, clave.encode() if clave else None)
        if key is None or cert is None:
            raise ValueError("El certificado no tiene clave privada o certificado.")
        self._dir = tempfile.TemporaryDirectory(prefix="sifen_")
        cert_pem = os.path.join(self._dir.name, "c.pem")
        key_pem = os.path.join(self._dir.name, "k.pem")
        with open(cert_pem, "wb") as f:
            f.write(cert.public_bytes(Encoding.PEM))
            for extra in extras or []:
                f.write(extra.public_bytes(Encoding.PEM))
        with open(key_pem, "wb") as f:
            f.write(key.private_bytes(Encoding.PEM, PrivateFormat.TraditionalOpenSSL, NoEncryption()))
        self.url = url
        self.timeout = timeout
        self.sesion = requests.Session()
        self.sesion.cert = (cert_pem, key_pem)
        self.sesion.headers["Content-Type"] = "application/soap+xml; charset=utf-8"
        self._id = int(time.time())

    def consultar(self, cdc: str) -> str:
        self._id += 1
        cuerpo = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<soap:Envelope xmlns:soap="http://www.w3.org/2003/05/soap-envelope">'
            "<soap:Header/><soap:Body>"
            '<rEnviConsDeRequest xmlns="http://ekuatia.set.gov.py/sifen/xsd">'
            f"<dId>{self._id}</dId><dCDC>{cdc}</dCDC>"
            "</rEnviConsDeRequest></soap:Body></soap:Envelope>"
        )
        r = self.sesion.post(self.url, data=cuerpo.encode("utf-8"), timeout=self.timeout)
        r.raise_for_status()
        return r.text

    def cerrar(self):
        self.sesion.close()
        self._dir.cleanup()  # borra el PEM temporal con la clave privada


# -------------------------------------------------------------- carpeta XML
def indexar_carpeta_xml(carpeta: str) -> dict[str, Path]:
    """Mapea CDC -> archivo XML buscando en la carpeta (y subcarpetas)."""
    indice: dict[str, Path] = {}
    for ruta in Path(carpeta).rglob("*.xml"):
        m = CDC_RE.search(ruta.name)
        if m:
            indice.setdefault(m.group(), ruta)
            continue
        try:
            cabeza = ruta.read_text("utf-8", errors="ignore")[:4000]
        except OSError:
            continue
        m = re.search(r'Id="(\d{44})"', cabeza)
        if m:
            indice.setdefault(m.group(1), ruta)
    return indice


# ------------------------------------------------------------------- Excel
COLUMNAS = [
    ("CDC", 48), ("Nro. Factura", 18), ("Fecha", 20), ("RUC Cliente", 14),
    ("Cliente", 32), ("Código Producto", 18), ("Descripción", 40),
    ("Cantidad", 11), ("Unidad", 10), ("Precio Unitario", 16),
    ("Total Ítem", 16), ("Total Factura", 16), ("Estado", 30),
]


def escribir_excel(filas: Iterable[list], ruta: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle"
    ws.append([c for c, _ in COLUMNAS])
    for i, (_, ancho) in enumerate(COLUMNAS, 1):
        celda = ws.cell(row=1, column=i)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="1F4E78")
        ws.column_dimensions[get_column_letter(i)].width = ancho
    for fila in filas:
        ws.append(fila)
    for col in (8, 10, 11, 12):
        for (c,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            c.number_format = "#,##0.####"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    os.makedirs(os.path.dirname(os.path.abspath(ruta)), exist_ok=True)
    wb.save(ruta)


def filas_de_factura(fac: Factura, estado: str = "OK") -> list[list]:
    base = [fac.cdc, fac.numero, fac.fecha, fac.ruc_cliente, fac.cliente]
    if not fac.items:
        return [base + ["", "", None, "", None, None, fac.total, "Sin ítems"]]
    return [
        base + [it["codigo"], it["descripcion"], it["cantidad"], it["unidad"],
                it["precio_unitario"], it["total_item"], fac.total, estado]
        for it in fac.items
    ]


def fila_error(cdc: str, estado: str) -> list:
    return [cdc, "", "", "", "", "", "", None, "", None, None, None, estado]


# ---------------------------------------------------------------- proceso
class DetenerProceso(Exception):
    """Detiene todo el lote (p. ej. se cerró el navegador); se guarda lo hecho."""


def procesar(
    cdcs: list[str],
    obtener: Callable[[str], Factura],
    ruta_excel: str,
    progreso: Callable[[int, int, str], None] = lambda *a: None,
    cancelado: Callable[[], bool] = lambda: False,
    pausa: float = 0.0,
    guardar_cada: int = 50,
) -> dict:
    """Recorre los CDC, nunca se detiene por un error individual y guarda
    el Excel periódicamente para no perder avance."""
    filas: list[list] = []
    res = {"ok": 0, "sin_items": 0, "error": 0}
    total = len(cdcs)
    for i, cdc in enumerate(cdcs, 1):
        if cancelado():
            progreso(i - 1, total, "Cancelado por el usuario.")
            break
        try:
            fac = obtener(cdc)
            filas.extend(filas_de_factura(fac))
            clave = "ok" if fac.items else "sin_items"
            res[clave] += 1
            progreso(i, total, f"{cdc}: {len(fac.items)} ítem(s)")
        except (DetenerProceso, InterruptedError) as e:
            progreso(i - 1, total, f"Detenido: {e}")
            break
        except Exception as e:  # noqa: BLE001 - se reporta en el Excel
            msg = f"Error: {e}"[:250]
            filas.append(fila_error(cdc, msg))
            res["error"] += 1
            progreso(i, total, f"{cdc}: {msg}")
        if guardar_cada and i % guardar_cada == 0:
            escribir_excel(filas, ruta_excel)
        if pausa:
            time.sleep(pausa)
    escribir_excel(filas, ruta_excel)
    return res


def obtener_desde_sifen(cliente: ClienteSifen) -> Callable[[str], Factura]:
    def _f(cdc: str) -> Factura:
        resp = cliente.consultar(cdc)
        de, estado = extraer_de_de_respuesta(resp)
        if de is None:
            raise RuntimeError(estado or "SIFEN no devolvió el documento")
        return parsear_de(de, cdc)
    return _f


def obtener_desde_carpeta(indice: dict[str, Path]) -> Callable[[str], Factura]:
    def _f(cdc: str) -> Factura:
        ruta = indice.get(cdc)
        if ruta is None:
            raise FileNotFoundError("No hay XML para este CDC en la carpeta")
        return parsear_de(ruta.read_text("utf-8", errors="replace"), cdc)
    return _f
