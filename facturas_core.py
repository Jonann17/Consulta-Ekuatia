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
class ErrorCertificado(ValueError):
    pass


def _claves_de_pem(datos: bytes, clave: bytes | None):
    """Devuelve (claves_privadas, certificados) de un archivo PEM."""
    from cryptography import x509
    from cryptography.hazmat.primitives.serialization import load_pem_private_key

    claves, certs = [], []
    for m in re.finditer(rb"-----BEGIN ([A-Z0-9 ]+)-----.+?-----END \1-----", datos, re.S):
        tipo, texto = m.group(1), m.group(0)
        if b"PRIVATE KEY" in tipo:
            try:
                claves.append(load_pem_private_key(texto, password=clave or None))
            except TypeError as e:  # cifrada sin contraseña, o sin cifrar con contraseña
                if clave and "not encrypted" in str(e).lower():
                    claves.append(load_pem_private_key(texto, password=None))
                else:
                    raise ErrorCertificado("La clave privada está protegida: escribe la contraseña.") from e
            except ValueError as e:
                raise ErrorCertificado("Contraseña incorrecta para la clave privada.") from e
        elif tipo == b"CERTIFICATE":
            certs.append(x509.load_pem_x509_certificate(texto))
    return claves, certs


def _leer_partes(datos: bytes, pw: bytes | None):
    """Claves y certificados de un archivo en PEM, PKCS#12 o DER.

    Devuelve (claves, certs, error_p12) donde error_p12 indica que parecía
    un PKCS#12 pero no se pudo abrir (contraseña incorrecta o archivo dañado).
    """
    from cryptography import x509
    from cryptography.hazmat.primitives.serialization import load_der_private_key, pkcs12

    if b"-----BEGIN" in datos:
        return (*_claves_de_pem(datos, pw), None)
    error_p12 = None
    for intento in ([pw] if pw else []) + [None]:
        try:
            k, c, extras = pkcs12.load_key_and_certificates(datos, intento)
            return ([k] if k else []), ([c] if c else []) + list(extras or []), None
        except ValueError as e:
            error_p12 = e
    try:
        return [], [x509.load_der_x509_certificate(datos)], None
    except ValueError:
        pass
    for intento in ([pw] if pw else []) + [None]:
        try:
            return [load_der_private_key(datos, intento)], [], None
        except (TypeError, ValueError):
            continue
    return [], [], error_p12 or ValueError("formato desconocido")


def cargar_credenciales(ruta_cert: str, clave: str = ""):
    """Lee el certificado y su clave privada en cualquier formato habitual.

    Acepta .p12/.pfx (aunque tenga otra extensión, p. ej. .crt), PEM con
    la clave dentro (cifrada o no) o certificado y clave en dos archivos
    con el mismo nombre en la misma carpeta (.crt/.cer/.pem + .key, en PEM
    o DER), eligiendo cualquiera de los dos. Devuelve
    (clave_privada, certificado, intermedios).
    """
    from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat

    ruta = Path(ruta_cert)
    pw = clave.encode() if clave else None
    claves, certs, error = _leer_partes(ruta.read_bytes(), pw)
    if error is not None and not claves and not certs:
        raise ErrorCertificado(
            "No se pudo abrir el certificado: la contraseña es incorrecta o el archivo no es un "
            "certificado válido (.p12/.pfx/.crt/.pem).") from error

    # Buscar la mitad que falte en archivos hermanos con el mismo nombre.
    hermanos = []
    if not claves:
        hermanos += [".key", ".pem"]
    if not certs:
        hermanos += [".crt", ".cer", ".pem"]
    vistos = {ruta.resolve()}
    for ext in dict.fromkeys(hermanos):
        for extra in (ruta.with_suffix(ext), ruta.with_suffix(ext.upper())):
            if extra.is_file() and extra.resolve() not in vistos:
                vistos.add(extra.resolve())
                k, c, _ = _leer_partes(extra.read_bytes(), pw)
                claves += [x for x in k if not claves]
                certs += c

    if not certs:
        raise ErrorCertificado("El archivo no contiene ningún certificado.")
    if not claves:
        raise ErrorCertificado(
            "El archivo solo tiene la parte pública del certificado, sin la clave privada. "
            "Pide el certificado en formato .p12/.pfx con contraseña, o el .crt junto con su archivo .key "
            "(con el mismo nombre y en la misma carpeta).")

    clave_priv = claves[0]
    pub = clave_priv.public_key().public_bytes(Encoding.DER, PublicFormat.SubjectPublicKeyInfo)
    propio = next((c for c in certs
                   if c.public_key().public_bytes(Encoding.DER, PublicFormat.SubjectPublicKeyInfo) == pub), None)
    if propio is None:
        raise ErrorCertificado("La clave privada no corresponde a ningún certificado del archivo.")
    return clave_priv, propio, [c for c in certs if c is not propio]


def describir_certificado(cert) -> dict:
    """Datos legibles del certificado para mostrarlos a la persona."""
    from datetime import datetime, timezone

    from cryptography.x509.oid import NameOID

    def campo(nombre, oid):
        v = nombre.get_attributes_for_oid(oid)
        return v[0].value if v else ""

    suj = cert.subject
    hasta = getattr(cert, "not_valid_after_utc", None) or cert.not_valid_after.replace(tzinfo=timezone.utc)
    return {
        "titular": campo(suj, NameOID.COMMON_NAME) or campo(suj, NameOID.ORGANIZATION_NAME),
        "serie_titular": campo(suj, NameOID.SERIAL_NUMBER),
        "emisor": campo(cert.issuer, NameOID.COMMON_NAME) or campo(cert.issuer, NameOID.ORGANIZATION_NAME),
        "vence": hasta.strftime("%d/%m/%Y"),
        "vencido": hasta < datetime.now(timezone.utc),
    }


class ClienteSifen:
    """Consulta DE por CDC (siConsDE) con el certificado de la empresa."""

    def __init__(self, ruta_cert: str, clave: str, url: str, timeout: int = 60):
        import requests
        from cryptography.hazmat.primitives.serialization import Encoding, NoEncryption, PrivateFormat

        key, cert, extras = cargar_credenciales(ruta_cert, clave)
        if describir_certificado(cert)["vencido"]:
            raise ErrorCertificado("El certificado está vencido.")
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
