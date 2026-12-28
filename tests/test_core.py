"""Pruebas del núcleo con XML sintético (sin red). Ejecutar: python tests/test_core.py"""
import os
import sys
import tempfile
from html import escape
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import facturas_core as core  # noqa: E402
import updater  # noqa: E402
import ekuatia_web  # noqa: E402
import json  # noqa: E402

CDC = "01800000000001001000000122026111512345678901"
CDC2 = "01800000000001001000000132026111512345678902"

DE = f"""<rDE xmlns="http://ekuatia.set.gov.py/sifen/xsd"><DE Id="{CDC}">
<gTimb><dEst>001</dEst><dPunExp>001</dPunExp><dNumDoc>0000012</dNumDoc></gTimb>
<gDatGralOpe><dFeEmiDE>2026-11-15T10:20:00</dFeEmiDE>
<gDatRec><dRucRec>80012345</dRucRec><dDVRec>6</dDVRec><dNomRec>CLIENTE S.A.</dNomRec></gDatRec></gDatGralOpe>
<gDtipDE>
<gCamItem><dCodInt>P-001</dCodInt><dDesProSer>Tornillo</dDesProSer><dDesUniMed>UNI</dDesUniMed>
<dCantProSer>10</dCantProSer><gValorItem><dPUniProSer>1500</dPUniProSer><dTotBruOpeItem>15000</dTotBruOpeItem>
<gValorRestaItem><dTotOpeItem>15000</dTotOpeItem></gValorRestaItem></gValorItem></gCamItem>
<gCamItem><dCodInt>P-002</dCodInt><dDesProSer>Tuerca</dDesProSer><dCantProSer>2.5</dCantProSer>
<gValorItem><dPUniProSer>800</dPUniProSer><gValorRestaItem><dTotOpeItem>2000</dTotOpeItem></gValorRestaItem></gValorItem></gCamItem>
</gDtipDE><gTotSub><dTotGralOpe>17000</dTotGralOpe></gTotSub></DE></rDE>"""

RESP = f"""<?xml version="1.0"?><env:Envelope xmlns:env="http://www.w3.org/2003/05/soap-envelope"><env:Body>
<ns2:rEnviConsDeResponse xmlns:ns2="http://ekuatia.set.gov.py/sifen/xsd"><ns2:dFecProc>2026-12-19</ns2:dFecProc>
<ns2:dCodRes>0422</ns2:dCodRes><ns2:dMsgRes>CDC encontrado</ns2:dMsgRes>
<ns2:xContenDE>{escape('<rContDe>' + DE + '</rContDe>')}</ns2:xContenDE></ns2:rEnviConsDeResponse></env:Body></env:Envelope>"""


def test_todo():
    d = tempfile.mkdtemp()
    csv = os.path.join(d, "ventas.csv")
    Path(csv).write_text(f"RUC;CDC;MONTO\n800;{CDC};17000\n800;{CDC};17000\n800;{CDC2};1\n", "utf-8")
    assert core.leer_cdcs(csv) == [CDC, CDC2]

    fac = core.parsear_de(DE)
    assert fac.numero == "001-001-0000012" and fac.ruc_cliente == "80012345-6"
    assert [i["codigo"] for i in fac.items] == ["P-001", "P-002"]
    assert fac.items[1]["cantidad"] == 2.5 and fac.items[0]["precio_unitario"] == 1500

    de, estado = core.extraer_de_de_respuesta(RESP)
    assert estado.startswith("0422") and core.parsear_de(de).cdc == CDC

    xmls = os.path.join(d, "xml")
    os.makedirs(xmls)
    Path(xmls, "factura.xml").write_text(DE, "utf-8")
    indice = core.indexar_carpeta_xml(xmls)
    salida = os.path.join(d, "r.xlsx")
    res = core.procesar([CDC, CDC2], core.obtener_desde_carpeta(indice), salida)
    assert res == {"ok": 1, "sin_items": 0, "error": 1}

    from openpyxl import load_workbook
    filas = list(load_workbook(salida).active.values)
    assert len(filas) == 4 and filas[1][5] == "P-001" and filas[3][12].startswith("Error")

    # respuesta JSON de la consulta pública de e-Kuatia (proceso semiautomático)
    de_json = {"@Id": CDC, "gTimb": {"dEst": "001", "dPunExp": "002", "dNumDoc": "0000099"},
               "gDatGralOpe": {"dFeEmiDE": "2026-11-20", "gDatRec": {"dRucRec": "80012345", "dDVRec": 6, "dNomRec": "X"}},
               "gDtipDE": {"gCamItem": {"dCodInt": "A1", "dDesProSer": "Uno", "dCantProSer": 3,
                                        "gValorItem": {"dPUniProSer": 1000, "gValorRestaItem": {"dTotOpeItem": 3000}}}},
               "gTotSub": {"dTotGralOpe": 3000}}
    f2 = ekuatia_web.parsear_respuesta(200, json.dumps({"DE": de_json}), CDC)
    assert f2.numero == "001-002-0000099" and f2.items[0]["codigo"] == "A1" and f2.items[0]["total_item"] == 3000
    try:
        ekuatia_web.parsear_respuesta(404, '{"mensaje": "CDC no encontrado"}', CDC)
        raise AssertionError("debió fallar")
    except RuntimeError as e:
        assert "no encontrado" in str(e)

    with tempfile.TemporaryDirectory() as d:  # si no se puede poner la nueva, vuelve la anterior
        actual, nueva = Path(d) / "Mi app.exe", Path(d) / "x.exe"
        actual.write_text("1")
        nueva.write_text("2")
        mac, updater.MAC = updater.MAC, False
        updater.reemplazar(str(nueva), actual)
        assert actual.read_text() == "2" and (Path(d) / "Mi app.anterior.exe").read_text() == "1"
        real = updater._renombrar

        def falla(a, b):
            if ".nueva" in a.name:
                raise PermissionError("tomado")
            real(a, b)
        updater._renombrar = falla
        nueva.write_text("3")
        try:
            updater.reemplazar(str(nueva), actual)
            raise AssertionError("debía fallar")
        except PermissionError:
            assert actual.read_text() == "2" and not (Path(d) / "Mi app.nueva.exe").exists()
        updater._renombrar, updater.MAC = real, mac
    assert updater.es_mas_nueva("v1.0.10", "1.0.9") and not updater.es_mas_nueva("v1.0.0", "1.0.0")


def test_otros_datos():
    de = DE.replace("<dCodInt>P-001</dCodInt>", "<dCodInt>P-001</dCodInt><dParAranc>64041100</dParAranc>").replace(
        "</gValorItem></gCamItem>", "</gValorItem><gRasMerc><dNumLote>T 42</dNumLote></gRasMerc></gCamItem>", 1)
    assert [i["otros"] for i in core.parsear_de(de).items] == ["dParAranc=64041100; dNumLote=T 42", ""]


if __name__ == "__main__":
    test_otros_datos()
    test_todo()
    print("OK")
