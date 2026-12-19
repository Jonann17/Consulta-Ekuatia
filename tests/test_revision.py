"""Regresiones de la revisión del comprobador de tienda. Ejecutar: python tests/test_revision.py"""
import csv
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from openpyxl import Workbook  # noqa: E402

import tienda  # noqa: E402
from tienda import FacturaT, Modelo, ConfigTiendas  # noqa: E402

NY, PF = "NY Store", "NY Performance"


def it(c, d="", q=1):
    return {"codigo": c, "descripcion": d, "cantidad": q}


def modelo_desbalanceado(n_ny=500, n_pf=20, raros_ny=300):
    m = Modelo(tiendas=[NY, PF])
    for i in range(n_ny):
        items = [it(f"N{i % 40}", "REMERA ALGODON")]
        if i < raros_ny:
            items.append(it(f"T{i}", "ARTICULO UNICO"))
        m.agregar(items, NY)
    for i in range(n_pf):
        m.agregar([it(f"P{i % 5}", "ZAPATILLA RUNNING")], PF)
    return m


def clasif(m, items, umbral=80):
    f = FacturaT(cdc="X" * 44, numero="001-001-0000001", fecha="", total=0, cliente="", campos={}, items=items)
    return tienda.clasificar_con_modelo([f], ConfigTiendas(tiendas=[NY, PF], umbral=umbral), m)[0]


def test_cola_larga_no_va_a_la_tienda_chica():
    m = modelo_desbalanceado()
    ev = m._evidencia(m.por_codigo["T1"])
    assert ev[NY] > 0 > ev[PF], ev
    r = clasif(m, [it("T1"), it("T2"), it("T3")])
    assert r.sugerida == NY, (r.sugerida, r.probabilidades)


def test_sin_productos_conocidos_siempre_se_revisa():
    for n_ny, n_pf in ((600, 100), (2000, 50), (500, 20)):
        m = modelo_desbalanceado(n_ny, n_pf, raros_ny=0)
        r = clasif(m, [it("Z999", "MOCHILA XYZ"), it("Z998", "GORRA QWE")])
        assert r.revisar and r.tienda == tienda.SIN_DETERMINAR, (n_ny, n_pf, r.motivo)
        r = clasif(m, [it("Z999", "MOCHILA XYZ")], umbral=50)  # aunque el umbral sea bajo
        assert r.revisar, r.motivo


def test_producto_exclusivo_de_la_tienda_chica_gana():
    for n_ny, n_pf in ((500, 20), (2000, 50), (3000, 30)):
        m = modelo_desbalanceado(n_ny, n_pf, raros_ny=0)
        r = clasif(m, [it("P0")])
        assert r.sugerida == PF, (n_ny, n_pf, r.probabilidades)


def test_autoevaluar_por_tienda():
    d = tempfile.mkdtemp()
    ny, pf = os.path.join(d, "ny.csv"), os.path.join(d, "pf.csv")
    with open(ny, "w", newline="") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["Codigo", "Descripcion"])
        for i in range(500):
            w.writerow([f"N{i % 40}", "REMERA"])
    with open(pf, "w", newline="") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["Codigo", "Descripcion"])
        for i in range(20):
            w.writerow([f"U{i}", f"COSA{chr(65 + i)}"])  # cada factura con un producto distinto: no se puede aprender
    ev = tienda.autoevaluar({NY: [ny], PF: [pf]}, [NY, PF], 0.8)
    assert ev["por_tienda"][PF]["probadas"] == 4, ev
    assert ev["por_tienda"][PF]["aciertos"] == 0 and ev["por_tienda"][PF]["seguras"] == 0, ev
    assert ev["por_tienda"][NY]["aciertos"] == ev["por_tienda"][NY]["probadas"] == 100, ev


def test_decisiones_no_se_aprenden_dos_veces():
    m = Modelo(tiendas=[NY, PF])
    m.agregar([it("A")], NY)
    m.agregar([it("B")], PF)
    r = clasif(m, [it("Z", "COSA RARA")])
    for _ in range(2):
        tienda.aplicar_decisiones([r], {r.factura.cdc: PF}, m)
    assert m.facturas == {NY: 1, PF: 2} and m.por_codigo["Z"] == {PF: 1}, (m.facturas, m.por_codigo["Z"])
    m2 = Modelo.desde_json(m.a_json())
    tienda.aplicar_decisiones([r], {r.factura.cdc: PF}, m2)
    assert m2.facturas == {NY: 1, PF: 2}
    assert Modelo.desde_json('{"tiendas": ["a", "b"]}').aprendidas == []  # modelos guardados antes


def test_renombrar_modelo():
    m = Modelo(tiendas=[NY, PF])
    m.agregar([it("A", "ZAPATILLA")], PF)
    m.renombrar({PF: "New York Performance"})
    assert m.tiendas == [NY, "New York Performance"] and m.facturas == {"New York Performance": 1}
    assert m.por_codigo["A"] == {"New York Performance": 1} and m.por_palabra["ZAPATILLA"] == {"New York Performance": 1}


def _csv(cab, fila):
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.csv")
    with open(p, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(cab)
        w.writerow(fila)
    return p


def test_columnas_de_producto():
    casos = [
        (["Código", "Descripción", "Cantidad"], ["00123", "ZAPATILLA RUNNING", "1"]),
        (["Cod. Producto", "Descripción"], ["00123", "ZAPATILLA RUNNING"]),
        (["Fecha", "Codigo", "Descuento", "Descripcion"], ["01/12", "00123", "0", "ZAPATILLA RUNNING"]),
        (["Fecha", "Cod. Cliente", "Cliente", "Cod. Articulo", "Articulo"],
         ["01/12", "555", "JUAN", "00123", "ZAPATILLA RUNNING"]),
        (["Nro. Factura", "SKU", "Nombre", "Precio"], ["001-001-1", "00123", "ZAPATILLA RUNNING", "100"]),
    ]
    for cab, fila in casos:
        info = {}
        ventas = tienda.leer_entrenamiento(_csv(cab, fila), info)
        assert ventas == [[{"codigo": "00123", "descripcion": "ZAPATILLA RUNNING"}]], (cab, ventas, info)


def test_titulo_arriba_del_encabezado():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["REPORTE DE VENTAS POR ARTICULO", None, None, "Fecha: 01/12/2026"])
    ws.append([])
    ws.append(["Codigo", "Descripcion", "Cantidad", "Total"])
    ws.append(["00123", "ZAPATILLA RUNNING", 1, 100])
    ws.append(["00124", "MEDIAS", 2, 50])
    wb.save(p)
    assert tienda.leer_entrenamiento(p) == [[{"codigo": "00123", "descripcion": "ZAPATILLA RUNNING"}],
                                            [{"codigo": "00124", "descripcion": "MEDIAS"}]]
    assert tienda.columnas_productos(p) == ["Codigo", "Descripcion", "Cantidad", "Total"]


def test_hoja_detalle_que_no_es_del_proceso():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle"
    ws.append(["Codigo", "Descripcion", "Cantidad"])
    ws.append(["00123", "ZAPATILLA RUNNING", 1])
    wb.save(p)
    assert tienda.leer_entrenamiento(p) == [[{"codigo": "00123", "descripcion": "ZAPATILLA RUNNING"}]]


if __name__ == "__main__":
    for nombre, fn in list(globals().items()):
        if nombre.startswith("test_"):
            fn()
    print("OK")
