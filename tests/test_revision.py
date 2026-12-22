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
    # un producto que solo vende la tienda chica nunca se asigna solo a la grande
    for n_ny, n_pf in ((500, 20), (2000, 50), (3000, 30)):
        m = modelo_desbalanceado(n_ny, n_pf, raros_ny=0)
        r = clasif(m, [it("P0")])
        assert r.sugerida == PF and (r.revisar or r.tienda == PF), (n_ny, n_pf, r.probabilidades, r.motivo)
        r = clasif(m, [it("P0"), it("P1")])
        assert r.tienda == PF and not r.revisar, (n_ny, n_pf, r.probabilidades)


def test_productos_que_apuntan_a_la_tienda_chica_no_se_asignan_a_la_grande():
    # 2000 vs 50: X apareció 3 veces en NY y 1 en Performance (en proporción, más de Performance)
    m = Modelo(tiendas=[NY, PF])
    for i in range(2000):
        m.agregar([it(f"N{i % 300}")] + ([it("X")] if i < 3 else []), NY)
    for i in range(50):
        m.agregar([it(f"P{i % 10}")] + ([it("X")] if i < 1 else []), PF)
    r = clasif(m, [it("X")])
    assert r.revisar, (r.probabilidades, r.motivo)
    # palabra compartida (REMERA) en un producto nuevo: no se asigna sola a la tienda chica
    m = Modelo(tiendas=[NY, PF])
    for i in range(2000):
        m.agregar([it(f"N{i % 300}", "REMERA ALGODON" if i < 5 else "PANTALON")], NY)
    for i in range(50):
        m.agregar([it(f"P{i % 10}", "REMERA DRYFIT" if i < 2 else "ZAPATILLA")], PF)
    r = clasif(m, [it("NUEVO1", "REMERA NUEVA MODELO"), it("NUEVO2", "REMERA AZUL")])
    assert r.tienda != PF, (r.probabilidades, r.motivo)


def test_productos_compartidos_mas_uno_nuevo_se_preguntan():
    # SH5 lo venden las dos tiendas en proporción (25 de 2000 en NY, 1 de 50 en Performance): no dice
    # nada. Una factura con SH5 y un producto nuevo no se puede asignar sola: el nuevo puede ser de
    # cualquiera de las dos.
    m = Modelo(tiendas=[NY, PF])
    for i in range(2000):
        m.agregar([it(f"N{i % 300}")] + ([it("SH5")] if i < 25 else []), NY)
    for i in range(50):
        m.agregar([it(f"P{i % 10}")] + ([it("SH5")] if i < 1 else []), PF)
    for items in ([it("SH5"), it("PNEW")], [it("SH5"), it("PE1"), it("PE2"), it("PE3")], [it("SH5")]):
        mejor, auto, d = m.decidir(items, 0.8)
        assert not auto, (items, d["probs"], d["motivo"])
    assert m.decidir([it("N1"), it("N2")], 0.8)[:2] == (NY, True)
    assert m.decidir([it("P1"), it("P2")], 0.8)[:2] == (PF, True)


def test_simulacion_pocos_errores_al_asignar_solo():
    import random
    rng = random.Random(7)
    pesos_g = [1 / (i + 1) ** 1.1 for i in range(3000)]
    pesos_p = [1 / (i + 1) ** 1.1 for i in range(500)]

    def factura(tienda_):
        out = []
        for _ in range(rng.choice([1, 1, 1, 2, 2, 3, 4])):
            general = rng.random() < (0.95 if tienda_ == NY else 0.3)
            out.append(it(f"G{rng.choices(range(3000), pesos_g)[0]}" if general
                          else f"P{rng.choices(range(500), pesos_p)[0]}"))
        return out
    m = Modelo(tiendas=[NY, PF])
    for _ in range(2000):
        m.agregar(factura(NY), NY)
    for _ in range(50):
        m.agregar(factura(PF), PF)
    mal = asignadas = 0
    for t, n in ((NY, 1000), (PF, 25)):
        for _ in range(n):
            mejor, auto, _ = m.decidir(factura(t), 0.8)
            asignadas += auto
            mal += auto and mejor != t
    assert asignadas > 700 and mal / asignadas < 0.03, (asignadas, mal)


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
    assert Modelo.desde_json('{"tiendas": ["a", "b"]}').aprendidas == {}
    viejo = Modelo.desde_json('{"tiendas": ["a", "b"], "facturas": {"a": 1}, "aprendidas": ["C1"]}')
    assert viejo.aprendidas == {"C1": ""}  # formato anterior: no se vuelve a aprender


def test_corregir_una_decision_mueve_lo_aprendido():
    m = Modelo(tiendas=[NY, PF])
    m.agregar([it("A")], NY)
    m.agregar([it("B")], PF)
    r = clasif(m, [it("X1", "GORRA")])
    tienda.aplicar_decisiones([r], {r.factura.cdc: NY}, m)
    tienda.aplicar_decisiones([r], {r.factura.cdc: PF}, m)
    assert m.por_codigo["X1"] == {PF: 1} and m.facturas == {NY: 1, PF: 2}, (m.por_codigo, m.facturas)
    assert m.aprendidas == {r.factura.cdc: PF}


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
        (["ID", "Fecha", "Código", "Descripción", "Cantidad"], ["1", "01/12", "00123", "ZAPATILLA RUNNING", "1"]),
        (["Cod. Familia", "Cod. Marca", "Codigo Interno", "Desc. Familia", "Descripcion"],
         ["10", "20", "00123", "CALZADO", "ZAPATILLA RUNNING"]),
        (["Cod. Vend.", "Cód.", "Producto", "Cant.", "Precio", "Desc.", "Total"],
         ["7", "00123", "ZAPATILLA RUNNING", "1", "100", "0,00", "100"]),
        (["Cod. Barra", "Cod. Articulo", "Desc %", "Articulo"], ["7790001", "00123", "10", "ZAPATILLA RUNNING"]),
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


def test_filtros_arriba_del_encabezado():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["VENTAS POR ARTICULO"])
    ws.append(["Desde:", "01/11/2026", "Hasta:", "30/11/2026", "Artículo: Todos"])
    ws.append([])
    ws.append(["Código", "Descripción", "Cant.", "Precio", "Total"])
    ws.append(["00123", "ZAPATILLA RUNNING", 1, 500000, 500000])
    wb.save(p)
    assert tienda.leer_entrenamiento(p) == [[{"codigo": "00123", "descripcion": "ZAPATILLA RUNNING"}]]
    # base de productos de 2 columnas con un título de 2 celdas arriba
    p2 = os.path.join(d, "base.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["BASE PRODUCTOS", "NY STORE"])
    ws.append(["Codigo", "Tienda"])
    ws.append(["00123", "PERFORMANCE"])
    wb.save(p2)
    assert tienda.columnas_productos(p2) == ["Codigo", "Tienda"]


def test_hoja_de_productos_que_no_es_la_primera():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.append(["Sucursal", "Total ventas"])
    ws.append(["Central", 1000])
    ws = wb.create_sheet("Detalle")
    ws.append(["Código", "Descripción", "Cantidad"])
    ws.append(["00123", "ZAPATILLA RUNNING", 1])
    wb.save(p)
    assert tienda.leer_entrenamiento(p) == [[{"codigo": "00123", "descripcion": "ZAPATILLA RUNNING"}]]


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


def test_hoja_de_ventas_y_no_el_resumen():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Ventas"
    ws.append(["VENTAS NOVIEMBRE"])
    ws.append(["Fecha", "Nro. Factura", "Código", "Descripción", "Cantidad", "Precio", "Total"])
    for i in range(6):
        ws.append(["01/11", f"001-001-{i}", "00123" if i % 2 else "00124", "ZAPATILLA" if i % 2 else "MEDIAS", 1, 10, 10])
    ws.append([None, None, None, "TOTAL GENERAL", 6, None, 60])
    ws = wb.create_sheet("Resumen por artículo")
    ws.append(["Código", "Descripción", "Marca", "Familia", "Cantidad", "Total Importe", "Total IVA", "Precio Promedio"])
    ws.append(["00123", "ZAPATILLA", "X", "CALZADO", 3, 30, 3, 10])
    ws.append(["00124", "MEDIAS", "X", "MEDIAS", 3, 30, 3, 10])
    wb.save(p)
    ventas = tienda.leer_entrenamiento(p)
    assert len(ventas) == 6, ventas  # el detalle (sin la fila de total), no el resumen


def test_base_de_productos_elige_hoja():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "base.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Productos"
    ws.append(["Código", "Descripción", "Tienda"])
    ws.append(["P100", "BOTIN FUTBOL", "PERFORMANCE"])
    ws = wb.create_sheet("Stock por sucursal")
    ws.append(["Código", "Descripción", "Sucursal", "Marca", "Familia", "Stock", "Precio"])
    ws.append(["P100", "BOTIN FUTBOL", "NY STORE", "X", "CALZADO", 2, 10])
    wb.save(p)
    assert tienda.hojas(p) == ["Productos", "Stock por sucursal"]
    assert tienda.columnas_productos(p) == ["Código", "Descripción", "Tienda"]  # la primera, como en Excel
    assert "Sucursal" in tienda.columnas_productos(p, "Stock por sucursal")
    cfg = ConfigTiendas(tiendas=[NY, PF], productos_ruta=p, productos_hoja="Productos", productos_col_codigo="Código",
                        productos_col_tienda="Tienda", productos_mapa={"PERFORMANCE": PF})
    assert tienda._cargar_base_unica(cfg) == {"P100": {PF}}


def test_excel_del_comprobador_no_sirve_para_aprender():
    d = tempfile.mkdtemp()
    f = FacturaT(cdc="1" * 44, numero="001-001-1", items=[it("A1", "ZAPATILLA", 1)])
    r = tienda.Resultado(factura=f, tienda=PF, motivo="x")
    p = os.path.join(d, "salida.xlsx")
    tienda.escribir_salida([r], p, [NY, PF])
    try:
        tienda.leer_entrenamiento(p)
    except ValueError as e:
        assert "comprobador" in str(e)
    else:
        raise AssertionError("debió rechazarse")


def test_notas_de_credito_no_se_preguntan_ni_se_aprenden():
    m = modelo_desbalanceado(100, 20, raros_ny=0)
    nc = FacturaT(cdc="5" * 44, numero="001-001-5", campos={"Tipo Documento": "Nota de crédito electrónica"},
                  items=[it("X0", "COSA")])
    r = tienda.clasificar_con_modelo([nc], ConfigTiendas(tiendas=[NY, PF]), m)[0]
    assert not r.revisar and r.tienda == tienda.NO_FACTURA, (r.tienda, r.motivo)
    antes = dict(m.facturas)
    tienda.aplicar_decisiones([r], {nc.cdc: PF}, m)
    assert m.facturas == antes and "X0" not in m.por_codigo
    assert tienda.resumen([r], [NY, PF])[tienda.NO_FACTURA] == 1


def test_notas_de_credito_sin_hoja_de_salida_falsa():
    from openpyxl import load_workbook
    d = tempfile.mkdtemp()
    f1 = FacturaT(cdc="1" * 44, numero="001-001-1", items=[it("A", "ZAPATILLA", 2)])
    nc = FacturaT(cdc="2" * 44, numero="001-001-2", campos={"Tipo Documento": "Nota de crédito electrónica"},
                  items=[it("A", "ZAPATILLA", 1)])
    cfg = ConfigTiendas(tiendas=[NY, PF], reglas=[tienda.Regla("Nro. Factura", "empieza con", "001", PF)])
    res = tienda.clasificar_con_modelo([f1, nc], cfg, None)
    assert [r.tienda for r in res] == [PF, tienda.NO_FACTURA], [r.tienda for r in res]
    p = os.path.join(d, "s.xlsx")
    tienda.escribir_salida(res, p, [NY, PF])
    wb = load_workbook(p)
    assert [h for h in wb.sheetnames if h.startswith("Salida")] == [f"Salida {NY}", f"Salida {PF}"], wb.sheetnames
    filas = {r[0]: r for r in wb["Resumen"].iter_rows(min_row=2, values_only=True)}
    assert filas[PF][1] == 1 and filas[PF][3] == 2 and filas[tienda.NO_FACTURA][4] == 1, filas
    assert tienda.resumen(res, [NY, PF])[PF] == 1


def test_no_se_pierden_ventas_reales():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "v.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["Fecha", "Cód. Barras", "Descripción", "Cantidad"])
    ws.append(["01/12", 7790000000011, "ZAPATILLA RUNNING", 1])
    ws.append(["01/12", None, "MEDIAS DEPORTIVAS", 1])
    ws.append(["01/12", 0, "ARTICULO CODIGO 0", 1])
    ws.append(["01/12", 7790000000028, "TOTAL GYM BANDA ELASTICA", 1])
    ws.append([None, None, "Total general", 4])
    wb.save(p)
    descs = [v[0]["descripcion"] for v in tienda.leer_entrenamiento(p)]
    assert descs == ["ZAPATILLA RUNNING", "MEDIAS DEPORTIVAS", "ARTICULO CODIGO 0", "TOTAL GYM BANDA ELASTICA"], descs


if __name__ == "__main__":
    for nombre, fn in list(globals().items()):
        if nombre.startswith("test_"):
            fn()
    print("OK")
