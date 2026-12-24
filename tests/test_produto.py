"""Búsqueda de productos en Sisplan. Con NAVEGADOR=1 también prueba el robot en Chrome contra una página simulada."""
import os
import sys
import tempfile
import threading
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
sys.path.insert(0, str(Path(__file__).parent))
from openpyxl import Workbook, load_workbook  # noqa: E402

import sisplan_produto as P  # noqa: E402


def test_archivos():
    with tempfile.TemporaryDirectory() as d:
        ruta = os.path.join(d, "c.xlsx")
        libro = Workbook()
        for f in (["Descripción", "Código"], ["A", "00012"], ["B", 2900001927239], ["C", None], ["D", "00012"]):
            libro.active.append(f)
        libro.save(ruta)
        col, filas = P.leer_tabla(ruta)
        assert P.columna_codigo(col) == 1
        assert P.codigos(filas, 1) == ["00012", "2900001927239"]

        ruta = os.path.join(d, "c.csv")
        Path(ruta).write_bytes("HQ0116\nJX9\n".encode("cp1252"))  # sin encabezado: no se pierde el primero
        col, filas = P.leer_tabla(ruta)
        assert col == ["Columna 1"] and P.codigos(filas, 0) == ["HQ0116", "JX9"]

        ruta = os.path.join(d, "r.xlsx")
        P.escribir(ruta, [("00012", "Encontrado", ["", "Código Produto"], [["", "=1+1"]]), ("X", "No encontrado", [], [])])
        h = load_workbook(ruta).active
        assert [c.value for c in h[2]] == ["00012", "Encontrado", "=1+1"] and h["C2"].data_type == "s"
        assert h["A3"].value == "X" and h["B3"].value == "No encontrado"


def test_pedido():
    ts = lambda *x: [P.talle_sisplan(t, x) for t in x]  # noqa: E731
    assert ts("11", "95", "8", "85", "105", "7.5", "115") == ["11", "9/5", "8", "8/5", "10/5", "7/5", "11/5"]
    assert ts("XS", "S", "M", "L", "XL", "XXL") == ["PP", "P", "M", "G", "GG", "2GG"]
    assert ts("4", "45", "5") == ["4", "4/5", "5"] and ts("44", "45", "46") == ["44", "45", "46"]
    assert P.talle_sisplan("45") is None and P.talle_sisplan("RARO") is None
    with tempfile.TemporaryDirectory() as d:
        ruta = os.path.join(d, "PEDIDO.xls")  # .xlsx con extensión .xls, como lo exporta el proveedor
        libro = Workbook()
        for f in (["Coditm", "Descripcion", "CoditmalternativoCT", "Codtal", "Precio", "Suma de Cantidad"],
                  ["A1", "ZAPATO", "198966874381", "105", 126, 1], ["A1", "ZAPATO", "198966877610", "9", 126, 2],
                  ["B2", "REMERA", "198965535702", "S", 25, 1], ["B2", "REMERA", "198965535702", "M", 25, 1],
                  ["B2", "REMERA", "198965535703", "L", 25, 1], ["Total general", None, None, None, None, 6]):
            libro.active.append(f)
        with open(ruta, "wb") as h:
            libro.save(h)
        a, b = P.leer_pedido(ruta)
        assert a.talles == [("105", "10/5", "198966874381"), ("9", "9", "198966877610")] and not a.avisos
        assert b.talles == [("L", "G", "198965535703")] and len(b.avisos) == 2  # un código para dos talles: no se usa
        col, filas = P.leer_tabla(ruta)
        assert P.codigos(filas, P.columna_codigo(col)) == ["A1", "B2"]


def test_navegador():
    import test_sisplan as ts

    srv = ThreadingHTTPServer(("127.0.0.1", 0), ts._Servidor)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    d = ts.abrir_chrome()
    try:
        d.get(f"http://127.0.0.1:{srv.server_port}/sisplan_web/index")
        preguntas = []
        r = P.ConsultaProducto(d, lambda t, o: preguntas.append(t) or 0)
        r.abrir_pantalla()
        assert not preguntas
        e, enc, filas = r.consultar("HQ0116")          # hay otro parecido: solo cuenta el exacto
        assert e == "Encontrado" and [f[1:] for f in filas] == [["HQ0116", "1071", "CALZADO BARREDA"]]
        assert r.consultar("NOEXISTE")[0] == "No encontrado"
        assert r.consultar("NOEXISTE2")[0].startswith(("No encontrado", "Sin respuesta"))
        assert r.consultar("REMERA")[0] == "Revisar: apareció por otro dato"
        assert r.consultar("CALZADO")[0] == "Revisar: 2 parecidos"
        assert r.consultar("2900001")[0] == "Encontrado"
        assert d.execute_script("return eventos") == []
    finally:
        d.quit()
        srv.shutdown()


if __name__ == "__main__":
    test_archivos()
    test_pedido()
    if os.environ.get("NAVEGADOR"):
        test_navegador()
    print("OK")
