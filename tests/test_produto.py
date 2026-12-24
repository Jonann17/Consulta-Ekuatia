"""Códigos de barras por talle en Sisplan. Con NAVEGADOR=1 también prueba el robot en Chrome contra una página simulada."""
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
        res = os.path.join(d, "r.xlsx")
        P.escribir(res, [(a, "Cargado", ""), (b, "No coincide", "=x")])
        libro = load_workbook(res)
        assert [c.value for c in libro["Resultado"][2]][:6] == ["A1", "ZAPATO", "105", "10/5", "198966874381", "Cargado"]
        assert libro["Para revisar"].max_row == 2 and libro["Para revisar"]["G2"].value == "=x"


def test_casar():
    f = lambda *x: [{"talle": t, "color": "", "barra": b} for t, b in x]  # noqa: E731
    p = P.Producto("A", "", [("S", "P", "1"), ("85", "8/5", "2")])
    assert P.casar(p, f(("P", ""), ("P/M", ""), ("8.5", "2"))) == ({0: "1", 2: "2"}, [])
    for filas in (f(("P/PP", ""), ("8/5", "")), f(("P", ""), ("P", ""), ("8/5", "")), f(("P", "99"), ("8/5", ""))):
        assert P.casar(p, filas)[1], filas


def test_navegador():
    import test_sisplan as ts

    srv = ThreadingHTTPServer(("127.0.0.1", 0), ts._Servidor)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    d = ts.abrir_chrome()
    prod = lambda c, *t: P.Producto(c, "", [(x, P.talle_sisplan(x), b) for x, b in t])  # noqa: E731
    try:
        d.get(f"http://127.0.0.1:{srv.server_port}/sisplan_web/index")
        preguntas = []
        r = P.CargaBarras(d, lambda t, o: preguntas.append(t) or 0)
        r.abrir_pantalla()
        remera = prod("IH1288034", ("S", "198965957849"), ("XL", "198966084285"), ("M", "198966092303"), ("L", "198966099302"))
        assert r.cargar_producto(remera, revisar=True) == ("Cargado", "")
        assert len(preguntas) == 1 and "Primer producto" in preguntas[0]

        def js(s):
            d.switch_to.default_content()
            d.switch_to.frame(0)
            return d.execute_script("return " + s)

        assert js("B.IH1288034") == [["P", "198965957849"], ["M", "198966092303"], ["G", "198966099302"], ["GG", "198966084285"],
                                     ["G/GG", ""], ["P/M", ""]]
        assert r.cargar_producto(remera)[0] == "Ya estaba"
        for p in (prod("DOBLE", ("L", "1")), prod("OCUPADO", ("L", "1"), ("M", "2")), prod("COLORES", ("M", "1"))):
            assert r.cargar_producto(p)[0] == "No coincide", p
        assert r.cargar_producto(prod("NOEXISTE", ("M", "1")))[0] == "No encontrado"
        assert r.cargar_producto(prod("ZAPA", ("105", "7"), ("8", "8"), ("85", "9"))) == ("Cargado", "")
        assert js("B.ZAPA") == [["8", "8"], ["8/5", "9"], ["10/5", "7"]]
        assert js("B.OCUPADO") == [["M", "111"], ["G", ""]]
        assert set(js("eventos")) == {"cerrar", "confirmar IH1288034", "confirmar ZAPA"} and len(preguntas) == 1

        d.get(f"http://127.0.0.1:{srv.server_port}/sisplan_web/index?modo=falla")
        r = P.CargaBarras(d, lambda t, o: preguntas.append(t) or 0)
        r.abrir_pantalla()
        e, detalle = r.cargar_producto(prod("JX9", ("M", "5")))
        assert e == "Error" and "Erro ao salvar" in detalle
    finally:
        d.quit()
        srv.shutdown()


if __name__ == "__main__":
    test_pedido()
    test_casar()
    if os.environ.get("NAVEGADOR"):
        test_navegador()
    print("OK")
