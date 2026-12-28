"""RPA de salida en Sisplan. Ejecutar: python tests/test_sisplan.py

Con NAVEGADOR=1 a 5 (cinco grupos, se pueden correr a la vez) prueba también el robot en un Chrome real contra tests/sisplan_simulado.html.
"""
import os
import sys
import tempfile
import threading
from datetime import date
from functools import partial
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import sisplan_web as S  # noqa: E402
import tienda as T  # noqa: E402
from openpyxl import Workbook  # noqa: E402


def fila(barra, cant=1, codigo="RUN1", talle="8.5", facturas=("F1",)):
    return S.Fila(barra, cant, codigo, "X", talle, "NEGRO", "0002", list(facturas))


def test_archivos():
    d = Path(tempfile.mkdtemp())
    v = T.Variante("RUN1", "CALZADO RUN", "NEGRO", "8/5", {"BARRACLI": "0780"}, "0002")
    f = T.FacturaT(cdc="1" * 44, numero="001-001-0000001", campos={"Tipo Documento": "Factura"},
                   items=[{"codigo": "0780", "descripcion": "CALZADO RUN", "cantidad": 2, "unidad": "UNI"}])
    ruta = T.escribir_por_tienda([T.Resultado(f, "B", "")], str(d / "s.xlsx"), ["B"], {"B": T.Catalogo([v])})["B"]
    (x,) = S.leer_filas(ruta)
    assert (x.barra, x.cantidad, x.codigo, x.talle, x.deposito, x.facturas) == ("0780", 2, "RUN1", "8/5", "0002", ["001-001-0000001"])

    def mala(filas, cab=("Código de barras", "Cantidad", "Código", "Talle", "Depósito")):
        wb = Workbook()
        wb.active.title = "Código de barras"
        for r in (cab, *filas):
            wb.active.append(r)
        wb.save(d / "m.xlsx")
        try:
            S.leer_filas(str(d / "m.xlsx"))
        except ValueError as e:
            return str(e)
        raise AssertionError("debía fallar")
    assert "repetido" in mala([("1", 1, "A", "M", "0000"), ("1", 1, "B", "M", "0000")])
    assert "entero" in mala([("1", 1.5, "A", "M", "0000")]) and "entero" in mala([("1", 0, "A", "M", "0000")])
    assert "Depósito" in mala([("1", 1, "A", "M")], ("Código de barras", "Cantidad", "Código", "Talle"))

    filas = [fila("1"), fila("2")]
    r = S.Registro(filas, carpeta=d / "reg")
    r.marcar(filas[0], "cargado")
    r = S.Registro(filas, carpeta=d / "reg")                       # se cortó y se abrió de nuevo
    assert r.estado(filas[0]) == "cargado" and r.sin_confirmar() == 1
    r.confirmar(False)
    assert r.estado(filas[0]) == ""
    r.marcar(filas[0], "cargado")
    r.marcar(filas[1], "omitido", "no existe")
    r.confirmar(True)
    assert r.estado(filas[0]) == "guardado" and r.estado(filas[1]) == "omitido"
    otras = [fila("1", 5, facturas=("F1", "F9")), fila("1", facturas=("F8",)), fila("2")]
    assert S.Registro(otras, carpeta=d / "reg").repetidas(otras) == [otras[0]]
    r.exportar(filas, str(d / "r.csv"))
    assert "omitido;no existe" in (d / "r.csv").read_text(encoding="utf-8-sig")


def test_dudas():
    d = Path(tempfile.mkdtemp())
    cat = T.Catalogo([T.Variante("RUN1", "CALZADO RUN", "NEGRO", t, {"BARRACLI": b} if b else {}, "0002", "1")
                      for t, b in (("8", "780"), ("9", "790"), ("10", ""))] + [T.Variante("SIN", "X", "ROJO", "M", {}, "0002")])
    f = T.FacturaT(cdc="1" * 44, numero="001-001-0000001", campos={"Tipo Documento": "Factura"}, items=[
        {"codigo": "RUN1", "descripcion": "CALZADO RUN", "cantidad": 3}, {"codigo": "SIN", "descripcion": "X", "cantidad": 1},
        {"codigo": "NOESTA", "descripcion": "Y", "cantidad": 1}])
    ruta = T.escribir_por_tienda([T.Resultado(f, "B", "")], str(d / "s.xlsx"), ["B"], {"B": cat})["B"]
    filas, dudas = S.leer_filas(ruta), S.leer_dudas(ruta)
    assert filas == [] and len(dudas) == 3                        # todo dudoso: el Excel igual sirve
    (run,) = [x for x in dudas if x.opciones]
    assert run.cantidad == 3 and [(o.barra, o.stock) for o in run.opciones] == [("780", "1"), ("790", "1")]
    u = run.unidades
    r = S.Registro(filas, carpeta=d / "r", dudas=dudas)
    assert r.sin_elegir(dudas) == [(run, 3)]
    r.elegir(dudas, {u[0]: "780", u[1]: "780"})
    r = S.Registro(filas, carpeta=d / "r", dudas=dudas)           # se guarda
    (e,) = r.elegidas()
    assert (e.barra, e.cantidad, e.talle, e.deposito, e.facturas) == ("780", 2, "8", "0002", ["001-001-0000001"])
    assert r.eleccion() == {u[0]: "780", u[1]: "780"} and r.sin_elegir(dudas) == [(run, 1)]
    r.elegir(dudas, {u[0]: "780", u[1]: "790"})                   # cambia de idea antes de cargar
    assert sorted((x.barra, x.cantidad) for x in r.elegidas()) == [("780", 1), ("790", 1)]
    a = next(x for x in r.elegidas() if x.barra == "780")
    r.marcar(a, "cargado")
    r.elegir(dudas, {u[0]: "790", u[2]: "780"})                   # lo cargado no se toca; el mismo código, otra fila
    es = r.elegidas()
    assert [(x.barra, x.cantidad, r.estado(x)) for x in es] == [("780", 1, "cargado"), ("780", 1, "")]
    assert es[0].clave != es[1].clave and r.unidades_firmes() == {u[0]}
    otra = [fila("780", facturas=("001-001-0000001",))]
    assert S.Registro(otra, carpeta=d / "r").repetidas(otra) == otra
    r.confirmar(False)                                            # no guardó: se puede volver a elegir
    assert not r.unidades_firmes()
    r.exportar(r.elegidas(), str(d / "x.csv"), dudas)
    t = (d / "x.csv").read_text(encoding="utf-8-sig")
    assert "sin elegir talle" in t and t.count("cargar a mano") == 2


def test_azar():
    import random

    d = Path(tempfile.mkdtemp())
    def op(b, stock):
        return S.Fila(b, 1, "RUN1", "X", b, "N", "0000", stock=stock)
    dudas = [S.Duda("1", "RUN1", "X", 4, "m", ["F1"], [op("a", "2"), op("b", "2"), op("c", "0"), op("d", "")]),
             S.Duda("2", "RUN1", "X", 2, "m", ["F2"], [op("a", "2"), op("b", "2")])]
    seguras = [S.Fila("a", 1, "RUN1", "X", "a", "N", "0000")]
    r = S.Registro(seguras, carpeta=d, dudas=dudas)
    r.elegir_al_azar(dudas, seguras, random.Random(1))
    cant = {x.barra: (x.cantidad, x.estimadas) for x in r.elegidas()}
    assert cant == {"a": (1, 1), "b": (2, 2)}                      # nunca más que el stock, contando lo seguro
    assert sum(n for _, n in r.sin_elegir(dudas)) == 3             # sin stock: queda para preguntar
    antes = r.eleccion()
    r = S.Registro(seguras, carpeta=d, dudas=dudas)                # al volver a abrir no cambia de talle
    r.elegir_al_azar(dudas, seguras)
    assert r.eleccion() == antes
    assert "talle estimado" in str(r.elegidas()[0])
    u = next(iter(antes))
    r.elegir(dudas, {**antes, u: "c"}, r.al_azar() - {u})          # la persona corrige uno
    r.quitar_azar(dudas)
    assert r.eleccion() == {u: "c"} and r.elegidas()[0].estimadas == 0
    vistos = set()
    for i in range(30):
        x = S.Registro([], carpeta=d / str(i), dudas=dudas[1:])
        x.elegir_al_azar(dudas[1:], [], random.Random(i))
        vistos |= set(x.eleccion().values())
    assert vistos == {"a", "b"}


# ------------------------------------------------------- navegador real
class _Servidor(BaseHTTPRequestHandler):
    def do_GET(self):  # noqa: N802
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write((Path(__file__).parent / "sisplan_simulado.html").read_bytes())

    def log_message(self, *a):
        pass


def abrir_chrome():
    from selenium import webdriver
    from selenium.webdriver.chrome.service import Service

    op = webdriver.ChromeOptions()
    for a in ("--headless=new", "--no-sandbox", "--window-size=1000,800"):
        op.add_argument(a)
    if os.environ.get("CHROME_BIN"):
        op.binary_location = os.environ["CHROME_BIN"]
    if os.environ.get("CHROMEDRIVER"):
        return webdriver.Chrome(options=op, service=Service(os.environ["CHROMEDRIVER"], service_args=["--disable-build-check"]))
    return webdriver.Chrome(options=op)


def test_navegador(grupo):
    srv = ThreadingHTTPServer(("127.0.0.1", 0), _Servidor)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_port}/sisplan_web/login"
    d = abrir_chrome()
    preguntas = []

    def preguntar(resp, texto, opciones):
        preguntas.append(texto)
        return resp

    def sesion(modo="", resp=1, **kw):
        preguntas.clear()
        S.URL_LOGIN = f"{base}?modo={modo}"
        r = S.SalidaManual(d, partial(preguntar, resp), espera=3, **kw)
        r.abrir_login()
        assert not r.sesion_iniciada()
        d.find_element("css selector", "button").click()
        assert r._esperar(r.sesion_iniciada)
        r.abrir_pantalla()
        return r

    def js(r, x):
        r._ir(r._marco)
        return d.execute_script("return " + x)

    try:
        cab = S.Cabecera("555", "0002", fecha=date(2026, 11, 30))
        if grupo == "1":
            r = sesion()
            assert r.lista()["total"] == 0 or r.lista()["filas"] == []
            assert r.cargar(fila("7801", 3), cab) == ("cargado", "")
            assert [js(r, f"$('{i}').value") for i in ("doc", "fecha", "funcionario", "tipo", "deposito")] == \
                ["555", "2026-11-30", "[00001] - GERAL", "[009] - VENDA LOJA ( SAIDA )", "[0002] - SALON 02"]
            for i in range(12):                                        # más de una página
                assert r.cargar(fila(f"90{i}", i + 1, f"P{i}", "M"), cab)[0] == "cargado", i
            assert js(r, "items.length") == 13 and js(r, "eventos")[:2] == ["7801x3", "900x1"] and not preguntas
            # código que Sisplan no conoce: pregunta y no reintenta
            assert r.cargar(fila("404"), cab)[0] == "omitido" and "não encontrado" in preguntas[-1]
            assert js(r, "eventos").count("404x1") == 1 and "BASURERO" not in js(r, "eventos")
            # el aviso sigue abierto: no carga nada hasta que se cierre
            n = js(r, "eventos.length")
            try:
                r.cargar(fila("7802", 1, talle="9"), cab)
                raise AssertionError("debía detenerse")
            except S.Detenido:
                assert js(r, "eventos.length") == n
            ruta = Path(r.diagnostico(tempfile.mkdtemp()))
            assert (ruta / "pantalla.png").stat().st_size > 1000 and "Quantidade" in (ruta / "marco_1.html").read_text(encoding="utf-8")

        elif grupo == "2":
            r = sesion("limpia")                                       # Sisplan borra la cabecera tras cada fila
            assert r.cargar(fila("7801"), cab)[0] == r.cargar(fila("7802", 2, talle="9"), cab)[0] == "cargado"
            assert js(r, "items.map(x => x[10])") == ["0002", "0002"] and not preguntas
            for modo, texto in (("uno", "no como esperaba"), ("talle", "no como esperaba"), ("mudo", "no cambió")):
                r = sesion(modo)
                assert r.cargar(fila("7801", 2), cab)[0] == "omitido" and texto in preguntas[-1], modo
                assert js(r, "eventos") == ["7801x2"]                  # una sola vez, siempre
        elif grupo == "3":
            r = sesion("divs")                                         # lupas que no son botones: igual las toca
            assert r.cargar(fila("7801"), cab)[0] == "cargado" and not preguntas
            assert js(r, "eventos") == ["7801x1"]                      # ni el tacho, ni texto escrito en esos campos
            assert js(r, "$('tipo').value + $('deposito').value") == "[009] - VENDA LOJA ( SAIDA )[0002] - SALON 02"
            r = sesion("mascara")
            assert r.cargar(fila("7801", 1), cab)[0] == "cargado" and not preguntas
            js(r, "$('btnMenosOuMais').click()")                      # en estorno no carga nada
            n = js(r, "eventos.length")
            try:
                r.cargar(fila("7801", 1), cab)
                raise AssertionError("debía detenerse")
            except S.Detenido as e:
                assert "estorno" in str(e) and js(r, "eventos.length") == n
            r = sesion("suma")                                         # mismo código dos veces: Sisplan suma
            assert r.cargar(fila("7801", 1), cab)[0] == "cargado"
            assert r.cargar(fila("7801", 2), cab) == ("cargado", "se sumó a la fila que ya estaba") and not preguntas
        elif grupo == "6":
            for modo in ("", "enter"):                                 # sale de Documento con el teclado: Sisplan da el LANCTO
                r = sesion(modo)
                assert r.cargar(fila("7801", 1), cab)[0] == "cargado"
                r.revisar_lancamento()
                assert js(r, "$('txtLancamento').value") == "9001" and not preguntas, modo
            r = sesion("sinlanc", resp=1)                              # no lo da: avisa con una sola fila y no lo inventa
            assert r.cargar(fila("7801", 1), cab)[0] == "cargado" and not preguntas
            try:
                r.revisar_lancamento()
                raise AssertionError("debía detenerse")
            except S.Detenido as e:
                assert "LANCTO" in str(e) and js(r, "$('txtLancamento').value") == ""
            ruta = Path(r.diagnostico(tempfile.mkdtemp()))
            texto = (ruta / "lancamento_1.txt").read_text(encoding="utf-8")
            assert "VACIO" in texto and "keydown #doc Tab" in texto and "--- script" in texto and "555" not in texto
        elif grupo == "5":
            r = sesion("lento")                                        # la ventana de cada lupa tarda en cerrarse
            assert r.cargar(fila("7801", 1), cab)[0] == "cargado" and not preguntas
        elif grupo == "4":
            for modo in ("persona", "tarde"):                          # lupa que ignora clics de programa, o recién cargada
                r = sesion(modo)
                assert r.cargar(fila("7801", 1), cab)[0] == "cargado" and not preguntas, modo
                assert "BASURERO" not in js(r, "eventos")
            assert any("no hizo nada" in t for t in r.traza)
            r = sesion("sorda", resp=1)                                # no puede elegir: pide ayuda y no carga
            try:
                r.cargar(fila("7801"), cab)
                raise AssertionError("debía detenerse")
            except S.Detenido:
                assert "con la lupa" in preguntas[-1] and js(r, "eventos") == []
            r = sesion()
            try:
                r.cargar(fila("7801"), S.Cabecera("1", "0009"))
                raise AssertionError("debía detenerse")
            except S.Detenido as e:
                assert "0009" in str(e) and js(r, "eventos") == []
    finally:
        d.quit()
        srv.shutdown()


if __name__ == "__main__":
    test_archivos()
    test_dudas()
    test_azar()
    if os.environ.get("NAVEGADOR"):
        test_navegador(os.environ["NAVEGADOR"])
    print("OK")
