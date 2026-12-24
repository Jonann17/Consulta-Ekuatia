"""RPA de consulta: Sisplan Web › Cadastros › Produto. Escribe cada código de un Excel en «Pesquisar» y lee el resultado.

Solo consulta: no toca Incluir, Alterar ni ningún otro botón de la pantalla.
"""
from __future__ import annotations

import csv
import re
import time

import sisplan_web as W
from tienda import _norm

NOMBRES_CODIGO = ("CODIGO DE BARRAS", "BARRACLI", "CODIGO PRODUTO", "CODIGO PRODUCTO", "CODIGO", "COD", "BARRA", "REFERENCIA")

# Tabla de productos: [encabezados, filas]. Con desplazamiento, el encabezado puede estar en otra tabla.
JS_PRODUCTOS = W._JS + r"""
var enc = null, filas = [];
todos('table').forEach(function (t) {
    var h = todos('th', t).map(function (x) { return (x.textContent || '').replace(/\s+/g, ' ').trim(); });
    if (!h.some(function (x) { return norm(x) === 'CODIGO PRODUTO'; })) return;
    enc = enc || h;
    Array.from(t.tBodies).forEach(function (b) { Array.from(b.rows).forEach(function (r) {
        if (r.cells.length === enc.length && visible(r)) filas.push(Array.from(r.cells).map(function (c) {
            return (c.innerText || '').trim().split('\n')[0].trim(); }));
    }); });
});
return enc ? { enc: enc, filas: filas } : null;
"""
JS_PESQUISAR = W._JS + r"""
if (!todos('th').some(function (x) { return norm(x.textContent) === 'CODIGO PRODUTO'; })) return null;
return todos('input').filter(function (x) { return visible(x) && /^PESQUISAR/.test(norm(x.placeholder)); })[0] ||
       todos('input[type=search]').filter(visible)[0] || null;
"""
# La opción del buscador de pantallas, por su ruta: «Produto» solo también es el nombre de un menú.
JS_OPCION = W._JS + r"""
return todos('*').filter(function (e) { return visible(e) && /^CADASTROS\W+PRODUTO\W+PRODUTO$/.test(norm(e.textContent)); }).pop() || null;
"""


def _texto(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str("" if v is None else v).strip()


def leer_tabla(ruta: str) -> tuple[list[str], list[list[str]]]:
    """Columnas y filas del archivo. Si la primera fila no es un encabezado, las columnas se llaman «Columna 1»…"""
    if ruta.lower().endswith((".csv", ".txt")):
        crudo = open(ruta, "rb").read()
        try:
            texto = crudo.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = crudo.decode("cp1252", "replace")
        primera = texto.split("\n", 1)[0]
        sep = max(";,\t", key=primera.count)
        filas = [[_texto(c) for c in f] for f in csv.reader(texto.splitlines(), delimiter=sep)]
    else:
        from openpyxl import load_workbook

        libro = load_workbook(ruta, read_only=True, data_only=True)
        filas = [[_texto(c) for c in f] for f in libro.worksheets[0].iter_rows(values_only=True)]
        libro.close()
    filas = [f for f in filas if any(f)]
    if not filas:
        raise ValueError("El archivo está vacío.")
    ancho = max(map(len, filas))
    filas = [f + [""] * (ancho - len(f)) for f in filas]
    if any(re.search(r"\d", c) for c in filas[0]) and not any(_norm(c) in NOMBRES_CODIGO for c in filas[0]):
        return [f"Columna {i + 1}" for i in range(ancho)], filas
    return [c or f"Columna {i + 1}" for i, c in enumerate(filas[0])], filas[1:]


def columna_codigo(columnas: list[str]) -> int:
    normales = [_norm(c) for c in columnas]
    return next((normales.index(n) for n in NOMBRES_CODIGO if n in normales), 0)


def codigos(filas: list[list[str]], columna: int) -> list[str]:
    """Sin vacíos ni repetidos, en el orden del archivo."""
    return list(dict.fromkeys(f[columna] for f in filas if f[columna]))


class ConsultaProducto(W.SalidaManual):
    def abrir_pantalla(self):
        self._abrir("Produto", "produto", lambda: self._buscar(JS_PESQUISAR), "Cadastros › Produto › Produto", JS_OPCION)

    def _leer(self) -> dict:
        if (self._buscar(W.JS_AVISO) or {}).get("cargando"):
            return {}
        return self._buscar(JS_PRODUCTOS) or {}

    def consultar(self, codigo: str) -> tuple[str, list[str], list[list[str]]]:
        """(estado, encabezados, filas) de lo que muestra Sisplan al buscar ese código."""
        from selenium.webdriver.common.keys import Keys

        self._esperar(lambda: self._leer())
        antes = self._leer().get("filas")
        el = self._esperar(lambda: self._buscar(JS_PESQUISAR))
        if not el:
            raise W.Detenido("No encontré el campo «Pesquisar» en la pantalla Produto.")
        self._clic(el)
        self.d.execute_script("arguments[0].select()", el)
        el.send_keys(Keys.DELETE)
        el.send_keys(codigo)
        if (el.get_property("value") or "").strip() != codigo:
            self.d.execute_script(W.JS_VALOR, el, codigo)
        el.send_keys(Keys.ENTER)

        buscado, inicio, visto, desde = _norm(codigo), time.time(), None, time.time()
        while True:
            if self.cancelado():
                raise W.Detenido("Detenido por ti.")
            t = self._leer()
            if t:
                claves = [i for i, h in enumerate(t["enc"]) if _norm(h) in ("CODIGO PRODUTO", "CODIGO2")]
                exactas = [f for f in t["filas"] if any(_norm(f[i]) == buscado for i in claves)]
                if exactas:
                    return "Encontrado", t["enc"], exactas
                if t["filas"] != visto:
                    visto, desde = t["filas"], time.time()
                # sin coincidencia exacta: vale cuando la lista ya cambió y quedó quieta
                quieta = time.time() - desde
                if (visto != antes and quieta > 1.5) or (quieta > 6 and time.time() - inicio > 6):
                    if not visto:
                        return "No encontrado", t["enc"], []
                    if visto == antes:
                        return "Sin respuesta: la lista no cambió", t["enc"], []
                    return ("Revisar: apareció por otro dato" if len(visto) == 1 else f"Revisar: {len(visto)} parecidos"), t["enc"], visto
            if time.time() - inicio > 40:
                return "Sin respuesta de Sisplan", [], []
            time.sleep(0.25)


def escribir(ruta: str, resultados: list[tuple[str, str, list[str], list[list[str]]]]):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    enc = []
    for _, _, e, _ in resultados:
        enc += [h for h in e if h and h not in enc]
    libro = Workbook()
    h = libro.active
    h.title = "Productos"
    h.append(["Código buscado", "Estado"] + enc)
    for codigo, estado, e, filas in resultados:
        for f in filas or [[]]:
            d = dict(zip(e, f))
            h.append([codigo, estado] + [d.get(x, "") for x in enc])
    for c in h[1]:
        c.font = Font(bold=True)
    h.freeze_panes = "A2"
    for fila in h.iter_rows(min_row=2):
        for c in fila:
            c.data_type = "s"  # los códigos quedan como texto, con sus ceros
    for col, ancho in zip("ABCDE", (22, 30, 22, 14, 50)):
        h.column_dimensions[col].width = ancho
    libro.save(ruta)
