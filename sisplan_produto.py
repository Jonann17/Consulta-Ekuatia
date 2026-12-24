"""RPA de consulta: Sisplan Web › Cadastros › Produto. Escribe cada código de un Excel en «Pesquisar» y lee el resultado.

Solo consulta: no toca Incluir, Alterar ni ningún otro botón de la pantalla.
"""
from __future__ import annotations

import csv
import io
import re
import time
from dataclasses import dataclass, field

import sisplan_web as W
from tienda import _norm

NOMBRES_CODIGO = ("CODIGO DE BARRAS", "BARRACLI", "CODIGO PRODUTO", "CODIGO PRODUCTO", "CODIGO", "CODITM", "COD", "BARRA", "REFERENCIA")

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

        crudo = open(ruta, "rb").read()
        if not crudo.startswith(b"PK"):
            raise ValueError("Es un Excel de formato antiguo. Ábrelo en Excel y guárdalo como .xlsx.")
        # se lee por contenido: hay sistemas que exportan .xlsx con la extensión .xls
        libro = load_workbook(io.BytesIO(crudo), read_only=True, data_only=True)
        filas = [[_texto(c) for c in f] for f in libro.worksheets[0].iter_rows(values_only=True)]
        libro.close()
    filas = [f for f in filas if any(f) and not re.match(r"TOTAL( GENERAL)?$", _norm(next(filter(None, f))))]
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


# ------------------------------------------------------------- pedido con códigos de barras por talle
LETRAS = {"XXS": "PPP", "XS": "PP", "S": "P", "M": "M", "L": "G", "XL": "GG", "XXL": "2GG", "2XL": "2GG", "3XL": "3GG"}


@dataclass
class Producto:
    codigo: str
    descripcion: str
    talles: list[tuple[str, str, str]] = field(default_factory=list)  # (talle del pedido, talle en Sisplan, código de barras)
    avisos: list[str] = field(default_factory=list)


def talle_sisplan(talle: str, otros: list[str] = ()) -> str | None:
    """Como lo escribe Sisplan: 105 → 10/5, 85 → 8/5, S → P, XL → GG. None si no se puede saber."""
    t = _norm(talle).replace(",", ".")
    if t in LETRAS:
        return LETRAS[t]
    m = re.fullmatch(r"(\d+)[./]5", t)
    if m:
        return f"{int(m[1])}/5"
    if not t.isdigit():
        return None
    n = int(t)
    if n % 10 == 5 and (55 <= n <= 95 or 105 <= n <= 155):
        return f"{n // 10}/5"
    if n in (15, 25, 35, 45):  # 4,5 de calzado o talle 45: lo dicen los otros talles del producto
        enteros = [int(o) for o in map(_norm, otros) if o.isdigit() and int(o) % 10 != 5]
        if enteros and max(enteros) < 15:
            return f"{n // 10}/5"
        return str(n) if enteros and min(enteros) > 15 else None
    return str(n) if n < 60 else None


def leer_pedido(ruta: str) -> list[Producto]:
    """Agrupa el pedido por producto: un código de barras por talle."""
    columnas, filas = leer_tabla(ruta)
    normales = [_norm(c) for c in columnas]
    faltan = [c for c in ("CODITM", "CODITMALTERNATIVOCT", "CODTAL") if c not in normales]
    if faltan:
        raise ValueError("Al pedido le faltan columnas: " + ", ".join(faltan))
    i_cod, i_bar, i_tal = (normales.index(c) for c in ("CODITM", "CODITMALTERNATIVOCT", "CODTAL"))
    i_desc = normales.index("DESCRIPCION") if "DESCRIPCION" in normales else None
    grupos: dict[str, list] = {}
    for f in filas:
        if f[i_cod]:
            grupos.setdefault(f[i_cod], []).append(f)
    usos: dict[str, set] = {}
    for f in filas:
        usos.setdefault(f[i_bar], set()).add((f[i_cod], f[i_tal]))
    productos = []
    for codigo, fs in grupos.items():
        p = Producto(codigo, fs[0][i_desc] if i_desc is not None else "")
        vistos: dict[str, str] = {}
        for f in fs:
            talle, barra = f[i_tal], f[i_bar]
            destino = talle_sisplan(talle, [x[i_tal] for x in fs])
            if not destino:
                p.avisos.append(f"No sé qué talle de Sisplan es «{talle}»")
            elif not re.fullmatch(r"\d{8,14}", barra):
                p.avisos.append(f"Talle {talle}: código de barras inválido «{barra}»")
            elif len(usos[barra]) > 1:
                p.avisos.append(f"Talle {talle}: el código {barra} está repetido en el pedido")
            elif vistos.get(destino, barra) != barra:
                p.avisos.append(f"Talle {talle}: tiene dos códigos de barras distintos")
            elif destino not in vistos:
                vistos[destino] = barra
                p.talles.append((talle, destino, barra))
        productos.append(p)
    return productos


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
