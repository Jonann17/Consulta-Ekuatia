"""RPA de códigos de barras: Sisplan Web › Cadastros › Produto › Gera Barras.

Busca cada producto del pedido, escribe en BARRACLI el código de barras de cada talle y toca «Confirmar». Si algún talle
del pedido no está en Sisplan, cierra la ventana sin guardar, lo anota y sigue con el próximo.
"""
from __future__ import annotations

import csv
import io
import re
import time
from dataclasses import dataclass, field

import sisplan_web as W
from tienda import _norm

# Número de columna por su encabezado, que puede traer pegado el texto de su filtro.
_JS = W._JS + r"""
var columna = function (h, n) { var i = h.indexOf(n); if (i >= 0) return i;
    return h.findIndex(function (x) { return x.indexOf(n + ' ') === 0; }); };
var titulos = function (t) { return todos('th', t).map(function (x) { return norm(x.textContent); }); };
"""
# Tabla de productos: [encabezados, filas]. Con desplazamiento, el encabezado puede estar en otra tabla.
JS_PRODUCTOS = _JS + r"""
var enc = null, filas = [];
todos('table').forEach(function (t) {
    var h = todos('th', t).map(function (x) { return (x.textContent || '').replace(/\s+/g, ' ').trim(); });
    if (columna(titulos(t), 'CODIGO PRODUTO') < 0) return;
    enc = enc || h;
    Array.from(t.tBodies).forEach(function (b) { Array.from(b.rows).forEach(function (r) {
        if (r.cells.length === enc.length && visible(r)) filas.push(Array.from(r.cells).map(function (c) {
            return (c.innerText || '').trim().split('\n')[0].trim(); }));
    }); });
});
return enc ? { enc: enc, filas: filas } : null;
"""
# Campo «Pesquisar». Se marca al encontrarlo: al escribir, la página puede cambiarle el texto de ayuda.
JS_PESQUISAR = _JS + r"""
if (columna(titulos(document), 'CODIGO PRODUTO') < 0) return null;
var es = todos('input:not([type]), input[type=text], input[type=search]').filter(function (x) {
    return visible(x) && !x.disabled && !x.readOnly && !x.closest('td, th, .modal, [role=dialog]'); });
var datos = function (x) { return norm([x.placeholder, x.title, x.getAttribute('aria-label'), x.id, x.name, x.className].join(' ')); };
var el = es.filter(function (x) { return x.hasAttribute('data-rpa-pesquisar'); })[0] ||
    es.filter(function (x) { return /^PESQUISAR/.test(norm(x.placeholder)); })[0] ||
    es.filter(function (x) { return x.type === 'search'; })[0] ||
    es.filter(function (x) { return arguments_[0] && norm(x.value) === norm(arguments_[0]); })[0] ||
    es.filter(function (x) { return /PESQUIS|SEARCH|BUSCA/.test(datos(x)); })[0] || (es.length === 1 ? es[0] : null);
if (el) el.setAttribute('data-rpa-pesquisar', '1');
return el || null;
""".replace("arguments_[0]", "previo").replace("var es =", "var previo = arguments[0], es =", 1)
# Botón con el código en la fila del producto: abre el menú (Editar, Excluir, Gera Barras…).
JS_CHIP = _JS + r"""
var codigo = norm(arguments[0]), col = -1, celdas = [];
todos('table').forEach(function (t) {
    var i = columna(titulos(t), 'CODIGO PRODUTO');
    if (i < 0) return;
    if (col < 0) col = i;
    todos('tbody tr', t).forEach(function (r) {
        var c = r.cells[col];
        if (c && visible(r) && norm((c.innerText || '').trim().split('\\n')[0]) === codigo) celdas.push(c);
    });
});
if (celdas.length !== 1) return null;
return todos('button, a, [role=button], [data-toggle], [data-bs-toggle]', celdas[0]).filter(visible)[0] ||
       todos('*', celdas[0]).filter(function (e) { return visible(e) && norm(e.textContent) === codigo; }).pop() || celdas[0];
"""
JS_MENU = _JS + r"""
return todos('a, button, li, div, span').filter(function (e) {
    return visible(e) && norm(e.textContent) === 'GERA BARRAS'; }).pop() || null;
"""
# Ventana «Barra - Cadastro de Itens de Estoque».
_VENTANA = _JS + r"""
var titulo = todos('h1, h2, h3, h4, h5, h6, div, span, p').filter(function (e) {
    return visible(e) && /^BARRA - CADASTRO DE ITENS/.test(norm(e.textContent)) && norm(e.textContent).length < 60; }).pop();
var ventana = titulo && (titulo.closest('.modal, [role=dialog], .modal-dialog') || null);
for (var p = titulo && titulo.parentElement; p && !ventana; p = p.parentElement)
    if (columna(titulos(p), 'BARRACLI') >= 0) ventana = p;
var enc = null, filas = [];
if (ventana) todos('table', ventana).forEach(function (t) {
    var h = titulos(t);
    if (columna(h, 'BARRACLI') >= 0 && columna(h, 'TAM') >= 0) enc = enc || h;
});
if (enc) todos('tbody tr', ventana).forEach(function (r) {
    if (r.cells.length === enc.length && r.cells[columna(enc, 'BARRACLI')].querySelector('input')) filas.push(r); });
var celda = function (r, n) { return r.cells[columna(enc, n)]; };
"""
JS_BARRAS = _VENTANA + r"""
if (!ventana) return null;
var m = /(\d+)\s+REGISTRO/.exec(norm(ventana.innerText));
return { codigos: todos('input', ventana).filter(function (x) { return !x.closest('td, th'); }).map(function (x) { return x.value.trim(); }),
    total: m ? +m[1] : null,
    filas: filas.map(function (r) { return { talle: (celda(r, 'TAM').innerText || '').trim(), color: (celda(r, 'COR') || {}).innerText || '',
        barra: celda(r, 'BARRACLI').querySelector('input').value.trim() }; }) };
"""
JS_BARRACLI = _VENTANA + "return filas[arguments[0]] ? celda(filas[arguments[0]], 'BARRACLI').querySelector('input') : null;"
JS_CONFIRMAR = _VENTANA + r"""
return ventana ? todos('button, a, input[type=button], input[type=submit]', ventana).filter(function (b) {
    return visible(b) && norm(b.textContent || b.value) === 'CONFIRMAR'; })[0] || null : null;
"""
JS_CERRAR = _VENTANA + r"""
return ventana ? todos('.btn-close, .close, [data-dismiss=modal], [data-bs-dismiss=modal], [aria-label=Close], button, a, span', ventana)
    .filter(function (b) { return visible(b) && (b.matches('.btn-close, .close, [data-dismiss=modal], [data-bs-dismiss=modal], [aria-label=Close]')
        || /^[×✕✖xX]$/.test(b.textContent.trim())); })[0] || null : null;
"""
# Aviso que aparece al confirmar: [texto, botón para cerrarlo o null].
JS_RESPUESTA = _JS + r"""
var a = todos('.swal2-popup, .swal-modal, .sweet-alert, .toast, .alert-danger, .alert-success').filter(visible)[0];
if (!a) return null;
var bs = todos('button', a).filter(visible);
return [(a.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 400), bs.length === 1 ? bs[0] : null, bs.length];
"""
# La opción del buscador de pantallas, por su ruta: «Produto» solo también es el nombre de un menú.
JS_OPCION = _JS + r"""
return todos('*').filter(function (e) { return visible(e) && /^CADASTROS\W+PRODUTO\W+PRODUTO$/.test(norm(e.textContent)); }).pop() || null;
"""


def _texto(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str("" if v is None else v).strip()


def leer_tabla(ruta: str) -> tuple[list[str], list[list[str]]]:
    """Encabezados y filas del archivo, sin las vacías ni la del total."""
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
    return filas[0], filas[1:]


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
    if t in LETRAS.values():
        return t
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


class CargaBarras(W.SalidaManual):
    """Usa la navegación del robot de salidas, en otra pantalla."""

    def abrir_pantalla(self):
        self._abrir("Produto", "produto", lambda: self._buscar(JS_PESQUISAR), "Cadastros › Produto › Produto", JS_OPCION)

    def _leer(self) -> dict:
        if (self._buscar(W.JS_AVISO) or {}).get("cargando"):
            return {}
        return self._buscar(JS_PRODUCTOS) or {}

    _buscado = ""

    def _escribir_busqueda(self, codigo: str) -> bool:
        """Escribe el código en «Pesquisar». Sisplan busca solo: no hace falta Enter."""
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        campo = lambda: self._buscar(JS_PESQUISAR, self._buscado)  # noqa: E731
        quedo = lambda: ((campo() or None) and self.d.execute_script(  # noqa: E731
            "return arguments[0].value.trim()", campo())) == codigo
        for intento in range(3):
            el = self._esperar(campo, 8)
            if not el:
                continue
            try:
                if intento < 2:
                    self._clic(el)
                    self.d.execute_script("arguments[0].select()", el)
                    el.send_keys(Keys.DELETE)
                    el.send_keys(codigo)
                else:
                    self.d.execute_script(W.JS_VALOR + "e.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true }));", el, codigo)
                self._buscado = codigo
                if self._esperar(quedo, 1.5):
                    return True
            except WebDriverException:  # la página redibujó el campo mientras se escribía
                if self.cerrado():
                    raise W.Detenido("Se cerró el navegador.") from None
        return False

    def consultar(self, codigo: str) -> tuple[str, list[str], list[list[str]]]:
        """(estado, encabezados, filas) de lo que muestra Sisplan al buscar ese código."""
        self._esperar(lambda: self._leer())
        antes = self._leer().get("filas")
        if not self._escribir_busqueda(codigo):
            if self.preguntar(f"No pude escribir en «Pesquisar».\n\nEscribe tú {codigo} en ese campo de Sisplan y toca "
                              "«Ya lo escribí». El robot sigue desde ahí.", ["Ya lo escribí", "Detener"]) != 0:
                raise W.Detenido("Detenido por ti.")
        self._buscado = codigo

        buscado, inicio, visto, desde = _norm(codigo), time.time(), None, time.time()
        while True:
            if self.cancelado():
                raise W.Detenido("Detenido por ti.")
            t = self._leer()
            if t:
                claves = [i for i, h in enumerate(t["enc"]) if re.match(r"CODIGO ?(PRODUTO|2)\b", _norm(h))]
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

    # --------------------------------------------------------- Gera Barras
    def _abrir_barras(self, codigo: str) -> dict:
        """Abre «Gera Barras» de ese producto y devuelve lo que muestra la ventana."""
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        def teclado(b):
            self.d.execute_script("arguments[0].focus()", b)
            b.send_keys(Keys.ENTER)

        opcion = None
        for abrir in (self._clic, teclado, self._clic):
            opcion = self._buscar(JS_MENU)
            chip = None if opcion else self._esperar(lambda: self._buscar(JS_CHIP, codigo), 5)
            if chip:
                try:
                    abrir(chip)
                except WebDriverException:
                    if self.cerrado():
                        raise W.Detenido("Se cerró el navegador.") from None
                opcion = self._esperar(lambda: self._buscar(JS_MENU), 3)
            if opcion:
                break
        if not opcion:
            raise RuntimeError("no se abrió el menú del producto")
        self._clic(opcion)

        def lista():
            v = self._buscar(JS_BARRAS)
            return v if v and v["filas"] and not (self._buscar(W.JS_AVISO) or {}).get("cargando") else None

        v = self._esperar(lista)
        if not v:
            raise RuntimeError("no se abrió la ventana «Gera Barras» o no tiene talles")
        while True:  # la lista puede llegar en partes
            time.sleep(0.5)
            otra = lista()
            if otra == v:
                break
            v = otra or v
        if _norm(codigo) not in map(_norm, v["codigos"]):
            raise RuntimeError(f"la ventana «Gera Barras» no es la de {codigo}")
        return v

    def _cerrar_barras(self):
        for _ in range(3):
            if not self._buscar(JS_BARRAS):
                return
            x = self._buscar(JS_CERRAR)
            if x:
                self._clic(x)
            if self._esperar(lambda: not self._buscar(JS_BARRAS), 4):
                time.sleep(0.3)
                return
        if self.preguntar("No pude cerrar la ventana «Barra - Cadastro de Itens de Estoque».\n\nCiérrala tú con la ✕, sin "
                          "confirmar, y toca «Ya la cerré».", ["Ya la cerré", "Detener"]) != 0 or self._buscar(JS_BARRAS):
            raise W.Detenido("Quedó abierta la ventana de códigos de barras.")

    def _escribir_barra(self, n: int, barra: str):
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        quedo = lambda: self._buscar(JS_BARRAS)["filas"][n]["barra"] == barra  # noqa: E731
        el = self._buscar(JS_BARRACLI, n)
        try:
            self._clic(el)
            self.d.execute_script("arguments[0].select()", el)
            el.send_keys(Keys.DELETE)
            el.send_keys(barra)
            el.send_keys(Keys.TAB)  # al salir del campo, la página toma el valor
        except WebDriverException:
            if self.cerrado():
                raise W.Detenido("Se cerró el navegador.") from None
        if not self._esperar(quedo, 1):
            self.d.execute_script(W.JS_VALOR, self._buscar(JS_BARRACLI, n), barra)
            if not self._esperar(quedo, 1):
                raise RuntimeError(f"Sisplan no aceptó el código {barra}")

    def cargar_producto(self, p: Producto, revisar: bool = False) -> tuple[str, str]:
        """(estado, detalle). Estados: Cargado, Ya estaba, No encontrado, No coincide, Error."""
        if p.avisos:
            return "No coincide", "; ".join(p.avisos)
        self._cerrar_barras()
        for _ in range(2):  # si no aparece, se busca otra vez antes de darlo por perdido
            if self._buscar(JS_CHIP, p.codigo):
                break
            estado = self.consultar(p.codigo)[0]
            if self._esperar(lambda: self._buscar(JS_CHIP, p.codigo), 2):
                break
        else:
            if estado.startswith("Sin respuesta"):
                raise RuntimeError("Sisplan no respondió a la búsqueda")
            return "No encontrado", "el producto no aparece en Sisplan"
        try:
            v = self._abrir_barras(p.codigo)
            destino, problemas = casar(p, v["filas"])
            if problemas:
                if v["total"] and v["total"] > len(v["filas"]):
                    problemas.append(f"la ventana muestra {len(v['filas'])} de {v['total']} talles")
                return "No coincide", "; ".join(problemas)
            faltan = {n: b for n, b in destino.items() if v["filas"][n]["barra"] != b}
            if not faltan:
                return "Ya estaba", ""
            for n, b in faltan.items():
                self._escribir_barra(n, b)
            esperado = [destino.get(n, f["barra"]) for n, f in enumerate(v["filas"])]
            if [f["barra"] for f in self._buscar(JS_BARRAS)["filas"]] != esperado:
                raise RuntimeError("los códigos no quedaron como debían; no se guardó")
            if revisar and self.preguntar(
                    f"Primer producto: {p.codigo}.\n\nMira en Sisplan que cada talle tenga su código en BARRACLI. Si está bien, "
                    "el robot toca «Confirmar» y sigue solo con los demás.", ["Está bien: confirmar y seguir", "Detener"]) != 0:
                raise W.Detenido("Detenido por ti. Ese producto no se guardó.")
            boton = self._buscar(JS_CONFIRMAR)
            if not boton:
                raise RuntimeError("no encontré el botón «Confirmar»; no se guardó")
            self._clic(boton)
            aviso = self._respuesta_confirmar()
            boton = None if aviso else self._buscar(JS_CONFIRMAR)
            if boton:  # no pasó nada: se toca otra vez, con el teclado, como una persona
                from selenium.webdriver.common.keys import Keys

                self.d.execute_script("arguments[0].focus()", boton)
                boton.send_keys(Keys.ENTER)
                aviso = self._respuesta_confirmar()
            # la prueba de que se guardó es volver a abrirlo
            self._cerrar_barras()
            v = self._abrir_barras(p.codigo)
            destino, problemas = casar(p, v["filas"])
            if problemas or any(v["filas"][n]["barra"] != b for n, b in destino.items()):
                return "Error", "Sisplan no guardó los códigos" + (f": {aviso}" if aviso else "")
            return "Cargado", ""
        finally:
            if not self.cerrado() and not self.cancelado():
                self._cerrar_barras()

    def _respuesta_confirmar(self) -> str:
        """Espera lo que Sisplan muestre después de «Confirmar». Devuelve el texto del aviso, si hubo."""
        texto = ""

        def lista():
            if (self._buscar(W.JS_AVISO) or {}).get("cargando"):
                return None
            return self._buscar(JS_RESPUESTA) or not self._buscar(JS_BARRAS)

        time.sleep(0.5)
        for _ in range(4):
            r = self._esperar(lista, 6)
            if not isinstance(r, list):
                break
            texto = r[0]
            if r[2] > 1:  # una pregunta: la contesta la persona
                if self.preguntar(f"Sisplan pregunta:\n\n{texto}\n\nContéstalo tú en el navegador.",
                                  ["Ya lo contesté", "Detener"]) != 0:
                    raise W.Detenido("Detenido por ti.")
            elif r[1]:
                self._clic(r[1])
            else:  # aviso que se va solo
                self._esperar(lambda: not self._buscar(JS_RESPUESTA), 8)
            time.sleep(0.5)
        return texto


def casar(p: Producto, filas: list[dict]) -> tuple[dict[int, str], list[str]]:
    """Fila de Sisplan para cada talle del pedido, y los motivos por los que no se puede cargar."""
    destino, problemas = {}, []
    talles = [talle_en_sisplan(f["talle"]) for f in filas]
    for talle, buscado, barra in p.talles:
        donde = [n for n, t in enumerate(talles) if t == buscado]
        if not donde:
            problemas.append(f"el talle {talle} ({buscado}) no está en Sisplan")
        elif len(donde) > 1:
            problemas.append(f"el talle {talle} ({buscado}) está {len(donde)} veces en Sisplan (¿varios colores?)")
        elif filas[donde[0]]["barra"] not in ("", barra):
            problemas.append(f"el talle {talle} ({buscado}) ya tiene otro código: {filas[donde[0]]['barra']}")
        else:
            destino[donde[0]] = barra
    if problemas:
        problemas.append("talles en Sisplan: " + ", ".join(f["talle"] for f in filas))
    return destino, problemas


def talle_en_sisplan(talle: str) -> str:
    """8/5, 8.5 y 8,5 son el mismo talle. Los dobles (G/GG, P/M, 37/38) quedan como están y no coinciden con ninguno."""
    return re.sub(r"^0*(\d+)[.,/]5$", r"\1/5", _norm(talle))


def escribir(ruta: str, resultados: list[tuple[Producto, str, str]]):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    libro = Workbook()
    todos, revisar = libro.active, libro.create_sheet("Para revisar")
    todos.title = "Resultado"
    for h in (todos, revisar):
        h.append(["Código", "Descripción", "Talle pedido", "Talle Sisplan", "Código de barras", "Estado", "Detalle"])
        h.freeze_panes = "A2"
        for col, ancho in zip("ABCDEFG", (16, 36, 13, 13, 18, 16, 80)):
            h.column_dimensions[col].width = ancho
    for p, estado, detalle in resultados:
        for talle, destino, barra in p.talles or [("", "", "")]:
            for h in (todos,) if estado in ("Cargado", "Ya estaba") else (todos, revisar):
                h.append([p.codigo, p.descripcion, talle, destino, barra, estado, detalle])
    for h in (todos, revisar):
        for c in h[1]:
            c.font = Font(bold=True)
        for fila in h.iter_rows(min_row=2):
            for c in fila:
                c.data_type = "s"  # los códigos quedan como texto, con sus ceros
    libro.save(ruta)
