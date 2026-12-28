"""RPA de salida de inventario: Sisplan Web › Movimentações › Produto › Saída Manual Prod.

La persona inicia sesión y confirma; después el robot abre la pantalla, llena la
cabecera y, por cada talle, pone la cantidad y luego el código de barras. No
guarda: al final la persona revisa la lista en Sisplan y guarda.

Los campos se ubican por el texto que se ve en pantalla, en la página o en
cualquiera de sus marcos (cada pestaña de Sisplan puede ser uno). Ante cualquier
cosa que no reconoce se detiene y pregunta; nunca repite un código por su cuenta,
porque descontaría stock dos veces.
"""
from __future__ import annotations

import csv
import hashlib
import json
import os
import random
import re
import time
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import tienda

URL_LOGIN = "https://web-newyork.clientes.sisplan.info/sisplan_web/login"
PANTALLA = "Saída Manual Prod."
DEPOSITOS = {"0000": "SALON", "0002": "SALON 02", "0004": "DEPOSITO", "0005": "DEPOSITO 02",
             "0001": "DEFECTO", "0003": "DEFECTO 02"}
TIPOS_SAIDA = {"009": "VENDA LOJA ( SAIDA )", "003": "SAIDA MANUAL", "001": "ACERTO DE ESTOQUE ( INVENTARIO )"}
FUNCIONARIO = "00001"


class Detenido(Exception):
    """La persona detuvo la carga, o no se puede seguir con seguridad."""


# ------------------------------------------------------------------- Excel
@dataclass
class Fila:
    barra: str
    cantidad: int
    codigo: str
    descripcion: str
    talle: str
    color: str
    deposito: str = ""
    facturas: list[str] = field(default_factory=list)
    clave: str = ""  # identifica la fila en el registro; una elegida a mano puede repetir el código de barras
    stock: str = ""
    estimadas: int = 0  # unidades cuyo talle se eligió al azar

    def __post_init__(self):
        self.clave = self.clave or self.barra

    def __str__(self):
        return f"{self.barra} · {self.codigo} · talle {self.talle} · {self.cantidad} u." + (
            f" · talle estimado ({self.estimadas} de {self.cantidad})" if self.estimadas else "")


@dataclass
class Duda:
    """Venta de la que no se sabe el talle. opciones: los talles en stock que se pueden cargar."""
    numero: str
    codigo: str
    descripcion: str
    cantidad: int
    motivo: str
    facturas: list[str]
    opciones: list[Fila] = field(default_factory=list)

    @property
    def unidades(self) -> list[str]:
        """Una clave por unidad vendida: cada una puede ser de un talle distinto."""
        return [f"{self.numero}-{i}" for i in range(1, self.cantidad + 1)] if self.opciones else []


def leer_dudas(ruta: str) -> list[Duda]:
    """Hoja «Falta talle» con las opciones de «Opciones de talle» ([] si el Excel no las tiene)."""
    from openpyxl import load_workbook

    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        if not {"Falta talle", "Opciones de talle"} <= set(wb.sheetnames):
            return []

        def tabla(nombre):
            filas = wb[nombre].iter_rows(values_only=True)
            cab = [str(c) for c in next(filas, ())]
            for f in filas:
                yield {c: "" if x is None else str(x).strip() for c, x in zip(cab, f)}

        dudas = {}
        for f in tabla("Falta talle"):
            cant = float(f["Cantidad"] or 0)
            if cant > 0:
                # una cantidad con decimales no se puede repartir por talle: queda sin opciones, a mano
                dudas[f["Nº"]] = Duda(f["Nº"], f["Código"], f["Descripción"], int(cant) if cant == int(cant) else 0,
                                      f["Motivo"], [x for x in f["Nros. de factura"].split(", ") if x])
        for f in tabla("Opciones de talle"):
            d = dudas.get(f["Nº"])
            if d and d.cantidad:
                d.opciones.append(Fila(f["Código de barras"], 1, f["Código"], f["Descripción"], f["Talle"], f["Color"],
                                       f["Depósito"], stock=f["Stock"]))
        return list(dudas.values())
    finally:
        wb.close()


def leer_filas(ruta: str) -> list[Fila]:
    """Hoja «Código de barras» del Excel de una tienda."""
    from openpyxl import load_workbook

    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        if "Código de barras" not in wb.sheetnames:
            raise ValueError("Este Excel no tiene la hoja «Código de barras». Usa el archivo de una tienda que genera el "
                             "Comprobador de tienda con el stock de Sisplan como base de productos.")
        datos = [tuple(f) for f in wb["Código de barras"].iter_rows(values_only=True)]
    finally:
        wb.close()
    col = {str(c): i for i, c in enumerate(datos[0] if datos else ())}
    faltan = [c for c in ("Código de barras", "Cantidad", "Código", "Talle", "Depósito") if c not in col]
    if faltan:
        raise ValueError(f"A la hoja «Código de barras» le falta: {', '.join(faltan)}. Vuelve a generar el Excel con "
                         "el Comprobador de tienda de esta versión.")

    def v(f, c):
        i = col.get(c)
        return "" if i is None or i >= len(f) or f[i] is None else str(f[i]).strip()

    filas: list[Fila] = []
    vistos: set[str] = set()
    for n, f in enumerate(datos[1:], 2):
        barra = v(f, "Código de barras")
        if not barra:
            continue
        try:
            cant = float(v(f, "Cantidad"))
        except ValueError:
            cant = 0
        if cant <= 0 or cant != int(cant):
            raise ValueError(f"Fila {n}: la cantidad «{v(f, 'Cantidad')}» no es un número entero mayor que cero.")
        if barra in vistos:
            raise ValueError(f"Fila {n}: el código de barras {barra} está repetido.")
        vistos.add(barra)
        filas.append(Fila(barra, int(cant), v(f, "Código"), v(f, "Descripción"), v(f, "Talle"), v(f, "Color"),
                          v(f, "Depósito"), [x for x in v(f, "Nros. de factura").split(", ") if x]))
    return filas


# ---------------------------------------------------------------- registro
class Registro:
    """Qué filas ya se cargaron, para no descontar dos veces si se corta o se repite.

    Estados: «cargado» (está en la pantalla de Sisplan, falta guardar), «guardado»
    (la persona confirmó que guardó en Sisplan) y «omitido» (hay que hacerla a mano).
    """

    def __init__(self, filas: list[Fila], archivo: str = "", carpeta: Path | None = None, dudas: list[Duda] = ()):
        self.carpeta = Path(carpeta or tienda._carpeta_datos() / "cargas_sisplan")
        texto = json.dumps([sorted([f.barra, f.cantidad, f.deposito, *f.facturas] for f in filas),
                            [[d.numero, d.codigo, d.cantidad, *d.facturas, *(o.barra for o in d.opciones)] for d in dudas]])
        self.ruta = self.carpeta / f"{hashlib.sha256(texto.encode()).hexdigest()[:20]}.json"
        self.datos = {"archivo": archivo, "filas": {}}
        if self.ruta.exists():
            self.datos = json.loads(self.ruta.read_text(encoding="utf-8"))

    def estado(self, f: Fila) -> str:
        return self.datos["filas"].get(f.clave, {}).get("estado", "")

    # Talles que eligió la persona: [{"fila": {...}, "unidades": [...]}]
    def _firme(self, x: dict) -> bool:
        return self.datos["filas"].get(x["fila"]["clave"], {}).get("estado") in ("cargado", "guardado")

    def elegidas(self) -> list[Fila]:
        return [Fila(**x["fila"]) for x in self.datos.get("elegidas", [])]

    def unidades_firmes(self) -> set[str]:
        """Unidades cuyo talle ya se cargó en Sisplan: no se pueden volver a elegir."""
        return {u for x in self.datos.get("elegidas", []) if self._firme(x) for u in x["unidades"]}

    def eleccion(self) -> dict[str, str]:
        """{unidad: código de barras} de lo elegido que todavía se puede cambiar."""
        return {u: x["fila"]["barra"] for x in self.datos.get("elegidas", []) if not self._firme(x) for u in x["unidades"]}

    def al_azar(self) -> set[str]:
        """Unidades sin cargar cuyo talle eligió el robot."""
        return {u for x in self.datos.get("elegidas", []) if not self._firme(x) for u in x.get("azar", [])}

    def elegir_al_azar(self, dudas: list[Duda], seguras: list[Fila], azar=random):
        """Pone un talle a cada unidad que no lo tiene, sin pasarse del stock de cada talle.

        Cada unidad en stock tiene la misma probabilidad. Lo ya elegido no cambia.
        """
        eleccion, hechas = self.eleccion(), self.unidades_firmes()
        usado = Counter()
        for f in seguras + self.elegidas():
            usado[f.barra] += f.cantidad
        nuevas = set()
        for d in dudas:
            for u in d.unidades:
                if u in hechas or u in eleccion:
                    continue
                pesos = []
                for o in d.opciones:
                    try:
                        pesos.append(max(0.0, float(o.stock.replace(",", ".")) - usado[o.barra]))
                    except ValueError:
                        pesos.append(0.0)  # sin dato de stock no se usa
                pesos = [p if p >= 1 else 0 for p in pesos]
                if not any(pesos):
                    continue
                (o,) = azar.choices(d.opciones, pesos)
                usado[o.barra] += 1
                eleccion[u] = o.barra
                nuevas.add(u)
        if nuevas:
            self.elegir(dudas, eleccion, self.al_azar() | nuevas)

    def quitar_azar(self, dudas: list[Duda]):
        azar = self.al_azar()
        if azar:
            self.elegir(dudas, {u: b for u, b in self.eleccion().items() if u not in azar})

    def elegir(self, dudas: list[Duda], eleccion: dict[str, str], azar: set[str] = frozenset()):
        """Reemplaza lo elegido que todavía no se cargó. Una fila por código de barras."""
        firmes = self.unidades_firmes()
        elegidas = [x for x in self.datos.get("elegidas", []) if self._firme(x)]
        for x in self.datos.get("elegidas", []):
            if not self._firme(x):
                self.datos["filas"].pop(x["fila"]["clave"], None)
        self.datos["ronda"] = ronda = self.datos.get("ronda", 0) + 1
        nuevas: dict[str, dict] = {}
        for d in dudas:
            opciones = {o.barra: o for o in d.opciones}
            for u in d.unidades:
                o = opciones.get(eleccion.get(u, ""))
                if o is None or u in firmes:
                    continue
                x = nuevas.setdefault(o.barra, {"fila": {**vars(o), "cantidad": 0, "facturas": [],
                                                         "clave": f"{o.barra}#{ronda}"}, "unidades": [], "azar": []})
                x["fila"]["cantidad"] += 1
                x["fila"]["facturas"] = list(dict.fromkeys(x["fila"]["facturas"] + d.facturas))
                x["unidades"].append(u)
                if u in azar:
                    x["azar"].append(u)
                    x["fila"]["estimadas"] += 1
        self.datos["elegidas"] = elegidas + list(nuevas.values())
        self._escribir()

    def marcar(self, f: Fila, estado: str, detalle: str = ""):
        self.datos["filas"][f.clave] = {"estado": estado, "detalle": detalle, "facturas": f.facturas,
                                        "cantidad": f.cantidad, "hora": datetime.now().isoformat(timespec="seconds")}
        self._escribir()

    def recargar(self):
        """Lo que haya guardado la otra ventana con este mismo Excel."""
        if self.ruta.exists():
            self.datos = json.loads(self.ruta.read_text(encoding="utf-8"))

    def _escribir(self):
        self.carpeta.mkdir(parents=True, exist_ok=True)
        tmp = self.ruta.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.datos, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.ruta)

    def sin_confirmar(self) -> int:
        return sum(1 for x in self.datos["filas"].values() if x["estado"] == "cargado")

    def confirmar(self, guardado: bool):
        """La persona guardó en Sisplan (o descartó la pantalla sin guardar)."""
        filas = self.datos["filas"]
        for b in [b for b, x in filas.items() if x["estado"] == "cargado"]:
            if guardado:
                filas[b]["estado"] = "guardado"
            else:
                del filas[b]
        self._escribir()

    def repetidas(self, filas: list[Fila]) -> list[Fila]:
        """Filas cuyo talle y factura ya se cargaron desde otro Excel."""
        antes: dict[str, set] = {}
        for p in self.carpeta.glob("*.json"):
            if p == self.ruta:
                continue
            try:
                otras = json.loads(p.read_text(encoding="utf-8"))["filas"]
            except (OSError, ValueError, KeyError):
                continue
            for b, x in otras.items():
                if x.get("estado") in ("cargado", "guardado"):
                    antes.setdefault(b.split("#")[0], set()).update(x.get("facturas", []))
        return [f for f in filas if antes.get(f.barra, set()) & set(f.facturas)]

    def sin_elegir(self, dudas: list[Duda]) -> list[tuple[Duda, int]]:
        """Dudas con opciones y cuántas unidades siguen sin talle."""
        hechas = self.unidades_firmes() | set(self.eleccion())
        return [(d, n) for d in dudas if (n := sum(u not in hechas for u in d.unidades))]

    def exportar(self, filas: list[Fila], ruta: str, dudas: list[Duda] = ()):
        with open(ruta, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["Código de barras", "Código", "Descripción", "Talle", "Color", "Cantidad", "Estado", "Detalle",
                        "Unidades con talle estimado"])
            for f in filas:
                x = self.datos["filas"].get(f.clave, {})
                w.writerow([f.barra, f.codigo, f.descripcion, f.talle, f.color, f.cantidad,
                            x.get("estado") or "pendiente", x.get("detalle", ""), f.estimadas or ""])
            for d, n in self.sin_elegir(dudas):
                w.writerow(["", d.codigo, d.descripcion, "", "", n, "sin elegir talle", d.motivo])
            for d in dudas:
                if not d.opciones:
                    w.writerow(["", d.codigo, d.descripcion, "", "", d.cantidad or "", "cargar a mano", d.motivo])


# --------------------------------------------------------------- JavaScript
_JS = r"""
var norm = function (s) { return (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[*:]/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase(); };
var visible = function (e) { if (!e || !e.getClientRects().length) return false;
    var s = getComputedStyle(e); return s.visibility !== 'hidden' && s.display !== 'none' && +s.opacity !== 0; };
var todos = function (sel, raiz) { return Array.from((raiz || document).querySelectorAll(sel)); };
var sigue = function (a, b) { return !!(a.compareDocumentPosition(b) & 4); };
var EDIT = 'input:not([type=hidden]):not([type=checkbox]):not([type=radio]), textarea';
// ids reales de la pantalla de Sisplan; si cambian, se busca por el texto del rótulo
var IDS = { 'DOCUMENTO': 'txtDocumento', 'DATA MOVIMENTO': 'txtDataMovimentoSaida', 'FUNCIONARIO': 'txtFuncionario',
    'TIPO SAIDA': 'txtTipoSaida', 'DEPOSITO': 'txtDeposito', 'QUANTIDADE': 'txtQuantidade', 'CODIGO DE BARRAS': 'txtBarra' };
var campo = function (rotulo, ayuda) {
    var r = norm(rotulo), propio = document.getElementById(IDS[r] || '');
    if (propio && visible(propio)) return propio;
    var marcas = todos('label, span, div, strong, b, p').filter(function (e) {
        return visible(e) && norm(e.textContent) === r; });
    marcas.reverse();
    for (var i = 0; i < marcas.length; i++) {
        var m = marcas[i], f = m.htmlFor && document.getElementById(m.htmlFor);
        if (f && f.matches(EDIT) && visible(f)) return f;
        for (var p = m.parentElement, k = 0; p && k < 4; p = p.parentElement, k++) {
            var c = todos(EDIT, p).filter(function (x) { return visible(x) && sigue(m, x); })[0];
            if (c) return c;
        }
    }
    return todos(EDIT).filter(function (x) { return visible(x) && norm(x.placeholder) === norm(ayuda || rotulo); })[0] || null;
};
var tablaItems = function () {
    var propia = document.getElementById('tabela-movimentados');
    if (propia) return propia;
    var ts = todos('table, [role=grid], [role=table]').filter(function (t) {
        var h = todos('th, [role=columnheader]', t).map(function (x) { return norm(x.textContent); });
        return h.indexOf('CODIGO') >= 0 && h.indexOf('TAM') >= 0 && h.indexOf('QTDE') >= 0; });
    // con desplazamiento, el encabezado visible es otra tabla: sirve la que tiene las filas
    return ts.filter(function (t) { return t.tBodies ? t.tBodies.length && t.tBodies[0].rows.length : true; })[0] || ts[0] || null;
};
"""

JS_CAMPO = _JS + "return campo(arguments[0], arguments[1]);"

# La lupa: en Sisplan es <button id="btnTipoSaida" class="btn bg-danger">, o sea «btn» + el nombre del
# campo. Si ese id no está, lo primero que se puede tocar a la derecha del campo, en su misma línea.
# Lo que parece el tacho se descarta; «danger» no sirve para eso, porque la lupa también lo lleva.
JS_LUPA = _JS + r"""
var c = campo(arguments[0], arguments[1]);
if (!c) return null;
var id = 'BTN' + norm(arguments[0]).replace(/ /g, '');
var propia = todos('button').filter(function (b) { return norm(b.id) === id && visible(b); })[0];
if (propia) return propia;
c.scrollIntoView({ block: 'center' });
var r = c.getBoundingClientRect(), medio = r.top + r.height / 2;
var firma = function (e) { return (e.outerHTML || '').slice(0, 600); };
var tacho = /trash|lixeira|lixo|delete|remove|limpar|clear|excluir/i, lupa = /search|lupa|pesquis|magnif|buscar/i;
var limite = Math.min.apply(null, [Infinity].concat(todos(EDIT).filter(function (x) { return x !== c && visible(x); })
    .map(function (x) { return x.getBoundingClientRect(); })
    .filter(function (q) { return q.left > r.left + 5 && Math.abs(q.top + q.height / 2 - medio) < 15; })
    .map(function (q) { return q.left; })));
var cs = todos('button, a, [role=button], [onclick], .input-group-text, .btn, span, i, svg, img').filter(function (e) {
    var q = e.getBoundingClientRect();
    return visible(e) && !e.contains(c) && q.width >= 8 && q.width <= 70 && q.height >= 8 && q.height <= 70 &&
        Math.abs(q.top + q.height / 2 - medio) < 15 && q.left > r.left + r.width / 2 && q.right <= limite && !tacho.test(firma(e));
}).sort(function (a, b) { return a.getBoundingClientRect().left - b.getBoundingClientRect().left; });
return cs.filter(function (e) { return lupa.test(firma(e)); })[0] || cs[0] || null;
"""

# En la ventana «Pesquisa de…»: [celda con el código, botón Selecionar].
JS_PESQUISA = _JS + r"""
var cod = norm(arguments[0]);
var bs = todos('button, a, [role=button], input[type=button]').filter(function (b) {
    return visible(b) && norm(b.textContent || b.value) === 'SELECIONAR'; });
for (var i = 0; i < bs.length; i++)
    for (var p = bs[i].parentElement; p && p !== document.body && !p.contains(tablaItems()); p = p.parentElement) {
        var celda = todos('*', p).filter(function (x) {
            return !x.children.length && visible(x) && norm(x.textContent) === cod; })[0];
        if (celda) return [celda, bs[i]];
    }
return null;
"""

JS_VENTANA = _JS + "return todos('#pesquisaModal, .modal.show').some(visible);"

# «Lançamento» (LANCTO): número interno que Sisplan pone solo en un campo oculto y exige al tocar «Gravar».
# El robot nunca lo escribe: un número inventado podría pisar otro movimiento.
JS_LANCAMENTO = "var e = document.getElementById('txtLancamento'); return e ? [e.value.trim()] : null;"

# Anota qué parte de la página completa ese campo y qué se tocó antes, para el diagnóstico (sin los textos escritos).
JS_VIGILAR = r"""
var e = document.getElementById('txtLancamento');
if (!e || window.__rpa) return !!e;
var log = window.__rpa = [], t0 = Date.now(), nota = function (x) { if (log.length < 400) log.push(((Date.now() - t0) / 1000).toFixed(1) + 's ' + x); };
['keydown', 'change', 'focusout', 'click'].forEach(function (n) { document.addEventListener(n, function (ev) {
    var x = ev.target.closest ? ev.target.closest('[id]') : null;
    nota(n + ' #' + (x ? x.id : '?') + (n === 'keydown' && ev.key.length > 1 ? ' ' + ev.key : '') + (ev.isTrusted ? '' : ' (robot)'));
}, true); });
var p = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
Object.defineProperty(e, 'value', { configurable: true, enumerable: true, get: function () { return p.get.call(e); }, set: function (v) {
    nota('LANCAMENTO ' + (v ? 'completado' : 'vaciado') + ' por:\n' + String(new Error().stack).split('\n').slice(2, 9).join('\n')); p.set.call(e, v); } });
return true;
"""

# Trozos del código de la página (ya cargado en el navegador) que hablan de ese campo.
JS_CODIGO = r"""
var fin = arguments[arguments.length - 1], out = (window.__rpa || []).slice(), re = /txtLancamento|LANCTO/g;
var e = document.getElementById('txtLancamento');
if (!e) return fin('');
out.unshift('txtLancamento: ' + (e.value ? 'completo' : 'VACIO'));
var corta = function (n, s) { var m, k = 0, hasta = -1; re.lastIndex = 0;
    while ((m = re.exec(s)) && k < 25) { if (m.index < hasta) continue; k++; hasta = m.index + 700;
        out.push('--- ' + n + ' @' + m.index + '\n' + s.slice(Math.max(0, m.index - 700), hasta)); } };
var srcs = [];
Array.from(document.scripts).forEach(function (s, i) { if (!s.src) corta('script ' + i, s.textContent);
    else if (new URL(s.src).origin === location.origin) srcs.push(s.src); });
Promise.all(srcs.map(function (u) { return fetch(u, { cache: 'force-cache' }).then(function (r) { return r.text(); })
    .then(function (s) { corta(u, s); }).catch(function () {}); })).then(function () { fin(out.join('\n')); });
"""

# Qué hace la página al tocar cada lupa (código de Sisplan, sin datos), para el diagnóstico.
JS_EVENTOS = r"""
var out = ['scripts: ' + Array.from(document.scripts).map(function (s) { return s.src; }).filter(Boolean).join('\n  ')];
var $ = window.jQuery;
if (!$ || !$._data) return out.join('\n');
[['document', document], ['body', document.body]].concat(Array.from(document.querySelectorAll(
    '#txtDocumento, #txtDataMovimentoSaida, #btnFuncionario, #btnTipoSaida, #btnDeposito, #txtBarra, #txtQuantidade, #btnConfirmar')).map(function (e) { return ['#' + e.id, e]; }))
.forEach(function (par) {
    var evs = $._data(par[1], 'events') || {};
    Object.keys(evs).forEach(function (n) { evs[n].forEach(function (h) {
        if (par[0][0] === '#' || /btn(Funcionario|TipoSaida|Deposito)|bg-danger|data-button/.test(h.selector || ''))
            out.push('--- ' + par[0] + ' ' + n + ' ' + (h.selector || '') + '\n' + String(h.handler).slice(0, 3000));
    }); });
});
return out.join('\n');
"""

JS_LISTA = _JS + r"""
var t = tablaItems();
if (!t) return null;
var cab = todos('th, [role=columnheader]', t).map(function (x) { return norm(x.textContent); });
var filas = todos('tbody tr, [role=row]', t).map(function (r) {
    return todos('td, [role=gridcell]', r).map(function (c) { return c.textContent.trim(); });
}).filter(function (r) { return r.length >= 3; });
var total = null;
for (var p = t.parentElement; p && total === null; p = p.parentElement) {
    var m = /(\d[\d.]*)\s+registros?\b/i.exec(p.innerText || '');
    if (m) total = parseInt(m[1].replace(/\./g, ''), 10);
}
return { cab: cab, filas: filas, total: total };
"""

JS_AVISO = _JS + r"""
var cargando = todos('.loadingoverlay, .sisplan-loader').some(visible);
var a = todos('.swal2-popup, .modal.show, .toast-error, .toast-warning, .alert-danger').filter(visible)
    .map(function (e) { return (e.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 400); }).filter(Boolean);
return (cargando || a.length) ? { cargando: cargando, texto: a.join(' | ') } : null;
"""

# El botón «+» del código de barras no envía: alterna entre salida y estorno (devolución).
JS_ESTORNO = "var b = document.getElementById('btnMenosOuMais'); return !!b && b.getAttribute('data-estorno') === 'true';"

JS_TEXTO = _JS + r"""
var r = norm(arguments[0]);
return todos('*').filter(function (e) {
    return visible(e) && (norm(e.textContent) === r || norm(e.placeholder) === r); }).pop() || null;
"""

JS_VALOR = r"""
var e = arguments[0];
Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(e, arguments[1]);
e.dispatchEvent(new Event('input', { bubbles: true }));
e.dispatchEvent(new Event('change', { bubbles: true }));
"""


# ------------------------------------------------------------------- robot
@dataclass
class Cabecera:
    documento: str
    deposito: str
    tipo: str = "009"
    funcionario: str = FUNCIONARIO
    fecha: date = field(default_factory=date.today)


class SalidaManual:
    """preguntar(texto, opciones) -> índice elegido por la persona."""

    def __init__(self, driver, preguntar, avisar=lambda m: None, cancelado=lambda: False,
                 espera: float = 15):
        self.d = driver
        self.preguntar, self.avisar, self.cancelado = preguntar, avisar, cancelado
        self.espera = espera
        self.traza: list[str] = []  # qué funcionó al abrir cada lupa; va en el diagnóstico
        self._marco: tuple = ()
        self._sin_lancamento = False  # ya se intentó todo y sigue vacío
        self._lancamento_visto = False  # la persona ya decidió seguir

    # ---------------------------------------------------------- navegador
    def _ir(self, marco: tuple) -> bool:
        from selenium.common.exceptions import WebDriverException

        self.d.switch_to.default_content()
        try:
            for i in marco:
                self.d.switch_to.frame(i)
            return True
        except WebDriverException:
            return False

    def _marcos(self, base: tuple = ()):
        yield base
        if len(base) < 3 and self._ir(base):
            for i in range(self.d.execute_script("return window.frames.length")):
                yield from self._marcos(base + (i,))

    def _buscar(self, js: str, *args):
        """Resultado del script en el primer marco que devuelva algo; deja el navegador en ese marco."""
        from selenium.common.exceptions import WebDriverException

        for marco in dict.fromkeys([self._marco, *self._marcos()]):
            if not self._ir(marco):
                continue
            try:
                r = self.d.execute_script(js, *args)
            except WebDriverException as e:
                if self.cerrado():
                    raise Detenido("Se cerró el navegador.") from e
                continue
            if r:
                self._marco = marco
                return r
        return None

    def cerrado(self) -> bool:
        try:
            return not self.d.window_handles
        except Exception:  # noqa: BLE001
            return True

    def _esperar(self, cond, segundos: float | None = None):
        fin = time.time() + (self.espera if segundos is None else segundos)
        while True:
            if self.cancelado():
                raise Detenido("Detenido por ti.")
            r = cond()
            if r or time.time() > fin:
                return r
            time.sleep(0.2)

    def _clic(self, el):
        """Clic sobre el elemento mismo, no en un punto de la pantalla: Sisplan usa zoom y el punto
        calculado puede caer en otro lado (por ejemplo, en el tacho)."""
        self.d.execute_script("""
            var e = arguments[0], ev = function (T, n) {
                e.dispatchEvent(new T(n, { bubbles: true, cancelable: true, view: window, button: 0 })); };
            e.scrollIntoView({ block: 'center' });
            ev(PointerEvent, 'pointerdown'); ev(MouseEvent, 'mousedown');
            var f = e.closest('input, textarea, button, a, [tabindex]');
            if (f) f.focus({ preventScroll: true });
            ev(PointerEvent, 'pointerup'); ev(MouseEvent, 'mouseup');
            if (e.click) e.click(); else ev(MouseEvent, 'click');
        """, el)

    def _campo(self, rotulo: str, ayuda: str = ""):
        el = self._esperar(lambda: self._buscar(JS_CAMPO, rotulo, ayuda or rotulo))
        if not el:
            raise Detenido(f"No encontré el campo «{rotulo}» en Sisplan.")
        return el

    def _valor(self, rotulo: str, ayuda: str = "") -> str:
        return (self._campo(rotulo, ayuda).get_property("value") or "").strip()

    def _escribir(self, rotulo: str, texto: str, ayuda: str = "", numero: bool = False):
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        el = self._campo(rotulo, ayuda)
        quedo = lambda: self._igual(el.get_property("value"), texto, numero)  # noqa: E731
        try:
            self._clic(el)
            self.d.execute_script("arguments[0].select()", el)
            el.send_keys(Keys.DELETE)
            el.send_keys(texto)
        except WebDriverException:
            if self.cerrado():
                raise Detenido("Se cerró el navegador.") from None
        if not self._esperar(quedo, 1):
            self.d.execute_script(JS_VALOR, el, texto)  # el campo no tomó el teclado
        if not self._esperar(quedo, 1) and (self.preguntar(
                f"No pude escribir «{texto}» en «{rotulo}» (quedó «{el.get_property('value')}»).\n\nEscríbelo tú en Sisplan, "
                "sin presionar Enter, y toca «Ya lo escribí».", ["Ya lo escribí", "Detener"]) != 0 or not quedo()):
            raise Detenido(f"Sisplan no aceptó «{texto}» en «{rotulo}» (quedó «{el.get_property('value')}»).")
        return el

    @staticmethod
    def _igual(valor, texto: str, numero: bool = False) -> bool:
        valor = str(valor or "").strip()
        if numero and re.fullmatch(r"\d+([.,]0+)?", valor):  # la cantidad puede quedar como «2,00»
            return int(re.split(r"[.,]", valor)[0]) == int(texto)
        return valor == texto

    # ------------------------------------------------------------- sesión
    def abrir_login(self):
        self.d.get(URL_LOGIN)

    def sesion_iniciada(self) -> bool:
        if self.cerrado():
            raise Detenido("Se cerró el navegador.")
        self._ir(())
        return not self.d.current_url.split("?")[0].rstrip("/").endswith("/login")

    def abrir_pantalla(self):
        self._abrir(PANTALLA, "SAIDA", lambda: self._buscar(JS_CAMPO, "Código de barras", "Barra") and self._buscar(JS_LISTA),
                    f"Movimentações › Produto › {PANTALLA}")

    def _abrir(self, nombre: str, busqueda: str, en_pantalla, ruta: str, js_opcion: str = JS_TEXTO):
        """Abre una pantalla con «Buscar telas». Si no puede, se lo pide a la persona."""
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        if en_pantalla():
            return
        self.avisar(f"Abriendo «{nombre}»…")
        try:
            buscador = self._buscar(JS_TEXTO, "Buscar telas")
            if buscador:
                self._clic(buscador)
                time.sleep(0.8)
                self.d.switch_to.active_element.send_keys(busqueda)
                opcion = self._esperar(lambda: self._buscar(js_opcion, nombre), 6)
                if opcion:
                    self._clic(opcion)
                else:
                    self.d.switch_to.active_element.send_keys(Keys.ENTER)
        except WebDriverException:
            pass  # se le pide a la persona
        if self._esperar(en_pantalla, 20):
            return
        if self.preguntar(f"No pude abrir la pantalla. Ábrela tú en Sisplan ({ruta}) y toca «Ya está abierta».",
                          ["Ya está abierta", "Detener"]) != 0:
            raise Detenido("Detenido por ti.")
        if not self._esperar(en_pantalla):
            raise Detenido(f"No reconozco la pantalla «{nombre}» de Sisplan.")

    # ----------------------------------------------------------- cabecera
    def _abrir_lupa(self, rotulo: str, codigo: str):
        """Abre la ventana de búsqueda y devuelve [celda, Selecionar], o None.

        En Sisplan la lupa a veces no reacciona al clic del robot. Se prueba de varias formas, y
        nunca se insiste si la ventana ya está abierta (puede estar trayendo la lista).
        """
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        def teclado(b):
            # tecla real sobre el botón: para la página es igual a la de una persona y no depende del zoom
            self.d.execute_script("arguments[0].focus()", b)
            b.send_keys(Keys.SPACE)

        def jquery(b):
            self.d.execute_script("if (window.jQuery) jQuery(arguments[0]).trigger('click'); else arguments[0].click();", b)

        lista = lambda: self._buscar(JS_PESQUISA, codigo)  # noqa: E731
        abierta = lambda: lista() or self._buscar(JS_VENTANA)  # noqa: E731
        for nombre, abrir in (("teclado", teclado), ("clic", self._clic), ("jquery", jquery), ("teclado", teclado)):
            # Con «Carregando…» o con la ventana de la lupa anterior todavía cerrándose, la lupa no responde.
            self._esperar(lambda: not self._buscar(JS_AVISO) and not self._buscar(JS_VENTANA), 8)
            time.sleep(0.3)
            lupa = self._buscar(JS_LUPA, rotulo, rotulo)
            if not lupa:
                break
            try:
                abrir(lupa)
            except WebDriverException as e:
                if self.cerrado():
                    raise Detenido("Se cerró el navegador.") from e
                self.traza.append(f"{rotulo}: {nombre} falló: {str(e).splitlines()[0][:200]}")
                continue
            ok = self._esperar(abierta, 4)
            self.traza.append(f"{rotulo}: {nombre} {'abrió la ventana' if ok else 'no hizo nada'}")
            if ok:
                # si la ventana se cierra sin mostrar la opción, se intenta de nuevo
                par = self._esperar(lambda: lista() or (not self._buscar(JS_VENTANA) and "cerrada"))
                if par != "cerrada":
                    return par
                self.traza.append(f"{rotulo}: la ventana se cerró sola")
        self.avisar(f"No pude abrir la lupa de «{rotulo}». Tócala tú en Sisplan: el robot elige «{codigo}» y sigue.")
        return self._esperar(lista, 60)

    def _elegir(self, rotulo: str, codigo: str, nombre: str = ""):
        """Toca la lupa del campo, marca la opción en la lista y toca «Selecionar». No escribe en el campo."""
        listo = lambda: self._valor(rotulo).startswith(f"[{codigo}]")  # noqa: E731
        if listo():
            return
        opcion = nombre or codigo
        self.avisar(f"{rotulo}: abriendo la lupa para elegir «{opcion}»…")
        problema = "no encontré la lupa"
        lupa = self._buscar(JS_LUPA, rotulo, rotulo)
        if lupa:
            par = self._abrir_lupa(rotulo, codigo)
            problema = "no apareció la opción en la lista de la lupa"
            if par:
                time.sleep(0.6)  # la ventana todavía se está abriendo
                self._clic(par[0])
                time.sleep(0.3)
                self._clic(par[1])
                problema = "la opción no quedó en el campo"
                if self._esperar(listo):
                    self._esperar(lambda: not self._buscar(JS_AVISO) and not self._buscar(JS_VENTANA), 5)
                    return
        if self.preguntar(f"No pude elegir «{opcion}» en «{rotulo}»: {problema}.\n\nElígela tú en Sisplan con la lupa y toca "
                          "«Ya la elegí».", ["Ya la elegí", "Detener"]) != 0 or not listo():
            raise Detenido(f"«{rotulo}» debía ser «{opcion}» y quedó en «{self._valor(rotulo)}» ({problema}).")

    def cabecera(self, c: Cabecera):
        """Completa lo que falte. Se repasa antes de cada fila por si Sisplan limpia algún campo."""
        self._buscar(JS_VIGILAR)
        if self._valor("Documento") != c.documento:
            self._escribir("Documento", c.documento)
            self._tecla("Documento", "TAB")
        fecha = c.fecha.isoformat()
        el = self._campo("Data movimento")
        if el.get_property("value") != fecha:
            self.d.execute_script(JS_VALOR, el, fecha)
            self._tecla("Data movimento", "TAB")
            if self._campo("Data movimento").get_property("value") != fecha:
                raise Detenido("Sisplan no aceptó la fecha del movimiento.")
        self._elegir("Funcionário", c.funcionario, "GERAL" if c.funcionario == FUNCIONARIO else "")
        self._elegir("Tipo saída", c.tipo, TIPOS_SAIDA.get(c.tipo, ""))
        self._elegir("Depósito", c.deposito, DEPOSITOS.get(c.deposito, ""))
        self._pedir_lancamento(c)

    def _tecla(self, rotulo: str, tecla: str):
        """Sale del campo como una persona, con el teclado."""
        from selenium.common.exceptions import WebDriverException
        from selenium.webdriver.common.keys import Keys

        el = self._campo(rotulo)
        try:
            self.d.execute_script("arguments[0].focus()", el)
            el.send_keys(getattr(Keys, tecla))
        except WebDriverException as e:
            if self.cerrado():
                raise Detenido("Se cerró el navegador.") from None
            self.traza.append(f"{rotulo}: {tecla} falló: {str(e).splitlines()[0][:200]}")
        self._esperar(lambda: not self._buscar(JS_AVISO), 8)

    def _falta_lancamento(self) -> bool:
        r = self._buscar(JS_LANCAMENTO)
        return bool(r) and not r[0]

    def _pedir_lancamento(self, c: Cabecera):
        """Hace que Sisplan complete su número interno, volviendo a pasar por «Documento»."""
        if self._sin_lancamento or self._esperar(lambda: not self._falta_lancamento(), 2):
            return
        for tecla in ("TAB", "ENTER"):
            self._escribir("Documento", c.documento)
            self._tecla("Documento", tecla)
            ok = self._esperar(lambda: not self._falta_lancamento(), 2)
            self.traza.append(f"Lançamento: {tecla} en Documento {'lo completó' if ok else 'no hizo nada'}")
            if ok:
                return
        self._sin_lancamento = True

    def revisar_lancamento(self):
        """Después de cargar una fila: si el número interno sigue vacío, avisa antes de cargar las demás."""
        if self._lancamento_visto or self._esperar(lambda: not self._falta_lancamento(), 3):
            return
        self.traza.append("Lançamento: vacío después de cargar una fila")
        if self.preguntar(
                "Falta el número interno de Sisplan (LANCTO). Con ese dato vacío, «Gravar» puede dar error, así que paré antes de "
                "cargar más filas.\n\nToca «Gravar» en Sisplan con lo que ya está en la lista. Si guardó bien, toca «Guardó bien».",
                ["Guardó bien", "Dio error: detener"]) != 0:
            raise Detenido("Sisplan no completó su número interno (LANCTO). La fila quedó en la lista, sin guardar.")
        self._lancamento_visto = True
    # -------------------------------------------------------------- filas
    def lista(self) -> dict:
        r = self._buscar(JS_LISTA)
        if not r:
            raise Detenido("No encuentro la lista de productos de la pantalla (columnas CODIGO, TAM y QTDE).")
        if r["total"] is None:
            r["total"] = len(r["filas"])
        return r

    def _aviso(self) -> str:
        a = self._buscar(JS_AVISO)
        return a["texto"] if a else ""

    def _se_sumo(self, lista: dict, antes: list, nuevas: list, f: Fila) -> bool:
        """El mismo código cargado otra vez: Sisplan suma la cantidad a la fila que ya estaba."""
        i = lista["cab"].index("QTDE")
        for a in antes:
            for n in nuevas:
                if len(a) == len(n) > i and a[:i] + a[i + 1:] == n[:i] + n[i + 1:]:
                    try:
                        suma = int(n[i].split(",")[0]) - int(a[i].split(",")[0])
                    except ValueError:
                        continue
                    igual = Fila(f.barra, int(n[i].split(",")[0]), f.codigo, "", f.talle, "")
                    if suma == f.cantidad and self._coincide(lista, n, igual):
                        return True
        return False

    @staticmethod
    def _coincide(lista: dict, celdas: list[str], f: Fila) -> bool:
        def v(nombre):
            i = lista["cab"].index(nombre)
            return celdas[i] if i < len(celdas) else ""
        try:
            cant = float(v("QTDE").replace(".", "").replace(",", ".")) if "," in v("QTDE") else float(v("QTDE"))
        except ValueError:
            return False
        return (tienda._clave_codigo(v("CODIGO")) == tienda._clave_codigo(f.codigo)
                and tienda._talle(v("TAM")) == tienda._talle(f.talle) and cant == f.cantidad)

    def cargar(self, f: Fila, c: Cabecera) -> tuple[str, str]:
        """Carga una fila: ("cargado" | "omitido", detalle). Lanza Detenido si la persona para."""
        from selenium.webdriver.common.keys import Keys

        if not self._esperar(lambda: not self._aviso(), 6):  # los avisos breves se van solos
            self._decidir_aviso_previo()
        if self._buscar(JS_ESTORNO):
            raise Detenido("El código de barras está en modo estorno (devolución). Toca el botón «−» que está al lado para "
                           "volver a «+» y sigue.")
        self.cabecera(c)
        antes = self.lista()
        self._escribir("Quantidade", str(f.cantidad), numero=True)  # la cantidad va antes que el código de barras
        el = self._escribir("Código de barras", f.barra, "Barra")
        if not self._igual(self._valor("Quantidade"), str(f.cantidad), True):
            raise Detenido("Sisplan cambió la cantidad antes de cargar el código de barras.")
        el = self._campo("Código de barras", "Barra")
        el.send_keys(Keys.ENTER)

        def paso():
            a = self._buscar(JS_AVISO)
            if a and a["texto"]:
                return "aviso", a["texto"]
            if a and a["cargando"]:
                return None
            ahora = self.lista()
            return ("cambio", ahora) if (ahora["filas"], ahora["total"]) != (antes["filas"], antes["total"]) else None

        r = self._esperar(paso)
        if r and r[0] == "cambio":
            time.sleep(0.3)  # que termine de dibujarse
            ahora = self.lista()
            aviso = self._aviso()
            nuevas = list((Counter(map(tuple, ahora["filas"])) - Counter(map(tuple, antes["filas"]))).elements())
            nuevas = [list(x) for x in nuevas]
            if not aviso and ahora["total"] == antes["total"] + 1:
                if any(self._coincide(ahora, x, f) for x in nuevas):
                    return "cargado", ""
                if not nuevas:
                    return "cargado", "quedó en otra página de la lista"
            if not aviso and ahora["total"] == antes["total"] and len(nuevas) == 1 and self._se_sumo(
                    ahora, antes["filas"], nuevas, f):
                return "cargado", "se sumó a la fila que ya estaba"
            problema = aviso or ("la lista cambió, pero no como esperaba: " +
                                 (" / ".join(" · ".join(x) for x in nuevas)[:300] or "sin filas nuevas"))
        elif r:
            problema = r[1]
        else:
            problema = "la lista no cambió"
        op = self.preguntar(f"{f}\n{f.descripcion}\n\nSisplan: {problema}\n\nMira la lista en Sisplan (y cierra el aviso, si "
                            "hay). ¿Esta fila quedó cargada con la cantidad correcta?",
                            ["Sí, quedó cargada", "No quedó: seguir sin ella", "Detener"])
        if op == 0:
            return "cargado", f"confirmado a mano ({problema})"[:300]
        if op == 1:
            return "omitido", problema[:300]
        raise Detenido(f"Detenido en {f}. Revisa si quedó en la lista de Sisplan antes de seguir.")

    def _decidir_aviso_previo(self):
        if self.preguntar(f"Sisplan muestra un aviso:\n\n{self._aviso()}\n\nCiérralo en el navegador para seguir.",
                          ["Ya lo cerré", "Detener"]) != 0 or self._aviso():
            raise Detenido("Quedó un aviso abierto en Sisplan.")

    # -------------------------------------------------------- diagnóstico
    def diagnostico(self, carpeta: str) -> str:
        """Captura y HTML de la pantalla (sin las contraseñas) para ajustar el robot si algo no se encuentra."""
        from selenium.common.exceptions import WebDriverException

        destino = Path(carpeta) / f"diagnostico_sisplan_{datetime.now():%Y%m%d_%H%M%S}"
        destino.mkdir(parents=True, exist_ok=True)
        self._ir(())
        self.d.save_screenshot(str(destino / "pantalla.png"))
        for n, marco in enumerate(list(self._marcos())):
            if self._ir(marco):
                html = re.sub(r"(?is)<script\b.*?</script>", "", self.d.page_source)
                html = re.sub(r"(?i)(<input[^>]*type=[\"']?(?:password|hidden)[^>]*?value=)([\"']).*?\2", r"\1\2\2", html)
                (destino / f"marco_{n}.html").write_text(html, encoding="utf-8")
                try:
                    (destino / f"eventos_{n}.txt").write_text(self.d.execute_script(JS_EVENTOS), encoding="utf-8")
                    codigo = self.d.execute_async_script(JS_CODIGO)
                    if codigo:
                        (destino / f"lancamento_{n}.txt").write_text(codigo, encoding="utf-8")
                except WebDriverException:
                    pass
        (destino / "pasos.txt").write_text("\n".join(self.traza), encoding="utf-8")
        return str(destino)

    def cerrar(self):
        try:
            self.d.quit()
        except Exception:  # noqa: BLE001
            pass
