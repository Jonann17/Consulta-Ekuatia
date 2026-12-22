"""Comprobador de tienda.

Lee el Excel del proceso automático (hojas "Detalle" y "Campos"), decide
a qué tienda corresponde cada factura y genera un Excel con la salida de
inventario por tienda, pensado como entrada del RPA de salida manual.

La tienda se decide con, en este orden:
1. Reglas: «campo + condición + valor → tienda» (p. ej. dEst es igual a 002,
   dInfoEmi contiene CENTRO, Hora entre 14:00-22:00). Gana la primera que cumpla.
2. Base de productos (opcional): si todos los productos de la factura que
   figuran en la base pertenecen a una sola tienda.
3. Si nada decide: «Sin determinar», para revisar a mano.

`aprender` propone reglas a partir de unas pocas facturas de las que se
conoce la tienda, comparando todos los campos de la factura.
"""
from __future__ import annotations

import csv
import json
import os
import re
import unicodedata
from dataclasses import asdict, dataclass, field
from pathlib import Path

SIN_DETERMINAR = "Sin determinar"
IGNORAR = "(ignorar)"
NO_FACTURA = "No es factura (no descuenta stock)"

OPERADORES = ["es igual a", "contiene", "empieza con", "termina con", "entre horas", "expresión regular"]

# Campos que siempre existen (calculados desde la hoja Detalle o el CDC).
CAMPOS_BASE = ["Establecimiento", "Punto Exp.", "Establecimiento-Punto", "Tipo Documento", "Hora",
               "RUC Cliente", "Cliente", "Nro. Factura"]

# Campos que no sirven para distinguir tiendas (únicos por factura o montos).
_CAMPOS_NO_INFORMATIVOS = {
    "Id", "dNumDoc", "Nro. Factura", "dCodSeg", "dDVId", "dFecFirma", "dFeEmiDE", "dTotGralOpe",
    "dCarQR", "DigestValue", "SignatureValue", "X509Certificate",
}
_PREFIJOS_MONTO = ("dTot", "dSub", "dIVA", "dLiq", "dBaseGrav", "dDesc", "dAnt", "dRedon", "dComi", "dPorc")


# ------------------------------------------------------------------ modelos
@dataclass
class Regla:
    campo: str
    operador: str
    valor: str
    tienda: str

    def describir(self) -> str:
        return f"{self.campo} {self.operador} «{self.valor}» → {self.tienda}"


@dataclass
class ConfigTiendas:
    tiendas: list[str] = field(default_factory=lambda: ["NY Store", "New York Performance"])
    reglas: list[Regla] = field(default_factory=list)
    usar_productos: bool = False
    productos_ruta: str = ""
    productos_col_codigo: str = ""
    productos_hoja: str = ""
    productos_col_tienda: str = ""
    productos_mapa: dict[str, str] = field(default_factory=dict)  # valor de la columna -> tienda
    productos_por_tienda: dict[str, list[str]] = field(default_factory=dict)  # tienda -> bases de esa tienda
    entrenamiento: dict[str, list[str]] = field(default_factory=dict)  # tienda -> archivos de este mes
    umbral: int = 80              # % de seguridad mínimo; por debajo se pide revisión manual
    aprender_decisiones: bool = True

    def a_json(self) -> str:
        return json.dumps(asdict(self), ensure_ascii=False, indent=2)

    @classmethod
    def desde_json(cls, texto: str) -> "ConfigTiendas":
        d = json.loads(texto)
        d["reglas"] = [Regla(**r) for r in d.get("reglas", [])]
        campos = {f for f in cls.__dataclass_fields__}
        return cls(**{k: v for k, v in d.items() if k in campos})


def _carpeta_datos() -> Path:
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return Path(base) / "ConsultaEkuatia"


def ruta_config() -> Path:
    return _carpeta_datos() / "tiendas.json"


def ruta_modelo() -> Path:
    return _carpeta_datos() / "modelo_tiendas.json"


def cargar_config(ruta: Path | None = None) -> ConfigTiendas:
    ruta = ruta or ruta_config()
    try:
        return ConfigTiendas.desde_json(ruta.read_text("utf-8"))
    except (OSError, ValueError, TypeError, KeyError):
        return ConfigTiendas()


def guardar_config(cfg: ConfigTiendas, ruta: Path | None = None):
    ruta = ruta or ruta_config()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(cfg.a_json(), "utf-8")


@dataclass
class FacturaT:
    cdc: str
    numero: str = ""
    fecha: str = ""
    cliente: str = ""
    total: object = None
    campos: dict[str, str] = field(default_factory=dict)
    items: list[dict] = field(default_factory=list)

    @property
    def es_factura(self) -> bool:
        """Solo las facturas (no notas de crédito, remisiones, etc.) son salida de inventario."""
        tipo = self.campos.get("Tipo Documento", "").lower()
        return (not tipo) or tipo.startswith("factura")


@dataclass
class Resultado:
    factura: FacturaT
    tienda: str
    motivo: str
    seguridad: float | None = None        # 0..1; None = decidido por regla o a mano
    sugerida: str = ""                    # lo que propuso el modelo (o la base de productos)
    probabilidades: dict[str, float] = field(default_factory=dict)
    revisar: bool = False                 # el modelo no estaba seguro
    base: str = ""                        # qué dijo la base de productos: "", "propia", "mezcla", "sugiere"


# ------------------------------------------------------------ normalizar
def _norm(texto) -> str:
    """Mayúsculas, sin tildes y sin espacios extra, para comparar."""
    t = unicodedata.normalize("NFKD", str(texto if texto is not None else ""))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().upper()


def _clave_codigo(codigo) -> str:
    """Código de producto comparable: sin espacios ni ceros a la izquierda si es numérico.

    También quita lo que agregan los exportadores: ="0009", '0009 y 9.0.
    """
    if isinstance(codigo, float) and codigo.is_integer():
        codigo = int(codigo)
    t = _norm(codigo)
    m = re.fullmatch(r'="?(.*?)"?', t)
    t = (m.group(1) if m else t).strip("'\" ")
    m = re.fullmatch(r"(\d+)\.0+", t)
    t = m.group(1) if m else t
    return t.lstrip("0") or t if t.isdigit() else t


def _clave_numero(numero: str) -> str:
    """001-002-0000123 y 1-2-123 son la misma factura."""
    partes = re.findall(r"\d+", str(numero))
    return "-".join(str(int(p)) for p in partes) if len(partes) == 3 else ""


def _a_minutos(hora: str) -> int | None:
    m = re.match(r"\s*(\d{1,2})[:.](\d{2})", str(hora))
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


# ------------------------------------------------------------ leer reporte
def leer_reporte(ruta: str, info: dict | None = None) -> list[FacturaT]:
    """Lee el Excel del proceso automático. Omite las filas con error (info["con_error"]: cuántas facturas)."""
    from openpyxl import load_workbook

    wb = load_workbook(ruta, read_only=True, data_only=True)
    if "Detalle" not in wb.sheetnames:
        raise ValueError("El Excel no tiene la hoja «Detalle». Usa el reporte del proceso automático (SIFEN).")
    filas = wb["Detalle"].iter_rows(values_only=True)
    cab = [str(c or "").strip() for c in next(filas, [])]
    if "CDC" not in cab:
        raise ValueError("La hoja «Detalle» no tiene la columna CDC.")
    col = {nombre: i for i, nombre in enumerate(cab)}

    def v(fila, nombre, defecto=""):
        i = col.get(nombre)
        return fila[i] if i is not None and i < len(fila) and fila[i] is not None else defecto

    facturas: dict[str, FacturaT] = {}
    con_error: set[str] = set()
    for fila in filas:
        cdc = str(v(fila, "CDC")).strip()
        if not cdc:
            continue
        if str(v(fila, "Estado")).startswith("Error"):
            con_error.add(cdc)
            continue
        f = facturas.get(cdc)
        if f is None:
            numero = str(v(fila, "Nro. Factura"))
            partes = numero.split("-")
            est = str(v(fila, "Establecimiento")) or (partes[0] if len(partes) == 3 else (cdc[11:14] if len(cdc) == 44 else ""))
            pun = str(v(fila, "Punto Exp.")) or (partes[1] if len(partes) == 3 else (cdc[14:17] if len(cdc) == 44 else ""))
            fecha = str(v(fila, "Fecha"))
            hora = str(v(fila, "Hora"))
            if not hora:
                m = re.search(r"[T ](\d{2}:\d{2})", fecha)
                hora = m.group(1) if m else ""
            tipo = str(v(fila, "Tipo Documento"))
            if not tipo and len(cdc) == 44:
                import facturas_core
                tipo = facturas_core.tipo_documento(cdc)
            f = facturas[cdc] = FacturaT(
                cdc=cdc, numero=numero, fecha=fecha, cliente=str(v(fila, "Cliente")),
                total=v(fila, "Total Factura", None),
                campos={
                    "Establecimiento": est, "Punto Exp.": pun, "Establecimiento-Punto": f"{est}-{pun}",
                    "Tipo Documento": tipo, "Hora": hora, "RUC Cliente": str(v(fila, "RUC Cliente")),
                    "Cliente": str(v(fila, "Cliente")), "Nro. Factura": numero,
                },
            )
        codigo = v(fila, "Código Producto")
        desc = v(fila, "Descripción")
        if codigo != "" or desc != "":
            f.items.append({
                "codigo": codigo, "descripcion": desc, "cantidad": v(fila, "Cantidad", None),
                "unidad": v(fila, "Unidad"), "precio": v(fila, "Precio Unitario", None),
                "total": v(fila, "Total Ítem", None),
                "gtin": str(v(fila, "Código de Barras")), "info": str(v(fila, "Info Ítem")),
            })

    if "Campos" in wb.sheetnames:
        filas = wb["Campos"].iter_rows(values_only=True)
        cab = [str(c or "").strip() for c in next(filas, [])]
        for fila in filas:
            if not fila or not fila[0]:
                continue
            f = facturas.get(str(fila[0]).strip())
            if f is None:
                continue
            for nombre, valor in zip(cab[1:], fila[1:]):
                if nombre and valor not in (None, "") and nombre not in f.campos:
                    f.campos[nombre] = str(valor)
    wb.close()
    if info is not None:
        info["con_error"] = len(con_error - facturas.keys())
    return list(facturas.values())


def campos_disponibles(facturas: list[FacturaT]) -> list[str]:
    """Campos presentes en al menos una factura, los útiles primero."""
    todos: dict[str, int] = {}
    for f in facturas:
        for k, valor in f.campos.items():
            if valor not in ("", None):
                todos[k] = todos.get(k, 0) + 1
    import facturas_core
    primero = CAMPOS_BASE + facturas_core.CAMPOS_PRIMERO
    orden = [k for k in dict.fromkeys(primero) if k in todos]
    return orden + sorted(k for k in todos if k not in orden)


# ------------------------------------------------------------ productos
def hojas(ruta: str) -> list[str]:
    """Nombres de las hojas de un Excel ([] si no es un Excel)."""
    if Path(ruta).suffix.lower() not in (".xlsx", ".xlsm"):
        return []
    from openpyxl import load_workbook

    wb = load_workbook(ruta, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _filas_hoja(ws) -> list[tuple]:
    """Filas de una hoja, todas del mismo largo. No confía en el tamaño que declara el archivo,
    que algunos sistemas escriben mal (se perderían filas)."""
    if hasattr(ws, "reset_dimensions"):
        ws.reset_dimensions()
    filas = [tuple(f) for f in ws.iter_rows(values_only=True)]
    ancho = max((len(f) for f in filas), default=0)
    return [f + (None,) * (ancho - len(f)) for f in filas]


def _filas_texto(p: Path) -> list[tuple]:
    """Filas de un .csv/.txt, detectando codificación y separador."""
    raw = p.read_bytes()
    encs = ("utf-16",) if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "latin-1")
    for enc in encs:
        try:
            texto = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f"{p.name}: no se pudo leer el texto del archivo.")
    lineas = texto.splitlines()
    # separador: el que más aparece en las primeras líneas (tolera un título arriba)
    muestra = [l for l in lineas[:50] if l.strip()]
    sep = max(",;\t|", key=lambda s: (sum(1 for l in muestra if s in l), sum(l.count(s) for l in muestra)))
    # línea por línea: una comilla suelta (p. ej. pulgadas) no se traga las filas siguientes
    return [tuple(next(csv.reader([l], delimiter=sep), [])) for l in lineas]


def _leer_tabla(ruta: str, hoja: str = "", elegir: str = "primera") -> tuple[list[str], list[tuple]]:
    """Encabezados y filas de un .xlsx/.xlsm/.csv/.txt.

    En un Excel con varias hojas se usa «hoja» si se indica. Si no:
    elegir="primera": la primera hoja que tiene encabezados reconocibles;
    elegir="ventas": la hoja con más filas que tenga columna de producto
    (el detalle de ventas, no un resumen por artículo).
    """
    p = Path(ruta)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            if hoja and hoja in wb.sheetnames:
                filas = _filas_hoja(wb[hoja])
            else:
                candidatas = []
                for ws in wb.worksheets:
                    fs = _filas_hoja(ws)
                    i = _fila_encabezado(fs)
                    if i is None:
                        continue
                    cab = [str(c or "").strip() for c in fs[i]]
                    utiles = sum(1 for f in fs[i + 1:] if any(str(c or "").strip() for c in f))
                    tiene_producto = any(x is not None for x in columnas_de_producto(cab))
                    candidatas.append((_puntos_encabezado(fs[i]), tiene_producto, utiles, fs))
                if elegir == "ventas":
                    con = [c for c in candidatas if c[1]] or candidatas
                    filas = max(con, key=lambda c: c[2])[3] if con else []
                else:
                    filas = next((c[3] for c in candidatas if c[0] >= 1), candidatas[0][3] if candidatas else [])
        finally:
            wb.close()
    else:
        filas = _filas_texto(p)
    i = _fila_encabezado(filas)
    if i is None:
        raise ValueError(f"{p.name}: no se encontró la fila de encabezados.")
    return [str(c or "").strip() for c in filas[i]], filas[i + 1:]


def _es_numero(c) -> bool:
    if isinstance(c, (int, float)):
        return True
    return bool(re.fullmatch(r"[\d.,\s/:-]+", str(c).strip()))


_PALABRAS_ENCABEZADO = ("COD", "DESCRIP", "PRODUCTO", "ARTICULO", "ITEM", "SKU", "CANT", "PRECIO", "TOTAL",
                        "IMPORTE", "MONTO", "FECHA", "TIENDA", "SUCURSAL", "NOMBRE", "DETALLE", "STOCK", "MARCA",
                        "FAMILIA", "RUBRO", "CATEGORIA", "UNIDAD", "IVA", "FACTURA", "CLIENTE", "REFERENCIA")


def _puntos_encabezado(fila) -> int:
    """Cuántas celdas de la fila parecen nombres de columna conocidos."""
    puntos = 0
    for c in fila:
        t = _norm(c).strip()
        if not t or _es_numero(c):
            continue
        if t.endswith(":"):
            puntos -= 1  # «Desde:», «Hasta:»… son filtros del reporte, no columnas
            continue
        # «IVA» solo como palabra entera: si no, «DEPORTIVA» parecería un encabezado
        puntos += any(p in t.split() if p == "IVA" else p in t for p in _PALABRAS_ENCABEZADO)
    return puntos


def _fila_encabezado(filas: list[tuple]) -> int | None:
    """Índice de la fila de encabezados.

    Primero se busca, entre las 30 primeras, la fila con más nombres de
    columna conocidos (Código, Descripción, Cantidad…). Si ninguna tiene, la
    primera que tiene casi tantas celdas como la más ancha y casi todo texto.
    Así se saltan títulos y filtros del reporte («REPORTE DE VENTAS…»,
    «Desde: 01/11 Hasta: 30/11») que suelen ir arriba.
    """
    llenas = [[c for c in f if str(c or "").strip()] for f in filas[:30]]
    ancho = max((len(f) for f in llenas), default=0)
    if ancho < 2:
        return None
    puntos = [(_puntos_encabezado(f) if len(f) >= 2 else -99) for f in llenas]
    if max(puntos) >= 1:
        return puntos.index(max(puntos))
    for i, f in enumerate(llenas):
        if len(f) >= 2 and len(f) >= 0.7 * ancho and sum(not _es_numero(c) for c in f) >= 0.6 * len(f):
            return i
    return next((i for i, f in enumerate(llenas) if len(f) >= 2), None)


def columnas_productos(ruta: str, hoja: str = "") -> list[str]:
    return [c for c in _leer_tabla(ruta, hoja)[0] if c]


def valores_columna(ruta: str, columna: str, limite: int = 200, hoja: str = "") -> list[str]:
    cab, filas = _leer_tabla(ruta, hoja)
    i = cab.index(columna)
    vistos: dict[str, None] = {}
    for f in filas:
        if i < len(f) and str(f[i] or "").strip():
            vistos.setdefault(str(f[i]).strip(), None)
            if len(vistos) >= limite:
                break
    return list(vistos)


# --------------------------------------------- stock de Sisplan (códigos de barras)
# En «Relatório de Estoque de Produto» cada fila es un talle/color de un producto, con hasta
# tres códigos de barras. Los tres sirven para reconocer el talle; en la pantalla de salida
# de Sisplan se carga BARRACLI.
_BARRAS = ("BARRACLI", "BARRA28", "BARRA")
_BARRA_CARGA = "BARRACLI"
_SIN_TALLE = ("", "U", "UN", "UNI", "UNICO", "UNICA")


def _clave_barra(x) -> str:
    """Código de barras comparable: a diferencia del de producto, los ceros a la izquierda cuentan."""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return _norm(x).strip("'\"=")


def _talle(x) -> str:
    """8/5, 8.5, 8,5 y 8 1/2 son el mismo talle; 7 1/4 queda junto («7+1/4») para no confundirlo con 7."""
    t = re.sub(r"(?<=\d)[ -]([1357]/[248])(?![\d/])", r"+\1", _norm(x)).replace("+1/2", "/5")
    return re.sub(r"(?<=\d)[.,](?=\d)", "/", t)


@dataclass
class Variante:
    """Un talle y color de un producto."""
    codigo: str
    descripcion: str
    color: str
    talle: str
    barras: dict[str, str] = field(default_factory=dict)  # columna -> código de barras
    deposito: str = ""
    stock: str = ""

    @property
    def clave(self):
        return _norm(self.codigo), _norm(self.color), _talle(self.talle)


class Catalogo:
    """Stock de una tienda: de lo que dice la factura al código de barras del talle vendido."""

    def __init__(self, variantes: list[Variante]):
        unicas: dict[tuple, Variante] = {}
        self.duenos: dict[tuple[str, str], set] = {}  # (columna, código de barras) -> variantes que lo usan
        for v in variantes:
            actual = unicas.setdefault(v.clave, v)
            for c, b in v.barras.items():
                actual.barras.setdefault(c, b)
                self.duenos.setdefault((c, _clave_barra(b)), set()).add(v.clave)
        self.variantes = unicas
        self.por_producto: dict[str, list[Variante]] = {}
        for v in unicas.values():
            self.por_producto.setdefault(_clave_codigo(v.codigo), []).append(v)

    def barra(self, v: Variante) -> str:
        """El código de barras para cargar en Sisplan, si es solo de ese talle y color (algunos se repiten)."""
        b = v.barras.get(_BARRA_CARGA)
        return b if b and len(self.duenos[(_BARRA_CARGA, _clave_barra(b))]) == 1 else ""

    def buscar(self, item: dict) -> tuple[Variante | None, str, list[Variante]]:
        """(talle vendido o None, por qué, talles posibles). Nunca adivina el talle."""
        codigo, gtin = item.get("codigo"), item.get("gtin")
        posibles = self.por_producto.get(_clave_codigo(codigo), [])
        # 1) la factura trae el código de barras
        for x in (gtin, codigo):
            b = _clave_barra(x)
            claves = set().union(*(self.duenos.get((c, b), set()) for c in _BARRAS)) if b else set()
            if x is codigo and posibles:
                break  # es un código de producto, no de barras
            if len(claves) == 1:
                return self.variantes[next(iter(claves))], "código de barras en la factura", []
            if claves:
                return None, "ese código de barras es de varios talles", [self.variantes[k] for k in sorted(claves)]
        if not posibles:
            return None, "el producto no está en el stock de esta tienda", []
        if len(posibles) == 1 and _talle(posibles[0].talle) in _SIN_TALLE:
            return posibles[0], "producto de talle único", []
        # 2) la factura trae el talle en la descripción
        hallados = self._por_talle(item, posibles)
        if len(hallados) == 1:
            return hallados[0], "talle en la descripción", []
        # Aunque quede un solo talle en stock no alcanza: el vendido puede ser otro que ya se agotó
        return None, ("coincide con varios talles o colores" if hallados else
                      "la factura no dice el talle, o ese talle no está en el stock"), hallados or posibles

    @staticmethod
    def _por_talle(item: dict, posibles: list[Variante]) -> list[Variante]:
        texto = _talle(f"{item.get('descripcion') or ''} | {item.get('info') or ''}")
        m = re.search(r"\b(?:TALLE|TALLA|TAMANHO|TAM)\b[\s.:#-]*([A-Z0-9/+]+)", texto)
        if m:
            fichas = {m.group(1)}
        else:
            # sin la palabra «talle» solo sirve lo que la factura agrega a la descripción del
            # producto: una M suelta en la descripción suele ser «masculino»
            base = next((b for v in posibles if (b := _talle(v.descripcion)) and b in texto), "")
            if not base:
                return []
            fichas = set(re.findall(r"[A-Z0-9/+]+", texto.replace(base, " ", 1)))
        hallados = [v for v in posibles if _talle(v.talle) in fichas]
        if len(hallados) > 1:
            por_color = [v for v in hallados if _norm(v.color) and _norm(v.color) in texto]
            hallados = por_color or hallados
        return hallados


def leer_catalogo(ruta: str) -> list[Variante]:
    """Talles y códigos de barras de un reporte de stock de Sisplan; [] si el archivo no es de ese tipo."""
    cab, filas = _leer_tabla(ruta, elegir="ventas")
    col = {_norm(c): i for i, c in reversed(list(enumerate(cab)))}
    barras = [c for c in _BARRAS if c in col]
    if "CODIGO" not in col or "TAM" not in col or not barras:
        return []

    def v(f, nombre):
        i = col.get(nombre)
        x = f[i] if i is not None and i < len(f) and f[i] is not None else ""
        return str(int(x) if isinstance(x, float) and x.is_integer() else x).strip()

    return [Variante(v(f, "CODIGO"), v(f, "DESC_PRODUTO"), v(f, "DESCCOR") or v(f, "COR"), v(f, "TAM"),
                     {c: b for c in barras if (b := v(f, c))}, v(f, "DEPOSITO"), v(f, "QTDE")) for f in filas if v(f, "CODIGO")]


def cargar_catalogos(cfg: ConfigTiendas) -> dict[str, Catalogo]:
    """{tienda: Catalogo} de las bases que traen talle y código de barras."""
    res = {}
    for t, rutas in cfg.productos_por_tienda.items():
        variantes = [v for r in rutas for v in leer_catalogo(r)]
        if variantes:
            res[t] = Catalogo(variantes)
    return res


def _agregar_barras(res: dict[str, set[str]], catalogos: dict[str, Catalogo]):
    """Permite reconocer la tienda cuando la factura trae el código de barras en vez del de producto."""
    productos: dict[str, set[str]] = {}
    for cat in catalogos.values():
        for (_, b), claves in cat.duenos.items():
            productos.setdefault(_clave_codigo(b), set()).update(_clave_codigo(k[0]) for k in claves)
    nuevos = {b: res[next(iter(ps))] for b, ps in productos.items()
              if len(ps) == 1 and b not in res and next(iter(ps)) in res}
    res.update(nuevos)


def codigos_vendidos(facturas: list[FacturaT]) -> set[str]:
    return {c for f in facturas if f.es_factura for it in f.items if (c := _clave_codigo(it.get("codigo")))}


def leer_base_tienda(ruta: str, info: dict | None = None, vendidos: set[str] | None = None) -> set[str]:
    """Códigos (normalizados) de la base de productos de UNA tienda, de todas las hojas que tengan código.

    Si hay varias columnas de código (interno, referencia, barras…) se usa la que
    más coincide con lo «vendido»; sin ese dato, la más probable por su nombre.
    """
    p = Path(ruta)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            tablas = [_filas_hoja(ws) for ws in wb.worksheets]
        finally:
            wb.close()
    else:
        tablas = [_filas_texto(p)]
    codigos: set[str] = set()
    columnas, vistas = [], []
    for filas in tablas:
        i = _fila_encabezado(filas)
        if i is None:
            continue
        cab = [str(c or "").strip() for c in filas[i]]
        vistas += [c for c in cab if c]
        opciones = [(ic, {c for f in filas[i + 1:] if ic < len(f) and f[ic] is not None
                          and (c := _clave_codigo(f[ic]))}) for ic in columnas_de_codigo(cab)]
        if not opciones:
            continue
        # max devuelve la primera si empatan: la más probable por su nombre
        ic, cods = max(opciones, key=lambda o: len(o[1] & vendidos) if vendidos else 0)
        codigos |= cods
        if cab[ic] not in columnas:
            columnas.append(cab[ic])
    if not columnas:
        raise ValueError(f"{p.name}: no encontré la columna del código de producto "
                         f"(columnas: {', '.join(vistas) or 'ninguna'}).")
    if not codigos:
        raise ValueError(f"{p.name}: no tiene ningún producto (la columna «{columnas[0]}» está vacía).")
    if info is not None:
        info.update(columna=", ".join(columnas), productos=len(codigos))
    return codigos


def cargar_productos(cfg: ConfigTiendas, vendidos: set[str] | None = None) -> dict[str, set[str]]:
    """{código normalizado: {tiendas}}: bases de cada tienda y/o base única con columna de tienda."""
    res: dict[str, set[str]] = {}
    for t, rutas in cfg.productos_por_tienda.items():
        if t not in cfg.tiendas:
            raise ValueError(f"La base de productos {', '.join(Path(r).name for r in rutas)} es de «{t}», "
                             "que ya no está en la lista de tiendas.")
        for ruta in rutas:
            for c in leer_base_tienda(ruta, vendidos=vendidos):
                res.setdefault(c, set()).add(t)
    if cfg.productos_ruta:
        for c, ts in _cargar_base_unica(cfg).items():
            res.setdefault(c, set()).update(ts)
    _agregar_barras(res, cargar_catalogos(cfg))
    # sin la base de una tienda, todo lo que venden las dos iría a la otra por error
    vacias = [t for t in cfg.tiendas if not any(t in ts for ts in res.values())]
    if vacias:
        raise ValueError(f"Las bases de productos no tienen ningún producto de: {', '.join(vacias)}. "
                         "Hacen falta las de todas las tiendas.")
    return res


def cobertura(facturas: list[FacturaT], productos: dict[str, set[str]], tiendas: list[str]) -> dict:
    """Cuántos productos vendidos están en las bases: total, encontrados, compartidos y por tienda."""
    vendidos = codigos_vendidos(facturas)
    hallados = [c for c in vendidos if c in productos]
    return {"total": len(vendidos), "encontrados": len(hallados),
            "compartidos": sum(1 for c in hallados if len(productos[c]) > 1),
            "por_tienda": {t: sum(1 for c in hallados if t in productos[c]) for t in tiendas}}


def _cargar_base_unica(cfg: ConfigTiendas) -> dict[str, set[str]]:
    cab, filas = _leer_tabla(cfg.productos_ruta, cfg.productos_hoja)
    try:
        ic = cab.index(cfg.productos_col_codigo)
        it = cab.index(cfg.productos_col_tienda)
    except ValueError as e:
        raise ValueError("Elige las columnas de código y de tienda de la base de productos.") from e
    mapa = {_norm(k): t for k, t in cfg.productos_mapa.items()}
    res: dict[str, set[str]] = {}
    for f in filas:
        if max(ic, it) >= len(f):
            continue
        codigo = _clave_codigo(f[ic])
        tienda = mapa.get(_norm(f[it]))
        if codigo and tienda and tienda != IGNORAR:
            res.setdefault(codigo, set()).add(tienda)
    return res


# ------------------------------------------------------------ reglas
def cumple(regla: Regla, f: FacturaT) -> bool:
    valor = f.campos.get(regla.campo) or {"Nro. Factura": f.numero, "Cliente": f.cliente}.get(regla.campo, "")
    if valor in ("", None):
        return False
    a, b = _norm(valor), _norm(regla.valor)
    op = regla.operador
    if op == "es igual a":
        if a == b:
            return True
        return a.isdigit() and b.isdigit() and int(a) == int(b)  # 002 == 2
    if op == "contiene":
        return bool(b) and b in a
    if op == "empieza con":
        return bool(b) and a.startswith(b)
    if op == "termina con":
        return bool(b) and a.endswith(b)
    if op == "entre horas":
        m = re.match(r"\s*(\d{1,2}[:.]\d{2})\s*-\s*(\d{1,2}[:.]\d{2})\s*$", regla.valor)
        h = _a_minutos(valor)
        if not m or h is None:
            return False
        ini, fin = _a_minutos(m.group(1)), _a_minutos(m.group(2))
        return ini <= h <= fin if ini <= fin else (h >= ini or h <= fin)  # cruza medianoche
    if op == "expresión regular":
        try:
            return re.search(regla.valor, str(valor), re.I) is not None
        except re.error:
            return False
    return False


def validar_regla(regla: Regla) -> str | None:
    """Mensaje de error si la regla está mal escrita, o None."""
    if not regla.campo:
        return "Falta el campo."
    if regla.operador not in OPERADORES:
        return f"Condición desconocida: {regla.operador}"
    if not str(regla.valor).strip():
        return "Falta el valor."
    if not regla.tienda:
        return "Falta la tienda."
    if regla.operador == "entre horas" and not re.match(r"\s*\d{1,2}[:.]\d{2}\s*-\s*\d{1,2}[:.]\d{2}\s*$", regla.valor):
        return "Para «entre horas» escribe el rango así: 08:00-14:00"
    if regla.operador == "expresión regular":
        try:
            re.compile(regla.valor)
        except re.error as e:
            return f"Expresión regular inválida: {e}"
    return None


def clasificar(facturas: list[FacturaT], cfg: ConfigTiendas,
               productos: dict[str, set[str]] | None = None) -> list[Resultado]:
    resultados = []
    for f in facturas:
        tienda, motivo = None, ""
        for i, r in enumerate(cfg.reglas, 1):
            if cumple(r, f):
                tienda, motivo = r.tienda, f"Regla {i}: {r.campo} {r.operador} «{r.valor}»"
                break
        sugerida = base = ""
        if tienda is None and productos:
            encontradas: dict[str, int] = {}
            conocidos = 0
            for it in f.items:
                ts = productos.get(_clave_codigo(it.get("codigo")))
                if ts:
                    conocidos += 1
                    for t in ts:
                        encontradas[t] = encontradas.get(t, 0) + 1
            faltan = len(f.items) - conocidos
            # la tienda que tiene TODOS los productos conocidos de la factura (si hay una sola)
            unicas = [t for t, n in encontradas.items() if n == conocidos]
            if conocidos and len(unicas) == 1:
                if not faltan:
                    tienda = unicas[0]
                    if len(encontradas) == 1:
                        base = "propia"  # ningún producto está en la otra tienda
                    motivo = (f"Base de productos: los {conocidos} ítem(s) están en {tienda}"
                              + (" (algunos también en otra tienda)" if len(encontradas) > 1 else ""))
                else:
                    # hay productos que no están en ninguna base: se sugiere, pero no se decide solo
                    sugerida, base = unicas[0], "sugiere"
                    motivo = (f"Base de productos: {conocidos} ítem(s) apuntan a {sugerida}, pero {faltan} "
                              "no están en ninguna base")
            elif conocidos and not unicas:
                base = "mezcla"
                motivo = "Base de productos: hay ítems que solo están en " + " y otros que solo están en ".join(
                    sorted(encontradas)) + " (factura mezclada)"
            elif conocidos:
                motivo = "Base de productos: todos los ítems están en las dos tiendas"
            elif f.items:
                motivo = "Base de productos: ningún ítem está en las bases"
        if tienda is None:
            tienda, motivo = SIN_DETERMINAR, motivo or "Ninguna regla cumplió"
        resultados.append(Resultado(f, tienda, motivo, sugerida=sugerida, base=base))
    return resultados


# ------------------------------------------------------------ aprender
@dataclass
class Sugerencia:
    titulo: str
    reglas: list[Regla]
    cubre: int        # facturas del reporte a las que les asigna tienda
    total: int        # facturas del reporte
    aciertos: str     # p. ej. "4/4 ejemplos"
    nota: str = ""


def _informativo(campo: str) -> bool:
    return campo not in _CAMPOS_NO_INFORMATIVOS and not campo.startswith(_PREFIJOS_MONTO)


def buscar_ejemplos(facturas: list[FacturaT], ejemplos: dict[str, str]) -> tuple[list[tuple[FacturaT, str]], list[str]]:
    """Relaciona cada ejemplo (CDC o Nro. de factura) con su factura del reporte."""
    por_cdc = {f.cdc: f for f in facturas}
    por_num = {_clave_numero(f.numero): f for f in facturas if _clave_numero(f.numero)}
    pares, faltan = [], []
    for clave, tienda in ejemplos.items():
        k = re.sub(r"\s", "", str(clave))
        f = por_cdc.get(k) or por_num.get(_clave_numero(k))
        if f is None:
            faltan.append(clave)
        else:
            pares.append((f, tienda))
    return pares, faltan


def aprender(facturas: list[FacturaT], ejemplos: dict[str, str], max_sugerencias: int = 8) -> list[Sugerencia]:
    """Propone reglas comparando todos los campos de las facturas de ejemplo."""
    pares, faltan = buscar_ejemplos(facturas, ejemplos)
    if faltan:
        raise ValueError("No encontré en el reporte estas facturas de ejemplo: " + ", ".join(map(str, faltan)))
    tiendas = sorted({t for _, t in pares})
    if len(tiendas) < 2:
        raise ValueError("Necesito al menos una factura de ejemplo de cada tienda (mínimo 2 tiendas).")

    campos = sorted({k for f, _ in pares for k in f.campos if _informativo(k)})
    sugerencias: list[Sugerencia] = []

    def evaluar(titulo, reglas, nota=""):
        cfg = ConfigTiendas(tiendas=tiendas, reglas=reglas)
        res = clasificar(facturas, cfg)
        cubre = sum(1 for r in res if r.tienda != SIN_DETERMINAR)
        ok = sum(1 for f, t in pares if clasificar([f], cfg)[0].tienda == t)
        if ok == len(pares):
            sugerencias.append(Sugerencia(titulo, reglas, cubre, len(facturas), f"{ok}/{len(pares)} ejemplos", nota))

    for campo in campos:
        por_tienda: dict[str, set[str]] = {t: set() for t in tiendas}
        completo = True
        for f, t in pares:
            valor = f.campos.get(campo, "")
            if valor in ("", None):
                completo = False
                break
            por_tienda[t].add(_norm(valor))
        if not completo:
            continue

        # a) valor exacto: cada tienda tiene sus propios valores, sin compartir
        todos = [v for vs in por_tienda.values() for v in vs]
        if len(todos) == len(set(todos)) and all(len(vs) <= 3 for vs in por_tienda.values()):
            reglas = [Regla(campo, "es igual a", v, t) for t in tiendas for v in sorted(por_tienda[t])]
            nota = ""
            if all(len(vs) == 1 for vs in por_tienda.values()):
                nota = "Cada tienda tiene un valor propio."
            evaluar(f"«{campo}» distingue las tiendas", reglas, nota)

        # b) texto libre: palabras que aparecen en todos los ejemplos de una tienda y en ninguno de las otras
        if campo != "Hora":
            palabras = {t: None for t in tiendas}
            for f, t in pares:
                ws = set(re.findall(r"[A-Z0-9]{2,}", _norm(f.campos.get(campo, ""))))
                palabras[t] = ws if palabras[t] is None else (palabras[t] & ws)
            propias = {}
            for t in tiendas:
                otras = set().union(*(palabras[o] or set() for o in tiendas if o != t))
                exclusivas = sorted((palabras[t] or set()) - otras, key=lambda w: (-len(w), w))
                if exclusivas:
                    propias[t] = exclusivas[0]
            if len(propias) == len(tiendas) and not (len(todos) == len(set(todos)) and len(set(todos)) == len(tiendas)):
                reglas = [Regla(campo, "contiene", propias[t], t) for t in tiendas]
                evaluar(f"«{campo}» contiene una palabra propia de cada tienda", reglas)

        # c) horario: rangos de hora que no se pisan
        if campo == "Hora":
            rangos = {}
            for t in tiendas:
                ms = [_a_minutos(f.campos.get("Hora", "")) for f, tt in pares if tt == t]
                if None in ms:
                    break
                rangos[t] = (min(ms), max(ms))
            else:
                orden = sorted(rangos.items(), key=lambda x: x[1][0])
                if all(orden[i][1][1] < orden[i + 1][1][0] for i in range(len(orden) - 1)):
                    reglas = [Regla("Hora", "entre horas",
                                    f"{a // 60:02d}:{a % 60:02d}-{b // 60:02d}:{b % 60:02d}", t)
                              for t, (a, b) in orden]
                    evaluar("Horario de emisión distinto en cada tienda", reglas,
                            "Débil: se basa solo en la hora de los ejemplos; revisa con más ejemplos.")

    sugerencias.sort(key=lambda s: (bool(s.nota.startswith("Débil")), -s.cubre, len(s.reglas)))
    vistos, unicas = set(), []
    for s in sugerencias:
        clave = tuple((r.campo, r.operador, r.valor, r.tienda) for r in s.reglas)
        if clave not in vistos:
            vistos.add(clave)
            unicas.append(s)
    return unicas[:max_sugerencias]


# ------------------------------------------------------------ salida
def _num(x):
    if isinstance(x, (int, float)):
        return x
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return None


def _hoja(nombre: str, usados: set) -> str:
    n = re.sub(r"[\[\]:*?/\\]", "-", nombre)[:31] or "Hoja"
    base, i = n, 2
    while n.lower() in usados:
        sufijo = f" ({i})"
        n = base[:31 - len(sufijo)] + sufijo
        i += 1
    usados.add(n.lower())
    return n


def _clave_salida(it: dict) -> tuple:
    """Se suma solo lo que tiene exactamente el mismo código y la misma unidad («1» y «001» pueden ser
    productos distintos en el sistema)."""
    codigo = str(it.get("codigo") if it.get("codigo") is not None else "").strip()
    return codigo or "DESC:" + _norm(it.get("descripcion")), _norm(it.get("unidad"))


def verificar_escribibles(rutas: list[str]):
    """Avisa antes de escribir nada si algún archivo está abierto: si no, quedarían unos nuevos y otros viejos."""
    for r in rutas:
        if os.path.exists(r):
            try:
                with open(r, "r+b"):
                    pass
            except OSError as e:
                raise PermissionError(f"No se puede escribir {os.path.basename(r)} (Permission denied). "
                                      "No se cambió ningún archivo.") from e


def escribir_salida(resultados: list[Resultado], ruta: str, tiendas: list[str]):
    """Excel para el RPA de salida de inventario, una hoja por tienda."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    usados: set = set()

    def hoja(nombre, cab, anchos, primera=False):
        ws = wb.active if primera else wb.create_sheet()
        ws.title = _hoja(nombre, usados)
        ws.append(cab)
        for i, ancho in enumerate(anchos, 1):
            c = ws.cell(row=1, column=i)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
            ws.column_dimensions[get_column_letter(i)].width = ancho
        ws.freeze_panes = "A2"
        return ws

    orden = list(dict.fromkeys(tiendas + [r.tienda for r in resultados
                                          if r.tienda not in (SIN_DETERMINAR, NO_FACTURA)]))

    # Resumen
    res = hoja("Resumen", ["Tienda", "Facturas", "Ítems", "Unidades a dar de salida",
                           "Otros documentos (no salida)"], [24, 12, 10, 24, 28], primera=True)
    extras = [SIN_DETERMINAR] + ([NO_FACTURA] if any(r.tienda == NO_FACTURA for r in resultados) else [])
    for t in orden + extras:
        rs = [r for r in resultados if r.tienda == t]
        fact = [r for r in rs if r.factura.es_factura]
        unidades = sum(_num(it.get("cantidad")) or 0 for r in fact for it in r.factura.items)
        res.append([t, len(fact), sum(len(r.factura.items) for r in fact), unidades, len(rs) - len(fact)])

    # Una hoja de salida por tienda (solo facturas, agrupado por producto)
    for t in orden:
        ws = hoja(f"Salida {t}", ["Código", "Descripción", "Unidad", "Cantidad", "Facturas", "Nros. de factura"],
                  [18, 44, 10, 12, 10, 60])
        agrupado: dict[str, dict] = {}
        for r in resultados:
            if r.tienda != t or not r.factura.es_factura:
                continue
            for it in r.factura.items:
                clave = _clave_salida(it)
                g = agrupado.setdefault(clave, {"codigo": it.get("codigo"), "desc": it.get("descripcion"),
                                                "unidad": it.get("unidad"), "cant": 0, "nros": []})
                g["cant"] += _num(it.get("cantidad")) or 0
                if r.factura.numero not in g["nros"]:
                    g["nros"].append(r.factura.numero)
        for g in sorted(agrupado.values(), key=lambda g: str(g["codigo"])):
            ws.append([g["codigo"], g["desc"], g["unidad"], g["cant"], len(g["nros"]),
                       ", ".join(g["nros"])[:32000]])

    # Facturas con su tienda y motivo
    wf = hoja("Facturas", ["CDC", "Nro. Factura", "Fecha", "Tipo Documento", "Cliente", "Total", "Tienda",
                           "Seguridad", "Sugerencia del robot", "Motivo"],
              [48, 18, 20, 26, 30, 14, 22, 11, 22, 70])
    for r in resultados:
        f = r.factura
        wf.append([f.cdc, f.numero, f.fecha, f.campos.get("Tipo Documento", ""), f.cliente, f.total,
                   r.tienda, r.seguridad, r.sugerida, r.motivo])
    for (c,) in wf.iter_rows(min_row=2, min_col=8, max_col=8):
        c.number_format = "0%"
    wf.auto_filter.ref = wf.dimensions

    # Detalle por ítem (para el RPA si necesita ir factura por factura)
    wd = hoja("Detalle", ["Tienda", "CDC", "Nro. Factura", "Fecha", "Tipo Documento", "Código", "Descripción",
                          "Cantidad", "Unidad"], [18, 48, 18, 20, 26, 18, 44, 12, 10])
    for r in resultados:
        f = r.factura
        for it in f.items:
            wd.append([r.tienda, f.cdc, f.numero, f.fecha, f.campos.get("Tipo Documento", ""), it.get("codigo"),
                       it.get("descripcion"), _num(it.get("cantidad")), it.get("unidad")])
    wd.auto_filter.ref = wd.dimensions

    # Para revisar a mano: las que quedaron sin tienda
    sin = [r for r in resultados if r.tienda == SIN_DETERMINAR]
    if sin:
        ws = hoja("Revisar a mano", ["CDC", "Nro. Factura", "Fecha", "Cliente", "Total", "Sugerencia del robot",
                                     "Seguridad", "Productos", "Motivo"],
                  [48, 18, 20, 30, 14, 22, 11, 70, 60])
        for r in sin:
            prods = "; ".join(f"{it.get('cantidad')} x {it.get('descripcion') or it.get('codigo')}"
                              for it in r.factura.items)[:32000]
            ws.append([r.factura.cdc, r.factura.numero, r.factura.fecha, r.factura.cliente, r.factura.total,
                       r.sugerida, r.seguridad, prods, r.motivo])
        for (c,) in ws.iter_rows(min_row=2, min_col=7, max_col=7):
            c.number_format = "0%"

    os.makedirs(os.path.dirname(os.path.abspath(ruta)), exist_ok=True)
    wb.save(ruta)


def nombre_por_tienda(ruta: str, tienda: str) -> str:
    """«salida.xlsx» + «NY Store» -> «salida - NY Store.xlsx» (en la misma carpeta)."""
    p = Path(ruta)
    limpio = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", tienda).strip(" .") or "tienda"
    return str(p.with_name(f"{p.stem} - {limpio}.xlsx"))


def escribir_por_tienda(resultados: list[Resultado], ruta: str, tiendas: list[str],
                        catalogos: dict[str, Catalogo] | None = None, info: dict | None = None) -> dict[str, str]:
    """Un Excel por tienda para el RPA de salida de inventario. Devuelve {tienda: ruta}.

    Hojas: «Salida» (una fila por producto con la cantidad total a descontar),
    «Detalle» (una fila por producto de cada factura) y «Facturas». Si la base de
    la tienda trae códigos de barras, también «Código de barras» (una fila por
    talle, para cargar escaneando) y «Falta talle» (lo que la persona tiene que decidir; los talles
    posibles van en «Opciones de talle»);
    entre las dos suman lo mismo que «Salida». info: {tienda: (unidades con código, sin código)}. Solo
    facturas ya asignadas a esa tienda: ni notas de crédito ni las sin decidir.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    rutas = {}
    for t in tiendas:
        suyas = [r.factura for r in resultados if r.tienda == t and r.factura.es_factura]
        wb = Workbook()

        def hoja(nombre, cab, anchos, primera=False):
            ws = wb.active if primera else wb.create_sheet()
            ws.title = nombre
            ws.append(cab)
            for i, ancho in enumerate(anchos, 1):
                c = ws.cell(row=1, column=i)
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
                ws.column_dimensions[get_column_letter(i)].width = ancho
            ws.freeze_panes = "A2"
            return ws

        ws = hoja("Salida", ["Código", "Descripción", "Cantidad", "Unidad", "Facturas"], [18, 46, 12, 10, 10], True)
        agrupado: dict[str, dict] = {}
        for f in suyas:
            for it in f.items:
                clave = _clave_salida(it)
                g = agrupado.setdefault(clave, {"codigo": it.get("codigo"), "desc": it.get("descripcion"),
                                                "unidad": it.get("unidad"), "cant": 0, "facts": set()})
                g["cant"] += _num(it.get("cantidad")) or 0
                g["facts"].add(f.cdc)
        for g in sorted(agrupado.values(), key=lambda g: str(g["codigo"])):
            ws.append([g["codigo"], g["desc"], g["cant"], g["unidad"], len(g["facts"])])

        cat = (catalogos or {}).get(t)
        if cat:
            con: dict[tuple, dict] = {}
            falta: dict[tuple, dict] = {}
            for f in suyas:
                for it in f.items:
                    var, motivo, posibles = cat.buscar(it)
                    barra = cat.barra(var) if var else ""
                    if var and not barra:
                        falla = "BARRACLI repetido" if var.barras.get(_BARRA_CARGA) else "sin BARRACLI"
                        motivo, posibles = f"talle {var.talle} {var.color}: {falla} en Sisplan", [var]
                    if barra:
                        g = con.setdefault(var.clave, {"var": var, "barra": barra, "cant": 0, "nros": {}})
                    else:
                        g = falta.setdefault(_clave_salida(it) + (_norm(it.get("descripcion")), motivo), {
                            "it": it, "motivo": motivo, "posibles": posibles, "cant": 0, "nros": {}})
                    g["cant"] += _num(it.get("cantidad")) or 0
                    g["nros"][f.numero] = None
            wb_ = hoja("Código de barras", ["Código de barras", "Cantidad", "Código", "Descripción", "Talle", "Color",
                                            "Depósito", *_BARRAS, "Nros. de factura"],
                       [20, 10, 20, 46, 9, 14, 10, 18, 18, 18, 50])
            for g in sorted(con.values(), key=lambda g: g["var"].clave):
                v = g["var"]
                wb_.append([g["barra"], g["cant"], v.codigo, v.descripcion, v.talle, v.color, v.deposito,
                            *(v.barras.get(c) for c in _BARRAS), ", ".join(g["nros"])[:32000]])
            if falta:
                wt = hoja("Falta talle", ["Código", "Descripción", "Cantidad", "Motivo", "Talles en stock",
                                          "Nros. de factura", "Nº"], [20, 46, 10, 50, 70, 50, 6])
                wo = hoja("Opciones de talle", ["Nº", "Código de barras", "Código", "Descripción", "Talle", "Color",
                                                "Depósito", "Stock"], [6, 20, 20, 46, 9, 14, 10, 8])
                for n, g in enumerate(sorted(falta.values(), key=lambda g: str(g["it"].get("codigo"))), 1):
                    for v in g["posibles"]:
                        if cat.barra(v):
                            wo.append([n, cat.barra(v), v.codigo, v.descripcion, v.talle, v.color, v.deposito, v.stock])
                    ops = "; ".join(f"{v.talle} {v.color}: {cat.barra(v) or 'sin BARRACLI propio'}" for v in g["posibles"])
                    wt.append([g["it"].get("codigo"), g["it"].get("descripcion"), g["cant"], g["motivo"],
                               ops[:32000], ", ".join(g["nros"])[:32000], n])
            if info is not None:
                info[t] = (sum(g["cant"] for g in con.values()), sum(g["cant"] for g in falta.values()))

        wd = hoja("Detalle", ["Nro. Factura", "Fecha", "Código", "Descripción", "Cantidad", "Unidad",
                              "Precio Unitario", "Total Ítem", "CDC"], [18, 20, 18, 46, 12, 10, 14, 14, 48])
        for f in suyas:
            for it in f.items:
                wd.append([f.numero, f.fecha, it.get("codigo"), it.get("descripcion"), _num(it.get("cantidad")),
                           it.get("unidad"), it.get("precio"), it.get("total"), f.cdc])
        wd.auto_filter.ref = wd.dimensions

        wf = hoja("Facturas", ["Nro. Factura", "Fecha", "Cliente", "Total", "CDC"], [18, 20, 34, 14, 48])
        for f in suyas:
            wf.append([f.numero, f.fecha, f.cliente, f.total, f.cdc])

        destino = nombre_por_tienda(ruta, t)
        os.makedirs(os.path.dirname(os.path.abspath(destino)), exist_ok=True)
        wb.save(destino)
        rutas[t] = destino
    return rutas


def resumen(resultados: list[Resultado], tiendas: list[str]) -> dict[str, int]:
    cuenta = {t: 0 for t in tiendas}
    cuenta[SIN_DETERMINAR] = 0
    for r in resultados:
        cuenta[r.tienda] = cuenta.get(r.tienda, 0) + 1
    return cuenta


# =====================================================================
#  Aprendizaje: qué se vende en cada tienda
# =====================================================================
#
# Se entrena con facturas de las que se sabe la tienda (p. ej. las de este
# mes, generadas por el proceso automático por separado para cada tienda).
# Aprende, por tienda, en cuántas facturas aparece cada código de producto y
# cada palabra de la descripción («ZAPATILLA», «RUNNING», «DEPORTIVO»…).
# Para una factura nueva suma la evidencia de cada producto (código conocido,
# o si es nuevo, las palabras de su descripción) y da una probabilidad por
# tienda. Si la mayor no llega al umbral, la factura se marca para revisar.

import math

_PALABRAS_VACIAS = {"DE", "DEL", "LA", "EL", "LOS", "LAS", "CON", "SIN", "PARA", "POR", "UND", "UNI", "UNIDAD",
                    "PCS", "PZA", "CM", "MM", "ML", "KG", "GR", "LT", "NRO", "TALLE", "TALLA", "COLOR"}
_TOPE_ITEM = 3.0       # evidencia máxima que aporta un solo ítem (evita exceso de confianza)
_PESO_PALABRAS = 0.6   # las palabras pesan menos que el código exacto
_CONTRADICE = 1.5      # los productos «apuntan a otra tienda» si la favorecen por más de esto
_MIN_PRODUCTOS_SI_NUEVOS = 1.0  # si hay productos nunca vistos, lo conocido solo (× umbral) tiene que bastar
_PROPIOS_SI_NUEVOS = 1  # productos típicos necesarios si además hay productos nunca vistos
_PIDE_PROPIO = True    # exigir al menos un producto típico de la tienda elegida
_DISTINTIVO = 0.35     # evidencia de un ítem para contar como «típico» (≈ el doble de frecuente)
_BETA = 2              # ventas «virtuales» que se suponen repartidas según el tamaño de cada tienda


def _palabras(descripcion) -> set[str]:
    return {w for w in re.findall(r"[A-Z]{3,}", _norm(descripcion)) if w not in _PALABRAS_VACIAS}


@dataclass
class Modelo:
    tiendas: list[str]
    facturas: dict[str, int] = field(default_factory=dict)                    # tienda -> nº facturas
    por_codigo: dict[str, dict[str, int]] = field(default_factory=dict)       # código -> tienda -> nº facturas
    por_palabra: dict[str, dict[str, int]] = field(default_factory=dict)      # palabra -> tienda -> nº facturas
    nombres: dict[str, str] = field(default_factory=dict)                     # código -> descripción
    aprendidas: dict[str, str] = field(default_factory=dict)                  # CDC ya aprendido -> tienda

    # ---------------------------------------------------------- persistir
    def a_json(self) -> str:
        return json.dumps(asdict(self), ensure_ascii=False)

    @classmethod
    def desde_json(cls, texto: str) -> "Modelo":
        d = json.loads(texto)
        if isinstance(d.get("aprendidas"), list):  # formato anterior: solo la lista de CDC
            d["aprendidas"] = {c: "" for c in d["aprendidas"]}
        return cls(**d)

    def guardar(self, ruta: Path | None = None):
        ruta = ruta or ruta_modelo()
        ruta.parent.mkdir(parents=True, exist_ok=True)
        ruta.write_text(self.a_json(), "utf-8")

    @classmethod
    def cargar(cls, ruta: Path | None = None) -> "Modelo | None":
        try:
            return cls.desde_json((ruta or ruta_modelo()).read_text("utf-8"))
        except (OSError, ValueError, TypeError):
            return None

    # ---------------------------------------------------------- aprender
    def agregar(self, items: list[dict], t: str):
        """Suma una factura (lista de ítems) de la tienda t."""
        if t not in self.tiendas:
            self.tiendas.append(t)
        self.facturas[t] = self.facturas.get(t, 0) + 1
        codigos, palabras = set(), set()
        for it in items:
            c = _clave_codigo(it.get("codigo"))
            if c:
                codigos.add(c)
                if it.get("descripcion"):
                    self.nombres.setdefault(c, str(it.get("descripcion"))[:80])
            palabras |= _palabras(it.get("descripcion"))
        for c in codigos:
            d = self.por_codigo.setdefault(c, {})
            d[t] = d.get(t, 0) + 1
        for w in palabras:
            d = self.por_palabra.setdefault(w, {})
            d[t] = d.get(t, 0) + 1

    def quitar(self, items: list[dict], t: str):
        """Resta una factura aprendida en la tienda t (para corregir una decisión)."""
        if self.facturas.get(t):
            self.facturas[t] -= 1
        codigos = {c for c in (_clave_codigo(it.get("codigo")) for it in items) if c}
        palabras = set().union(*(_palabras(it.get("descripcion")) for it in items)) if items else set()
        for tabla, claves in ((self.por_codigo, codigos), (self.por_palabra, palabras)):
            for c in claves:
                d = tabla.get(c, {})
                if d.get(t):
                    d[t] -= 1
                    if not d[t]:
                        del d[t]
                if c in tabla and not tabla[c]:
                    del tabla[c]

    # ---------------------------------------------------------- predecir
    def _evidencia(self, cuentas: dict[str, int]) -> dict[str, float]:
        """Log-probabilidad centrada por tienda para un código o palabra.

        La tasa de cada tienda es «en qué parte de sus facturas aparece», así la
        tienda con más ventas no gana siempre. Una tienda que nunca lo vendió no
        recibe una tasa fija inventada (eso favorecía a la tienda chica): se le
        presta la tasa general del producto, con más peso cuantas menos
        facturas tenga esa tienda. Así, que la tienda chica no lo haya vendido
        en pocas facturas casi no cuenta, y un producto que solo vende la
        tienda grande nunca empuja hacia la chica.
        """
        k = len(self.tiendas)
        n_total = sum(self.facturas.get(t, 0) for t in self.tiendas) or 1
        # A cada tienda se le suman _BETA apariciones «virtuales», repartidas según su tamaño:
        # mientras haya pocas ventas del producto, la evidencia queda cerca de «se vende en
        # proporción a cada tienda» (no dice nada). Recién con varias ventas pesa de verdad.
        tasas = {t: (cuentas.get(t, 0) + _BETA * self.facturas.get(t, 0) / n_total)
                 / max(self.facturas.get(t, 0), 1) for t in self.tiendas}
        total = sum(tasas.values())
        logs = {t: math.log(tasas[t] / total) for t in self.tiendas}
        media = sum(logs.values()) / k
        return {t: logs[t] - media for t in self.tiendas}

    def predecir(self, items: list[dict]) -> tuple[dict[str, float], str]:
        d = self.analizar(items)
        return d["probs"], d["motivo"]

    def analizar(self, items: list[dict]) -> dict:
        """Probabilidad por tienda y de dónde sale.

        probs: con la proporción de ventas de cada tienda (si una tienda vende
        40 veces más, una factura «neutra» es probablemente de esa tienda).
        probs_productos: solo lo que dicen los productos, sin esa proporción.
        """
        k = len(self.tiendas)
        n_fact = sum(self.facturas.get(t, 0) for t in self.tiendas)
        previa = {t: math.log((self.facturas.get(t, 0) + 1) / (n_fact + k)) for t in self.tiendas}
        puntaje = {t: 0.0 for t in self.tiendas}
        votos = {t: 0 for t in self.tiendas}
        distintivos = {t: 0 for t in self.tiendas}  # ítems que claramente son más de esa tienda
        conocidos = por_palabras = nuevos = 0
        for it in items:
            c = _clave_codigo(it.get("codigo"))
            ev = None
            if c and c in self.por_codigo:
                ev = self._evidencia(self.por_codigo[c])
                conocidos += 1
            else:
                ws = [w for w in _palabras(it.get("descripcion"))
                      if w in self.por_palabra and sum(self.por_palabra[w].values()) >= 2]
                if ws:
                    evs = [self._evidencia(self.por_palabra[w]) for w in ws]
                    ev = {t: _PESO_PALABRAS * sum(e[t] for e in evs) / len(evs) for t in self.tiendas}
                    por_palabras += 1
                else:
                    nuevos += 1
            if ev:
                for t in self.tiendas:
                    puntaje[t] += max(-_TOPE_ITEM, min(_TOPE_ITEM, ev[t]))
                mejor = max(ev, key=ev.get)
                if ev[mejor] > 0.05:
                    votos[mejor] += 1
                if ev[mejor] > _DISTINTIVO:
                    distintivos[mejor] += 1
        def softmax(x):
            m = max(x.values())
            e = {t: math.exp(x[t] - m) for t in self.tiendas}
            z = sum(e.values())
            return {t: e[t] / z for t in self.tiendas}

        probs = softmax({t: previa[t] + puntaje[t] for t in self.tiendas})
        probs_productos = softmax(puntaje)

        partes = []
        for t in sorted(votos, key=lambda x: -votos[x]):
            if votos[t]:
                partes.append(f"{votos[t]} ítem(s) típicos de {t}")
        if por_palabras:
            partes.append(f"{por_palabras} reconocido(s) por la descripción")
        if nuevos:
            partes.append(f"{nuevos} producto(s) nunca vistos")
        if not conocidos and not por_palabras:
            partes = ["Ningún producto conocido: el robot no tiene cómo saber la tienda"]
        return {"probs": probs, "probs_productos": probs_productos, "motivo": "; ".join(partes),
                "conocidos": conocidos, "por_palabras": por_palabras, "nuevos": nuevos,
                "distintivos": distintivos}

    def decidir(self, items: list[dict], umbral: float) -> tuple[str, bool, dict]:
        """(tienda más probable, ¿asignar sin preguntar?, análisis).

        Se asigna sola solo si:
        - la probabilidad llega al umbral;
        - al menos un producto es típico de esa tienda (una factura solo con
          productos que venden las dos tiendas se pregunta: no hay cómo saber);
        - los productos no apuntan a OTRA tienda (que la tienda grande «gane»
          solo por vender más, contra lo que dicen los productos, es justo el
          caso dudoso);
        - si hay productos nunca vistos, lo conocido alcanza por sí solo.
        """
        d = self.analizar(items)
        probs, pp = d["probs"], d["probs_productos"]
        mejor = max(probs, key=probs.get)
        otra = max(pp, key=pp.get)
        contradice = otra != mejor and pp[otra] > _CONTRADICE * pp[mejor]
        # Si la factura tiene productos nunca vistos, lo conocido tiene que bastar por sí
        # solo (sin la proporción de ventas): un producto nuevo puede ser de cualquier tienda.
        min_pp = _MIN_PRODUCTOS_SI_NUEVOS * umbral if d["nuevos"] else 0.0
        propio = d["distintivos"][mejor] >= (_PROPIOS_SI_NUEVOS if d["nuevos"] else 1) or not _PIDE_PROPIO
        auto = (probs[mejor] >= umbral and bool(d["conocidos"] or d["por_palabras"]) and not contradice
                and pp[mejor] >= min_pp and propio)
        if contradice:
            d["motivo"] += f"; los productos apuntan a {otra}, pero {mejor} vende mucho más"
        return mejor, auto, d

    def evidencia_suficiente(self, items: list[dict]) -> bool:
        """True si al menos un producto de la factura es conocido (por código o por descripción)."""
        for it in items:
            c = _clave_codigo(it.get("codigo"))
            if c and c in self.por_codigo:
                return True
            if any(w in self.por_palabra and sum(self.por_palabra[w].values()) >= 2
                   for w in _palabras(it.get("descripcion"))):
                return True
        return False

    def renombrar(self, cambios: dict[str, str]):
        """Cambia nombres de tiendas ({viejo: nuevo}) sin perder lo aprendido."""
        f = lambda t: cambios.get(t, t)  # noqa: E731
        self.tiendas = [f(t) for t in self.tiendas]
        self.facturas = {f(t): n for t, n in self.facturas.items()}
        for tabla in (self.por_codigo, self.por_palabra):
            for clave, d in tabla.items():
                tabla[clave] = {f(t): n for t, n in d.items()}
        self.aprendidas = {c: f(t) for c, t in self.aprendidas.items()}

    def resumen(self) -> dict:
        exclusivos = {t: 0 for t in self.tiendas}
        compartidos = 0
        for d in self.por_codigo.values():
            con = [t for t, n in d.items() if n]
            if len(con) == 1:
                exclusivos[con[0]] = exclusivos.get(con[0], 0) + 1
            else:
                compartidos += 1
        return {"facturas": dict(self.facturas), "productos": len(self.por_codigo),
                "exclusivos": exclusivos, "compartidos": compartidos}


_NO_PRODUCTO = ("CLIENTE", "CLI", "VENDEDOR", "VEND", "PROVEEDOR", "PROV", "FACTURA", "FACT", "CAJERO", "CAJA",
                "USUARIO", "SUCURSAL", "SUC", "DEPOSITO", "DEP", "MONEDA", "CUENTA", "COMPROBANTE", "TIMBRADO", "RUC",
                "DOCUMENTO", "DOC", "POSTAL", "PAIS", "CIUDAD", "IVA", "IMPUESTO", "MOV", "MOVIMIENTO", "LISTA",
                "OPERACION", "TRANSACCION", "PEDIDO", "REMISION", "LINEA", "RENGLON", "NRO", "NUMERO", "FILA")
# código o descripción DE OTRA COSA (Cod. Familia, Descripción Marca…): sirven menos que el del producto
_CALIFICA = ("FAMILIA", "FAM", "MARCA", "RUBRO", "GRUPO", "CATEGORIA", "CAT", "SECCION", "SUBFAMILIA", "TALLE",
             "TALLA", "COLOR", "UNIDAD", "MEDIDA", "UM", "TIPO", "CLASE", "TEMPORADA", "ORIGEN", "ESTADO")
_DESCUENTO = ("DESC", "DESCTO", "DCTO", "DTO", "DESCUENTO", "DESCUENTOS", "BONIF", "BONIFICACION", "REBAJA")


def _palabras_cab(c: str) -> list[str]:
    return re.findall(r"[A-Z0-9]+", _norm(c))


def columnas_de_codigo(cab: list[str]) -> list[int]:
    """Todas las columnas que pueden ser el código de producto, la más probable primero."""
    return _columnas_producto(cab)[0]


def columnas_de_producto(cab: list[str]) -> tuple[int | None, int | None]:
    """(columna del código de producto, columna de la descripción) más probables; None si no hay."""
    cod, desc = _columnas_producto(cab)
    return (cod[0] if cod else None), (desc[0] if desc else None)


def _columnas_producto(cab: list[str]) -> tuple[list[int], list[int]]:
    """(columna del código de producto, columna de la descripción) de una tabla de ventas.

    Compara sin acentos y por palabras, y descarta columnas que son de otra
    cosa (Cod. Cliente, Descuento, Nro. Factura…).
    """
    def p_codigo(c):
        w = _palabras_cab(c)
        if not w or any(x in _NO_PRODUCTO for x in w):
            return 0
        es_cod = any(x.startswith("COD") or x in ("SKU", "REF", "REFERENCIA") for x in w) or \
            ("ID" in w and any(x.startswith(("PROD", "ARTIC", "ITEM")) for x in w))
        if not es_cod:
            return 0
        puntos = 3
        if any(x.startswith(("PROD", "ARTIC", "ART", "ITEM", "MERC", "INTERNO")) for x in w):
            puntos += 2
        if any(x in _CALIFICA for x in w):
            puntos -= 2  # Cod. Familia, Cod. Marca…
        if any("BARR" in x or x in ("EAN", "GTIN") for x in w):
            puntos -= 1  # código de barras: sirve, pero mejor el código interno
        return max(puntos, 0)

    def p_desc(c):
        w = _palabras_cab(c)
        if not w or "%" in str(c) or any(x in _NO_PRODUCTO for x in w) or any(x in _DESCUENTO for x in w):
            return 0
        if any(x.startswith("COD") or x in ("SKU", "REF", "ID") for x in w):
            return 0
        if any(x.startswith("DESCRIP") for x in w):
            puntos = 4
        elif any(x.startswith(("PRODUCTO", "ARTICULO", "ITEM", "MERCADERIA")) or x in ("NOMBRE", "DETALLE", "CONCEPTO")
                 for x in w):
            puntos = 3
        else:
            return 0
        if any(x in _CALIFICA for x in w):
            puntos -= 2  # Descripción Familia, Descrip. Unidad Medida…
        return max(puntos, 0)

    def orden(f):
        puntos = [(-f(c), i) for i, c in enumerate(cab) if c]
        return [i for p, i in sorted(puntos) if p < 0]

    return orden(p_codigo), orden(p_desc)


def leer_entrenamiento(ruta: str, info: dict | None = None) -> list[list[dict]]:
    """Facturas (listas de ítems) de un archivo de entrenamiento.

    Acepta el Excel del proceso automático (hoja «Detalle»: una factura por
    CDC) o cualquier tabla de ventas con una columna de código (cada fila se
    toma como una venta, p. ej. un reporte de ventas por tienda de Sisplan).
    """
    p = Path(ruta)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(p, read_only=True)
        tiene_detalle = "Detalle" in wb.sheetnames
        cab_detalle = [str(c or "").strip() for c in next(wb["Detalle"].iter_rows(values_only=True), [])] \
            if tiene_detalle else []
        wb.close()
        if "CDC" in cab_detalle and "Tienda" in cab_detalle:
            raise ValueError(f"{p.name} es un Excel del comprobador de tienda (ya separado). Para aprender usa el "
                             "Excel del proceso automático de cada tienda, o un reporte de ventas de esa tienda.")
        if tiene_detalle:
            try:
                facturas = leer_reporte(ruta)
            except ValueError:
                facturas = None  # una hoja «Detalle» que no es del proceso: se lee como tabla
            if facturas is not None and not any(f.items for f in facturas):
                facturas = None  # p. ej. el Excel del propio comprobador: se lee como tabla
            if facturas is not None:
                if info is not None:
                    info.update(tipo="reporte", codigo="Código Producto", descripcion="Descripción")
                return [f.items for f in facturas if f.items and f.es_factura]
    cab, filas = _leer_tabla(ruta, elegir="ventas")
    ic, idesc = columnas_de_producto(cab)
    if ic is None and idesc is None:
        raise ValueError(f"{p.name}: no encontré una columna de código ni de descripción de producto "
                         f"(columnas: {', '.join(c for c in cab if c)}).")
    if info is not None:
        info.update(tipo="tabla", codigo=cab[ic] if ic is not None else "",
                    descripcion=cab[idesc] if idesc is not None else "")
    ventas = []
    for f in filas:
        cod = f[ic] if ic is not None and ic < len(f) else ""
        desc = f[idesc] if idesc is not None and idesc < len(f) else ""
        hay_cod = cod is not None and str(cod).strip() != ""
        if not hay_cod and re.match(r"\s*(SUB)?TOTAL\b", _norm(desc)):
            continue  # filas de totales («TOTAL GENERAL», «Subtotal familia…») sin código
        if hay_cod or str(desc or "").strip():
            ventas.append([{"codigo": cod, "descripcion": desc}])
    return ventas


def entrenar(archivos: dict[str, list[str]], tiendas: list[str]) -> Modelo:
    """Entrena con {tienda: [archivos]} de facturas de las que se sabe la tienda."""
    modelo = Modelo(tiendas=list(tiendas))
    for t, rutas in archivos.items():
        for ruta in rutas:
            for items in leer_entrenamiento(ruta):
                modelo.agregar(items, t)
    faltan = [t for t in tiendas if not modelo.facturas.get(t)]
    if faltan:
        raise ValueError("Faltan facturas de entrenamiento de: " + ", ".join(faltan))
    return modelo


def autoevaluar(archivos: dict[str, list[str]], tiendas: list[str], umbral: float) -> dict:
    """Entrena con 4 de cada 5 facturas y prueba con la quinta (cuánto acierta)."""
    modelo = Modelo(tiendas=list(tiendas))
    prueba = []
    for t, rutas in archivos.items():
        # una de cada 5 facturas DE CADA TIENDA queda para la prueba (así la tienda chica también se prueba)
        for i, items in enumerate(items for r in rutas for items in leer_entrenamiento(r)):
            (prueba.append((items, t)) if i % 5 == 4 else modelo.agregar(items, t))
    if not prueba or len(modelo.facturas) < 2:
        return {"probadas": 0}
    vacio = {"probadas": 0, "aciertos": 0, "seguras": 0, "aciertos_seguros": 0, "asignadas": 0, "asignadas_mal": 0}
    por_tienda = {t: dict(vacio) for t in tiendas}
    for items, t in prueba:
        mejor, segura, _ = modelo.decidir(items, umbral)
        ok = mejor == t
        d = por_tienda.setdefault(t, dict(vacio))
        d["probadas"] += 1
        d["aciertos"] += ok
        d["seguras"] += segura
        d["aciertos_seguros"] += ok and segura
        if segura:
            # lo que el robot asignó solo a la tienda «mejor»: ¿cuántas eran de otra tienda?
            a = por_tienda.setdefault(mejor, dict(vacio))
            a["asignadas"] += 1
            a["asignadas_mal"] += not ok
    total = {k: sum(d[k] for d in por_tienda.values()) for k in vacio}
    return {**total, "por_tienda": por_tienda}


# Cuando las dos tiendas facturan con el mismo 001-001 pero cada una lleva su propia numeración
# (p. ej. 0001028… y 0003104… el mismo día), las facturas vecinas dicen de qué tienda es una.
_VECINAS = 10         # cuántas facturas ya identificadas se miran
_VECINAS_MIN = 5
_VECINAS_ACUERDO = 0.9
_VECINAS_SALTO = 60   # diferencia máxima de número
_VECINAS_DIAS = 3


def tienda_por_numeracion(base: list[Resultado]) -> dict[str, tuple[str, int, int]]:
    """{cdc: (tienda, cuántas vecinas son de esa tienda, vecinas miradas)}, solo donde el acuerdo es claro.

    Se apoya en las facturas que la base de productos asignó sin dudas. Si las dos
    tiendas comparten numeración, las vecinas salen mezcladas y no dice nada.
    """
    from bisect import bisect_left
    from datetime import date

    def dato(f: FacturaT):
        m = re.fullmatch(r"(\d+-\d+)-(\d+)", f.numero.strip())
        try:
            dia = date.fromisoformat(str(f.fecha)[:10]).toordinal()
        except ValueError:
            return None
        # cada tipo de documento lleva su propia numeración
        return ((m.group(1), f.campos.get("Tipo Documento", "")), int(m.group(2)), dia) if m else None

    anclas: dict[tuple, list] = {}
    datos = {}
    for r in base:
        d = dato(r.factura)
        if d is None:
            continue
        datos[r.factura.cdc] = d
        if r.base == "propia":
            anclas.setdefault(d[0], []).append((d[1], d[2], r.factura.cdc, r.tienda))
    for v in anclas.values():
        v.sort()
    out = {}
    for cdc, (serie, n, dia) in datos.items():
        lista = anclas.get(serie, [])
        i = bisect_left(lista, (n - _VECINAS_SALTO,))
        cerca = []
        while i < len(lista) and lista[i][0] <= n + _VECINAS_SALTO:
            num, d2, otro, t = lista[i]
            if otro != cdc and abs(d2 - dia) <= _VECINAS_DIAS:
                cerca.append((abs(num - n), t))
            i += 1
        cerca = [t for _, t in sorted(cerca)[:_VECINAS]]
        if len(cerca) >= _VECINAS_MIN:
            t = max(set(cerca), key=cerca.count)
            if cerca.count(t) >= _VECINAS_ACUERDO * len(cerca):
                out[cdc] = (t, cerca.count(t), len(cerca))
    return out


def clasificar_con_modelo(facturas: list[FacturaT], cfg: ConfigTiendas, modelo: Modelo | None,
                          productos: dict[str, set[str]] | None = None) -> list[Resultado]:
    """Reglas → base de productos → modelo aprendido. Marca para revisar si la seguridad es baja."""
    base = clasificar(facturas, cfg, productos)
    umbral = cfg.umbral / 100
    numeracion = tienda_por_numeracion(base)
    out = []
    for r in base:
        if not r.factura.es_factura:
            # notas de crédito y otros documentos: no son salidas de stock, no se preguntan
            r.tienda, r.revisar = NO_FACTURA, False
            r.motivo = f"{r.factura.campos.get('Tipo Documento') or 'Otro documento'}: no descuenta stock"
            out.append(r)
            continue
        num = numeracion.get(r.factura.cdc) if not r.motivo.startswith("Regla") else None
        if num:
            t, k, total = num
            vecinas = f"Numeración: {k} de {total} facturas vecinas son de {t}"
            if r.tienda == SIN_DETERMINAR:
                r.tienda, r.seguridad, r.motivo = t, k / total, f"{vecinas}. {r.motivo}"
                out.append(r)
                continue
            if r.tienda != t:
                # los productos dicen una tienda y la numeración otra: lo decide la persona
                r.motivo = f"Dudosa: {r.motivo}, pero {vecinas[0].lower()}{vecinas[1:]}"
                r.tienda, r.sugerida, r.seguridad, r.revisar = SIN_DETERMINAR, t, k / total, True
                out.append(r)
                continue
        if r.tienda != SIN_DETERMINAR:
            r.seguridad = None if r.motivo.startswith("Regla") else 1.0
            out.append(r)
            continue
        if modelo is None or not r.factura.items:
            r.revisar = True
            if not r.factura.items:
                r.motivo = "La factura no tiene productos"
            elif modelo is None and not productos:
                r.motivo = "Sin modelo entrenado"
            out.append(r)
            continue
        mejor, auto, d = modelo.decidir(r.factura.items, umbral)
        probs, motivo = d["probs"], d["motivo"]
        if r.motivo and r.motivo != "Ninguna regla cumplió":
            motivo = f"{r.motivo}; {motivo}"
        if r.base == "mezcla":
            auto = False  # las bases dicen que hay productos de las dos: lo decide la persona
        elif r.base == "sugiere" and mejor != r.sugerida:
            # la base apunta a una tienda y lo aprendido a otra: se pregunta, sugiriendo la de la base
            auto, mejor = False, r.sugerida
        r.probabilidades, r.sugerida, r.seguridad = probs, mejor, probs.get(mejor)
        if auto:
            r.tienda, r.motivo = mejor, f"Aprendido ({probs[mejor]:.0%}): {motivo}"
        else:
            r.tienda, r.revisar = SIN_DETERMINAR, True
            r.motivo = f"Dudosa ({probs.get(mejor, 0):.0%} {mejor}): {motivo}"
        out.append(r)
    return out


def aplicar_decisiones(resultados: list[Resultado], decisiones: dict[str, str],
                       modelo: Modelo | None = None) -> int:
    """Aplica lo que la persona decidió a mano ({cdc: tienda}); opcionalmente lo aprende.

    Cada CDC se aprende una sola vez aunque el mismo período se procese de nuevo.
    """
    n = 0
    for r in resultados:
        t = decisiones.get(r.factura.cdc)
        if t and t != SIN_DETERMINAR and r.factura.es_factura:
            sug = f" (el robot sugería {r.sugerida} {r.seguridad:.0%})" if r.sugerida and r.seguridad else ""
            r.tienda, r.motivo, r.revisar = t, f"Decidido a mano{sug}", False
            n += 1
            if modelo is not None and r.factura.items:
                antes = modelo.aprendidas.get(r.factura.cdc)
                if antes == t or antes == "":
                    continue  # ya aprendida (con esta tienda, o de un modelo anterior sin el dato)
                if antes:
                    modelo.quitar(r.factura.items, antes)  # la corregiste: se olvida lo anterior
                modelo.agregar(r.factura.items, t)
                modelo.aprendidas[r.factura.cdc] = t
    return n
