"""Bases de productos por tienda y un Excel por tienda. Ejecutar: python tests/test_bases.py"""
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import tienda as T  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

NY, PERF = "NY Store", "New York Performance"


def factura(n, *items, tipo="Factura electrónica"):
    return T.FacturaT(cdc=str(n).rjust(44, "0"), numero=f"001-001-{n:07d}", campos={"Tipo Documento": tipo},
                      items=[{"codigo": c, "descripcion": f"P{c}", "cantidad": q, "unidad": "UNI",
                              "precio": 100, "total": 100 * q} for c, q in items])


def test_todo():
    d = Path(tempfile.mkdtemp())
    # base NY: Excel con títulos arriba, ceros a la izquierda y código de barras; base Performance: CSV
    wb = Workbook()
    ws = wb.active
    for f in (["LISTADO DE PRODUCTOS"], [], ["Código", "Cod. Barras", "Descripción", "Stock"],
              ["0001", 7840001, "Remera", 5], [2, 7840002, "Jean", 3], ["0009", 7840009, "Media", 1]):
        ws.append(f)
    wb.save(d / "ny.xlsx")
    (d / "perf.csv").write_text("CODIGO;DESCRIPCION\n50;Zapatilla\n51;Short\n9;Media\n", encoding="utf-8")
    info = {}
    T.leer_base_tienda(str(d / "ny.xlsx"), info)
    assert info == {"columna": "Código", "productos": 3}, info
    cfg = T.ConfigTiendas(usar_productos=True, productos_por_tienda={NY: [str(d / "ny.xlsx")], PERF: [str(d / "perf.csv")]})
    prod = T.cargar_productos(cfg)
    assert prod["1"] == {NY} and prod["50"] == {PERF} and prod["9"] == {NY, PERF} and "7840002" not in prod
    # si las facturas traen el código de barras, se usa esa columna
    assert T.leer_base_tienda(str(d / "ny.xlsx"), vendidos={"7840001", "7840002", "1"}) == {"7840001", "7840002", "7840009"}

    fs = [factura(1, ("1", 2), ("0002", 1)),        # solo NY
          factura(2, ("50", 1), ("9", 3)),          # Performance + compartido
          factura(3, ("9", 1)),                     # solo compartido
          factura(4, ("1", 1), ("50", 1)),          # mezclada
          factura(5, ("51", 4), ("777", 1)),        # uno en ninguna base
          factura(6, ("1", 100), tipo="Nota de crédito electrónica"),
          factura(7, ("0002", 1), ("1", 1))]
    res = T.clasificar_con_modelo(fs, cfg, None, prod)
    assert [r.tienda for r in res] == [NY, PERF, T.SIN_DETERMINAR, T.SIN_DETERMINAR, T.SIN_DETERMINAR, T.NO_FACTURA, NY]
    assert [r.revisar for r in res] == [False, False, True, True, True, False, False]
    assert res[4].sugerida == PERF and "ninguna base" in res[4].motivo
    assert T.cobertura(fs, prod, cfg.tiendas) == {"total": 6, "encontrados": 5, "compartidos": 1,
                                       "por_tienda": {NY: 3, PERF: 3}}

    # con un modelo que está seguro de NY: la mezcla y el desacuerdo con la base se preguntan igual
    m = T.Modelo([NY, PERF])
    for _ in range(40):
        m.agregar([{"codigo": c, "descripcion": f"P{c}"} for c in ("1", "50", "51", "777", "9")], NY)
        m.agregar([{"codigo": "60", "descripcion": "P60"}], PERF)
    con = T.clasificar_con_modelo(fs, cfg, m, prod)
    assert con[2].tienda == NY                       # compartido: decide lo aprendido
    assert con[3].revisar and con[4].revisar and con[4].sugerida == PERF
    assert con[1].tienda == PERF                     # la base manda sobre lo aprendido

    # un Excel por tienda: solo lo suyo, sumado por producto; lo no decidido no está en ninguno
    rutas = T.escribir_por_tienda(res, str(d / "salida.xlsx"), cfg.tiendas)
    assert [Path(rutas[t]).name for t in cfg.tiendas] == ["salida - NY Store.xlsx", "salida - New York Performance.xlsx"]
    def hoja(t, h):
        return list(load_workbook(rutas[t])[h].iter_rows(min_row=2, values_only=True))
    assert load_workbook(rutas[NY]).sheetnames == ["Salida", "Detalle", "Facturas"]
    assert {f[0]: f[2] for f in hoja(NY, "Salida")} == {"1": 3, "0002": 2}
    assert {f[0]: f[2] for f in hoja(PERF, "Salida")} == {"50": 1, "9": 3}
    assert len(hoja(NY, "Detalle")) == 4 and [f[0] for f in hoja(PERF, "Facturas")] == [fs[1].numero]
    # una tienda sin facturas igual genera su archivo (vacío), para no dejar uno viejo
    solo = T.escribir_por_tienda(res[:1], str(d / "salida.xlsx"), cfg.tiendas)
    assert load_workbook(solo[PERF])["Salida"].max_row == 1
    assert Path(T.nombre_por_tienda("a/s.xlsx", 'N/Y: "1"')).name == "s - N_Y_ _1_.xlsx"

    # todas las hojas, formatos de código de los exportadores y comillas sueltas
    wb = Workbook()
    wb.active.append(["Codigo", "Descripcion"])
    wb.active.append([1, "Remera"])
    otra = wb.create_sheet("Medias")
    otra.append(["Codigo", "Descripcion"])
    otra.append([9, "Media"])
    wb.save(d / "hojas.xlsx")
    assert T.leer_base_tienda(str(d / "hojas.xlsx")) == {"1", "9"}
    (d / "raro.csv").write_text('Codigo;Descripcion\n="0009";Media\n\'0008;Gorra\n7.0;"POLO\n6;Bota\n', encoding="utf-8")
    assert T.leer_base_tienda(str(d / "raro.csv")) == {"9", "8", "7", "6"}
    (d / "u16.txt").write_text("CODIGO\tDESCRIPCION\tLINEA\n9\tCALZA DEPORTIVA\tDEPORTIVA\n", encoding="utf-16")
    assert T.leer_base_tienda(str(d / "u16.txt")) == {"9"}
    assert T.columnas_de_producto(["CODBARRA", "CODIGO", "DESCRIPCION"]) == (1, 2)

    # tamaño de hoja mal declarado por el exportador: no se pierden filas
    import zipfile
    with zipfile.ZipFile(d / "hojas.xlsx") as z, zipfile.ZipFile(d / "dim.xlsx", "w") as o:
        for nom in z.namelist():
            o.writestr(nom, re.sub(rb'<dimension ref="[^"]*"', b'<dimension ref="A1:B1"', z.read(nom)))
    assert T.leer_base_tienda(str(d / "dim.xlsx")) == {"1", "9"}

    # no se suman códigos ni unidades distintas
    f = factura(20, ("1", 2), ("001", 5), ("77", 2), ("77", 1))
    f.items[3]["unidad"] = "CAJA"
    r2 = T.escribir_por_tienda([T.Resultado(f, NY, "")], str(d / "u.xlsx"), [NY])
    assert load_workbook(r2[NY])["Salida"].max_row == 5

    # errores claros
    (d / "vacia.csv").write_text("Codigo;Descripcion\n", encoding="utf-8")
    (d / "mala.csv").write_text("Nombre;Stock\nRemera;4\n", encoding="utf-8")
    for por in ({NY: [str(d / "mala.csv")]}, {"Otra": [str(d / "ny.xlsx")]},
                {NY: [str(d / "vacia.csv")], PERF: [str(d / "perf.csv")]}, {PERF: [str(d / "perf.csv")]}):
        try:
            T.cargar_productos(T.ConfigTiendas(usar_productos=True, productos_por_tienda=por))
            raise AssertionError("debía fallar")
        except ValueError:
            pass


def test_numeracion():
    """Dos numeraciones paralelas con el mismo 001-001."""
    cfg = T.ConfigTiendas(usar_productos=True)
    prod = {"A": {NY}, "B": {PERF}, "C": {NY, PERF}}

    def f(n, cod, dia=10, tipo="Factura electrónica"):
        x = factura(n, *[(c, 1) for c in cod], tipo=tipo)
        x.fecha = f"2026-11-{dia:02d}T10:00:00"
        x.cdc = f"{tipo[0]}{n}".rjust(44, "0")
        return x
    fs = [f(3000 + i, "A") for i in range(12)] + [f(1000 + i, "B") for i in range(12)]
    casos = [f(3012, "C"), f(1012, "C"), f(1013, "Z"), f(1014, "AB"), f(1015, "A"), f(2000, "C"), f(3013, "C", 25),
             f(1016, "C", tipo="Nota de crédito electrónica")]
    r = T.clasificar_con_modelo(fs + casos, cfg, None, prod)
    assert all(x.tienda == NY for x in r[:12]) and all(x.tienda == PERF for x in r[12:24])
    r = r[24:]
    assert [x.tienda for x in r[:4]] == [NY, PERF, PERF, PERF] and "Numeración: 10 de 10" in r[0].motivo
    assert r[4].revisar and r[4].sugerida == PERF                  # producto de NY con número de Performance
    assert r[5].revisar and r[6].revisar                           # sin vecinas en número o en fecha
    assert r[7].tienda == T.NO_FACTURA
    # una sola numeración para las dos: las vecinas están mezcladas y no se usa
    mezcla = [f(i, "AB"[i % 2]) for i in range(30)] + [f(30, "C")]
    r = T.clasificar_con_modelo(mezcla, cfg, None, prod)
    assert r[-1].revisar and not any(x.revisar for x in r[:-1])


if __name__ == "__main__":
    test_numeracion()
    test_todo()
    print("OK")
