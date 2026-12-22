"""Códigos de barras por talle desde el stock de Sisplan. Ejecutar: python tests/test_barras.py"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import facturas_core as core  # noqa: E402
import tienda as T  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

NY, PERF = "NY Store", "New York Performance"
CAB = '"ID";"CODIGO";"DESC_PRODUTO";"COR";"DESCCOR";"TAM";"QTDE";"BARRA";"BARRA28";"BARRACLI";"CODIGO2"\n'


def test_todo():
    d = Path(tempfile.mkdtemp())
    (d / "ny.csv").write_text(CAB +
        "1;RUN1;CALZADO RUN M;1;NEGRO;8;1;;000101;7800;12\n"
        "2;RUN1;CALZADO RUN M;1;NEGRO;8/5;1;;000102;7801;12\n"
        "3;RUN1;CALZADO RUN M;2;ROJO;8/5;1;;000103;;12\n"
        "4;REM1;REMERA M;1;NEGRO;M;1;;REM1-LARGO;7802;\n"      # BARRA28 cortado: repetido en dos talles
        "5;REM1;REMERA M;1;NEGRO;G;1;;REM1-LARGO;;\n"
        "6;GOR1;GORRA;1;NEGRO;UNICO;1;;000106;0780006;\n"
        "7;SOLO;JEAN;1;AZUL;42;1;;000107;0780007;\n", encoding="utf-8-sig")
    (d / "perf.csv").write_text(CAB + "9;BOT1;BOTIN;1;AZUL;9;1;;000201;;\n10;GOR1;GORRA;1;NEGRO;UNICO;2;;000106;;\n",
                                encoding="utf-8-sig")
    cfg = T.ConfigTiendas(usar_productos=True, productos_por_tienda={NY: [str(d / "ny.csv")], PERF: [str(d / "perf.csv")]})
    prod, cats = T.cargar_productos(cfg), T.cargar_catalogos(cfg)
    assert prod["RUN1"] == {NY} and prod["GOR1"] == {NY, PERF}
    assert prod["102"] == {NY} and prod["7801"] == {NY} and prod["201"] == {PERF}  # también por código de barras

    def barra(codigo, desc="", gtin=""):
        v, _, _ = cats[NY].buscar({"codigo": codigo, "descripcion": desc, "gtin": gtin})
        return v and (cats[NY].barra(v) or "sin código")
    assert barra("RUN1", "CALZADO RUN M 8") == "7800"
    assert barra("RUN1", "CALZADO RUN M NEGRO 8.5") == barra("RUN1", "Zapa TALLE: 8 1/2 negro") == "7801"
    assert barra("RUN1", "CALZADO RUN M 8/5") is None            # dos colores: no se sabe
    assert barra("RUN1", "CALZADO RUN M 9") is None              # talle que ya no está en stock
    assert barra("RUN1", "CALZADO RUN M 8 1/4") is None          # no es el 8
    assert barra("RUN1", "OTRA COSA 8") is None                  # número suelto que puede no ser el talle
    assert barra("REM1", "REMERA M") is None                     # la M es de «masculino»
    assert barra("REM1", "REMERA M M") == "7802"                 # BARRA28 repetido no molesta: se carga BARRACLI
    assert barra("REM1", "REMERA M G") == "sin código"
    assert barra("GOR1", "GORRA") == "0780006"
    assert barra("SOLO", "JEAN") is None                         # un solo talle en stock no alcanza
    assert barra("000102") == barra("X", gtin="7801") == "7801"
    assert barra("NOESTA") is None

    items = [("RUN1", "CALZADO RUN M 8", 2), ("RUN1", "CALZADO RUN M", 1), ("SOLO", "JEAN 42", 1), ("REM1", "REMERA M G", 4)]
    f = T.FacturaT(cdc="1" * 44, numero="001-001-0000001", campos={"Tipo Documento": "Factura"},
                   items=[{"codigo": c, "descripcion": x, "cantidad": q, "unidad": "UNI"} for c, x, q in items])
    info = {}
    rutas = T.escribir_por_tienda([T.Resultado(f, NY, "")], str(d / "s.xlsx"), cfg.tiendas, cats, info)
    wb = load_workbook(rutas[NY])
    assert wb.sheetnames == ["Salida", "Código de barras", "Falta talle", "Opciones de talle", "Detalle", "Facturas"]
    con = [r[:2] for r in wb["Código de barras"].iter_rows(min_row=2, values_only=True)]
    assert sorted(con) == [("0780007", 1), ("7800", 2)]         # texto: conserva los ceros
    assert sum(r[2] for r in wb["Falta talle"].iter_rows(min_row=2, values_only=True)) == 5
    assert info == {NY: (3, 5), PERF: (0, 0)}

    # una base sin talles no cambia nada; el reporte conserva el código de barras de la factura
    (d / "simple.csv").write_text("Codigo;Descripcion\n1;A\n", encoding="utf-8")
    assert T.leer_catalogo(str(d / "simple.csv")) == []
    fac = core.Factura(cdc="1" * 44)
    fac.items = [{"codigo": "X", "descripcion": "Y", "cantidad": 1, "unidad": "UNI", "precio_unitario": 1,
                  "total_item": 1, "gtin": "0780", "info": "T 8", "otros": "dNumLote=1"}]
    core.escribir_excel(core.filas_de_factura(fac), str(d / "r.xlsx"))
    it = T.leer_reporte(str(d / "r.xlsx"))[0].items[0]
    assert it["gtin"] == "0780" and it["info"] == "T 8"


if __name__ == "__main__":
    test_todo()
    print("OK")
