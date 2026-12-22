"""Pruebas del comprobador de tienda (sin red). Ejecutar: python tests/test_tienda.py"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import facturas_core as core  # noqa: E402
import tienda as T  # noqa: E402


def de(cdc, est, pun, num, hora, info, items, tipo="1"):
    its = "".join(
        f"<gCamItem><dCodInt>{c}</dCodInt><dDesProSer>{d}</dDesProSer><dCantProSer>{q}</dCantProSer>"
        f"<gValorItem><dPUniProSer>100</dPUniProSer></gValorItem></gCamItem>" for c, d, q in items)
    return (f'<rDE xmlns="http://ekuatia.set.gov.py/sifen/xsd"><DE Id="{cdc}">'
            f"<gOpeDE><dInfoEmi>{info}</dInfoEmi></gOpeDE>"
            f"<gTimb><iTiDE>{tipo}</iTiDE><dEst>{est}</dEst><dPunExp>{pun}</dPunExp><dNumDoc>{num}</dNumDoc></gTimb>"
            f"<gDatGralOpe><dFeEmiDE>2026-11-15T{hora}:00</dFeEmiDE>"
            f"<gEmis><dDirEmi>CASA MATRIZ</dDirEmi></gEmis>"
            f"<gDatRec><dNomRec>CLIENTE</dNomRec></gDatRec></gDatGralOpe>"
            f"<gDtipDE>{its}</gDtipDE><gTotSub><dTotGralOpe>1000</dTotGralOpe></gTotSub></DE></rDE>")


def cdc(i):
    return f"0180103003{i % 10}001001{i:07d}2202611151{i:08d}"[:44].ljust(44, "0")


def armar_reporte(d: Path):
    """8 facturas: todas con el mismo establecimiento (como en la empresa),
    distinguibles por dInfoEmi y por productos; una nota de crédito."""
    datos = [
        (1, "08:10", "Caja 1 SUCURSAL CENTRO vendedor ANA", [("1001", "Arroz", 2), ("1002", "Aceite", 1)]),
        (2, "09:30", "Caja 1 SUCURSAL CENTRO vendedor LUIS", [("1001", "Arroz", 5)]),
        (3, "15:00", "Caja 2 SUCURSAL SAN LORENZO vendedor EVA", [("2001", "Fideo", 3)]),
        (4, "16:45", "Caja 2 SUCURSAL SAN LORENZO vendedor ANA", [("2001", "Fideo", 1), ("1001", "Arroz", 1)]),
        (5, "10:00", "Caja 1 SUCURSAL CENTRO vendedor EVA", [("0001002", "Aceite", 4)]),
        (6, "17:00", "Caja 2 SUCURSAL SAN LORENZO vendedor LUIS", [("2002", "Sal", 2)]),
        (7, "11:00", "", [("2002", "Sal", 1)]),            # sin texto: decide por productos
        (8, "12:00", "", [("9999", "Raro", 1)]),           # nada la decide
    ]
    xmls = d / "xml"
    xmls.mkdir()
    cdcs = []
    for i, hora, info, items in datos:
        c = cdc(i)
        cdcs.append(c)
        (xmls / f"{c}.xml").write_text(de(c, "001", "001", f"{i:07d}", hora, info, items), "utf-8")
    nc = cdc(9)[:1] + "5" + cdc(9)[2:]
    cdcs.append(nc)
    (xmls / f"{nc}.xml").write_text(de(nc, "001", "001", "0000009", "13:00",
                                        "Caja 1 SUCURSAL CENTRO", [("1001", "Arroz", 1)], tipo="5"), "utf-8")
    reporte = d / "reporte.xlsx"
    core.procesar(cdcs, core.obtener_desde_carpeta(core.indexar_carpeta_xml(str(xmls))), str(reporte))
    return reporte, cdcs


def test_todo():
    d = Path(tempfile.mkdtemp())
    reporte, cdcs = armar_reporte(d)

    facturas = T.leer_reporte(str(reporte))
    assert len(facturas) == 9
    f1 = next(f for f in facturas if f.cdc == cdcs[0])
    assert f1.campos["Establecimiento"] == "001" and f1.campos["dInfoEmi"].startswith("Caja 1")
    assert f1.campos["Hora"] == "08:10" and f1.es_factura and len(f1.items) == 2
    nc = next(f for f in facturas if f.cdc == cdcs[-1])
    assert not nc.es_factura, nc.campos.get("Tipo Documento")
    assert "dInfoEmi" in T.campos_disponibles(facturas)

    # --- aprender de 2 ejemplos por tienda (por CDC y por número corto)
    ejemplos = {cdcs[0]: "Tienda 1", "1-1-5": "Tienda 1", cdcs[2]: "Tienda 2", "001-001-0000006": "Tienda 2"}
    sug = T.aprender(facturas, ejemplos)
    assert sug, "debió sugerir reglas"
    mejor = sug[0]
    assert mejor.reglas[0].campo == "dInfoEmi" and mejor.reglas[0].operador == "contiene", mejor
    assert {r.valor for r in mejor.reglas} >= {"CENTRO"} or any("LORENZO" in r.valor for r in mejor.reglas)
    assert all(r.campo != "Establecimiento" for s in sug for r in s.reglas)  # no distingue: es igual en todas
    try:
        T.aprender(facturas, {cdcs[0]: "Tienda 1"})
        raise AssertionError("con una sola tienda debe fallar")
    except ValueError:
        pass
    try:
        T.aprender(facturas, {"123": "Tienda 1", cdcs[2]: "Tienda 2"})
        raise AssertionError("ejemplo inexistente debe fallar")
    except ValueError as e:
        assert "123" in str(e)

    # --- clasificar con las reglas sugeridas + base de productos
    prod = d / "productos.csv"
    prod.write_text("Listado de productos\nCODIGO;DESCRIPCION;SUCURSAL\n1001;Arroz;CENTRO\n1001;Arroz;SAN LORENZO\n"
                    "1002;Aceite;CENTRO\n2001;Fideo;SAN LORENZO\n2002;Sal;SAN LORENZO\n", "utf-8")
    assert T.columnas_productos(str(prod)) == ["CODIGO", "DESCRIPCION", "SUCURSAL"]
    assert set(T.valores_columna(str(prod), "SUCURSAL")) == {"CENTRO", "SAN LORENZO"}
    cfg = T.ConfigTiendas(tiendas=["Tienda 1", "Tienda 2"], reglas=mejor.reglas, usar_productos=True, productos_ruta=str(prod),
                          productos_col_codigo="CODIGO", productos_col_tienda="SUCURSAL",
                          productos_mapa={"CENTRO": "Tienda 1", "San Lorenzo": "Tienda 2"})
    productos = T.cargar_productos(cfg)
    assert productos["1001"] == {"Tienda 1", "Tienda 2"} and productos["1002"] == {"Tienda 1"}
    res = {r.factura.cdc: r for r in T.clasificar(facturas, cfg, productos)}
    esperado = ["Tienda 1", "Tienda 1", "Tienda 2", "Tienda 2", "Tienda 1", "Tienda 2", "Tienda 2", T.SIN_DETERMINAR]
    for c, t in zip(cdcs, esperado):
        assert res[c].tienda == t, (c, res[c].tienda, res[c].motivo)
    assert res[cdcs[6]].motivo.startswith("Base de productos")
    assert res[cdcs[4]].tienda == "Tienda 1"  # código 0001002 == 1002

    # --- reglas sueltas
    f = facturas[0]
    assert T.cumple(T.Regla("Establecimiento", "es igual a", "1", "X"), f)          # 001 == 1
    assert T.cumple(T.Regla("Hora", "entre horas", "08:00-09:00", "X"), f)
    assert not T.cumple(T.Regla("Hora", "entre horas", "22:00-02:00", "X"), f)
    assert T.cumple(T.Regla("dInfoEmi", "expresión regular", r"caja\s*1", "X"), f)
    assert T.cumple(T.Regla("dInfoEmi", "contiene", "sucursal centro", "X"), f)     # sin importar mayúsculas
    assert not T.cumple(T.Regla("dInfoEmi", "expresión regular", "(", "X"), f)
    assert T.validar_regla(T.Regla("Hora", "entre horas", "8 a 9", "X"))
    assert T.validar_regla(T.Regla("dEst", "es igual a", "001", "Tienda 1")) is None

    # --- Excel de salida
    salida = d / "salida.xlsx"
    T.escribir_salida(list(res.values()), str(salida), cfg.tiendas)
    from openpyxl import load_workbook
    wb = load_workbook(salida)
    assert wb.sheetnames == ["Resumen", "Salida Tienda 1", "Salida Tienda 2", "Facturas", "Detalle", "Revisar a mano"]
    s1 = {r[0]: r for r in wb["Salida Tienda 1"].iter_rows(min_row=2, values_only=True)}
    # arroz 2+5 (la nota de crédito NO cuenta); aceite 1 y 4 aparte (0001002 y 1002: códigos escritos distinto no se suman)
    assert s1["1001"][3] == 7 and s1["1002"][3] == 1 and s1["0001002"][3] == 4, s1
    assert s1["1002"][4] == 1 and s1["1001"][5] == "001-001-0000001, 001-001-0000002"
    resu = {r[0]: r for r in wb["Resumen"].iter_rows(min_row=2, values_only=True)}
    assert resu["Tienda 1"][1] == 3 and resu["Tienda 1"][4] == 1 and resu[T.SIN_DETERMINAR][1] == 1

    # --- configuración guardada y recuperada
    ruta = d / "cfg" / "tiendas.json"
    T.guardar_config(cfg, ruta)
    assert T.cargar_config(ruta) == cfg
    assert T.cargar_config(d / "no_existe.json") == T.ConfigTiendas()

    # --- reporte viejo (sin hoja Campos ni columnas nuevas) sigue funcionando
    viejo = d / "viejo.xlsx"
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle"
    ws.append([c for c, _ in core.COLUMNAS[:13]])
    ws.append([cdcs[0], "002-003-0000001", "2026-11-15T08:10:00", "", "X", "1001", "Arroz", 1, "", 1, 1, 1, "OK"])
    wb.save(viejo)
    fv = T.leer_reporte(str(viejo))[0]
    assert fv.campos["Establecimiento"] == "002" and fv.campos["Punto Exp."] == "003" and fv.campos["Hora"] == "08:10"


if __name__ == "__main__":
    test_todo()
    print("OK")
