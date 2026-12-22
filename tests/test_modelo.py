"""Pruebas del aprendizaje por productos (NY Store vs New York Performance).
Ejecutar: python tests/test_modelo.py"""
import random
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import facturas_core as core  # noqa: E402
import tienda as T  # noqa: E402
from test_tienda import cdc, de  # noqa: E402

NY, PERF = "NY Store", "New York Performance"
# catálogo: códigos propios de cada tienda y algunos compartidos
CAT_NY = [(f"1{i:03d}", d) for i, d in enumerate(
    ["REMERA BASICA ALGODON", "JEAN SLIM AZUL", "CAMISA LINO BLANCA", "VESTIDO FLORAL", "CARTERA CUERO",
     "CINTURON CUERO NEGRO", "BLUSA SEDA", "POLLERA PLISADA", "SACO VESTIR", "PANTALON CHINO"])]
CAT_PERF = [(f"2{i:03d}", d) for i, d in enumerate(
    ["ZAPATILLA RUNNING PRO", "SHORT DEPORTIVO DRYFIT", "PELOTA FUTBOL N5", "MEDIAS DEPORTIVAS RUNNING",
     "BOTELLA DEPORTIVA", "CAMISETA DEPORTIVA DRYFIT", "MUÑEQUERA DEPORTIVA", "RAQUETA TENIS",
     "CALZA DEPORTIVA MUJER", "MOCHILA DEPORTIVA"])]
COMPARTIDO = [("9001", "BOLSA REGALO"), ("9002", "GIFT CARD")]


def generar(d: Path, nombre: str, n: int, semilla: int, mezcla=0.0, desde=1):
    """Reporte del proceso automático con n facturas; mezcla = proporción de facturas de PERF."""
    rnd = random.Random(semilla)
    xmls = d / f"xml_{nombre}"
    xmls.mkdir()
    cdcs, verdad = [], {}
    for i in range(desde, desde + n):
        es_perf = rnd.random() < mezcla
        cat = CAT_PERF if es_perf else CAT_NY
        items = [(c, dsc, rnd.randint(1, 3)) for c, dsc in rnd.sample(cat, rnd.randint(1, 3))]
        if rnd.random() < 0.3:
            items.append((*rnd.choice(COMPARTIDO), 1))
        c = cdc(i)
        cdcs.append(c)
        verdad[c] = PERF if es_perf else NY
        (xmls / f"{c}.xml").write_text(de(c, "001", "001", f"{i:07d}", "10:00", "", items), "utf-8")
    ruta = d / f"{nombre}.xlsx"
    core.procesar(cdcs, core.obtener_desde_carpeta(core.indexar_carpeta_xml(str(xmls))), str(ruta))
    return ruta, verdad


def test_modelo():
    d = Path(tempfile.mkdtemp())
    # entrenamiento: este mes, un Excel por tienda
    ny, _ = generar(d, "mes_ny", 40, 1, mezcla=0.0, desde=1)
    perf, _ = generar(d, "mes_perf", 30, 2, mezcla=1.0, desde=100)
    archivos = {NY: [str(ny)], PERF: [str(perf)]}
    modelo = T.entrenar(archivos, [NY, PERF])
    res = modelo.resumen()
    assert res["facturas"] == {NY: 40, PERF: 30}, res
    assert res["exclusivos"][NY] >= 8 and res["exclusivos"][PERF] >= 8, res

    ev = T.autoevaluar(archivos, [NY, PERF], 0.8)
    assert ev["probadas"] == 14 and ev["aciertos"] == 14, ev

    # pasado (lo del hackeo): mezcla de las dos tiendas, todo en una caja
    pasado, verdad = generar(d, "pasado", 60, 3, mezcla=0.4, desde=500)
    facturas = T.leer_reporte(str(pasado))
    cfg = T.ConfigTiendas()
    assert cfg.tiendas == [NY, PERF] and cfg.umbral == 80
    resultados = T.clasificar_con_modelo(facturas, cfg, modelo)
    decididas = [r for r in resultados if r.tienda != T.SIN_DETERMINAR]
    assert len(decididas) >= 50, len(decididas)
    errores = [r for r in decididas if verdad[r.factura.cdc] != r.tienda]
    assert not errores, [(r.factura.numero, r.tienda, r.motivo) for r in errores]
    assert all(r.seguridad >= 0.8 for r in decididas)

    # producto nuevo pero con palabras conocidas -> se reconoce por la descripción
    probs, motivo = modelo.predecir([{"codigo": "7777", "descripcion": "SHORT RUNNING DEPORTIVO NUEVO"}])
    assert max(probs, key=probs.get) == PERF and "descripción" in motivo, (probs, motivo)
    # solo productos compartidos o desconocidos -> dudosa
    probs, motivo = modelo.predecir([{"codigo": "9002", "descripcion": "GIFT CARD"}])
    assert max(probs.values()) < 0.8, probs
    probs, motivo = modelo.predecir([{"codigo": "5555", "descripcion": "XYZ"}])
    assert max(probs.values()) < 0.8 and "Ningún producto conocido" in motivo, (probs, motivo)

    # factura mixta -> dudosa
    f_mix = T.FacturaT(cdc="X" * 44, numero="001-001-9999999", campos={"Tipo Documento": "Factura electrónica"},
                       items=[{"codigo": "1000", "descripcion": "REMERA BASICA ALGODON"},
                              {"codigo": "2000", "descripcion": "ZAPATILLA RUNNING PRO"}])
    r_mix = T.clasificar_con_modelo([f_mix], cfg, modelo)[0]
    assert r_mix.revisar and r_mix.tienda == T.SIN_DETERMINAR and r_mix.sugerida in (NY, PERF), r_mix
    assert r_mix.motivo.startswith("Dudosa")

    # decisión manual + aprender de ella
    antes = modelo.facturas[PERF]
    n = T.aplicar_decisiones([r_mix], {f_mix.cdc: PERF}, modelo)
    assert n == 1 and r_mix.tienda == PERF and r_mix.motivo.startswith("Decidido a mano") and not r_mix.revisar
    assert modelo.facturas[PERF] == antes + 1

    # una regla manda sobre el modelo
    cfg2 = T.ConfigTiendas(reglas=[T.Regla("Nro. Factura", "termina con", "9999999", NY)])
    r = T.clasificar_con_modelo([f_mix], cfg2, modelo)[0]
    assert r.tienda == NY and r.seguridad is None and r.motivo.startswith("Regla")

    # guardar/cargar el modelo
    ruta = d / "m" / "modelo.json"
    modelo.guardar(ruta)
    m2 = T.Modelo.cargar(ruta)
    assert m2 == modelo and m2.predecir(f_mix.items) == modelo.predecir(f_mix.items)
    assert T.Modelo.cargar(d / "no.json") is None

    # entrenamiento con un reporte de ventas genérico (p. ej. de Sisplan), no del proceso automático
    csv = d / "ventas_perf.csv"
    csv.write_text("Codigo;Descripcion;Cantidad\n2000;ZAPATILLA RUNNING PRO;2\n2001;SHORT DEPORTIVO DRYFIT;1\n", "utf-8")
    assert len(T.leer_entrenamiento(str(csv))) == 2
    m3 = T.entrenar({NY: [str(ny)], PERF: [str(csv)]}, [NY, PERF])
    assert m3.facturas[PERF] == 2
    try:
        T.entrenar({NY: [str(ny)]}, [NY, PERF])
        raise AssertionError("sin datos de una tienda debe fallar")
    except ValueError as e:
        assert PERF in str(e)

    # Excel final con seguridad y hoja para revisar
    salida = d / "salida.xlsx"
    T.escribir_salida(resultados + [T.clasificar_con_modelo([f_mix], cfg, modelo)[0]], str(salida), cfg.tiendas)
    from openpyxl import load_workbook
    wb = load_workbook(salida)
    assert f"Salida {NY}" in wb.sheetnames and f"Salida {PERF}" in wb.sheetnames, wb.sheetnames
    assert "Revisar a mano" in wb.sheetnames
    cab = [c.value for c in wb["Facturas"][1]]
    assert "Seguridad" in cab and "Sugerencia del robot" in cab


if __name__ == "__main__":
    test_modelo()
    print("OK")
