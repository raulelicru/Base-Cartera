"""Campaña de Trabajo 1 (inicio de año): bloque repetido en el calendario y rutas escritas distinto."""
import io
from datetime import datetime

from openpyxl import Workbook

import procesamiento as proc
from tests.test_procesamiento import _cartera


def _estructura(rutas_calendario=("01", "RUTA 7"), duplicado=True) -> bytes:
    wb = Workbook()
    z = wb.active
    z.title = "Base de Zonas"
    z.append(["ZONA", "REGION", "DIVISION", "RUTA", "NO. COBRADOR"])
    z.append([101, "CENTRO", "DIV 1", 1, 9001])
    z.append([102, "NORTE", "DIV 2", 7, 9002])

    cal = wb.create_sheet("Calendario de Cierre")
    col = 1
    if duplicado:  # bloque 1 del año anterior, sin fechas
        cal.cell(1, col, "Campaña de Trabajo 1")
        cal.cell(2, col, "Ruta"); cal.cell(2, col + 1, "Fecha Inicio"); cal.cell(2, col + 2, "Fecha Cierre")
        cal.cell(3, col, 1); cal.cell(4, col, 7)
        col += 3
    cal.cell(1, col, "Campaña de Trabajo 26")
    cal.cell(2, col, "Ruta"); cal.cell(2, col + 1, "Fecha Inicio"); cal.cell(2, col + 2, "Fecha Cierre")
    cal.cell(3, col, 1); cal.cell(3, col + 2, datetime(2026, 12, 21))
    col += 3
    cal.cell(1, col, "CAMPAÑA DE TRABAJO 1")  # el nuevo, agregado al final
    cal.cell(2, col, "Ruta"); cal.cell(2, col + 1, "Fecha Inicio"); cal.cell(2, col + 2, "Fecha Cierre")
    cal.cell(3, col, rutas_calendario[0]); cal.cell(3, col + 2, datetime(2027, 1, 11))
    cal.cell(4, col, rutas_calendario[1]); cal.cell(4, col + 2, datetime(2027, 1, 12))

    cam = wb.create_sheet("Campaña de Trabajo")
    cam.cell(1, 1, "Campaña de Trabajo 1"); cam.cell(2, 1, "CAMPAÑA"); cam.cell(2, 2, "Mora")
    for i, (c, m) in enumerate([(26, 1), (25, 1), (24, 2), (15, 3), (18, 3), (3, 3)], start=3):
        cam.cell(i, 1, c); cam.cell(i, 2, m)
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()


def test_clave_ruta():
    assert {proc.clave_ruta(v) for v in (1, 1.0, "1", "01", "Ruta 1", "RUTA-01", " ruta 001 ")} == {"1"}
    assert proc.clave_ruta("CONDOR") == "CONDOR" and proc.clave_ruta(None) is None


def test_bloque_repetido_usa_el_que_tiene_fechas():
    e = proc.leer_estructura(_estructura())
    b = proc.bloque_calendario(e, 1)
    assert b.apariciones == 2 and b.celda == "G1"
    assert b.tabla == {"1": datetime(2027, 1, 11), "7": datetime(2027, 1, 12)}


def test_campania_1_calcula_fecha_de_cierre():
    e = proc.leer_estructura(_estructura())
    cartera = proc._normalizar_columnas_cartera(_cartera())
    res = proc.generar_base(cartera, e, None, 1)
    assert res.base["Fecha de cierre"].tolist()[:2] == [datetime(2027, 1, 11), datetime(2027, 1, 12)]
    assert res.resumen["Fecha de cierre calculada"] == 2  # la tercera cuenta tiene una zona inexistente


def test_diagnostico_nombra_rutas_sin_fecha():
    e = proc.leer_estructura(_estructura(rutas_calendario=("1", "9"), duplicado=False))
    cartera = proc._normalizar_columnas_cartera(_cartera())
    res = proc.generar_base(cartera, e, None, 1)
    texto = " ".join(proc.diagnostico_fechas(e, 1, res))
    assert "celda D1" in texto and "Fecha Cierre (columna F)" in texto
    assert "7 (1 cuentas)" in texto and "sí están en Base de Zonas" in texto


def test_vista_del_bloque():
    e = proc.leer_estructura(_estructura())
    v = proc.bloque_calendario(e, 1).vista
    assert list(v.columns) == ["G", "H", "I"]
    assert v.loc["Fila 1", "G"] == "CAMPAÑA DE TRABAJO 1"
    assert v.loc["Fila 2"].tolist() == ["Ruta", "Fecha Inicio", "Fecha Cierre"]
    assert v.loc["Fila 3"].tolist() == ["01", "", "11/01/2027"]


def test_rutas_con_prefijo_r():
    assert {proc.clave_ruta(v) for v in ("R-01", "R1", "r-1", "R 01", "R_001")} == {"1"}
    assert proc.clave_ruta("R-10") == "10" and proc.clave_ruta("10A") == "10A"


def test_fechas_sospechosas():
    hoy = datetime(2026, 12, 22)
    assert "2028" in proc._problema_fecha(datetime(2028, 1, 1), hoy)  # año equivocado
    assert "1900" in proc._problema_fecha(datetime(1900, 3, 22), None)  # sin año
    assert "texto" in proc._problema_fecha("13.may", hoy)
    assert proc._problema_fecha(datetime(2027, 1, 1), hoy) is None
    assert proc._problema_fecha(None, hoy) is None


def test_campania_1_con_rutas_r_y_fecha_sospechosa():
    e = proc.leer_estructura(_estructura(rutas_calendario=("R-01", "R-07"), duplicado=False))
    res = proc.generar_base(proc._normalizar_columnas_cartera(_cartera()), e, None, 1)
    assert res.base["Fecha de cierre"].tolist()[:2] == [datetime(2027, 1, 11), datetime(2027, 1, 12)]
