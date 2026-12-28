import io
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import procesamiento as proc
from tests.test_procesamiento import _cartera, _estructura_xlsx

APP = str(Path(__file__).parent.parent / "app.py")


def _estructura(*filas_101) -> bytes:
    """Estructura de prueba con las filas dadas (RUTA, NO. COBRADOR) para la zona 101."""
    wb = load_workbook(io.BytesIO(_estructura_xlsx()))
    z = wb["Base de Zonas"]
    z.delete_rows(2)
    for ruta, cobrador in filas_101:
        z.append([101, "CENTRO", "DIV 1", ruta, cobrador])
    cal = wb["Calendario de Cierre"]
    for i, ruta in enumerate((4, 6), start=4):
        cal.cell(i, 3, ruta)
        cal.cell(i, 5, f"cierre ruta {ruta}")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_zona_con_ruta_nueva_y_anterior_pide_elegir():
    est = proc.leer_estructura(_estructura((6, 9006), (4, 9004)))
    assert [f["RUTA"] for f in est.conflictos["101"]] == [6, 4]
    with pytest.raises(ValueError, match="101"):
        proc.generar_base(_cartera(), est, None, 19)

    res = proc.generar_base(_cartera(), est, None, 19, zonas_elegidas={"101": est.conflictos["101"][1]})
    f = res.base.iloc[0]
    assert (f["RUTA"], f["ID COBRADOR"], f["Fecha de cierre"]) == (4, 9004, "cierre ruta 4")
    assert res.base.iloc[1]["RUTA"] == 7


def test_zona_repetida_identica_no_es_conflicto():
    est = proc.leer_estructura(_estructura((4, 9004), (4, 9004)))
    assert est.conflictos == {} and est.advertencias == []
    assert proc.generar_base(_cartera(), est, None, 19).base.iloc[0]["RUTA"] == 4


def test_zona_repetida_ausente_en_la_cartera_no_bloquea():
    est = proc.leer_estructura(_estructura((6, 9006), (4, 9004)))
    res = proc.generar_base(_cartera().iloc[1:], est, None, 19)
    assert res.base.iloc[0]["RUTA"] == 7


def _cartera_xlsx() -> bytes:
    wb = Workbook()
    df = _cartera().astype(object)
    wb.active.title = "BASE"
    wb.active.append(list(df.columns))
    for fila in df.itertuples(index=False):
        wb.active.append(list(fila))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_app_cambio_de_ruta(tmp_path, monkeypatch):
    testing = pytest.importorskip("streamlit.testing.v1")
    monkeypatch.setenv("BASE_CARTERA_DATA_DIR", str(tmp_path))
    monkeypatch.delenv("SUPABASE_URL", raising=False)
    monkeypatch.delenv("SUPABASE_KEY", raising=False)
    (tmp_path / "Estructura_General_de_Bases.xlsx").write_bytes(_estructura((6, 9006)))
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    def boton(at, texto):
        return next(b for b in at.button if b.label == texto)

    at = testing.AppTest.from_file(APP, default_timeout=60).run()
    if not hasattr(at, "file_uploader"):
        pytest.skip("Esta versión de Streamlit no simula la carga de archivos")
    next(u for u in at.file_uploader if u.label.startswith("Cartera")).upload("Cartera_Campaña_19.xlsx", _cartera_xlsx(), mime).run()
    boton(at, "Generar base").click().run()
    assert not at.exception
    assert at.session_state["resultado"]["resultado"].base.iloc[0]["RUTA"] == 6

    # Estructura nueva elegida pero sin guardar: no se puede generar con la anterior
    at.file_uploader(key="up_estructura").upload("e.xlsx", _estructura((6, 9006), (4, 9004)), mime).run()
    assert boton(at, "Generar base").disabled

    # Al guardarla se retira el resultado anterior y se pide la fila vigente
    boton(at, "Guardar Estructura General").click().run()
    assert not at.exception and "resultado" not in at.session_state
    assert boton(at, "Generar base").disabled
    next(s for s in at.selectbox if s.label == "Zona 101").select_index(1).run()
    boton(at, "Generar base").click().run()
    assert not at.exception
    assert at.session_state["resultado"]["resultado"].base.iloc[0]["RUTA"] == 4
