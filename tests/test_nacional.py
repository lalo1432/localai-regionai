"""Pruebas de LocalAI nacional y RegionAI. Las que necesitan los procesados reales se saltan si no existen."""
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from localai import nacional, validate_nacional as vn  # noqa: E402
from localai.validate import Reporte  # noqa: E402


def test_lista_89_municipios():
    m = nacional.municipios()   # además valida que el estado coincida con la clave
    assert len(m) == 89 and m.clave_geo.is_unique
    assert m.cve_ent.nunique() == 23


def test_completitud_distingue_no_publicado_de_pendiente():
    R = Reporte()
    vn._completitud(R, [("Económicas", "O9", "Bacalar remesas 2024", "sin serie en Banxico CE166"),
                        ("Económicas", "X2", "IED 2015", "IED: falta descarga manual (SE)")])
    assert sorted(r["nivel"] for r in R.rows) == ["ALERTA", "FALLA"]


def test_backtest_niveles():
    R = Reporte()
    vn._bt(R, "X", "igual", 3.492, 3.49, 0.005, "")
    vn._bt(R, "X", "distinto", 18.30, 18.00, 0.0005, "por qué")
    vn._bt(R, "X", "vacío", None, 1.0, 0.1, "por qué")
    assert [r["nivel"] for r in R.rows] == ["OK", "ALERTA", "ALERTA"]


@pytest.mark.skipif(not (nacional.PN / "remesas.csv").exists(), reason="sin procesados reales")
def test_remesas_a_pibm_vacio_si_falta_remesa(tmp_path):
    """Bacalar (23010) no tiene serie en Banxico: Remesas a PIBM debe quedar vacío, no 0."""
    from openpyxl import load_workbook
    from localai import build_nacional
    out = tmp_path / "L.xlsx"
    info = build_nacional.build_localai(out)
    ws = load_workbook(out)["Económicas"]
    r = 2 + list(nacional.municipios().clave_geo).index(23010)
    for y, c in info["cols"]["eRP"].items():
        f = ws.cell(r, c).value
        assert f.startswith('=IF(') and '=""' in f
        assert ws.cell(r, info["cols"]["eR"][y]).value is None
