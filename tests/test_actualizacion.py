"""Pruebas del versionado de crudos y de la detección de cambios (sin red)."""
import json
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from localai import common  # noqa: E402


@pytest.fixture
def raw(tmp_path, monkeypatch):
    monkeypatch.setattr(common, "RAW", tmp_path)
    monkeypatch.setattr(common, "MANIFEST", tmp_path / "MANIFEST.csv")
    monkeypatch.setattr(common, "NUEVAS", [])
    return tmp_path


def _bmx(orden):
    return json.dumps({"bmx": {"series": [{"idSerie": s, "datos": [{"fecha": "01/01/2025", "dato": v}]}
                                          for s, v in orden]}}).encode()


def test_version_nueva_solo_si_cambia(raw):
    a = common.download("u", "x/datos.json", "f", contenido=_bmx([("SE1", "1"), ("SE2", "2")]))
    assert a == raw / "x/datos.json"
    # mismas series en otro orden: no es versión nueva (falso positivo visto con Banxico el 2026-12-09)
    b = common.download("u", "x/datos.json", "f", overwrite=True, contenido=_bmx([("SE2", "2"), ("SE1", "1")]))
    assert b == a and len(common.NUEVAS) == 1
    # cambia un dato: versión nueva con fecha, la anterior intacta
    c = common.download("u", "x/datos.json", "f", overwrite=True, contenido=_bmx([("SE1", "1"), ("SE2", "3")]))
    assert c != a and c.name.startswith("datos__") and a.exists()
    assert common.ultima_version("x/datos.json") == c
    assert common.base_name(common.rel(c)) == "x/datos.json"
    man = pd.read_csv(common.MANIFEST)
    assert list(man.archivo) == ["x/datos.json", common.rel(c)]
    # sin overwrite devuelve la vigente sin descargar
    assert common.download("no-se-usa", "x/datos.json", "f") == c


def test_html_en_lugar_de_zip(raw):
    with pytest.raises(common.NoPublicado):
        common.download("u", "x/a.zip", "f", contenido=b"<!DOCTYPE html><html>Pagina no encontrada</html>")
    assert not (raw / "x/a.zip").exists()


def test_huella_binaria_y_json_invalido():
    assert common.huella(b"abc", ".zip") != common.huella(b"abd", ".zip")
    assert common.huella(b"no es json", ".json") == common.huella(b"no es json", ".json")


def test_primera_corrida_sin_manifiesto(raw):
    """El repositorio no trae descargas: la revisión no debe fallar cuando todavía no hay MANIFEST.csv."""
    from localai import actualizacion

    actualizacion.MANIFEST = common.MANIFEST
    assert actualizacion.refrescar() == ([], [])


def test_nombres_enoe(monkeypatch):
    from localai import ediciones

    pub = {"2019trim4_csv.zip", "2020trim1_csv.zip", "enoe_n_2021_trim2_csv.zip", "enoe_2024_trim2_csv.zip"}
    monkeypatch.setattr(ediciones, "existe", lambda u: u.rsplit("/", 1)[1] in pub)
    for t, n in {(2019, 4): "2019trim4_csv.zip", (2020, 1): "2020trim1_csv.zip", (2021, 2): "enoe_n_2021_trim2_csv.zip",
                 (2024, 2): "enoe_2024_trim2_csv.zip"}.items():
        assert ediciones.enoe_url(*t).endswith("/" + n)
    assert ediciones.enoe_url(2020, 2) is None


def test_reintenta_si_quedo_incompleto(tmp_path, monkeypatch):
    from localai import actualizacion as a

    monkeypatch.setattr(a, "BITACORA", tmp_path / "b.csv")
    assert not a._quedo_incompleto()
    a._bitacora([{"tipo": "armado", "fuente": "", "detalle": ""}, {"tipo": "error_fuente", "fuente": "x", "detalle": ""}])
    assert a._quedo_incompleto()
    a._bitacora([{"tipo": "armado", "fuente": "", "detalle": ""}])
    assert not a._quedo_incompleto()


def test_fetch_reintenta_y_no_muestra_token(monkeypatch):
    import requests
    import time

    n = []

    def falla(*a, **k):
        n.append(1)
        raise requests.ConnectionError("https://x/app/api/indicadores/00000000-0000-0000-0000-000000000000?type=json")

    monkeypatch.setattr(requests, "get", falla)
    monkeypatch.setattr(time, "sleep", lambda s: None)
    with pytest.raises(RuntimeError) as e:
        common.fetch("https://x")
    assert len(n) == 3 and "0000-0000" not in str(e.value)
