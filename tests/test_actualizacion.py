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


def test_notas_desfasadas():
    from localai import ediciones

    d = ediciones.cargar()
    d = {**d, **ediciones.DEFAULT}
    assert ediciones.notas_desfasadas(d) == []
    d["ied_ac"] = {"anio": 2026, "trim": 4, "url": "https://x/2026_4T_Flujos_EF_AC_5.xlsx"}
    assert ediciones.notas_desfasadas(d) == ["ied_ac"]
