"""TIL1 con un ZIP mínimo de microdatos de la ENOE (sin internet)."""
import sys
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from localai import common, nacional as n  # noqa: E402


@pytest.mark.parametrize("ent,fac", [("ent", "fac"), ("cve_ent", "fac_tri")])
@pytest.mark.parametrize("bom", ["", "\ufeff"])
def test_til1(tmp_path, monkeypatch, ent, fac, bom):
    monkeypatch.setattr(common, "RAW", tmp_path)
    monkeypatch.setattr(n, "RAW", tmp_path, raising=False)
    filas = [f"{bom}r_def,c_res,eda,clase2,emp_ppal,{ent},{fac}"]
    for e in range(1, 33):
        filas += [f"0,1,30,1,1,{e},60", f"0,3,30,1,2,{e},40",
                  f"0,1,14,1,1,{e},999", f"0,2,30,1,1,{e},999", f"1,1,30,1,1,{e},999", f"0,1,30,2,0,{e},999"]
    p = tmp_path / "enoe.zip"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("ENOE_COE1T115.csv", "x\n1")
        z.writestr("ENOE_SDEMT115.csv", "\n".join(filas))
    d = n.til1_microdatos(p).set_index("cve_ent")
    assert len(d) == 33 and d.ocupados[15] == 100 and d.informales[15] == 60   # sin menores de 15, no residentes ni no ocupados
    assert d.ocupados[0] == 3200 and d.informales[0] == 1920
