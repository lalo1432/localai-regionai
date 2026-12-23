"""Cliente mínimo de la API de Data México (Secretaría de Economía), motor Tesseract OLAP.

Verificado el 2026-12-09:
  - El dominio histórico api.datamexico.org ya no resuelve; la API vive en
    https://www.economia.gob.mx/apidatamexico/tesseract (no requiere token).
  - Catálogo de cubos: GET {BASE}/cubes. Datos: GET {BASE}/data.jsonrecords?cube=...&drilldowns=...&measures=...
    y cortes como parámetros con el nombre del nivel (p. ej. State=15). Miembros de un nivel:
    GET {BASE}/members.jsonrecords?cube=...&level=...
  - Cobertura revisada: IED por entidad (fdi_2_state_investment) solo hasta 2024 4T; ENOE (inegi_enoe) hasta 2026 1T;
    remesas municipales (banxico_mun_income_remittances) hasta 2026 2T; PIB trimestral (inegi_gdp) hasta 2026 1T.
  - La informalidad TIL1 que sale del cubo inegi_enoe (ocupados con 'Informal Employment' / ocupados) es idéntica a la
    de INEGI de 2022 en adelante, pero difiere hasta 2 pp en 2010-2021 porque INEGI reponderó esa parte de la serie.

Por eso Data México NO es insumo de los libros: las fuentes primarias (INEGI, Banxico, SE) son más recientes y son
las que se citan. Sirve como contraste independiente y para exploración (ver contraste_til1()).
"""
from __future__ import annotations

import pandas as pd

BASE = "https://www.economia.gob.mx/apidatamexico/tesseract"


def _get(ruta: str, params: dict) -> dict:
    import requests

    from .common import UA

    r = requests.get(f"{BASE}/{ruta}", params=params, headers=UA, timeout=300)
    r.raise_for_status()
    return r.json()


def cubos() -> pd.DataFrame:
    """Lista de cubos con su fuente y medidas."""
    d = _get("cubes", {})
    return pd.DataFrame([{"cubo": c["name"], "fuente": c.get("annotations", {}).get("source_name", ""),
                          "medidas": ", ".join(m["name"] for m in c.get("measures", []))} for c in d["cubes"]])


def miembros(cubo: str, nivel: str) -> pd.DataFrame:
    return pd.DataFrame(_get("members.jsonrecords", {"cube": cubo, "level": nivel})["data"])


def consulta(cubo: str, drilldowns: list[str] | str, medidas: list[str] | str, **cortes) -> pd.DataFrame:
    """Ejemplo: consulta('inegi_enoe', ['State', 'Quarter'], 'Workforce', **{'Population Classification': 1})."""
    j = lambda x: x if isinstance(x, str) else ",".join(x)  # noqa: E731
    params = {"cube": cubo, "drilldowns": j(drilldowns), "measures": j(medidas)}
    params.update({k: j(v) if not isinstance(v, int) else str(v) for k, v in cortes.items()})
    return pd.DataFrame(_get("data.jsonrecords", params)["data"])


def til1() -> pd.DataFrame:
    """TIL1 por entidad y trimestre según Data México (cubo inegi_enoe): informales / ocupados × 100."""
    c = "Classification of Formal and Informal Jobs of the First Activity"
    d = consulta("inegi_enoe", ["State", "Quarter", c], "Workforce", **{"Population Classification": 1})
    pv = d.pivot_table(index=["State ID", "Quarter ID"], columns=c, values="Workforce", aggfunc="sum").fillna(0)
    pv["til1_datamexico"] = 100 * pv["Informal Employment"] / (pv["Informal Employment"] + pv["Formal Employment"])
    pv = pv.reset_index()
    return pd.DataFrame({"cve_ent": pv["State ID"].astype(int), "anio": pv["Quarter ID"] // 10,
                         "trim": pv["Quarter ID"] % 10, "til1_datamexico": pv["til1_datamexico"]})


def contraste_til1() -> pd.DataFrame:
    """Compara la TIL1 de Data México con la de INEGI (Infolaboral) por trimestre. Solo informativo."""
    from .nacional import _til1_infolaboral

    base, _ = _til1_infolaboral()
    inegi = pd.DataFrame([{"cve_ent": e, "anio": y, "trim": q, "til1_inegi": v[0]} for (e, y, q), v in base.items()])
    m = inegi.merge(til1(), on=["cve_ent", "anio", "trim"])
    m["dif_pp"] = m.til1_datamexico - m.til1_inegi
    return m
