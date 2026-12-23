"""Cliente genérico de la API de Indicadores de INEGI (BIE y BISE).

Formato: {base}/INDICATOR/{id}/es/{area}/{reciente}/{fuente}/2.0/{token}?type=json
El token va en la ruta, así que common.download() lo enmascara antes de registrarlo.
"""
from __future__ import annotations

import json

from ..common import download, load_config, token


def indicador(id_ind: str, area: str = "00", fuente: str = "BIE", reciente: bool = False) -> list[dict]:
    cfg = load_config()
    url = (f"{cfg['fuentes']['inegi_api_base']}/INDICATOR/{id_ind}/es/{area}/"
           f"{str(reciente).lower()}/{fuente}/2.0/{token('INEGI_TOKEN')}?type=json")
    p = download(url, f"inegi/{fuente}_{id_ind}_{area}.json", f"INEGI API {fuente}", nota=f"indicador {id_ind} area {area}")
    data = json.loads(p.read_text(encoding="utf-8"))
    return data["Series"][0]["OBSERVATIONS"]   # lista de {TIME_PERIOD, OBS_VALUE, ...}
