"""Datos SINTÉTICOS para probar el armado y la validación sin internet. Nunca deben llegar al entregable."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

from .common import load_config, municipios, save_processed


def aislar(base: Path, setattr_=setattr) -> Path:
    """Redirige processed/raw/output/manifiesto a `base` antes de generar la demo.

    Sin esto, la demo deja CSV sintéticos en data/processed/ y su reporte en output/VALIDACION.md; si después una
    fuente real falla, build_workbook toma el CSV sintético y lo mete al Excel sin marca. `setattr_` permite que las
    pruebas usen monkeypatch.setattr para restaurar las rutas al terminar.
    """
    from . import build_workbook, common, validate

    rutas = {"PROCESSED": base / "processed", "RAW": base / "raw", "OUTPUT": base,
             "MANIFEST": base / "raw" / "MANIFEST.csv"}
    for mod in (common, build_workbook, validate):
        for nombre, ruta in rutas.items():
            if hasattr(mod, nombre):
                setattr_(mod, nombre, ruta)
    base.mkdir(parents=True, exist_ok=True)
    return base


def generar(seed: int = 7) -> None:
    rng = np.random.default_rng(seed)
    cfg = load_config()
    A = cfg["anios"]
    base = municipios(cfg)
    todos = list(range(15001, 15126))  # 125 municipios para probar la suma estatal

    rows = []
    for c in base.clave_geo:
        p = rng.integers(15_000, 1_600_000)
        for y in A["poblacion"]:
            rows.append({"clave_geo": c, "anio": y, "poblacion": float(p)})
            p = p * (1 + rng.normal(0.008, 0.006))
    save_processed(pd.DataFrame(rows), "poblacion.csv")
    save_processed(pd.DataFrame({"clave_geo": base.clave_geo,
                                 "poblacion_eic2025": [r["poblacion"] * rng.normal(1, 0.02) for r in rows if r["anio"] == A["poblacion"][-1]]}),
                   "poblacion_eic2025.csv")

    pib = pd.DataFrame({"anio": A["pib"],
                        "pibe_corrientes": [2231000, 2470000, 2700000, 2890000, 3052583, 3180000][: len(A["pib"])],
                        "pibe_constantes_2018": [2000000, 2121000, 2168935, 2222724, 2242729, 2253942][: len(A["pib"])]})
    save_processed(pib, "pibe.csv")

    w = rng.dirichlet(np.ones(len(todos)) * 0.6)
    vacb = w * 1_160_674
    ue = np.round(rng.dirichlet(np.ones(len(todos))) * 749_365)
    ue[-1] += 749_365 - ue.sum()
    save_processed(pd.DataFrame({"clave_geo": todos, "vacb_2023": vacb, "ue_2023": ue}), "censo_economico.csv")
    save_processed(pd.DataFrame({"vacb_2023": [1_160_674.0], "ue_2023": [749_365.0]}), "censo_economico_estatal.csv")

    save_processed(pd.DataFrame({"clave_geo": base.clave_geo, "tasa_desocupacion": rng.uniform(1.5, 5, len(base)),
                                 "tasa_informalidad": rng.uniform(40, 75, len(base))}), "ilmm.csv")
    save_processed(pd.DataFrame({"clave_geo": base.clave_geo,
                                 "grado_marginacion": rng.choice(["Muy bajo", "Bajo"], len(base))}), "marginacion.csv")
    save_processed(pd.DataFrame({"clave_geo": base.clave_geo, "pobreza_pct": rng.uniform(25, 70, len(base))}), "pobreza.csv")
    save_processed(pd.DataFrame({"clave_geo": todos, "remesas_usd_mill": rng.uniform(0.1, 250, len(todos))}), "remesas.csv")
    save_processed(pd.DataFrame({"anio": [2024, A["ultimo"]], "fix_promedio": [18.3263, 19.2]}), "tipo_cambio.csv")
    save_processed(pd.DataFrame({"clave_geo": [15057, 15110], "ocupacion_hotelera": [0.43, 0.55],
                                 "llegada_turistas": [839064, 410000]}), "turismo.csv")
    rows = []
    for c in base.clave_geo:
        pu, sa = rng.integers(500, 200_000), rng.uniform(250, 450)
        for y in A["imss"]:
            rows.append({"clave_geo": c, "anio": y, "puestos": int(pu), "salario_promedio": round(sa, 2)})
            pu, sa = pu * rng.normal(1.02, 0.03), sa * 1.07
    save_processed(pd.DataFrame(rows), "imss.csv")
