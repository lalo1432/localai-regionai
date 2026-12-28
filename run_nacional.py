"""Arma y valida LocalAI nacional (todos los municipios, 2024 y 2025) y RegionAI (33 filas, 2015-2025).

    python run_nacional.py               # procesa las fuentes de nacional.py, arma y valida
    python run_nacional.py --solo-armar  # arma y valida con lo que haya en data/processed/nacional
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "src"))

from localai import nacional, validate_nacional  # noqa: E402
from localai.common import OUTPUT  # noqa: E402

from localai.actualizacion import FUENTES  # noqa: E402  (una sola lista para ambos scripts)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--solo-armar", action="store_true")
    a = ap.parse_args()
    OUTPUT.mkdir(exist_ok=True)
    if not a.solo_armar:
        for fn in FUENTES:
            try:
                getattr(nacional, fn)()
                print(f"[ok]    {fn}")
            except NotImplementedError as e:
                print(f"[falta] {fn}: {e}")
            except Exception as e:  # se reporta y sigue; la validación marca el faltante
                print(f"[error] {fn}: {type(e).__name__}: {e}")
    res = validate_nacional.correr(OUTPUT)
    fallas = 0
    for nombre, (md, R) in res.items():
        cuenta = {k: sum(r["nivel"] == k for r in R.rows) for k in ("OK", "ALERTA", "FALLA")}
        fallas += cuenta["FALLA"]
        print(f"{nombre}: {cuenta}  ->  {md}")
    sys.exit(1 if fallas else 0)


if __name__ == "__main__":
    main()
