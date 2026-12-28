"""Ediciones vigentes de las fuentes cuyo NOMBRE de archivo cambia con cada publicación.

Las fuentes con URL fija (PIBE, ETEF, APIs de INEGI y Banxico) se refrescan comparando SHA256 (localai.actualizacion);
estas otras publican un archivo nuevo con otro nombre, así que hay que descubrirlo. Todo se verificó el 2026-12-09:

  - SE, IED por entidad: la página SE_IED_PAGINA enlaza los archivos del último trimestre con el patrón
    'AAAA_nT_Flujos_EF_AC_<n>.xlsx' (cifras actualizadas) y 'AAAA_nT_Flujos_EF_OR_<n>A.xlsx' (originalmente
    publicadas, 2018 en adelante). Se toma el (año, trimestre) más alto de cada uno.
  - INEGI, ENOE microdatos: https://www.inegi.org.mx/contenidos/programas/enoe/15ymas/microdatos/enoe_AAAA_trimN_csv.zip
    (2020 3T a 2022 4T llevan el prefijo enoe_n_; hasta 2020 1T el nombre es AAAAtrimN_csv.zip). Si el trimestre no existe, el servidor contesta 200 con una página HTML
    'Página no encontrada', así que la prueba es leer los primeros bytes: 'PK' = ZIP publicado.
  - INEGI, ILMM: .../ilmm/datosabiertos/conjunto_de_datos_ilmm_AAAA_1t_csv.zip, una edición por año (1er trimestre).
  - SECTUR DataTur, Compendio Estadístico: .../Documentoscompartidos/compendio/CETMAAAA.zip, uno por año.
  - IMSS, asegurados y puestos de trabajo: IMSS_PAGINA + AAAA enlaza un CSV por mes; se toma asg-AAAA-12-31.csv (diciembre).
    Se busca cuando el año ya terminó. robots.txt del sitio pide 10 segundos entre peticiones y no usar su API (se lee la
    página). Verificado el 2026-12-28.
  - INEGI, Pobreza multidimensional por entidad: .../desarrollosocial/pm/tabulados/pm_ef_AAAA.xlsx (bienal).

El resultado se guarda en data/ediciones.json. DEFAULT es solo el punto de partida de la búsqueda (direcciones, no datos).
"""
from __future__ import annotations

import json
import re
from datetime import datetime

from .common import ROOT, UA, _mask, es_html

ARCHIVO = ROOT / "data" / "ediciones.json"

SE_IED_PAGINA = "https://www.gob.mx/se/acciones-y-programas/competitividad-y-normatividad-inversion-extranjera-directa"
ENOE_BASE = "https://www.inegi.org.mx/contenidos/programas/enoe/15ymas/microdatos/"
ILMM_BASE = "https://www.inegi.org.mx/contenidos/programas/ilmm/datosabiertos/"
CETM_BASE = "https://www.datatur.sectur.gob.mx/Documentoscompartidos/compendio/"
IMSS_PAGINA = "https://datos.imss.gob.mx/dataset/asg-"
IMSS_ESPERA = 10         # segundos entre peticiones que pide robots.txt
PM_BASE = "https://www.inegi.org.mx/contenidos/desarrollosocial/pm/tabulados/"

# Punto de partida de la búsqueda: ediciones verificadas el 2026-12-09.
DEFAULT = {
    "ied_ac": {"anio": 2026, "trim": 3,
               "url": "https://www.gob.mx/cms/uploads/attachment/file/1118567/2026_3T_Flujos_EF_AC_5.xlsx"},
    "ied_or": {"anio": 2026, "trim": 3,
               "url": "https://www.gob.mx/cms/uploads/attachment/file/1118390/2026_3T_Flujos_EF_OR_11A.xlsx"},
    "enoe": {"anio": 2026, "trim": 3, "url": ENOE_BASE + "enoe_2026_trim3_csv.zip"},
    "ilmm": {"2024": ILMM_BASE + "conjunto_de_datos_ilmm_2024_1t_csv.zip",
             "2025": ILMM_BASE + "conjunto_de_datos_ilmm_2025_1t_csv.zip"},
    "imss": {},              # año -> URL del CSV de diciembre
    "cetm": {"anio": 2025, "url": CETM_BASE + "CETM2025.zip"},
    "pm": {"anio": 2024, "url": PM_BASE + "pm_ef_2024.xlsx"},
}


def cargar() -> dict:
    if ARCHIVO.exists():
        d = json.loads(ARCHIVO.read_text(encoding="utf-8"))
        return {**DEFAULT, **d}
    return json.loads(json.dumps(DEFAULT))


def guardar(d: dict) -> None:
    ARCHIVO.parent.mkdir(parents=True, exist_ok=True)
    d = {**d, "revisado": datetime.now().isoformat(timespec="seconds")}
    ARCHIVO.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")


def existe(url: str) -> bool:
    """True si la URL entrega un archivo (no la página HTML de 'no encontrada'). Lee solo los primeros bytes."""
    import time

    import requests

    for intento in range(3):
        try:
            with requests.get(url, headers={**UA, "Range": "bytes=0-511"}, timeout=60, stream=True) as r:
                if r.status_code >= 400:
                    return False
                head = next(r.iter_content(512), b"")
            return bool(head) and not es_html(head)
        except requests.RequestException as e:
            if intento == 2:
                raise RuntimeError(f"No se pudo consultar {_mask(url)}: {type(e).__name__}") from None
            time.sleep(5 * (intento + 1))


def enoe_url(anio: int, trim: int) -> str | None:
    if (anio, trim) <= (2020, 1):
        nombres = [f"{anio}trim{trim}_csv.zip"]
    else:
        nombres = [f"{pref}{anio}_trim{trim}_csv.zip" for pref in ("enoe_", "enoe_n_")]
    for n in nombres:
        u = ENOE_BASE + n
        if existe(u):
            return u
    return None


def _sig(anio: int, trim: int) -> tuple[int, int]:
    return (anio + 1, 1) if trim == 4 else (anio, trim + 1)


def ied_pagina() -> dict:
    """Lee la página de la SE y devuelve las ligas del trimestre más reciente (actualizadas y originales)."""
    from .common import fetch

    t = fetch(SE_IED_PAGINA).decode("utf-8", errors="replace")
    out = {}
    for clave, pat in (("ied_ac", r"(\d{4})_(\d)T_Flujos_EF_AC_\d+\.xlsx"), ("ied_or", r"(\d{4})_(\d)T_Flujos_EF_OR_\d+A\.xlsx")):
        ligas = [(int(m.group(1)), int(m.group(2)), u) for u in re.findall(r'href="([^"]+\.xlsx)"', t)
                 for m in [re.search(pat, u)] if m]
        if not ligas:
            raise RuntimeError(f"SE: la página ya no enlaza archivos con el patrón {pat}; revisar {SE_IED_PAGINA}")
        a, q, u = max(ligas)
        out[clave] = {"anio": a, "trim": q, "url": u if u.startswith("http") else "https://www.gob.mx" + u}
    return out


def imss_diciembre(anio: int) -> str | None:
    """URL del CSV de diciembre de ese año, o None si el IMSS todavía no lo publica."""
    import time

    import requests

    from .common import fetch

    url = f"{IMSS_PAGINA}{anio}"
    time.sleep(IMSS_ESPERA)
    r = requests.get(url, headers=UA, timeout=60)
    if r.status_code == 404:             # la página del año todavía no existe
        return None
    t = r.text if r.ok else fetch(url).decode("utf-8", errors="replace")
    ligas = sorted(set(re.findall(rf'https?://[^"\s]*/asg-{anio}-12-31\.csv', t)))
    if not ligas and not re.search(rf"asg-{anio}-\d\d-\d\d\.csv", t):
        raise RuntimeError(f"IMSS: {url} ya no enlaza archivos asg-{anio}-MM-DD.csv; revisar la página")
    return ligas[0] if ligas else None


def descubrir(anios_local: list[int]) -> tuple[dict, list[str], list[str]]:
    """Consulta los sitios oficiales y devuelve (ediciones vigentes, novedades, errores). Cada fuente se revisa por
    separado: si un sitio no contesta, se reporta y las demás se revisan igual (su edición anterior se conserva)."""
    prev = cargar()
    d = json.loads(json.dumps(prev))
    nov: list[str] = []
    err: list[str] = []

    def ied():
        for k, v in ied_pagina().items():
            if (v["anio"], v["trim"]) > (prev[k]["anio"], prev[k]["trim"]) or v["url"] != prev[k]["url"]:
                nov.append(f"SE IED ({'actualizadas' if k == 'ied_ac' else 'originales'}): edición {v['anio']} "
                           f"{v['trim']}T (antes {prev[k]['anio']} {prev[k]['trim']}T)")
                d[k] = v

    def enoe():
        a, q = prev["enoe"]["anio"], prev["enoe"]["trim"]
        while True:
            u = enoe_url(*_sig(a, q))
            if not u:
                break
            a, q = _sig(a, q)
            d["enoe"] = {"anio": a, "trim": q, "url": u}
            nov.append(f"INEGI ENOE: microdatos {a} {q}T publicados")

    def ilmm():
        for y in sorted(set(anios_local) | {max(anios_local) + 1}):
            u = f"{ILMM_BASE}conjunto_de_datos_ilmm_{y}_1t_csv.zip"
            if str(y) not in d["ilmm"] and existe(u):
                d["ilmm"][str(y)] = u
                nov.append(f"INEGI ILMM: edición 1er trimestre {y} publicada")

    def cetm():
        y = prev["cetm"]["anio"]
        while existe(f"{CETM_BASE}CETM{y + 1}.zip"):
            y += 1
            d["cetm"] = {"anio": y, "url": f"{CETM_BASE}CETM{y}.zip"}
            nov.append(f"SECTUR DataTur: Compendio Estadístico {y} publicado")

    def imss():
        from .common import load_config

        for y in range(load_config()["nacional"]["imss_desde"], datetime.now().year):       # solo años terminados
            if str(y) not in d["imss"]:
                u = imss_diciembre(y)
                if u:
                    d["imss"][str(y)] = u
                    nov.append(f"IMSS: puestos y salario de diciembre de {y} publicados")

    def pm():
        y = prev["pm"]["anio"]
        for z in (y + 1, y + 2):
            if existe(f"{PM_BASE}pm_ef_{z}.xlsx"):
                d["pm"] = {"anio": z, "url": f"{PM_BASE}pm_ef_{z}.xlsx"}
                nov.append(f"INEGI Pobreza multidimensional: tabulado por entidad {z} publicado")

    for nombre, fn in (("SE IED", ied), ("ENOE", enoe), ("ILMM", ilmm), ("DataTur", cetm), ("IMSS", imss), ("Pobreza", pm)):
        try:
            fn()
        except Exception as e:
            err.append(f"{nombre}: {_mask(str(e))}")
    return d, nov, err

