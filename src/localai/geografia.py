"""Geografía de estados y municipios: superficie, región, metrópoli, frontera y centro turístico.

Lo que se descarga en cada computadora (cambia solo si INEGI lo cambia):
  - Superficie: INEGI, Banco de Indicadores, indicador 1001000001 'Superficie continental' (km2), último año publicado (2025).
    Verificado el 2026-12-28: la suma de los municipios da el estado y la de los 32 estados da el nacional (1,957,193.72).
  - Número de municipios: campo 'numReg' del catálogo de INEGI (inegi/catalogo_municipios_EE.json).

Lo que se capturó una sola vez, en referencia/ (los documentos, con URL, fecha y SHA256, están en referencia/FUENTES.csv):
  - geografia_estados.csv. Región: Secretaría de Salud, Resultados del SIVEPAB 2019, p. 32 (ocho regiones). No hay una regionalización
    única por ley. Capital: INEGI, Anuario estadístico y geográfico por entidad federativa 2023, cuadro 1.11 (no da capital para la
    Ciudad de México: 'No aplica'). Frontera: colindancias de los Aspectos geográficos de cada estado (INEGI).
  - geografia_municipios.csv. Metrópoli: SEDATU, CONAPO e INEGI, Metrópolis de México 2020 (92 metrópolis, 421 municipios: 345 en
    zonas metropolitanas, 22 metrópolis municipales y 54 en zonas conurbadas); la columna pagina_metropolis dice la página del PDF.
    Frontera: municipio que colinda con otro país. Norte, los 38 que la Gaceta Parlamentaria del 2024-11-20 cita de CONAPO; sur, los 23
    de la región fronteriza sur (SAT). Las dos listas se comprobaron contra el Marco Geoestadístico 2025. No es la región fronteriza
    fiscal del norte, que incluye municipios que no tocan la línea (Ensenada, Cananea).

Municipios nuevos. Si el catálogo de INEGI trae uno que no está en geografia_municipios.csv, su renglón sale en rojo con
'Rellenar manualmente' y se agrega a municipios_nuevos.xlsx. Lo que se escriba AHÍ pasa a los libros en la siguiente corrida;
lo escrito directamente en LocalAI se perdería, porque el libro se vuelve a armar.
"""
from __future__ import annotations

import json
import shutil
from concurrent.futures import ThreadPoolExecutor

import pandas as pd

from .common import ROOT, download, fetch, load_config, rel, token, ultima_version

REFERENCIA = ROOT / "referencia"
NUEVOS = ROOT / "municipios_nuevos.xlsx"
SUPERFICIE = "1001000001"
LOTE = 20                    # claves por consulta; con más de 22 la dirección es muy larga y la API responde una página de error
RELLENAR = "Rellenar manualmente"
TIPOS = ("Zona metropolitana", "Metrópoli municipal", "Zona conurbada")
PAISES = ("Estados Unidos", "Guatemala", "Belice")
# Centros de DataTur que abarcan varios municipios y dicen cuáles son. Se pone el nombre, pero no las cifras: DataTur no las separa.
CENTRO_COMPARTIDO = {"Veracruz-Boca del Río": (30193, 30028), "Ciudad de México": tuple(range(9002, 9018))}
COL_NUEVOS = ["Clave_GEO", "Municipio", "Estado", "Tipo de Zona Urbana", "Nombre de Zona Metropolitana", "Franja Fronteriza (Sí/No)",
              "País con el que Comparte Frontera"]


def estados() -> pd.DataFrame:
    return pd.read_csv(REFERENCIA / "geografia_estados.csv", dtype=str, keep_default_na=False).assign(cve_ent=lambda d: d.cve_ent.astype(int))


def municipios_ref() -> pd.DataFrame:
    return pd.read_csv(REFERENCIA / "geografia_municipios.csv", dtype=str, keep_default_na=False).assign(
        clave_geo=lambda d: d.clave_geo.astype(int))


def fuentes_ref() -> pd.DataFrame:
    return pd.read_csv(REFERENCIA / "FUENTES.csv")


def _leer_superficie(ruta) -> dict[str, tuple[float, str, int]]:
    ob = json.loads(ruta.read_text(encoding="utf-8"))["Series"][0]["OBSERVATIONS"]
    return {("00" if o["COBER_GEO"] == "0" else o["COBER_GEO"]): (float(o["OBS_VALUE"]), o["TIME_PERIOD"], k)
            for k, o in enumerate(ob) if o["OBS_VALUE"]}


def superficies(claves: list[int]) -> dict[str, tuple[float, str, str, int]]:
    """Área ('00', '15' o '15002') -> (km2, año, archivo crudo, posición). Vuelve a pedir un lote solo si le falta un municipio."""
    lotes = {"inegi/superficie_entidades.json": [f"{e:02d}" for e in range(33)]}
    for e in range(1, 33):
        ks = [f"{c:05d}" for c in sorted(claves) if c // 1000 == e]
        lotes |= {f"inegi/superficie_{e:02d}_{i // LOTE + 1}.json": ks[i:i + LOTE] for i in range(0, len(ks), LOTE)}
    pedir = [f for f, ks in lotes.items() if ultima_version(f) is None or set(ks) - set(_leer_superficie(ultima_version(f)))]
    if not pedir:
        return _juntar(lotes)
    base = load_config()["fuentes"]["inegi_api_base"]
    url = {f: f"{base}/INDICATOR/{SUPERFICIE}/es/{','.join(lotes[f])}/true/BISE/2.0/{token('INEGI_TOKEN')}?type=json" for f in pedir}
    with ThreadPoolExecutor(4) as ex:
        for f, b in zip(pedir, ex.map(lambda f: fetch(url[f]), pedir)):
            if not b.lstrip().startswith(b"{") or b"OBSERVATIONS" not in b:
                raise ValueError(f"INEGI no devolvió la superficie de {f}; vuelve a correr actualizar.py")
            download(url[f], f, "INEGI Banco de Indicadores (API)", contenido=b, overwrite=True, nota="Superficie continental (km2)")
    return _juntar(lotes)


def _juntar(lotes) -> dict[str, tuple[float, str, str, int]]:
    r = {}
    for f in lotes:
        p = ultima_version(f)
        r |= {k: (v, y, rel(p), i) for k, (v, y, i) in _leer_superficie(p).items()}
    return r


# ------------------------------------------------------------------------------------------------- Municipios nuevos
def leer_nuevos() -> dict[int, dict]:
    """Renglones de municipios_nuevos.xlsx. 'problema' dice qué falta; vacío = completo. Con el tipo de zona o el país vacíos y
    Franja Fronteriza = No el renglón está completo: así se declara que no pertenece a ninguna metrópoli."""
    from openpyxl import load_workbook

    if not NUEVOS.exists():
        return {}
    wb = load_workbook(NUEVOS, read_only=True, data_only=True)
    filas = list(wb.worksheets[0].iter_rows(min_row=4, max_col=len(COL_NUEVOS), values_only=True))
    wb.close()
    r = {}
    for f in filas:
        f = [str(x).strip() if x is not None else "" for x in (*f, *[None] * len(COL_NUEVOS))][:len(COL_NUEVOS)]
        try:
            c = int(float(f[0]))
        except ValueError:
            continue
        tipo, zona, franja, pais = f[3:]
        franja = {"si": "Sí", "sí": "Sí", "no": "No"}.get(franja.lower(), franja)
        paises = [p.strip() for p in pais.replace(",", ";").split(";") if p.strip()]
        problema = ("falta Franja Fronteriza (Sí o No)" if franja not in ("Sí", "No")
                    else f"tipo de zona no reconocido: {tipo}" if tipo and tipo not in TIPOS
                    else "falta el nombre de la zona" if tipo and not zona
                    else "falta el tipo de zona" if zona and not tipo
                    else "falta el país" if franja == "Sí" and not paises
                    else "hay país, pero Franja Fronteriza dice No" if franja == "No" and paises
                    else f"país no reconocido: {pais}" if set(paises) - set(PAISES) else "")
        r[c] = {"tipo_zona": tipo, "nombre_zona": zona, "paises": "; ".join(paises), "problema": problema}
    return r


def anotar_nuevos(filas: list[tuple[int, str, str]]) -> None:
    """Agrega a municipios_nuevos.xlsx los municipios que todavía no están. Nunca cambia lo que ya se escribió ahí."""
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    ya = leer_nuevos()
    filas = [f for f in filas if f[0] not in ya]
    if not filas:
        return
    if NUEVOS.exists():
        wb = load_workbook(NUEVOS)
        ws = wb.worksheets[0]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Municipios nuevos"
        ws["A1"] = "Municipios que INEGI agregó y que hay que clasificar a mano"
        ws["A1"].font = Font(name="Arial", size=13, bold=True)
        ws["A2"] = ("Llena de la columna D a la G, guarda, cierra y corre actualizar.py. Si no pertenece a una metrópoli, deja D y E vacías. "
                    "Franja Fronteriza siempre lleva Sí o No. Usa una fuente oficial.")
        for j, h in enumerate(COL_NUEVOS, 1):
            c = ws.cell(3, j, h)
            c.font, c.fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
            c.alignment = Alignment(wrap_text=True, horizontal="center")
        for col, op in (("D", TIPOS), ("F", ("Sí", "No"))):
            dv = DataValidation(type="list", formula1=f'"{",".join(op)}"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{col}4:{col}200")
        for col, w in zip("ABCDEFG", (11, 34, 22, 24, 44, 18, 30)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A4"
    r = max([3] + [x.row for x in ws["A"] if x.value is not None]) + 1
    for i, f in enumerate(filas, r):
        for j, v in enumerate(f, 1):
            ws.cell(i, j, v)
        ws.cell(i, 1).number_format = "00000"
    tmp = NUEVOS.with_name("~municipios_nuevos.tmp.xlsx")
    wb.save(tmp)
    try:
        shutil.copyfile(tmp, NUEVOS)
    except PermissionError:
        raise PermissionError(f"Cierra {NUEVOS.name} en Excel y vuelve a correr actualizar.py") from None
    finally:
        tmp.unlink(missing_ok=True)


def cambios_en_nuevos() -> list[str]:
    """Municipios de municipios_nuevos.xlsx cuyo contenido todavía no está en los libros (para que la revisión los rearme)."""
    from .nacional import load

    g = load("geo_mun.csv")
    if g is None:
        return []
    g = g.fillna("").set_index("clave_geo")
    base = set(municipios_ref().clave_geo)
    r = []
    for c, x in leer_nuevos().items():
        if c in g.index and c not in base and not x["problema"]:
            a = g.loc[c]
            if bool(a.revisar) or (a.tipo_zona, a.nombre_zona, a.paises) != (x["tipo_zona"], x["nombre_zona"], x["paises"]):
                r.append(f"municipios_nuevos.xlsx: se llenaron los datos de {a.municipio} ({c:05d})")
    return r


# ------------------------------------------------------------------------------------------------- Tablas
def geografia() -> pd.DataFrame:
    """Escribe geo_ent.csv y geo_mun.csv con su lineage. Los nombres de centros salen de turismo.csv."""
    from .nacional import ENTIDADES, _save, load, municipios

    mun, est, ref = municipios(), estados().set_index("cve_ent"), municipios_ref().set_index("clave_geo")
    faltan = mun[~mun.clave_geo.isin(ref.index)]
    anotar_nuevos([(int(m.clave_geo), m.nombre_oficial, m.estado) for m in faltan.itertuples()])
    manual = leer_nuevos() if len(faltan) else {}
    sup = superficies([int(c) for c in mun.clave_geo])

    def lin_sup(area, clave):
        v, y, f, k = sup[area]
        return {"columna": "superficie_km2", "clave": clave, "anio": None, "archivo_crudo": f,
                "ubicacion": f"Series[0].OBSERVATIONS[{k}] (COBER_GEO '{area}', año {y})"}

    # ---- estados
    rows, lin = [], []
    for e in range(33):
        a = f"{e:02d}"
        x = {"cve_ent": e, "superficie_km2": sup.get(a, (None,))[0], "municipios": None, "capital": "", "tipo_frontera": "", "paises": "",
             "region": ""}
        if a in sup:
            lin.append(lin_sup(a, e))
        if e:
            p = ultima_version(f"inegi/catalogo_municipios_{a}.json")
            x["municipios"] = int(json.loads(p.read_text(encoding="utf-8"))["numReg"])
            lin.append({"columna": "municipios", "clave": e, "anio": None, "archivo_crudo": rel(p), "ubicacion": "campo 'numReg'"})
            s = est.loc[e]
            x |= {"capital": s.capital, "tipo_frontera": s.tipo_frontera, "paises": s.paises_frontera, "region": s.region}
            fr = "fronteranorte" if s.tipo_frontera == "Norte" else f"colindancias_{a}" if s.tipo_frontera else ""
            for col, doc, donde in (("capital", "anuario", "p. 50, cuadro 1.11"), ("region", "regiones", "p. 32"),
                                    ("tipo_frontera", fr, "colindancias del estado"), ("paises", fr, "colindancias del estado")):
                if not doc:
                    continue
                lin.append({"columna": col, "clave": e, "anio": None, "archivo_crudo": f"referencia/{doc}",
                            "ubicacion": f"{donde}; referencia/geografia_estados.csv, entidad {a}"})
        rows.append(x)
    _save(pd.DataFrame(rows), "geo_ent.csv", lin)

    # ---- municipios
    centro: dict[int, list[str]] = {}
    t = load("turismo.csv")
    for x in t[t.nivel == "centro"].drop_duplicates(["nombre", "clave"]).sort_values("nombre").itertuples():
        centro.setdefault(int(x.clave), []).append(x.nombre)
    for n, cs in CENTRO_COMPARTIDO.items():
        if n in set(t.nombre):
            for c in cs:
                centro.setdefault(c, []).append(n)
    crudo_tur = pd.read_csv(_lineage()).query("archivo_procesado == 'turismo.csv'").archivo_crudo.iloc[0]
    rows, lin = [], []
    for m in mun.itertuples():
        c = int(m.clave_geo)
        a = f"{c:05d}"
        nuevo = c not in ref.index
        man = manual.get(c, {})
        revisar = nuevo and (not man or bool(man["problema"]))
        s = ref.loc[c] if not nuevo else None
        d = ((s.tipo_zona, s.nombre_zona, s.paises_frontera) if not nuevo else
             (RELLENAR,) * 3 if revisar else (man["tipo_zona"], man["nombre_zona"], man["paises"]))
        rows.append({"clave_geo": c, "municipio": m.nombre_oficial, "superficie_km2": sup.get(a, (None,))[0],
                     "region": est.loc[int(m.cve_ent)].region, "tipo_zona": d[0], "nombre_zona": d[1],
                     "franja": RELLENAR if revisar else "Sí" if d[2] else "No", "paises": d[2],
                     "centro": "; ".join(centro.get(c, [])), "revisar": revisar})
        if a in sup:
            lin.append(lin_sup(a, c))
        lin.append({"columna": "region", "clave": c, "anio": None, "archivo_crudo": "referencia/regiones",
                    "ubicacion": f"p. 32; referencia/geografia_estados.csv, entidad {a[:2]}"})
        if c in centro:
            lin.append({"columna": "centro", "clave": c, "anio": None, "archivo_crudo": crudo_tur,
                        "ubicacion": "5_1.xlsx, columna 'Centro Turístico'; asignación centro -> municipio en nacional.py y geografia.py"})
        pag = f"p. {s.pagina_metropolis} del PDF (metrópoli {s.clave_metropoli})" if not nuevo and s.clave_metropoli else "no está en la lista"
        doc = "fronterasur" if c // 1000 in (4, 7, 23, 27) else "fronteranorte"
        for col, f, u in (("tipo_zona", "metropolis", pag), ("nombre_zona", "metropolis", pag),
                          ("franja", doc, "lista de municipios"), ("paises", doc, "lista de municipios")):
            lin.append({"columna": col, "clave": c, "anio": None, "archivo_crudo": NUEVOS.name if nuevo else f"referencia/{f}",
                        "ubicacion": "renglón del municipio" if nuevo else f"{u}; referencia/geografia_municipios.csv, clave {a}"})
    if set(est.index) != {e for e in ENTIDADES if e}:
        raise ValueError("referencia/geografia_estados.csv no trae las 32 entidades")
    return _save(pd.DataFrame(rows), "geo_mun.csv", lin)


def _lineage():
    from .nacional import PN

    return PN / "lineage.csv"
