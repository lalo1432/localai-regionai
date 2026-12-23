"""Fuentes para LocalAI nacional (89 municipios) y RegionAI (32 entidades + Nacional, 2015-2025).

Pedido del responsable el 2026-12-07. Mismas reglas que el resto del proyecto: todo crudo pasa por
common.download() y queda en data/raw/ con URL, fecha y SHA256 en MANIFEST.csv; cada CSV procesado va a
data/processed/nacional/ con su lineage (archivo crudo, hoja/fila/columna o ruta JSON) en
data/processed/nacional/lineage.csv. Nada se estima ni se completa: si la fuente no trae el dato, queda vacío.

Fuentes verificadas el 2026-12-07 (detalle en el docstring de cada función):
  - CONAPO proyecciones municipales (archivo República mexicana) y estatales 2020-2070.
  - INEGI: PIBE base 2018 (2003-2025P), Censos Económicos 2024 por entidad, ILMM 2024-1T y 2025-1T, ENOE en el
    Banco de Indicadores (BISE), Exportaciones por Entidad Federativa (ETEF), Pobreza multidimensional 2016-2024.
  - CONAPO IMM 2020; CONEVAL pobreza municipal 2020.
  - Banxico SIE: FIX SF43718, remesas por entidad y municipio (cuadro CE166) y total nacional SE27803.
  - SECTUR DataTur: Compendio Estadístico 2025 (5_1 centros turísticos, 6_2 entidades).
  - Secretaría de Economía: IED por entidad (aceptada por el responsable el 2026-12-07; el portal bloquea descargas que no
    sean de navegador, así que el archivo se registra a mano con common.register()).
"""
from __future__ import annotations

import html
import io
import json
import re
import zipfile
from pathlib import Path

import pandas as pd

from .common import PROCESSED, RAW, download, load_config, rel as _rel, token, ultima_version
from . import ediciones
from .sources.pendientes import CONAPO_ENT_URL, IMM_URL, PIBE_ZIP_URL, _norm

PN = PROCESSED / "nacional"
LIN = ["archivo_procesado", "columna", "clave", "anio", "archivo_crudo", "ubicacion"]

# Entidades: clave INEGI, nombre para las bases (RegionAI/LocalAI), abreviatura de los archivos del CE 2024.
ENTIDADES = {
    0: ("Nacional", None), 1: ("Aguascalientes", "ags"), 2: ("Baja California", "bc"),
    3: ("Baja California Sur", "bcs"), 4: ("Campeche", "camp"), 5: ("Coahuila", "coah"), 6: ("Colima", "col"),
    7: ("Chiapas", "chis"), 8: ("Chihuahua", "chih"), 9: ("Ciudad de México", "cdmx"), 10: ("Durango", "dgo"),
    11: ("Guanajuato", "gto"), 12: ("Guerrero", "gro"), 13: ("Hidalgo", "hgo"), 14: ("Jalisco", "jal"),
    15: ("Estado de México", "mex"), 16: ("Michoacán", "mich"), 17: ("Morelos", "mor"), 18: ("Nayarit", "nay"),
    19: ("Nuevo León", "nl"), 20: ("Oaxaca", "oax"), 21: ("Puebla", "pue"), 22: ("Querétaro", "qro"),
    23: ("Quintana Roo", "qroo"), 24: ("San Luis Potosí", "slp"), 25: ("Sinaloa", "sin"), 26: ("Sonora", "son"),
    27: ("Tabasco", "tab"), 28: ("Tamaulipas", "tamps"), 29: ("Tlaxcala", "tlax"), 30: ("Veracruz", "ver"),
    31: ("Yucatán", "yuc"), 32: ("Zacatecas", "zac"),
}
# Nombres oficiales largos que usan algunas fuentes -> clave
_ALIAS = {"estados unidos mexicanos": 0, "mexico": 15, "coahuila de zaragoza": 5, "michoacan de ocampo": 16,
          "veracruz de ignacio de la llave": 30, "total general": 0}


def cve_ent(nombre: str) -> int:
    n = _norm(nombre)
    if n in _ALIAS:
        return _ALIAS[n]
    for k, (nom, _) in ENTIDADES.items():
        if _norm(nom) == n:
            return k
    raise ValueError(f"Entidad no reconocida: {nombre!r}")


def municipios() -> pd.DataFrame:
    m = pd.DataFrame(load_config()["nacional"]["municipios"], columns=["clave_geo", "municipio", "estado"])
    m["cve_ent"] = m.clave_geo // 1000
    bad = m[[ENTIDADES[e][0] != s for e, s in zip(m.cve_ent, m.estado)]]
    if len(bad):
        raise ValueError(f"config.nacional.municipios: estado no coincide con la clave: {bad.values.tolist()}")
    return m


def _save(df: pd.DataFrame, name: str, lin: list[dict]) -> pd.DataFrame:
    PN.mkdir(parents=True, exist_ok=True)
    df.to_csv(PN / name, index=False, encoding="utf-8")
    p = PN / "lineage.csv"
    new = pd.DataFrame(lin, columns=LIN[1:])
    new.insert(0, "archivo_procesado", name)
    if p.exists():
        old = pd.read_csv(p)
        new = pd.concat([old[old.archivo_procesado != name], new], ignore_index=True)
    new.to_csv(p, index=False, encoding="utf-8")
    return df


def load(name: str) -> pd.DataFrame | None:
    p = PN / name
    return pd.read_csv(p) if p.exists() else None


# --------------------------------------------------------------------------------------------- catálogo nacional
def catalogo_nacional() -> dict[int, tuple[str, str]]:
    """Clave INEGI de 5 dígitos -> (nombre oficial del municipio, entidad), de la hoja 'IMM_2020' de CONAPO
    (columnas CVE_MUN, NOM_MUN, NOM_ENT). Sirve para validar por nombre las claves de config y para empatar
    fuentes que no traen clave (Banxico)."""
    from openpyxl import load_workbook

    p = download(IMM_URL, "conapo/IMM_2020.xlsx", "CONAPO, Índice de marginación por municipio 2020",
                 nota="https://www.gob.mx/conapo/documentos/indices-de-marginacion-2020-284372")
    ws = load_workbook(p, read_only=True, data_only=True)["IMM_2020"]
    ws.reset_dimensions()
    filas = list(ws.iter_rows(values_only=True))
    h = list(filas[0])
    ic, im, ie = h.index("CVE_MUN"), h.index("NOM_MUN"), h.index("NOM_ENT")
    return {int(r[ic]): (r[im], r[ie]) for r in filas[1:] if r[ic] is not None}


# Claves cuyo nombre en la base no es el nombre oficial (se documenta la razón).
NOMBRE_BASE_DISTINTO = {
    23008: "Solidaridad (la base lo llama 'Playa del Carmen', que es su cabecera municipal)",
    23005: "Benito Juárez (la base agrega '(Cancun)', su cabecera)",
}


def validar_claves() -> list[str]:
    """Empata por nombre cada clave de config.nacional.municipios contra el catálogo oficial. Devuelve notas."""
    cat = catalogo_nacional()
    notas, malos = [], []
    for r in municipios().itertuples():
        of = cat.get(r.clave_geo)
        if of is None:
            malos.append(f"{r.clave_geo} no existe en el catálogo")
            continue
        base = re.sub(r"(,? municipio d[ea].*$|^municipio de )", "", r.municipio, flags=re.I)
        base = re.sub(r"\s+(EM|SIN|TAMPS|NL|QR|SON|CAM|GTO|TAB|CHIH|VER|QRO|DGO|JAL|ZAC|BCS|BC|MICH|COAH|PUE|MOR|SLP|NAY)\b.*$",
                      "", base.split(",")[0]).strip()
        a, b = _norm(base), _norm(of[0])
        if r.clave_geo in NOMBRE_BASE_DISTINTO:
            notas.append(f"{r.clave_geo}: {NOMBRE_BASE_DISTINTO[r.clave_geo]}")
        elif not (a == b or b.startswith(a + " ") or a.startswith(b)):
            malos.append(f"{r.clave_geo} base={r.municipio!r} oficial={of[0]!r}")
        if _norm(of[1]) != _norm(r.estado) and not (r.cve_ent == 15 and _norm(of[1]) == "mexico") \
                and not _norm(of[1]).startswith(_norm(r.estado)):
            malos.append(f"{r.clave_geo} estado base={r.estado!r} oficial={of[1]!r}")
    if malos:
        raise ValueError("Claves de municipio que no empatan por nombre: " + "; ".join(malos))
    return notas


# --------------------------------------------------------------------------------------------- población
def pob_ent() -> pd.DataFrame:
    """CONAPO, Conciliación Demográfica 1950-2019 y Proyecciones 2020-2070, población a mitad de año.
    Crudo conapo/ConDem50a19_ProyPob20a70.zip, archivo 0_Pob_Mitad_1950_2070.xlsx (columnas AÑO, CVE_GEO, EDAD,
    SEXO, POBLACION; CVE_GEO 0 = República Mexicana). Población = suma de POBLACION de todas las edades y sexos.
    Control: la suma de las 32 entidades debe igualar CVE_GEO 0."""
    anios = load_config()["nacional"]["anios_regionai"]
    rel = "conapo/ConDem50a19_ProyPob20a70.zip"
    p = download(CONAPO_ENT_URL, rel, "CONAPO, Conciliación Demográfica 1950-2019 y Proyecciones 2020-2070 (entidades)",
                 nota="https://www.gob.mx/conapo/documentos/bases-de-datos-de-la-conciliacion-demografica-1950-a-2019-y-proyecciones-de-la-poblacion-de-mexico-2020-a-2070")
    rel = _rel(p)
    miembro = "ConDem50a19_ProyPob20a70/0_Pob_Mitad_1950_2070.xlsx"
    e = pd.read_excel(io.BytesIO(zipfile.ZipFile(p).read(miembro)))
    e["fila"] = e.index + 2
    e = e[e["AÑO"].isin(anios)]
    g = e.groupby(["CVE_GEO", "AÑO"]).agg(poblacion=("POBLACION", "sum"), n=("fila", "size"),
                                           f0=("fila", "min"), f1=("fila", "max"))
    s = g.poblacion.unstack()
    if not (s.loc[1:32].sum() == s.loc[0]).all():
        raise ValueError("CONAPO: la suma de las entidades no iguala el total nacional")
    rows, lin = [], []
    for (c, y), r in g.iterrows():
        rows.append({"cve_ent": int(c), "anio": int(y), "poblacion": int(r.poblacion)})
        lin.append({"columna": "poblacion", "clave": int(c), "anio": int(y), "archivo_crudo": rel,
                    "ubicacion": f"{miembro}: suma de POBLACION (col. G) de {r.n} filas con CVE_GEO={c}, AÑO={y} "
                                 f"(todas las edades y ambos sexos), filas {r.f0}-{r.f1}"})
    return _save(pd.DataFrame(rows), "pob_ent.csv", lin)


CONAPO_RM_URL = "https://conapo.segob.gob.mx/work/models/CONAPO/pry23/DBMun/00_Republica_mexicana.zip"


def pob_mun() -> pd.DataFrame:
    """CONAPO, Reconstrucción y proyecciones de la población de los municipios 1990-2040 (publicado 2024-05-09),
    archivo de la República mexicana (enlace '00_Republica_mexicana' del PDF BD_municipales_portada_regiones_FINAL.pdf).
    00_Republica_mexicana/2_Gran_Gedad_00_RM.xlsx: población del municipio = POB_TOTAL (col. K) HOMBRES + MUJERES.
    Control: para el Estado de México debe dar lo mismo que el archivo estatal 15_Mexico.zip ya usado."""
    cfg = load_config()
    anios = cfg["anios"]["poblacion"]
    mun = municipios()
    rel = "conapo/00_Republica_mexicana.zip"
    p = download(CONAPO_RM_URL, rel, "CONAPO, Reconstrucción y proyecciones de la población de los municipios 1990-2040",
                 nota="enlace 'República mexicana' del PDF BD_municipales_portada_regiones_FINAL.pdf (gob.mx/conapo)")
    rel = _rel(p)
    miembro = "00_Republica_mexicana/2_Gran_Gedad_00_RM.xlsx"
    d = pd.read_excel(io.BytesIO(zipfile.ZipFile(p).read(miembro)))
    d["fila"] = d.index + 2
    d = d[d.CLAVE.isin(mun.clave_geo) & d["AÑO"].isin(anios)]
    g = d.groupby(["CLAVE", "AÑO"]).agg(poblacion=("POB_TOTAL", "sum"), n=("SEXO", "size"), nom=("NOM_MUN", "first"),
                                        filas=("fila", lambda s: " + ".join(str(x) for x in sorted(s))))
    if (g.n != 2).any() or g.index.get_level_values(0).nunique() != len(mun):
        raise ValueError("CONAPO RM: faltan municipios o no tienen HOMBRES + MUJERES")
    prev = PROCESSED / "poblacion.csv"
    if prev.exists():
        old = pd.read_csv(prev).set_index(["clave_geo", "anio"]).poblacion
        for k in old.index:
            if k in g.index and g.loc[k, "poblacion"] != old[k]:
                raise ValueError(f"CONAPO RM vs 15_Mexico distinto en {k}")
    rows, lin = [], []
    for (c, y), r in g.iterrows():
        rows.append({"clave_geo": int(c), "anio": int(y), "poblacion": int(r.poblacion)})
        lin.append({"columna": "poblacion", "clave": int(c), "anio": int(y), "archivo_crudo": rel,
                    "ubicacion": f"{miembro}, hoja 'Sheet 1', filas {r.filas} (HOMBRES + MUJERES, '{r.nom}'), col. K 'POB_TOTAL'"})
    return _save(pd.DataFrame(rows), "pob_mun.csv", lin)


# --------------------------------------------------------------------------------------------- PIBE
def pibe_ent() -> pd.DataFrame:
    """INEGI PIBE base 2018 (publicado 2026-12-07; 2024 revisado, 2025 preliminar). PIBE_2.xlsx, hoja 'Tabulado':
    bloques "Millones de pesos a precios de 2018" y "Millones de pesos", concepto aPIBPM; filas de 'Estados Unidos
    Mexicanos' y las 32 entidades (se identifican por nombre). Años 2014-2025 (2014 solo para el crecimiento 2015).
    Control: la variación real calculada debe igualar el bloque 'Variación porcentual anual en valores constantes'."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    anios = [2014] + load_config()["nacional"]["anios_regionai"]
    rel = "inegi/tabulados_PIBE.zip"
    p = download(PIBE_ZIP_URL, rel, "INEGI, PIBE base 2018, tabulados predefinidos",
                 nota="'Todos en formato zip' (2003-2025) en https://www.inegi.org.mx/programas/pibent/2018/#tabulados")
    rel = _rel(p)
    ws = load_workbook(io.BytesIO(zipfile.ZipFile(p).read("PIBE_2.xlsx")), data_only=True)["Tabulado"]
    col = {int(str(c.value).rstrip("RP")): c.column for c in ws[5] if str(c.value or "").rstrip("RP").isdigit()}
    bloques = {"pibe_constantes_2018": "Millones de pesos a precios de 2018", "pibe_corrientes": "Millones de pesos",
               "_var": "Variación porcentual anual en valores constantes"}
    filas: dict[str, dict[int, int]] = {}
    for k, b in bloques.items():
        ini = next(r for r in range(6, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == b)
        out = {}
        for r in range(ini + 2, ini + 2 + 33):
            out[cve_ent(str(ws.cell(r, 1).value).strip())] = r
        if sorted(out) != list(range(33)):
            raise ValueError(f"PIBE_2: bloque {b!r} incompleto")
        filas[k] = out
    rows, lin = [], []
    for c in range(33):
        for y in anios:
            row = {"cve_ent": c, "anio": y}
            for campo in ("pibe_corrientes", "pibe_constantes_2018"):
                r = filas[campo][c]
                v = ws.cell(r, col[y]).value
                if not isinstance(v, (int, float)):
                    raise ValueError(f"PIBE_2 {L(col[y])}{r}: {v!r}")
                row[campo] = float(v)
                lin.append({"columna": campo, "clave": c, "anio": y, "archivo_crudo": rel,
                            "ubicacion": f"PIBE_2.xlsx, hoja 'Tabulado', fila {r} ('{str(ws.cell(r, 1).value).strip()}', "
                                         f"bloque '{bloques[campo]}'), columna {L(col[y])} ('{ws.cell(5, col[y]).value}')"})
            rows.append(row)
    df = pd.DataFrame(rows)
    for c in range(33):
        s = df[df.cve_ent == c].set_index("anio").pibe_constantes_2018
        for y in anios[1:]:
            pub = ws.cell(filas["_var"][c], col[y]).value
            if abs(100 * (s[y] / s[y - 1] - 1) - pub) > 1e-6:
                raise ValueError(f"PIBE {c} {y}: variación real no cuadra con la publicada")
    return _save(df, "pibe_ent.csv", lin)


# --------------------------------------------------------------------------------------------- Censos Económicos
CE_BASE = "https://www.inegi.org.mx/contenidos/programas/ce/2024/datosabiertos/"


def ce_mun() -> pd.DataFrame:
    """INEGI, Censos Económicos 2024 (referencia 2023), datos abiertos por entidad
    (CE_BASE + conjunto_de_datos_ce_{abrev}_2024_csv.zip, miembro conjunto_de_datos/tr_ce_{abrev}_2024.csv).
    Fila por municipio: E04 = municipio, CODIGO='TOTAL DE SECTOR', ID_ESTRATO vacío; columnas A131A (VACB, millones
    de pesos) y UE. Total estatal: misma fila con E04 vacío. Se guarda también la suma de TODOS los municipios del
    estado para validar que reproduce el total estatal publicado. Vacío = confidencial, nunca se vuelve cero."""
    mun = municipios()
    rows, est, lin = [], [], []
    for e in sorted(mun.cve_ent.unique()):
        ab = ENTIDADES[e][1]
        f = f"conjunto_de_datos_ce_{ab}_2024_csv.zip"
        rel = f"inegi/{f}"
        p = download(CE_BASE + f, rel, "INEGI, Censos Económicos 2024, datos abiertos",
                     nota="https://www.inegi.org.mx/programas/ce/2024/#datos_abiertos")
        rel = _rel(p)
        z = zipfile.ZipFile(p)
        miembro = next(n for n in z.namelist() if n.startswith("conjunto_de_datos/") and n.endswith(".csv"))
        d = pd.read_csv(io.BytesIO(z.read(miembro)), dtype=str, keep_default_na=False,
                        usecols=["E03", "E04", "ID_ESTRATO", "CODIGO", "UE", "A131A"])
        d["fila_csv"] = d.index + 2
        t = d[(d.CODIGO.str.strip() == "TOTAL DE SECTOR") & (d.ID_ESTRATO.str.strip() == "")
              & (d.E03.str.strip().astype(int) == e)]
        te, tm = t[t.E04.str.strip() == ""], t[t.E04.str.strip() != ""]
        if len(te) != 1 or tm.E04.duplicated().any():
            raise ValueError(f"CE 2024 {ab}: filas de total inesperadas")
        num = lambda s: float(s) if s.strip() else None  # noqa: E731
        r0 = te.iloc[0]
        est.append({"cve_ent": e, "vacb_2023": num(r0.A131A), "ue_2023": num(r0.UE),
                    "vacb_suma_mun": sum(num(x) or 0 for x in tm.A131A), "ue_suma_mun": sum(num(x) or 0 for x in tm.UE),
                    "n_mun": len(tm), "mun_confidenciales": int((tm.A131A.str.strip() == "").sum())})
        for campo, cc in (("vacb_2023", "A131A"), ("ue_2023", "UE")):
            lin.append({"columna": f"estatal_{campo}", "clave": e, "anio": None, "archivo_crudo": rel,
                        "ubicacion": f"{miembro}, fila {r0.fila_csv} (E04 vacío = total estatal, CODIGO='TOTAL DE SECTOR', "
                                     f"ID_ESTRATO vacío), columna '{cc}'"})
        for r in tm.itertuples():
            clave = e * 1000 + int(r.E04)
            if clave not in set(mun.clave_geo):
                continue
            rows.append({"clave_geo": clave, "vacb_2023": num(r.A131A), "ue_2023": num(r.UE)})
            for campo, cc in (("vacb_2023", "A131A"), ("ue_2023", "UE")):
                lin.append({"columna": campo, "clave": clave, "anio": None, "archivo_crudo": rel,
                            "ubicacion": f"{miembro}, fila {r.fila_csv} (E04='{r.E04}', CODIGO='TOTAL DE SECTOR', "
                                         f"ID_ESTRATO vacío), columna '{cc}'"})
    df = pd.DataFrame(rows).sort_values("clave_geo")
    if len(df) != len(mun):
        raise ValueError(f"CE 2024: faltan municipios: {sorted(set(mun.clave_geo) - set(df.clave_geo))}")
    _save(pd.DataFrame(est), "ce_ent.csv", [x for x in lin if x["columna"].startswith("estatal_")])
    return _save(df, "ce_mun.csv", [x for x in lin if not x["columna"].startswith("estatal_")])


# --------------------------------------------------------------------------------------------- ILMM, IMM, CONEVAL
def ilmm_archivos() -> dict[int, str]:
    """Año -> nombre del ZIP del ILMM (edición del 1er trimestre) para cada año de config.nacional.anios_local."""
    ed = ediciones.cargar()["ilmm"]
    out = {}
    for y in load_config()["nacional"]["anios_local"]:
        if str(y) not in ed:
            raise NotImplementedError(f"ILMM: no hay edición 1er trimestre {y} publicada (o falta correr la revisión)")
        out[y] = ed[str(y)].rsplit("/", 1)[1]
    return out


def ilmm_mun() -> pd.DataFrame:
    """INEGI, Indicadores Laborales para los Municipios de México (ILMM), ediciones primer trimestre 2024 y 2025
    (https://www.inegi.org.mx/programas/ilmm/#datos_abiertos; la de 2024 sigue en el mismo directorio). Columna
    'Tasa de Desocupación 2024/2025' = 100 - ocupados (% de la PEA) y 'Tasa de Informalidad' = informales (% de los
    ocupados), est=1 (Valor). El archivo 2024 usa columnas ent/mun sin ceros; el de 2025, cve_ent/cve_mun con ceros."""
    mun = municipios()
    rows, lin = [], []
    for anio, f in ilmm_archivos().items():
        p = download(ediciones.ILMM_BASE + f, f"inegi/{f}",
                     "INEGI, Indicadores Laborales para los Municipios de México (ILMM)",
                     nota=f"edición primer trimestre {anio}, https://www.inegi.org.mx/programas/ilmm/#datos_abiertos")
        rel = _rel(p)
        z = zipfile.ZipFile(p)
        miembro = next(n for n in z.namelist() if n.startswith("conjunto_de_datos/") and n.endswith(".csv"))
        d = pd.read_csv(io.BytesIO(z.read(miembro)), dtype=str, encoding="utf-8-sig", keep_default_na=False)
        d["fila_csv"] = d.index + 2
        ce, cm = ("cve_ent", "cve_mun") if "cve_ent" in d.columns else ("ent", "mun")
        d["clave"] = d[ce].astype(int) * 1000 + d[cm].astype(int)
        v = d[(d.est == "1") & d.clave.isin(mun.clave_geo)].set_index("clave")
        if len(v) != len(mun) or (v[["ocupados", "informales"]] == "").any().any():
            raise ValueError(f"ILMM {anio}: faltan municipios")
        for c, r in v.iterrows():
            rows.append({"clave_geo": c, "anio": anio, "tasa_desocupacion": round(100 - float(r.ocupados), 3),
                         "tasa_informalidad": float(r.informales)})
            for campo, col in (("tasa_desocupacion", "ocupados"), ("tasa_informalidad", "informales")):
                lin.append({"columna": campo, "clave": c, "anio": anio, "archivo_crudo": rel,
                            "ubicacion": f"{miembro}, fila {r.fila_csv} ({ce}={r[ce]}, {cm}={r[cm]}, est=1 Valor), "
                                         f"columna '{col}'" + (" (100 - valor)" if col == "ocupados" else "")})
    return _save(pd.DataFrame(rows).sort_values(["clave_geo", "anio"]), "ilmm_mun.csv", lin)


def marg_pobreza_mun() -> pd.DataFrame:
    """Grado de marginación 2020 (CONAPO IMM_2020.xlsx, hoja 'IMM_2020', columna GM_2020) y % de población en
    pobreza 2020 (CONEVAL, Concentrado municipal, grupo 'Pobreza' > 'Porcentaje 2020'), ambos nacionales con clave
    INEGI de 5 dígitos. Misma lectura que sources.pendientes.marginacion/pobreza, sin filtrar por estado."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    mun = set(municipios().clave_geo)
    rows, lin = {}, []
    pi = download(IMM_URL, "conapo/IMM_2020.xlsx", "CONAPO, Índice de marginación por municipio 2020")
    rel = _rel(pi)
    ws = load_workbook(pi, read_only=True, data_only=True)["IMM_2020"]
    ws.reset_dimensions()
    f = list(ws.iter_rows(values_only=True))
    ic, ig = f[0].index("CVE_MUN"), f[0].index("GM_2020")
    for r, row in enumerate(f[1:], 2):
        if row[ic] is not None and int(row[ic]) in mun:
            c = int(row[ic])
            rows.setdefault(c, {"clave_geo": c})["grado_marginacion"] = row[ig]
            lin.append({"columna": "grado_marginacion", "clave": c, "anio": 2020, "archivo_crudo": rel,
                        "ubicacion": f"hoja 'IMM_2020', fila {r} (CVE_MUN='{row[ic]}'), columna {L(ig + 1)} 'GM_2020'"})
    rel = "coneval/Concentrado_indicadores_de_pobreza_2020.zip"
    p = download(load_config()["fuentes"]["coneval_pobreza_2020_zip"], rel, "CONEVAL, Medición de la pobreza municipal 2020")
    rel = _rel(p)
    m = "Concentrado_indicadores_de_pobreza_2020.xlsx"
    ws = load_workbook(io.BytesIO(zipfile.ZipFile(p).read(m)), read_only=True, data_only=True)["Concentrado municipal"]
    ws.reset_dimensions()
    f = {i: r for i, r in enumerate(ws.iter_rows(values_only=True), 1)}
    h5, h6 = f[5], f[6]
    ini = h5.index("Pobreza")
    fin = next(j for j in range(ini + 1, len(h5)) if h5[j] is not None)
    if str(h5[fin]).strip() != "Pobreza extrema":
        raise ValueError("CONEVAL: estructura inesperada")
    col = next(j for j in range(ini, fin) if str(h6[j]).replace("\n", " ").strip() == "Porcentaje 2020")
    icm = h5.index("Clave de municipio")
    for r, row in f.items():
        if r >= 7 and row[icm] is not None and str(row[icm]).isdigit() and int(row[icm]) in mun:
            c = int(row[icm])
            v = row[col]
            rows.setdefault(c, {"clave_geo": c})["pobreza_pct"] = float(v) if isinstance(v, (int, float)) else None
            lin.append({"columna": "pobreza_pct", "clave": c, "anio": 2020, "archivo_crudo": rel,
                        "ubicacion": f"{m}, hoja 'Concentrado municipal', fila {r} (clave '{row[icm]}'), columna "
                                     f"{L(col + 1)} ('Pobreza' > 'Porcentaje 2020')"})
    df = pd.DataFrame(rows.values()).sort_values("clave_geo")
    if len(df) != len(mun) or df.isna().any().any():
        raise ValueError("IMM/CONEVAL: faltan municipios")
    return _save(df, "marg_pobreza_mun.csv", lin)


# --------------------------------------------------------------------------------------------- Banxico
BMX = "https://www.banxico.org.mx/SieAPIRest/service/v1/series/"


_BMX_REL: dict[str, str] = {}   # nombre lógico -> versión vigente del crudo (para lineage)


def _bmx(ruta: str, nombre: str, nota: str) -> list[dict]:
    p = download(BMX + ruta, f"banxico/{nombre}.json", "Banxico SIE API",
                 headers={"Bmx-Token": token("BANXICO_TOKEN"), "Accept": "application/json"}, nota=nota)
    _BMX_REL[nombre] = _rel(p)
    return json.loads(p.read_text(encoding="utf-8"))["bmx"]["series"]


def fix() -> pd.DataFrame:
    """Banxico, tipo de cambio promedio anual = media simple de las observaciones de la serie config.nacional.tc_serie
    (sin N/E), 2015-2025. SF60653 'Tipo de cambio para solventar obligaciones denominadas en moneda extranjera, fecha
    de liquidación' trae un dato por día natural (365/366); su media reproduce exactamente la base RegionAI
    2015-2024. Crudos banxico/{serie}_{año}.json."""
    sid = load_config()["nacional"]["tc_serie"]
    rows, lin = [], []
    for y in load_config()["nacional"]["anios_regionai"]:
        s = _bmx(f"{sid}/datos/{y}-01-01/{y}-12-31", f"{sid}_{y}", f"serie {sid} {y}-01-01..{y}-12-31")[0]
        obs = [d for d in s["datos"] if d["dato"] not in ("N/E", "")]
        vals = [float(d["dato"].replace(",", "")) for d in obs]
        if len(vals) < 240:
            raise ValueError(f"{sid} {y}: año incompleto")
        rows.append({"anio": y, "tipo_cambio": sum(vals) / len(vals), "n_obs": len(vals), "serie": sid})
        lin.append({"columna": "tipo_cambio", "clave": None, "anio": y, "archivo_crudo": _BMX_REL[f"{sid}_{y}"],
                    "ubicacion": f"bmx.series[0].datos ({sid}): media simple de {len(vals)} observaciones del "
                                 f"{obs[0]['fecha']} al {obs[-1]['fecha']}"})
    return _save(pd.DataFrame(rows), "tipo_cambio.csv", lin)


def _ce166() -> dict[str, list[tuple[str, str, str]]]:
    """Índice del cuadro CE166 (HTML ya descargado por sources.banxico): nodo -> [(nodo, idSerie, nombre)]."""
    from .sources.banxico import CE166_URL

    p = download(CE166_URL, "banxico/CE166_cuadro.html", "Banxico SIE, cuadro CE166")
    _BMX_REL["CE166_cuadro"] = _rel(p)
    t = p.read_text(encoding="utf-8", errors="replace")
    ini = [(m.group(1), m.start()) for m in re.finditer(r'<tr id="(nodo_[\d_]+)"', t)]
    out = []
    for i, (nodo, a) in enumerate(ini):
        fila = t[a:ini[i + 1][1] if i + 1 < len(ini) else len(t)]
        sid = re.search(r"h\('(SE\d+)'", fila)
        nom = re.search(r"Mostrar metadatos de la serie\s+(.*?)</span>", fila, re.S)
        if sid and nom:
            out.append((nodo, sid.group(1), html.unescape(nom.group(1)).strip()))
    return out


def _sumas_trim(series: list[dict], anios: list[int]) -> dict[str, dict[int, tuple[float | None, str]]]:
    out = {}
    for s in series:
        obs = {d["fecha"]: d["dato"] for d in s.get("datos", [])}
        out[s["idSerie"]] = {}
        for y in anios:
            v = [obs.get(f"{q}/{y}") for q in ("01/01", "01/04", "01/07", "01/10")]
            if any(x in (None, "", "N/E") for x in v):
                out[s["idSerie"]][y] = (None, f"faltan trimestres {v}")
            else:
                out[s["idSerie"]][y] = (sum(float(x.replace(",", "")) for x in v), " + ".join(v))
    return out


# Municipios de la lista sin serie propia en CE166 (quedan vacíos y se reportan).
SIN_SERIE_BANXICO = {
    23010: "Bacalar: CE166 presenta Quintana Roo con 9 municipios (sin Bacalar ni Puerto Morelos, creados en 2011 y "
           "2015); sus remesas quedan en Othón P. Blanco o en 'No identificado'. Celda vacía.",
}


def remesas() -> pd.DataFrame:
    """Banxico SIE, cuadro CE166 'Ingresos por remesas, distribución por municipio' (trimestral, millones de USD,
    cifras preliminares sujetas a revisión). Remesas del año = suma de los 4 trimestres (fechas 01/01, 01/04, 01/07,
    01/10); si falta uno, vacío.
      - Entidades: renglones nodo_1_k del HTML (SE29670 Aguascalientes ... SE29701 Zacatecas), 2015-2025.
      - Nacional: SE27803 'Remesas Familiares Total', mensual, suma de 12 meses (no está en CE166).
      - Municipios (89): renglones hijos del estado; nombre Banxico -> clave INEGI empatando contra el catálogo
        oficial del estado (exacto sin acentos o prefijo único). 2024 y 2025.
    Se exige en metadatos periodicidad Trimestral y unidad 'Millones de Dólares'. Control: suma de las entidades vs
    SE27803 (diferencia esperada pequeña por remesas no asignadas)."""
    cfg = load_config()
    anios_r = cfg["nacional"]["anios_regionai"]
    anios_l = cfg["nacional"]["anios_local"]
    nodos = _ce166()
    estados = {n: (sid, nom) for n, sid, nom in nodos if re.fullmatch(r"nodo_1_\d+", n)}
    ent_sid = {cve_ent(nom): sid for _, (sid, nom) in estados.items()}
    if sorted(ent_sid) != list(range(1, 33)):
        raise ValueError("CE166: no se identificaron las 32 entidades")
    cat = catalogo_nacional()
    mun = municipios()
    nodo_de = {v[0]: k for k, v in estados.items()}
    mun_sid = {}
    for e in sorted(mun.cve_ent.unique()):
        hijos = [(n, sid, nom) for n, sid, nom in nodos if n.startswith(nodo_de[ent_sid[e]] + "_")]
        cat_e = {k: v[0] for k, v in cat.items() if k // 1000 == e}
        for n, sid, nom in hijos:
            nn = re.sub(r"^gral ", "general ", _norm(nom))   # Banxico abrevia "Gral. Escobedo"
            ex = [k for k, v in cat_e.items() if _norm(v) == nn]
            pre = [k for k, v in cat_e.items() if _norm(v).startswith(nn + " ")]
            k = ex[0] if len(ex) == 1 else (pre[0] if len(pre) == 1 and not ex else None)
            if k in set(mun.clave_geo):
                if k in mun_sid:
                    raise ValueError(f"CE166: clave {k} empata con dos series")
                mun_sid[k] = (sid, nom)
    falt = sorted(set(mun.clave_geo) - set(mun_sid) - set(SIN_SERIE_BANXICO))
    if falt:
        raise ValueError(f"CE166: municipios sin serie: {falt}")

    def lotes(ids):
        return [ids[i:i + 10] for i in range(0, len(ids), 10)]

    # metadatos
    ids_m = [mun_sid[k][0] for k in sorted(mun_sid)]
    meta = {}
    for n, l in enumerate(lotes(list(ent_sid.values())) + lotes(ids_m), 1):
        for s in _bmx(",".join(l), f"CE166_nac_metadatos_{n}", f"metadatos CE166, lote {n}"):
            meta[s["idSerie"]] = s
    for sid in list(ent_sid.values()) + ids_m:
        m = meta.get(sid)
        if not m or m["periodicidad"] != "Trimestral" or m["unidad"] != "Millones de Dólares":
            raise ValueError(f"CE166 {sid}: metadatos inesperados {m}")
    for k, (sid, nom) in mun_sid.items():
        if not _norm(meta[sid]["titulo"]).endswith(" " + _norm(nom)):
            raise ValueError(f"CE166 {sid}: título {meta[sid]['titulo']!r} no termina en {nom!r}")

    rows, lin = [], []
    # entidades
    sums, ubic = {}, {}
    for n, l in enumerate(lotes(list(ent_sid.values())), 1):
        crudo = f"CE166_ent_{anios_r[0]}_{anios_r[-1]}_{n}"
        ss = _bmx(f"{','.join(l)}/datos/{anios_r[0]}-01-01/{anios_r[-1]}-12-31", crudo, f"datos CE166 entidades, lote {n}")
        sums.update(_sumas_trim(ss, anios_r))
        for k, s in enumerate(ss):
            ubic[s["idSerie"]] = (_BMX_REL[crudo], k)
    for e, sid in ent_sid.items():
        for y in anios_r:
            v, det = sums[sid][y]
            rows.append({"nivel": "ent", "clave": e, "anio": y, "remesas_usd_mill": v})
            lin.append({"columna": "remesas_usd_mill", "clave": e, "anio": y, "archivo_crudo": ubic[sid][0],
                        "ubicacion": f"bmx.series[{ubic[sid][1]}] (idSerie={sid}, '{meta[sid]['titulo'].strip()[:60]}'): "
                                     f"suma de los 4 trimestres de {y} = {det}"})
    # nacional SE27803 mensual
    crudo = f"SE27803_{anios_r[0]}_{anios_r[-1]}"
    s = _bmx(f"SE27803/datos/{anios_r[0]}-01-01/{anios_r[-1]}-12-31", crudo, "Remesas familiares total, mensual")[0]
    obs = {d["fecha"]: d["dato"] for d in s["datos"]}
    for y in anios_r:
        v = [obs.get(f"01/{m:02d}/{y}") for m in range(1, 13)]
        ok = not any(x in (None, "", "N/E") for x in v)
        tot = sum(float(x.replace(",", "")) for x in v) if ok else None
        rows.append({"nivel": "ent", "clave": 0, "anio": y, "remesas_usd_mill": tot})
        lin.append({"columna": "remesas_usd_mill", "clave": 0, "anio": y, "archivo_crudo": _BMX_REL[crudo],
                    "ubicacion": f"bmx.series[0] (idSerie=SE27803, Remesas Familiares Total, mensual): suma de los 12 "
                                 f"meses de {y} = {' + '.join(map(str, v))}"})
    # municipios
    for n, l in enumerate(lotes(ids_m), 1):
        crudo = f"CE166_mun89_{anios_l[0]}_{anios_l[-1]}_{n}"
        ss = _bmx(f"{','.join(l)}/datos/{anios_l[0]}-01-01/{anios_l[-1]}-12-31", crudo, f"datos CE166 89 municipios, lote {n}")
        sm = _sumas_trim(ss, anios_l)
        for k, s_ in enumerate(ss):
            ubic[s_["idSerie"]] = (_BMX_REL[crudo], k)
            sums[s_["idSerie"]] = sm[s_["idSerie"]]
    for c, nota in SIN_SERIE_BANXICO.items():
        for y in anios_l:
            rows.append({"nivel": "mun", "clave": c, "anio": y, "remesas_usd_mill": None})
            lin.append({"columna": "remesas_usd_mill", "clave": c, "anio": y, "archivo_crudo": _BMX_REL["CE166_cuadro"],
                        "ubicacion": "sin serie: " + nota})
    for c, (sid, nom) in sorted(mun_sid.items()):
        for y in anios_l:
            v, det = sums[sid][y]
            rows.append({"nivel": "mun", "clave": c, "anio": y, "remesas_usd_mill": v})
            lin.append({"columna": "remesas_usd_mill", "clave": c, "anio": y, "archivo_crudo": ubic[sid][0],
                        "ubicacion": f"bmx.series[{ubic[sid][1]}] (idSerie={sid}, '{nom}'): suma de los 4 trimestres "
                                     f"de {y} = {det}"})
    return _save(pd.DataFrame(rows), "remesas.csv", lin)


# --------------------------------------------------------------------------------------------- DataTur
CETM_URL = "https://www.datatur.sectur.gob.mx/Documentoscompartidos/compendio/CETM2025.zip"
# Centro turístico DataTur -> municipio donde está. Solo centros ubicados dentro del municipio (no se asignan centros
# de la zona metropolitana a otro municipio). Los centros con 0 en el año no reportaron y quedan vacíos.
CENTROS = {
    "Los Mochis": 25001, "Cancún": 23005, "Campeche": 4002, "Celaya": 11007, "Villahermosa": 27004,
    "Chihuahua": 8019, "Coatzacoalcos": 30039, "Cozumel": 23001, "Culiacán": 25006, "Durango": 10005,
    "Guadalajara": 14039, "Guanajuato": 11015, "Hermosillo": 26030, "Irapuato": 11017, "La Paz": 3003,
    "Cabo San Lucas": 3008, "San José del Cabo": 3008, "Zona Corredor los Cabos": 3008, "Otros Los Cabos": 3008,
    "Mazatlán": 25012, "Metepec": 15054, "Mexicali": 2002, "Morelia": 16053, "Piedras Negras": 5025,
    "Playa del Carmen": 23008, "Playacar": 23008, "Playas de Rosarito": 2005, "Puebla": 21114, "Querétaro": 22014,
    "Saltillo": 5030, "San Juan del Río": 22016, "San Luis Potosí": 24028, "San Miguel de Allende": 11003,
    "Tepic": 18017, "Tijuana": 2004, "Valle de Bravo": 15110, "Zacatecas": 32056,
    # Centros de municipios de la lista que DataTur tiene en cero (no reportan): se registran para documentarlo.
    "Guaymas-San Carlos": 26029, "Matamoros": 28022, "Nuevo Laredo": 28027, "Chetumal": 23004,
}


def _vistas(wb, hojas: dict[str, str], anios: list[int], etiqueta: str):
    out = {}
    for campo, hoja in hojas.items():
        f = list(wb[hoja].iter_rows(values_only=True))
        ir = next(i for i, r in enumerate(f) if r and etiqueta in r)
        ic = f[ir].index(etiqueta)
        hdr = next(f[i] for i in range(ir - 1, -1, -1) if any(isinstance(v, str) and v.startswith("Total ") for v in f[i]))
        cols = {y: hdr.index(f"Total {y}") for y in anios}
        for n, r in enumerate(f[ir + 1:], ir + 2):
            if r[ic] not in (None, ""):
                for y in anios:
                    out.setdefault(r[ic], {}).setdefault(y, {})[campo] = (r[cols[y]], n, cols[y] + 1, hoja)
    return out


def turismo() -> pd.DataFrame:
    """SECTUR DataTur, Compendio Estadístico del Turismo en México 2025 (publicado 2026-12-01), crudo sectur/CETM2025.zip.
      - Municipios: CETM2025/CETM/5_1.xlsx (centros turísticos), columnas 'Total 2024' y 'Total 2025' de las hojas
        Vista07a (llegada de turistas), Vista06a (cuartos ocupados), Vista05 (cuartos disponibles) y Vista09a
        (% ocupación publicado, fracción). Asignación centro -> municipio en CENTROS.
      - Entidades: CETM2025/CETM/6_2.xlsx (por entidad federativa), mismas vistas, 'Total 2015' ... 'Total 2025';
        'Total general' = Nacional.
    En el Excel la ocupación es fórmula = ocupados / disponibles (el Compendio la publica así; se verifica)."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    cfg = load_config()
    ed = ediciones.cargar()["cetm"]
    pz = download(ed["url"], f"sectur/CETM{ed['anio']}.zip",
                  f"SECTUR DataTur, Compendio Estadístico del Turismo en México {ed['anio']}")
    rel = _rel(pz)
    z = zipfile.ZipFile(pz)
    H = {"llegada": "Vista07a", "ocupados": "Vista06a", "disponibles": "Vista05", "ocup_pub": "Vista09a"}
    rows, lin = [], []
    for libro, etiqueta, anios, nivel in (("5_1.xlsx", "Centro Turístico", cfg["nacional"]["anios_local"], "centro"),
                                          ("6_2.xlsx", "Etiquetas de fila", cfg["nacional"]["anios_regionai"], "ent")):
        m = next((n for n in z.namelist() if re.fullmatch(rf"CETM\d{{4}}/CETM/{re.escape(libro)}", n)), None)
        if m is None:
            raise ValueError(f"Compendio {ed['anio']}: no trae CETM*/CETM/{libro}; revisar la estructura del ZIP")
        wb = load_workbook(io.BytesIO(z.read(m)), read_only=True, data_only=True)
        v = _vistas(wb, H, anios, etiqueta)
        claves = CENTROS if nivel == "centro" else {k: cve_ent(k) for k in v}
        for nombre, clave in claves.items():
            if nombre not in v:
                raise ValueError(f"Compendio {libro}: no está {nombre!r}")
            for y in anios:
                d = v[nombre][y]
                lleg, ocu, dis, pub = (d[k][0] for k in ("llegada", "ocupados", "disponibles", "ocup_pub"))
                vacio = not lleg or not dis
                if not vacio and abs(ocu / dis - pub) > 1e-9:
                    raise ValueError(f"Compendio {libro} {nombre} {y}: ocupación publicada ≠ ocupados/disponibles")
                rows.append({"nivel": nivel, "nombre": nombre, "clave": clave, "anio": y,
                             "llegada_turistas": None if vacio else lleg, "cuartos_ocupados": None if vacio else ocu,
                             "cuartos_disponibles": None if vacio else dis, "ocupacion_publicada": None if vacio else pub})
                for campo, k in (("llegada_turistas", "llegada"), ("cuartos_ocupados", "ocupados"),
                                 ("cuartos_disponibles", "disponibles")):
                    _, r, c, hoja = d[k]
                    lin.append({"columna": f"{nivel}:{nombre}:{campo}", "clave": clave, "anio": y, "archivo_crudo": rel,
                                "ubicacion": f"{m}, hoja '{hoja}', fila {r} ('{nombre}'), columna {L(c)} 'Total {y}'"
                                             + (" — valor 0/vacío: el centro no reportó, queda vacío" if vacio else "")})
    return _save(pd.DataFrame(rows), "turismo.csv", lin)


# --------------------------------------------------------------------------------------------- ENOE (BISE)
ENOE_PD, ENOE_PEA = "6200093973", "6200093960"


def desocupacion_ent() -> pd.DataFrame:
    """INEGI, ENOE en el Banco de Indicadores (BISE), API v2.0: 6200093973 'Población desocupada - 15 años y más' y
    6200093960 'Población económicamente activa - 15 años y más', trimestrales, área 00 (nacional) y 01-32.
    Tasa trimestral = desocupada / PEA × 100 (definición de INEGI de la tasa de desocupación). 'Tasa de Desocupación
    Promedio Anual' = promedio simple de las tasas trimestrales disponibles del año; 2020 tiene 3 trimestres (el
    segundo no se levantó por la pandemia), lo que reproduce el 4.37 nacional de la base. Crudos
    inegi/BISE_{id}_{área}.json."""
    from .sources.inegi_api import indicador

    rows, lin = [], []
    for c in range(33):
        a = f"{c:02d}"
        pdo = {o["TIME_PERIOD"]: o["OBS_VALUE"] for o in indicador(ENOE_PD, a, "BISE")}
        pea = {o["TIME_PERIOD"]: o["OBS_VALUE"] for o in indicador(ENOE_PEA, a, "BISE")}
        for y in load_config()["nacional"]["anios_regionai"]:
            q = [f"{y}/0{k}" for k in range(1, 5)]
            tasas = [(t, 100 * float(pdo[t]) / float(pea[t])) for t in q if pdo.get(t) and pea.get(t)]
            v = sum(x for _, x in tasas) / len(tasas) if tasas else None
            rows.append({"cve_ent": c, "anio": y, "tasa_desocupacion": v, "trimestres": len(tasas)})
            lin.append({"columna": "tasa_desocupacion", "clave": c, "anio": y,
                        "archivo_crudo": f"{_rel(ultima_version(f'inegi/BISE_{ENOE_PD}_{a}.json'))} + "
                                         f"{_rel(ultima_version(f'inegi/BISE_{ENOE_PEA}_{a}.json'))}",
                        "ubicacion": "Series[0].OBSERVATIONS, promedio de " + "; ".join(
                            f"{t}: {pdo[t]}/{pea[t]}" for t, _ in tasas)})
    return _save(pd.DataFrame(rows), "desocupacion_ent.csv", lin)


# --------------------------------------------------------------------------------------------- Exportaciones
ETEF_URL = "https://www.inegi.org.mx/contenidos/programas/exporta_ef/datosabiertos/conjunto_de_datos_eef_csv.zip"


def exportaciones_ent() -> pd.DataFrame:
    """INEGI, Exportaciones por Entidad Federativa (ETEF), datos abiertos anuales 2007-2025
    (https://www.inegi.org.mx/programas/exporta_ef/#datos_abiertos), miembro
    conjunto_de_datos/eef_estatal_anual_tr_cifra_2007_2025.csv, VAL_USD en MILES de dólares. El archivo no trae fila
    de total: según los metadatos, CODIGO_SCIAN '000' es la suma de los subsectores confidenciales, así que el total
    de la entidad = suma de VAL_USD de todos sus renglones (los 'No disponible' van vacíos). Nacional = suma de las 32
    entidades (los metadatos: 602,421 millones de USD en 2025)."""
    p = download(ETEF_URL, "inegi/conjunto_de_datos_eef_csv.zip", "INEGI, Exportaciones por Entidad Federativa (ETEF), datos abiertos",
                 nota="https://www.inegi.org.mx/programas/exporta_ef/#datos_abiertos")
    rel = _rel(p)
    m = next(n for n in zipfile.ZipFile(p).namelist()
             if re.fullmatch(r"conjunto_de_datos/eef_estatal_anual_tr_cifra_2007_\d{4}\.csv", n))
    d = pd.read_csv(io.BytesIO(zipfile.ZipFile(p).read(m)), dtype=str)
    d["fila"] = d.index + 2
    d["v"] = pd.to_numeric(d.VAL_USD)
    d["c"] = d.CVE_ENT.astype(int)
    rows, lin = [], []
    for y in load_config()["nacional"]["anios_regionai"]:
        dy = d[d.ANIO == str(y)]
        if dy.c.nunique() != 32:
            raise ValueError(f"ETEF {y}: no están las 32 entidades")
        for c, g in dy.groupby("c"):
            rows.append({"cve_ent": c, "anio": y, "exportaciones_usd_miles": float(g.v.sum()),
                         "estatus": g.ESTATUS.iloc[0].strip(". ")})
            lin.append({"columna": "exportaciones_usd_miles", "clave": c, "anio": y, "archivo_crudo": rel,
                        "ubicacion": f"{m}, filas {g.fila.min()}-{g.fila.max()} (ANIO={y}, CVE_ENT={c:02d}, 27 subsectores "
                                     f"incl. '000' confidenciales): suma de VAL_USD ({g.v.notna().sum()} con valor)"})
        rows.append({"cve_ent": 0, "anio": y, "exportaciones_usd_miles": float(dy.v.sum()), "estatus": "suma de entidades"})
        lin.append({"columna": "exportaciones_usd_miles", "clave": 0, "anio": y, "archivo_crudo": rel,
                    "ubicacion": f"{m}: suma de VAL_USD de las 32 entidades, ANIO={y}"})
    return _save(pd.DataFrame(rows), "exportaciones_ent.csv", lin)


# --------------------------------------------------------------------------------------------- Pobreza estatal
PM_URL = "https://www.inegi.org.mx/contenidos/desarrollosocial/pm/tabulados/pm_ef_2024.xlsx"


def pobreza_ent() -> pd.DataFrame:
    """INEGI, Pobreza Multidimensional 2024 (publicado 2025-08-13; INEGI asumió la medición de CONEVAL), tabulado
    'Entidad federativa 2016-2024' (https://www.inegi.org.mx/desarrollosocial/pm/#tabulados) = pm_ef_2024.xlsx.
    Una hoja por entidad ('EUM' = nacional); renglón 'Población en situación de pobreza', bloque 'Porcentaje',
    columnas 2016, 2018, 2020, 2022, 2024 (la medición es bienal: los años nones no existen)."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    ed = ediciones.cargar()["pm"]
    pp = download(ed["url"], f"inegi/pm_ef_{ed['anio']}.xlsx",
                  f"INEGI, Medición de la pobreza multidimensional {ed['anio']} (tabulados)")
    rel = _rel(pp)
    wb = load_workbook(pp, read_only=True, data_only=True)
    hojas = wb.sheetnames[1:34]
    rows, lin = [], []
    for c, h in enumerate(hojas):
        f = list(wb[h].iter_rows(values_only=True))
        titulo = _norm(" ".join(str(x) for r in f[:6] for x in r if x))
        nom = "estados unidos mexicanos" if c == 0 else _norm(ENTIDADES[c][0])
        if nom not in titulo and not (c == 15 and " mexico" in titulo) and not (c in (5, 16, 30) and
                                                                               _norm(ENTIDADES[c][0]).split()[0] in titulo):
            raise ValueError(f"pm_ef hoja {h!r} no es {ENTIDADES[c][0]}")
        ih = next(i for i, r in enumerate(f) if r and "Porcentaje" in r)
        ip = f[ih].index("Porcentaje")
        years = f[ih + 1]
        cols = []
        for j in range(ip, len(years)):
            if not isinstance(years[j], int) or (cols and years[j] != years[cols[-1]] + 2):
                break
            cols.append(j)
        if not cols or years[cols[0]] != 2016 or years[cols[-1]] != ed["anio"]:
            raise ValueError(f"pm_ef_{ed['anio']} {h}: años inesperados {[years[j] for j in cols]}")
        ir = next(i for i, r in enumerate(f) if r and r[0] == "Población en situación de pobreza" or
                  (r and len(r) > 1 and r[1] == "Población en situación de pobreza"))
        for j in cols:
            rows.append({"cve_ent": c, "anio": years[j], "pobreza_pct": float(f[ir][j])})
            lin.append({"columna": "pobreza_pct", "clave": c, "anio": years[j], "archivo_crudo": rel,
                        "ubicacion": f"hoja '{h}', fila {ir + 1} ('Población en situación de pobreza'), columna "
                                     f"{L(j + 1)} ('Porcentaje' {years[j]})"})
    return _save(pd.DataFrame(rows), "pobreza_ent.csv", lin)


# --------------------------------------------------------------------------------------------- IED (SE)
IED_URL = ("https://repodatos.atdt.gob.mx/api_update/secretaria_economia/inversion_extranjera_directa/"
           "b2026_01t_act_ti_destino.csv")
IED_REL = "se/ied_b2026_01t_act_ti_destino.csv"


IED_SE_URL = "https://www.gob.mx/cms/uploads/attachment/file/1118567/2026_3T_Flujos_EF_AC_5.xlsx"
IED_SE_REL = "se/2026_3T_Flujos_EF_AC_5.xlsx"


def _ied_archivo(clave: str) -> Path:
    """Archivo vigente de la SE ('ied_ac' = cifras actualizadas, 'ied_or' = originalmente publicadas), según
    data/ediciones.json (lo actualiza localai.ediciones leyendo la página de la SE)."""
    ed = ediciones.cargar()[clave]
    nombre = ed["url"].rsplit("/", 1)[1]
    return download(ed["url"], f"se/{nombre}", "Secretaría de Economía (gob.mx)",
                    nota=f"edición {ed['anio']} {ed['trim']}T, {ediciones.SE_IED_PAGINA}")


def ied_ent() -> pd.DataFrame:
    """Secretaría de Economía, 'Información estadística de flujos de IED hacia México por entidad federativa'
    (cifras ACTUALIZADAS, edición 3T 2026, 'con información al 30 de septiembre de 2026'), publicada en
    https://www.gob.mx/se/acciones-y-programas/competitividad-y-normatividad-inversion-extranjera-directa (IED_SE_URL).
    Hoja 'EF por Tipo de Inversión': fila 3 = año, fila 4 = trimestre, filas de entidad (sin las sub-filas 'Nuevas
    inversiones', 'Reinversión de utilidades', 'Cuentas entre compañías'); millones de USD corrientes. Los flujos son
    'trimestrales acumulados desde el inicio de cada año' (título de la hoja), así que el anual = trimestre 4.
    'Total general' = Nacional y se valida que sea la suma de las 32 entidades.

    Cifras actualizadas vs originalmente publicadas: los comunicados e informes de la SE (p. ej. Informe al Congreso
    4T 2025: Nacional 40,871; Edomex 3,279, +24.1 % contra 2,642 de 2024) comparan cifras ORIGINALMENTE publicadas.
    Esta base usa la serie actualizada, que la SE revisa en cada edición conforme llegan notificaciones al RNIE.
    Antes se usó el CSV de datos.gob.mx b2026_01t_act_ti_destino.csv (actualizado al 28-ago-2026); se sustituyó por
    esta edición más reciente (2025: Nacional 40,812 -> 42,827; Edomex 3,121.8 -> 3,314.9)."""
    import openpyxl

    p = _ied_archivo("ied_ac")
    rel = _rel(p)
    ws = openpyxl.load_workbook(p, read_only=True)["EF por Tipo de Inversión"]
    rows = list(ws.iter_rows(values_only=True))
    if "cifras actualizadas" not in str(rows[0][0]) or "acumulados desde el inicio de cada año" not in str(rows[0][0]):
        raise ValueError(f"IED: título inesperado: {rows[0][0]}")
    anios = load_config()["nacional"]["anios_regionai"]
    col, yy = {}, None
    for jj in range(1, len(rows[3])):
        if rows[2][jj] is not None:
            yy = int(str(rows[2][jj])[:4])      # la edición trae una etiqueta '2025-4' en el encabezado
        if rows[3][jj] == 4:
            col[yy] = jj
    from openpyxl.utils import get_column_letter
    SUB = {"Nuevas inversiones", "Reinversión de utilidades", "Cuentas entre compañías"}
    out, lin = [], []
    for k, r in enumerate(rows[4:], 5):
        nom = r[0]
        if not nom or nom in SUB or nom.startswith(("Fuente", "C:", "*/")):
            continue
        e = 0 if nom == "Total general" else cve_ent(nom)
        for y in anios:
            v = r[col[y]]
            out.append({"cve_ent": e, "anio": y, "ied_usd_mill": float(v) if isinstance(v, (int, float)) else None})
            lin.append({"columna": "ied_usd_mill", "clave": e, "anio": y, "archivo_crudo": rel,
                        "ubicacion": f"hoja 'EF por Tipo de Inversión', fila {k} ('{nom}'), columna "
                                     f"{get_column_letter(col[y] + 1)} ({y}, trimestre 4, acumulado del año)"})
    df = pd.DataFrame(out)
    falta = {(e, y) for e in ENTIDADES for y in anios} - set(zip(df.cve_ent, df.anio))
    if falta:
        raise ValueError(f"IED: faltan {sorted(falta)[:10]}")
    for y, g in df.groupby("anio"):
        nac, s32 = g.loc[g.cve_ent == 0, "ied_usd_mill"].iloc[0], g.loc[g.cve_ent != 0, "ied_usd_mill"].sum()
        if abs(nac - s32) > 0.01:
            raise ValueError(f"IED {y}: Σ32={s32} vs Total general={nac}")
    return _save(df.sort_values(["cve_ent", "anio"]), "ied_ent.csv", lin)


# ------------------------------------------------------------------------------------- informalidad (TIL1) por entidad
TIL1_REL = "inegi/enoe_infolaboral_TIL1_ent_2005_2026.xlsx"
TIL1_URL = "https://www.inegi.org.mx/programas/enoe/15ymas/tabulados/infolaboral.html"


def til1_microdatos(anio: int, trim: int) -> dict[int, tuple[float, str, str]]:
    """TIL1 de un trimestre calculada con los microdatos de la ENOE (INEGI, ediciones.ENOE_BASE), tabla SDEMT:
    ocupados = clase2 = 1 con entrevista completa (r_def = 0), residentes habituales (c_res 1 o 3) y 15 a 98 años;
    informales = ocupados con emp_ppal = 1; tasa = Σ fac_tri(informales) / Σ fac_tri(ocupados) × 100.
    Es el criterio de INEGI: con el 3T 2026 reproduce Infolaboral en las 33 áreas (dif. máx. 5e-7 pp, 2026-12-09).
    Devuelve {clave (0 = Nacional): (tasa, archivo crudo, ubicación)}."""
    nombre = f"inegi/enoe_{anio}_trim{trim}_csv.zip"
    p = ultima_version(nombre) or ultima_version(nombre.replace("enoe_", "enoe_n_"))
    if p is None:
        url = ediciones.enoe_url(anio, trim)
        if url is None:
            raise NotImplementedError(f"ENOE {anio} {trim}T: microdatos no publicados")
        p = download(url, "inegi/" + url.rsplit("/", 1)[1], f"INEGI, ENOE microdatos {anio} {trim}T",
                     nota="https://www.inegi.org.mx/programas/enoe/15ymas/#microdatos")
    z = zipfile.ZipFile(p)
    m = next(n for n in z.namelist() if re.search(r"sdemt\w*\.csv$", n, re.I))
    with z.open(m) as f:
        cols = [c.strip().lower() for c in f.readline().decode("latin-1").split(",")]
    usar = ["cve_ent" if "cve_ent" in cols else "ent", "clase2", "emp_ppal", "fac_tri", "r_def", "c_res", "eda"]
    with z.open(m) as f:
        d = pd.read_csv(f, encoding="latin-1", usecols=lambda c: c.strip().lower() in usar, low_memory=False)
    d.columns = [c.strip().lower() for c in d.columns]
    d = d.rename(columns={"ent": "cve_ent"}).apply(pd.to_numeric, errors="coerce")
    oc = d[(d.r_def == 0) & d.c_res.isin([1, 3]) & d.eda.between(15, 98) & (d.clase2 == 1)]
    inf = oc[oc.emp_ppal == 1].groupby("cve_ent").fac_tri.sum()
    tot = oc.groupby("cve_ent").fac_tri.sum()
    if sorted(tot.index.astype(int)) != list(range(1, 33)):
        raise ValueError(f"ENOE {anio} {trim}T: no vienen las 32 entidades en {m}")
    crit = "clase2=1, r_def=0, c_res 1 o 3, eda 15-98"
    out = {0: (100 * inf.sum() / tot.sum(), _rel(p), f"{m}: Σ fac_tri con emp_ppal=1 / Σ fac_tri de ocupados ({crit}), "
                                                       f"32 entidades")}
    for e in range(1, 33):
        out[e] = (100 * inf.get(e, 0.0) / tot[e], _rel(p),
                  f"{m}: Σ fac_tri con emp_ppal=1 / Σ fac_tri de ocupados ({crit}), cve_ent={e}")
    return out


def _til1_infolaboral() -> tuple[dict[tuple[int, int, int], tuple[float, str]], str]:
    """{(clave, año, trimestre): (valor, columna)} del XLSX de Infolaboral y su ruta relativa."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    p = ultima_version(TIL1_REL)
    if p is None:
        raise NotImplementedError(f"Informalidad: falta {TIL1_REL} (exportar XLSX de {TIL1_URL})")
    ws = openpyxl.load_workbook(p, read_only=True)["Página 1"]
    per, area, _, sexo, val = list(ws.iter_rows(min_row=6, max_row=10, values_only=True))
    if "TIL 1" not in str(val[0]):
        raise ValueError(f"Informalidad: la fila 10 no es TIL 1: {val[0]}")
    out = {}
    pp = aa = None
    for j in range(1, len(val)):
        pp, aa = per[j] or pp, area[j] or aa
        if sexo[j] != "Total" or val[j] is None:
            continue
        m = re.fullmatch(r"(\d{4}) (\d)T", str(pp).strip())
        e = 0 if aa == "Nacional" else cve_ent(aa)
        out[(e, int(m.group(1)), int(m.group(2)))] = (float(val[j]), get_column_letter(j + 1))
    return out, _rel(p)


def informalidad_ent() -> pd.DataFrame:
    """Tasa de informalidad laboral 1 (TIL1) por entidad, promedio anual de los trimestres publicados.
      - Base histórica: INEGI, ENOE, 'Indicadores estratégicos' (Infolaboral, tabulado interactivo, TIL1_URL),
        indicador '10.9. Tasa de informalidad laboral (TIL 1)', sexo 'Total', Nacional + 32 entidades, 2005 1T-2026 3T.
        Se exportó a XLSX con el navegador del responsable (2026-12-07) porque el tabulado no tiene descarga directa; el
        CSV redondea a enteros y no se usa. Hoja 'Página 1': fila 6 = periodo, 7 = área, 9 = sexo, 10 = valor.
        Ojo: INEGI repondera la serie (2005-2021) y Data México no, por eso no se usa Data México como insumo.
      - Trimestres posteriores al último de Infolaboral: til1_microdatos() con los microdatos oficiales de la ENOE
        (mismo resultado que Infolaboral, verificado con el 3T 2026).
    2020 tiene 3 trimestres porque la ENOE no se levantó en el 2T de 2020. Contraste: el ILMM por entidad (filas
    mun = 0) del 1T 2024 y 1T 2025 es igual a la TIL1 de ese trimestre."""
    anios = load_config()["nacional"]["anios_regionai"]
    base, rel_b = _til1_infolaboral()
    ult = max((y, q) for _, y, q in base)
    q: dict[tuple[int, int], list[tuple[str, float, str, str]]] = {}
    for (e, y, t_), (v, c) in base.items():
        if y in anios:
            q.setdefault((e, y), []).append((f"{y} {t_}T", v, rel_b, f"hoja 'Página 1', fila 10, col. {c}"))
    ed = ediciones.cargar()["enoe"]
    for y in anios:
        for t_ in range(1, 5):
            if (y, t_) <= ult or (y, t_) > (ed["anio"], ed["trim"]):
                continue
            for e, (v, r_, ub) in til1_microdatos(y, t_).items():
                q.setdefault((e, y), []).append((f"{y} {t_}T", v, r_, ub))
    rows, lin = [], []
    for (e, y), obs in sorted(q.items()):
        rows.append({"cve_ent": e, "anio": y, "tasa_informalidad": sum(o[1] for o in obs) / len(obs),
                     "trimestres": len(obs)})
        crudos = sorted({o[2] for o in obs})
        lin.append({"columna": "tasa_informalidad", "clave": e, "anio": y, "archivo_crudo": " + ".join(crudos),
                    "ubicacion": "TIL 1, sexo Total, promedio de " + "; ".join(f"{o[0]} ({o[3]}) = {o[1]}" for o in obs)})
    df = pd.DataFrame(rows)
    falta = {(e, y) for e in ENTIDADES for y in anios} - set(zip(df.cve_ent, df.anio))
    if falta:
        raise ValueError(f"Informalidad: faltan {sorted(falta)[:10]}")
    return _save(df, "informalidad_ent.csv", lin)


IED_OR_URL = "https://www.gob.mx/cms/uploads/attachment/file/1118390/2026_3T_Flujos_EF_OR_11A.xlsx"
IED_OR_REL = "se/2026_3T_Flujos_EF_OR_11A.xlsx"


def ied_original_ent() -> pd.DataFrame:
    """Secretaría de Economía, IED por entidad con cifras ORIGINALMENTE PUBLICADAS al cierre de cada trimestre
    (edición 3T 2026, archivo 11A, IED_OR_URL). Hoja 'EF por Tipo de Inversión', misma estructura que la serie
    actualizada; cubre 2018 1T - 2026 3T. Anual = trimestre 4 (acumulado del año) = cifra con que la SE anunció cada
    año (p. ej. 2025: Nacional 40,870.8 y Edomex 3,279; 2024: 36,872.4 y 2,642). Solo se usa como contraste en la
    pestaña Notas de RegionAI; los datos de la base son la serie actualizada (ied_ent)."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    p = _ied_archivo("ied_or")
    rel = _rel(p)
    ws = openpyxl.load_workbook(p, read_only=True)["EF por Tipo de Inversión"]
    rows = list(ws.iter_rows(values_only=True))
    if "originalmente publicadas" not in str(rows[0][0]):
        raise ValueError(f"IED original: título inesperado: {rows[0][0]}")
    col, yy = {}, None
    for jj in range(1, len(rows[3])):
        if rows[2][jj] is not None:
            yy = int(str(rows[2][jj])[:4])
        if rows[3][jj] == 4:
            col[yy] = jj
    SUB = {"Nuevas inversiones", "Reinversión de utilidades", "Cuentas entre compañías"}
    out, lin = [], []
    for k, r in enumerate(rows[4:], 5):
        nom = r[0]
        if not nom or nom in SUB or nom.startswith(("Fuente", "C:", "*/", "Nota")):
            continue
        try:
            e = 0 if nom == "Total general" else cve_ent(nom)
        except Exception:
            continue
        for y, j in sorted(col.items()):
            v = r[j]
            out.append({"cve_ent": e, "anio": y, "ied_original_usd_mill": float(v) if isinstance(v, (int, float)) else None})
            lin.append({"columna": "ied_original_usd_mill", "clave": e, "anio": y, "archivo_crudo": rel,
                        "ubicacion": f"hoja 'EF por Tipo de Inversión', fila {k} ('{nom}'), columna "
                                     f"{get_column_letter(j + 1)} ({y}, trimestre 4, cifra originalmente publicada)"})
    return _save(pd.DataFrame(out).sort_values(["cve_ent", "anio"]), "ied_original_ent.csv", lin)


def ied_componentes(cve: int = 15, anio: int = 2024) -> pd.DataFrame:
    """Desglose por tipo de inversión (Total, Nuevas inversiones, Reinversión de utilidades, Cuentas entre compañías)
    de la IED de una entidad, acumulado al 3er y 4o trimestre, en la serie ORIGINAL (archivo 11A) y la ACTUALIZADA
    (archivo 5), ambas de la edición 3T 2026 de la SE (hoja 'EF por Tipo de Inversión'; las tres sub-filas van justo
    debajo de la fila de la entidad y suman su total). Solo se usa en la pestaña Notas de RegionAI para explicar la
    revisión del Edomex 2024 (original 2,641.7 vs actualizada 2,195.3)."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    nombre = {v: k for k, v in {"Estado de México": 15}.items()}.get(cve) or ENTIDADES[cve][0]
    out, lin = [], []
    for serie, clave in (("original", "ied_or"), ("actualizada", "ied_ac")):
        pa = _ied_archivo(clave)
        rel = _rel(pa)
        ws = openpyxl.load_workbook(pa, read_only=True)["EF por Tipo de Inversión"]
        rows = list(ws.iter_rows(values_only=True))
        col, yy = {}, None
        for j in range(1, len(rows[3])):
            if rows[2][j] is not None:
                yy = int(str(rows[2][j])[:4])
            col[(yy, rows[3][j])] = j
        k = next(i for i, r in enumerate(rows) if r[0] and r[0] != "Total general" and r[0][:4] != "Nuev"
                 and _norm(r[0]) == _norm(nombre))
        comps = [rows[k + i] for i in range(4)]
        if [c[0] for c in comps[1:]] != ["Nuevas inversiones", "Reinversión de utilidades", "Cuentas entre compañías"]:
            raise ValueError(f"IED componentes: sub-filas inesperadas en {rel}: {[c[0] for c in comps]}")
        for q in (3, 4):
            j = col[(anio, q)]
            tot = float(comps[0][j])
            if abs(sum(float(c[j]) for c in comps[1:]) - tot) > 0.01:
                raise ValueError(f"IED componentes {serie} {anio}-{q}: no suman el total")
            for i, c in enumerate(comps):
                comp = "Total" if i == 0 else c[0]
                out.append({"cve_ent": cve, "anio": anio, "trimestre": q, "serie": serie, "componente": comp,
                            "ied_usd_mill": float(c[j])})
                lin.append({"columna": f"{serie}:{comp}:T{q}", "clave": cve, "anio": anio, "archivo_crudo": rel,
                            "ubicacion": f"hoja 'EF por Tipo de Inversión', fila {k + 1 + i} ('{c[0]}'), columna "
                                         f"{get_column_letter(j + 1)} ({anio}, trimestre {q}, acumulado del año)"})
    return _save(pd.DataFrame(out), "ied_componentes.csv", lin)


# --------------------------------------------------------------------------- Rezago Social 2025 (INEGI)
RS_URL = "https://www.inegi.org.mx/contenidos/desarrollosocial/rs/tabulados/rs_2025.xlsx"
RS_REL = "inegi/rs_2025.xlsx"
# columna del procesado -> encabezado exacto en los cuadros 3 y 4
RS_INDICADORES = {
    "analfabeta_15ymas": "Población de 15 años o más analfabeta",
    "no_asiste_6a14": "Población de 6 a 14 años que no asiste a la escuela",
    "basica_incompleta": "Población de 15 años y más con educación básica incompleta",
    "sin_derechohabiencia": "Población sin derechohabiencia a servicios de salud",
    "piso_tierra": "Viviendas particulares habitadas con piso de tierra",
    "sin_sanitario": "Viviendas particulares habitadas que no disponen de excusado o sanitario",
    "sin_agua": "Viviendas particulares habitadas que no disponen de agua entubada",
    "sin_drenaje": "Viviendas particulares habitadas que no disponen de drenaje",
    "sin_electricidad": "Viviendas particulares habitadas que no disponen de energía eléctrica",
    "sin_lavadora": "Viviendas particulares habitadas que no disponen de lavadora",
    "sin_refrigerador": "Viviendas particulares habitadas que no disponen de refrigerador",
}
RS_INDICE = {"indice_rs": "Índice de Rezago Social", "grado_rs": "Grado de Rezago Social",
             "lugar_rs": "Lugar que ocupa en el contexto nacional"}
RS_NA = "INEGI: municipio con muestra insuficiente (NA)"
# Entidades con alguno de los 7 municipios 'NA' del cuadro 2 (07125, 08015, 08047, 13068, 18005, 20140, 20407): INEGI los
# excluye de las cifras estatales y nacionales de RS, así que ahí RS y EIC pueden diferir en centésimas.
RS_ENT_EXCLUIDOS = {0, 7, 8, 13, 18, 20}


def _limpio(v) -> str:
    return re.sub(r"\s+", " ", str("" if v is None else v).replace("\xa0", " ")).strip()


def rezago_social() -> pd.DataFrame:
    """Índice, grado, lugar y los 11 indicadores de Rezago Social 2025 -> rezago_social.csv.

    INEGI, Rezago Social (RS) 2025, https://www.inegi.org.mx/desarrollosocial/rs/ > Tabulados > 'Rezago Social a nivel
    entidad federativa y municipio o demarcación territorial' (rs_2025.xlsx, verificado el 2026-12-23). Primera edición
    de INEGI, con la metodología del CONEVAL; se calcula con la EIC 2025. Cuadros 1 y 2: índice, grado y lugar (entidad,
    municipio); cuadros 3 y 4: indicadores en porcentaje. El Nacional solo tiene indicadores (cuadro 3, clave 00).
    'NA' = municipio con muestra insuficiente: queda vacío. Según INEGI, el índice y el grado NO son comparables entre
    años (componentes principales); solo el orden.
    """
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    p = download(RS_URL, RS_REL, "INEGI, Rezago Social (RS) 2025", nota="https://www.inegi.org.mx/desarrollosocial/rs/ > Tabulados")
    arch, wb = _rel(p), load_workbook(p, read_only=True, data_only=True)
    mun = set(municipios().clave_geo)
    datos: dict[tuple[str, int], dict] = {}
    lin = []
    for hoja, nivel, campos in (("Cuadro 1", "ent", RS_INDICE), ("Cuadro 2", "mun", RS_INDICE),
                                ("Cuadro 3", "ent", RS_INDICADORES), ("Cuadro 4", "mun", RS_INDICADORES)):
        ws = wb[hoja]
        ws.reset_dimensions()
        filas = list(ws.iter_rows(values_only=True))
        ih = next(i for i, f in enumerate(filas) if f and _limpio(f[0]) == "Clave entidad federativa")
        h = [_limpio(x) for x in filas[ih]]
        col = {k: h.index(v) for k, v in campos.items()}
        im = h.index("Clave municipio o demarcación territorial") if nivel == "mun" else None
        todos = []
        for r, f in enumerate(filas[ih + 1:], ih + 2):
            if not f or not re.fullmatch(r"\d{2}", _limpio(f[0])):
                continue
            c = int(f[0]) if nivel == "ent" else int(f[0]) * 1000 + int(f[im])
            if campos is RS_INDICE and isinstance(f[col["indice_rs"]], (int, float)):
                todos.append((f[col["indice_rs"]], f[col["lugar_rs"]]))
            if nivel == "mun" and c not in mun:
                continue
            d = datos.setdefault((nivel, c), {"nivel": nivel, "clave": c})
            cve = f"{f[0]}{'' if im is None else f[im]}"
            for k, j in col.items():
                v = _limpio(f[j]) if k == "grado_rs" else f[j]
                d[k] = None if _limpio(v) in ("", "NA") else v
                lin.append({"columna": k, "clave": c, "anio": 2025, "archivo_crudo": arch,
                            "ubicacion": f"hoja '{hoja}', fila {r} (clave '{cve}'), columna {L(j + 1)} '{campos[k]}'"})
        if campos is RS_INDICE:   # control: el lugar publicado sigue el orden del índice (1 = mayor rezago)
            orden = [x[1] for x in sorted(todos, key=lambda t: (-t[0], t[1]))]
            if len(todos) < (32 if nivel == "ent" else 2400) or orden != sorted(orden):
                raise ValueError(f"RS 2025 {hoja}: el lugar no corresponde al orden del índice o faltan filas ({len(todos)})")
    df = pd.DataFrame(datos.values()).sort_values(["nivel", "clave"])
    if (df.nivel == "mun").sum() != len(mun) or (df.nivel == "ent").sum() != 33:
        raise ValueError(f"RS 2025: se esperaban {len(mun)} municipios y 33 entidades; hay {df.nivel.value_counts().to_dict()}")
    malos = set(df.grado_rs.dropna()) - {"Muy bajo", "Bajo", "Medio", "Alto", "Muy alto"}
    if malos:
        raise ValueError(f"RS 2025: grados inesperados {malos}")
    return _save(df, "rezago_social.csv", lin)


# --------------------------------------------------------------------------- Encuesta Intercensal 2025 (INEGI)
EIC_BASE = "https://www.inegi.org.mx/contenidos/programas/eic/2025/tabulados/"
# indicador -> (tema del archivo, tabulado nacional, tabulado municipal, grupo del encabezado, columna, categoría)
# 'categoría' es el valor de la columna de desglose; None = 'Total' en todos los desgloses.
EIC = {
    "poblacion_eic": ("poblacion", "04", "04", "Población total en viviendas particulares habitadas", "Total", None),
    "edad_mediana": ("poblacion", "04", "04", "Edad mediana", "Total", None),
    "razon_dependencia": ("poblacion", "04", "04", "Razón de dependencia", "Total", None),
    "escolaridad": ("educacion", "10", "08", None, "Grado promedio de escolaridad", None),
    "licenciatura": ("educacion", "10", "08", None, "Licenciatura", None),
    "maestria": ("educacion", "10", "08", None, "Maestría o especialidad", None),
    "doctorado": ("educacion", "10", "08", None, "Doctorado", None),
    "participacion": ("economicas", "02", "02", None, "Población económicamente activa", None),
    "hasta_1sm": ("economicas", "16", "16", None, "Hasta 1 sm", None),
    "con_prestaciones": ("economicas", "18", "18", None, "Con prestaciones laborales", None),
    "hacinamiento": ("vivienda", "54", "40", None, "Porcentaje de viviendas con más de 2.5 ocupantes por cuarto", None),
    "agua_dentro": ("vivienda", "24", "18", None, "Dentro de la vivienda", "Viviendas"),
    "internet": ("vivienda", "42", "32", "Viviendas particulares habitadas", "Dispone", "Internet"),
    "computadora": ("vivienda", "42", "32", "Viviendas particulares habitadas", "Dispone", "Computadora, laptop o tablet"),
    "automovil": ("vivienda", "42", "32", "Viviendas particulares habitadas", "Dispone", "Automóvil o camioneta"),
    "programas_gobierno": ("ingresos", "04", "04", None, "Programas de gobierno", None),
    "hogares_dinero_exterior": ("ingresos", "04", "04", None, "De alguna persona que vive en otro país", None),
    "vivia_otra_entidad": ("migracion", "07", "06", None, "En otra entidad", None),
    # solo contraste con Rezago Social (no va al libro)
    "piso_tierra_eic": ("vivienda", "54", "40", None, "Porcentaje de viviendas con piso de tierra", None),
}


def _eic_hoja(ws, pedidos: dict, municipal: bool) -> dict:
    """Lee un tabulado de la EIC. pedidos: indicador -> (grupo, columna, categoría). Ubica las columnas por el texto del
    encabezado y toma las filas 'Valor' y 'Coeficiente de variación'. Devuelve {(clave, indicador): [valor, cv, fila, col]};
    clave = 0 Nacional, 1-32 entidad, 5 dígitos municipio."""
    ws.reset_dimensions()

    def sin_nota(v) -> str:      # quita la llamada a nota al pie: 'Edad mediana1' -> 'Edad mediana'
        return re.sub(r"\d+$", "", _limpio(v))

    enc, grupo, hoja_col, icol, i_est = [], {}, {}, {}, None
    out: dict = {}
    for r, f in enumerate(ws.iter_rows(values_only=True), 1):
        if i_est is None:
            if r >= 5 and f and _limpio(f[0]).startswith("Entidad federativa"):
                i_est = [_limpio(x) for x in f].index("Estimador")
                enc.append(f)
            continue
        est = _limpio(f[i_est]) if len(f) > i_est else ""
        if not icol:
            if est != "Valor":
                enc.append(f)
                continue
            g = ""
            for j in range(i_est + 1, len(enc[0])):
                g = sin_nota(enc[0][j]) or g
                grupo[j] = g
                hoja_col[j] = next((sin_nota(e[j]) for e in reversed(enc) if j < len(e) and _limpio(e[j])), "")
            for k, (gr, co, _) in pedidos.items():
                js = [j for j in hoja_col if hoja_col[j] == co and (gr is None or grupo[j] == gr)]
                if len(js) != 1:
                    raise ValueError(f"EIC 2025 '{ws.title}': columna {gr!r} > {co!r} aparece {len(js)} veces")
                icol[k] = js[0]
        if est not in ("Valor", "Coeficiente de variación"):
            continue
        ent = _limpio(f[0])
        clave = 0 if ent == "Estados Unidos Mexicanos" else int(ent[:2])
        ini = 1
        if municipal:
            ini, m = 2, re.match(r"(\d{3})\b", _limpio(f[1]))
            if m:
                clave = clave * 1000 + int(m.group(1))
            elif _limpio(f[1]) != "Total":
                continue
        cats = [_limpio(x) for x in f[ini:i_est]]
        for k, (_, _, cat) in pedidos.items():
            if cats != ([cat] if cat else ["Total"] * len(cats)):
                continue
            v = f[icol[k]]
            v = float(v) if re.fullmatch(r"-?\d+(\.\d+)?(e-?\d+)?", _limpio(v), re.I) else None
            d = out.setdefault((clave, k), [None, None, None, icol[k]])
            if est == "Valor":
                if d[2] is not None:
                    raise ValueError(f"EIC 2025 '{ws.title}': fila repetida para {clave} {k}")
                d[0], d[2] = v, r
            else:
                d[1] = v
    if not icol:
        raise ValueError(f"EIC 2025 '{ws.title}': estructura inesperada (sin encabezado o sin filas 'Valor')")
    return out


def eic2025() -> pd.DataFrame:
    """Indicadores de la Encuesta Intercensal 2025 -> eic2025.csv (nivel, clave, indicador, valor, cv).

    INEGI, EIC 2025, https://www.inegi.org.mx/programas/eic/2025/ > Tabulados predefinidos (22-sep-2026; verificado el
    2026-12-23). Archivos eic2025_<tema>.xlsx (Nacional y entidades) y eic2025_<tema>_<ee>.xlsx (municipios de cada
    entidad). El tabulado y la columna de cada indicador están en EIC. Todo se toma tal cual se publica (estimador
    'Valor'); 'cv' es el coeficiente de variación en %, con el que INEGI califica la precisión: alta < 15, moderada
    15-30, baja >= 30.
    Es una muestra (6-oct al 14-nov-2025) de población en viviendas particulares habitadas: su población no es la de
    CONAPO y no se usa como denominador de los libros.
    Control: la fila 'Total' de cada archivo municipal debe ser igual a la entidad en el archivo nacional.
    """
    from concurrent.futures import ThreadPoolExecutor

    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    from .common import fetch

    mun = set(municipios().clave_geo)
    ents = sorted({c // 1000 for c in mun})
    temas = list(dict.fromkeys(v[0] for v in EIC.values()))
    archivos = [(t, e, f"eic2025_{t}{'' if e is None else f'_{e:02d}'}.xlsx") for t in temas for e in [None, *ents]]
    faltan = [a for *_, a in archivos if ultima_version(f"inegi/{a}") is None]
    # se bajan en paralelo y se guardan en serie (download escribe el manifiesto)
    nota = "https://www.inegi.org.mx/programas/eic/2025/#tabulados > Tabulados predefinidos"
    with ThreadPoolExecutor(4) as ex:
        for a, b in zip(faltan, ex.map(lambda a: fetch(EIC_BASE + a), faltan)):
            download(EIC_BASE + a, f"inegi/{a}", "INEGI, Encuesta Intercensal 2025, tabulados predefinidos", nota=nota, contenido=b)
    rows, lin, tot = [], [], {}
    for t, e, a in archivos:
        p = ultima_version(f"inegi/{a}")
        wb = load_workbook(p, read_only=True, data_only=True)
        por_hoja: dict[str, dict] = {}
        for k, (tema, hn, hm, *ped) in EIC.items():
            if tema == t:
                por_hoja.setdefault(hn if e is None else hm, {})[k] = tuple(ped)
        for hoja, ped in por_hoja.items():
            for (c, k), (v, cv, r, j) in _eic_hoja(wb[hoja], ped, e is not None).items():
                if e is None:
                    tot[(c, k)] = v
                elif c < 100:
                    if v is None or abs(v - tot[(c, k)]) > 1e-4 * max(1, abs(v)):
                        raise ValueError(f"EIC 2025 {a}: total de la entidad, {k} = {v}; en el nacional = {tot[(c, k)]}")
                    continue
                elif c not in mun:
                    continue
                rows.append({"nivel": "ent" if e is None else "mun", "clave": c, "indicador": k, "valor": v, "cv": cv})
                lin.append({"columna": k, "clave": c, "anio": 2025, "archivo_crudo": _rel(p),
                            "ubicacion": f"hoja '{hoja}', fila {r} (estimador 'Valor'), columna {L(j + 1)} '{EIC[k][4]}'"})
        wb.close()
    df = pd.DataFrame(rows)
    esperado = {"ent": 33 * len(EIC), "mun": len(mun) * len(EIC)}
    if df.nivel.value_counts().to_dict() != esperado or df.duplicated(["clave", "indicador"]).any():
        raise ValueError(f"EIC 2025: se esperaban {esperado} valores; hay {df.nivel.value_counts().to_dict()}")
    return _save(df, "eic2025.csv", lin)
