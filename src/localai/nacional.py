"""Fuentes para LocalAI nacional (todos los municipios del catálogo de INEGI) y RegionAI (32 entidades + Nacional, 2015-2025).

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


def calificados() -> pd.DataFrame:
    """Municipios calificados por Fitch: la lista de config.nacional.municipios, con el nombre y el orden de la base."""
    m = pd.DataFrame(load_config()["nacional"]["municipios"], columns=["clave_geo", "municipio", "estado"])
    m["cve_ent"] = m.clave_geo // 1000
    bad = m[[ENTIDADES[e][0] != s for e, s in zip(m.cve_ent, m.estado)]]
    if len(bad):
        raise ValueError(f"config.nacional.municipios: estado no coincide con la clave: {bad.values.tolist()}")
    return m


CATALOGO_URL = "https://gaia.inegi.org.mx/wscatgeo/v2/mgem/"
_MUN: list[pd.DataFrame] = []


def catalogo_inegi() -> pd.DataFrame:
    """Catálogo vigente de municipios y demarcaciones de INEGI (servicio web del Catálogo Único de Claves de Áreas
    Geoestadísticas, CATALOGO_URL + clave de la entidad, sin token). De aquí salen la Clave_GEO (campo 'cvegeo') y el
    nombre oficial ('nomgeo') de cada municipio. Verificado el 2026-12-28: 2,478 municipios.
    Controles: cvegeo = cve_ent + cve_mun, la entidad es la pedida, vienen todos los registros y ninguna clave se repite."""
    from concurrent.futures import ThreadPoolExecutor

    from .common import fetch

    ents = [e for e in ENTIDADES if e]
    faltan = [e for e in ents if ultima_version(f"inegi/catalogo_municipios_{e:02d}.json") is None]
    with ThreadPoolExecutor(4) as ex:
        for e, b in zip(faltan, ex.map(lambda e: fetch(f"{CATALOGO_URL}{e:02d}"), faltan)):
            download(f"{CATALOGO_URL}{e:02d}", f"inegi/catalogo_municipios_{e:02d}.json",
                     "INEGI, Catálogo Único de Claves de Áreas Geoestadísticas", contenido=b,
                     nota="https://www.inegi.org.mx/servicios/catalogounico.html")
    rows = []
    for e in ents:
        p = ultima_version(f"inegi/catalogo_municipios_{e:02d}.json")
        d = json.loads(p.read_text(encoding="utf-8"))
        if not d.get("datos") or len(d["datos"]) != int(d["numReg"]):
            raise ValueError(f"Catálogo de INEGI, entidad {e:02d}: registros incompletos")
        for k, x in enumerate(d["datos"]):
            if x["cvegeo"] != x["cve_ent"] + x["cve_mun"] or int(x["cve_ent"]) != e or len(x["cvegeo"]) != 5:
                raise ValueError(f"Catálogo de INEGI: clave inconsistente {x['cvegeo']}")
            rows.append({"clave_geo": int(x["cvegeo"]), "nombre_oficial": x["nomgeo"].strip(), "cve_ent": e,
                         "archivo_crudo": _rel(p), "ubicacion": f"datos[{k}] (cvegeo='{x['cvegeo']}'), campo 'nomgeo'"})
    df = pd.DataFrame(rows)
    if not df.clave_geo.is_unique:
        raise ValueError("Catálogo de INEGI: hay claves repetidas")
    return df


def catalogo_entidades() -> dict[int, str]:
    """Catálogo vigente de entidades federativas de INEGI (mismo servicio, /mgee/): clave -> nombre oficial."""
    p = download("https://gaia.inegi.org.mx/wscatgeo/v2/mgee/", "inegi/catalogo_entidades.json",
                 "INEGI, Catálogo Único de Claves de Áreas Geoestadísticas",
                 nota="https://www.inegi.org.mx/servicios/catalogounico.html")
    d = json.loads(p.read_text(encoding="utf-8"))
    if len(d["datos"]) != int(d["numReg"]):
        raise ValueError("Catálogo de entidades de INEGI: registros incompletos")
    return {int(x["cvegeo"]): x["nomgeo"].strip() for x in d["datos"]}


def municipios() -> pd.DataFrame:
    """Todos los municipios del catálogo de INEGI. Primero los calificados por Fitch (nombre y orden de la base) y después
    el resto por Clave_GEO con su nombre oficial. Columnas: clave_geo, municipio, estado, cve_ent, calificado,
    nombre_oficial."""
    if not _MUN:
        cat, cal = catalogo_inegi(), calificados()
        falta = sorted(set(cal.clave_geo) - set(cat.clave_geo))
        if falta:
            raise ValueError(f"Municipios calificados que no están en el catálogo de INEGI: {falta}")
        r = cat[~cat.clave_geo.isin(cal.clave_geo)].sort_values("clave_geo")
        r = r.assign(municipio=r.nombre_oficial, estado=r.cve_ent.map(lambda e: ENTIDADES[e][0]), calificado=False)
        cal = cal.assign(calificado=True).merge(cat[["clave_geo", "nombre_oficial"]], on="clave_geo")
        cols = ["clave_geo", "municipio", "estado", "cve_ent", "calificado", "nombre_oficial"]
        _MUN.append(pd.concat([cal[cols], r[cols]], ignore_index=True))
    return _MUN[0].copy()


def _exigir_calificados(claves, fuente: str) -> None:
    """Los municipios calificados deben venir en la fuente; en el resto, lo que la fuente no publica queda vacío."""
    falta = sorted(set(calificados().clave_geo) - {int(c) for c in claves})
    if falta:
        raise ValueError(f"{fuente}: faltan municipios calificados: {falta}")


def catalogo_mun() -> pd.DataFrame:
    """Lista de municipios de LocalAI (catalogo_mun.csv) con el origen de cada clave."""
    cat = catalogo_inegi()
    catalogo_entidades()
    lin = [{"columna": "clave_geo", "clave": r.clave_geo, "anio": None, "archivo_crudo": r.archivo_crudo,
            "ubicacion": r.ubicacion} for r in cat.itertuples()]
    _MUN.clear()
    return _save(municipios(), "catalogo_mun.csv", lin)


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
    """Empata por nombre cada municipio calificado contra el catálogo oficial. Devuelve notas."""
    cat = catalogo_nacional()
    notas, malos = [], []
    for r in calificados().itertuples():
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
    if (g.n != 2).any():
        raise ValueError("CONAPO RM: hay municipios sin HOMBRES + MUJERES")
    _exigir_calificados(g.index.get_level_values(0), "CONAPO RM")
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


# --------------------------------------------------------------------------------------------- ITAEE
ITAEE_URL = "https://www.inegi.org.mx/contenidos/programas/itaee/2018/tabulados/ori/tabulados_ITAEE.zip"
ITAEE_TABLA = "Serie detallada|Actividades económicas por entidad federativa|Total de la economía"
ITAEE_PER = {"T1": "T1", "T2": "T2", "T3": "T3", "T4": "T4", "6 Meses": "6M", "9 Meses": "9M", "Anual": "A"}


def itaee_ent() -> pd.DataFrame:
    """INEGI, Indicador Trimestral de la Actividad Económica Estatal (ITAEE), base 2018, series originales, total de la
    economía -> itaee_ent.csv (cve_ent, anio, periodo, indice, var_publicada, estatus). periodo: T1-T4, 6M y 9M
    (acumulados) y A (anual). Desde 2014 (para el crecimiento de 2015) hasta el último trimestre publicado.

    'Todos en formato zip' de https://www.inegi.org.mx/programas/itaee/2018/#tabulados. El zip trae 'indice_archivos.txt', con el que se
    ubica el cuadro (hoy ITAEE_3.xlsx), hoja 'Tabulado': fila 5 = año, fila 6 = periodo (con R revisado o P preliminar); bloques
    'Índice de volumen físico, base 2018=100' y 'Variación porcentual anual'. Verificado el 2026-12-28. Los archivos
    sueltos .../ori/ITAEE_n.xlsx de esa misma carpeta no sirven: están congelados en 2023."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    p = download(ITAEE_URL, "inegi/tabulados_ITAEE.zip", "INEGI, ITAEE base 2018, tabulados predefinidos (series originales)",
                 nota="https://www.inegi.org.mx/programas/itaee/2018/#tabulados")
    rel, z = _rel(p), zipfile.ZipFile(p)
    ligas = [x.strip().split("|", 1) for x in z.read("indice_archivos.txt").decode("utf-8-sig").splitlines() if "|" in x]
    tabla = [a for a, t in ligas if _norm(t) == _norm(ITAEE_TABLA)]
    if len(tabla) != 1:
        raise ValueError(f"ITAEE: el índice del zip trae {len(tabla)} cuadros '{ITAEE_TABLA}'")
    F = [list(f) for f in load_workbook(io.BytesIO(z.read(tabla[0])), read_only=True, data_only=True)["Tabulado"].iter_rows(values_only=True)]
    if not str(F[2][0]).rstrip().endswith("Total de la economía"):
        raise ValueError(f"ITAEE: {tabla[0]} no es el cuadro esperado: {F[2][0]}")
    cols, y = {}, None                       # (año, periodo) -> (columna, estatus)
    for j, (a, b) in enumerate(zip(F[4], F[5])):
        m = re.match(r"(\d{4})", str(a or ""))
        y = int(m.group(1)) if m else y
        m = re.fullmatch(r"(T[1-4]|6 Meses|9 Meses|Anual)([RP]?)", str(b or "").strip())
        if m and y:
            cols[(y, ITAEE_PER[m.group(1)])] = (j, m.group(2))
    filas = {}
    for campo, titulo in (("indice", "Índice de volumen físico"), ("var_publicada", "Variación porcentual anual")):
        ini = next(i for i, f in enumerate(F) if str(f[0] or "").strip().startswith(titulo))
        filas[campo] = {cve_ent(str(F[i][0]).strip()): i for i in range(ini + 1, ini + 34)}
        if sorted(filas[campo]) != list(range(33)):
            raise ValueError(f"ITAEE: bloque '{titulo}' incompleto")
    num = lambda v: float(v) if isinstance(v, (int, float)) else None  # noqa: E731
    rows, lin = [], []
    for (y, per), (j, est) in cols.items():
        if y < 2014 or num(F[filas["indice"][0]][j]) is None:        # periodo todavía sin publicar
            continue
        for c in range(33):
            i, v = filas["indice"][c], num(F[filas["indice"][c]][j])
            if v is None:
                raise ValueError(f"ITAEE {y} {per}: sin dato en {ENTIDADES[c][0]}")
            rows.append({"cve_ent": c, "anio": y, "periodo": per, "indice": v, "var_publicada": num(F[filas["var_publicada"][c]][j]),
                         "estatus": est})
            lin.append({"columna": f"indice:{per}", "clave": c, "anio": y, "archivo_crudo": rel,
                        "ubicacion": f"{tabla[0]}, hoja 'Tabulado', fila {i + 1} ('{str(F[i][0]).strip()}'), columna {L(j + 1)} ({y} {F[5][j]})"})
    return _save(pd.DataFrame(rows), "itaee_ent.csv", lin)


# --------------------------------------------------------------------------------------------- Censos Económicos
CE_BASE = "https://www.inegi.org.mx/contenidos/programas/ce/2024/datosabiertos/"


def ce_mun() -> pd.DataFrame:
    """INEGI, Censos Económicos 2024 (referencia 2023), datos abiertos por entidad
    (CE_BASE + conjunto_de_datos_ce_{abrev}_2024_csv.zip, miembro conjunto_de_datos/tr_ce_{abrev}_2024.csv).
    Fila por municipio: E04 = municipio, CODIGO='TOTAL DE SECTOR', ID_ESTRATO vacío; columnas A131A (VACB, millones
    de pesos) y UE. Total estatal: misma fila con E04 vacío. Se guarda también la suma de TODOS los municipios del
    estado para validar que reproduce el total estatal publicado. Vacío = confidencial, nunca se vuelve cero."""
    mun = municipios()
    claves = set(mun.clave_geo)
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
            if clave not in claves:
                continue
            rows.append({"clave_geo": clave, "vacb_2023": num(r.A131A), "ue_2023": num(r.UE)})
            for campo, cc in (("vacb_2023", "A131A"), ("ue_2023", "UE")):
                lin.append({"columna": campo, "clave": clave, "anio": None, "archivo_crudo": rel,
                            "ubicacion": f"{miembro}, fila {r.fila_csv} (E04='{r.E04}', CODIGO='TOTAL DE SECTOR', "
                                         f"ID_ESTRATO vacío), columna '{cc}'"})
    df = pd.DataFrame(rows).sort_values("clave_geo")
    _exigir_calificados(df.clave_geo, "CE 2024")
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
        v = v[(v[["ocupados", "informales"]] != "").all(axis=1)]
        _exigir_calificados(v.index, f"ILMM {anio}")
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
    _exigir_calificados(df.dropna().clave_geo, "IMM/CONEVAL")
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
# Nombres de CE166 que no son el oficial de INEGI ni el de CONAPO -> clave INEGI. Los dos pares de Mixtepec se distinguen
# por su distrito (CONAPO los publica como '-Dto. 08', '-Dto. 26' y '-Dto. 22'). 20566 se llamaba Zapotitlán del Río: es el
# único municipio de Oaxaca que queda sin empatar en las dos listas.
ALIAS_BANXICO = {
    (11, "dolores hidalgo cuna de la independencia nal"): 11014, (14, "tlaquepaque"): 14098, (19, "carmen"): 19010,
    (20, "san juan mixtepec distr 08"): 20208, (20, "san juan mixtepec distr 26"): 20209,
    (20, "san pedro mixtepec distr 22"): 20318, (20, "san pedro mixtepec distr 26"): 20319,
    (20, "tezoatlan de segura y luna"): 20549, (20, "zapotitlan del rio"): 20566,
}


def _clave_banxico(e: int, nombre: str, nombres: dict[int, set[str]]) -> int | None:
    """Clave INEGI de un renglón municipal de CE166. nombres: clave -> nombres oficiales normalizados de esa entidad."""
    nn = _norm(nombre)
    if (e, nn) in ALIAS_BANXICO:
        return ALIAS_BANXICO[(e, nn)]
    # Banxico abrevia 'Gral.' y, en algunos estados, 'Dr.'
    for x in dict.fromkeys([nn, re.sub(r"^gral ", "general ", re.sub(r"^dr ", "doctor ", nn))]):
        ex = [k for k, v in nombres.items() if x in v]
        if ex:
            return ex[0] if len(ex) == 1 else None
    pre = [k for k, v in nombres.items() if any(x.startswith(nn + " ") for x in v)]
    return pre[0] if len(pre) == 1 else None


def remesas() -> pd.DataFrame:
    """Banxico SIE, cuadro CE166 'Ingresos por remesas, distribución por municipio' (trimestral, millones de USD,
    cifras preliminares sujetas a revisión). Remesas del año = suma de los 4 trimestres (fechas 01/01, 01/04, 01/07,
    01/10); si falta uno, vacío.
      - Entidades: renglones nodo_1_k del HTML (SE29670 Aguascalientes ... SE29701 Zacatecas), 2015-2025.
      - Nacional: SE27803 'Remesas Familiares Total', mensual, suma de 12 meses (no está en CE166).
      - Municipios: renglones hijos del estado; nombre Banxico -> clave INEGI empatando contra los nombres oficiales
        del estado (INEGI y CONAPO; exacto sin acentos, prefijo único o ALIAS_BANXICO). 2024 y 2025. Se guarda también
        el renglón 'No identificado' de cada estado para comprobar que municipios + no identificado = estado.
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
    mun_sid, noid, sin_clave = {}, {}, []
    for e in range(1, 33):
        nombres = {int(r.clave_geo): {_norm(r.nombre_oficial)} | ({_norm(cat[r.clave_geo][0])} if r.clave_geo in cat else set())
                   for r in mun[mun.cve_ent == e].itertuples()}
        for n, sid, nom in nodos:
            if not n.startswith(nodo_de[ent_sid[e]] + "_"):
                continue
            if _norm(nom) == "no identificado":
                noid[e] = (sid, nom)
                continue
            k = _clave_banxico(e, nom, nombres)
            if k is None:
                sin_clave.append(f"{ENTIDADES[e][0]}: {nom}")
            elif k in mun_sid:
                raise ValueError(f"CE166: clave {k} empata con dos series ({mun_sid[k][1]!r} y {nom!r})")
            else:
                mun_sid[k] = (sid, nom)
    if sin_clave:
        raise ValueError(f"CE166: renglones sin municipio de INEGI: {sin_clave[:10]}")
    _exigir_calificados(set(mun_sid) | set(SIN_SERIE_BANXICO), "CE166")

    def lotes(ids, n=10):
        return [ids[i:i + n] for i in range(0, len(ids), n)]

    # metadatos
    # periodicidad y unidad se comprueban en las entidades y los municipios calificados (mismo cuadro)
    ids_m = [mun_sid[k][0] for k in sorted(calificados().clave_geo) if k in mun_sid]
    meta = {}
    for n, l in enumerate(lotes(list(ent_sid.values())) + lotes(ids_m), 1):
        for s in _bmx(",".join(l), f"CE166_nac_metadatos_{n}", f"metadatos CE166, lote {n}"):
            meta[s["idSerie"]] = s
    for sid in list(ent_sid.values()) + ids_m:
        m = meta.get(sid)
        if not m or m["periodicidad"] != "Trimestral" or m["unidad"] != "Millones de Dólares":
            raise ValueError(f"CE166 {sid}: metadatos inesperados {m}")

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
    # municipios y 'No identificado' de cada estado, de 20 en 20 (máximo de la API)
    de_sid = {sid: nom for sid, nom in [*mun_sid.values(), *noid.values()]}
    for n, l in enumerate(lotes(sorted(de_sid), 20), 1):
        crudo = f"CE166_mun_{anios_l[0]}_{anios_l[-1]}_{n}"
        ss = _bmx(f"{','.join(l)}/datos/{anios_l[0]}-01-01/{anios_l[-1]}-12-31", crudo, f"datos CE166 municipios, lote {n}")
        if {s_["idSerie"] for s_ in ss} != set(l):
            raise ValueError(f"CE166 municipios, lote {n}: faltan series")
        sm = _sumas_trim(ss, anios_l)
        for k, s_ in enumerate(ss):
            sid = s_["idSerie"]
            if not _norm(s_["titulo"]).endswith(_norm(de_sid[sid])):
                raise ValueError(f"CE166 {sid}: título {s_['titulo']!r} no termina en {de_sid[sid]!r}")
            ubic[sid], sums[sid] = (_BMX_REL[crudo], k), sm[sid]
    for e, (sid, nom) in noid.items():
        rows += [{"nivel": "noid", "clave": e, "anio": y, "remesas_usd_mill": sums[sid][y][0]} for y in anios_l]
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


# Resto de los centros DataTur -> (entidad, nombre oficial del municipio). La clave se busca en el catálogo de INEGI. Las
# localidades se ubicaron en el catálogo de localidades de INEGI (Akumal en Tulum, Creel en Bocoyna, Tapijulapa en Tacotalpa,
# Chichén Itzá en Tinum, Puerto Arista en Tonalá, Nuevo Nayarit en Bahía de Banderas) y Uxmal en INAH (Santa Elena).
CENTROS_RESTO = {
    "Bahías de Huatulco": (20, "Santa María Huatulco"), "Loreto": (3, "Loreto"), "Ixtapa": (12, "Zihuatanejo de Azueta"),
    "Zihuatanejo": (12, "Zihuatanejo de Azueta"), "Akumal": (23, "Tulum"), "Isla Mujeres": (23, "Isla Mujeres"),
    "San Felipe": (2, "San Felipe"), "Tonalá Puerto Arista": (7, "Tonalá"), "Nuevo Nayarit": (18, "Bahía de Banderas"),
    "Acapulco": (12, "Acapulco de Juárez"), "Manzanillo": (6, "Manzanillo"), "Puerto Vallarta": (14, "Puerto Vallarta"),
    "Aguascalientes": (1, "Aguascalientes"), "Colima": (6, "Colima"), "Comitán de Domínguez": (7, "Comitán de Domínguez"),
    "El Fuerte": (25, "El Fuerte"), "León": (11, "León"), "Mérida": (31, "Mérida"), "Oaxaca": (20, "Oaxaca de Juárez"),
    "Pachuca": (13, "Pachuca de Soto"), "Palenque": (7, "Palenque"), "Salamanca": (11, "Salamanca"),
    "San Cristóbal de las Casas": (7, "San Cristóbal de las Casas"), "San Juan de los Lagos": (14, "San Juan de los Lagos"),
    "Taxco": (12, "Taxco de Alarcón"), "Tequisquiapan": (22, "Tequisquiapan"), "Tlaxcala": (29, "Tlaxcala"),
    "Toluca": (15, "Toluca"), "Tuxtla Gutiérrez": (7, "Tuxtla Gutiérrez"), "Xalapa": (30, "Xalapa"),
    "Ciudad Juárez": (8, "Juárez"), "Tecate": (2, "Tecate"), "Monterrey": (19, "Monterrey"), "Atlixco": (21, "Atlixco"),
    "Bustamante": (19, "Bustamante"), "Chapala": (14, "Chapala"), "Chichén Itzá": (31, "Tinum"),
    "Chignahuapan": (21, "Chignahuapan"), "Cuernavaca": (17, "Cuernavaca"), "Cuetzalán": (21, "Cuetzalan del Progreso"),
    "El Oro": (15, "El Oro"), "Ensenada": (2, "Ensenada"), "Hidalgo del Parral": (8, "Hidalgo del Parral"),
    "Huasca de Ocampo": (13, "Huasca de Ocampo"), "Huauchinango": (21, "Huauchinango"), "Huichapan": (13, "Huichapan"),
    "Ixtapan de la Sal": (15, "Ixtapan de la Sal"), "Izamal": (31, "Izamal"), "Izúcar de Matamoros": (21, "Izúcar de Matamoros"),
    "Jerez": (32, "Jerez"), "Linares": (19, "Linares"), "Nuevo Casas Grandes": (8, "Nuevo Casas Grandes"),
    "Pahuatlán": (21, "Pahuatlán"), "Real del Monte": (13, "Mineral del Monte"), "San Andrés Cholula": (21, "San Andrés Cholula"),
    "San Martín Texmelucan": (21, "San Martín Texmelucan"), "San Pedro Cholula": (21, "San Pedro Cholula"),
    "San Sebastián del Oeste": (14, "San Sebastián del Oeste"), "Santiago": (19, "Santiago"), "Sombrerete": (32, "Sombrerete"),
    "Tampico": (28, "Tampico"), "Tapachula": (7, "Tapachula"), "Tehuacán": (21, "Tehuacán"), "Teziutlán": (21, "Teziutlán"),
    "Tlatlauquitepec": (21, "Tlatlauquitepec"), "Tula de Allende": (13, "Tula de Allende"),
    "Tuxtepec": (20, "San Juan Bautista Tuxtepec"), "Uxmal": (31, "Santa Elena"), "Valladolid": (31, "Valladolid"),
    "Xicotepec": (21, "Xicotepec"), "Zacatlán": (21, "Zacatlán"), "San Quintín": (2, "San Quintín"),
    "Capulálpam de Méndez": (20, "Capulálpam de Méndez"), "San Pablo Villa de Mitla": (20, "San Pablo Villa de Mitla"),
    "San Pedro y San Pablo Teposcolula": (20, "San Pedro y San Pablo Teposcolula"),
    "Tetela de Ocampo": (21, "Tetela de Ocampo"), "Villa del Carbón": (15, "Villa del Carbón"),
    "Tecozautla": (13, "Tecozautla"), "Coatepec": (30, "Coatepec"), "Orizaba": (30, "Orizaba"),
    "Chiapa de Corzo": (7, "Chiapa de Corzo"), "Huejotzingo": (21, "Huejotzingo"), "Tapijulapa": (27, "Tacotalpa"),
    "Apizaco": (29, "Apizaco"), "Huamantla": (29, "Huamantla"), "Ajacuba": (13, "Ajacuba"),
    "Atotonilco el Grande": (13, "Atotonilco el Grande"), "Zimapán": (13, "Zimapán"),
    "General Zaragoza": (19, "General Zaragoza"), "Batopilas": (8, "Batopilas de Manuel Gómez Morín"),
    "Creel": (8, "Bocoyna"), "Guachochi": (8, "Guachochi"), "Tepotzotlán": (15, "Tepotzotlán"),
    "Atotonilco de Tula": (13, "Atotonilco de Tula"),
    # Solo reportaron antes de 2024. El gobierno de Sinaloa publica a El Rosario y Escuinapa entre sus centros DataTur (Anexo
    # Estadístico 2020 y fichas municipales de estadisticas.sinaloa.gob.mx); la ficha de Escuinapa trae los 88,637 turistas de 2020.
    "El Rosario": (25, "Rosario"), "Escuinapa": (25, "Escuinapa"), "Huautla de Jimenez": (20, "Huautla de Jiménez"),
}
# Centros que abarcan varios municipios: no se reparten, porque DataTur no publica cuánto toca a cada uno.
CENTROS_VARIOS = {
    "Ciudad de México", "Veracruz-Boca del Río", "Puerto Escondido", "Otros Riviera Maya", "Otros Riviera Nayarit",
    "Otros Ixtapa - Zihuatanejo", "Ixtapa Zihuatanejo", "Costalegre", "Barrancas del cobre", "Istmo de Tehuantepec",
    "Municipios de Durango", "Municipios de Morelos", "Región Mixteca",
}
# El compendio no dice el estado y el nombre puede ser de Hidalgo (municipio) o de Veracruz (localidad): no se asigna.
CENTROS_AMBIGUOS = {"Zempoala"}


def centros() -> dict[str, int]:
    """Centro turístico DataTur -> clave INEGI del municipio donde está."""
    m = municipios()
    ind = {(r.cve_ent, _norm(r.nombre_oficial)): int(r.clave_geo) for r in m.itertuples()}
    malos = [c for c, (e, nom) in CENTROS_RESTO.items() if (e, _norm(nom)) not in ind]
    if malos:
        raise ValueError(f"DataTur: centros cuyo municipio no está en el catálogo de INEGI: {malos}")
    return {**CENTROS, **{c: ind[(e, _norm(nom))] for c, (e, nom) in CENTROS_RESTO.items()}}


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


def anios_turismo() -> list[int]:
    """Años de turismo por centro: de nacional.turismo_desde al del Compendio vigente (crece solo con cada edición)."""
    return list(range(load_config()["nacional"]["turismo_desde"], ediciones.cargar()["cetm"]["anio"] + 1))


def geografia() -> pd.DataFrame:
    """Superficie, región, metrópoli, frontera y centro turístico: ver geografia.py."""
    from .geografia import geografia as g

    return g()


def turismo() -> pd.DataFrame:
    """SECTUR DataTur, Compendio Estadístico del Turismo en México 2025 (publicado 2026-12-01), crudo sectur/CETM2025.zip.
      - Municipios: CETM2025/CETM/5_1.xlsx (centros turísticos), columnas 'Total AAAA' (desde nacional.turismo_desde) de las hojas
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
    for libro, etiqueta, anios, nivel in (("5_1.xlsx", "Centro Turístico", anios_turismo(), "centro"),
                                          ("6_2.xlsx", "Etiquetas de fila",
                                           sorted({*cfg["nacional"]["anios_regionai"], *anios_turismo()}), "ent")):
        m = next((n for n in z.namelist() if re.fullmatch(rf"CETM\d{{4}}/CETM/{re.escape(libro)}", n)), None)
        if m is None:
            raise ValueError(f"Compendio {ed['anio']}: no trae CETM*/CETM/{libro}; revisar la estructura del ZIP")
        wb = load_workbook(io.BytesIO(z.read(m)), read_only=True, data_only=True)
        v = _vistas(wb, H, anios, etiqueta)
        claves = centros() if nivel == "centro" else {k: cve_ent(k) for k in v}
        if nivel == "centro":      # centros con datos que no se asignan a un municipio: se listan en la validación
            for nombre in v:
                if nombre not in claves and "otal" not in nombre:
                    rows += [{"nivel": "sin_asignar", "nombre": nombre, "clave": None, "anio": y,
                              "llegada_turistas": v[nombre][y]["llegada"][0] or None} for y in anios]
        for nombre, clave in claves.items():
            if nombre not in v:
                if nombre in CENTROS_RESTO:
                    continue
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
    entidades."""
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
    https://www.gob.mx/se/acciones-y-programas/competitividad-y-normatividad-inversion-extranjera-directa.
    Hoja 'EF por Tipo de Inversión': fila 3 = año, fila 4 = trimestre, filas de entidad (sin las sub-filas 'Nuevas
    inversiones', 'Reinversión de utilidades', 'Cuentas entre compañías'); millones de USD corrientes. Los flujos son
    'trimestrales acumulados desde el inicio de cada año' (título de la hoja), así que el anual = trimestre 4.
    'Total general' = Nacional y se valida que sea la suma de las 32 entidades.

    Cifras actualizadas vs originalmente publicadas: los comunicados e informes de la SE comparan cifras ORIGINALMENTE
    publicadas (ied_original_ent). Esta base usa la serie actualizada, que la SE revisa en cada edición conforme llegan
    notificaciones al RNIE."""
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
def _enoe_zip(anio: int, trim: int) -> Path | None:
    """ZIP de microdatos ya descargado de ese trimestre, o None."""
    for n in (f"enoe_{anio}_trim{trim}_csv.zip", f"enoe_n_{anio}_trim{trim}_csv.zip", f"{anio}trim{trim}_csv.zip"):
        p = ultima_version(f"inegi/{n}")
        if p is not None:
            return p
    return None


def _col(c: str) -> str:
    """Nombre de columna limpio: algunos trimestres (2T 2022) traen la marca BOM de UTF-8 al inicio del archivo."""
    return c.replace("\ufeff", "").replace("\u00ef\u00bb\u00bf", "").strip().strip('"').lower()


def til1_microdatos(p: Path) -> pd.DataFrame:
    """TIL1 de un trimestre calculada con los microdatos de la ENOE (INEGI, ediciones.ENOE_BASE), tabla SDEMT:
    ocupados = clase2 = 1 con entrevista completa (r_def = 0), residentes habituales (c_res 1 o 3) y 15 a 98 años;
    informales = ocupados con emp_ppal = 1; tasa = Σ factor(informales) / Σ factor(ocupados) × 100. El factor es
    fac_tri desde 2020 3T y fac hasta 2020 1T.
    Devuelve cve_ent (0 = Nacional), ocupados, informales, archivo_crudo y ubicacion."""
    z = zipfile.ZipFile(p)
    m = next(n for n in z.namelist() if re.search(r"sdemt\w*\.csv$", n, re.I))
    with z.open(m) as f:
        cols = [_col(c) for c in f.readline().decode("latin-1").split(",")]
    fac = "fac_tri" if "fac_tri" in cols else "fac"
    usar = ["cve_ent" if "cve_ent" in cols else "ent", "clase2", "emp_ppal", fac, "r_def", "c_res", "eda"]
    if not set(usar) <= set(cols):
        raise ValueError(f"ENOE {p.name}: faltan columnas {sorted(set(usar) - set(cols))} en {m}")
    with z.open(m) as f:
        d = pd.read_csv(f, encoding="latin-1", usecols=lambda c: _col(c) in usar, low_memory=False)
    d.columns = [_col(c) for c in d.columns]
    d = d.rename(columns={"ent": "cve_ent"}).apply(pd.to_numeric, errors="coerce")
    oc = d[(d.r_def == 0) & d.c_res.isin([1, 3]) & d.eda.between(15, 98) & (d.clase2 == 1)]
    g = pd.DataFrame({"ocupados": oc.groupby("cve_ent")[fac].sum(),
                      "informales": oc[oc.emp_ppal == 1].groupby("cve_ent")[fac].sum()})
    if sorted(g.index.astype(int)) != list(range(1, 33)) or g.isna().any().any():
        raise ValueError(f"ENOE {p.name}: no vienen las 32 entidades en {m}")
    g.loc[0] = g.sum()
    g = g.sort_index().rename_axis("cve_ent").reset_index().astype({"cve_ent": int})
    g["archivo_crudo"] = _rel(p)
    g["ubicacion"] = (f"{m}: Σ {fac} con emp_ppal=1 / Σ {fac} de ocupados (clase2=1, r_def=0, c_res 1 o 3, eda 15-98), "
                      + g.cve_ent.map(lambda e: "32 entidades" if e == 0 else f"entidad {e}"))
    return g


def til1_trimestral() -> pd.DataFrame:
    """TIL1 de cada trimestre de los años de RegionAI, del primero al último publicado (til1_trimestral.csv). Baja de
    INEGI los microdatos que falten y calcula solo los trimestres que no estaban calculados."""
    from concurrent.futures import ThreadPoolExecutor

    from .common import fetch

    ed = ediciones.cargar()["enoe"]
    # La ENOE no se levantó en el 2T de 2020 (pandemia).
    trims = [(y, q) for y in load_config()["nacional"]["anios_regionai"] for q in range(1, 5)
             if (y, q) != (2020, 2) and (y, q) <= (ed["anio"], ed["trim"])]
    cache = PN / "til1_trimestral.csv"
    hechos = pd.read_csv(cache) if cache.exists() else pd.DataFrame(columns=["archivo_crudo"])
    partes = []
    with ThreadPoolExecutor(4) as ex:
        for i in range(0, len(trims), 4):         # de 4 en 4: se baja y se calcula en paralelo, se guarda en serie
            lote = trims[i:i + 4]
            zips = {t: _enoe_zip(*t) for t in lote}
            faltan = [t for t in lote if zips[t] is None]
            urls = list(ex.map(lambda t: ediciones.enoe_url(*t), faltan))
            if None in urls:
                raise ValueError(f"ENOE: INEGI no entrega los microdatos de {faltan[urls.index(None)]}")
            for t, u, b in zip(faltan, urls, ex.map(fetch, urls)):
                zips[t] = download(u, "inegi/" + u.rsplit("/", 1)[1], f"INEGI, ENOE microdatos {t[0]} {t[1]}T",
                                   nota="https://www.inegi.org.mx/programas/enoe/15ymas/#microdatos", contenido=b)
            nuevos = [t for t in lote if _rel(zips[t]) not in set(hechos.archivo_crudo)]
            partes += [d.assign(anio=t[0], trim=t[1]) for t, d in zip(nuevos, ex.map(lambda t: til1_microdatos(zips[t]), nuevos))]
            partes += [hechos[hechos.archivo_crudo == _rel(zips[t])] for t in lote if t not in nuevos]
            if nuevos:
                print(f"           ENOE: {min(i + 4, len(trims))} de {len(trims)} trimestres", flush=True)
    df = pd.concat(partes, ignore_index=True).sort_values(["anio", "trim", "cve_ent"])
    df["til1"] = 100 * df.informales.astype(float) / df.ocupados.astype(float)
    PN.mkdir(parents=True, exist_ok=True)
    df.to_csv(cache, index=False, encoding="utf-8")
    return df


def informalidad_ent() -> pd.DataFrame:
    """Tasa de informalidad laboral 1 (TIL1) por entidad = promedio simple de los trimestres publicados del año, cada uno
    calculado con los microdatos oficiales de la ENOE (til1_trimestral). 2020 tiene 3 trimestres porque la ENOE no se
    levantó en el 2T.
    INEGI publica esta serie por entidad solo en un tabulado interactivo sin descarga directa (Infolaboral) y su API de
    indicadores trae la TIL1 nacional, no la estatal; por eso se calcula. El 2026-12-23 se comparó con ese tabulado:
    mismos valores en las 33 áreas de los 43 trimestres de 2015 a 2025 (diferencia de redondeo, < 1e-6 pp).
    Contrastes automáticos en la validación: ocupados = PEA − desocupados de la API de INEGI en cada trimestre, y
    1T = ILMM estatal."""
    t = til1_trimestral()
    rows, lin = [], []
    for (e, y), g in t.groupby(["cve_ent", "anio"]):
        rows.append({"cve_ent": int(e), "anio": int(y), "tasa_informalidad": g.til1.mean(), "trimestres": len(g)})
        lin.append({"columna": "tasa_informalidad", "clave": int(e), "anio": int(y),
                    "archivo_crudo": " + ".join(g.archivo_crudo),
                    "ubicacion": "TIL1, promedio de " + "; ".join(f"{y} {x.trim}T ({x.ubicacion}) = {x.til1}"
                                                                  for x in g.itertuples())})
    df = pd.DataFrame(rows)
    falta = {(e, y) for e in ENTIDADES for y in load_config()["nacional"]["anios_regionai"]} - set(zip(df.cve_ent, df.anio))
    if falta:
        raise ValueError(f"Informalidad: faltan {sorted(falta)[:10]}")
    return _save(df, "informalidad_ent.csv", lin)


def ied_original_ent() -> pd.DataFrame:
    """Secretaría de Economía, IED por entidad con cifras ORIGINALMENTE PUBLICADAS al cierre de cada trimestre
    (edición 3T 2026, archivo 11A). Hoja 'EF por Tipo de Inversión', misma estructura que la serie
    actualizada; cubre 2018 1T - 2026 3T. Anual = trimestre 4 (acumulado del año) = cifra con que la SE anunció cada
    año. Solo se usa como contraste en la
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
    revisión del Edomex 2024."""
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
    if (df.nivel == "ent").sum() != 33:
        raise ValueError(f"RS 2025: se esperaban 33 entidades; hay {df.nivel.value_counts().to_dict()}")
    _exigir_calificados(df[df.nivel == "mun"].clave, "RS 2025")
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
        ini, insuficiente = 1, False
        if municipal:
            ini, m = 2, re.match(r"(\d{3})\b", _limpio(f[1]))
            if m:
                clave = clave * 1000 + int(m.group(1))
                insuficiente = _limpio(f[1]).endswith("**")
            elif _limpio(f[1]) != "Total":
                continue
        cats = [_limpio(x) for x in f[ini:i_est]]
        for k, (_, _, cat) in pedidos.items():
            if cats != ([cat] if cat else ["Total"] * len(cats)):
                continue
            v = f[icol[k]]
            v = float(v) if re.fullmatch(r"-?\d+(\.\d+)?(e-?\d+)?", _limpio(v), re.I) else None
            if insuficiente and v == 0:       # '** Municipio con muestra insuficiente': INEGI rellena con ceros, no es un dato
                v = None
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
    Los municipios marcados '**' (muestra insuficiente) traen 0 en casi todas las columnas; ese 0 no es un dato y la celda
    queda vacía. Solo se conservan los valores que INEGI sí publica para ellos (población, edad mediana, dependencia).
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
    if (df.nivel == "ent").sum() != 33 * len(EIC) or df.duplicated(["clave", "indicador"]).any():
        raise ValueError(f"EIC 2025: valores faltantes o repetidos; hay {df.nivel.value_counts().to_dict()}")
    n = df[df.nivel == "mun"].groupby("clave").indicador.nunique()
    _exigir_calificados(n[n == len(EIC)].index, "EIC 2025")
    return _save(df, "eic2025.csv", lin)


# --------------------------------------------------------------------------------------------- IMSS
IMSS_DICC = ("https://datos.imss.gob.mx/dataset/e542fbce-18c2-4444-9ffc-1bde69694115/resource/"
             "d54dafd6-d977-45f7-9d68-1962c93d4113/download/diccionario_de_datos_1.xlsx")
IMSS_FUENTE = "IMSS, Portal de Datos Abiertos (datos.imss.gob.mx)"
IMSS_COLS = ["cve_entidad", "cve_municipio", "ta", "ta_sal", "masa_sal_ta"]


def _imss_archivo(anio: int, url: str) -> Path:
    """CSV de diciembre de ese año, guardado comprimido (.csv.gz) tal como lo entrega el servidor."""
    import time

    from .common import fetch_gz

    nombre = f"imss/asg-{anio}-12-31.csv.gz"
    p = ultima_version(nombre)
    if p is None:
        print(f"           IMSS: bajando diciembre de {anio} (unos 50 MB, unos 3 minutos)", flush=True)
        time.sleep(ediciones.IMSS_ESPERA)
        b, h, n = fetch_gz(url)
        p = download(url, nombre, IMSS_FUENTE, contenido=b, nota=f"asegurados, cierre de diciembre {anio}; CSV original: {n} bytes, SHA256 {h}")
    return p


def _imss_sumas(p: Path) -> pd.DataFrame:
    """Suma del archivo completo por entidad y clave municipal del IMSS. Columna 'repetidos': renglones de más que se
    ignoraron (ver _imss_validos)."""
    def leer(filas=None):
        partes, malos = [], 0
        with pd.read_csv(p, sep="|", encoding="latin-1", usecols=IMSS_COLS + ["masa_sal_tpc"], chunksize=1_000_000, nrows=filas,
                         dtype={"cve_entidad": "Int16", "cve_municipio": str}) as lector:
            for b in lector:
                malos += int(b.masa_sal_tpc.isna().sum())        # última columna vacía = renglón cortado
                b["cve_municipio"] = b.cve_municipio.fillna("").str.strip()
                partes.append(b.groupby(["cve_entidad", "cve_municipio"])[["ta", "ta_sal", "masa_sal_ta"]].sum())
        return pd.concat(partes).groupby(level=[0, 1]).sum().reset_index(), malos

    s, malos = leer()
    rep = 0
    if malos:
        validos, rep = _imss_validos(p)
        s, malos = leer(validos)
        if malos:
            raise ValueError(f"{p.name}: renglones cortados")
    s["ta"], s["ta_sal"], s["cve_entidad"] = s.ta.astype("int64"), s.ta_sal.astype("int64"), s.cve_entidad.astype(int)
    return s.assign(repetidos=rep)


def _imss_validos(p: Path) -> tuple[int, int]:
    """(renglones válidos, renglones repetidos) de un archivo con un renglón cortado. El de diciembre de 2022 se publicó con su
    final duplicado: tras el último renglón hay uno cortado y luego otra vez los 890 anteriores, que suman 25,367 puestos de
    más (comprobado el 2026-12-28: sin ellos da 21,372,896, la cifra del comunicado 009/2023 del IMSS). Solo se acepta ese caso,
    con la repetición idéntica; cualquier otro daño detiene la lectura."""
    import gzip
    from collections import deque

    previas, cola, corte = deque(maxlen=100_000), [], None
    with gzip.open(p, "rb") as f:
        n = next(f).count(b"|")
        for i, linea in enumerate(f):
            if corte is not None:
                cola.append(linea)
            elif linea.count(b"|") != n:
                corte = i
            else:
                previas.append(linea)
    if corte is None or not cola or list(previas)[-len(cola):] != cola:
        raise ValueError(f"{p.name}: el archivo del IMSS viene dañado (renglón {(corte or 0) + 2}); no se usa")
    return corte, len(cola)


# Claves del diccionario del IMSS cuyo nombre no es el de un municipio de INEGI, o que comparten nombre dentro del estado.
# Localidades del catálogo de INEGI: Isla de Cedros es la 020010124 (Ensenada); Santa Ana Pacueco, la 110230288 (Pénjamo).
# San Pedro Mixtepec (Oaxaca) son dos municipios: J89 está en la subdelegación Huatulco, como Juquila, Nopala y Colotepec, así
# que es el del distrito 22 (20318); Z18 está en la subdelegación Oaxaca, como Miahuatlán: el del distrito 26 (20319).
# San Juan Mixtepec también son dos (20208 y 20209), pero I65 y Z17 no se pueden distinguir: quedan sin asignar.
IMSS_ALIAS: dict[str, int] = {"Y35": 2001, "M48": 11023, "J89": 20318, "Z18": 20319}


def imss_claves() -> pd.DataFrame:
    """Equivalencia entre la clave de municipio del IMSS (letra y dos dígitos) y la Clave_GEO de INEGI.

    Diccionario de datos del IMSS, hoja 'entidad-municipio'. El IMSS usa claves propias y a veces varias por municipio, que
    se suman. Se empata por nombre dentro de la misma entidad (sin acentos; exacto, o prefijo único) contra los nombres de
    INEGI y CONAPO. La Ciudad de México viene sin alcaldía: no se puede asignar y queda sin clave."""
    from openpyxl import load_workbook

    p = download(IMSS_DICC, "imss/diccionario_de_datos_1.xlsx", IMSS_FUENTE)
    ws = load_workbook(p, read_only=True, data_only=True)["entidad-municipio"]
    mun, cat = municipios(), catalogo_nacional()
    nombres: dict[int, dict[int, set[str]]] = {}
    for r in mun.itertuples():
        k = int(r.clave_geo)
        nombres.setdefault(int(r.cve_ent), {})[k] = {_norm(r.nombre_oficial)} | ({_norm(cat[k][0])} if k in cat else set())
    rows = []
    for i, f in enumerate(ws.iter_rows(values_only=True), 1):
        if not re.fullmatch(r"[A-Z]\d\d", str(f[0] or "").strip()):
            continue
        clave, e, nom = f[0].strip(), int(f[2]), str(f[4]).strip()
        x, k = _norm(nom), IMSS_ALIAS.get(f[0].strip())
        if k is None and e != 9:
            ex = [c for c, v in nombres[e].items() if x in v]
            pre = [c for c, v in nombres[e].items() if any(y.startswith(x + " ") or x.startswith(y + " ") for y in v)]
            k = ex[0] if len(ex) == 1 else pre[0] if not ex and len(pre) == 1 else None
        rows.append({"cve_entidad": e, "cve_municipio": clave, "nombre_imss": nom, "clave_geo": k, "fila": i})
    df = pd.DataFrame(rows).drop_duplicates(["cve_entidad", "cve_municipio"])
    df["clave_geo"] = df.clave_geo.astype("Int64")
    _exigir_calificados(df.clave_geo.dropna(), "Diccionario del IMSS")
    return df


def imss_mun() -> pd.DataFrame:
    """Puestos de trabajo y salario promedio por municipio al cierre de diciembre -> imss_mun.csv (clave_geo, anio, puestos,
    salario_promedio) e imss_control.csv (total del archivo y lo asignado, por año y entidad).

    IMSS, datos abiertos, 'Asegurados en el IMSS' (https://datos.imss.gob.mx/dataset/asg-AAAA), archivo del 31 de diciembre.
    Puestos de trabajo = suma de 'ta' (asegurados asociados a un empleo). Salario promedio = suma de 'masa_sal_ta' / suma de
    'ta_sal' (salario base de cotización diario). Verificado el 2026-12-28: diciembre de 2025 da 22,517,076 puestos y
    $627.87 en el país, igual que el tablero público del IMSS."""
    urls = dict(ediciones.cargar()["imss"])
    desde = load_config()["nacional"]["imss_desde"]
    from datetime import datetime
    fallas = []
    cache = PN / "imss_sumas.csv"
    hechos = pd.read_csv(cache, dtype={"cve_municipio": str}, keep_default_na=False) if cache.exists() else None
    partes = []
    for y in range(desde, datetime.now().year):
        try:
            p = ultima_version(f"imss/asg-{y}-12-31.csv.gz")
            if p is None:
                url = urls.get(str(y)) or ediciones.imss_diciembre(y)
                if url is None:
                    if y < datetime.now().year - 1:
                        fallas.append(f"{y}: el IMSS no enlaza el archivo de diciembre")
                    continue                   # diciembre del último año todavía no se publica
                p = _imss_archivo(y, url)
            crudo = _rel(p)
            if hechos is not None and (hechos.archivo_crudo == crudo).any():
                partes.append(hechos[hechos.archivo_crudo == crudo])
            else:
                partes.append(_imss_sumas(p).assign(anio=y, archivo_crudo=crudo))
                pd.concat(partes, ignore_index=True).to_csv(cache, index=False, encoding="utf-8")
        except Exception as e:                 # un año que falla no detiene a los demás; se reintenta en la siguiente corrida
            fallas.append(f"{y}: {e}")
    if not partes:
        raise ValueError("IMSS: no se pudo obtener ningún año. " + "; ".join(fallas))
    s = pd.concat(partes, ignore_index=True)
    s.to_csv(cache, index=False, encoding="utf-8")
    s = s.merge(imss_claves()[["cve_entidad", "cve_municipio", "clave_geo"]], how="left", on=["cve_entidad", "cve_municipio"])
    con = s[s.clave_geo.notna()]
    g = con.groupby(["clave_geo", "anio"]).agg(ta=("ta", "sum"), ta_sal=("ta_sal", "sum"), masa=("masa_sal_ta", "sum"),
                                               claves=("cve_municipio", lambda x: ", ".join(sorted(x))),
                                               ent=("cve_entidad", "first"), crudo=("archivo_crudo", "first")).reset_index()
    df = pd.DataFrame({"clave_geo": g.clave_geo.astype(int), "anio": g.anio.astype(int), "puestos": g.ta.astype(int),
                       "salario_promedio": (g.masa / g.ta_sal.where(g.ta_sal > 0))})
    ctl = s.assign(asignado=s.ta.where(s.clave_geo.notna(), 0)).groupby(["anio", "cve_entidad"])
    ctl = ctl.agg(puestos=("ta", "sum"), asignados=("asignado", "sum"), con_salario=("ta_sal", "sum"), masa=("masa_sal_ta", "sum"))
    ctl.reset_index().to_csv(PN / "imss_control.csv", index=False, encoding="utf-8")
    lin = []
    for r in g.itertuples():
        filas = f"filas con cve_entidad={r.ent} y cve_municipio en ({r.claves})"
        base = {"clave": int(r.clave_geo), "anio": int(r.anio), "archivo_crudo": r.crudo}
        lin += [{**base, "columna": "puestos", "ubicacion": f"{filas}: suma de 'ta'"},
                {**base, "columna": "salario_promedio", "ubicacion": f"{filas}: suma de 'masa_sal_ta' / suma de 'ta_sal'"}]
    _save(df, "imss_mun.csv", lin)
    if fallas:
        raise ValueError("IMSS: faltan años. " + "; ".join(fallas))
    return df
