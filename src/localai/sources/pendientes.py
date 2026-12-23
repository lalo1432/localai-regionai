"""Fuentes por completar. Cada función debe escribir su CSV con save_processed() y el esquema de CLAUDE.md.

Todas las descargas con common.download() (o common.register() si el responsable baja el archivo a mano y lo pone en
data/raw/manual/). Documenta en el docstring la página, el tabulado y la columna exacta de donde sale cada dato.
"""
from __future__ import annotations

import io
import zipfile

import pandas as pd

from ..common import download, load_config, save_lineage, save_processed

PIBE_ZIP_URL = "https://www.inegi.org.mx/contenidos/programas/pibent/2018/tabulados/ori/tabulados_PIBE.zip"


def pibe():
    """PIBE Estado de México 2020-2025, corrientes y constantes 2018 (MXN millones) -> pibe.csv.

    Fuente (verificada el 2026-12-07): INEGI, PIB por Entidad Federativa, año base 2018,
    https://www.inegi.org.mx/programas/pibent/2018/ pestaña Tabulados > "Todos en formato zip" (2003-2025)
    = PIBE_ZIP_URL. Publicación del 07-dic-2026; hoja MetaInfo: "FECHA DE ACTUALIZACIÓN 2026-12-07", serie 2003-2025,
    2024 revisada (R) y 2025 preliminar (P).
    Archivo PIBE_2.xlsx ("PIB de las actividades económicas por entidad federativa | Total Nacional"), hoja 'Tabulado',
    concepto "aPIBPM - Producto interno bruto, a precios de mercado", fila de la entidad "México":
      - constantes 2018: bloque "Millones de pesos a precios de 2018" (fila 23 en esta versión);
      - corrientes: bloque "Millones de pesos" (fila 198 en esta versión).
    Las columnas se ubican por el encabezado de la fila 5 ('2020' ... '2024R', '2025P'); bloques y filas se buscan por
    texto, no por posición. Control interno: la variación real calculada debe igualar el bloque "Variación porcentual
    anual en valores constantes" del mismo tabulado.
    NO se usa el zip de datos abiertos (pibe_datos_abiertos_csv.zip, declarado en la página): está fechado
    dic-2024 y solo llega a 2023 preliminar. Tampoco se necesitan ids del BIE.
    Contraste: 2024 corrientes = 3,052,583 (reporte 69/25, versión anterior a la revisión de 2024).
    """
    cfg = load_config()
    anios = cfg["anios"]["pib"]
    crudo = "inegi/tabulados_PIBE.zip"
    p = download(PIBE_ZIP_URL, crudo, "INEGI, PIBE base 2018, tabulados predefinidos",
                 nota="'Todos en formato zip' (2003-2025) en https://www.inegi.org.mx/programas/pibent/2018/#tabulados")
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    ws = load_workbook(io.BytesIO(zipfile.ZipFile(p).read("PIBE_2.xlsx")), data_only=True)["Tabulado"]
    titulo = str(ws["A2"].value)
    if "Año Base 2018" not in titulo or "2025 preliminar" not in titulo:
        raise ValueError(f"PIBE_2.xlsx no es la serie base 2018 con 2025 preliminar: {titulo!r}")
    col = {}
    for c in ws[5]:
        y = str(c.value or "").rstrip("RP")
        if y.isdigit() and int(y) in anios:
            col[int(y)] = c.column
    if sorted(col) != sorted(anios):
        raise ValueError(f"PIBE_2.xlsx: faltan años en el encabezado: {sorted(set(anios) - set(col))}")

    def fila_mexico(bloque: str) -> int:
        inicio = None
        for r in range(6, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if a is None:
                continue
            s = str(a)
            if inicio is None:
                if s.strip() == bloque and not s.startswith("               "):
                    inicio = r
            elif not s.startswith(" ") and not s.startswith("____"):
                break  # siguiente bloque
            elif s.strip() == "México":
                return r
        raise ValueError(f"PIBE_2.xlsx: no encontré 'México' en el bloque {bloque!r}")

    bloques = {"pibe_constantes_2018": "Millones de pesos a precios de 2018", "pibe_corrientes": "Millones de pesos",
               "_var_real": "Variación porcentual anual en valores constantes"}
    filas = {k: fila_mexico(b) for k, b in bloques.items()}
    rows, lin = [], []
    for y in anios:
        row = {"anio": y}
        for campo in ("pibe_corrientes", "pibe_constantes_2018"):
            r, c = filas[campo], col[y]
            v = ws.cell(r, c).value
            if not isinstance(v, (int, float)):
                raise ValueError(f"PIBE_2.xlsx {L(c)}{r}: valor no numérico {v!r}")
            row[campo] = float(v)
            lin.append({"columna": campo, "clave_geo": None, "anio": y, "archivo_crudo": crudo,
                        "ubicacion": f"PIBE_2.xlsx, hoja 'Tabulado', fila {r} ('México', bloque '{bloques[campo]}'), "
                                     f"columna {L(c)} ('{ws.cell(5, c).value}')"})
        rows.append(row)
    df = pd.DataFrame(rows)
    real = df.set_index("anio")["pibe_constantes_2018"]
    for y in anios[1:]:
        publicada = ws.cell(filas["_var_real"], col[y]).value
        calculada = 100 * (real[y] / real[y - 1] - 1)
        if abs(calculada - publicada) > 1e-6:
            raise ValueError(f"PIBE {y}: variación real calculada {calculada} ≠ publicada {publicada}")
    save_processed(df, "pibe.csv")
    save_lineage("pibe.csv", lin)
    return df


CONAPO_MUN_URL = "https://conapo.segob.gob.mx/work/models/CONAPO/pry23/DBMun/15_Mexico.zip"
CONAPO_ENT_URL = "https://conapo.segob.gob.mx/work/models/CONAPO/pry23/DB/ConDem50a19_ProyPob20a70.zip"
IMM_URL = "https://conapo.segob.gob.mx/work/models/CONAPO/Datos_Abiertos/Municipio/IMM_2020.xlsx"
EIC_POB_URL = "https://www.inegi.org.mx/contenidos/programas/eic/2025/tabulados/eic2025_poblacion_15.xlsx"


def _norm(s: str) -> str:
    import re
    import unicodedata
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def _validar_nombres(fuente: str, nombres: dict[int, str]) -> None:
    """Empata por nombre los municipios de config contra la fuente (sin acentos; uno debe ser prefijo del otro)."""
    malos = []
    for clave, nom in load_config()["municipios"]:
        src = nombres.get(clave)
        a, b = _norm(nom), _norm(src or "")
        if not src or not (a.startswith(b) or b.startswith(a)):
            malos.append(f"{clave} config={nom!r} fuente={src!r}")
    if malos:
        raise ValueError(f"{fuente}: nombres de municipio no empatan: {malos}")


def catalogo_municipios() -> dict[int, str]:
    """Catálogo de los 125 municipios del Estado de México con clave INEGI de 5 dígitos y nombre oficial.

    Se toma de las columnas CVE_MUN y NOM_MUN de la hoja 'IMM_2020' del crudo conapo/IMM_2020.xlsx (CONAPO usa las
    claves del Marco Geoestadístico de INEGI). Sirve para empatar por nombre las fuentes que no traen clave INEGI.
    """
    from openpyxl import load_workbook

    p = download(IMM_URL, "conapo/IMM_2020.xlsx", "CONAPO, Índice de marginación por municipio 2020",
                 nota="https://www.gob.mx/conapo/documentos/indices-de-marginacion-2020-284372")
    ws = load_workbook(p, read_only=True, data_only=True)["IMM_2020"]
    ws.reset_dimensions()
    filas = list(ws.iter_rows(values_only=True))
    hdr = list(filas[0])
    ic, im = hdr.index("CVE_MUN"), hdr.index("NOM_MUN")
    cat = {int(r[ic]): r[im] for r in filas[1:] if r[ic] is not None and str(r[ic]).startswith("15")}
    if len(cat) != 125:
        raise ValueError(f"Catálogo IMM 2020: se esperaban 125 municipios y hay {len(cat)}")
    return cat


def empatar_nombre(nombre: str, cat: dict[int, str]) -> int | None:
    """Clave INEGI para `nombre`: empate exacto sin acentos ni signos; si no hay, el único municipio cuyo nombre
    oficial empieza con `nombre` (p. ej. 'Acambay' -> 'Acambay de Ruíz Castañeda'). None si no hay empate único."""
    n = _norm(nombre)
    exactos = [k for k, v in cat.items() if _norm(v) == n]
    if len(exactos) == 1:
        return exactos[0]
    pref = [k for k, v in cat.items() if _norm(v).startswith(n + " ")]
    return pref[0] if len(pref) == 1 and not exactos else None


def _eic2025() -> tuple[str, pd.DataFrame]:
    """Lee el tabulado 02 de la EIC 2025 (Estado de México): estimador 'Valor' y CV de la población total por municipio."""
    import re

    from openpyxl import load_workbook

    rel = "inegi/eic2025_poblacion_15.xlsx"
    p = download(EIC_POB_URL, rel, "INEGI, Encuesta Intercensal 2025, tabulados predefinidos",
                 nota="Tabulados predefinidos > Entidad federativa y municipios > Población (área México), "
                      "https://www.inegi.org.mx/programas/eic/2025/#tabulados")
    ws = load_workbook(p, data_only=True)["02"]
    if ws["E6"].value != "Población total en viviendas particulares habitadas" or ws["D6"].value != "Estimador":
        raise ValueError(f"EIC 2025 tabulado 02: encabezado inesperado {ws['D6'].value!r} / {ws['E6'].value!r}")
    rows = {}
    for r in range(9, ws.max_row + 1):
        mun, edad, est, val = (ws.cell(r, c).value for c in (2, 3, 4, 5))
        if edad != "Total" or mun in (None, "Total") or est not in ("Valor", "Coeficiente de variación"):
            continue
        m = re.match(r"(\d{3}) (.+)", str(mun))
        clave = 15000 + int(m.group(1))
        d = rows.setdefault(clave, {"clave_geo": clave, "nombre": m.group(2)})
        d["poblacion_eic2025" if est == "Valor" else "cv"] = val
        if est == "Valor":
            d["fila"] = r
    df = pd.DataFrame(rows.values()).sort_values("clave_geo")
    if len(df) != 125 or df.poblacion_eic2025.isna().any():
        raise ValueError(f"EIC 2025: se esperaban 125 municipios con valor; hay {df.poblacion_eic2025.notna().sum()}")
    _validar_nombres("EIC 2025", dict(zip(df.clave_geo, df.nombre)))
    return rel, df


def poblacion():
    """Población por municipio 2020-2025 -> poblacion.csv (personas).

    2020-2024 (y 2025 si config.decisiones.poblacion_fuente == 'conapo'): CONAPO, "Reconstrucción y proyecciones de
    la población de los municipios de México 1990-2040", población a mitad de año (publicado 2024-05-09).
    Página: https://www.gob.mx/conapo/documentos/reconstruccion-y-proyecciones-de-la-poblacion-de-los-municipios-de-mexico-1990-2040
    -> PDF interactivo BD_municipales_portada_regiones_FINAL.pdf -> enlace "México" = CONAPO_MUN_URL.
    Archivo 15_Mexico/2_Gran_Gedad_15_MX.xlsx, hoja 'Sheet 1': una fila por CLAVE, AÑO y SEXO (HOMBRES, MUJERES);
    población del municipio = POB_TOTAL de HOMBRES + POB_TOTAL de MUJERES (el descriptor 4_Descriptor_BD_15_MX.xlsx
    define POB_TOTAL = "Población total reconstruida y ajustada", población a mitad de año).
    Control: la suma de los 125 municipios debe igualar el total estatal de CONAPO, "Conciliación Demográfica
    1950-2019 y Proyecciones 2020-2070" (CONAPO_ENT_URL, 0_Pob_Mitad_1950_2070.xlsx, CVE_GEO=15, suma de edades y sexos).

    2025 si poblacion_fuente == 'eic2025': INEGI, EIC 2025, tabulado 02, estimador 'Valor' (ver _eic2025). OJO: es
    población en viviendas particulares habitadas, estimada por muestreo, levantada del 6-oct al 14-nov-2025.
    """
    cfg = load_config()
    anios = cfg["anios"]["poblacion"]
    fuente25 = cfg["decisiones"]["poblacion_fuente"]
    if fuente25 not in ("conapo", "eic2025"):
        raise ValueError(f"decisiones.poblacion_fuente inválida: {fuente25!r}")
    rel = "conapo/15_Mexico.zip"
    p = download(CONAPO_MUN_URL, rel, "CONAPO, Reconstrucción y proyecciones de la población de los municipios 1990-2040",
                 nota="enlace 'México' del PDF BD_municipales_portada_regiones_FINAL.pdf (gob.mx/conapo)")
    from openpyxl.utils import get_column_letter as L

    miembro = "15_Mexico/2_Gran_Gedad_15_MX.xlsx"
    d = pd.read_excel(io.BytesIO(zipfile.ZipFile(p).read(miembro)), sheet_name="Sheet 1")
    col_pob = L(d.columns.get_loc("POB_TOTAL") + 1)
    d["fila"] = d.index + 2
    d = d[d["AÑO"].isin(anios)]
    if set(d.SEXO) != {"HOMBRES", "MUJERES"} or d.duplicated(["CLAVE", "AÑO", "SEXO"]).any():
        raise ValueError("CONAPO: estructura por sexo inesperada")
    _validar_nombres("CONAPO", dict(zip(d.CLAVE, d.NOM_MUN)))
    g = d.groupby(["CLAVE", "AÑO"]).agg(poblacion=("POB_TOTAL", "sum"), n=("SEXO", "size"),
                                        filas=("fila", lambda s: " + ".join(str(x) for x in sorted(s))))
    if (g.n != 2).any():
        raise ValueError("CONAPO: algún municipio-año no tiene exactamente HOMBRES y MUJERES")
    # Control contra el total estatal de CONAPO.
    pe = download(CONAPO_ENT_URL, "conapo/ConDem50a19_ProyPob20a70.zip",
                  "CONAPO, Conciliación Demográfica 1950-2019 y Proyecciones 2020-2070 (entidades)",
                  nota="https://www.gob.mx/conapo/documentos/bases-de-datos-de-la-conciliacion-demografica-1950-a-2019-y-proyecciones-de-la-poblacion-de-mexico-2020-a-2070")
    e = pd.read_excel(io.BytesIO(zipfile.ZipFile(pe).read("ConDem50a19_ProyPob20a70/0_Pob_Mitad_1950_2070.xlsx")))
    est = e[(e.CVE_GEO == 15) & e["AÑO"].isin(anios)].groupby("AÑO").POBLACION.sum()
    suma = g.groupby(level="AÑO").poblacion.sum()
    if not suma.equals(est.loc[suma.index]):
        raise ValueError(f"CONAPO: suma municipal {suma.to_dict()} ≠ total estatal {est.to_dict()}")

    rows, lin = [], []
    for (clave, anio), r in g.iterrows():
        if anio == 2025 and fuente25 == "eic2025":
            continue
        rows.append({"clave_geo": int(clave), "anio": int(anio), "poblacion": float(r.poblacion)})
        lin.append({"columna": "poblacion", "clave_geo": int(clave), "anio": int(anio), "archivo_crudo": rel,
                    "ubicacion": f"{miembro}, hoja 'Sheet 1', filas {r.filas} (HOMBRES + MUJERES, AÑO={anio}), "
                                 f"columna {col_pob} 'POB_TOTAL'"})
    if fuente25 == "eic2025":
        rel_e, eic = _eic2025()
        for x in eic.itertuples():
            rows.append({"clave_geo": x.clave_geo, "anio": 2025, "poblacion": float(x.poblacion_eic2025)})
            lin.append({"columna": "poblacion", "clave_geo": x.clave_geo, "anio": 2025, "archivo_crudo": rel_e,
                        "ubicacion": f"hoja '02', fila {x.fila} ('{x.clave_geo - 15000:03d} {x.nombre}', edad 'Total', "
                                     f"estimador 'Valor'), columna E (CV {x.cv:.2f} %)"})
    df = pd.DataFrame(rows).sort_values(["clave_geo", "anio"])
    save_processed(df, "poblacion.csv")
    save_lineage("poblacion.csv", lin)
    return df


def poblacion_eic2025():
    """INEGI, Encuesta Intercensal 2025 (publicada 22-sep-2026) -> poblacion_eic2025.csv (contraste).

    Fuente (verificada el 2026-12-07): https://www.inegi.org.mx/programas/eic/2025/#tabulados, filtro área geográfica
    "México" > Tabulados predefinidos > Entidad federativa y municipios > Población (xlsx) = EIC_POB_URL.
    Hoja '02' ("Estimadores de la población total en viviendas particulares habitadas ... por municipio"), filas con
    grupo de edad 'Total' y estimador 'Valor', columna E. El tabulado trae también error estándar, intervalo de
    confianza y coeficiente de variación por municipio (se quedan en el crudo; el CV se anota en el lineage).
    Los datos abiertos de la EIC 2025 solo cubren localidades de 50 000 y más habitantes, por eso se usa el tabulado.
    """
    rel, eic = _eic2025()
    save_processed(eic[["clave_geo", "poblacion_eic2025"]], "poblacion_eic2025.csv")
    save_lineage("poblacion_eic2025.csv", [
        {"columna": "poblacion_eic2025", "clave_geo": x.clave_geo, "anio": None, "archivo_crudo": rel,
         "ubicacion": f"hoja '02', fila {x.fila} ('{x.clave_geo - 15000:03d} {x.nombre}', edad 'Total', estimador "
                      f"'Valor'), columna E (CV {x.cv:.2f} %)"} for x in eic.itertuples()])
    return eic


CE_BASE = "https://www.inegi.org.mx/contenidos/programas/ce/2024/datosabiertos/"


def censo_economico():
    """INEGI, Censos Económicos 2024, resultados definitivos (año de referencia 2023), datos abiertos.

    Fuente (verificada el 2026-12-07): https://www.inegi.org.mx/programas/ce/2024/#datos_abiertos >
    "Datos de los Censos Económicos 2024" > Entidad Federativa > México (csv) = CE_BASE + conjunto_de_datos_ce_mex_2024_csv.zip
    (archivo conjunto_de_datos/tr_ce_mex_2024.csv). La página indica "Cifras corregidas el 5 de septiembre de 2025";
    metadatos: modified 2025-09-29.
    Fila usada por municipio: E03='15', E04=clave de municipio (3 dígitos), CODIGO='TOTAL DE SECTOR' (total de las
    actividades), ID_ESTRATO vacío (suma de estratos). Columnas: A131A = valor agregado censal bruto (millones de pesos);
    UE = número de unidades económicas (el diccionario la rotula "Clave de la unidad económica", pero el total estatal,
    749,365, es el número de unidades económicas publicado).
    Total estatal publicado: misma fila con E04 vacío (fila 2 del CSV). Se contrasta con el comunicado 94/25 y con la
    suma de los 125 municipios en validate.py. El archivo nacional (conjunto_de_datos_ce_nac_2024_csv.zip, también en
    data/raw) solo trae el total del país, sin desglose por entidad, así que no sirve como contraste del total estatal.
    Celdas vacías = confidencialidad (supresión parcial): se dejan vacías, nunca se convierten en cero.
    """
    from io import BytesIO

    f = "conjunto_de_datos_ce_mex_2024_csv.zip"
    rel = f"inegi/{f}"
    p = download(CE_BASE + f, rel, "INEGI, Censos Económicos 2024, datos abiertos",
                 nota="https://www.inegi.org.mx/programas/ce/2024/#datos_abiertos")
    miembro = "conjunto_de_datos/tr_ce_mex_2024.csv"
    d = pd.read_csv(BytesIO(zipfile.ZipFile(p).read(miembro)), dtype=str, keep_default_na=False,
                    usecols=["E03", "E04", "ID_ESTRATO", "CODIGO", "UE", "A131A"])
    d["fila_csv"] = d.index + 2  # +1 por encabezado, +1 por base 1
    tot = d[(d.CODIGO.str.strip() == "TOTAL DE SECTOR") & (d.ID_ESTRATO.str.strip() == "") & (d.E03 == "15")]
    est = tot[tot.E04.str.strip() == ""]
    mun = tot[tot.E04.str.strip() != ""]
    if len(est) != 1 or mun.E04.duplicated().any():
        raise ValueError(f"CE 2024: filas de total inesperadas (estatal {len(est)}, municipios duplicados)")

    def num(s):
        s = s.strip()
        return float(s) if s else None  # vacío = confidencial: queda vacío

    rows, lin = [], []
    for r in mun.itertuples(index=False):
        clave = 15000 + int(r.E04)
        rows.append({"clave_geo": clave, "vacb_2023": num(r.A131A), "ue_2023": num(r.UE)})
        for campo, colcsv in (("vacb_2023", "A131A"), ("ue_2023", "UE")):
            lin.append({"columna": campo, "clave_geo": clave, "anio": None, "archivo_crudo": rel,
                        "ubicacion": f"{miembro}, fila {r.fila_csv} (E04='{r.E04}', CODIGO='TOTAL DE SECTOR', "
                                     f"ID_ESTRATO vacío), columna '{colcsv}'"})
    df = pd.DataFrame(rows).sort_values("clave_geo")
    e = est.iloc[0]
    estatal = pd.DataFrame([{"vacb_2023": num(e.A131A), "ue_2023": num(e.UE)}])
    for campo, colcsv in (("vacb_2023", "A131A"), ("ue_2023", "UE")):
        lin_e = {"columna": campo, "clave_geo": None, "anio": None, "archivo_crudo": rel,
                 "ubicacion": f"{miembro}, fila {e.fila_csv} (E04 vacío = total estatal, CODIGO='TOTAL DE SECTOR', "
                              f"ID_ESTRATO vacío), columna '{colcsv}'"}
        lin.append({**lin_e, "_estatal": True})
    if len(df) != 125:
        raise ValueError(f"CE 2024: se esperaban 125 municipios del Estado de México y hay {len(df)}")
    save_processed(df, "censo_economico.csv")
    save_processed(estatal, "censo_economico_estatal.csv")
    save_lineage("censo_economico.csv", [{k: v for k, v in x.items() if k != "_estatal"} for x in lin if "_estatal" not in x])
    save_lineage("censo_economico_estatal.csv", [{k: v for k, v in x.items() if k != "_estatal"} for x in lin if "_estatal" in x])
    return df


ILMM_URL = "https://www.inegi.org.mx/contenidos/programas/ilmm/datosabiertos/conjunto_de_datos_ilmm_2025_1t_csv.zip"


def _desmojibake(s: str) -> str:
    """Repara texto UTF-8 que fue decodificado como latin-1 y re-codificado ('MÃ©xico' -> 'México')."""
    try:
        return s.encode("latin-1").decode("utf-8") if "Ã" in s else s
    except (UnicodeEncodeError, UnicodeDecodeError):
        return s


def ilmm():
    """INEGI, Indicadores Laborales para los Municipios de México (ILMM), primer trimestre de 2025 -> ilmm.csv.

    Fuente (verificada el 2026-12-07): https://www.inegi.org.mx/programas/ilmm/#datos_abiertos > "Primer trimestre 2025"
    = ILMM_URL (publicación 27-may-2026; carpeta reemplazada el 02-jun-2026 por cambio de nombres de catálogos; es la
    edición más reciente, la siguiente está programada para 27-may-2027). Estadística derivada: estimación en áreas
    pequeñas a partir de la ENOE con variables auxiliares; INEGI advierte que es menos confiable en municipios pequeños.
    Archivo conjunto_de_datos/conjunto_de_datos_ilmm_2025_1t.csv, filas cve_ent='15', cve_mun=municipio, est='1' (Valor):
      - ocupados   = población ocupada, % de la PEA      -> tasa_desocupacion = 100 - ocupados
      - informales = población ocupada informal, % de la población ocupada -> tasa_informalidad = informales
    INEGI publica también error estándar (est=2), límites del intervalo de confianza al 90 % (est=3, 4) y CV (est=5);
    quedan en el crudo y el CV se anota en el lineage. Precisión según INEGI: alta CV<15, moderada 15-30, baja >=30.
    La resta 100 - ocupados se redondea a 3 decimales (la precisión publicada) solo para quitar ruido de punto flotante.
    El catálogo catalogos/cve_mun.csv mezcla líneas UTF-8, latin-1 y con doble codificación ('MÃ©xico'); se decodifica
    línea por línea y se repara solo para validar nombres (el crudo no se toca).
    """
    from io import BytesIO

    rel = "inegi/conjunto_de_datos_ilmm_2025_1t_csv.zip"
    p = download(ILMM_URL, rel, "INEGI, Indicadores Laborales para los Municipios de México (ILMM)",
                 nota="Datos abiertos 'Primer trimestre 2025' en https://www.inegi.org.mx/programas/ilmm/#datos_abiertos")
    z = zipfile.ZipFile(p)
    miembro = "conjunto_de_datos/conjunto_de_datos_ilmm_2025_1t.csv"
    d = pd.read_csv(BytesIO(z.read(miembro)), dtype=str, encoding="utf-8-sig", keep_default_na=False)
    d["fila_csv"] = d.index + 2
    d = d[(d.cve_ent == "15") & (d.cve_mun != "000")]
    lineas = []  # el catálogo mezcla líneas en UTF-8 y en latin-1: se decodifica línea por línea
    for b in z.read("catalogos/cve_mun.csv").splitlines():
        try:
            lineas.append(b.decode("utf-8-sig"))
        except UnicodeDecodeError:
            lineas.append(b.decode("latin-1"))
    cat = pd.read_csv(io.StringIO("\n".join(lineas)), dtype=str)
    cat = cat[cat.cve_ent == "15"]
    _validar_nombres("ILMM", {15000 + int(m): _desmojibake(n) for m, n in zip(cat.cve_mun, cat.nom_mun)})
    val = d[d.est == "1"].set_index("cve_mun")
    ee, cv = d[d.est == "2"].set_index("cve_mun"), d[d.est == "5"].set_index("cve_mun")
    if len(val) != 125 or (val[["ocupados", "informales"]] == "").any().any():
        raise ValueError(f"ILMM: se esperaban 125 municipios con valor; hay {len(val)}")
    rows, lin = [], []
    for m, r in val.iterrows():
        clave = 15000 + int(m)
        rows.append({"clave_geo": clave, "tasa_desocupacion": round(100 - float(r.ocupados), 3),
                     "tasa_informalidad": float(r.informales)})
        # El CV publicado es el de 'ocupados', no el de la desocupación: para ésta se anota el error estándar (pp).
        precision = {"tasa_desocupacion": f"100 - valor; error estándar de 'ocupados' {ee.loc[m, 'ocupados']} pp en fila {ee.loc[m, 'fila_csv']}",
                     "tasa_informalidad": f"valor; CV {cv.loc[m, 'informales']} % en fila {cv.loc[m, 'fila_csv']}"}
        for campo, col in (("tasa_desocupacion", "ocupados"), ("tasa_informalidad", "informales")):
            lin.append({"columna": campo, "clave_geo": clave, "anio": None, "archivo_crudo": rel,
                        "ubicacion": f"{miembro}, fila {r.fila_csv} (cve_ent='15', cve_mun='{m}', est='1' Valor), "
                                     f"columna '{col}' ({precision[campo]})"})
    df = pd.DataFrame(rows).sort_values("clave_geo")
    save_processed(df, "ilmm.csv")
    save_lineage("ilmm.csv", lin)
    return df


def marginacion():
    """CONAPO, Índice de marginación por municipio 2020 -> marginacion.csv (grado, texto tal como lo publica CONAPO).

    Fuente (verificada el 2026-12-07): https://www.gob.mx/conapo/documentos/indices-de-marginacion-2020-284372
    (publicado 2021-10-04), enlace de datos abiertos por municipio = IMM_URL. Hoja 'IMM_2020' (encabezado en la fila 1:
    CVE_ENT, NOM_ENT, CVE_MUN, NOM_MUN, ..., IM_2020, GM_2020, IMN_2020); se usa GM_2020 = "Grado de marginación, 2020"
    (según la hoja 'Base de marginación 2020'). CVE_MUN es la clave INEGI de 5 dígitos. La base original escribe
    "Muy Bajo"; aquí se conserva la grafía de CONAPO ("Muy bajo").
    """
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    rel = "conapo/IMM_2020.xlsx"
    p = download(IMM_URL, rel, "CONAPO, Índice de marginación por municipio 2020",
                 nota="https://www.gob.mx/conapo/documentos/indices-de-marginacion-2020-284372")
    ws = load_workbook(p, read_only=True, data_only=True)["IMM_2020"]
    ws.reset_dimensions()
    filas = list(ws.iter_rows(values_only=True))
    hdr = list(filas[0])
    ic, im, ig = hdr.index("CVE_MUN"), hdr.index("NOM_MUN"), hdr.index("GM_2020")
    rows, lin, nombres = [], [], {}
    for r, row in enumerate(filas[1:], 2):
        if row[ic] is None or not str(row[ic]).startswith("15"):
            continue
        clave = int(row[ic])
        nombres[clave] = row[im]
        rows.append({"clave_geo": clave, "grado_marginacion": row[ig]})
        lin.append({"columna": "grado_marginacion", "clave_geo": clave, "anio": None, "archivo_crudo": rel,
                    "ubicacion": f"hoja 'IMM_2020', fila {r} (CVE_MUN='{row[ic]}'), columna {L(ig + 1)} 'GM_2020'"})
    if len(rows) != 125:
        raise ValueError(f"IMM 2020: se esperaban 125 municipios del Estado de México y hay {len(rows)}")
    _validar_nombres("IMM 2020", nombres)
    df = pd.DataFrame(rows).sort_values("clave_geo")
    save_processed(df, "marginacion.csv")
    save_lineage("marginacion.csv", lin)
    return df


def pobreza():
    """CONEVAL, Medición de la pobreza municipal 2010-2020, concentrado de indicadores -> pobreza.csv.

    Fuente (verificada el 2026-12-07): https://www.coneval.org.mx/Medicion/Paginas/Pobreza-municipio-2010-2020.aspx,
    enlace al concentrado = config.fuentes.coneval_pobreza_2020_zip (la petición HEAD responde HTML, pero GET entrega el
    zip; archivo interno Concentrado_indicadores_de_pobreza_2020.xlsx, fechado 2021-12-14). Las funciones de CONEVAL
    pasaron al INEGI en 2025; la medición municipal 2020 sigue publicada en la página de CONEVAL.
    Hoja 'Concentrado municipal': grupo de columnas "Pobreza" (fila 5) > subcolumna "Porcentaje 2020" (fila 6), que es
    el porcentaje de la población en situación de pobreza (NO "Pobreza extrema", que es el grupo siguiente y se
    comprueba por texto). Clave de municipio = INEGI de 5 dígitos.
    """
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    url = load_config()["fuentes"]["coneval_pobreza_2020_zip"]
    rel = "coneval/Concentrado_indicadores_de_pobreza_2020.zip"
    p = download(url, rel, "CONEVAL, Medición de la pobreza municipal 2020",
                 nota="enlace 'Concentrado' en https://www.coneval.org.mx/Medicion/Paginas/Pobreza-municipio-2010-2020.aspx")
    miembro = "Concentrado_indicadores_de_pobreza_2020.xlsx"
    ws = load_workbook(io.BytesIO(zipfile.ZipFile(p).read(miembro)), read_only=True, data_only=True)["Concentrado municipal"]
    ws.reset_dimensions()
    filas = {i: r for i, r in enumerate(ws.iter_rows(values_only=True), 1)}
    h5, h6 = filas[5], filas[6]
    ini = h5.index("Pobreza")
    fin = next(j for j in range(ini + 1, len(h5)) if h5[j] is not None)
    if str(h5[fin]).strip() != "Pobreza extrema":
        raise ValueError(f"CONEVAL: el grupo que sigue a 'Pobreza' es {h5[fin]!r}, no 'Pobreza extrema'")
    col = next(j for j in range(ini, fin) if str(h6[j]).replace("\n", " ").strip() == "Porcentaje 2020")
    icm, inm = h5.index("Clave de municipio"), h5.index("Municipio")
    rows, lin, nombres = [], [], {}
    for r, row in filas.items():
        if r < 7 or row[icm] is None or not str(row[icm]).startswith("15") or len(str(row[icm])) != 5:
            continue
        clave = int(row[icm])
        nombres[clave] = row[inm]
        v = row[col]
        rows.append({"clave_geo": clave, "pobreza_pct": float(v) if isinstance(v, (int, float)) else None})
        lin.append({"columna": "pobreza_pct", "clave_geo": clave, "anio": None, "archivo_crudo": rel,
                    "ubicacion": f"{miembro}, hoja 'Concentrado municipal', fila {r} (clave '{row[icm]}'), columna "
                                 f"{L(col + 1)} ('Pobreza' > 'Porcentaje 2020')"})
    if len(rows) != 125:
        raise ValueError(f"CONEVAL: se esperaban 125 municipios del Estado de México y hay {len(rows)}")
    _validar_nombres("CONEVAL", nombres)
    df = pd.DataFrame(rows).sort_values("clave_geo")
    save_processed(df, "pobreza.csv")
    save_lineage("pobreza.csv", lin)
    return df


def imss():
    """IMSS, datos abiertos de asegurados (http://datos.imss.gob.mx), un archivo por mes; usa el corte de
    config.decisiones.imss_mes de cada año 2016-2025. Puestos = suma de ta; salario_promedio = suma(masa_sal_ta) /
    suma(ta_sal). Las claves de municipio del IMSS NO son las de INEGI: construye la tabla de equivalencias y
    valídala por nombre. Back-test obligatorio: Acolman 2016 debe dar 4478 puestos y 292.66 pesos si el mes de
    corte es el correcto. -> imss.csv

    POSPUESTO por el responsable el 2026-12-07 ("ignora lo del imss por ahora"). Avance verificado ese día:
    - Portal CKAN https://datos.imss.gob.mx (solo https; http responde 503). API package_show?id=asg-AAAA lista los
      12 recursos mensuales asg-AAAA-MM-DD.csv (~290 MB en 2016, ~385 MB en 2025; republicados en nov-2026).
    - Diccionario (crudo imss/diccionario_de_datos_1.xlsx): hoja 'Layout' confirma ta, ta_sal y masa_sal_ta; hoja
      'entidad-municipio' (cve_municipio IMSS, cve_delegacion, cve_entidad, nombres) trae 125 claves con
      cve_entidad 15 que empatan 1 a 1 por nombre con las 125 claves INEGI (empatar_nombre; Acolman = C19,
      Zumpango = H49) y ninguna se repite en otra entidad.
    - Metodologías (crudos imss/metodologia_*.pdf): cifras al último día del mes.
    - Pendiente: descargar asg-2016-12-31.csv para el back-test; el portal cortó las conexiones tras varias
      peticiones seguidas (posible bloqueo temporal del firewall), así que hay que reintentar más tarde, sin ráfagas.
    """
    raise NotImplementedError("IMSS pospuesto por decisión del responsable (2026-12-07); ver docstring")


CETM_URL = "https://www.datatur.sectur.gob.mx/Documentoscompartidos/compendio/CETM2025.zip"
DATATUR_MES_URL = "https://www.datatur.sectur.gob.mx/Documentoscompartidos/monitoreo/2025-MES_12_Publico.zip"
# Municipio de la base -> centro turístico DataTur. Solo estos dos de los 33 son centro turístico.
#  - Valle de Bravo: el reporte mensual lo rotula "VALLE DE BRAVO, MÉX." (ExcelAcum, fila 83).
#  - Metepec: centro del Compendio (Pueblo Mágico = "Si"); la hoja 'Referencias' de 5_1.xlsx dice "Metepec: Toluca se
#    separa del centro turístico de Metepec a partir de octubre del 2021", lo que lo ubica en el Estado de México.
#  Toluca (15106), Ixtapan de la Sal (15040), El Oro (15064), Villa del Carbón (15112), Tepotzotlán (15095) y San Juan
#  Teotihuacán (15092) también son centros del Estado de México, pero no están en los 33 municipios de la base.
TURISMO_CENTROS = {15054: "Metepec", 15110: "Valle de Bravo"}


def turismo():
    """SECTUR DataTur, actividad hotelera por centro turístico 2025 -> turismo.csv (solo centros turísticos).

    Fuente verificada el 2026-12-07: Compendio Estadístico del Turismo en México 2025 (publicado el 1-dic-2026),
    https://www.datatur.sectur.gob.mx/SitePages/compendioestadistico.aspx, archivo CETM_URL (crudo
    sectur/CETM2025.zip), libro CETM2025/CETM/5_1.xlsx "Actividad Hotelera en Centros Turísticos Seleccionados":
      - llegada_turistas = hoja 'Vista07a' (Llegada de Turistas Total mensual), columna 'Total 2025' (fila 8).
      - ocupacion_hotelera = hoja 'Vista09a' (Porcentaje de Ocupación Total mensual), columna 'Total 2025', que viene
        como fracción (0.4394 = 43.94 %). Se exige que sea igual a Cuartos Ocupados ('Vista06a') / Cuartos Disponibles
        ('Vista05') del mismo año, es decir, un promedio ponderado y no un promedio simple de meses.
    Asignación centro -> municipio en TURISMO_CENTROS (ver comentario). Se revisa que ningún otro centro del Compendio
    tenga nombre de alguno de los 33 municipios; si aparece uno nuevo, el proceso se detiene para revisarlo a mano.
    Contraste: ocupación acumulada ene-dic 2025 del reporte mensual preliminar (DATATUR_MES_URL, hoja 'ExcelAcum',
    columna S '2025***'); solo existe para Valle de Bravo.
    """
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter as L

    cfg = load_config()
    anio = cfg["anios"]["ultimo"]
    rel = "sectur/CETM2025.zip"
    p = download(CETM_URL, rel, "SECTUR DataTur, Compendio Estadístico del Turismo en México 2025",
                 nota="https://www.datatur.sectur.gob.mx/SitePages/compendioestadistico.aspx (publicado 2026-12-01)")
    libro = "CETM2025/CETM/5_1.xlsx"
    wb = load_workbook(io.BytesIO(zipfile.ZipFile(p).read(libro)), read_only=True, data_only=True)

    def vista(hoja: str) -> tuple[dict, int]:
        filas = list(wb[hoja].iter_rows(values_only=True))
        ir = next(i for i, r in enumerate(filas) if "Centro Turístico" in r)
        ic = filas[ir].index("Centro Turístico")
        jt = next(j for j, v in enumerate(filas[ir - 1]) if v == f"Total {anio}")
        out = {}
        for n, r in enumerate(filas[ir + 1:], ir + 2):
            if r[ic] not in (None, ""):
                if r[ic] in out:
                    raise ValueError(f"Compendio {hoja}: centro repetido {r[ic]!r}")
                out[r[ic]] = (r[jt], n)
        return out, jt + 1

    lleg, jl = vista("Vista07a")
    ocu, jo = vista("Vista09a")
    disp, _ = vista("Vista05")
    ocup, _ = vista("Vista06a")

    cat = catalogo_municipios()
    base = {c for c, _ in cfg["municipios"]}
    otros = {c: empatar_nombre(c, cat) for c in lleg}
    nuevos = {c: k for c, k in otros.items() if k in base and TURISMO_CENTROS.get(k) != c}
    if nuevos:
        raise ValueError(f"Compendio: centros con nombre de municipio de la base sin asignación revisada: {nuevos}")

    rows, lin = [], []
    for clave, centro in TURISMO_CENTROS.items():
        (n_lleg, fl), (o, fo) = lleg[centro], ocu[centro]
        if n_lleg in (None, 0) or o is None:
            raise ValueError(f"Compendio: {centro} sin dato {anio}")
        if abs(o - ocup[centro][0] / disp[centro][0]) > 1e-9:
            raise ValueError(f"Compendio: {centro} ocupación {o} distinta de ocupados/disponibles")
        rows.append({"clave_geo": clave, "ocupacion_hotelera": float(o), "llegada_turistas": int(n_lleg)})
        lin.append({"columna": "llegada_turistas", "clave_geo": clave, "anio": anio, "archivo_crudo": rel,
                    "ubicacion": f"{libro}, hoja 'Vista07a', fila {fl} (Centro Turístico='{centro}'), "
                                 f"columna {L(jl)} 'Total {anio}'"})
        lin.append({"columna": "ocupacion_hotelera", "clave_geo": clave, "anio": anio, "archivo_crudo": rel,
                    "ubicacion": f"{libro}, hoja 'Vista09a', fila {fo} (Centro Turístico='{centro}'), "
                                 f"columna {L(jo)} 'Total {anio}' (fracción)"})

    # Contraste con el reporte mensual preliminar (no es insumo).
    pm = download(DATATUR_MES_URL, "sectur/2025-MES_12_Publico.zip", "SECTUR DataTur, Reporte del monitoreo hotelero mensual",
                  nota="https://www.datatur.sectur.gob.mx/SitePages/hoteleria.aspx, 2025 Mensual Diciembre")
    ws = load_workbook(io.BytesIO(zipfile.ZipFile(pm).read("2025-MES_12_Publico.xlsx")),
                       read_only=True, data_only=True)["ExcelAcum"]
    ws.reset_dimensions()
    acum = {_norm(str(r[1]).split(",")[0]): r[18] for r in ws.iter_rows(values_only=True)
            if len(r) > 18 and isinstance(r[1], str) and r[1].rstrip(". ").endswith("MÉX")}
    for d in rows:
        centro = TURISMO_CENTROS[d["clave_geo"]]
        if _norm(centro) in acum:
            print(f"  turismo {centro}: Compendio {d['ocupacion_hotelera'] * 100:.2f} % vs reporte mensual acumulado "
                  f"{acum[_norm(centro)]:.2f} %")
        else:
            print(f"  turismo {centro}: no está en el reporte mensual (sin contraste)")
    df = pd.DataFrame(rows).sort_values("clave_geo")
    save_processed(df, "turismo.csv")
    save_lineage("turismo.csv", lin)
    return df

