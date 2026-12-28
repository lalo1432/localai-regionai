"""Arma LocalAI nacional (todos los municipios de INEGI, columnas 2024 y 2025) y RegionAI (32 entidades + Nacional, columnas
2015-2025). Igual que build_workbook: insumos en celdas de captura (texto azul), todo lo derivado con fórmulas.
La metodología del PIB municipal es fija (PIBM = %VACB × PIBE de su estado; crecimiento real con PIBE a
precios de 2018), aplicada a cada municipio con el VACB y el PIBE de SU entidad.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.properties import CalcProperties

from .build_workbook import BAND, BLK, BLUE, FONT, GRN, HDR, HFONT, YEL
from .common import MANIFEST, ROOT, base_name, load_config
from .geografia import CENTRO_COMPARTIDO, NUEVOS, RELLENAR, fuentes_ref
from .nacional import (CENTROS_AMBIGUOS, CENTROS_VARIOS, ENTIDADES, RS_INDICE, RS_NA, anios_turismo, imss_claves, load,
                       municipios)

THIN = Border(bottom=Side(style="thin", color="9BB7CF"))
NOTE = Font(name=FONT, size=9, italic=True)
SI_FITCH = PatternFill("solid", fgColor="C6E0B4")
FITCH = "Calificado por Fitch"
# Motivos de celda vacía en municipios no calificados: la fuente no trae el dato y no se estima.
SIN_DATO = "la fuente no publica el dato de esos municipios"
CONFID = "INEGI no publica el VACB por confidencialidad o el municipio no está en el censo"
IMSS_CDMX = "el IMSS no separa la Ciudad de México por alcaldía"
IMSS_SIN = "el IMSS no registra puestos en ese municipio y año"
IMSS_CLAVE = "ninguna clave del IMSS corresponde con certeza a ese municipio"
SIN_SUPERFICIE = "INEGI todavía no publica la superficie de ese municipio"
IMSS_FALTA = "falta descargar el archivo del IMSS de ese año"


class Libro:
    def __init__(self):
        self.wb = Workbook()
        self.capturas: list[dict] = []
        self.faltantes: list[tuple] = []

    def cap(self, ws, r, c, val, fmt, etiqueta, src, clave, anio, obligatorio=True, motivo=""):
        if val is not None and pd.isna(val):
            val = None
        if hasattr(val, "item"):
            val = val.item()
        cell = ws.cell(r, c, val)
        cell.font, cell.number_format = BLUE, fmt
        if val is None and obligatorio:
            self.faltantes.append((ws.title, f"{L(c)}{r}", etiqueta, motivo))
        self.capturas.append({"pestaña": ws.title, "celda": f"{L(c)}{r}", "etiqueta": etiqueta, "valor": val,
                              "archivo_procesado": src[0], "columna": src[1], "clave": clave, "anio": anio})
        return cell

    @staticmethod
    def f(ws, r, c, formula, fmt):
        cell = ws.cell(r, c, formula)
        cell.font, cell.number_format = GRN, fmt
        return cell

    @staticmethod
    def header(ws, headers, height=58):
        for j, h in enumerate(headers, 1):
            c = ws.cell(1, j, h)
            c.font, c.fill = HFONT, HDR
            c.alignment = Alignment(wrap_text=True, vertical="bottom", horizontal="center")
        ws.row_dimensions[1].height = height

    def fuentes(self):
        _hoja_actualizacion(self.wb)
        fu = self.wb.create_sheet("Fuentes")
        man = pd.read_csv(MANIFEST)
        # vigente = es la versión más reciente de su archivo (las anteriores se conservan para auditoría)
        base = man.archivo.astype(str).map(base_name)
        ultimo = base.to_frame("b").assign(i=range(len(man))).groupby("b").i.max()
        man["vigente"] = ["Sí" if ultimo[b] == i else "No (hay versión más reciente)" for i, b in enumerate(base)]
        # documentos que se capturaron una sola vez en referencia/ (no se descargan en cada computadora)
        man = pd.concat([man, fuentes_ref().assign(vigente="Sí (capturado una vez en la carpeta referencia)")], ignore_index=True)
        for j, h in enumerate(man.columns, 1):
            c = fu.cell(1, j, h)
            c.font, c.fill = HFONT, HDR
        for i, row in enumerate(man.itertuples(index=False), 2):
            for j, v in enumerate(row, 1):
                fu.cell(i, j, None if pd.isna(v) else v).font = Font(name=FONT, size=9)
        for col, w in zip("ABCDEFGH", [42, 30, 70, 22, 66, 11, 50, 16]):
            fu.column_dimensions[col].width = w
        va = self.wb.create_sheet("Validaciones")
        va["A1"] = "Se llena al correr validate_nacional.py"
        va.sheet_state = "hidden"          # se ve con clic derecho en cualquier pestaña > Mostrar

    def save(self, out: Path, nombre_capturas: str | None):
        self.wb.calculation = CalcProperties(fullCalcOnLoad=True)
        self.wb.save(out)
        if nombre_capturas is None:
            return
        pd.DataFrame(self.capturas).to_csv(out.parent / nombre_capturas, index=False)


def _fijas(ws, r: int, m) -> None:
    """Clave_GEO, municipio, estado y 'Calificado por Fitch' (Sí, en verde, o No). La clave es numérica como en la base y
    se muestra con los 5 dígitos de INEGI (04002)."""
    for j, v in enumerate([int(m.clave_geo), m.municipio, m.estado, "Sí" if m.calificado else "No"], 1):
        ws.cell(r, j, v).font = BLK
    ws.cell(r, 1).number_format = "00000"
    ws.cell(r, 4).alignment = Alignment(horizontal="center")
    if m.calificado:
        ws.cell(r, 4).fill = SI_FITCH


def anios_imss() -> list[int]:
    """Años de la pestaña Empleo Salario: de nacional.imss_desde al último diciembre descargado (crece solo). Si falta uno
    intermedio, se queda en la lista para que se vea el hueco."""
    d = load("imss_mun.csv")
    ini = load_config()["nacional"]["imss_desde"]
    fin = int(d.anio.max()) if d is not None and len(d) else datetime.now().year - 2
    return list(range(ini, fin + 1))


_IDX: dict = {}      # índices de búsqueda por tabla; se guarda la tabla para que su id no se reutilice


def _get(df, val, **k):
    """Valor de la columna `val` en la fila que cumple k (None si no hay). Usa un índice: son miles de búsquedas."""
    llaves = tuple(k)
    if (id(df), val, llaves) not in _IDX:
        d = df.drop_duplicates(list(llaves))
        ks = zip(*(d[c] for c in llaves)) if len(d) else []
        _IDX[(id(df), val, llaves)] = (df, dict(zip(ks, d[val])))
    v = _IDX[(id(df), val, llaves)][1].get(tuple(k.values()))
    return None if v is None or pd.isna(v) else v


# =================================================================================================== LocalAI
def build_localai(out: Path, mun: pd.DataFrame | None = None) -> dict:
    """mun: None = todos los municipios. Con un subconjunto arma solo las pestañas con fórmulas (lo usa la validación
    para recalcular una muestra con un motor independiente)."""
    completo = mun is None
    _IDX.clear()
    cfg = load_config()
    A = cfg["anios"]
    pob_y, pib_y, (t0, t1) = A["poblacion"], A["pib"], A["tmac_poblacion"]
    YL = cfg["nacional"]["anios_local"]
    mun = municipios() if completo else mun
    ents = [e for e in ENTIDADES if e]
    pob, pibe, ce, cee = load("pob_mun.csv"), load("pibe_ent.csv"), load("ce_mun.csv"), load("ce_ent.csv")
    ilmm, mp, rem = load("ilmm_mun.csv"), load("marg_pobreza_mun.csv"), load("remesas.csv")
    tc, tur = load("tipo_cambio.csv"), load("turismo.csv")
    ge, gm, YT = load("geo_ent.csv"), load("geo_mun.csv"), anios_turismo()
    rem = rem[rem.nivel == "mun"]
    B = Libro()

    # ---------------- Insumos
    ins = B.wb.active
    ins.title = "Insumos"
    ins["A1"] = f"Insumos estatales de LocalAI ({len(mun):,} municipios)"
    ins["A1"].font = Font(name=FONT, size=13, bold=True)
    ins["A2"] = "Texto azul = dato capturado de la fuente (ver Fuentes y lineage). Todo lo demás del libro son fórmulas."
    ins["A2"].font = NOTE
    H = (["Clave Ent", "Estado", "VACB estatal 2023 (MXN millones)", "UE estatales 2023"]
         + [f"PIBE corrientes {y}" for y in pib_y] + [f"PIBE constantes 2018 {y}" for y in pib_y] + ["Superficie estatal (km2)"])
    cSU = len(H)
    for j, h in enumerate(H, 1):
        c = ins.cell(4, j, h)
        c.font, c.fill = HFONT, HDR
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ins.row_dimensions[4].height = 42
    r0 = 5
    cN = {y: 5 + i for i, y in enumerate(pib_y)}
    cR = {y: 5 + len(pib_y) + i for i, y in enumerate(pib_y)}
    for i, e in enumerate(ents):
        r = r0 + i
        ins.cell(r, 1, int(e)).font = BLK
        ins.cell(r, 2, ENTIDADES[e][0]).font = BLK
        B.cap(ins, r, 3, _get(cee, "vacb_2023", cve_ent=e), "#,##0.00", f"{ENTIDADES[e][0]} VACB estatal",
              ("ce_ent.csv", "estatal_vacb_2023"), int(e), None)
        B.cap(ins, r, 4, _get(cee, "ue_2023", cve_ent=e), "#,##0", f"{ENTIDADES[e][0]} UE estatales",
              ("ce_ent.csv", "estatal_ue_2023"), int(e), None)
        for y in pib_y:
            B.cap(ins, r, cN[y], _get(pibe, "pibe_corrientes", cve_ent=e, anio=y), "#,##0.00",
                  f"{ENTIDADES[e][0]} PIBE corrientes {y}", ("pibe_ent.csv", "pibe_corrientes"), int(e), y)
            B.cap(ins, r, cR[y], _get(pibe, "pibe_constantes_2018", cve_ent=e, anio=y), "#,##0.00",
                  f"{ENTIDADES[e][0]} PIBE constantes {y}", ("pibe_ent.csv", "pibe_constantes_2018"), int(e), y)
        B.cap(ins, r, cSU, _get(ge, "superficie_km2", cve_ent=e), "#,##0.00", f"{ENTIDADES[e][0]} superficie",
              ("geo_ent.csv", "superficie_km2"), int(e), None)
    r1 = r0 + len(ents) - 1
    KEY = f"Insumos!$A${r0}:$A${r1}"

    def ent(col: int, r: int) -> str:
        return f"INDEX(Insumos!${L(col)}${r0}:${L(col)}${r1},MATCH(INT($A{r}/1000),{KEY},0))"

    rt = r1 + 3
    ins.cell(rt, 1, f"Tipo de cambio promedio anual (Banxico {cfg['nacional']['tc_serie']}, MXN por USD)").font = Font(name=FONT, bold=True)
    TC = {}
    for k, y in enumerate(YL):
        ins.cell(rt + 1 + k, 1, y).font = BLK
        c = B.cap(ins, rt + 1 + k, 2, _get(tc, "tipo_cambio", anio=y), "0.0000", f"Tipo de cambio {y}",
                  ("tipo_cambio.csv", "tipo_cambio"), None, y)
        c.fill = YEL
        TC[y] = f"Insumos!$B${rt + 1 + k}"

    # Turismo: una tabla por año con los centros que reportaron (centro -> municipio)
    TUR = {}
    col0 = 4
    for k, y in enumerate(YT):
        c0 = col0 + k * 6
        ins.cell(rt, c0, f"Centros turísticos DataTur {y} (solo los que reportaron)").font = Font(name=FONT, bold=True)
        for j, h in enumerate(["Centro", "Clave_GEO", "Llegada de turistas", "Cuartos ocupados", "Cuartos disponibles"]):
            c = ins.cell(rt + 1, c0 + j, h)
            c.font, c.fill = HFONT, HDR
        t = tur[(tur.nivel == "centro") & (tur.anio == y) & tur.llegada_turistas.notna()].sort_values(["clave", "nombre"])
        for i, x in enumerate(t.itertuples(), rt + 2):
            ins.cell(i, c0, x.nombre).font = BLK
            ins.cell(i, c0 + 1, int(x.clave)).font = BLK
            for j, campo in ((2, "llegada_turistas"), (3, "cuartos_ocupados"), (4, "cuartos_disponibles")):
                B.cap(ins, i, c0 + j, getattr(x, campo), "#,##0", f"{x.nombre} {campo} {y}",
                      ("turismo.csv", f"centro:{x.nombre}:{campo}"), int(x.clave), y)
        last = rt + 1 + max(len(t), 1)
        rng = lambda j: f"Insumos!${L(c0 + j)}${rt + 2}:${L(c0 + j)}${last}"  # noqa: E731
        TUR[y] = {"clave": rng(1), "lleg": rng(2), "ocu": rng(3), "dis": rng(4)}
    nr = rt + 3 + max(tur[tur.nivel == "centro"].groupby("anio").size().max(), 4)
    for i, tx in enumerate([
        "Metodología PIB municipal: PIBMun = %VACB × PIBE. %VACB = VACB del municipio / VACB de SU estado",
        "(Censos Económicos 2024, ref. 2023). Nominal con PIBE corriente del estado; crecimiento real con PIBE a precios de 2018.",
        "Consecuencia (se reporta, no se corrige): el crecimiento real de cada municipio es igual al de su estado.",
        "Turismo: llegada = suma de los centros DataTur ubicados en el municipio; ocupación = cuartos ocupados / disponibles.",
        "Desocupación e informalidad: ILMM de INEGI, ediciones 1er trimestre 2024 y 2025 (estimación en áreas pequeñas).",
    ]):
        ins.cell(nr + i, 1, tx).font = Font(name=FONT, size=10, bold=(i == 0))
    for col, w in zip("ABCD", [12, 24, 18, 14]):
        ins.column_dimensions[col].width = w

    # ---------------- Sociodemográficas
    sd = B.wb.create_sheet("Sociodemográficas", 0)
    HS = (["Clave_GEO", "Municipio", "Estado", FITCH] + [f"Población {y}" for y in pob_y]
          + [f"Población TMAC ({str(t0)[2:]}-{str(t1)[2:]})"]
          + [f"Producto Interno Bruto Municipal (PIBM) {pib_y[0]} (MXN Millones)"]
          + [f"Producto Interno Bruto Municipal (PIBM) {y}" for y in pib_y[1:]]
          + [f"Crecimiento Real del PIBM {y}" for y in pib_y[1:]]
          + [f"TMAC ({str(pib_y[0])[2:]}-{str(pib_y[-1])[2:]})"]
          + [f"PIBM Nominal Per Capita {y} (MXN)" for y in YL]
          + [f"Tasa de Desocupacion {y} (%)" for y in YL] + [f"Tasa de Informalidad {y} (%)" for y in YL]
          + ["Grado Marginación", "Población en Situación de Pobreza"])
    Libro.header(sd, HS)
    cP = {y: 5 + i for i, y in enumerate(pob_y)}
    cTp = 5 + len(pob_y)
    cPIB = {y: cTp + 1 + i for i, y in enumerate(pib_y)}
    cCR = {y: cPIB[pib_y[-1]] + i for i, y in enumerate(pib_y[1:], 1)}
    cTM = cCR[pib_y[-1]] + 1
    cPC = {y: cTM + 1 + i for i, y in enumerate(YL)}
    cDE = {y: cPC[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    cIN = {y: cDE[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    cMA, cPO = cIN[YL[-1]] + 1, cIN[YL[-1]] + 2

    # ---------------- Económicas
    ec = B.wb.create_sheet("Económicas", 1)
    HE = (["Clave_GEO", "Municipio", "Estado", FITCH, "VACB  2023 (MXN millones)", "VACB Municipal/VACB Estatal",
           "Unidades Económicas como Porcentaje del Estado (%)"]
          + [f"Porcentaje de Ocupación Hotelera {y}" for y in YL] + [f"Llegada de Turistas {y}" for y in YL]
          + [f"Tipo de Cambio Promedio Anual {y} (MXN/USD)" for y in YL] + [f"PIBM {y} (USD millones)" for y in YL]
          + [f"Remesas {y} (USD millones)" for y in YL] + [f"Remesas a PIBM {y} (%)" for y in YL]
          + ["Unidades Económicas 2023"])
    Libro.header(ec, HE)
    eV, eS, eU = 5, 6, 7
    eO = {y: 8 + i for i, y in enumerate(YL)}
    eL = {y: eO[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    eT = {y: eL[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    eP = {y: eT[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    eR = {y: eP[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    eRP = {y: eR[YL[-1]] + 1 + i for i, y in enumerate(YL)}
    eUE = eRP[YL[-1]] + 1
    n = len(mun)
    con_serie = set(rem[rem.remesas_usd_mill.notna()].clave.astype(int))
    ecA, ecE = f"'Económicas'!$A$2:$A${n + 1}", f"'Económicas'!${L(eS)}$2:${L(eS)}${n + 1}"
    sdA = f"'Sociodemográficas'!$A$2:$A${n + 1}"

    for i, m in enumerate(mun.itertuples()):
        r = 2 + i
        c = int(m.clave_geo)
        nodato = "" if m.calificado else SIN_DATO
        for ws in (sd, ec):
            _fijas(ws, r, m)
        # Socio
        for y in pob_y:
            B.cap(sd, r, cP[y], _get(pob, "poblacion", clave_geo=c, anio=y), "#,##0", f"{m.municipio} población {y}",
                  ("pob_mun.csv", "poblacion"), c, y, motivo=nodato)
        a, b = L(cP[t0]), L(cP[t1])
        Libro.f(sd, r, cTp, f'=IFERROR((({b}{r}/{a}{r})^(1/{t1 - t0})-1)*100,"")', "0.00")
        share = f"INDEX({ecE},MATCH($A{r},{ecA},0))"
        for y in pib_y:
            Libro.f(sd, r, cPIB[y], f'=IFERROR({share}*{ent(cN[y], r)},"")', "#,##0.00")
        for y in pib_y[1:]:
            Libro.f(sd, r, cCR[y], f'=IFERROR((({share}*{ent(cR[y], r)})/({share}*{ent(cR[y - 1], r)})-1)*100,"")', "0.00")
        Libro.f(sd, r, cTM, f'=IFERROR(((({share}*{ent(cR[pib_y[-1]], r)})/({share}*{ent(cR[pib_y[0]], r)}))'
                            f'^(1/{pib_y[-1] - pib_y[0]})-1)*100,"")', "0.00")
        for y in YL:
            Libro.f(sd, r, cPC[y], f'=IFERROR({L(cPIB[y])}{r}*1000000/{L(cP[y])}{r},"")', "#,##0.00")
            B.cap(sd, r, cDE[y], _get(ilmm, "tasa_desocupacion", clave_geo=c, anio=y), "0.00",
                  f"{m.municipio} desocupación {y}", ("ilmm_mun.csv", "tasa_desocupacion"), c, y, motivo=nodato)
            B.cap(sd, r, cIN[y], _get(ilmm, "tasa_informalidad", clave_geo=c, anio=y), "0.00",
                  f"{m.municipio} informalidad {y}", ("ilmm_mun.csv", "tasa_informalidad"), c, y, motivo=nodato)
        B.cap(sd, r, cMA, _get(mp, "grado_marginacion", clave_geo=c), "@", f"{m.municipio} marginación",
              ("marg_pobreza_mun.csv", "grado_marginacion"), c, 2020, motivo=nodato)
        B.cap(sd, r, cPO, _get(mp, "pobreza_pct", clave_geo=c), "0.00", f"{m.municipio} pobreza",
              ("marg_pobreza_mun.csv", "pobreza_pct"), c, 2020, motivo=nodato)
        for j in range(1, cPO + 1):
            if j != 4 or not m.calificado:
                sd.cell(r, j).fill = BAND[i % 2]
            sd.cell(r, j).border = THIN
        # Económicas
        B.cap(ec, r, eV, _get(ce, "vacb_2023", clave_geo=c), "#,##0.00", f"{m.municipio} VACB",
              ("ce_mun.csv", "vacb_2023"), c, None, motivo="confidencial en el censo" if m.calificado else CONFID)
        Libro.f(ec, r, eS, f'=IF({L(eV)}{r}="","",IFERROR({L(eV)}{r}/{ent(3, r)},""))', "0.00%")
        Libro.f(ec, r, eU, f'=IF({L(eUE)}{r}="","",IFERROR({L(eUE)}{r}/{ent(4, r)},""))', "0.00%")
        for y in YL:
            t = TUR[y]
            hay = f"COUNTIF({t['clave']},$A{r})"
            Libro.f(ec, r, eO[y], f'=IF({hay}=0,"",SUMIF({t["clave"]},$A{r},{t["ocu"]})/SUMIF({t["clave"]},$A{r},{t["dis"]}))', "0%")
            Libro.f(ec, r, eL[y], f'=IF({hay}=0,"",SUMIF({t["clave"]},$A{r},{t["lleg"]}))', "#,##0")
            Libro.f(ec, r, eT[y], f"={TC[y]}", "0.0000")
            Libro.f(ec, r, eP[y], f'=IFERROR(INDEX(\'Sociodemográficas\'!${L(cPIB[y])}$2:${L(cPIB[y])}${n + 1},'
                                  f'MATCH($A{r},{sdA},0))/{L(eT[y])}{r},"")', "#,##0.00")
            B.cap(ec, r, eR[y], _get(rem, "remesas_usd_mill", clave=c, anio=y), "#,##0.00",
                  f"{m.municipio} remesas {y}", ("remesas.csv", "remesas_usd_mill"), c, y,
                  motivo="sin serie en Banxico CE166" if c not in con_serie else nodato)
            Libro.f(ec, r, eRP[y], f'=IF({L(eR[y])}{r}="","",IFERROR({L(eR[y])}{r}/{L(eP[y])}{r},""))', "0.00%")
        B.cap(ec, r, eUE, _get(ce, "ue_2023", clave_geo=c), "#,##0", f"{m.municipio} UE", ("ce_mun.csv", "ue_2023"), c, None,
              motivo=nodato)
        for j in range(1, eUE + 1):
            ec.cell(r, j).border = Border(bottom=Side(style="thin", color="D9D9D9"))

    for ws, last, wid in ((sd, cPO, [10, 40, 18, 12]), (ec, eUE, [10, 40, 18, 12])):
        ws.auto_filter.ref = f"A1:{L(last)}{n + 1}"
        ws.freeze_panes = "E2"
        for j in range(1, last + 1):
            ws.column_dimensions[L(j)].width = wid[j - 1] if j <= 4 else 13

    cols = {"pob": cP, "pib": cPIB, "cr": cCR, "tmac": cTM, "pc": cPC, "tmac_pob": cTp, "des": cDE, "inf": cIN, "pobreza": cPO,
            "eV": eV, "eS": eS, "eU": eU, "eUE": eUE, "eO": eO, "eL": eL, "eT": eT, "eP": eP, "eR": eR, "eRP": eRP}
    if not completo:
        _hoja_rezago_eic(B, [(int(m.clave_geo), m) for m in mun.itertuples()], "mun", ["Clave_GEO", "Municipio", "Estado", FITCH], 2)
        cols["geo"] = _hoja_geo_mun(B, mun, gm, YT, TUR, lambda r: ent(cSU, r), 3)
        B.save(out, None)
        return {"cols": cols, "wb": B.wb}

    # ---------------- Empleo Salario (IMSS, diciembre de cada año). Las columnas A-E son las de la base
    es = B.wb.create_sheet("Empleo Salario", 2)
    TNR = Font(name="Times New Roman", size=11)
    for j, h in enumerate(["Clave_GEO", "Municipio", "Año", "Puestos de Trabajo", "Salario Promedio", "Estado", FITCH], 1):
        es.cell(1, j, h).font = TNR
    imss, AI = load("imss_mun.csv"), anios_imss()
    con = set() if imss is None else set(imss.anio)
    conocidos = set() if imss is None else set(imss_claves().clave_geo.dropna())
    r = 2
    for m in mun.itertuples():
        c = int(m.clave_geo)
        for y in AI:
            for j, v in ((1, c), (2, m.municipio), (3, y), (6, m.estado), (7, "Sí" if m.calificado else "No")):
                es.cell(r, j, v).font = TNR
            es.cell(r, 1).number_format = "00000"
            motivo = IMSS_FALTA if y not in con else IMSS_CDMX if m.cve_ent == 9 else IMSS_SIN if c in conocidos else IMSS_CLAVE
            for col, campo, fmt in ((4, "puestos", "#,##0"), (5, "salario_promedio", "0.00")):
                B.cap(es, r, col, _get(imss, campo, clave_geo=c, anio=y) if y in con else None, fmt,
                      f"{m.municipio} {campo} {y}", ("imss_mun.csv", campo), c, y, motivo=motivo)
            r += 1
    es.freeze_panes = "A2"
    es.auto_filter.ref = f"A1:G{r - 1}"
    for col, w in zip("ABCDEFG", [11, 40, 8, 20, 18, 20, 20]):
        es.column_dimensions[col].width = w
    re_cols = _hoja_rezago_eic(B, [(int(m.clave_geo), m) for m in mun.itertuples()],
                               "mun", ["Clave_GEO", "Municipio", "Estado", FITCH], 3)
    cols["geo"] = _hoja_geo_mun(B, mun, gm, YT, TUR, lambda r: ent(cSU, r), 4)
    _hoja_notas(B.wb, f"Notas para el revisor · LocalAI ({len(mun):,} municipios)", notas_localai(mun), 5)
    B.fuentes()
    B.save(out, "capturas_localai.csv")
    return {"faltantes": B.faltantes, "capturas": B.capturas, "cols": {**cols, "re": re_cols}, "wb": B.wb}


# =================================================================================================== RegionAI
def build_regionai(out: Path) -> dict:
    _IDX.clear()
    cfg = load_config()
    Y = cfg["nacional"]["anios_regionai"]
    YP = [y for y in Y if y in (2016, 2018, 2020, 2022, 2024)]
    pob, pibe, des = load("pob_ent.csv"), load("pibe_ent.csv"), load("desocupacion_ent.csv")
    pobr, rem, tur = load("pobreza_ent.csv"), load("remesas.csv"), load("turismo.csv")
    exp, tc = load("exportaciones_ent.csv"), load("tipo_cambio.csv")
    ied = load("ied_ent.csv")
    inf = load("informalidad_ent.csv")
    B = Libro()
    ents = list(range(33))

    # ---------------- Insumos
    ins = B.wb.active
    ins.title = "Insumos"
    ins["A1"] = "Insumos de RegionAI (32 entidades y Nacional)"
    ins["A1"].font = Font(name=FONT, size=13, bold=True)
    ins["A2"] = "Texto azul = dato capturado de la fuente. Todo lo demás del libro son fórmulas."
    ins["A2"].font = NOTE
    ins.cell(4, 1, "Año").font = HFONT
    ins.cell(4, 1).fill = HDR
    ins.cell(5, 1, f"Tipo de cambio (Banxico {cfg['nacional']['tc_serie']})").font = BLK
    TC = {}
    for j, y in enumerate(Y, 2):
        c = ins.cell(4, j, y)
        c.font, c.fill = HFONT, HDR
        x = B.cap(ins, 5, j, _get(tc, "tipo_cambio", anio=y), "0.0000", f"Tipo de cambio {y}", ("tipo_cambio.csv", "tipo_cambio"), None, y)
        x.fill = YEL
        TC[y] = f"Insumos!${L(j)}$5"
    # bloques por entidad: PIBE real 2014, cuartos ocupados y disponibles 2015-2025
    r0 = 8
    hdr = ["Id", "Entidad", "PIBE constantes 2018, 2014"] + [f"Cuartos ocupados {y}" for y in Y] + [f"Cuartos disponibles {y}" for y in Y]
    for j, h in enumerate(hdr, 1):
        c = ins.cell(r0 - 1, j, h)
        c.font, c.fill = HFONT, HDR
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ins.row_dimensions[r0 - 1].height = 40
    iO = {y: 4 + i for i, y in enumerate(Y)}
    iD = {y: 4 + len(Y) + i for i, y in enumerate(Y)}
    te = tur[tur.nivel == "ent"]
    for i, e in enumerate(ents):
        r = r0 + i
        ins.cell(r, 1, f"{e:02d}").font = BLK
        ins.cell(r, 2, ENTIDADES[e][0]).font = BLK
        B.cap(ins, r, 3, _get(pibe, "pibe_constantes_2018", cve_ent=e, anio=2014), "#,##0", f"{ENTIDADES[e][0]} PIBE real 2014",
              ("pibe_ent.csv", "pibe_constantes_2018"), e, 2014)
        for y in Y:
            nom = "Total general" if e == 0 else None
            sel = te[(te.clave == e) & (te.anio == y)]
            if e == 0:
                sel = te[(te.nombre == "Total general") & (te.anio == y)]
            o = sel.cuartos_ocupados.iloc[0] if len(sel) else None
            d = sel.cuartos_disponibles.iloc[0] if len(sel) else None
            nm = sel.nombre.iloc[0] if len(sel) else nom
            B.cap(ins, r, iO[y], o, "#,##0", f"{ENTIDADES[e][0]} cuartos ocupados {y}", ("turismo.csv", f"ent:{nm}:cuartos_ocupados"), e, y)
            B.cap(ins, r, iD[y], d, "#,##0", f"{ENTIDADES[e][0]} cuartos disponibles {y}", ("turismo.csv", f"ent:{nm}:cuartos_disponibles"), e, y)
    ins.column_dimensions["A"].width = 8
    ins.column_dimensions["B"].width = 22

    def bloque(ws, start, titulo, anios):
        cols = {y: start + i for i, y in enumerate(anios)}
        for y, c in cols.items():
            ws.cell(1, c, f"{titulo} {y}")
        return cols, start + len(anios)

    # ---------------- Sociodemográficas
    sd = B.wb.create_sheet("Sociodemográficas", 0)
    nxt = 3
    sP, nxt = bloque(sd, nxt, "Población", Y)
    sPM, nxt = bloque(sd, nxt, "Población (Millones de habitantes)", Y)
    sR, nxt = bloque(sd, nxt, "Producto Interno Bruto (Millones de pesos, 2018=100)", Y)
    sCR, nxt = bloque(sd, nxt, "Crecimiento Real del PIBE (%)", Y)
    sN, nxt = bloque(sd, nxt, "Producto Interno Bruto (Millones de pesos)", Y)
    sPC, nxt = bloque(sd, nxt, "PIBE per Cápita", Y)
    sD, nxt = bloque(sd, nxt, "Tasa de Desocupación Promedio Anual (%)", Y)
    sI, nxt = bloque(sd, nxt, "Tasa de Informalidad Promedio Anual (%)", Y)
    sPO, nxt = bloque(sd, nxt, "Población en Situación de Pobreza (%)", YP)
    sd.cell(1, 1, "Id")
    sd.cell(1, 2, "Entidad Federativa")
    Libro.header(sd, [sd.cell(1, j).value for j in range(1, nxt)], 70)

    # ---------------- Económicas
    ec = B.wb.create_sheet("Económicas", 1)
    nx = 3
    eRP, nx = bloque(ec, nx, "Remesas a PIBE (%)", Y)
    eXP, nx = bloque(ec, nx, "Exportaciones a PIBE (%)", Y)
    eIP, nx = bloque(ec, nx, "IED a PIBE (%)", Y)
    eLL, nx = bloque(ec, nx, "Llegada de Turistas", Y)
    eOC, nx = bloque(ec, nx, "Ocupación Hotelera (%)", Y)
    eTC, nx = bloque(ec, nx, "Tipo de Cambio Promedio Anual (MXN/USD)", Y)
    eUS, nx = bloque(ec, nx, "PIBE (USD millones)", Y)
    eRE, nx = bloque(ec, nx, "Remesas (USD millones)", Y)
    eEX, nx = bloque(ec, nx, "Exportaciones (USD miles)", Y)
    eIE, nx = bloque(ec, nx, "IED (USD millones)", Y)
    ec.cell(1, 1, "Id")
    ec.cell(1, 2, "Entidad")
    Libro.header(ec, [ec.cell(1, j).value for j in range(1, nx)], 70)

    re_ = rem[rem.nivel == "ent"]
    for i, e in enumerate(ents):
        r = 2 + i
        ri = r0 + i
        nom = ENTIDADES[e][0]
        for ws in (sd, ec):
            ws.cell(r, 1, f"{e:02d}").font = BLK
            ws.cell(r, 2, nom).font = BLK
        for y in Y:
            B.cap(sd, r, sP[y], _get(pob, "poblacion", cve_ent=e, anio=y), "#,##0", f"{nom} población {y}", ("pob_ent.csv", "poblacion"), e, y)
            Libro.f(sd, r, sPM[y], f'=IFERROR({L(sP[y])}{r}/1000000,"")', "0.0")
            B.cap(sd, r, sR[y], _get(pibe, "pibe_constantes_2018", cve_ent=e, anio=y), "#,##0", f"{nom} PIBE real {y}",
                  ("pibe_ent.csv", "pibe_constantes_2018"), e, y)
            prev = f"Insumos!$C${ri}" if y == Y[0] else f"{L(sR[y - 1])}{r}"
            Libro.f(sd, r, sCR[y], f'=IFERROR(({L(sR[y])}{r}/{prev}-1)*100,"")', "0.0")
            B.cap(sd, r, sN[y], _get(pibe, "pibe_corrientes", cve_ent=e, anio=y), "#,##0", f"{nom} PIBE nominal {y}",
                  ("pibe_ent.csv", "pibe_corrientes"), e, y)
            Libro.f(sd, r, sPC[y], f'=IFERROR({L(sN[y])}{r}*1000000/{L(sP[y])}{r},"")', "#,##0")
            B.cap(sd, r, sD[y], _get(des, "tasa_desocupacion", cve_ent=e, anio=y), "0.00", f"{nom} desocupación {y}",
                  ("desocupacion_ent.csv", "tasa_desocupacion"), e, y)
            B.cap(sd, r, sI[y], None if inf is None else _get(inf, "tasa_informalidad", cve_ent=e, anio=y), "0.00",
                  f"{nom} informalidad {y}", ("informalidad_ent.csv", "tasa_informalidad"), e, y,
                  motivo="falta informalidad_ent.csv")
            # Económicas
            B.cap(ec, r, eRE[y], _get(re_, "remesas_usd_mill", clave=e, anio=y), "#,##0", f"{nom} remesas {y}",
                  ("remesas.csv", "remesas_usd_mill"), e, y)
            B.cap(ec, r, eEX[y], _get(exp, "exportaciones_usd_miles", cve_ent=e, anio=y), "#,##0", f"{nom} exportaciones {y}",
                  ("exportaciones_ent.csv", "exportaciones_usd_miles"), e, y)
            B.cap(ec, r, eIE[y], None if ied is None else _get(ied, "ied_usd_mill", cve_ent=e, anio=y), "#,##0.0",
                  f"{nom} IED {y}", ("ied_ent.csv", "ied_usd_mill"), e, y, motivo="IED: falta descarga manual (SE)")
            sel = te[(te.nombre == "Total general") if e == 0 else (te.clave == e)]
            sel = sel[sel.anio == y]
            B.cap(ec, r, eLL[y], sel.llegada_turistas.iloc[0] if len(sel) else None, "#,##0", f"{nom} llegada de turistas {y}",
                  ("turismo.csv", f"ent:{sel.nombre.iloc[0] if len(sel) else ''}:llegada_turistas"), e, y)
            Libro.f(ec, r, eOC[y], f'=IFERROR(Insumos!{L(iO[y])}{ri}/Insumos!{L(iD[y])}{ri}*100,"")', "0.00")
            Libro.f(ec, r, eTC[y], f"={TC[y]}", "0.0000")
            Libro.f(ec, r, eUS[y], f"=IFERROR('Sociodemográficas'!{L(sN[y])}{r}/{L(eTC[y])}{r},\"\")", "#,##0")
            Libro.f(ec, r, eRP[y], f'=IFERROR({L(eRE[y])}{r}/{L(eUS[y])}{r}*100,"")', "0.0")
            Libro.f(ec, r, eXP[y], f'=IFERROR({L(eEX[y])}{r}/1000/{L(eUS[y])}{r}*100,"")', "0.0")
            Libro.f(ec, r, eIP[y], f'=IF({L(eIE[y])}{r}="","",{L(eIE[y])}{r}/{L(eUS[y])}{r}*100)', "0.0")
        for y in YP:
            B.cap(sd, r, sPO[y], _get(pobr, "pobreza_pct", cve_ent=e, anio=y), "0.00", f"{nom} pobreza {y}",
                  ("pobreza_ent.csv", "pobreza_pct"), e, y)
        for ws, last in ((sd, nxt - 1), (ec, nx - 1)):
            for j in range(1, last + 1):
                ws.cell(r, j).border = THIN
                if ws is sd:
                    ws.cell(r, j).fill = BAND[i % 2]
    for ws, last in ((sd, nxt - 1), (ec, nx - 1)):
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = f"A1:{L(last)}{len(ents) + 1}"
        ws.column_dimensions["A"].width = 5
        ws.column_dimensions["B"].width = 22
        for j in range(3, last + 1):
            ws.column_dimensions[L(j)].width = 13
    it_cols = _hoja_itaee(B, ents, Y, 2)
    re_cols = _hoja_rezago_eic(B, [(e, [f"{e:02d}", ENTIDADES[e][0]]) for e in ents], "ent", ["Id", "Entidad Federativa"], 3)
    geo_cols = _hoja_geo_ent(B, ents, 4)
    _hoja_notas(B.wb, "Notas para el revisor · RegionAI (32 entidades y Nacional)", notas_regionai(), 5)
    _tabla_ied_original(B, eIE)
    _tabla_ied_componentes(B)
    B.fuentes()
    B.save(out, "capturas_regionai.csv")
    return {"faltantes": B.faltantes, "capturas": B.capturas,
            "cols": {"sP": sP, "sPM": sPM, "sR": sR, "sCR": sCR, "sN": sN, "sPC": sPC, "sD": sD, "sI": sI, "sPO": sPO,
                     "eRP": eRP, "eXP": eXP, "eIP": eIP, "eLL": eLL, "eOC": eOC, "eTC": eTC, "eUS": eUS,
                     "eRE": eRE, "eEX": eEX, "eIE": eIE, "r0": r0, "iO": iO, "iD": iD, "re": re_cols, "it": it_cols, "geo": geo_cols}}


# =================================================================================================== ITAEE
HOJA_ITAEE = "ITAEE"


def _hoja_itaee(B: "Libro", ents: list[int], Y: list[int], pos: int) -> dict:
    """ITAEE por entidad: primero los crecimientos (fórmulas) y a la derecha los índices de INEGI (captura). Los trimestres
    llegan hasta el último publicado, así que la pestaña crece sola."""
    d = load("itaee_ent.csv")
    d = pd.DataFrame(columns=["cve_ent", "anio", "periodo", "indice"]) if d is None else d
    hay = set(zip(d.anio, d.periodo))
    trim = sorted((y, p) for y, p in hay if p in ("T1", "T2", "T3", "T4") and y >= Y[0] - 1)
    ya = [Y[0] - 1] + [y for y in Y]
    ult = trim[-1][0] if trim else Y[-1]
    parcial = [(ult, p) for y, p in trim if y == ult] if (ult, "A") not in hay and trim else []     # año en curso
    nt = lambda y, p: f"{p[1]}T {y}"  # noqa: E731
    col, c = {}, 3
    H = ["Id", "Entidad Federativa"]
    for y in Y:
        col[("ca", y)], c = c, c + 1
        H.append(f"Crecimiento anual del ITAEE {y} (%)")
    if parcial:
        col[("cp", ult)], c = c, c + 1
        H.append(f"Crecimiento acumulado {nt(*parcial[0])} a {nt(*parcial[-1])} vs. mismo periodo de {ult - 1} (%)")
    for y, p in trim:
        if y >= Y[0]:
            col[("ct", y, p)], c = c, c + 1
            H.append(f"Variación anual {nt(y, p)} (%)")
    for y in ya:
        col[("ia", y)], c = c, c + 1
        H.append(f"Índice anual {y} (2018=100)")
    for y, p in trim:
        col[("it", y, p)], c = c, c + 1
        H.append(f"Índice {nt(y, p)} (2018=100)")
    ws = B.wb.create_sheet(HOJA_ITAEE, pos)
    Libro.header(ws, H, 84)
    for i, e in enumerate(ents):
        r, nom = 2 + i, ENTIDADES[e][0]
        x = lambda k, r=r: f"{L(col[k])}{r}"  # noqa: E731
        for j, v in ((1, f"{e:02d}"), (2, nom)):
            ws.cell(r, j, v).font = BLK
        for y in ya:
            B.cap(ws, r, col[("ia", y)], _get(d, "indice", cve_ent=e, anio=y, periodo="A"), "0.0", f"{nom} ITAEE índice anual {y}",
                  ("itaee_ent.csv", "indice:A"), e, y, motivo="falta itaee_ent.csv")
        for y, p in trim:
            B.cap(ws, r, col[("it", y, p)], _get(d, "indice", cve_ent=e, anio=y, periodo=p), "0.0", f"{nom} ITAEE índice {nt(y, p)}",
                  ("itaee_ent.csv", f"indice:{p}"), e, y, motivo="falta itaee_ent.csv")
        for y in Y:
            Libro.f(ws, r, col[("ca", y)], f'=IFERROR(({x(("ia", y))}/{x(("ia", y - 1))}-1)*100,"")', "0.0")
        for y, p in trim:
            if y >= Y[0]:
                Libro.f(ws, r, col[("ct", y, p)], f'=IFERROR(({x(("it", y, p))}/{x(("it", y - 1, p))}-1)*100,"")', "0.0")
        if parcial:
            a, b = ("+".join(x(("it", y, p)) for _, p in parcial) for y in (ult, ult - 1))
            Libro.f(ws, r, col[("cp", ult)], f'=IFERROR((({a})/({b})-1)*100,"")', "0.0")
        for j in range(1, c):
            ws.cell(r, j).border = THIN
    for i, tx in enumerate(["INEGI, Indicador Trimestral de la Actividad Económica Estatal (ITAEE), total de la economía, series originales, base 2018=100.",
                            "Es un índice de volumen físico: mide la evolución de cada entidad y no sirve para comparar el tamaño entre entidades.",
                            "INEGI revisa trimestres anteriores en cada publicación."]):
        ws.cell(len(ents) + 3 + i, 2, tx).font = NOTE
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{L(c - 1)}{len(ents) + 1}"
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 5, 22
    for j in range(3, c):
        ws.column_dimensions[L(j)].width = 13
    return col


# =================================================================================================== Rezago y EIC
HOJA_RE = "Rezago Social y EIC 2025"
# (columna del procesado, encabezado, formato)
COLS_RS = [
    ("indice_rs", "Índice de Rezago Social 2025", "0.00000"), ("grado_rs", "Grado de Rezago Social 2025", "@"),
    ("lugar_rs", "Lugar nacional en Rezago Social (1 = mayor rezago)", "#,##0"),
    ("analfabeta_15ymas", "Población de 15 años o más analfabeta (%)", "0.00"),
    ("no_asiste_6a14", "Población de 6 a 14 años que no asiste a la escuela (%)", "0.00"),
    ("basica_incompleta", "Población de 15 años y más con educación básica incompleta (%)", "0.00"),
    ("sin_derechohabiencia", "Población sin derechohabiencia a servicios de salud (%)", "0.00"),
    ("piso_tierra", "Viviendas con piso de tierra (%)", "0.00"), ("sin_sanitario", "Viviendas sin excusado o sanitario (%)", "0.00"),
    ("sin_agua", "Viviendas sin agua entubada (%)", "0.00"), ("sin_drenaje", "Viviendas sin drenaje (%)", "0.00"),
    ("sin_electricidad", "Viviendas sin energía eléctrica (%)", "0.00"), ("sin_lavadora", "Viviendas sin lavadora (%)", "0.00"),
    ("sin_refrigerador", "Viviendas sin refrigerador (%)", "0.00"),
]
COLS_EIC = [
    ("poblacion_eic", "Población en viviendas particulares habitadas, EIC 2025", "#,##0"),
    ("edad_mediana", "Edad mediana (años)", "0.0"),
    ("razon_dependencia", "Razón de dependencia (por cada 100 personas de 15 a 64 años)", "0.0"),
    ("escolaridad", "Grado promedio de escolaridad, 15 años y más", "0.0"),
    ("superior", "Población de 15 años y más con licenciatura o posgrado (%)", "0.00"),       # fórmula
    ("participacion", "Tasa de participación económica, 12 años y más (%)", "0.00"),
    ("hasta_1sm", "Ocupados que ganan hasta 1 salario mínimo (%)", "0.00"),
    ("con_prestaciones", "Asalariados con prestaciones laborales (%)", "0.00"),
    ("hacinamiento", "Viviendas con más de 2.5 ocupantes por cuarto (%)", "0.00"),
    ("agua_dentro", "Viviendas con agua entubada dentro de la vivienda (%)", "0.00"),
    ("internet", "Viviendas con internet (%)", "0.00"), ("computadora", "Viviendas con computadora, laptop o tablet (%)", "0.00"),
    ("automovil", "Viviendas con automóvil o camioneta (%)", "0.00"),
    ("programas_gobierno", "Hogares que reciben programas de gobierno (%)", "0.00"),
    ("hogares_dinero_exterior", "Hogares que reciben dinero de alguien que vive en otro país (%)", "0.00"),
    ("vivia_otra_entidad", "Población de 5 años y más que en 2020 vivía en otra entidad (%)", "0.00"),
    ("licenciatura", "Componente: licenciatura (%)", "0.00"), ("maestria", "Componente: maestría o especialidad (%)", "0.00"),
    ("doctorado", "Componente: doctorado (%)", "0.00"),
]
CV_MOD, CV_BAJA = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="F8CBAD")


def _hoja_rezago_eic(B: "Libro", filas: list[tuple[int, list]], nivel: str, fijos: list[str], pos: int) -> dict:
    """Pestaña con Rezago Social 2025 y la EIC 2025 (INEGI). filas = [(clave, valores de las columnas
    fijas)]; en LocalAI, en vez de los valores va la fila del municipio.
    El color de relleno marca la precisión que INEGI asigna a cada estimación de la EIC según su CV."""
    rs, eic = load("rezago_social.csv"), load("eic2025.csv")
    rs = {} if rs is None else rs[rs.nivel == nivel].set_index("clave").to_dict("index")
    eic = {} if eic is None else eic[eic.nivel == nivel].set_index(["clave", "indicador"])[["valor", "cv"]].to_dict("index")
    insuf = {c for (c, _), x in eic.items() if pd.isna(x["valor"])}       # municipios con muestra insuficiente
    ws = B.wb.create_sheet(HOJA_RE, pos)
    Libro.header(ws, fijos + [t for _, t, _ in COLS_RS + COLS_EIC], 84)
    n0 = len(fijos)
    col = {k: n0 + i for i, (k, _, _) in enumerate(COLS_RS + COLS_EIC, 1)}
    for i, (c, vals) in enumerate(filas):
        r, falta_rs, falta_eic = 2 + i, "falta rezago_social.csv", "falta eic2025.csv"
        if nivel == "mun":
            nom = vals.municipio
            _fijas(ws, r, vals)
            if not vals.calificado:
                falta_rs = falta_eic = SIN_DATO
        else:
            nom = vals[1]
            for j, v in enumerate(vals, 1):
                ws.cell(r, j, v).font = BLK
        for k, t, fmt in COLS_RS:
            hay = c in rs
            na = hay and pd.isna(rs[c][k])
            nac = c == 0 and k in RS_INDICE      # INEGI no calcula índice, grado ni lugar para el Nacional
            B.cap(ws, r, col[k], rs[c][k] if hay else None, fmt, f"{nom} {t}", ("rezago_social.csv", k), c, 2025,
                  obligatorio=not nac, motivo=RS_NA if na else falta_rs)
        for k, t, fmt in COLS_EIC:
            if k == "superior":
                a, b, d = (f"{L(col[x])}{r}" for x in ("licenciatura", "maestria", "doctorado"))
                Libro.f(ws, r, col[k], f'=IF(COUNT({a},{b},{d})<3,"",{a}+{b}+{d})', fmt)
                continue
            x = eic.get((c, k), {"valor": None, "cv": None})
            cel = B.cap(ws, r, col[k], x["valor"], fmt, f"{nom} {t}", ("eic2025.csv", k), c, 2025, motivo=RS_NA if c in insuf else falta_eic)
            if x["cv"] is not None and x["cv"] >= 15:
                cel.fill = CV_BAJA if x["cv"] >= 30 else CV_MOD
        for j in range(1, col["doctorado"] + 1):
            ws.cell(r, j).border = THIN
    fin = len(filas) + 3
    for i, (tx, fill) in enumerate([
        ("INEGI, Rezago Social (RS) 2025: índice, grado, lugar y 11 indicadores. INEGI, Encuesta Intercensal (EIC) 2025: las demás columnas.", None),
        ("El índice y el grado de rezago social no son comparables entre años; solo el orden (nota de INEGI).", None),
        ("La población de la EIC es una estimación por muestra; los valores per cápita de este libro usan CONAPO.", None),
        ("Precisión moderada según INEGI (coeficiente de variación de 15 a menos de 30 %)", CV_MOD),
        ("Precisión baja según INEGI (coeficiente de variación de 30 % o más): usar con reserva", CV_BAJA),
    ]):
        c = ws.cell(fin + i, 2, tx)
        c.font = NOTE
        if fill:
            c.fill = fill
    ws.freeze_panes = f"{L(n0 + 1)}2"
    ws.auto_filter.ref = f"A1:{L(col['doctorado'])}{len(filas) + 1}"
    for j in range(1, col["doctorado"] + 1):
        ws.column_dimensions[L(j)].width = 15 if j > n0 else ([10, 40, 18, 12] if n0 == 4 else [5, 22])[j - 1]
    return col


HOJA_GEO, HOJA_GEO_ENT = "Geografía y Turismo", "Geografía"
ROJO = PatternFill("solid", fgColor="FF7C80")


def _hoja_geo_mun(B: "Libro", mun, gm, YT: list[int], TUR: dict, sup_estado, pos: int) -> dict:
    """LocalAI: superficie, región, metrópoli, frontera, centro turístico y turismo por año. Un municipio que todavía no se ha
    clasificado va en rojo con 'Rellenar manualmente' (se llena en municipios_nuevos.xlsx, no aquí)."""
    ws = B.wb.create_sheet(HOJA_GEO, pos)
    fijas = ["Clave_GEO", "Municipio", "Estado", FITCH, "Región", "Superficie (km2)", "Porcentaje de su Estado (%)", "Tipo de Zona Urbana",
             "Nombre de Zona Metropolitana", "Franja Fronteriza", "País con el que Comparte Frontera", "Centro Turístico al que Pertenece"]
    Libro.header(ws, fijas + [f"Porcentaje Ocupación Hotelera {y}" for y in YT] + [f"Llegada de Turistas {y}" for y in YT])
    n0, n = len(fijas), len(mun)
    col = {"sup": 6, "pct": 7, "ocu": {y: n0 + 1 + i for i, y in enumerate(YT)}, "lleg": {y: n0 + len(YT) + 1 + i for i, y in enumerate(YT)}}
    ult = n0 + 2 * len(YT)
    G = gm.astype(object).where(gm.notna(), None).set_index("clave_geo").to_dict("index")
    for i, m in enumerate(mun.itertuples()):
        r, c = 2 + i, int(m.clave_geo)
        g = G[c]
        _fijas(ws, r, m)
        for j, campo, fmt in ((5, "region", "@"), (6, "superficie_km2", "#,##0.00"), (8, "tipo_zona", "@"), (9, "nombre_zona", "@"),
                              (10, "franja", "@"), (11, "paises", "@"), (12, "centro", "@")):
            B.cap(ws, r, j, g[campo], fmt, f"{m.municipio} {campo}", ("geo_mun.csv", campo), c, None,
                  obligatorio=campo in ("region", "superficie_km2", "franja"), motivo=SIN_SUPERFICIE if j == 6 else "")
        Libro.f(ws, r, 7, f'=IF(F{r}="","",F{r}/{sup_estado(r)})', "0.00%")
        for y in YT:
            t = TUR[y]
            hay = f"COUNTIF({t['clave']},$A{r})"
            Libro.f(ws, r, col["ocu"][y], f'=IF({hay}=0,"",SUMIF({t["clave"]},$A{r},{t["ocu"]})/SUMIF({t["clave"]},$A{r},{t["dis"]}))', "0.0%")
            Libro.f(ws, r, col["lleg"][y], f'=IF({hay}=0,"",SUMIF({t["clave"]},$A{r},{t["lleg"]}))', "#,##0")
        for j in range(1, ult + 1):
            x = ws.cell(r, j)
            x.border = THIN
            if g["revisar"]:
                x.fill = ROJO
        ws.cell(r, 10).alignment = Alignment(horizontal="center")
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:{L(ult)}{n + 1}"
    for j in range(1, ult + 1):
        ws.column_dimensions[L(j)].width = [10, 40, 18, 12, 14, 13, 13, 22, 44, 12, 22, 40][j - 1] if j <= n0 else 13
    return col


def _hoja_geo_ent(B: "Libro", ents: list[int], pos: int) -> dict:
    """RegionAI: superficie, municipios, capital y frontera de cada entidad. El Nacional suma los municipios con fórmula."""
    ws = B.wb.create_sheet(HOJA_GEO_ENT, pos)
    H = ["Id", "Entidad Federativa", "Superficie (km2)", "Porcentaje Nacional (%)", "Número de Municipios", "Capital", "Franja Fronteriza",
         "Tipo de Frontera", "País(es) con los que Comparte Frontera"]
    Libro.header(ws, H)
    g = load("geo_ent.csv")
    g = g.astype(object).where(g.notna(), None).set_index("cve_ent").to_dict("index")
    fin = len(ents) + 1
    for i, e in enumerate(ents):
        r, nom, x = 2 + i, ENTIDADES[e][0], g[e]
        ws.cell(r, 1, f"{e:02d}").font = BLK
        ws.cell(r, 2, nom).font = BLK
        B.cap(ws, r, 3, x["superficie_km2"], "#,##0.00", f"{nom} superficie", ("geo_ent.csv", "superficie_km2"), e, None)
        Libro.f(ws, r, 4, f"=C{r}/C$2*100", "0.00")
        if e:
            B.cap(ws, r, 5, x["municipios"], "#,##0", f"{nom} municipios", ("geo_ent.csv", "municipios"), e, None)
            B.cap(ws, r, 6, x["capital"], "@", f"{nom} capital", ("geo_ent.csv", "capital"), e, None)
            Libro.f(ws, r, 7, f'=IF(H{r}="","No","Sí")', "@")
            B.cap(ws, r, 8, x["tipo_frontera"], "@", f"{nom} tipo de frontera", ("geo_ent.csv", "tipo_frontera"), e, None, obligatorio=False)
            B.cap(ws, r, 9, x["paises"], "@", f"{nom} países", ("geo_ent.csv", "paises"), e, None, obligatorio=False)
        else:
            Libro.f(ws, r, 5, f"=SUM(E{r + 1}:E{fin})", "#,##0")
        for j in range(1, len(H) + 1):
            ws.cell(r, j).border = THIN
            ws.cell(r, j).fill = BAND[i % 2]
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{L(len(H))}{fin}"
    for col, w in zip("ABCDEFGHI", [5, 22, 15, 13, 13, 30, 13, 13, 30]):
        ws.column_dimensions[col].width = w
    return {"pct": 4, "mun": 5, "franja": 7}


def _nota_geo_mun(mun) -> tuple[str, str, str, str]:
    g = load("geo_mun.csv").fillna("")
    z, rev = g[~g.revisar].tipo_zona.value_counts(), g[g.revisar]
    pend = (f" Hay {len(rev)} municipios nuevos en rojo por rellenar: {', '.join(rev.municipio)}. Se llenan en {NUEVOS.name}, no en este libro."
            if len(rev) else "")
    return ("Geografía y Turismo",
            f"{z.get('Zona metropolitana', 0)} municipios están en una zona metropolitana, {z.get('Metrópoli municipal', 0)} son metrópoli "
            f"municipal y {z.get('Zona conurbada', 0)} están en una zona conurbada. {int((g.franja == 'Sí').sum())} colindan con otro país.{pend}",
            "Tipo y nombre de zona: Metrópolis de México 2020, la delimitación oficial vigente. Franja Fronteriza dice Sí solo si el "
            "municipio toca la línea; por eso Ensenada dice No aunque sea parte de la región fronteriza fiscal. Región: ocho regiones "
            "usadas por la Secretaría de Salud; no hay una división única por ley. La superficie es la continental, sin islas. "
            f"{' y '.join(CENTRO_COMPARTIDO)} son centros de varios municipios: se pone el nombre sin cifras, porque DataTur no las separa.",
            "inegi/superficie_*.json; carpeta referencia (documentos en Fuentes); sectur, 5_1.xlsx. Checks 'Geografía'.")


def _nota_geo_ent() -> tuple[str, str, str, str]:
    return ("Geografía", "La Ciudad de México dice 'No aplica' en Capital y sus 16 demarcaciones se cuentan como municipios.",
            "INEGI no le asigna capital. La superficie es la continental, sin islas. El número de municipios es el del catálogo vigente "
            "de INEGI y se actualiza solo.",
            "inegi/superficie_entidades.json; inegi/catalogo_municipios_*.json; Anuario 2023 de INEGI, cuadro 1.11. Checks 'Geografía'.")


def _nota_rezago_eic() -> tuple[str, str, str, str]:
    return ("Rezago Social y EIC 2025",
            "La pestaña trae estimaciones 2025 de INEGI. La población de la EIC no coincide con la de CONAPO y algunas celdas "
            "tienen relleno de color.",
            "Las dos fuentes salen de una muestra (6 de octubre a 14 de noviembre de 2025) y miden viviendas particulares "
            "habitadas. INEGI califica cada estimación por su coeficiente de variación: moderada de 15 a 30 %, baja desde 30 %. "
            "Los per cápita del libro siguen con CONAPO. Rezago Social 2025 es la primera edición de INEGI con la metodología "
            "del CONEVAL; su índice y su grado no se comparan con los de años anteriores. El grado de marginación es otra "
            "medida (CONAPO 2020).",
            "inegi/rs_2025.xlsx (cuadros 1 a 4); inegi/eic2025_*.xlsx (tabulados predefinidos).")


# =================================================================================================== Actualización
def _itaee_ultimo() -> str:
    d = load("itaee_ent.csv")
    if d is None:
        return "(sin descargar)"
    y, p = max((y, p) for y, p in zip(d.anio, d.periodo) if p.startswith("T"))
    return f"último trimestre publicado: {y} {p[1]}T"


def _hoja_actualizacion(wb):
    """Pestaña de control: ediciones vigentes de cada fuente y bitácora de revisiones. Texto, no datos de captura."""
    from datetime import datetime

    from . import ediciones
    from .actualizacion import BITACORA, _pibe_ultimo_anio
    from .common import rel, ultima_version

    ed = ediciones.cargar()
    ws = wb.create_sheet("Actualización")
    ws["A1"] = "Control de actualización"
    ws["A1"].font = Font(name=FONT, size=13, bold=True)
    ws["A2"] = (f"Libro armado el {datetime.now():%Y-%m-%d %H:%M}. Última revisión de novedades: "
                f"{ed.get('revisado', 'sin revisión automática todavía')}. Las versiones anteriores de cada crudo "
                "siguen en data/raw y en la pestaña Fuentes (columna 'vigente').")
    ws["A2"].font = NOTE
    r = 3
    r += 1

    def vig(nombre):
        p = ultima_version(nombre)
        return rel(p) if p else "(no descargado)"

    filas = [
        ("INEGI PIBE (tabulados)", f"último año publicado: {_pibe_ultimo_anio()}", vig("inegi/tabulados_PIBE.zip"),
         "URL fija; se compara SHA256 en cada revisión"),
        ("INEGI ITAEE (tabulados)", _itaee_ultimo(), vig("inegi/tabulados_ITAEE.zip"), "URL fija; se compara SHA256 en cada revisión"),
        ("SE IED, cifras actualizadas", f"{ed['ied_ac']['anio']} {ed['ied_ac']['trim']}T", ed["ied_ac"]["url"],
         "página de la SE; se toma el trimestre más reciente"),
        ("SE IED, cifras originales", f"{ed['ied_or']['anio']} {ed['ied_or']['trim']}T", ed["ied_or"]["url"], "contraste en Notas"),
        ("INEGI ENOE microdatos (informalidad)", f"último publicado: {ed['enoe']['anio']} {ed['enoe']['trim']}T", ed["enoe"]["url"],
         "se prueba el trimestre siguiente en cada revisión"),
        ("INEGI ILMM (1er trimestre)", ", ".join(sorted(ed["ilmm"])), "; ".join(u.rsplit("/", 1)[1] for u in ed["ilmm"].values()),
         "una edición por año"),
        ("IMSS puestos y salario (diciembre)", ", ".join(sorted(ed["imss"])) or "(sin descargar)",
         "imss/asg-AAAA-12-31.csv.gz (datos.imss.gob.mx)", "se busca el diciembre siguiente en cada revisión"),
        ("INEGI superficie", "continental, 2025", "inegi/superficie_*.json", "se vuelve a pedir solo si aparece un municipio nuevo"),
        ("Región, metrópoli, capital y frontera", "capturado una vez", "carpeta referencia; documentos en Fuentes",
         "no cambia solo; los municipios nuevos se marcan en rojo"),
        ("SECTUR DataTur, Compendio", str(ed["cetm"]["anio"]), ed["cetm"]["url"], "uno por año"),
        ("INEGI Pobreza multidimensional", str(ed["pm"]["anio"]), ed["pm"]["url"], "bienal"),
        ("INEGI ETEF exportaciones", "", vig("inegi/conjunto_de_datos_eef_csv.zip"), "URL fija; SHA256"),
        ("Banxico SIE e INEGI BISE", "", "APIs (archivos banxico/*.json e inegi/BISE_*.json)", "se vuelven a pedir en cada revisión"),
    ]
    for j, h in enumerate(["Fuente", "Edición vigente", "Archivo / URL", "Cómo se detectan novedades"], 1):
        c = ws.cell(r, j, h)
        c.font, c.fill = HFONT, HDR
    for f in filas:
        r += 1
        for j, v in enumerate(f, 1):
            c = ws.cell(r, j, v)
            c.font = Font(name=FONT, size=10, bold=(j == 1))
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = THIN
    r += 2
    ws.cell(r, 1, "Bitácora de revisiones (últimas 40 entradas)").font = Font(name=FONT, size=11, bold=True)
    r += 1
    for j, h in enumerate(["Fecha", "Tipo", "Fuente", "Detalle"], 1):
        c = ws.cell(r, j, h)
        c.font, c.fill = HFONT, HDR
    if BITACORA.exists():
        bit = pd.read_csv(BITACORA, dtype=str).fillna("")
        bit = bit[bit.tipo != "inicio"].tail(40).iloc[::-1]
        for x in bit.itertuples(index=False):
            r += 1
            for j, v in enumerate((x.fecha, x.tipo, x.fuente, x.detalle), 1):
                c = ws.cell(r, j, v)
                c.font = Font(name=FONT, size=9)
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCD", [30, 26, 70, 60]):
        ws.column_dimensions[col].width = w


# =================================================================================================== Notas
def _hoja_notas(wb, titulo: str, notas: list[tuple[str, str, str, str]], pos: int):
    """Pestaña de notas para el revisor: qué se ve, por qué y con qué evidencia. Texto, no datos de captura."""
    ws = wb.create_sheet("Notas", pos)
    ws["A1"] = titulo
    ws["A1"].font = Font(name=FONT, size=13, bold=True)
    ws["A2"] = ("Alertas que pueden parecer errores y no lo son. Las cifras de esta "
                "pestaña se calculan de los mismos insumos al armar el libro.")
    ws["A2"].font = NOTE
    for j, h in enumerate(["Tema", "Qué se ve", "Por qué", "Fuente / evidencia"], 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = HFONT, HDR
    for i, fila in enumerate(notas, 5):
        for j, v in enumerate(fila, 1):
            c = ws.cell(i, j, v)
            c.font = Font(name=FONT, size=10, bold=(j == 1))
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = THIN
    for col, w in zip("ABCD", [24, 60, 70, 55]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def _f(x, d=1):
    return f"{x:,.{d}f}"


def _cetm() -> str:
    from . import ediciones

    return "sectur/" + ediciones.cargar()["cetm"]["url"].rsplit("/", 1)[1]


def _nota_municipios(mun) -> tuple[str, str, str, str]:
    pob = load("pob_mun.csv")
    sin = mun[~mun.clave_geo.isin(load("marg_pobreza_mun.csv").clave_geo)]
    nuevos = ", ".join(f"{r.nombre_oficial} ({int(r.clave_geo):05d})" for r in sin.itertuples())
    sin_pob = ", ".join(r.nombre_oficial for r in mun[~mun.clave_geo.isin(pob.clave_geo)].itertuples())
    return ("Municipios incluidos",
            f"El libro trae los {len(mun):,} municipios y demarcaciones del catálogo de INEGI. La columna '{FITCH}' dice Sí en "
            f"{int(mun.calificado.sum())} (los de la base, que van primero) y No en los otros {int((~mun.calificado).sum()):,}. "
            "Algunos municipios no calificados tienen celdas vacías.",
            f"La Clave_GEO y el nombre salen del catálogo de INEGI; los calificados conservan el nombre de la base. {len(sin)} "
            f"municipios son de creación reciente y varias fuentes todavía no los publican por separado: {nuevos}. CONAPO "
            f"no trae población de {sin_pob or 'ninguno'}. En municipios con pocos establecimientos INEGI reserva el VACB, y "
            "entonces el PIBM queda vacío. Nada se estimó.",
            "inegi/catalogo_municipios_*.json (servicio web del Catálogo Único de Claves). Checks 'Claves' de la validación.")


def _nota_imss(mun) -> tuple[str, str, str, str]:
    d, ctl = load("imss_mun.csv"), load("imss_control.csv")
    if d is None or ctl is None:
        return ("Empleo y salario (IMSS)", "La pestaña está vacía: no se descargaron los archivos del IMSS.",
                "Vuelve a correr actualizar.py.", "")
    y = int(d.anio.max())
    c, cd = ctl[ctl.anio == y], ctl[(ctl.anio == y) & (ctl.cve_entidad == 9)].puestos.sum()
    return ("Empleo y salario (IMSS)",
            f"Puestos y salario al 31 de diciembre de cada año, de {int(d.anio.min())} a {y}. En diciembre de {y} hay "
            f"{int(c.puestos.sum()):,} puestos en el país con salario promedio de {_f(c.masa.sum() / c.con_salario.sum(), 2)} pesos "
            f"diarios. Las 16 demarcaciones de la Ciudad de México quedan vacías ({int(cd):,} puestos).",
            "Puestos = suma de 'ta'; salario = suma de 'masa_sal_ta' / suma de 'ta_sal' (salario base de cotización diario). El "
            "archivo no trae la alcaldía en la Ciudad de México. El IMSS usa claves propias de municipio, a veces varias por "
            "municipio, que se suman. Los municipios sin renglones en el archivo quedan vacíos, no en cero.",
            "imss/asg-AAAA-12-31.csv.gz (datos.imss.gob.mx); claves en imss/diccionario_de_datos_1.xlsx. Checks 'IMSS'.")


def notas_localai(mun) -> list[tuple[str, str, str, str]]:
    todos, mun = mun, mun[mun.calificado]         # las notas por municipio son de los calificados
    cal = set(mun.clave_geo)
    il = load("ilmm_mun.csv")
    il = il[il.clave_geo.isin(cal)].pivot(index="clave_geo", columns="anio")
    nom = mun.set_index("clave_geo").municipio.str.replace(r",? ?Municipio [dD]e", "", regex=True).str.strip()
    di = (il[("tasa_informalidad", 2025)] - il[("tasa_informalidad", 2024)]).dropna()
    big = di[di.abs() > 10].sort_values(key=abs, ascending=False)
    dd = (il[("tasa_desocupacion", 2025)] - il[("tasa_desocupacion", 2024)]).dropna()
    bigd = dd[dd.abs() > 3]
    li = "; ".join(f"{nom[c]} {_f(il[('tasa_informalidad', 2024)][c])} → {_f(il[('tasa_informalidad', 2025)][c])}"
                   for c in big.index)
    ld = "; ".join(f"{nom[c]} {_f(il[('tasa_desocupacion', 2024)][c])} → {_f(il[('tasa_desocupacion', 2025)][c])}"
                   for c in bigd.index)
    pob, pibe = load("pob_mun.csv").set_index(["clave_geo", "anio"]).poblacion, load("pibe_ent.csv")
    PN_ = pibe.set_index(["cve_ent", "anio"]).pibe_corrientes
    PR = pibe.set_index(["cve_ent", "anio"]).pibe_constantes_2018
    ce, cee = load("ce_mun.csv").set_index("clave_geo").vacb_2023, load("ce_ent.csv").set_index("cve_ent").vacb_2023
    pc = {y: pd.Series({c: ce[c] / cee[c // 1000] * PN_[(c // 1000, y)] * 1e6 / pob[(c, y)] for c in mun.clave_geo})
          for y in (2024, 2025)}
    top = pc[2025].sort_values(ascending=False).head(3)
    tops = "; ".join(f"{nom[c]} {_f(pc[2024][c], 0)} (2024) y {_f(pc[2025][c], 0)} (2025)" for c in top.index)
    tc = load("tipo_cambio.csv").set_index("anio").tipo_cambio
    g15 = {y: (PR[(15, y)] / PR[(15, y - 1)] - 1) * 100 for y in (2023, 2024)}
    cetm = _cetm()
    rm = load("remesas.csv")
    rm = rm[rm.nivel == "mun"].set_index(["clave", "anio"]).remesas_usd_mill
    varios = load("turismo.csv")
    varios = varios[(varios.nivel == "sin_asignar") & varios.nombre.isin(CENTROS_VARIOS) & varios.llegada_turistas.notna()]
    varios = ", ".join(sorted(varios.nombre.unique()))
    return [
        _nota_municipios(todos),
        _nota_imss(todos),
        _nota_geo_mun(todos),
        ("Desocupación e informalidad municipal (ILMM)",
         f"{len(big)} municipios calificados cambian más de 10 puntos de informalidad entre 2024 y 2025: {li}. "
         f"En desocupación, {len(bigd)} cambia más de 3 puntos: {ld}.",
         "El ILMM de INEGI es una estimación para áreas pequeñas: combina la ENOE con un modelo estadístico y en "
         "municipios chicos tiene márgenes de error amplios. Cada columna es la edición del 1er trimestre de su año "
         "(2024 y 2025), y cada edición se estima por separado. Los saltos vienen así en el archivo oficial y no son "
         "errores de captura. Para tendencias conviene usar la cifra estatal de la ENOE.",
         "conjunto_de_datos_ilmm_2024_1t y _2025_1t (data/raw/inegi); fila y columna de cada celda en lineage.csv. "
         "Las filas estatales del ILMM (mun = 0) son iguales a la TIL1 de la ENOE del mismo trimestre."),
        ("PIBM per cápita muy alto",
         f"Los más altos de 2025: {tops}. La mediana de los {len(mun)} calificados es {_f(pc[2025].median(), 0)} pesos.",
         "Es efecto del método (PIBM = %VACB × PIBE): el Censo Económico registra el valor agregado donde está el "
         "establecimiento que lo reporta, y los corporativos, las oficinas centrales y las plantas grandes concentran "
         "valor de operaciones que ocurren en otros municipios. Con poca población residente, el cociente se dispara. "
         "No es error de cálculo.",
         "Censos Económicos 2024 (VACB, columna A131A) y CONAPO; check 'Reproducción' de la validación."),
        ("Crecimiento real igual al del estado",
         f"Todos los municipios de un estado tienen el mismo crecimiento real y la misma TMAC. En el Edomex, 2023 = "
         f"{_f(g15[2023], 2)} y 2024 = {_f(g15[2024], 2)}.",
         "Por método, el %VACB del CE 2024 es fijo, así que el PIBM real se mueve igual que el PIBE de su estado. "
         "INEGI revisa el PIBE en cada publicación (el tabulado marca con R los años revisados y con P los preliminares).",
         "PIBE_2.xlsx (data/raw/inegi/tabulados_PIBE.zip)."),
        ("Tipo de cambio",
         f"2024 = {_f(tc[2024], 4)} y 2025 = {_f(tc[2025], 4)} (Banxico SF60653).",
         "Se usa SF60653 (FIX por fecha de liquidación, todos los días) y no SF43718 (FIX por fecha de "
         "determinación, días hábiles); los promedios difieren un poco. La serie elegida mueve el PIBM en dólares y Remesas/PIBM.",
         "banxico/SF60653_*.json; promedio simple de todos los días del año."),
        ("Remesas municipales",
         f"Cambian entre consultas; en esta, Acolman 2025 = {_f(rm[(15002, 2025)], 2)}. Bacalar y otros municipios de creación "
         "reciente quedan vacíos.",
         "Banxico revisa cada trimestre las remesas (las remesas directas se ajustan con la estadística final de INEGI). "
         "Esos municipios no tienen serie en el cuadro CE166 de Banxico; "
         "se dejan vacíos y no en cero.",
         "banxico/CE166_mun_*.json."),
        ("Turismo por municipio",
         "Corregidora y Apodaca quedan vacíos.",
         "Un centro turístico de DataTur se asigna solo al municipio donde está. Los municipios que no son centro "
         "quedan vacíos, no en cero. DataTur revisa el año anterior en cada compendio. Los centros que abarcan varios "
         f"municipios no se reparten y no aparecen: {varios}. Tampoco {', '.join(CENTROS_AMBIGUOS)}, porque el compendio no "
         "dice en qué estado está.",
         f"{cetm}, 5_1.xlsx."),
        _nota_rezago_eic(),
    ]


def _se(clave: str) -> str:
    """Archivo vigente de la SE ('ied_ac' actualizada, 'ied_or' original), como se cita en Fuentes."""
    from . import ediciones

    return "se/" + ediciones.cargar()[clave]["url"].rsplit("/", 1)[1]


def notas_regionai() -> list[tuple[str, str, str, str]]:
    rm = load("remesas.csv")
    rm = rm[rm.nivel == "ent"].set_index(["clave", "anio"]).remesas_usd_mill
    ied = load("ied_ent.csv").set_index(["cve_ent", "anio"]).ied_usd_mill
    io = load("ied_original_ent.csv").set_index(["cve_ent", "anio"]).ied_original_usd_mill
    pibe = load("pibe_ent.csv").set_index(["cve_ent", "anio"])
    PR = pibe.pibe_constantes_2018
    pe = load("pob_ent.csv").set_index(["cve_ent", "anio"]).poblacion
    tc = load("tipo_cambio.csv").set_index("anio").tipo_cambio
    g = {y: (PR[(0, y)] / PR[(0, y - 1)] - 1) * 100 for y in (2024, 2025)}
    return [
        ("Remesas: revisión de Banxico",
         f"Nacional 2024 = {_f(rm[(0, 2024)])} y 2025 = {_f(rm[(0, 2025)])} millones de dólares "
         f"({_f((rm[(0, 2025)] / rm[(0, 2024)] - 1) * 100)} %). Pueden no coincidir con las del comunicado de prensa de su año.",
         "Las remesas directas se publican primero como estimación preliminar y Banxico las revisa cada trimestre con la "
         "estadística final de INEGI. El libro usa la serie vigente del SIE (SE27803) al momento de la descarga. Quien cite "
         "la cifra de prensa verá la diferencia.",
         "banxico/SE27803_*.json. Σ 32 entidades = Nacional."),
        ("IED: cifras actualizadas vs originalmente publicadas",
         f"Nacional 2025 = {_f(ied[(0, 2025)])}; Edomex 2024 = {_f(ied[(15, 2024)])} y 2025 = {_f(ied[(15, 2025)])} "
         f"millones de dólares. Las cifras que anunció la SE al cierre de cada año son Nacional 2025 = {_f(io[(0, 2025)])}; "
         f"Edomex 2024 = {_f(io[(15, 2024)])} y 2025 = {_f(io[(15, 2025)])} "
         f"({(io[(15, 2025)] / io[(15, 2024)] - 1) * 100:+.1f} %).",
         "La SE publica dos series. En comunicados e informes usa las cifras 'originalmente publicadas' y calcula el "
         "crecimiento entre ellas. La serie 'actualizada' se revisa en cada edición conforme llegan notificaciones al "
         "RNIE. RegionAI usa la actualizada más reciente, que es la comparable entre años. Por eso el "
         "crecimiento del comunicado no se reproduce: con cifras actualizadas el Edomex crece "
         f"{_f((ied[(15, 2025)] / ied[(15, 2024)] - 1) * 100)} %.",
         f"{_se('ied_ac')} (actualizada) y {_se('ied_or')} (original), hoja 'EF por Tipo de Inversión', 4o trimestre "
         "acumulado."),
        _nota_geo_ent(),
        ("Población: CONAPO",
         f"Nacional 2024 = {_f(pe[(0, 2024)], 0)}; 2015 = "
         f"{_f(pe[(0, 2015)], 0)}.",
         "Se usan las proyecciones vigentes de CONAPO (2023), igual que en LocalAI. Mueven todos "
         "los valores per cápita.",
         "conapo/ConDem50a19_ProyPob20a70.zip (0_Pob_Mitad)."),
        ("Tipo de cambio",
         f"Serie Banxico SF60653: 2024 = {_f(tc[2024], 4)} y 2025 = {_f(tc[2025], 4)}.",
         "FIX por fecha de liquidación, promedio de todos los días del año. Mueve el PIBE en dólares y las razones Remesas/PIBE, Exportaciones/PIBE e IED/PIBE.",
         "banxico/SF60653_*.json."),
        ("PIBE: revisión de INEGI",
         f"Crecimiento real nacional 2024 = {_f(g[2024])} %; 2025 = {_f(g[2025])} %.",
         "INEGI revisa el año anterior en cada publicación del PIBE (el tabulado marca con R los años revisados y con P los "
         "preliminares).",
         "inegi/tabulados_PIBE.zip (PIBE_2.xlsx)."),
        ("ITAEE",
         f"Crecimiento trimestral de la actividad económica por entidad ({_itaee_ultimo()}).",
         "Es el indicador de corto plazo de INEGI: sale cada trimestre, antes que el PIBE. El crecimiento anual de los dos es parecido "
         "pero no idéntico, y difiere más en el año más reciente. Se usan las series originales, no las "
         "desestacionalizadas. El acumulado del año en curso compara los mismos trimestres del año anterior.",
         "inegi/tabulados_ITAEE.zip (serie detallada, total de la economía). Checks 'ITAEE' de la validación."),
        ("Desocupación e informalidad estatales",
         "Promedio anual de los trimestres de la ENOE. 2020 usa 3 trimestres.",
         "La ENOE no se levantó en el 2T de 2020 (pandemia). La desocupación es PD/PEA de BISE; la informalidad es la "
         "TIL1 calculada con los microdatos de cada trimestre, porque INEGI no ofrece descarga directa de la serie por "
         "entidad. Su 1er trimestre coincide con el ILMM estatal.",
         "inegi/BISE_*.json; inegi/*trim*_csv.zip (microdatos ENOE, tabla SDEMT); contrastes en la pestaña Validaciones."),
        ("Exportaciones y turismo",
         "Las cifras de 2024 son las revisadas.",
         "INEGI y DataTur revisan el año anterior en cada publicación. El Nacional de exportaciones es "
         "la suma de las 32 entidades porque la ETEF no publica un total.",
         f"inegi/conjunto_de_datos_eef_csv.zip; {_cetm()}."),
        _nota_rezago_eic(),
    ]



def _tabla_ied_original(B: "Libro", eIE: dict):
    """Tabla en Notas: IED original (captura) vs actualizada (fórmula a Económicas) para Nacional y Edomex."""
    io_ = load("ied_original_ent.csv")
    ws = B.wb["Notas"]
    r0 = ws.max_row + 3
    ws.cell(r0, 1, "IED: cifra originalmente publicada vs cifra actualizada (millones de USD)").font = Font(
        name=FONT, size=11, bold=True)
    ws.cell(r0 + 1, 1, "Original = la que anunció la SE al cierre de cada año (captura, texto azul). Actualizada = la "
                       "que usa la base (fórmula a la pestaña Económicas). Diferencia = actualizada / original − 1. "
                       "Crecimiento = variación anual dentro de cada serie.").font = NOTE
    hdr = ["Año", "Nacional original", "Nacional actualizada", "Diferencia", "Crec. original", "Crec. actualizada",
           "Edomex original", "Edomex actualizada", "Diferencia", "Crec. original", "Crec. actualizada"]
    h = r0 + 2
    for j, t in enumerate(hdr, 1):
        c = ws.cell(h, j, t)
        c.font, c.fill = HFONT, HDR
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    anios = sorted(io_.anio.unique())
    for i, y in enumerate(anios):
        r = h + 1 + i
        ws.cell(r, 1, int(y)).font = BLK
        for e, c0, fila_ec in ((0, 2, 2), (15, 7, 17)):
            B.cap(ws, r, c0, _get(io_, "ied_original_usd_mill", cve_ent=e, anio=y), "#,##0.0",
                  f"{ENTIDADES[e][0]} IED original {y}", ("ied_original_ent.csv", "ied_original_usd_mill"), e, int(y))
            Libro.f(ws, r, c0 + 1, f"='Económicas'!{L(eIE[int(y)])}{fila_ec}", "#,##0.0")
            Libro.f(ws, r, c0 + 2, f'=IFERROR({L(c0 + 1)}{r}/{L(c0)}{r}-1,"")', "0.0%")
            if i:
                Libro.f(ws, r, c0 + 3, f'=IFERROR({L(c0)}{r}/{L(c0)}{r - 1}-1,"")', "0.0%")
                Libro.f(ws, r, c0 + 4, f'=IFERROR({L(c0 + 1)}{r}/{L(c0 + 1)}{r - 1}-1,"")', "0.0%")
    rn = h + 2 + len(anios)
    io = io_.set_index(["cve_ent", "anio"]).ied_original_usd_mill
    ac = load("ied_ent.csv").set_index(["cve_ent", "anio"]).ied_usd_mill
    u = int(max(y for y in anios if (15, y) in ac.index))
    crec = [(s[(15, u)] / s[(15, u - 1)] - 1) * 100 for s in (io, ac)]
    dif = [(ac[(15, y)] / io[(15, y)] - 1) * 100 for y in (u - 1, u)]
    for k, tx in enumerate([
        f"Lectura: la SE comunica el crecimiento comparando cifras originales (Edomex {u}: {_f(io[(15, u)], 0)} vs "
        f"{_f(io[(15, u - 1)], 0)} = {crec[0]:+.1f} %). En la serie actualizada, la IED del Edomex cambió {dif[0]:+.1f} % en "
        f"{u - 1} y {dif[1]:+.1f} % en {u} respecto de lo anunciado, y el crecimiento {u} es {crec[1]:+.1f} %.",
        "Por qué cambia (SE, informes al Congreso, sección 'Actualizaciones'): las cifras son preliminares porque algunas "
        "empresas notifican al RNIE con rezago, y se actualizan en cada informe trimestral. La SE no publica el detalle por "
        "movimiento, así que la causa específica de una revisión no se puede verificar con datos públicos.",
        f"Ambas series son oficiales y se descargan de la misma página de la SE: {_se('ied_ac')} (cifras actualizadas, usado "
        f"en la base) y {_se('ied_or')} (cifras originalmente publicadas, solo contraste).",
    ]):
        c = ws.cell(rn + k, 1, tx)
        c.font = Font(name=FONT, size=10)
        ws.merge_cells(start_row=rn + k, start_column=1, end_row=rn + k, end_column=11)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[rn + k].height = 42


def _tabla_ied_componentes(B: "Libro"):
    """Desglose de la revisión de la IED del Edomex 2024 por tipo de inversión (original vs actualizada)."""
    d = load("ied_componentes.csv")
    ws = B.wb["Notas"]
    r0 = ws.max_row + 3
    ws.cell(r0, 1, "Edomex 2024: dónde está la revisión de la IED (millones de USD, acumulado del año)").font = Font(
        name=FONT, size=11, bold=True)
    ws.cell(r0 + 1, 1, "Ambas series de la SE, edición vigente (hoja 'EF por Tipo de Inversión'). Texto azul = "
                       "captura; el resto son fórmulas. Flujo del 4T = acumulado a diciembre − acumulado a "
                       "septiembre.").font = NOTE
    hdr = ["Componente", "Original ene-sep", "Original ene-dic", "Actualizada ene-sep", "Actualizada ene-dic",
           "Diferencia ene-sep", "Diferencia ene-dic", "Flujo 4T original", "Flujo 4T actualizada"]
    h = r0 + 2
    for j, t in enumerate(hdr, 1):
        c = ws.cell(h, j, t)
        c.font, c.fill = HFONT, HDR
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    comps = ["Total", "Nuevas inversiones", "Reinversión de utilidades", "Cuentas entre compañías"]
    for i, comp in enumerate(comps):
        r = h + 1 + i
        ws.cell(r, 1, "Total Edomex" if comp == "Total" else comp).font = Font(name=FONT, size=10, bold=(comp == "Total"))
        for col, serie, q in ((2, "original", 3), (3, "original", 4), (4, "actualizada", 3), (5, "actualizada", 4)):
            B.cap(ws, r, col, _get(d, "ied_usd_mill", serie=serie, componente=comp, trimestre=q), "#,##0.0",
                  f"Edomex IED 2024 {serie} {comp} T{q}", ("ied_componentes.csv", f"{serie}:{comp}:T{q}"), 15, 2024)
        Libro.f(ws, r, 6, f"=D{r}-B{r}", "#,##0.0")
        Libro.f(ws, r, 7, f"=E{r}-C{r}", "#,##0.0")
        Libro.f(ws, r, 8, f"=C{r}-B{r}", "#,##0.0")
        Libro.f(ws, r, 9, f"=E{r}-D{r}", "#,##0.0")
    rc = h + 1 + len(comps)
    ws.cell(rc, 1, "Comprobación: suma de componentes − total").font = NOTE
    for j in range(2, 10):
        Libro.f(ws, rc, j, f"=SUM({L(j)}{h + 2}:{L(j)}{h + 4})-{L(j)}{h + 1}", "#,##0.0")
    x = d.set_index(["serie", "componente", "trimestre"]).ied_usd_mill
    dc = {(c, q): x[("actualizada", c, q)] - x[("original", c, q)] for c in comps for q in (3, 4)}
    q4 = {s: x[(s, "Total", 4)] - x[(s, "Total", 3)] for s in ("original", "actualizada")}
    for k, tx in enumerate([
        f"Lectura: la serie actualizada difiere de la original en {dc[('Total', 3)]:+,.1f} a septiembre y en "
        f"{dc[('Total', 4)]:+,.1f} a diciembre. Por componente, a diciembre: "
        + "; ".join(f"{c} {dc[(c, 4)]:+,.1f}" for c in comps[1:])
        + f". Flujo del 4T: {q4['original']:+,.1f} con la original y {q4['actualizada']:+,.1f} con la actualizada.",
        "'Cuentas entre compañías' son préstamos y pagos entre la casa matriz extranjera y su filial en México; un flujo "
        "negativo es un pago o reembolso neto a la matriz. Según la SE, las empresas notifican al RNIE con rezago y cada "
        "informe puede revisar toda la serie. La SE no publica el detalle por "
        "empresa, así que la notificación específica que movió la cifra no se puede identificar.",
        f"Fuentes: {_se('ied_or')} (original) y {_se('ied_ac')} (actualizada), fila 'Estado de México' y sus tres sub-filas.",
    ]):
        r = rc + 2 + k
        c = ws.cell(r, 1, tx)
        c.font = Font(name=FONT, size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
        ws.row_dimensions[r].height = 44
