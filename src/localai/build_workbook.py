"""Arma el Excel final con el formato de LocalAI_DB. Insumos en celdas de captura, todo lo derivado con fórmulas."""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

from .common import MANIFEST, load_config, load_processed, municipios

FONT = "Arial"
HDR = PatternFill("solid", fgColor="1F5C7A")
BAND = (PatternFill("solid", fgColor="DDEBF7"), PatternFill("solid", fgColor="BDD7EE"))
YEL = PatternFill("solid", fgColor="FFF2CC")
BLUE = Font(name=FONT, size=10, color="0000FF")
BLK = Font(name=FONT, size=10)
GRN = Font(name=FONT, size=10, color="008000")
HFONT = Font(name=FONT, bold=True, color="FFFFFF", size=9)
MAXROW = 200  # rangos acotados para INDEX/MATCH

S_SD, S_EC, S_ES, S_IN = "Sociodemográficas", "Económicas", "Empleo Salario", "Insumos"


def _q(sheet: str) -> str:
    return f"'{sheet}'"


def _lookup(df: pd.DataFrame | None, clave: int, col: str, **filt):
    if df is None:
        return None
    m = df["clave_geo"] == clave if "clave_geo" in df.columns else pd.Series(True, index=df.index)
    for k, v in filt.items():
        m &= df[k] == v
    s = df.loc[m, col]
    if s.empty or pd.isna(s.iloc[0]):
        return None
    v = s.iloc[0]
    return v.item() if hasattr(v, "item") else v


def build(out_path: Path, demo: bool = False) -> dict:
    cfg = load_config()
    A = cfg["anios"]
    ult = A["ultimo"]
    pob_y, pib_y = A["poblacion"], A["pib"]
    t0, t1 = A["tmac_poblacion"]
    est = cfg["estado"]
    mun = municipios(cfg)
    n = len(mun)

    pob = load_processed("poblacion.csv")
    pibe = load_processed("pibe.csv")
    ce = load_processed("censo_economico.csv")
    ce_est = load_processed("censo_economico_estatal.csv")
    ilmm = load_processed("ilmm.csv")
    marg = load_processed("marginacion.csv")
    pobr = load_processed("pobreza.csv")
    rem = load_processed("remesas.csv")
    tc = load_processed("tipo_cambio.csv")
    tur = load_processed("turismo.csv")
    imss = load_processed("imss.csv")

    wb = Workbook()
    # ---------------- Insumos ----------------
    ins = wb.active
    ins.title = S_IN
    ins["A1"] = f"Insumos estatales ({est['nombre']})" + ("  —  DATOS SINTÉTICOS DE PRUEBA, NO OFICIALES" if demo else "")
    ins["A1"].font = Font(name=FONT, size=13, bold=True, color="C00000" if demo else "000000")
    ins["A2"] = "Texto azul sobre amarillo = dato capturado desde la fuente (ver pestaña Fuentes). El resto del libro son fórmulas."
    ins["A2"].font = Font(name=FONT, size=9, italic=True)
    missing, capturas = [], []
    scal = [
        ("VACB estatal 2023 (MXN millones)", _lookup(ce_est, 0, "vacb_2023"), "#,##0.00", "INEGI, Censos Económicos 2024",
         "censo_economico_estatal.csv", "vacb_2023", None),
        ("Unidades económicas estatales 2023", _lookup(ce_est, 0, "ue_2023"), "#,##0", "INEGI, Censos Económicos 2024",
         "censo_economico_estatal.csv", "ue_2023", None),
        (f"Tipo de cambio FIX promedio anual {ult} (MXN/USD)", _lookup(tc, 0, "fix_promedio", anio=ult), "0.0000",
         "Banxico SIE, SF43718, media de observaciones diarias", "tipo_cambio.csv", "fix_promedio", ult),
    ]
    for i, (lab, val, fmt, src, srcf, srcc, srcy) in enumerate(scal):
        r = 4 + i
        ins.cell(r, 1, lab).font = BLK
        c = ins.cell(r, 2, val)
        c.font, c.fill, c.number_format = BLUE, YEL, fmt
        if val is None:
            missing.append((S_IN, f"B{r}", lab))
        capturas.append({"pestaña": S_IN, "celda": f"B{r}", "etiqueta": lab, "valor": val, "archivo_procesado": srcf,
                         "columna": srcc, "clave_geo": None, "anio": srcy})
        ins.cell(r, 3, src).font = Font(name=FONT, size=9, italic=True)
    REF_VACB, REF_UE, REF_TC = f"{S_IN}!$B$4", f"{S_IN}!$B$5", f"{S_IN}!$B$6"

    ins["A9"] = f"PIB del {est['nombre']} (PIBE, INEGI, base 2018, MXN millones)"
    ins["A9"].font = Font(name=FONT, bold=True, size=11)
    for j, h in enumerate(["Año", "PIBE precios corrientes", "PIBE precios constantes 2018"], 1):
        c = ins.cell(10, j, h)
        c.font, c.fill = HFONT, HDR
    PIBN, PIBR = {}, {}
    for k, y in enumerate(pib_y):
        r = 11 + k
        ins.cell(r, 1, str(y)).font = BLK
        for col, field in ((2, "pibe_corrientes"), (3, "pibe_constantes_2018")):
            v = _lookup(pibe, 0, field, anio=y)
            c = ins.cell(r, col, v)
            c.font, c.fill, c.number_format = BLUE, YEL, "#,##0.00"
            if v is None:
                missing.append((S_IN, c.coordinate, f"PIBE {field} {y}"))
            capturas.append({"pestaña": S_IN, "celda": c.coordinate, "etiqueta": f"PIBE {field} {y}", "valor": v,
                             "archivo_procesado": "pibe.csv", "columna": field, "clave_geo": None, "anio": y})
        PIBN[y], PIBR[y] = f"{S_IN}!$B${r}", f"{S_IN}!$C${r}"
    r = 12 + len(pib_y)
    notas = [
        "Metodología PIB municipal:",
        "1. Proxy obtenido del % del VACB del municipio respecto al Estado.",
        "2. PIBMun = %VACB × PIBE. Nominal con PIBE a precios corrientes; crecimiento real con PIBE a precios constantes 2018.",
        "Nota: con %VACB fijo (un solo censo), el crecimiento real de cada municipio coincide con el del estado.",
    ]
    for i, t in enumerate(notas):
        ins.cell(r + i, 1, t).font = Font(name=FONT, size=10, bold=(i == 0))
    for col, w in zip("ABC", [46, 24, 50]):
        ins.column_dimensions[col].width = w

    # ---------------- Económicas ----------------
    ec = wb.create_sheet(S_EC, 0)
    H = ["Clave_GEO", "Municipio", "Estado", f"VACB {A['censo_economico']} (MXN millones)", "VACB Municipal/VACB Estatal",
         "Unidades Económicas como Porcentaje del Estado (%)", f"Porcentaje de Ocupación Hotelera {ult}",
         f"Llegada de Turistas {ult}", f"Tipo de Cambio Promedio Anual {ult} (MXN/USD)", f"PIBM {ult} (USD millones)",
         f"Remesas {ult} (USD millones)", "Remesas a PIBM (%)", f"Unidades Económicas {A['censo_economico']}"]
    for j, h in enumerate(H, 1):
        c = ec.cell(1, j, h)
        c.font = Font(name=FONT, bold=True, size=10)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = Border(bottom=Side(style="medium"))
    ec.row_dimensions[1].height = 62

    # ---------------- Sociodemográficas ----------------
    sd = wb.create_sheet(S_SD, 0)
    HS = (["Clave_GEO", "Municipio", "Estado"] + [f"Población {y}" for y in pob_y]
          + [f"Población TMAC ({str(t0)[2:]}-{str(t1)[2:]})"]
          + [f"Producto Interno Bruto Municipal (PIBM) {pib_y[0]} (MXN Millones)"]
          + [f"Producto Interno Bruto Municipal (PIBM) {y}" for y in pib_y[1:]]
          + [f"Crecimiento Real del PIBM {y}" for y in pib_y[1:]]
          + [f"TMAC ({str(pib_y[0])[2:]}-{str(pib_y[-1])[2:]})", f"PIBM Nominal Per Capita {ult} (MXN)",
             f"Tasa de Desocupación {ult} (%)", f"Tasa de Informalidad {ult} (%)", "Grado Marginación",
             "Población en Situación de Pobreza"])
    for j, h in enumerate(HS, 1):
        c = sd.cell(1, j, h)
        c.font, c.fill = HFONT, HDR
        c.alignment = Alignment(wrap_text=True, vertical="bottom", horizontal="center")
    sd.row_dimensions[1].height = 48
    cP = {y: 4 + i for i, y in enumerate(pob_y)}                  # columnas de población
    cTMACp = 4 + len(pob_y)
    cPIB = {y: cTMACp + 1 + i for i, y in enumerate(pib_y)}       # PIBM nominal
    cCR = {y: cPIB[pib_y[-1]] + i for i, y in enumerate(pib_y[1:], 1)}  # crecimiento real
    cTMAC = cCR[pib_y[-1]] + 1
    cPC, cDES, cINF, cMAR, cPOB = cTMAC + 1, cTMAC + 2, cTMAC + 3, cTMAC + 4, cTMAC + 5
    last_col = cPOB

    ecA = f"{_q(S_EC)}!$A$2:$A${MAXROW}"
    ecE = f"{_q(S_EC)}!$E$2:$E${MAXROW}"
    sdA = f"{_q(S_SD)}!$A$2:$A${MAXROW}"
    sdPIB = f"{_q(S_SD)}!${L(cPIB[ult])}$2:${L(cPIB[ult])}${MAXROW}"

    def cap(ws, r, c, val, fmt, label, src=("", "", None), clave=None, obligatorio=True):
        cell = ws.cell(r, c, val)
        cell.font, cell.number_format = BLUE, fmt
        if val is None and obligatorio:
            missing.append((ws.title, f"{L(c)}{r}", label))
        capturas.append({"pestaña": ws.title, "celda": f"{L(c)}{r}", "etiqueta": label, "valor": val,
                         "archivo_procesado": src[0], "columna": src[1], "clave_geo": clave, "anio": src[2]})
        return cell

    for i, (clave, nombre) in enumerate(mun.itertuples(index=False)):
        r = 2 + i
        # --- Sociodemográficas
        for j, v in enumerate([clave, nombre + est["sufijo_nombre"], est["nombre"]], 1):
            sd.cell(r, j, v).font = BLK
        for y in pob_y:
            cap(sd, r, cP[y], _lookup(pob, clave, "poblacion", anio=y), "#,##0.00", f"{nombre} población {y}", ("poblacion.csv", "poblacion", y), clave)
        a, b = L(cP[t0]), L(cP[t1])
        sd.cell(r, cTMACp, f'=IFERROR((({b}{r}/{a}{r})^(1/{t1 - t0})-1)*100,"")').number_format = "0.00"
        share = f"INDEX({ecE},MATCH($A{r},{ecA},0))"
        for y in pib_y:
            c = sd.cell(r, cPIB[y], f'=IFERROR({share}*{PIBN[y]},"")')
            c.font, c.number_format = GRN, "#,##0.00"
        for y in pib_y[1:]:
            c = sd.cell(r, cCR[y], f'=IFERROR((({share}*{PIBR[y]})/({share}*{PIBR[y - 1]})-1)*100,"")')
            c.font, c.number_format = GRN, "0.00"
        nper = pib_y[-1] - pib_y[0]
        c = sd.cell(r, cTMAC, f'=IFERROR(((({share}*{PIBR[pib_y[-1]]})/({share}*{PIBR[pib_y[0]]}))^(1/{nper})-1)*100,"")')
        c.font, c.number_format = GRN, "0.00"
        sd.cell(r, cPC, f'=IFERROR({L(cPIB[ult])}{r}*1000000/{L(cP[ult])}{r},"")').number_format = "#,##0.00"
        cap(sd, r, cDES, _lookup(ilmm, clave, "tasa_desocupacion"), "0.00", f"{nombre} desocupación", ("ilmm.csv", "tasa_desocupacion", None), clave)
        cap(sd, r, cINF, _lookup(ilmm, clave, "tasa_informalidad"), "0.00", f"{nombre} informalidad", ("ilmm.csv", "tasa_informalidad", None), clave)
        cap(sd, r, cMAR, _lookup(marg, clave, "grado_marginacion"), "@", f"{nombre} marginación", ("marginacion.csv", "grado_marginacion", None), clave)
        cap(sd, r, cPOB, _lookup(pobr, clave, "pobreza_pct"), "0.00", f"{nombre} pobreza", ("pobreza.csv", "pobreza_pct", None), clave)
        for j in range(1, last_col + 1):
            sd.cell(r, j).fill = BAND[i % 2]
            sd.cell(r, j).border = Border(bottom=Side(style="thin", color="9BB7CF"))
            if sd.cell(r, j).font.name != FONT:
                sd.cell(r, j).font = BLK

        # --- Económicas
        for j, v in enumerate([clave, nombre + est["sufijo_nombre"], est["nombre"]], 1):
            ec.cell(r, j, v).font = BLK
        cap(ec, r, 4, _lookup(ce, clave, "vacb_2023"), "#,##0.00", f"{nombre} VACB", ("censo_economico.csv", "vacb_2023", None), clave)
        ec.cell(r, 5, f'=IFERROR(D{r}/{REF_VACB},"")').number_format = "0.00%"
        ec.cell(r, 6, f'=IFERROR(M{r}/{REF_UE},"")').number_format = "0.00%"
        # Turismo: solo centros turísticos; vacío no es faltante.
        cap(ec, r, 7, _lookup(tur, clave, "ocupacion_hotelera"), "0%", f"{nombre} ocupación hotelera",
            ("turismo.csv", "ocupacion_hotelera", None), clave, obligatorio=False)
        cap(ec, r, 8, _lookup(tur, clave, "llegada_turistas"), "#,##0", f"{nombre} turistas",
            ("turismo.csv", "llegada_turistas", None), clave, obligatorio=False)
        c = ec.cell(r, 9, f"={REF_TC}")
        c.font, c.number_format = GRN, "0.0000"
        c = ec.cell(r, 10, f'=IFERROR(INDEX({sdPIB},MATCH($A{r},{sdA},0))/I{r},"")')
        c.font, c.number_format = GRN, "#,##0.00"
        cap(ec, r, 11, _lookup(rem, clave, "remesas_usd_mill"), "#,##0.00", f"{nombre} remesas", ("remesas.csv", "remesas_usd_mill", None), clave)
        ec.cell(r, 12, f'=IFERROR(K{r}/J{r},"")').number_format = "0%"
        cap(ec, r, 13, _lookup(ce, clave, "ue_2023"), "#,##0", f"{nombre} UE", ("censo_economico.csv", "ue_2023", None), clave)
        for j in range(1, 14):
            ec.cell(r, j).border = Border(bottom=Side(style="thin", color="D9D9D9"))
            if ec.cell(r, j).font.name != FONT:
                ec.cell(r, j).font = BLK

    sd.auto_filter.ref = f"A1:{L(last_col)}{n + 1}"
    sd.freeze_panes = "D2"
    widths = [10, 38, 17] + [13] * len(pob_y) + [10] + [13] * len(pib_y) + [11] * (len(pib_y) - 1) + [10, 13, 12, 12, 11, 12]
    for j, w in enumerate(widths, 1):
        sd.column_dimensions[L(j)].width = w
    ec.auto_filter.ref = f"A1:M{n + 1}"
    ec.freeze_panes = "D2"
    for j, w in enumerate([11, 40, 18, 14, 13, 16, 13, 12, 16, 13, 13, 11, 13], 1):
        ec.column_dimensions[L(j)].width = w

    # ---------------- Empleo Salario ----------------
    es = wb.create_sheet(S_ES, 2)
    TNR = "Times New Roman"
    for j, h in enumerate(["Clave_GEO", "Municipio", "Año", "Puestos de Trabajo", "Salario Promedio"], 1):
        es.cell(1, j, h).font = Font(name=TNR, size=11)
    r = 2
    for clave, nombre in mun.itertuples(index=False):
        for y in A["imss"]:
            es.cell(r, 1, clave).font = Font(name=TNR, size=11)
            es.cell(r, 2, nombre + est["sufijo_empleo"]).font = Font(name=TNR, size=11)
            es.cell(r, 3, y).font = Font(name=TNR, size=11)
            for col, field, fmt in ((4, "puestos", "0"), (5, "salario_promedio", "0.00")):
                c = cap(es, r, col, _lookup(imss, clave, field, anio=y), fmt, f"{nombre} {field} {y}", ("imss.csv", field, y), clave)
                c.font = Font(name=TNR, size=11, color="0000FF")
            r += 1
    for col, w in zip("ABCDE", [11, 30, 8, 18, 16]):
        es.column_dimensions[col].width = w
    es.freeze_panes = "A2"

    # ---------------- Fuentes ----------------
    fu = wb.create_sheet("Fuentes")
    if MANIFEST.exists():
        man = pd.read_csv(MANIFEST)
        for j, h in enumerate(man.columns, 1):
            c = fu.cell(1, j, h)
            c.font, c.fill = HFONT, HDR
        for i, row in enumerate(man.itertuples(index=False), 2):
            for j, v in enumerate(row, 1):
                fu.cell(i, j, None if pd.isna(v) else v).font = Font(name=FONT, size=9)
    else:
        fu["A1"] = "Sin manifiesto de descargas" + (" (modo demo: datos sintéticos)" if demo else "")
    for col, w in zip("ABCDEFG", [40, 24, 70, 22, 66, 10, 40]):
        fu.column_dimensions[col].width = w

    wb.create_sheet("Validaciones")["A1"] = "Se llena al correr validate.py"
    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)  # Excel recalcula al abrir
    wb.save(out_path)
    pd.DataFrame(capturas).to_csv(out_path.parent / "capturas.csv", index=False)
    return {"faltantes": missing, "cols": {"pob": cP, "pib": cPIB, "cr": cCR, "tmac": cTMAC, "pc": cPC,
                                          "tmac_pob": cTMACp, "des": cDES, "inf": cINF, "mar": cMAR, "pobr": cPOB}}
