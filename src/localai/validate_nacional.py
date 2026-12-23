"""Validación de LocalAI nacional (89 municipios) y RegionAI (33 filas). Mismo criterio que validate.py:
recalcula cada libro con la librería `formulas` (motor independiente de Excel y de openpyxl), lo compara con un
cálculo propio en pandas, revisa completitud, rangos, sumas (estados vs nacional, municipios vs estado), back-test
opcional contra los valores de la base previa (input/valores_base.json, privado, no se versiona) y arma la muestra de auditoría (semilla fija).

Niveles: OK, ALERTA (requiere explicación escrita), FALLA (bloquea la entrega).
"""
from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter as L

from .common import INPUT, MANIFEST, ROOT, load_config
from .nacional import ENTIDADES, PN, RS_ENT_EXCLUIDOS, RS_NA, load, municipios, validar_claves
from .validate import COLOR, Reporte, _close, _recalc

# Faltantes que la fuente oficial no publica (se reportan como ALERTA); el resto de vacíos son FALLA.
NO_PUBLICADO = ("sin serie en Banxico CE166", RS_NA)


def _v(R: dict, hoja: str, celda: str):
    x = R.get((hoja.upper(), celda))
    return None if x is None or x == "" or (isinstance(x, float) and np.isnan(x)) else x


def _cmp(R, R_: Reporte, grupo: str, esperado: dict[tuple[str, str], float | None], tol=1e-9):
    malos = []
    for (h, c), e in esperado.items():
        got = _v(R, h, c)
        if e is None or (isinstance(e, float) and np.isnan(e)):
            if got is not None:
                malos.append(f"{h}!{c}: esperado vacío, fórmula da {got}")
        elif not _close(got, e, tol):
            malos.append(f"{h}!{c}: fórmula {got} vs pandas {e}")
    R_.ok(not malos, grupo, f"Reproducción: {len(esperado)} fórmulas = recálculo independiente en pandas",
          "; ".join(malos[:8]) + (f" … y {len(malos) - 8} más" if len(malos) > 8 else ""))


def _completitud(R_: Reporte, faltantes: list):
    df = pd.DataFrame(faltantes, columns=["pestaña", "celda", "etiqueta", "motivo"])
    if df.empty:
        R_.add("OK", "Completitud", "Todas las celdas de captura obligatorias tienen dato")
        return
    for (hoja, motivo), g in df.groupby(["pestaña", "motivo"], dropna=False):
        nivel = "ALERTA" if motivo in NO_PUBLICADO else "FALLA"
        R_.add(nivel, "Completitud", f"{len(g)} celdas de captura sin dato en '{hoja}' ({motivo or 'sin motivo'})",
               ", ".join(g.etiqueta.head(4)) + (" …" if len(g) > 4 else ""))


def _fuentes(R_: Reporte, nombres: list[str]):
    man = pd.read_csv(MANIFEST)
    lin = pd.read_csv(PN / "lineage.csv")
    lin = lin[lin.archivo_procesado.isin(nombres)]
    crudos = set(lin.archivo_crudo.dropna())
    reg = set(man.archivo.astype(str)) if "archivo" in man.columns else set(man.iloc[:, 0].astype(str))
    falta = sorted(c for c in crudos if not any(r.endswith(c) or c.endswith(r) for r in reg))
    R_.ok(not falta, "Fuentes", f"Los {len(crudos)} archivos crudos citados en lineage están en MANIFEST", ", ".join(falta))
    sin_lin = sorted(set(nombres) - set(lin.archivo_procesado))
    R_.ok(not sin_lin, "Fuentes", "Cada procesado usado tiene lineage", ", ".join(sin_lin))


def _tokens(R_: Reporte, paths: list[Path]):
    env = ROOT / ".env"
    toks = []
    if env.exists():
        for ln in env.read_text(encoding="utf-8").splitlines():
            if "=" in ln and "TOKEN" in ln.split("=")[0]:
                t = ln.split("=", 1)[1].strip().strip('"').strip("'")
                if len(t) > 8:
                    toks.append(t)
    import zipfile
    hall = []
    for p in paths + [MANIFEST, PN / "lineage.csv"]:
        if p.suffix == ".xlsx":
            with zipfile.ZipFile(p) as z:
                txt = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        else:
            txt = p.read_text(encoding="utf-8", errors="ignore")
        if any(t in txt for t in toks):
            hall.append(p.name)
    R_.ok(not hall, "Seguridad", f"Ningún token aparece en {len(paths) + 2} archivos de salida", ", ".join(hall))


def _sumas(R_: Reporte):
    pe = load("pob_ent.csv")
    for nombre, df, col, key, tol in [("Población CONAPO", pe, "poblacion", "cve_ent", 0),
                                      ("PIBE corrientes", load("pibe_ent.csv"), "pibe_corrientes", "cve_ent", 1e-6),
                                      ("PIBE constantes 2018", load("pibe_ent.csv"), "pibe_constantes_2018", "cve_ent", 1e-6),
                                      ("Exportaciones ETEF", load("exportaciones_ent.csv"), "exportaciones_usd_miles", "cve_ent", 1e-9)]:
        malos = []
        for y, g in df.groupby("anio"):
            if 0 in set(g[key]):
                nac, s = g.loc[g[key] == 0, col].iloc[0], g.loc[g[key] != 0, col].sum()
                if abs(s - nac) > tol * abs(nac) + 0.5:
                    malos.append(f"{y}: Σ32={s:,.1f} vs nacional={nac:,.1f}")
        if nombre == "Exportaciones ETEF":
            R_.add("OK", "Sumas", "Exportaciones: Nacional se construye como Σ de las 32 entidades (ETEF no publica total)")
            continue
        R_.ok(not malos, "Sumas", f"{nombre}: Σ 32 entidades = Nacional en cada año", "; ".join(malos), "ALERTA")
    re_ = load("remesas.csv")
    re_ = re_[re_.nivel == "ent"]
    malos = []
    for y, g in re_.groupby("anio"):
        nac, s = g.loc[g.clave == 0, "remesas_usd_mill"].iloc[0], g.loc[g.clave != 0, "remesas_usd_mill"].sum()
        if abs(s - nac) > 0.05:
            malos.append(f"{y}: Σ32={s:,.2f} vs SE27803={nac:,.2f}")
    R_.ok(not malos, "Sumas", "Remesas: Σ 32 entidades (CE166) = Nacional (SE27803) en cada año", "; ".join(malos), "ALERTA")
    tu = load("turismo.csv")
    te = tu[tu.nivel == "ent"]
    malos = []
    for y, g in te.groupby("anio"):
        nac = g.loc[g.nombre == "Total general", "llegada_turistas"].sum()
        s = g.loc[g.nombre != "Total general", "llegada_turistas"].sum()
        if abs(s - nac) > 1:
            malos.append(f"{y}: Σ={s:,.0f} vs Total general={nac:,.0f}")
    R_.ok(not malos, "Sumas", "Turismo: Σ entidades = 'Total general' de DataTur en cada año", "; ".join(malos), "ALERTA")
    ce = load("ce_ent.csv")
    malos = [f"{int(r.cve_ent)}: Σmun={r.vacb_suma_mun:,.2f} vs estatal={r.vacb_2023:,.2f}" for r in ce.itertuples()
             if r.mun_confidenciales == 0 and abs(r.vacb_suma_mun - r.vacb_2023) > 0.01]
    malos += [f"{int(r.cve_ent)}: UE Σmun={r.ue_suma_mun:,.0f} vs {r.ue_2023:,.0f}" for r in ce.itertuples()
              if r.mun_confidenciales == 0 and abs(r.ue_suma_mun - r.ue_2023) > 0.5]
    conf = ce[ce.mun_confidenciales > 0]
    R_.ok(not malos, "Sumas", f"Censos Económicos: Σ municipios = total estatal publicado en {len(ce) - len(conf)} de "
          f"{len(ce)} estados (VACB y UE)", "; ".join(malos))
    if len(conf):
        R_.add("ALERTA", "Sumas", f"{len(conf)} estados con municipios confidenciales en el censo", conf.cve_ent.tolist())


def _rango(R_: Reporte, R, hoja, celdas: list[str], lo, hi, nombre):
    vals = [(c, _v(R, hoja, c)) for c in celdas]
    malos = [f"{c}={v}" for c, v in vals if v is not None and not (lo <= float(v) <= hi)]
    R_.ok(not malos, "Rangos", f"{nombre} entre {lo} y {hi} ({sum(v is not None for _, v in vals)} celdas)",
          ", ".join(malos[:10]), "ALERTA")


def _base_previa(R_: Reporte, libro: str) -> dict:
    """Valores de la base previa para el back-test. Son privados: viven en input/valores_base.json, fuera de git.
    Sin ese archivo el back-test se omite y se avisa; los libros se arman igual."""
    p = INPUT / "valores_base.json"
    if not p.exists():
        R_.add("ALERTA", "Back-test", f"{libro}: se omitió la comparación contra la base previa",
               "No existe input/valores_base.json (archivo privado y opcional). No afecta los datos del libro.")
        return {}
    return json.loads(p.read_text(encoding="utf-8")).get(libro, {})


def _bt(R_: Reporte, libro: str, etiqueta: str, nuevo, ref, tol: float, porque: str):
    if nuevo is None:
        R_.add("ALERTA", "Back-test", f"{libro} · {etiqueta}: referencia {ref:,} vs nuevo vacío", porque)
    elif abs(float(nuevo) - ref) <= tol:
        R_.add("OK", "Back-test", f"{libro} · {etiqueta}: referencia {ref:,} = nuevo {float(nuevo):,.4f}")
    else:
        d = (float(nuevo) / ref - 1) * 100 if ref else float("nan")
        R_.add("ALERTA", "Back-test", f"{libro} · {etiqueta}: referencia {ref:,} vs nuevo {float(nuevo):,.4f} ({d:+.2f} %)",
               porque)


def _rezago_eic(R_: Reporte, R, cols: dict, claves: list[int], nivel: str):
    """Reproducción, rangos, contraste entre las dos fuentes y precisión de la pestaña de Rezago Social y EIC 2025."""
    from .build_nacional import COLS_EIC, COLS_RS, HOJA_RE

    rs, eic = load("rezago_social.csv"), load("eic2025.csv")
    if rs is None or eic is None:
        R_.add("FALLA", "Rezago y EIC", "Faltan los procesados de Rezago Social o de la EIC 2025", "Ver los errores de descarga.")
        return
    rs = rs[rs.nivel == nivel].set_index("clave")
    eic = eic[eic.nivel == nivel]
    v = eic.pivot(index="clave", columns="indicador", values="valor")
    _cmp(R, R_, "Reproducción", {(HOJA_RE, f"{L(cols['superior'])}{2 + i}"): v.licenciatura[c] + v.maestria[c] + v.doctorado[c]
                                 for i, c in enumerate(claves)})
    fuera = ("indice_rs", "grado_rs", "lugar_rs", "poblacion_eic", "edad_mediana", "razon_dependencia", "escolaridad")
    pct = [k for k, *_ in COLS_RS + COLS_EIC if k not in fuera]
    filas = range(2, len(claves) + 2)
    _rango(R_, R, HOJA_RE, [f"{L(cols[k])}{r}" for k in pct for r in filas], 0, 100, "Rezago Social y EIC: porcentajes")
    for k, lo, hi, t in (("edad_mediana", 15, 55, "Edad mediana (años)"), ("escolaridad", 3, 16, "Grado promedio de escolaridad"),
                         ("razon_dependencia", 25, 110, "Razón de dependencia")):
        _rango(R_, R, HOJA_RE, [f"{L(cols[k])}{r}" for r in filas], lo, hi, t)
    d = (rs.piso_tierra - v.piso_tierra_eic).abs()
    dif = d[d > 0.001]
    txt = "; ".join(f"{c}: RS {rs.piso_tierra[c]:.3f} vs EIC {v.piso_tierra_eic[c]:.3f}" for c in dif.index[:8])
    otros = [c for c in dif.index if nivel == "mun" or c not in RS_ENT_EXCLUIDOS or d[c] > 0.05]
    R_.ok(not otros, "Contraste", f"Piso de tierra: Rezago Social = EIC en {len(d) - len(dif)} de {len(d)} casos",
          (txt + ". Son entidades donde INEGI excluyó de RS municipios con muestra insuficiente.") if txt and not otros else txt,
          "ALERTA")
    en_libro = eic[eic.indicador.isin([k for k, *_ in COLS_EIC])]
    mod, baja = en_libro[(en_libro.cv >= 15) & (en_libro.cv < 30)], en_libro[en_libro.cv >= 30]
    R_.ok(mod.empty and baja.empty, "Precisión",
          f"EIC 2025: {len(mod)} estimaciones con precisión moderada y {len(baja)} con precisión baja, de {len(en_libro)}",
          "Baja (CV de 30 % o más): " + (", ".join(f"{r.clave} {r.indicador}" for r in baja.itertuples()) or "ninguna")
          + ". Van marcadas con color en la pestaña.", "ALERTA")


# =================================================================================================== LocalAI
def validar_localai(xlsx: Path, info: dict) -> Reporte:
    cfg = load_config()
    A = cfg["anios"]
    pob_y, pib_y, (t0, t1) = A["poblacion"], A["pib"], A["tmac_poblacion"]
    YL = cfg["nacional"]["anios_local"]
    C = info["cols"]
    R_ = Reporte()
    notas = validar_claves()
    R_.add("OK", "Claves", "Las 89 claves INEGI existen en el catálogo CONAPO IMM 2020 y su estado coincide",
           " | ".join(notas))
    R = _recalc(xlsx)
    R_.add("OK", "Recálculo", f"Libro recalculado con `formulas`: {len(R):,} celdas evaluadas")
    errs = [f"{h}!{c}={v}" for (h, c), v in R.items() if isinstance(v, str) and v.startswith("#")]
    R_.ok(not errs, "Recálculo", "Ninguna fórmula da error (#N/A, #DIV/0!, #REF!, #VALUE!)", ", ".join(errs[:10]))

    mun = municipios()
    pob, pibe, ce, cee = load("pob_mun.csv"), load("pibe_ent.csv"), load("ce_mun.csv"), load("ce_ent.csv")
    rem, tc, tur = load("remesas.csv"), load("tipo_cambio.csv"), load("turismo.csv")
    P = pob.set_index(["clave_geo", "anio"]).poblacion
    PN_ = pibe.set_index(["cve_ent", "anio"]).pibe_corrientes
    PR = pibe.set_index(["cve_ent", "anio"]).pibe_constantes_2018
    V = ce.set_index("clave_geo").vacb_2023
    VE = cee.set_index("cve_ent").vacb_2023
    UE, UEE = ce.set_index("clave_geo").ue_2023, cee.set_index("cve_ent").ue_2023
    RM = rem[rem.nivel == "mun"].set_index(["clave", "anio"]).remesas_usd_mill
    TC = tc.set_index("anio").tipo_cambio
    tc_ = tur[(tur.nivel == "centro") & tur.llegada_turistas.notna()]
    S, E = "Sociodemográficas", "Económicas"
    exp: dict = {}
    for i, m in enumerate(mun.itertuples()):
        r, c, e = 2 + i, int(m.clave_geo), int(m.cve_ent)
        sh = V.get(c, np.nan) / VE[e]
        exp[(S, f"{L(C['tmac_pob'])}{r}")] = ((P[(c, t1)] / P[(c, t0)]) ** (1 / (t1 - t0)) - 1) * 100
        for y in pib_y:
            exp[(S, f"{L(C['pib'][y])}{r}")] = sh * PN_[(e, y)]
        for y in pib_y[1:]:
            exp[(S, f"{L(C['cr'][y])}{r}")] = (PR[(e, y)] / PR[(e, y - 1)] - 1) * 100
        exp[(S, f"{L(C['tmac'])}{r}")] = ((PR[(e, pib_y[-1])] / PR[(e, pib_y[0])]) ** (1 / (pib_y[-1] - pib_y[0])) - 1) * 100
        exp[(E, f"E{r}")] = sh
        exp[(E, f"F{r}")] = UE.get(c, np.nan) / UEE[e]
        for y in YL:
            exp[(S, f"{L(C['pc'][y])}{r}")] = sh * PN_[(e, y)] * 1e6 / P[(c, y)]
            g = tc_[(tc_.clave == c) & (tc_.anio == y)]
            exp[(E, f"{L(C['eL'][y])}{r}")] = g.llegada_turistas.sum() if len(g) else None
            exp[(E, f"{L(C['eO'][y])}{r}")] = g.cuartos_ocupados.sum() / g.cuartos_disponibles.sum() if len(g) else None
            exp[(E, f"{L(C['eT'][y])}{r}")] = TC[y]
            usd = sh * PN_[(e, y)] / TC[y]
            exp[(E, f"{L(C['eP'][y])}{r}")] = usd
            rr = RM.get((c, y))
            exp[(E, f"{L(C['eRP'][y])}{r}")] = None if rr is None or pd.isna(rr) else rr / usd
    _cmp(R, R_, "Reproducción", exp)

    n = len(mun)
    rows = range(2, n + 2)
    for y in YL:
        _rango(R_, R, S, [f"{L(C['des'][y])}{r}" for r in rows], 0, 20, f"Desocupación {y} (pp)")
        _rango(R_, R, S, [f"{L(C['inf'][y])}{r}" for r in rows], 10, 95, f"Informalidad {y} (pp)")
        _rango(R_, R, E, [f"{L(C['eO'][y])}{r}" for r in rows], 0, 1, f"Ocupación hotelera {y} (fracción)")
        _rango(R_, R, E, [f"{L(C['eRP'][y])}{r}" for r in rows], 0, 0.5, f"Remesas/PIBM {y} (fracción)")
        _rango(R_, R, S, [f"{L(C['pc'][y])}{r}" for r in rows], 10_000, 5_000_000, f"PIBM per cápita {y} (MXN)")
    _rango(R_, R, S, [f"{L(C['tmac_pob'])}{r}" for r in rows], -5, 10, "TMAC población (pp)")
    _rango(R_, R, E, [f"E{r}" for r in rows], 0, 1, "VACB municipal / estatal")
    _rango(R_, R, S, [f"{L(C['inf'][YL[-1]] + 2)}{r}" for r in rows], 0, 100, "Pobreza 2020 (pp)")
    # crecimiento real municipal = estatal (consecuencia del método)
    R_.add("ALERTA", "Metodología", "Crecimiento real y TMAC de cada municipio = los de su estado",
           "PIBM = %VACB × PIBE con %VACB fijo del CE 2024; se reporta, no se corrige.")

    # ---------------- back-test opcional contra la base previa (LocalAI)
    il = load("ilmm_mun.csv").set_index(["clave_geo", "anio"])
    mp = load("marg_pobreza_mun.csv").set_index("clave_geo")
    tl = tc_.groupby(["clave", "anio"]).llegada_turistas.sum()
    q = "La base no trae esta cifra del mismo origen; ver explicación."
    rev_pib = ("INEGI revisó el PIBE del Edomex (tabulado vigente con 2024R y 2025P). "
               "Con %VACB fijo, el crecimiento municipal = el del PIBE estatal.")
    BT = [
        ("Acolman desocupación 2024", il.tasa_desocupacion.get((15002, 2024)), None, 0.005, ""),
        ("Acolman informalidad 2024", il.tasa_informalidad.get((15002, 2024)), None, 0.0051, ""),
        ("Naucalpan desocupación 2025", il.tasa_desocupacion.get((15057, 2025)), None, 0.005, ""),
        ("Naucalpan informalidad 2025", il.tasa_informalidad.get((15057, 2025)), None, 0.005, ""),
        ("Acolman pobreza 2020", mp.pobreza_pct.get(15002), None, 0.005, ""),
        ("Acolman VACB 2023", V.get(15002), None, 0.006, ""),
        ("Huixquilucan VACB 2023", V.get(15037), None, 0.006, ""),
        ("Ahome VACB 2023", V.get(25001), None, 0.006, ""),
        ("Altamira VACB 2023", V.get(28003), None, 0.006, ""),
        ("Apodaca VACB 2023", V.get(19006), None, 0.006, ""),
        ("Acolman crecimiento real 2023", (PR[(15, 2023)] / PR[(15, 2022)] - 1) * 100, None, 0.005, rev_pib),
        ("Acolman crecimiento real 2024", (PR[(15, 2024)] / PR[(15, 2023)] - 1) * 100, None, 0.005, rev_pib),
        ("Acolman TMAC (20-24)", ((PR[(15, 2024)] / PR[(15, 2020)]) ** 0.25 - 1) * 100, None, 0.005, rev_pib),
        ("Acolman PIBM per cápita 2024", V[15002] / VE[15] * PN_[(15, 2024)] * 1e6 / P[(15002, 2024)], None, 0.01,
         rev_pib),
        ("Acolman PIBM 2024 USD mill.", V[15002] / VE[15] * PN_[(15, 2024)] / TC[2024], None, 0.005,
         "Cambia por el PIBE 2024 revisado y por el tipo de cambio usado."),
        ("Tipo de cambio col. 2024", TC[2024], None, 0.0005,
         "Aquí = promedio 2024 de SF60653."),
        ("Tipo de cambio col. 2025", TC[2025], None, 0.0005,
         "Aquí SF60653 (FIX por fecha de liquidación, días naturales). Diferencia de método, no de dato."),
        ("Ahome llegada de turistas 2024", tl.get((25001, 2024)), None, 0.5, ""),
        ("Campeche llegada 2024", tl.get((4002, 2024)), None, 0.5, ""),
        ("Celaya llegada 2024", tl.get((11007, 2024)), None, 0.5, ""),
        ("Chihuahua llegada 2024", tl.get((8019, 2024)), None, 0.5, ""),
        ("Coatzacoalcos llegada 2024", tl.get((30039, 2024)), None, 0.5, ""),
        ("Benito Juárez llegada 2024", tl.get((23005, 2024)), None, 0.5,
         "DataTur revisa el año anterior en cada compendio."),
        ("Centro (Tab.) llegada 2024", tl.get((27004, 2024)), None, 0.5,
         "DataTur revisa el año anterior en cada compendio."),
        ("Corregidora llegada 2024", tl.get((22006, 2024)), None, 0.5,
         "Corregidora no es centro DataTur; el centro 'Querétaro' está en el municipio 22014."),
        ("Apodaca llegada 2024", tl.get((19006, 2024)), None, 0.5,
         "Apodaca no es centro DataTur; el centro 'Monterrey' está en el municipio 19039."),
        ("Ahome remesas col. 2025", RM.get((25001, 2025)), None, 0.005, "Banxico revisa remesas municipales cada trimestre."),
        ("Atenco remesas col. 2025", RM.get((15011, 2025)), None, 0.005, "Banxico revisa remesas municipales cada trimestre."),
        ("Acolman remesas col. 2025", RM.get((15002, 2025)), None, 0.005, "Banxico revisa remesas municipales cada trimestre."),
    ]
    prev = _base_previa(R_, "LocalAI")
    for et, nuevo, ref, tol, porque in BT:
        ref = prev.get(et) if ref is None else ref
        if ref is None:
            continue
        _bt(R_, "LocalAI", et, None if nuevo is None or pd.isna(nuevo) else nuevo, ref, tol, porque or q)
    _completitud(R_, info["faltantes"])
    _fuentes(R_, ["pob_mun.csv", "pibe_ent.csv", "ce_mun.csv", "ce_ent.csv", "ilmm_mun.csv", "marg_pobreza_mun.csv",
                  "remesas.csv", "tipo_cambio.csv", "turismo.csv", "rezago_social.csv", "eic2025.csv"])
    _rezago_eic(R_, R, C["re"], [int(c) for c in mun.clave_geo], "mun")
    return R_


def _informalidad(R_: Reporte):
    # TIL1 calculada con microdatos vs ILMM por entidad (filas mun = 0), 1er trimestre de cada año local
    import zipfile
    from .common import ultima_version
    from .nacional import ENOE_PD, ENOE_PEA, ilmm_archivos
    til = load("til1_trimestral.csv")
    if til is None:
        R_.add("FALLA", "Contrastes", "Falta la informalidad trimestral (microdatos ENOE)", "Ver los errores de descarga.")
        return
    base = til.set_index(["cve_ent", "anio", "trim"])
    malos, n = [], 0
    archivos = ilmm_archivos()
    for y, zf in archivos.items():
        z = zipfile.ZipFile(ultima_version(f"inegi/{zf}"))
        nm = [x for x in z.namelist() if x.startswith("conjunto_de_datos/") and x.endswith(".csv")][0]
        il = pd.read_csv(z.open(nm), encoding="utf-8-sig")
        ce, cm = ("ent", "mun") if "ent" in il.columns else ("cve_ent", "cve_mun")
        il = il[(il[cm] == 0) & (il.est == 1)]
        for x in il.itertuples():
            e = int(getattr(x, ce))
            v = base.til1.get((e, y, 1))
            n += 1
            if v is None or abs(v - float(x.informales)) > 0.0006:
                malos.append(f"{e} {y}: ILMM {x.informales} vs TIL1 {v}")
    R_.ok(not malos and n == 33 * len(archivos), "Contrastes",
          f"TIL1 ENOE 1T = ILMM por entidad 1T en {n} pares (33 áreas × {', '.join(map(str, archivos))})",
          "; ".join(malos[:6]), "ALERTA")
    # Ocupados de los microdatos = PEA − desocupados de la API de INEGI: prueba el filtro y el factor en cada trimestre
    malos, n = [], 0
    for e in range(33):
        pd_, pea = ({o["TIME_PERIOD"]: o["OBS_VALUE"] for o in json.loads(ultima_version(
            f"inegi/BISE_{i}_{e:02d}.json").read_text(encoding="utf-8"))["Series"][0]["OBSERVATIONS"]} for i in (ENOE_PD, ENOE_PEA))
        for x in til[til.cve_ent == e].itertuples():
            t = f"{x.anio}/0{x.trim}"
            if pd_.get(t) and pea.get(t):
                n += 1
                if abs(float(pea[t]) - float(pd_[t]) - x.ocupados) > 0.5:
                    malos.append(f"{e} {t}: API {float(pea[t]) - float(pd_[t]):,.0f} vs microdatos {x.ocupados:,.0f}")
    R_.ok(not malos and n == len(til), "Contrastes",
          f"Ocupados de los microdatos ENOE = PEA − desocupados de la API de INEGI en {n} de {len(til)} trimestres-entidad",
          "; ".join(malos[:6]), "ALERTA")


# =================================================================================================== RegionAI
def validar_regionai(xlsx: Path, info: dict) -> Reporte:
    cfg = load_config()
    Y = cfg["nacional"]["anios_regionai"]
    C = info["cols"]
    R_ = Reporte()
    R = _recalc(xlsx)
    R_.add("OK", "Recálculo", f"Libro recalculado con `formulas`: {len(R):,} celdas evaluadas")
    errs = [f"{h}!{c}={v}" for (h, c), v in R.items() if isinstance(v, str) and v.startswith("#")]
    R_.ok(not errs, "Recálculo", "Ninguna fórmula da error", ", ".join(errs[:10]))
    pob, pibe = load("pob_ent.csv"), load("pibe_ent.csv")
    rem, tc, tur, ex = load("remesas.csv"), load("tipo_cambio.csv"), load("turismo.csv"), load("exportaciones_ent.csv")
    P = pob.set_index(["cve_ent", "anio"]).poblacion
    PN_ = pibe.set_index(["cve_ent", "anio"]).pibe_corrientes
    PR = pibe.set_index(["cve_ent", "anio"]).pibe_constantes_2018
    RE = rem[rem.nivel == "ent"].set_index(["clave", "anio"]).remesas_usd_mill
    EX = ex.set_index(["cve_ent", "anio"]).exportaciones_usd_miles
    TC = tc.set_index("anio").tipo_cambio
    IE = load("ied_ent.csv").set_index(["cve_ent", "anio"]).ied_usd_mill
    te = tur[tur.nivel == "ent"].copy()
    te["k"] = np.where(te.nombre == "Total general", 0, te.clave)
    TU = te.set_index(["k", "anio"])
    S, E = "Sociodemográficas", "Económicas"
    exp = {}
    for e in range(33):
        r = 2 + e
        for y in Y:
            exp[(S, f"{L(C['sPM'][y])}{r}")] = P[(e, y)] / 1e6
            exp[(S, f"{L(C['sCR'][y])}{r}")] = (PR[(e, y)] / PR[(e, y - 1)] - 1) * 100
            exp[(S, f"{L(C['sPC'][y])}{r}")] = PN_[(e, y)] * 1e6 / P[(e, y)]
            usd = PN_[(e, y)] / TC[y]
            exp[(E, f"{L(C['eTC'][y])}{r}")] = TC[y]
            exp[(E, f"{L(C['eUS'][y])}{r}")] = usd
            exp[(E, f"{L(C['eRP'][y])}{r}")] = RE[(e, y)] / usd * 100
            exp[(E, f"{L(C['eXP'][y])}{r}")] = EX[(e, y)] / 1000 / usd * 100 if (e, y) in EX.index else None
            exp[(E, f"{L(C['eIP'][y])}{r}")] = IE[(e, y)] / usd * 100
            t = TU.loc[(e, y)] if (e, y) in TU.index else None
            exp[(E, f"{L(C['eOC'][y])}{r}")] = None if t is None else t.cuartos_ocupados / t.cuartos_disponibles * 100
    _cmp(R, R_, "Reproducción", exp)
    rows = range(2, 35)
    for y in Y:
        _rango(R_, R, S, [f"{L(C['sD'][y])}{r}" for r in rows], 0, 15, f"Desocupación {y} (pp)")
        _rango(R_, R, S, [f"{L(C['sCR'][y])}{r}" for r in rows], -25, 25, f"Crecimiento real {y} (pp)")
        _rango(R_, R, E, [f"{L(C['eOC'][y])}{r}" for r in rows], 0, 100, f"Ocupación hotelera {y} (%)")
        _rango(R_, R, E, [f"{L(C['eRP'][y])}{r}" for r in rows], 0, 25, f"Remesas/PIBE {y} (%)")
        _rango(R_, R, S, [f"{L(C['sI'][y])}{r}" for r in rows], 20, 85, f"Informalidad TIL1 {y} (pp)")
        _rango(R_, R, E, [f"{L(C['eIP'][y])}{r}" for r in rows], -10, 15, f"IED/PIBE {y} (%)")
    _sumas(R_)
    ied = load("ied_ent.csv")
    malos = []
    for y, g in ied.groupby("anio"):
        nac, s32 = g.loc[g.cve_ent == 0, "ied_usd_mill"].iloc[0], g.loc[g.cve_ent != 0, "ied_usd_mill"].sum()
        if abs(nac - s32) > 0.01:
            malos.append(f"{y}: Σ32={s32:,.2f} vs Total general={nac:,.2f}")
    R_.ok(not malos, "Sumas", "IED: Σ 32 entidades = 'Total general' de la SE en cada año", "; ".join(malos))
    _informalidad(R_)
    # ocupación: nuestro cociente vs la cifra publicada por DataTur
    malos = [f"{r.nombre} {r.anio}: {r.cuartos_ocupados / r.cuartos_disponibles:.6f} vs {r.ocupacion_publicada:.6f}"
             for r in te.itertuples() if pd.notna(r.ocupacion_publicada) and pd.notna(r.cuartos_disponibles)
             and abs(r.cuartos_ocupados / r.cuartos_disponibles - r.ocupacion_publicada) > 5e-4]
    R_.ok(not malos, "Contrastes", "Ocupación = ocupados/disponibles reproduce la ocupación publicada por DataTur (±0.05 pp)",
          "; ".join(malos[:6]), "ALERTA")

    pr = load("pobreza_ent.csv").set_index(["cve_ent", "anio"]).pobreza_pct
    dsc = load("desocupacion_ent.csv").set_index(["cve_ent", "anio"]).tasa_desocupacion
    rev_pib = "INEGI revisa el año anterior en cada publicación del PIBE."
    rev_enoe = ("Diferencia de redondeo o de reponderación de la ENOE (la base podría venir de una edición anterior); "
                "aquí = promedio de los trimestres de PD/PEA de BISE. Hipótesis sin verificar.")
    rev_tur = "DataTur revisa el año anterior en cada compendio."
    rev_rem = "Banxico revisa cada trimestre las remesas directas con la estadística final de INEGI."
    rev_ied = "La SE anuncia cifras originalmente publicadas; RegionAI usa las actualizadas, comparables entre años."
    IO = load("ied_original_ent.csv").set_index(["cve_ent", "anio"]).ied_original_usd_mill
    yu = max(y for y in Y if (0, y) in IO.index)
    BT = [
        ("Nacional población 2024", P[(0, 2024)], None, 0.5,
         "Aquí = proyecciones CONAPO 2023 (vigentes)."),
        ("Nacional población 2015", P[(0, 2015)], None, 0.5,
         "Aquí = proyecciones CONAPO 2023 (vigentes)."),
        ("Aguascalientes población 2024", P[(1, 2024)], None, 0.5,
         "Aquí = proyecciones CONAPO 2023 (vigentes)."),
        ("Nacional PIBE real 2015", PR[(0, 2015)], None, 1, ""),
        ("Nacional PIBE real 2020", PR[(0, 2020)], None, 1, ""),
        ("Nacional PIBE real 2024", PR[(0, 2024)], None, 1, rev_pib),
        ("Aguascalientes PIBE real 2024", PR[(1, 2024)], None, 1, rev_pib),
        ("Nacional PIBE nominal 2015", PN_[(0, 2015)], None, 1, ""),
        ("Nacional PIBE nominal 2024", PN_[(0, 2024)], None, 1, rev_pib),
        ("Nacional desocupación 2015", dsc[(0, 2015)], None, 0.005, rev_enoe),
        ("Nacional desocupación 2020", dsc[(0, 2020)], None, 0.01, rev_enoe),
        ("Nacional desocupación 2023", dsc[(0, 2023)], None, 0.005, rev_enoe),
        ("Nacional desocupación 2024", dsc[(0, 2024)], None, 0.005, rev_enoe),
        ("Aguascalientes desocupación 2015", dsc[(1, 2015)], None, 0.005, rev_enoe),
        ("Aguascalientes desocupación 2024", dsc[(1, 2024)], None, 0.005, rev_enoe),
        ("Nacional pobreza 2016", pr[(0, 2016)], None, 0.005, ""),
        ("Nacional pobreza 2018", pr[(0, 2018)], None, 0.005, ""),
        ("Nacional pobreza 2020", pr[(0, 2020)], None, 0.005, ""),
        ("Nacional pobreza 2022", pr[(0, 2022)], None, 0.005, ""),
        ("Nacional pobreza 2024", pr[(0, 2024)], None, 0.005, ""),
        ("Aguascalientes exportaciones 2015", EX[(1, 2015)], None, 0.5, ""),
        ("Aguascalientes exportaciones 2023", EX[(1, 2023)], None, 0.5,
         "Diferencia de 2 mil USD: ajuste menor de INEGI en la edición vigente."),
        ("Aguascalientes exportaciones 2024", EX[(1, 2024)], None, 0.5,
         "INEGI revisa el año anterior en cada publicación de la ETEF."),
        ("Nacional exportaciones 2024", EX[(0, 2024)], None, 0.5,
         "INEGI revisa el año anterior en cada publicación de la ETEF."),
        ("Nacional llegada de turistas 2023", TU.loc[(0, 2023)].llegada_turistas, None, 0.5, ""),
        ("Nacional llegada de turistas 2024", TU.loc[(0, 2024)].llegada_turistas, None, 0.5, rev_tur),
        ("Baja California llegada 2023", TU.loc[(2, 2023)].llegada_turistas, None, 0.5, ""),
        ("Baja California llegada 2024", TU.loc[(2, 2024)].llegada_turistas, None, 0.5, ""),
        ("Aguascalientes llegada 2024", TU.loc[(1, 2024)].llegada_turistas, None, 0.5, rev_tur),
        ("Baja California ocupación 2024 (%)",
         TU.loc[(2, 2024)].cuartos_ocupados / TU.loc[(2, 2024)].cuartos_disponibles * 100, None, 0.0005, ""),
        ("Nacional remesas 2015", RE[(0, 2015)], None, 0.5, ""),
        ("Nacional remesas 2023", RE[(0, 2023)], None, 0.5, ""),
        ("Nacional remesas 2024", RE[(0, 2024)], None, 0.5, rev_rem),
        (f"Nacional IED {yu} (serie original de la SE)", IE[(0, yu)], IO[(0, yu)], 0.5, rev_ied),
        (f"Edomex IED {yu} (serie original de la SE)", IE[(15, yu)], IO[(15, yu)], 0.5, rev_ied),
        (f"Edomex IED {yu - 1} (serie original de la SE)", IE[(15, yu - 1)], IO[(15, yu - 1)], 0.5, rev_ied),
        ("Aguascalientes remesas 2024", RE[(1, 2024)], None, 0.5, "Banxico revisó las remesas 2024 después de que se armó la base."),
        ("Tipo de cambio 2015", TC[2015], None, 1e-6, ""),
        ("Tipo de cambio 2024", TC[2024], None, 1e-6, ""),
    ]
    prev = _base_previa(R_, "RegionAI")
    for et, nuevo, ref, tol, porque in BT:
        ref = prev.get(et) if ref is None else ref
        if ref is None:
            continue
        _bt(R_, "RegionAI", et, nuevo, ref, tol, porque or "Ver explicación.")
    _completitud(R_, info["faltantes"])
    _fuentes(R_, ["pob_ent.csv", "pibe_ent.csv", "desocupacion_ent.csv", "pobreza_ent.csv", "remesas.csv",
                  "turismo.csv", "exportaciones_ent.csv", "tipo_cambio.csv", "ied_ent.csv", "ied_original_ent.csv", "ied_componentes.csv", "informalidad_ent.csv",
                  "rezago_social.csv", "eic2025.csv"])
    _rezago_eic(R_, R, C["re"], list(range(33)), "ent")
    return R_


# =================================================================================================== salida
def muestra(xlsx: Path, capturas: str, n=10, seed=2025) -> pd.DataFrame:
    df = pd.read_csv(xlsx.parent / capturas)
    df = df[df.valor.notna()].sample(n=n, random_state=seed)
    lin = pd.read_csv(PN / "lineage.csv")
    for d in (df, lin):
        d["clave"] = pd.to_numeric(d["clave"], errors="coerce").astype(float)
        d["anio"] = pd.to_numeric(d["anio"], errors="coerce").astype(float)
    df = df.merge(lin, how="left", on=["archivo_procesado", "columna", "clave", "anio"])
    df["clave"] = df.clave.map(lambda x: "" if pd.isna(x) else int(x))
    df["anio"] = df.anio.map(lambda x: "" if pd.isna(x) else int(x))
    return df[["pestaña", "celda", "clave", "anio", "etiqueta", "valor", "archivo_crudo", "ubicacion"]]


def escribir(xlsx: Path, R_: Reporte, audit: pd.DataFrame, titulo: str, md_name: str, explicacion: Path | None) -> Path:
    wb = load_workbook(xlsx)
    ws = wb["Validaciones"]
    ws.delete_rows(1, ws.max_row)
    ws.append(["Nivel", "Grupo", "Check", "Detalle"])
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True)
    for r in R_.rows:
        ws.append([r["nivel"], r["grupo"], r["check"], str(r["detalle"])])
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=COLOR[r["nivel"]])
    ws.append([])
    ws.append(["Muestra de auditoría (verificar a mano contra el crudo)"])
    ws.append(list(audit.columns))
    for row in audit.itertuples(index=False):
        ws.append(list(row))
    for col, w in zip("ABCD", [10, 18, 70, 110]):
        ws.column_dimensions[col].width = w
    wb.save(xlsx)
    resumen = pd.DataFrame(R_.rows).nivel.value_counts().to_dict()
    md = [f"# Validación {titulo}", f"Generado: {datetime.now():%Y-%m-%d %H:%M}  ·  Archivo: `{xlsx.name}`",
          f"Resumen: {resumen}", "",
          "**Regla de entrega:** cero FALLAS; cada ALERTA lleva explicación escrita debajo.", "",
          "| Nivel | Grupo | Check | Detalle |", "|---|---|---|---|"]
    md += [f"| {r['nivel']} | {r['grupo']} | {r['check']} | {str(r['detalle']).replace('|', '/')} |" for r in R_.rows]
    md += ["", "## Muestra de auditoría", "", audit.to_markdown(index=False), "", "## Explicación de alertas y fallas", ""]
    md += [explicacion.read_text(encoding="utf-8").strip() if explicacion and explicacion.exists() else "_(Completar una por una.)_"]
    p = xlsx.parent / md_name
    p.write_text("\n".join(md), encoding="utf-8")
    return p


def correr(out_dir: Path) -> dict:
    from . import build_nacional as b
    res = {}
    for nombre, build, val, cap, md, expl in [
        ("LocalAI_DB_2025.xlsx", b.build_localai, validar_localai, "capturas_localai.csv", "VALIDACION_LocalAI.md",
         ROOT / "explicacion_alertas_localai.md"),
        ("RegionAI_DB_2025.xlsx", b.build_regionai, validar_regionai, "capturas_regionai.csv", "VALIDACION_RegionAI.md",
         ROOT / "explicacion_alertas_regionai.md"),
    ]:
        x = out_dir / nombre
        info = build(x)
        R_ = val(x, info)
        _tokens(R_, [x])
        p = escribir(x, R_, muestra(x, cap), nombre.replace(".xlsx", ""), md, expl)
        res[nombre] = (p, R_)
    return res
