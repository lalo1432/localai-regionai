"""Validación de LocalAI nacional (todos los municipios) y RegionAI (33 filas). Mismo criterio que validate.py:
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
from .build_nacional import CONFID, IMSS_CDMX, IMSS_CLAVE, IMSS_SIN, SIN_DATO, SIN_SUPERFICIE, anios_imss
from .geografia import NUEVOS, TIPOS, estados, fuentes_ref, municipios_ref
from .nacional import (ENTIDADES, PN, RS_ENT_EXCLUIDOS, RS_NA, _norm, calificados, catalogo_entidades, catalogo_inegi, catalogo_nacional, load,
                       municipios, validar_claves)
from .publicar import guardar_resultados
from .validate import COLOR, Reporte, _close, _recalc

# Faltantes que la fuente oficial no publica (se reportan como ALERTA); el resto de vacíos son FALLA.
NO_PUBLICADO = ("sin serie en Banxico CE166", RS_NA, SIN_DATO, CONFID, IMSS_CDMX, IMSS_CLAVE, IMSS_SIN, SIN_SUPERFICIE)
EXTRA_AZAR = 10      # municipios no calificados al azar (semilla fija) que se suman a la muestra recalculada de LocalAI


def _v(R: dict, hoja: str, celda: str):
    x = R.get((hoja.upper(), celda))
    # `formulas` devuelve un objeto propio (XlEmpty, que se escribe "empty") en las celdas vacías
    return None if x is None or str(x) in ("", "empty", "nan") else x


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
    reg |= set(fuentes_ref().archivo) | {NUEVOS.name}
    falta = sorted(c for c in crudos if not any(r.endswith(c) or c.endswith(r) for r in reg))
    R_.ok(not falta, "Fuentes", f"Los {len(crudos)} archivos crudos citados en lineage están en MANIFEST o en referencia/FUENTES.csv", ", ".join(falta))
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
    R_.ok(not malos, "Rangos", f"{nombre} entre {lo:,} y {hi:,} ({sum(v is not None for _, v in vals):,} celdas)",
          ", ".join(malos[:10]) + (f" … y {len(malos) - 10} más" if len(malos) > 10 else ""), "ALERTA")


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


def _rezago_eic(R_: Reporte, R, cols: dict, claves: list[int], nivel: str, solo: set | None = None):
    """Reproducción, rangos, contraste entre las dos fuentes y precisión de la pestaña de Rezago Social y EIC 2025."""
    from .build_nacional import COLS_EIC, COLS_RS, HOJA_RE

    rs, eic = load("rezago_social.csv"), load("eic2025.csv")
    if rs is None or eic is None:
        R_.add("FALLA", "Rezago y EIC", "Faltan los procesados de Rezago Social o de la EIC 2025", "Ver los errores de descarga.")
        return
    rs = rs[rs.nivel == nivel].set_index("clave")
    eic = eic[eic.nivel == nivel]
    v = eic.pivot(index="clave", columns="indicador", values="valor").reindex(claves)
    rs = rs.reindex(claves)
    sup = v.licenciatura + v.maestria + v.doctorado          # vacío si falta alguno de los tres
    _cmp(R, R_, "Reproducción", {(HOJA_RE, f"{L(cols['superior'])}{2 + i}"): float(sup[c]) for i, c in enumerate(claves)
                                 if solo is None or 2 + i in solo})
    if solo is not None:                 # filas no recalculadas: el resultado que se guarda en el libro es el de pandas
        R.update({(HOJA_RE.upper(), f"{L(cols['superior'])}{2 + i}"): float(sup[c]) for i, c in enumerate(claves) if 2 + i not in solo})
    fuera = ("indice_rs", "grado_rs", "lugar_rs", "poblacion_eic", "edad_mediana", "razon_dependencia", "escolaridad")
    pct = [k for k, *_ in COLS_RS + COLS_EIC if k not in fuera]
    filas = range(2, len(claves) + 2)
    _rango(R_, R, HOJA_RE, [f"{L(cols[k])}{r}" for k in pct for r in filas], 0, 100, "Rezago Social y EIC: porcentajes")
    for k, lo, hi, t in (("edad_mediana", 15, 55, "Edad mediana (años)"), ("escolaridad", 3, 16, "Grado promedio de escolaridad"),
                         ("razon_dependencia", 25, 110, "Razón de dependencia")):
        _rango(R_, R, HOJA_RE, [f"{L(cols[k])}{r}" for r in filas], lo, hi, t)
    d = (rs.piso_tierra - v.piso_tierra_eic).abs().dropna()
    dif = d[d > 0.001]
    txt = "; ".join(f"{c}: RS {rs.piso_tierra[c]:.3f} vs EIC {v.piso_tierra_eic[c]:.3f}" for c in dif.index[:8])
    otros = [c for c in dif.index if nivel == "mun" or c not in RS_ENT_EXCLUIDOS or d[c] > 0.05]
    R_.ok(not otros, "Contraste", f"Piso de tierra: Rezago Social = EIC en {len(d) - len(dif)} de {len(d)} casos",
          (txt + ". Son entidades donde INEGI excluyó de RS municipios con muestra insuficiente.") if txt and not otros else txt,
          "ALERTA")
    en_libro = eic[eic.indicador.isin([k for k, *_ in COLS_EIC])]
    mod, baja = en_libro[(en_libro.cv >= 15) & (en_libro.cv < 30)], en_libro[en_libro.cv >= 30]
    if nivel == "mun":          # de los municipios no calificados solo se da la cuenta: son miles de estimaciones
        cal = set(calificados().clave_geo)
        lista = baja[baja.clave.isin(cal)]
        pie = f"Baja (CV de 30 % o más) en municipios calificados, {len(lista)}: "
    else:
        lista, pie = baja, "Baja (CV de 30 % o más): "
    R_.ok(mod.empty and baja.empty, "Precisión",
          f"EIC 2025: {len(mod)} estimaciones con precisión moderada y {len(baja)} con precisión baja, de {len(en_libro)}",
          pie + (", ".join(f"{r.clave} {r.indicador}" for r in lista.itertuples()) or "ninguna")
          + ". Van marcadas con color en la pestaña.", "ALERTA")


# =================================================================================================== LocalAI
def _plantilla(f: str, r: int, fin: int) -> str:
    """Fórmula sin su número de fila ni la última fila de la tabla, para comparar filas y libros entre sí."""
    f = re.sub(rf"\$2:(\$[A-Z]+)\${fin}(?!\d)", r"$2:\1$<fin>", f)
    return re.sub(rf"(\$?[A-Z]+){r}(?!\d)", r"\1<fila>", f)


def _filas_muestra(libro: dict, mun: pd.DataFrame) -> list[int]:
    """Posiciones de los municipios que se recalculan: todos los calificados, uno no calificado por cada combinación
    distinta de celdas vacías o en cero (ahí es donde una fórmula puede portarse distinto) y EXTRA_AZAR al azar."""
    k = int(mun.calificado.sum())
    patron: dict[int, list] = {i: [] for i in range(k, len(mun))}
    for (h, r, c), v in libro.items():
        if r - 2 >= k and h not in ("Rezago Social y EIC 2025", "Geografía y Turismo") and (v is None or v == 0):
            patron[r - 2].append((h, c))
    uno: dict[tuple, int] = {}
    for i, p in patron.items():
        uno.setdefault(tuple(p), i)
    azar = mun.iloc[k:].sample(EXTRA_AZAR, random_state=2025).index
    return list(range(k)) + sorted(set(uno.values()) | set(azar))


def _recalc_localai(xlsx: Path, R_: Reporte, filas: list[int] | None = None) -> tuple[dict, dict, set]:
    """Recalcula LocalAI con `formulas`. Ese motor tarda medio segundo por municipio, así que se recalcula una muestra
    (_filas_muestra) en un libro armado con el mismo código. Para que valga por el libro completo se comprueba que
    (1) cada columna usa una sola fórmula en todas sus filas y es la misma de la muestra, y (2) los datos capturados de la
    muestra son iguales a los del libro. Devuelve (valores, datos capturados del libro, filas recalculadas)."""
    import tempfile

    from .build_nacional import HOJA_GEO, HOJA_RE, build_localai

    hojas = ("Sociodemográficas", "Económicas", HOJA_RE, HOJA_GEO)
    wb = load_workbook(xlsx)
    mun = municipios()
    n = len(mun)
    libro, plant = {}, {}
    for h in hojas:
        for r, fila in enumerate(wb[h].iter_rows(min_row=2, max_row=n + 1), 2):
            for c in fila:
                if isinstance(c.value, str) and c.value.startswith("="):
                    plant.setdefault((h, c.column), []).append(_plantilla(c.value, r, n + 1))
                else:
                    libro[(h, r, c.column)] = c.value
    ins = {c.coordinate: c.value for fila in wb["Insumos"].iter_rows() for c in fila if c.value is not None}
    varias = [f"{h} columna {L(c)}" for (h, c), v in plant.items() if len(v) != n or len(set(v)) > 1]
    plant = {k: set(v) for k, v in plant.items()}
    R_.ok(not varias, "Recálculo", f"Cada una de las {len(plant)} columnas con fórmula usa la misma fórmula en sus {n:,} filas",
          ", ".join(varias[:8]))
    filas = _filas_muestra(libro, mun) if filas is None else filas
    sub = mun.iloc[filas].reset_index(drop=True)
    R, dif = {}, []
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "muestra.xlsx"
        b = build_localai(p, sub)["wb"]
        for h in hojas:
            for i, fila in enumerate(b[h].iter_rows(min_row=2, max_row=len(sub) + 1)):
                for c in fila:
                    v = c.value
                    if isinstance(v, str) and v.startswith("="):
                        igual = plant.get((h, c.column)) == {_plantilla(v, i + 2, len(sub) + 1)}
                    else:
                        w = libro.get((h, filas[i] + 2, c.column), "sin celda")
                        igual = v == w or (isinstance(v, float) and _close(w, v, 1e-12))     # el xlsx redondea a 16 cifras
                    if not igual:
                        dif.append(f"{h}!{L(c.column)}{filas[i] + 2}")
        dif += [f"Insumos!{c.coordinate}" for fila in b["Insumos"].iter_rows() for c in fila
                if c.value is not None and c.coordinate != "A1" and c.value != ins.get(c.coordinate)
                and not (isinstance(c.value, float) and _close(ins.get(c.coordinate), c.value, 1e-12))]
        for (h, celda), v in _recalc(p).items():
            col, r = re.match(r"([A-Z]+)(\d+)$", celda).groups()
            r = int(r)
            if h == "INSUMOS" or r == 1:
                R[(h, celda)] = v
            elif r <= len(sub) + 1:
                R[(h, f"{col}{filas[r - 2] + 2}")] = v
    R_.ok(not dif, "Recálculo", "La muestra recalculada tiene los mismos datos y fórmulas que el libro", ", ".join(dif[:8]))
    return R, {(h, f"{L(c)}{r}"): v for (h, r, c), v in libro.items()}, {i + 2 for i in filas}


def _claves(R_: Reporte, mun: pd.DataFrame):
    """Las Clave_GEO del libro contra el catálogo de INEGI y, como contraste independiente, contra el de CONAPO."""
    cat = catalogo_inegi().set_index("clave_geo")
    ok = (set(mun.clave_geo) == set(cat.index) and mun.clave_geo.is_unique and mun.cve_ent.nunique() == 32
          and (mun.clave_geo // 1000 == mun.cve_ent).all()
          and all(ENTIDADES[e][0] == x for e, x in zip(mun.cve_ent, mun.estado)))
    R_.ok(ok, "Claves", f"Las {len(mun):,} Clave_GEO son las del catálogo vigente de INEGI, sin repetidas ni faltantes, y su "
          "estado coincide")
    notas = validar_claves()
    cal = mun[mun.calificado]
    R_.add("OK", "Claves", f"Los {len(cal)} municipios calificados por Fitch tienen la clave, el nombre y el estado correctos",
           " | ".join(notas))
    con = catalogo_nacional()
    faltan = sorted(set(con) - set(cat.index))
    R_.ok(not faltan, "Claves", f"Las {len(con):,} claves del catálogo de CONAPO 2020 existen en el de INEGI", str(faltan[:8]), "ALERTA")
    otros = []
    for k, x in con.items():
        a, b = _norm(x[0]), _norm(cat.nombre_oficial.get(k, ""))
        if a != b and not (a.startswith(b + " ") or b.startswith(a + " ")):
            otros.append(f"{k:05d} {x[0]} → {cat.nombre_oficial.get(k)}")
    R_.ok(not otros, "Claves", f"{len(otros)} municipios con la misma clave y nombre distinto en INEGI (vigente) y CONAPO (2020)",
          "; ".join(otros) + ". El libro usa el nombre vigente de INEGI.", "ALERTA")
    nuevos = [f"{r.nombre_oficial} ({int(r.clave_geo):05d})" for r in mun[~mun.clave_geo.isin(con)].itertuples()]
    if nuevos:
        R_.add("OK", "Claves", f"{len(nuevos)} municipios creados después del catálogo de CONAPO 2020", ", ".join(nuevos))


def _cobertura(R_: Reporte, mun: pd.DataFrame):
    """Cuántos municipios trae cada fuente. Un estado completo sin datos es señal de una descarga incompleta."""
    rem, rs, eic = load("remesas.csv"), load("rezago_social.csv"), load("eic2025.csv")
    il, mp = load("ilmm_mun.csv"), load("marg_pobreza_mun.csv")
    F = {"Población CONAPO": set(load("pob_mun.csv").clave_geo),
         "VACB (Censos Económicos)": set(load("ce_mun.csv").dropna(subset=["vacb_2023"]).clave_geo),
         "Marginación CONAPO": set(mp.dropna(subset=["grado_marginacion"]).clave_geo),
         "Pobreza CONEVAL": set(mp.dropna(subset=["pobreza_pct"]).clave_geo),
         "Remesas Banxico": set(rem[(rem.nivel == "mun") & rem.remesas_usd_mill.notna()].clave)}
    F |= {f"ILMM {y}": set(g.clave_geo) for y, g in il.groupby("anio")}
    if rs is not None and eic is not None:
        F |= {"Rezago Social": set(rs[(rs.nivel == "mun") & rs.indice_rs.notna()].clave),
              "EIC 2025": set(eic[(eic.nivel == "mun") & eic.valor.notna()].clave)}
    todos = set(mun.clave_geo)
    nom = {int(r.clave_geo): f"{r.municipio} ({int(r.clave_geo):05d})" for r in mun.itertuples()}
    for f, c in F.items():
        c = {int(x) for x in c} & todos
        vacios = sorted(set(range(1, 33)) - {x // 1000 for x in c})
        falta = sorted(todos - c)
        txt = ", ".join(nom[x] for x in falta[:12]) + (f" … y {len(falta) - 12} más" if len(falta) > 12 else "")
        if vacios:
            R_.add("FALLA", "Cobertura", f"{f}: {len(vacios)} estados sin ningún municipio con dato", str(vacios))
        else:
            R_.add("OK", "Cobertura", f"{f}: {len(c):,} de {len(todos):,} municipios con dato", f"Sin dato: {txt}" if falta else "")


def _sumas_mun(R_: Reporte):
    """Remesas: municipios + 'No identificado' = estado, en cada año local."""
    r = load("remesas.csv")
    m = r[r.nivel.isin(["mun", "noid"])].copy()
    m["e"] = np.where(m.nivel == "mun", m.clave // 1000, m.clave)
    s = m.groupby(["e", "anio"]).remesas_usd_mill.sum()
    est = r[r.nivel == "ent"].set_index(["clave", "anio"]).remesas_usd_mill
    malos = [f"{ENTIDADES[int(e)][0]} {y}: Σ={v:,.2f} vs {est[(e, y)]:,.2f}" for (e, y), v in s.items()
             if abs(v - est[(e, y)]) > 0.05]
    R_.ok(not malos, "Sumas", f"Remesas: Σ municipios + 'No identificado' = estado en {len(s) - len(malos)} de {len(s)} casos",
          "; ".join(malos[:8]), "ALERTA")


def _imss(R_: Reporte, xlsx: Path, mun: pd.DataFrame):
    """Empleo Salario: la pestaña contra una suma independiente de los archivos del IMSS, y lo que quedó sin municipio."""
    from .nacional import imss_claves

    s, ctl = load("imss_sumas.csv"), load("imss_control.csv")
    if s is None or ctl is None:
        R_.add("FALLA", "IMSS", "No hay datos del IMSS", "La descarga no terminó; vuelve a correr actualizar.py")
        return
    A = anios_imss()
    falta = sorted(set(A) - set(s.anio))
    R_.ok(not falta, "IMSS", f"Diciembre de cada año, de {A[0]} a {A[-1]}, sin huecos", f"Faltan: {falta}" if falta else "")
    ult = datetime.now().year - 1
    if A[-1] < ult:
        R_.add("ALERTA", "IMSS", f"El archivo de diciembre de {ult} todavía no está en el libro",
               "Se busca en cada revisión y se agrega solo cuando el IMSS lo publica.")
    # suma independiente: por código de texto, sin pasar por imss_mun.csv
    k = {(r.cve_entidad, r.cve_municipio): int(r.clave_geo) for r in imss_claves().dropna(subset=["clave_geo"]).itertuples()}
    T: dict = {}
    for r in s.fillna({"cve_municipio": ""}).itertuples():
        c = k.get((r.cve_entidad, r.cve_municipio))
        if c is not None:
            t = T.setdefault((c, r.anio), [0, 0, 0.0])
            t[0], t[1], t[2] = t[0] + r.ta, t[1] + r.ta_sal, t[2] + r.masa_sal_ta
    ws, malos, filas, vistos = load_workbook(xlsx, read_only=True)["Empleo Salario"], [], 0, set()
    for c, _, y, p, w in ws.iter_rows(min_row=2, max_col=5, values_only=True):
        filas += 1
        vistos.add((c, y))
        ta, tas, masa = T.get((c, y), (None, 0, 0))
        if p != ta or not (_close(w, masa / tas, 1e-9) if tas else w is None):
            malos.append(f"{c} {y}")
    R_.ok(not malos and filas == len(vistos) == len(mun) * len(A) and set(T) <= vistos, "IMSS",
          f"Empleo Salario: {filas:,} renglones ({len(mun):,} municipios × {len(A)} años) = suma independiente de los archivos",
          ", ".join(malos[:8]))
    rep = s[s.repetidos > 0].groupby("anio").repetidos.first()
    if len(rep):
        R_.add("ALERTA", "IMSS", "Archivos del IMSS publicados con el final repetido; la repetición se ignoró",
               "; ".join(f"diciembre {y}: {int(n):,} renglones" for y, n in rep.items()))
    # lo que no se pudo asignar a un municipio
    g = ctl.assign(dif=ctl.puestos - ctl.asignados)
    tot = g.groupby("anio")[["puestos", "asignados"]].sum()
    fuera = g[(g.cve_entidad != 9) & (g.dif > 0)]
    R_.ok(fuera.empty, "IMSS", f"Fuera de la Ciudad de México, puestos sin municipio asignado en todos los años: {int(fuera.dif.sum()):,}",
          "; ".join(f"{ENTIDADES[int(r.cve_entidad)][0]} {r.anio}: {r.dif:,}" for r in fuera.head(12).itertuples()), "ALERTA")
    u = tot.loc[A[-1]]
    R_.add("ALERTA" if u.asignados < u.puestos else "OK", "IMSS",
           f"Diciembre {A[-1]}: {int(u.puestos):,} puestos en el país; {int(u.asignados):,} están asignados a un municipio",
           f"De la diferencia, {int(g[(g.anio == A[-1]) & (g.cve_entidad == 9)].dif.sum()):,} son de la Ciudad de México, que el IMSS no separa por "
           "alcaldía." if u.asignados < u.puestos else "")
    # cambios bruscos en los calificados
    d = load("imss_mun.csv")
    d = d[d.clave_geo.isin(mun[mun.calificado].clave_geo)]
    P, W = (d.pivot(index="clave_geo", columns="anio", values=v).sort_index(axis=1) for v in ("puestos", "salario_promedio"))
    nom = mun.set_index("clave_geo").municipio
    for X, lo, hi, t in ((P, -0.3, 0.5, "puestos"), (W, -0.1, 0.3, "salario")):
        ch = X.pct_change(axis=1, fill_method=None).stack()
        raros = ch[(ch < lo) | (ch > hi)]
        R_.ok(raros.empty, "IMSS", f"Calificados: el cambio anual de {t} está entre {lo:.0%} y {hi:.0%}",
              "; ".join(f"{nom[c]} {y}: {v:+.0%}" for (c, y), v in raros.items()), "ALERTA")


def _turismo(R_: Reporte):
    """Centros sin municipio: todos deben estar en las listas conocidas; uno nuevo se avisa para asignarlo a mano. Además,
    la suma de los centros de un estado no puede pasar del total del estado (detecta un centro puesto en otro estado)."""
    from .nacional import CENTROS_AMBIGUOS, CENTROS_VARIOS

    t = load("turismo.csv")
    s = t[(t.nivel == "sin_asignar") & t.llegada_turistas.notna()]
    nuevos = sorted(set(s.nombre) - CENTROS_VARIOS - CENTROS_AMBIGUOS)
    R_.ok(not nuevos, "Turismo", f"{s.nombre.nunique()} centros DataTur sin asignar, todos por abarcar varios municipios o por "
          "ser ambiguos" if not nuevos else "Hay centros DataTur nuevos sin municipio asignado", ", ".join(nuevos or sorted(set(s.nombre))),
          "ALERTA")
    c = t[(t.nivel == "centro") & t.llegada_turistas.notna()]
    c = c.groupby([c.clave // 1000, "anio"]).llegada_turistas.sum()
    e = t[(t.nivel == "ent") & (t.nombre != "Total general")].set_index(["clave", "anio"]).llegada_turistas
    malos = [f"{ENTIDADES[int(k)][0]} {y}" for (k, y), v in c.items() if v > e[(k, y)] + 1]
    R_.ok(not malos, "Turismo", f"Σ centros asignados ≤ total del estado en {len(c) - len(malos)} de {len(c)} casos", ", ".join(malos),
          "ALERTA")


def _geografia(R_: Reporte, mun: pd.DataFrame):
    """Superficies que suman, referencia completa y municipios nuevos por rellenar."""
    m, e, ref, est = load("geo_mun.csv"), load("geo_ent.csv").set_index("cve_ent"), municipios_ref(), estados()
    if m is None or set(m.clave_geo) != set(mun.clave_geo):
        R_.add("FALLA", "Geografía", "geo_mun.csv no trae los mismos municipios que el catálogo", "Vuelve a correr actualizar.py")
        return
    s = m.groupby(m.clave_geo // 1000).superficie_km2.sum()
    malos = [f"{ENTIDADES[k][0]}: Σ municipios {s[k]:,.2f} vs estado {e.superficie_km2[k]:,.2f}" for k in range(1, 33)
             if abs(s[k] - e.superficie_km2[k]) > 0.01]
    R_.ok(not malos, "Geografía", "Superficie: Σ municipios = estado en las 32 entidades", "; ".join(malos), "ALERTA")
    d = e.superficie_km2.drop(0).sum() - e.superficie_km2[0]
    R_.ok(abs(d) < 0.01, "Geografía", f"Superficie: Σ 32 entidades = Nacional ({e.superficie_km2[0]:,.2f} km2)", f"diferencia {d:,.4f}")
    n = mun.groupby("cve_ent").size()
    R_.ok(all(n[k] == e.municipios[k] for k in range(1, 33)), "Geografía", f"Número de municipios por estado = catálogo de INEGI ({int(n.sum()):,})")
    z = ref.tipo_zona.value_counts()
    R_.ok([int(z.get(t, 0)) for t in TIPOS] == [345, 22, 54] and ref[ref.clave_metropoli != ""].clave_metropoli.nunique() == 92, "Geografía",
          "Metrópolis de México 2020: 92 metrópolis y 421 municipios (345 en zona metropolitana, 22 metrópoli municipal, 54 en zona conurbada)")
    p = {k: {x for v in g.paises_frontera for x in v.split("; ") if x} for k, g in ref.groupby(ref.clave_geo // 1000)}
    q = {int(x.cve_ent): {y for y in x.paises_frontera.split("; ") if y} for x in est.itertuples()}
    norte = int((ref.paises_frontera == "Estados Unidos").sum())
    sur = int((ref.paises_frontera != "").sum()) - norte
    malos = [ENTIDADES[k][0] for k in q if p.get(k, set()) != q[k]]
    R_.ok(not malos and (norte, sur) == (38, 23), "Geografía", f"Frontera: {norte} municipios al norte y {sur} al sur; cada estado colinda con los "
          "mismos países que sus municipios", ", ".join(malos))
    rev = m[m.revisar]
    R_.ok(rev.empty, "Geografía", "Todos los municipios están clasificados (metrópoli y frontera)" if rev.empty else
          f"{len(rev)} municipios nuevos por rellenar a mano en {NUEVOS.name} (en rojo en el libro)",
          ", ".join(f"{r.municipio} ({int(r.clave_geo):05d})" for r in rev.itertuples()), "ALERTA")
    quitados = ref[~ref.clave_geo.isin(m.clave_geo)]
    R_.ok(quitados.empty, "Geografía", "Ningún municipio de la referencia desapareció del catálogo de INEGI",
          ", ".join(f"{r.nombre_oficial} ({r.clave_geo:05d})" for r in quitados.itertuples()), "ALERTA")


def validar_localai(xlsx: Path, info: dict, filas: list[int] | None = None) -> Reporte:
    cfg = load_config()
    A = cfg["anios"]
    pob_y, pib_y, (t0, t1) = A["poblacion"], A["pib"], A["tmac_poblacion"]
    YL = cfg["nacional"]["anios_local"]
    C = info["cols"]
    R_ = Reporte()
    mun = municipios()
    _claves(R_, mun)
    R, libro, recalculadas = _recalc_localai(xlsx, R_, filas)
    R_.add("OK", "Recálculo", f"{len(recalculadas):,} municipios recalculados con `formulas` ({len(R):,} celdas): los "
           f"{int(mun.calificado.sum())} calificados y {len(recalculadas) - int(mun.calificado.sum()):,} más")
    errs = [f"{h}!{c}={v}" for (h, c), v in R.items() if isinstance(v, str) and v.startswith("#")]
    R_.ok(not errs, "Recálculo", "Ninguna fórmula da error (#N/A, #DIV/0!, #REF!, #VALUE!)", ", ".join(errs[:10]))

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
    gm, ge, GE, cg = load("geo_mun.csv").set_index("clave_geo").superficie_km2, load("geo_ent.csv").set_index("cve_ent").superficie_km2, "Geografía y Turismo", C["geo"]
    exp: dict = {}
    G = dict(list(tc_.groupby(["clave", "anio"])))
    for i, m in enumerate(mun.itertuples()):
        r, c, e = 2 + i, int(m.clave_geo), int(m.cve_ent)
        sh = V.get(c, np.nan) / VE[e]
        hay = np.nan if pd.isna(sh) or sh == 0 else 1       # sin VACB (o en cero) no hay crecimiento ni TMAC
        exp[(S, f"{L(C['tmac_pob'])}{r}")] = ((P.get((c, t1), np.nan) / P.get((c, t0), np.nan)) ** (1 / (t1 - t0)) - 1) * 100
        for y in pib_y:
            exp[(S, f"{L(C['pib'][y])}{r}")] = sh * PN_[(e, y)]
        for y in pib_y[1:]:
            exp[(S, f"{L(C['cr'][y])}{r}")] = hay * (PR[(e, y)] / PR[(e, y - 1)] - 1) * 100
        exp[(S, f"{L(C['tmac'])}{r}")] = hay * ((PR[(e, pib_y[-1])] / PR[(e, pib_y[0])]) ** (1 / (pib_y[-1] - pib_y[0])) - 1) * 100
        exp[(GE, f"{L(cg['pct'])}{r}")] = gm[c] / ge[e]
        for y in cg["ocu"]:
            g = G.get((c, y), ())
            exp[(GE, f"{L(cg['lleg'][y])}{r}")] = g.llegada_turistas.sum() if len(g) else None
            exp[(GE, f"{L(cg['ocu'][y])}{r}")] = g.cuartos_ocupados.sum() / g.cuartos_disponibles.sum() if len(g) else None
        exp[(E, f"{L(C['eS'])}{r}")] = sh
        exp[(E, f"{L(C['eU'])}{r}")] = UE.get(c, np.nan) / UEE[e]
        for y in YL:
            exp[(S, f"{L(C['pc'][y])}{r}")] = sh * PN_[(e, y)] * 1e6 / P.get((c, y), np.nan)
            g = G.get((c, y), ())
            exp[(E, f"{L(C['eL'][y])}{r}")] = g.llegada_turistas.sum() if len(g) else None
            exp[(E, f"{L(C['eO'][y])}{r}")] = g.cuartos_ocupados.sum() / g.cuartos_disponibles.sum() if len(g) else None
            exp[(E, f"{L(C['eT'][y])}{r}")] = TC[y]
            usd = sh * PN_[(e, y)] / TC[y]
            exp[(E, f"{L(C['eP'][y])}{r}")] = usd
            rr = RM.get((c, y))
            exp[(E, f"{L(C['eRP'][y])}{r}")] = None if rr is None or pd.isna(rr) or not usd else rr / usd
    n_fila = lambda celda: int(re.sub(r"\D", "", celda))  # noqa: E731
    _cmp(R, R_, "Reproducción", {k: v for k, v in exp.items() if n_fila(k[1]) in recalculadas})
    # Filas no recalculadas: los controles de rango usan el dato capturado del libro y el cálculo en pandas
    for (h, c), v in {**libro, **exp}.items():
        if n_fila(c) not in recalculadas:
            R[(h.upper(), c)] = v

    n = len(mun)
    # Rangos: estrictos en los calificados; en el resto, donde hay municipios muy pequeños, solo los límites lógicos
    k = int(mun.calificado.sum())
    for rows, t, lim in ((range(2, k + 2), "calificados", {"des": (0, 20), "inf": (10, 95), "rp": (0, 0.5), "pc": (10_000, 5_000_000), "tm": (-5, 10)}),
                         (range(k + 2, n + 2), "no calificados", {"des": (0, 100), "inf": (0, 100), "rp": (0, 1), "pc": (0, 5_000_000), "tm": (-10, 15)})):
        for y in YL:
            _rango(R_, R, S, [f"{L(C['des'][y])}{r}" for r in rows], *lim["des"], f"Desocupación {y} (pp), {t}:")
            _rango(R_, R, S, [f"{L(C['inf'][y])}{r}" for r in rows], *lim["inf"], f"Informalidad {y} (pp), {t}:")
            _rango(R_, R, E, [f"{L(C['eO'][y])}{r}" for r in rows], 0, 1, f"Ocupación hotelera {y} (fracción), {t}:")
            _rango(R_, R, E, [f"{L(C['eRP'][y])}{r}" for r in rows], *lim["rp"], f"Remesas/PIBM {y} (fracción), {t}:")
            _rango(R_, R, S, [f"{L(C['pc'][y])}{r}" for r in rows], *lim["pc"], f"PIBM per cápita {y} (MXN), {t}:")
        _rango(R_, R, S, [f"{L(C['tmac_pob'])}{r}" for r in rows], *lim["tm"], f"TMAC población (pp), {t}:")
        _rango(R_, R, E, [f"{L(C['eS'])}{r}" for r in rows], 0, 1, f"VACB municipal / estatal, {t}:")
        _rango(R_, R, S, [f"{L(C['pobreza'])}{r}" for r in rows], 0, 100, f"Pobreza 2020 (pp), {t}:")
    for y in cg["ocu"]:
        _rango(R_, R, GE, [f"{L(cg['ocu'][y])}{r}" for r in range(2, n + 2)], 0, 1, f"Ocupación hotelera {y} (fracción), Geografía y Turismo:")
    _geografia(R_, mun)
    _cobertura(R_, mun)
    _sumas_mun(R_)
    _turismo(R_)
    _imss(R_, xlsx, mun)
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
    _fuentes(R_, ["catalogo_mun.csv", "pob_mun.csv", "pibe_ent.csv", "ce_mun.csv", "ce_ent.csv", "ilmm_mun.csv", "marg_pobreza_mun.csv",
                  "remesas.csv", "tipo_cambio.csv", "turismo.csv", "rezago_social.csv", "eic2025.csv", "imss_mun.csv", "geo_mun.csv", "geo_ent.csv"])
    _rezago_eic(R_, R, C["re"], [int(c) for c in mun.clave_geo], "mun", recalculadas)
    R_.valores = R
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
def _entidades(R_: Reporte, xlsx: Path):
    """Cada pestaña de RegionAI trae el Nacional y todas las entidades del catálogo de INEGI, una vez y con su clave."""
    from .build_nacional import HOJA_GEO_ENT, HOJA_ITAEE, HOJA_RE

    cat = catalogo_entidades()
    corto = {k: ("estado de mexico" if k == 15 else _norm(v)) for k, v in cat.items()}      # INEGI: 'México'
    wb = load_workbook(xlsx, read_only=True)
    malos = []
    for h in ("Sociodemográficas", "Económicas", HOJA_ITAEE, HOJA_RE, HOJA_GEO_ENT):
        filas = [(int(a), b) for a, b in wb[h].iter_rows(min_row=2, max_row=len(cat) + 2, max_col=2, values_only=True)
                 if str(a or "").strip().isdigit()]
        if sorted(a for a, _ in filas) != [0, *sorted(cat)]:
            malos.append(f"{h}: claves {sorted(a for a, _ in filas)}")
        # la base usa el nombre corto (Coahuila) y INEGI el largo (Coahuila de Zaragoza)
        malos += [f"{h}: {a:02d} {b} vs {cat[a]}" for a, b in filas if a in cat and not corto[a].startswith(_norm(b))]
    R_.ok(not malos, "Claves", f"Las {len(cat)} entidades federativas del catálogo de INEGI y el Nacional están en las 5 pestañas "
          "de datos, con su clave y nombre", "; ".join(malos))


def _itaee(R_: Reporte, R, col: dict, PR):
    """Cada crecimiento del libro (fórmula sobre los índices) contra la variación que publica INEGI, y contraste con el PIBE."""
    d = load("itaee_ent.csv")
    if d is None:
        R_.add("FALLA", "ITAEE", "No hay datos del ITAEE", "La descarga no terminó; vuelve a correr actualizar.py")
        return
    V = d.set_index(["cve_ent", "anio", "periodo"]).var_publicada
    exp, dif = {}, []
    for e in range(33):
        for k, c in col.items():
            if k[0] in ("ca", "ct", "cp"):
                per = {"ca": "A", "ct": k[-1], "cp": None}[k[0]]
                if k[0] == "cp":
                    n = d[(d.cve_ent == e) & (d.anio == k[1]) & d.periodo.str.startswith("T")].periodo.nunique()
                    per = {1: "T1", 2: "6M", 3: "9M"}[n]
                exp[("ITAEE", f"{L(c)}{e + 2}")] = V[(e, k[1], per)]
                if k[0] == "ca":
                    dif.append((abs(V[(e, k[1], "A")] - (PR[(e, k[1])] / PR[(e, k[1] - 1)] - 1) * 100), k[1], ENTIDADES[e][0]))
    malos = [f"{c}: {_v(R, 'ITAEE', c)} vs {v}" for (_, c), v in exp.items() if _v(R, "ITAEE", c) is None or abs(float(_v(R, "ITAEE", c)) - v) > 1e-6]
    R_.ok(not malos, "ITAEE", f"Los {len(exp):,} crecimientos del libro = variación anual publicada por INEGI", "; ".join(malos[:6]))
    t = pd.DataFrame(dif, columns=["d", "anio", "ent"])
    g = t[t.d > 1]
    R_.ok(g.empty, "ITAEE", f"Crecimiento anual del ITAEE y del PIBE difieren 1 punto o menos en {len(t) - len(g)} de {len(t)} casos",
          "; ".join(f"{r.ent} {r.anio}: {r.d:.1f}" for r in g.sort_values("d", ascending=False).head(12).itertuples()), "ALERTA")


def validar_regionai(xlsx: Path, info: dict) -> Reporte:
    cfg = load_config()
    Y = cfg["nacional"]["anios_regionai"]
    C = info["cols"]
    R_ = Reporte()
    _entidades(R_, xlsx)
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
    gg, GE, cg = load("geo_ent.csv").set_index("cve_ent"), "Geografía", C["geo"]
    for e in range(33):
        exp[(GE, f"{L(cg['pct'])}{e + 2}")] = gg.superficie_km2[e] / gg.superficie_km2[0] * 100
    exp[(GE, f"{L(cg['mun'])}2")] = gg.municipios.drop(0).sum()
    _cmp(R, R_, "Reproducción", exp)
    malos = [ENTIDADES[e][0] for e in range(1, 33) if (_v(R, GE, f"{L(cg['franja'])}{e + 2}") == "Sí") != isinstance(gg.paises[e], str)]
    R_.ok(not malos, "Geografía", "Franja Fronteriza dice Sí justo en los estados que colindan con otro país (10)", ", ".join(malos))
    _geografia(R_, municipios())
    _itaee(R_, R, C["it"], PR)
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
    _fuentes(R_, ["pob_ent.csv", "pibe_ent.csv", "itaee_ent.csv", "desocupacion_ent.csv", "pobreza_ent.csv", "remesas.csv",
                  "turismo.csv", "exportaciones_ent.csv", "tipo_cambio.csv", "ied_ent.csv", "ied_original_ent.csv", "ied_componentes.csv", "informalidad_ent.csv",
                  "rezago_social.csv", "eic2025.csv", "geo_ent.csv"])
    _rezago_eic(R_, R, C["re"], list(range(33)), "ent")
    R_.valores = R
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
        guardar_resultados(x, R_.valores)
        res[nombre] = (p, R_)
    return res
