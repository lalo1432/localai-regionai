"""Validación rigurosa: recalcula el Excel con un motor independiente, lo compara con un cálculo en pandas,
revisa rangos, sumas estatales, contrastes publicados, back-test contra la base actual y arma la muestra de auditoría.

Niveles: OK, ALERTA (requiere explicación escrita), FALLA (bloquea la entrega).
"""
from __future__ import annotations

import re
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from .common import INPUT, MANIFEST, OPCIONALES, PROCESSED, SCHEMAS, load_config, load_processed, municipios

warnings.filterwarnings("ignore", category=SyntaxWarning)
COLOR = {"OK": "C6EFCE", "ALERTA": "FFEB9C", "FALLA": "FFC7CE"}


class Reporte:
    def __init__(self):
        self.rows: list[dict] = []

    def add(self, nivel: str, grupo: str, check: str, detalle: str = ""):
        self.rows.append({"nivel": nivel, "grupo": grupo, "check": check, "detalle": detalle})

    def ok(self, cond: bool, grupo: str, check: str, detalle: str = "", nivel_falla: str = "FALLA"):
        self.add("OK" if cond else nivel_falla, grupo, check, detalle)

    @property
    def fallas(self) -> int:
        return sum(r["nivel"] == "FALLA" for r in self.rows)


def _recalc(path: Path) -> dict[tuple[str, str], object]:
    """Recalcula con la librería `formulas` (motor distinto de Excel y de openpyxl)."""
    import formulas

    sol = formulas.ExcelModel().loads(str(path)).finish().calculate()
    out = {}
    for k, v in sol.items():
        m = re.match(r"'\[[^\]]+\](.+)'!([A-Z]+\d+)$", k)
        if m:
            val = v.value[0, 0] if hasattr(v, "value") else v
            if isinstance(val, np.generic):
                val = val.item()
            out[(m.group(1).upper(), m.group(2))] = val
    return out


def _num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def _close(a, b, tol):
    a, b = _num(a), _num(b)
    if a is None or b is None:
        return False
    return abs(a - b) <= tol * max(1.0, abs(b))


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def validar(xlsx: Path, cols: dict, faltantes: list, demo: bool = False) -> Reporte:
    cfg = load_config()
    A, T = cfg["anios"], cfg["tolerancias"]
    ult, pib_y = A["ultimo"], A["pib"]
    mun = municipios(cfg)
    R = Reporte()
    if demo:
        R.add("ALERTA", "General", "Modo demo", "Datos SINTÉTICOS. Este archivo no se entrega.")

    # 1. Archivos procesados y esquemas
    for name, schema in SCHEMAS.items():
        df = load_processed(name)
        if df is None:
            R.add("ALERTA" if name in OPCIONALES else "FALLA", "Insumos", f"{name} existe", "no encontrado")
            continue
        R.ok(list(df.columns) == schema, "Insumos", f"{name} esquema", ",".join(df.columns))

    # 2. Municipios
    R.ok(mun.clave_geo.is_unique, "Municipios", "Claves únicas")
    R.ok(mun.clave_geo.astype(str).str.startswith(cfg["estado"]["clave"]).all(), "Municipios", "Claves del estado")
    pend = str(cfg["decisiones"].get("municipio_33", "")).upper().startswith("PENDIENTE")
    R.ok(not pend, "Municipios", "Municipio 33 resuelto", f"{len(mun)} municipios en config", "ALERTA")

    # 3. Faltantes en celdas de captura
    R.ok(not faltantes, "Completitud", "Celdas de captura sin dato",
         f"{len(faltantes)} vacías: " + "; ".join(f"{s}!{c} ({l})" for s, c, l in faltantes[:15]))

    pibe = load_processed("pibe.csv")
    ce = load_processed("censo_economico.csv")
    ce_est = load_processed("censo_economico_estatal.csv")
    pob = load_processed("poblacion.csv")
    tc = load_processed("tipo_cambio.csv")
    C = cfg["contrastes"]

    # 4. Censo económico: suma municipal vs total estatal y contraste publicado
    if ce is not None and ce_est is not None:
        n_mun = ce.clave_geo.nunique()
        R.ok(n_mun >= 125, "Censo económico", "Cobertura de municipios", f"{n_mun} municipios (Edomex tiene 125)", "ALERTA")
        for v in ("vacb_2023", "ue_2023"):
            s, t = ce[v].sum(), ce_est[v].iloc[0]
            d = 100 * (s - t) / t
            R.ok(abs(d) <= T["suma_municipios_vs_estado_pct"], "Censo económico", f"Suma municipal {v} = total estatal",
                 f"suma {s:,.2f} vs estatal {t:,.2f} ({d:+.3f} %)")
        if not demo:
            for v, k in (("vacb_2023", "vacb_estatal_2023_mxn_mill"), ("ue_2023", "ue_estatal_2023")):
                t = ce_est[v].iloc[0]
                d = 100 * (t - C[k]) / C[k]
                R.ok(abs(d) <= T["contraste_publicado_pct"], "Contrastes", f"{v} estatal vs comunicado INEGI",
                     f"{t:,.0f} vs {C[k]:,.0f} ({d:+.3f} %)")

    # 5. PIBE: años completos y contrastes
    if pibe is not None:
        R.ok(sorted(pibe.anio.tolist()) == pib_y, "PIBE", "Años completos", str(pibe.anio.tolist()))
        R.ok(pibe[["pibe_corrientes", "pibe_constantes_2018"]].notna().all().all(), "PIBE", "Sin vacíos")
        if not demo:
            v24 = pibe.set_index("anio").loc[2024, "pibe_corrientes"]
            d = 100 * (v24 - C["pibe_corrientes_2024_mxn_mill"]) / C["pibe_corrientes_2024_mxn_mill"]
            R.ok(abs(d) <= T["contraste_publicado_pct"], "Contrastes", "PIBE 2024 corrientes vs reporte 69/25",
                 f"{v24:,.0f} vs {C['pibe_corrientes_2024_mxn_mill']:,.0f} ({d:+.3f} %; diferencias pueden venir de revisión)",
                 "ALERTA")
            r = pibe.set_index("anio")["pibe_constantes_2018"]
            g = 100 * (r.loc[ult] / r.loc[ult - 1] - 1)
            R.ok(abs(g - C["pibe_real_var_2025_pct"]) <= 0.15, "Contrastes", f"Variación real PIBE {ult} vs publicada",
                 f"{g:.2f} % vs {C['pibe_real_var_2025_pct']} %", "ALERTA")

    # 6. Rangos y plausibilidad
    def rango(name, col, lo, hi, grupo):
        df = load_processed(name)
        if df is None or col not in df:
            return
        x = df[col].dropna()
        bad = df.loc[df[col].notna() & ~df[col].between(lo, hi)]
        R.ok(bad.empty, grupo, f"{col} en [{lo}, {hi}]",
             f"{len(bad)} fuera de rango" + (f": {bad.head(5).to_dict('records')}" if len(bad) else f"; min {x.min():.3g}, max {x.max():.3g}"))

    rango("ilmm.csv", "tasa_desocupacion", 0, 30, "Rangos")
    rango("ilmm.csv", "tasa_informalidad", 0, 100, "Rangos")
    rango("pobreza.csv", "pobreza_pct", 0, 100, "Rangos")
    rango("remesas.csv", "remesas_usd_mill", 0, 5_000, "Rangos")
    rango("turismo.csv", "ocupacion_hotelera", 0, 1, "Rangos")
    rango("imss.csv", "salario_promedio", 100, 5_000, "Rangos")
    rango("imss.csv", "puestos", 1, 5_000_000, "Rangos")
    rango("tipo_cambio.csv", "fix_promedio", 10, 30, "Rangos")
    marg = load_processed("marginacion.csv")
    if marg is not None:
        val = {"muy bajo", "bajo", "medio", "alto", "muy alto"}
        bad = marg.loc[~marg.grado_marginacion.str.lower().str.strip().isin(val)]
        R.ok(bad.empty, "Rangos", "Grado de marginación con categorías CONAPO", f"{len(bad)} inválidos")
    if pob is not None:
        p = pob.pivot(index="clave_geo", columns="anio", values="poblacion").sort_index(axis=1)
        ch = p.pct_change(axis=1).abs().max(axis=1) * 100
        R.ok((ch <= 10).all(), "Rangos", "Población: cambio anual ≤ 10 %", f"máx {ch.max():.2f} %", "ALERTA")
    eic = load_processed("poblacion_eic2025.csv")
    if pob is not None and eic is not None:
        m = pob[pob.anio == A["poblacion"][-1]].merge(eic, on="clave_geo")
        d = 100 * (m.poblacion / m.poblacion_eic2025 - 1)
        big = m.loc[d.abs() > T["poblacion_conapo_vs_eic_pct"], "clave_geo"].tolist()
        R.ok(not big, "Contrastes", "CONAPO 2025 vs EIC 2025",
             f"diferencia media {d.mean():+.2f} %, máx {d.abs().max():.2f} %; >{T['poblacion_conapo_vs_eic_pct']} %: {big}", "ALERTA")
    imss = load_processed("imss.csv")
    if imss is not None:
        p = imss.pivot(index="clave_geo", columns="anio", values="puestos").sort_index(axis=1)
        ch = p.pct_change(axis=1).abs()
        sal = imss.pivot(index="clave_geo", columns="anio", values="salario_promedio").sort_index(axis=1)
        R.ok((ch.max(axis=1) <= 0.5).all(), "Rangos", "IMSS: puestos cambian ≤ 50 % anual",
             f"municipios fuera: {ch.index[(ch.max(axis=1) > 0.5)].tolist()}", "ALERTA")
        R.ok((sal.pct_change(axis=1).fillna(0) > -0.15).all().all(), "Rangos", "IMSS: salario no cae más de 15 %", "", "ALERTA")

    # 7. Reproducción independiente de las fórmulas del Excel
    vals = _recalc(xlsx)
    SD, EC = "SOCIODEMOGRÁFICAS", "ECONÓMICAS"
    from openpyxl.utils import get_column_letter as L
    if pibe is not None and ce is not None and ce_est is not None:
        pn = pibe.set_index("anio")["pibe_corrientes"]
        pr = pibe.set_index("anio")["pibe_constantes_2018"]
        share = ce.set_index("clave_geo")["vacb_2023"] / ce_est["vacb_2023"].iloc[0]
        uesh = ce.set_index("clave_geo")["ue_2023"] / ce_est["ue_2023"].iloc[0]
        popw = pob.pivot(index="clave_geo", columns="anio", values="poblacion") if pob is not None else None
        fx = tc.set_index("anio")["fix_promedio"].get(ult) if tc is not None else None
        rem = load_processed("remesas.csv")
        rem = rem.set_index("clave_geo")["remesas_usd_mill"] if rem is not None else pd.Series(dtype=float)
        tol, malos, n = T["reproduccion_excel"], [], 0
        t0, t1 = A["tmac_poblacion"]
        for i, c in enumerate(mun.clave_geo):
            r = 2 + i
            if c not in share.index:
                continue
            s = share[c]
            esp = {(EC, f"E{r}"): s, (EC, f"F{r}"): uesh.get(c)}
            for y in pib_y:
                esp[(SD, f"{L(cols['pib'][y])}{r}")] = s * pn[y]
            for y in pib_y[1:]:
                esp[(SD, f"{L(cols['cr'][y])}{r}")] = (pr[y] / pr[y - 1] - 1) * 100
            esp[(SD, f"{L(cols['tmac'])}{r}")] = ((pr[pib_y[-1]] / pr[pib_y[0]]) ** (1 / (pib_y[-1] - pib_y[0])) - 1) * 100
            if popw is not None and c in popw.index:
                esp[(SD, f"{L(cols['pc'])}{r}")] = s * pn[ult] * 1e6 / popw.loc[c, ult]
                esp[(SD, f"{L(cols['tmac_pob'])}{r}")] = ((popw.loc[c, t1] / popw.loc[c, t0]) ** (1 / (t1 - t0)) - 1) * 100
            if fx:
                usd = s * pn[ult] / fx
                esp[(EC, f"J{r}")] = usd
                if c in rem.index:
                    esp[(EC, f"L{r}")] = rem[c] / usd
            for k, e in esp.items():
                n += 1
                if e is None or not _close(vals.get(k), e, tol):
                    malos.append(f"{k[0]}!{k[1]} excel={vals.get(k)} python={e}")
        R.ok(not malos, "Reproducción", f"Fórmulas del Excel = recálculo independiente ({n} celdas)",
             "; ".join(malos[:10]))
        errores = [f"{k[0]}!{k[1]}={v}" for k, v in vals.items() if isinstance(v, str) and v.startswith("#")]
        R.ok(not errores, "Reproducción", "Sin errores de fórmula (división entre cero, N/A, REF)", "; ".join(errores[:10]))
        cr_set = {round(_num(vals.get((SD, f"{L(cols['cr'][ult])}{2 + i}"))) or 0, 6) for i in range(len(mun))}
        R.add("ALERTA", "Metodología", "Crecimiento real idéntico entre municipios",
              f"Con %VACB fijo todos crecen igual que el estado (valores distintos: {len(cr_set)}). Es consecuencia "
              "del método; documentarlo en la entrega.")

    # 8. Trazabilidad
    if MANIFEST.exists():
        man = pd.read_csv(MANIFEST)
        R.ok(man.sha256.notna().all() and len(man) > 0, "Trazabilidad", "Manifiesto con hash por archivo", f"{len(man)} archivos")
        tok = man.url.astype(str).str.contains(r"token=(?!\*\*\*)", regex=True).any()
        R.ok(not tok, "Trazabilidad", "Sin tokens en el manifiesto")
    else:
        R.ok(demo, "Trazabilidad", "Manifiesto de descargas existe", "data/raw/MANIFEST.csv")
    lin = PROCESSED / "lineage.csv"
    R.ok(lin.exists() or demo, "Trazabilidad", "lineage.csv (origen fila/columna de cada dato)", "", "ALERTA")

    # 9. Back-test contra la base actual
    prev = INPUT / "LocalAI_DB_actual.xlsx"
    if prev.exists():
        backtest(prev, xlsx, vals, R)
    else:
        R.add("ALERTA", "Back-test", "Base actual no disponible", "Coloca input/LocalAI_DB_actual.xlsx para comparar")
    return R


# Encabezados que cambiaron de nombre entre la base actual y la nueva (normalizados con _norm).
# Ejemplo: "tipo de cambio promedio anual 2024 mxn usd": "tipo de cambio promedio anual 2025 mxn usd".
# Solo agrega pares que midan EXACTAMENTE lo mismo; si cambia el año de referencia, no es comparable.
EQUIVALENCIAS: dict[str, str] = {}


def _tabla(ws) -> tuple[int, dict[str, int]]:
    for r in range(1, 15):
        hdr = {_norm(c.value): c.column for c in ws[r] if c.value is not None}
        if "clave geo" in hdr:
            return r, hdr
    return 0, {}


def backtest(prev_path: Path, new_path: Path, vals: dict, R: Reporte) -> None:
    """Compara columnas con el mismo encabezado (normalizado) entre la base actual y la nueva, por Clave_GEO."""
    old = load_workbook(prev_path, data_only=True)
    new = load_workbook(new_path)
    filas = []
    for name in new.sheetnames:
        if name not in old.sheetnames or name in ("Insumos", "Fuentes", "Validaciones"):
            continue
        wo, wn = old[name], new[name]
        ro, ho = _tabla(wo)
        ho = {EQUIVALENCIAS.get(k, k): v for k, v in ho.items()}
        rn, hn = _tabla(wn)
        if not ro or not rn:
            continue
        comunes = [h for h in hn if h in ho and h not in ("clave geo", "municipio", "estado", "ano")]
        key_anio = "ano" in hn and "ano" in ho
        def leer(ws, r0, h, valores=None):
            d = {}
            for row in ws.iter_rows(min_row=r0 + 1):
                cells = {c.column: c for c in row}
                cg = cells.get(h["clave geo"])
                if cg is None or cg.value is None:
                    continue
                k = (int(cg.value), cells[h["ano"]].value if key_anio else None)
                d[k] = {col: (valores.get((name.upper(), cells[h[col]].coordinate))
                              if valores is not None else cells[h[col]].value) for col in comunes if h[col] in cells}
            return d
        do, dn = leer(wo, ro, ho), leer(wn, rn, hn, vals)
        for k, rowv in dn.items():
            if k not in do:
                continue
            for col, v in rowv.items():
                a, b = _num(do[k].get(col)), _num(v)
                if a is None or b is None or a == 0:
                    continue
                filas.append({"pestaña": name, "clave_geo": k[0], "anio": k[1], "columna": col,
                              "actual": a, "nueva": b, "dif_pct": 100 * (b - a) / abs(a)})
    if not filas:
        R.add("ALERTA", "Back-test", "Sin columnas comparables", "Revisar nombres de encabezados")
        return
    df = pd.DataFrame(filas)
    out = new_path.parent / "backtest_detalle.csv"
    df.to_csv(out, index=False)
    res = df.groupby(["pestaña", "columna"]).dif_pct.agg(lambda s: s.abs().max()).sort_values(ascending=False)
    for (p, col), mx in res.items():
        R.add("OK" if mx <= 0.5 else "ALERTA", "Back-test", f"{p} · {col}", f"dif. máx. {mx:.2f} % (detalle en {out.name})")


def muestra_auditoria(xlsx: Path, n: int = 10, seed: int = 2025) -> pd.DataFrame:
    """Celdas de captura al azar (semilla fija) con su origen en el crudo, para verificación manual."""
    cap = xlsx.parent / "capturas.csv"
    if not cap.exists():
        return pd.DataFrame()
    df = pd.read_csv(cap)
    df = df[df.valor.notna()]
    if df.empty:
        return df
    df = df.sample(n=min(n, len(df)), random_state=seed)
    lin = PROCESSED / "lineage.csv"
    if lin.exists():
        l = pd.read_csv(lin)
        df = df.merge(l, how="left", on=["archivo_procesado", "columna", "clave_geo", "anio"])
    else:
        df["archivo_crudo"], df["ubicacion"] = "PENDIENTE: lineage.csv", ""
    return df[["pestaña", "celda", "clave_geo", "anio", "etiqueta", "valor", "archivo_crudo", "ubicacion"]]


def escribir(xlsx: Path, R: Reporte, audit: pd.DataFrame, demo: bool) -> Path:
    wb = load_workbook(xlsx)
    ws = wb["Validaciones"]
    ws.delete_rows(1, ws.max_row)
    ws.append(["Nivel", "Grupo", "Check", "Detalle"])
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True)
    for r in R.rows:
        ws.append([r["nivel"], r["grupo"], r["check"], r["detalle"]])
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=COLOR[r["nivel"]])
    ws.append([])
    ws.append(["Muestra de auditoría (verificar a mano contra el crudo)"])
    if not audit.empty:
        ws.append(list(audit.columns))
        for row in audit.itertuples(index=False):
            ws.append(list(row))
    for col, w in zip("ABCD", [10, 18, 48, 110]):
        ws.column_dimensions[col].width = w
    wb.save(xlsx)

    resumen = pd.DataFrame(R.rows).nivel.value_counts().to_dict()
    md = [f"# Validación LocalAI_DB Estado de México {'(DEMO, datos sintéticos)' if demo else ''}",
          f"Generado: {datetime.now():%Y-%m-%d %H:%M}  ·  Archivo: `{xlsx.name}`",
          f"Resumen: {resumen}", "",
          "**Regla de entrega:** cero FALLAS; cada ALERTA lleva explicación escrita debajo antes de enviar a revisión.", "",
          "| Nivel | Grupo | Check | Detalle |", "|---|---|---|---|"]
    md += [f"| {r['nivel']} | {r['grupo']} | {r['check']} | {str(r['detalle']).replace('|', '/')} |" for r in R.rows]
    md += ["", "## Muestra de auditoría", ""]
    md += [audit.to_markdown(index=False) if not audit.empty else "(sin celdas de captura)"]
    md += ["", "## Explicación de alertas", "", "_(Completar una por una.)_"]
    p = xlsx.parent / "VALIDACION.md"
    p.write_text("\n".join(md), encoding="utf-8")
    return p
