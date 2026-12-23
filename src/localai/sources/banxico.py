"""Banxico SIE API: tipo de cambio FIX y remesas por municipio (cuadro CE166).

Documentación de la API: https://www.banxico.org.mx/SieAPIRest/  (token en el encabezado Bmx-Token).
"""
from __future__ import annotations

import json

import pandas as pd

from ..common import download, load_config, save_lineage, save_processed, token


def _serie(id_serie: str, ini: str, fin: str, nombre: str) -> list[dict]:
    cfg = load_config()
    url = f"{cfg['fuentes']['banxico_api_base']}/series/{id_serie}/datos/{ini}/{fin}"
    p = download(url, f"banxico/{nombre}.json", "Banxico SIE API",
                 headers={"Bmx-Token": token("BANXICO_TOKEN"), "Accept": "application/json"},
                 nota=f"serie {id_serie} {ini}..{fin}")
    data = json.loads(p.read_text(encoding="utf-8"))
    return data["bmx"]["series"][0]["datos"]


def tipo_cambio() -> pd.DataFrame:
    """Promedio anual del FIX (SF43718) = media simple de las observaciones diarias publicadas en el año.

    Fuente verificada el 2026-12-07 con el endpoint de metadatos del SIE (crudo banxico/SF43718_metadatos.json):
    SF43718 = "Tipo de cambio Pesos por dólar E.U.A. Tipo de cambio para solventar obligaciones denominadas en moneda
    extranjera Fecha de determinación (FIX)", periodicidad diaria, unidad Pesos por Dólar, no versionada.
    Datos: {banxico_api_base}/series/SF43718/datos/{año}-01-01/{año}-12-31 (crudo banxico/SF43718_{año}.json, ruta
    JSON bmx.series[0].datos[*].dato). Se excluyen observaciones "N/E". Contraste 2024: 18.3263 (CEFP).
    """
    cfg = load_config()
    serie = cfg["fuentes"]["banxico_fix_serie"]
    rows, lin = [], []
    for anio in sorted({2024, cfg["anios"]["ultimo"]}):
        datos = _serie(serie, f"{anio}-01-01", f"{anio}-12-31", f"{serie}_{anio}")
        obs = [d for d in datos if d["dato"] not in ("N/E", "")]
        vals = [float(d["dato"].replace(",", "")) for d in obs]
        if len(vals) < 240:
            raise ValueError(f"FIX {anio}: solo {len(vals)} observaciones; año incompleto")
        rows.append({"anio": anio, "fix_promedio": sum(vals) / len(vals)})
        lin.append({"columna": "fix_promedio", "clave_geo": None, "anio": anio,
                    "archivo_crudo": f"banxico/{serie}_{anio}.json",
                    "ubicacion": f"bmx.series[0].datos: media simple de {len(vals)} observaciones diarias "
                                 f"del {obs[0]['fecha']} al {obs[-1]['fecha']} ({len(datos) - len(obs)} N/E excluidas)"})
    df = pd.DataFrame(rows)
    save_processed(df, "tipo_cambio.csv")
    save_lineage("tipo_cambio.csv", lin)
    return df


CE166_URL = ("https://www.banxico.org.mx/SieInternet/consultarDirectorioInternetAction.do"
             "?accion=consultarCuadro&idCuadro=CE166&locale=es")
TRIMESTRES = ("01/01", "01/04", "01/07", "01/10")   # fechas con que el SIE identifica Ene-Mar ... Oct-Dic


def _api(ruta: str, nombre: str, nota: str) -> list[dict]:
    """GET al SIE (token en el encabezado, nunca en la URL) y devuelve bmx.series."""
    cfg = load_config()
    p = download(f"{cfg['fuentes']['banxico_api_base']}/series/{ruta}", f"banxico/{nombre}.json", "Banxico SIE API",
                 headers={"Bmx-Token": token("BANXICO_TOKEN"), "Accept": "application/json"}, nota=nota)
    return json.loads(p.read_text(encoding="utf-8"))["bmx"]["series"]


def _nodos_ce166(estado: str) -> list[tuple[str, str, str]]:
    """(nodo, idSerie, nombre) de la serie estatal y sus municipios, leídos del HTML del cuadro CE166."""
    import html
    import re

    p = download(CE166_URL, "banxico/CE166_cuadro.html", "Banxico SIE, cuadro CE166",
                 nota="Ingresos por remesas, distribución por municipio (HTML del cuadro; índice de series)")
    t = p.read_text(encoding="utf-8", errors="replace")
    inicios = [(m.group(1), m.start()) for m in re.finditer(r'<tr id="(nodo_[\d_]+)"', t)]
    out = []
    for i, (nodo, ini) in enumerate(inicios):
        if nodo != estado and not nodo.startswith(estado + "_"):
            continue
        fila = t[ini:inicios[i + 1][1] if i + 1 < len(inicios) else len(t)]
        sid = re.search(r"h\('(SE\d+)'", fila)
        nom = re.search(r"Mostrar metadatos de la serie\s+(.*?)</span>", fila, re.S)
        if not sid or not nom:
            raise ValueError(f"CE166: no se pudo leer la serie o el nombre del renglón {nodo}")
        out.append((nodo, sid.group(1), html.unescape(nom.group(1)).strip()))
    return out


def remesas() -> pd.DataFrame:
    """Remesas 2025 por municipio = suma de los 4 trimestres de 2025, en millones de dólares -> remesas.csv.

    Fuente verificada el 2026-12-07: Banxico SIE, cuadro CE166 "Ingresos por remesas, distribución por municipio"
    (Sector externo > Balanza de pagos > Remesas), trimestral, flujos, millones de dólares, cifras preliminares
    sujetas a revisión; municipios desde Ene-Mar 2013 hasta Jul-Sep 2026 al momento de la descarga.
    1) Índice de series: HTML del cuadro (CE166_URL, crudo banxico/CE166_cuadro.html). El Estado de México es el
       renglón nodo_1_10 = SE29680 ("Ingresos por Remesas Familiares Estado de México" según el endpoint de
       metadatos, crudo banxico/CE166_estados_metadatos_2.json) y sus municipios son los renglones nodo_1_10_0 ...
       nodo_1_10_125 = SE41517 ... SE41642 (125 municipios + "No identificado").
    2) Metadatos de cada serie por el API (crudos banxico/CE166_mex_metadatos_N.json, lotes de 10 porque el SIE
       responde 413 con más): se exige periodicidad Trimestral, unidad "Millones de Dólares" y título
       "Ingresos por Remesas Distribución por Municipio México <nombre del renglón del HTML>".
    3) Nombre Banxico -> clave INEGI con pendientes.empatar_nombre() contra el catálogo CONAPO/INEGI (único empate
       no exacto: "Acambay" -> 15001 "Acambay de Ruíz Castañeda"); luego _validar_nombres() contra config.yaml.
    4) Datos 2025-01-01..2025-12-31 por el API (crudos banxico/CE166_mex_2025_N.json, ruta bmx.series[k].datos).
       Si a un municipio le falta un trimestre o viene "N/E", su celda queda vacía y se reporta (no se completa).
    Contraste: suma de los 125 municipios + "No identificado" contra la serie estatal SE29680 de 2025
    (crudo banxico/SE29680_2025.json); diferencia máxima tolerancias.suma_municipios_vs_estado_pct.
    """
    from .pendientes import _validar_nombres, catalogo_municipios, empatar_nombre

    cfg = load_config()
    anio = cfg["anios"]["ultimo"]
    nodos = _nodos_ce166("nodo_1_10")
    est, muns = nodos[0], nodos[1:]
    if est[0] != "nodo_1_10" or est[2] != "México" or len(muns) != 126 or muns[-1][2] != "No identificado":
        raise ValueError(f"CE166: estructura inesperada del Estado de México: {est}, {len(muns)} hijos")

    ids = [sid for _, sid, _ in muns]
    lotes = [ids[i:i + 10] for i in range(0, len(ids), 10)]
    meta = {}
    for n, lote in enumerate(lotes, 1):
        for s_ in _api(",".join(lote), f"CE166_mex_metadatos_{n}", f"metadatos CE166 Estado de México, lote {n}"):
            meta[s_["idSerie"]] = s_
    from .pendientes import _norm
    for _, sid, nom in muns:
        m = meta.get(sid)
        if (not m or m["periodicidad"] != "Trimestral" or m["unidad"] != "Millones de Dólares"
                or not _norm(m["titulo"]).startswith("ingresos por remesas distribucion por municipio mexico ")
                or not _norm(m["titulo"]).endswith(" " + _norm(nom))):
            raise ValueError(f"CE166 {sid} ({nom}): metadatos inesperados {m}")

    cat = catalogo_municipios()
    clave_de = {}
    for _, sid, nom in muns[:-1]:
        k = empatar_nombre(nom, cat)
        if k is None or k in clave_de.values():
            raise ValueError(f"CE166 {sid}: no hay empate único para {nom!r}")
        clave_de[sid] = k
    if len(clave_de) != 125:
        raise ValueError(f"CE166: se empataron {len(clave_de)} municipios, se esperaban 125")
    _validar_nombres("Banxico CE166", {clave_de[sid]: nom for _, sid, nom in muns[:-1]})

    fechas = [f"{d}/{anio}" for d in TRIMESTRES]
    datos, ubic = {}, {}
    for n, lote in enumerate(lotes, 1):
        crudo = f"CE166_mex_{anio}_{n}"
        for k, s_ in enumerate(_api(f"{','.join(lote)}/datos/{anio}-01-01/{anio}-12-31", crudo,
                                    f"datos CE166 Estado de México {anio}, lote {n}")):
            datos[s_["idSerie"]] = {d["fecha"]: d["dato"] for d in s_.get("datos", [])}
            ubic[s_["idSerie"]] = (f"banxico/{crudo}.json", k)

    def suma(obs: dict) -> tuple[float | None, str]:
        vals = [obs.get(f) for f in fechas]
        if any(v in (None, "", "N/E") for v in vals):
            return None, f"faltan trimestres: {dict(zip(fechas, vals))}"
        return sum(float(v.replace(",", "")) for v in vals), " + ".join(vals)

    rows, lin, faltan, total = [], [], [], 0.0
    for _, sid, nom in muns:
        val, det = suma(datos.get(sid, {}))
        if sid == muns[-1][1]:
            no_ident = val
            continue
        clave = clave_de[sid]
        if val is None:
            faltan.append(f"{clave} {nom}: {det}")
        else:
            total += val
        rows.append({"clave_geo": clave, "remesas_usd_mill": val})
        crudo, k = ubic[sid]
        lin.append({"columna": "remesas_usd_mill", "clave_geo": clave, "anio": anio, "archivo_crudo": crudo,
                    "ubicacion": f"bmx.series[{k}] (idSerie={sid}, '{nom}'): suma de datos con fecha "
                                 f"{', '.join(fechas)} = {det}"})

    edo, _ = suma({d["fecha"]: d["dato"] for d in _serie(est[1], f"{anio}-01-01", f"{anio}-12-31", f"{est[1]}_{anio}")})
    if edo is None or no_ident is None:
        raise ValueError(f"CE166: serie estatal o 'No identificado' sin los 4 trimestres de {anio}")
    dif = (total + no_ident - edo) / edo * 100
    print(f"  remesas {anio}: 125 municipios {total:,.1f} + no identificado {no_ident:,.1f} vs estado {est[1]} "
          f"{edo:,.1f} USD mill. (dif. {dif:+.3f} %)")
    if abs(dif) > cfg["tolerancias"]["suma_municipios_vs_estado_pct"]:
        raise ValueError(f"CE166: la suma municipal difiere {dif:+.3f} % de la serie estatal")
    if faltan:
        print("  FALTANTES (celda vacía, no se completa):", "; ".join(faltan))
    df = pd.DataFrame(rows).sort_values("clave_geo")
    save_processed(df, "remesas.csv")
    save_lineage("remesas.csv", lin)
    return df
