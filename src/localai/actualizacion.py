"""Revisión de novedades y actualización automática de LocalAI_DB y RegionAI_DB.

Dos pasos:
  1. revisar(): barato (segundos a un par de minutos). Descubre ediciones nuevas por nombre de archivo
     (localai.ediciones) y vuelve a pedir los crudos de URL fija que cambian sin cambiar de nombre (APIs de Banxico e
     INEGI, tabulados del PIBE y del ITAEE, ETEF). common.download(overwrite=True) compara SHA256: si el contenido es igual no
     guarda nada; si cambió, guarda una versión nueva `nombre__AAAAMMDD.ext` y la registra en MANIFEST.csv.
  2. Si hubo novedades (o se fuerza): reprocesa todas las fuentes, rearma los dos libros y los valida. Los libros
     anteriores se copian a output/historico/ antes de sobrescribirlos.
Al final, si publicar.txt indica dónde, copia los libros validados a sus rutas fijas (localai.publicar).
Todo queda en data/bitacora_actualizacion.csv y en la pestaña 'Actualización' de cada libro.

Del IMSS se busca el archivo de diciembre que falte; los ya descargados no se vuelven a pedir (50 MB cada uno).
Los crudos estáticos (CONAPO, Censos Económicos 2024, IMM 2020, CONEVAL 2020, EIC 2025, catálogo CE166) no se vuelven a pedir:
su siguiente edición tiene otro nombre o requiere decisión metodológica (p. ej. Censos 2029).
"""
from __future__ import annotations

import csv
import os
import re
import shutil
import traceback
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import common, ediciones, geografia, publicar
from .common import MANIFEST, OUTPUT, ROOT, base_name, load_config, token

BITACORA = ROOT / "data" / "bitacora_actualizacion.csv"

# Fuentes de nacional.py en orden de proceso (mismo orden que run_nacional.py).
FUENTES = ["catalogo_mun", "pob_ent", "pob_mun", "pibe_ent", "itaee_ent", "ce_mun", "ilmm_mun", "marg_pobreza_mun", "fix", "remesas", "turismo", "geografia",
           "desocupacion_ent", "exportaciones_ent", "pobreza_ent", "ied_ent", "ied_original_ent", "ied_componentes",
           "informalidad_ent", "rezago_social", "eic2025", "imss_mun"]

# Crudos de URL fija que se vuelven a pedir en cada revisión (comparando SHA256).
REFRESCABLES = [
    (r"^banxico/.*\.json$", "Banxico SIE (API)"),
    (r"^inegi/BISE_.*\.json$", "INEGI Banco de Indicadores (API)"),
    (r"^inegi/tabulados_PIBE\.zip$", "INEGI PIBE (tabulados)"),
    (r"^inegi/tabulados_ITAEE\.zip$", "INEGI ITAEE (tabulados)"),
    (r"^inegi/conjunto_de_datos_eef_csv\.zip$", "INEGI Exportaciones por entidad (ETEF)"),
    (r"^inegi/rs_2025\.xlsx$", "INEGI Rezago Social 2025"),
    (r"^inegi/catalogo_(municipios_\d\d|entidades)\.json$", "INEGI Catálogo Único de Claves (municipios y entidades)"),
]


def _bitacora(filas: list[dict]) -> None:
    BITACORA.parent.mkdir(parents=True, exist_ok=True)
    nuevo = not BITACORA.exists()
    with open(BITACORA, "a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["fecha", "tipo", "fuente", "detalle"])
        if nuevo:
            w.writeheader()
        for r in filas:
            w.writerow({"fecha": datetime.now().isoformat(timespec="seconds"), **r})


def _usados() -> set[str]:
    """Nombres base de los crudos que cita el lineage de los libros nacionales."""
    p = common.PROCESSED / "nacional" / "lineage.csv"
    if not p.exists():
        return set()
    out = set()
    for x in pd.read_csv(p, usecols=["archivo_crudo"]).archivo_crudo.dropna().unique():
        out.update(base_name(s.strip()) for s in str(x).split(" + "))
    return out


def _url_real(url: str) -> tuple[str, dict]:
    """La URL del manifiesto viene enmascarada: se repone el token (INEGI en la ruta; Banxico en el encabezado)."""
    if "inegi.org.mx/app/api/indicadores" in url:
        return url.replace("/***?", f"/{token('INEGI_TOKEN')}?"), {}
    if "banxico.org.mx/SieAPIRest" in url:
        return url, {"Bmx-Token": token("BANXICO_TOKEN"), "Accept": "application/json"}
    return url, {}


def refrescar(avance=print, hilos: int = 6) -> tuple[list[dict], list[str]]:
    """Vuelve a pedir los crudos refrescables que usan los libros (descargas en paralelo, guardado en serie).
    Devuelve (versiones nuevas, errores)."""
    from concurrent.futures import ThreadPoolExecutor

    if not MANIFEST.exists():       # primera corrida: todavía no hay nada que comparar, todo se descarga al procesar
        return [], []
    man = pd.read_csv(MANIFEST, dtype=str)
    man["base"] = man.archivo.map(base_name)
    usados = _usados()
    antes = len(common.NUEVAS)
    errores = []
    grupos = [(b, g.iloc[-1]) for b, g in man.groupby("base", sort=True)
              if any(re.search(p, b) for p, _ in REFRESCABLES) and (not usados or b in usados)]

    def bajar(item):
        b, ult = item
        url, hdr = _url_real(ult.url)
        try:
            return b, ult, url, hdr, common.fetch(url, hdr), None
        except Exception as e:
            return b, ult, url, hdr, None, common._mask(str(e))

    with ThreadPoolExecutor(hilos) as ex:
        for i, (b, ult, url, hdr, contenido, err) in enumerate(ex.map(bajar, grupos), 1):
            if err:
                errores.append(f"{b}: {err}")
            else:
                try:
                    common.download(url, b, ult.fuente, headers=hdr, overwrite=True, contenido=contenido,
                                    nota=str(ult.nota if pd.notna(ult.nota) else ""))
                except Exception as e:
                    errores.append(f"{b}: {common._mask(str(e))}")
            if i % 25 == 0 or i == len(grupos):
                avance(f"   revisados {i}/{len(grupos)} archivos de URL fija")
    return common.NUEVAS[antes:], errores


def _pibe_ultimo_anio() -> int | None:
    import io
    import zipfile

    from openpyxl import load_workbook

    p = common.ultima_version("inegi/tabulados_PIBE.zip")
    if p is None:
        return None
    ws = load_workbook(io.BytesIO(zipfile.ZipFile(p).read("PIBE_2.xlsx")), read_only=True, data_only=True)["Tabulado"]
    fila5 = next(ws.iter_rows(min_row=5, max_row=5, values_only=True))
    anios = [int(str(v).rstrip("RP")) for v in fila5 if str(v or "").rstrip("RP").isdigit()]
    return max(anios) if anios else None


def revisar(avance=print) -> dict:
    """Paso 1. Devuelve {'novedades': [...], 'errores': [...], 'anio_nuevo': int|None}."""
    cfg = load_config()["nacional"]
    res = {"novedades": [], "errores": [], "anio_nuevo": None}
    avance("1/3 Buscando ediciones nuevas (SE, ENOE, ILMM, DataTur, IMSS, pobreza)...")
    d, nov, err = ediciones.descubrir(cfg["anios_local"])
    ediciones.guardar(d)
    res["novedades"] += nov
    res["errores"] += err
    avance("2/3 Comparando los archivos de URL fija y las APIs de Banxico e INEGI...")
    nuevas, err = refrescar(avance)
    res["errores"] += err
    res["novedades"] += [f"Versión nueva de {n['archivo']} ({n['fuente']}); anterior {n['anterior'] or '—'}"
                         for n in nuevas]
    y = _pibe_ultimo_anio()
    if y and y > max(cfg["anios_regionai"]):
        res["anio_nuevo"] = y
        res["novedades"].append(f"INEGI ya publicó el PIBE {y}: hay un año nuevo disponible. Para agregarlo, añade {y} a "
                                f"nacional.anios_regionai y a nacional.anios_local en config.yaml y vuelve a correr.")
    try:
        res["novedades"] += geografia.cambios_en_nuevos()
    except Exception as e:           # por ejemplo, abierto en Excel: se reporta y se vuelve a leer en la siguiente corrida
        res["errores"].append(f"municipios_nuevos.xlsx: {common._mask(str(e))}")
    avance("3/3 Revisión terminada.")
    return res


def procesar_y_armar(avance=print) -> dict:
    """Paso 2. Reprocesa las fuentes, arma y valida. Devuelve conteos de la validación por libro."""
    from . import nacional, validate_nacional

    OUTPUT.mkdir(exist_ok=True)
    hist = OUTPUT / "historico"
    sello = datetime.now().strftime("%Y%m%d_%H%M")
    for x in OUTPUT.glob("*_DB_*.xlsx"):
        hist.mkdir(exist_ok=True)
        shutil.copy2(x, hist / f"{x.stem}__{sello}{x.suffix}")
    errores = []
    for fn in FUENTES:
        try:
            getattr(nacional, fn)()
            avance(f"   [ok]    {fn}")
        except NotImplementedError as e:
            avance(f"   [falta] {fn}: {e}")
            errores.append(f"{fn}: {e}")
        except Exception as e:
            avance(f"   [error] {fn}: {type(e).__name__}: {common._mask(str(e))}")
            errores.append(f"{fn}: {type(e).__name__}: {common._mask(str(e))}")
    _exigir_cerrados()               # pudieron abrirse durante las descargas; la siguiente corrida lo reintenta
    avance("   armando y validando los libros (unos minutos)...")
    res = validate_nacional.correr(OUTPUT)
    cuentas = {}
    for nombre, (md, R) in res.items():
        cuentas[nombre] = {k: sum(r["nivel"] == k for r in R.rows) for k in ("OK", "ALERTA", "FALLA")}
        cuentas[nombre]["reporte"] = str(md)
    publicar.marcar_listos(cuentas, errores)
    return {"cuentas": cuentas, "errores": errores}


class NoSePuede(RuntimeError):
    """Motivo claro para no empezar (libros abiertos u otra corrida en curso). No es un error del programa."""


def libros_abiertos() -> list[str]:
    """Libros de output/ que no se pueden reescribir. En Windows, Excel bloquea el archivo mientras lo tiene abierto."""
    out = []
    for x in OUTPUT.glob("*_DB_*.xlsx"):
        if x.name.startswith("~$"):
            continue
        try:
            with open(x, "r+b"):
                pass
        except OSError:
            out.append(x.name)
    return sorted(out)


@contextmanager
def una_sola_corrida():
    """Impide dos corridas a la vez (por ejemplo, el botón mientras trabaja la tarea diaria). El candado es del sistema: se
    suelta solo al terminar, aunque el programa se cierre a la mitad."""
    p = ROOT / "data" / "en_uso.lock"
    p.parent.mkdir(parents=True, exist_ok=True)
    f = open(p, "a+b")
    try:
        try:
            if os.name == "nt":
                import msvcrt

                f.seek(0)
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            raise NoSePuede("Ya hay otra actualización corriendo en esta carpeta. Espera a que termine.") from None
        yield
    finally:
        f.close()


def _exigir_cerrados() -> None:
    a = libros_abiertos()
    if a:
        raise NoSePuede(f"Cierra en Excel {' y '.join(a)} y vuelve a correr: Windows no deja reescribir un archivo abierto.")


def _quedo_incompleto() -> bool:
    """True si quedó algo por armar: la corrida anterior se interrumpió (hay 'inicio' sin cierre, por ejemplo porque se apagó
    la laptop), falló el armado o una fuente, o se encontraron novedades en modo 'revisar'. Sin esto se perderían, porque la
    siguiente revisión ya no las ve como nuevas."""
    if not BITACORA.exists():
        return False
    pendiente = interrumpida = False
    for t in pd.read_csv(BITACORA, dtype=str).tipo:
        if t == "inicio":
            interrumpida = True
        elif t in ("novedad", "error_armado", "error_fuente"):
            pendiente = True
        elif t == "armado":
            pendiente = interrumpida = False
        elif t == "revision":
            interrumpida = False
    return pendiente or interrumpida


def actualizar(modo: str = "auto", avance=print) -> dict:
    """modo 'auto': revisa y rearma solo si hay novedades; 'revisar': solo revisa; 'forzar': revisa y rearma."""
    if modo not in ("auto", "revisar", "forzar"):
        raise ValueError(f"modo desconocido: {modo}")
    with una_sola_corrida():
        if modo != "revisar":
            _exigir_cerrados()       # antes de descargar nada; así las novedades no se dan por vistas
        return _actualizar(modo, avance)


def _actualizar(modo: str, avance) -> dict:
    t0 = datetime.now()
    incompleta = _quedo_incompleto()
    inicio = [{"tipo": "inicio", "fuente": "", "detalle": f"modo {modo}"}]
    _bitacora(inicio)
    rev = revisar(avance)
    filas = [{"tipo": "novedad", "fuente": n.split(":")[0][:60], "detalle": n} for n in rev["novedades"]]
    filas += [{"tipo": "error_revision", "fuente": e.split(":")[0][:60], "detalle": e} for e in rev["errores"]]
    out = {"revision": rev, "armado": None}
    primera = not (common.PROCESSED / "nacional" / "lineage.csv").exists() or not list(OUTPUT.glob("RegionAI_DB_*.xlsx"))
    if not primera and incompleta and modo != "revisar":
        primera = True
        avance("La corrida anterior quedó incompleta: se reintenta lo que faltó.")
        filas.append({"tipo": "revision", "fuente": "", "detalle": "la corrida anterior quedó incompleta: se arma de nuevo"})
    elif primera and modo == "auto":
        filas.append({"tipo": "revision", "fuente": "", "detalle": "primera corrida en esta carpeta: se arma todo"})
    if modo == "revisar" or (modo == "auto" and not rev["novedades"] and not primera):
        filas.append({"tipo": "revision", "fuente": "", "detalle":
                      f"{'sin novedades' if not rev['novedades'] else str(len(rev['novedades'])) + ' novedades'}; "
                      f"no se rearmó (modo {modo})"})
        if modo != "revisar":        # por si la vez anterior el archivo publicado estaba ocupado
            out["publicacion"] = publicar.publicar(avance)
        _bitacora(filas + out.get("publicacion", []))
        return out
    _bitacora(filas + inicio)       # se escribe antes de armar para que la pestaña 'Actualización' ya la muestre
    try:
        arm = procesar_y_armar(avance)
    except Exception as e:
        _bitacora([{"tipo": "error_armado", "fuente": "", "detalle": f"{type(e).__name__}: {common._mask(str(e))}"}])
        if isinstance(e, NoSePuede):
            raise
        avance(common._mask(traceback.format_exc()))
        raise
    out["armado"] = arm
    det = "; ".join(f"{k}: OK {v['OK']}, ALERTA {v['ALERTA']}, FALLA {v['FALLA']}" for k, v in arm["cuentas"].items())
    _bitacora([{"tipo": "armado", "fuente": "", "detalle": f"libros rearmados en {(datetime.now() - t0).seconds} s ({modo}); {det}"}]
              + [{"tipo": "error_fuente", "fuente": e.split(":")[0], "detalle": e} for e in arm["errores"]])
    out["publicacion"] = publicar.publicar(avance)
    _bitacora(out["publicacion"])
    return out
