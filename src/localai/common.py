"""Utilidades compartidas: configuración, rutas, descargas con trazabilidad y esquemas."""
from __future__ import annotations

import csv
import hashlib
import json
import os
import re
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parents[2]
RAW = ROOT / "data" / "raw"
PROCESSED = ROOT / "data" / "processed"
OUTPUT = ROOT / "output"
INPUT = ROOT / "input"
MANIFEST = RAW / "MANIFEST.csv"

SCHEMAS: dict[str, list[str]] = {
    "poblacion.csv": ["clave_geo", "anio", "poblacion"],
    "poblacion_eic2025.csv": ["clave_geo", "poblacion_eic2025"],
    "pibe.csv": ["anio", "pibe_corrientes", "pibe_constantes_2018"],
    "censo_economico.csv": ["clave_geo", "vacb_2023", "ue_2023"],
    "censo_economico_estatal.csv": ["vacb_2023", "ue_2023"],
    "ilmm.csv": ["clave_geo", "tasa_desocupacion", "tasa_informalidad"],
    "marginacion.csv": ["clave_geo", "grado_marginacion"],
    "pobreza.csv": ["clave_geo", "pobreza_pct"],
    "remesas.csv": ["clave_geo", "remesas_usd_mill"],
    "tipo_cambio.csv": ["anio", "fix_promedio"],
    "turismo.csv": ["clave_geo", "ocupacion_hotelera", "llegada_turistas"],
    "imss.csv": ["clave_geo", "anio", "puestos", "salario_promedio"],
}
# Archivos cuya ausencia no bloquea (se reporta como alerta).
OPCIONALES = {"poblacion_eic2025.csv", "turismo.csv"}


def load_config() -> dict:
    with open(ROOT / "config.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)


def municipios(cfg: dict | None = None) -> pd.DataFrame:
    cfg = cfg or load_config()
    df = pd.DataFrame(cfg["municipios"], columns=["clave_geo", "nombre"])
    df["clave_geo"] = df["clave_geo"].astype(int)
    return df


def _mask(url: str) -> str:
    """Quita tokens de una URL (o de un mensaje de error que la contenga) antes de registrarla o mostrarla."""
    for name in ("INEGI_TOKEN", "BANXICO_TOKEN"):
        val = (os.getenv(name) or "").strip()
        if len(val) >= 8:
            url = url.replace(val, "***")
    url = re.sub(r"(token=)[^&]+", r"\1***", url, flags=re.I)
    # INEGI pone el token como último segmento de la ruta
    return re.sub(r"/[0-9a-fA-F-]{30,}(\?|$)", r"/***\1", url)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def register(path: Path, url: str, fuente: str, nota: str = "") -> None:
    """Registra en el manifiesto un archivo crudo (descargado o puesto a mano por el responsable)."""
    RAW.mkdir(parents=True, exist_ok=True)
    new = not MANIFEST.exists()
    with open(MANIFEST, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["archivo", "fuente", "url", "descargado_utc", "sha256", "bytes", "nota"])
        w.writerow([path.relative_to(RAW).as_posix(), fuente, _mask(url),
                    datetime.now(timezone.utc).isoformat(timespec="seconds"),
                    sha256(path), path.stat().st_size, nota])


class NoPublicado(RuntimeError):
    """El servidor respondió con una página HTML ('Página no encontrada') donde se esperaba un archivo."""


# Versiones nuevas de crudos guardadas en esta sesión de Python (las lee localai.actualizacion para la bitácora).
NUEVAS: list[dict] = []
_VER = re.compile(r"__(\d{8})[a-z]?$")
UA = {"User-Agent": "LocalAI_DB/1.0 (python-requests; descarga de datos oficiales)"}


def _versiones(dest: Path) -> list[Path]:
    """`dest` y sus versiones posteriores (nombre__AAAAMMDD[b].ext), de la más vieja a la más nueva."""
    if not dest.parent.exists():
        return []
    pat = re.compile(re.escape(dest.stem) + r"__\d{8}[a-z]?" + re.escape(dest.suffix) + "$")
    sib = sorted(p for p in dest.parent.iterdir() if pat.fullmatch(p.name))
    return ([dest] if dest.exists() else []) + sib


def ultima_version(dest_name: str) -> Path | None:
    v = _versiones(RAW / dest_name)
    return v[-1] if v else None


def base_name(rel_path: str) -> str:
    """'inegi/tabulados_PIBE__20270115.zip' -> 'inegi/tabulados_PIBE.zip'."""
    p = Path(rel_path)
    return (p.parent / (_VER.sub("", p.stem) + p.suffix)).as_posix()


def rel(path: Path) -> str:
    """Ruta relativa a data/raw (la que va en MANIFEST.csv y en lineage)."""
    return Path(path).resolve().relative_to(RAW.resolve()).as_posix()


def es_html(b: bytes) -> bool:
    return b[:300].lstrip().lower().startswith((b"<!doctype html", b"<html"))


def fetch(url: str, headers: dict | None = None, timeout: int = 180) -> bytes:
    import time

    import requests

    for intento in range(3):         # reintenta si se corta la conexión o falla el servidor (5xx); no si rechaza (4xx)
        try:
            r = requests.get(url, headers={**UA, **(headers or {})}, timeout=timeout)
            r.raise_for_status()
            return r.content
        except requests.RequestException as e:
            # El mensaje de requests trae la URL completa (con el token de INEGI en la ruta): se enmascara y se corta la
            # cadena de excepciones para que el original no aparezca en el traceback.
            error = f"Descarga fallida ({type(e).__name__}): {_mask(str(e))}"
            if e.response is not None and e.response.status_code < 500:
                break
        if intento < 2:
            time.sleep(5 * (intento + 1))
    raise RuntimeError(error)


def fetch_gz(url: str, timeout: int = 180) -> tuple[bytes, str, int]:
    """Para archivos de texto muy grandes: los pide comprimidos y devuelve (gzip, SHA256 del archivo original, bytes del
    original). Si el servidor o el proxy de la empresa los entrega sin comprimir, se comprimen aquí. El original nunca se
    carga completo en memoria (un CSV mensual del IMSS pesa casi 400 MB)."""
    import gzip
    import io
    import time
    import zlib

    import requests
    import urllib3

    for intento in range(3):
        try:
            with requests.get(url, headers={**UA, "Accept-Encoding": "gzip"}, timeout=timeout, stream=True) as r:
                r.raise_for_status()
                buf = io.BytesIO()
                if r.headers.get("Content-Encoding", "").lower() == "gzip":
                    for b in r.raw.stream(1 << 20, decode_content=False):
                        buf.write(b)
                else:
                    with gzip.GzipFile(fileobj=buf, mode="wb", mtime=0) as z:
                        for b in r.iter_content(1 << 20):
                            z.write(b)
            h, n, inicio = hashlib.sha256(), 0, b""
            buf.seek(0)
            with gzip.GzipFile(fileobj=buf) as z:           # si la descarga se cortó, aquí falla la comprobación del gzip
                while b := z.read(1 << 20):
                    inicio = inicio or b[:300]
                    h.update(b)
                    n += len(b)
            if es_html(inicio):
                raise NoPublicado(f"{_mask(url)} devolvió una página HTML, no un archivo")
            return buf.getvalue(), h.hexdigest(), n
        except (requests.RequestException, urllib3.exceptions.HTTPError, EOFError, OSError, zlib.error) as e:
            error = f"Descarga fallida ({type(e).__name__}): {_mask(str(e))}"
            resp = getattr(e, "response", None)
            if resp is not None and resp.status_code < 500:
                break
        if intento < 2:
            time.sleep(10 * (intento + 1))
    raise RuntimeError(error)


def huella(content: bytes, suffix: str) -> str:
    """SHA256 para decidir si un crudo cambió. En JSON se usa una forma canónica: Banxico devuelve las mismas series
    en distinto orden de una consulta a otra (comprobado el 2026-12-09), así que se ordenan por idSerie y por llave."""
    if suffix.lower() == ".json":
        try:
            def canon(x):
                if isinstance(x, dict):
                    return {k: canon(v) for k, v in x.items()}
                if isinstance(x, list):
                    xs = [canon(v) for v in x]
                    if xs and all(isinstance(v, dict) and "idSerie" in v for v in xs):
                        xs.sort(key=lambda v: v["idSerie"])
                    return xs
                return x
            content = json.dumps(canon(json.loads(content)), sort_keys=True, ensure_ascii=False).encode("utf-8")
        except ValueError:
            pass
    return hashlib.sha256(content).hexdigest()


def download(url: str, dest_name: str, fuente: str, headers: dict | None = None,
             nota: str = "", overwrite: bool = False, contenido: bytes | None = None) -> Path:
    """Descarga a data/raw/ y registra en el manifiesto. Nunca modifica ni borra un crudo existente.

    - Si ya hay una versión del archivo, devuelve la más reciente sin ir a internet.
    - Con overwrite=True (lo usa localai.actualizacion para refrescar) vuelve a descargar: si el contenido es idéntico
      (mismo SHA256) devuelve la versión vigente; si cambió, lo guarda como versión nueva `nombre__AAAAMMDD.ext`,
      lo registra en el manifiesto y lo anota en NUEVAS. Las versiones anteriores se quedan intactas.
    Devuelve la ruta del archivo vigente: quien registre lineage debe usar rel(ruta), no el nombre pedido.
    """
    dest = RAW / dest_name
    dest.parent.mkdir(parents=True, exist_ok=True)
    vs = _versiones(dest)
    if vs and not overwrite:
        return vs[-1]
    content = fetch(url, headers) if contenido is None else contenido
    if dest.suffix.lower() in (".zip", ".xlsx", ".xls", ".pdf") and es_html(content):
        raise NoPublicado(f"{_mask(url)} devolvió una página HTML, no un archivo (¿aún no se publica?)")
    if vs:
        if huella(content, dest.suffix) == huella(vs[-1].read_bytes(), dest.suffix):
            return vs[-1]
        hoy = datetime.now().strftime("%Y%m%d")
        dest = dest.with_name(f"{dest.stem}__{hoy}{dest.suffix}")
        for suf in "bcdefghijk":
            if not dest.exists():
                break
            dest = dest.with_name(f"{Path(dest_name).stem}__{hoy}{suf}{dest.suffix}")
    dest.write_bytes(content)
    register(dest, url, fuente, nota)
    NUEVAS.append({"archivo": rel(dest), "anterior": rel(vs[-1]) if vs else "", "fuente": fuente})
    return dest


def save_processed(df: pd.DataFrame, name: str) -> Path:
    cols = SCHEMAS[name]
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise ValueError(f"{name}: faltan columnas {missing}")
    PROCESSED.mkdir(parents=True, exist_ok=True)
    out = PROCESSED / name
    df[cols].to_csv(out, index=False, encoding="utf-8")
    return out


LINEAGE_COLS = ["archivo_procesado", "columna", "clave_geo", "anio", "archivo_crudo", "ubicacion"]


def save_lineage(archivo_procesado: str, rows: list[dict]) -> Path:
    """Reemplaza en data/processed/lineage.csv las filas de `archivo_procesado` por `rows`.

    Cada fila: columna, clave_geo (None si es dato estatal), anio (None si no aplica), archivo_crudo (ruta relativa a
    data/raw, igual que en MANIFEST.csv) y ubicacion (hoja/fila/columna o ruta JSON dentro del crudo).
    """
    PROCESSED.mkdir(parents=True, exist_ok=True)
    p = PROCESSED / "lineage.csv"
    new = pd.DataFrame(rows, columns=LINEAGE_COLS)
    new["archivo_procesado"] = archivo_procesado
    if p.exists():
        old = pd.read_csv(p)
        new = pd.concat([old[old.archivo_procesado != archivo_procesado], new], ignore_index=True)
    for c in ("clave_geo", "anio"):
        new[c] = pd.to_numeric(new[c], errors="raise").astype("Int64")
    new[LINEAGE_COLS].to_csv(p, index=False, encoding="utf-8")
    return p


def load_processed(name: str) -> pd.DataFrame | None:
    p = PROCESSED / name
    if not p.exists():
        return None
    df = pd.read_csv(p, dtype={"grado_marginacion": str})
    if "clave_geo" in df.columns:
        df["clave_geo"] = df["clave_geo"].astype(int)
    return df


def token(name: str) -> str:
    from dotenv import load_dotenv

    load_dotenv(ROOT / ".env", encoding="utf-8")
    val = os.getenv(name)
    if not val:
        raise RuntimeError(f"Falta {name} en .env")
    return val
