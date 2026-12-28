"""Deja los libros listos para quien los lee sin abrirlos en Excel y los publica en rutas fijas (por ejemplo, OneDrive).

1. guardar_resultados(): openpyxl escribe las fórmulas sin su resultado; Excel las calcula al abrir, pero otros lectores (vistas
   previas, asistentes de IA, pandas) ven la celda vacía. Aquí se guarda junto a cada fórmula el resultado que ya comprobó la
   validación. Las fórmulas no cambian y Excel las vuelve a calcular al abrir el libro.
2. publicar(): copia cada libro validado sobre su archivo fijo, indicado en publicar.txt. Escribe DENTRO del archivo existente:
   nunca lo borra, lo renombra ni lo reemplaza por otro, para que siga siendo el mismo archivo y conserve sus enlaces.
"""
from __future__ import annotations

import html
import json
import re
import shutil
import time
import zipfile
from datetime import datetime
from pathlib import Path

from .common import OUTPUT, ROOT, sha256

CONFIG = ROOT / "publicar.txt"
ESTADO = ROOT / "data" / "publicado.json"
LIBROS = {"LocalAI": "LocalAI_DB_2025.xlsx", "RegionAI": "RegionAI_DB_2025.xlsx"}
PLANTILLA = """# Dónde publicar los libros terminados (opcional). Escribe la ruta completa de cada archivo de Excel, con su nombre.
# Usa la carpeta de OneDrive de tu computadora, no el enlace de internet. Ejemplo:
#   LocalAI=C:\\Users\\tu_usuario\\OneDrive - Empresa\\AIPersona\\LocalAI_DB.xlsx
# Si el archivo ya existe se sobrescribe por dentro y conserva su enlace. Vacío = no publicar.
LocalAI=
RegionAI=
"""
ESPERA = 20         # segundos entre intentos si el archivo está ocupado
_CELDA = re.compile(r'<c r="([A-Z]+\d+)"((?: s="\d+")?)(?: t="\w+")?>(<f>.*?</f>)<v ?/>\s*</c>|<c r="([A-Z]+\d+)"((?: s="\d+")?)(?: t="\w+")?>(<f>.*?</f>)<v></v></c>',
                    re.S)


def guardar_resultados(xlsx: Path, valores: dict) -> int:
    """Escribe el resultado de cada fórmula. valores: (HOJA en mayúsculas, celda) -> resultado; None o '' = vacío.
    Si a alguna fórmula le falta su resultado se detiene: no se publica un libro a medias."""
    with zipfile.ZipFile(xlsx) as z:
        partes = [(i, z.read(i.filename)) for i in z.infolist()]
    d = {i.filename: b for i, b in partes}
    rels = {}
    for r in re.findall(r"<Relationship [^>]*>", d["xl/_rels/workbook.xml.rels"].decode("utf-8")):
        a = dict(re.findall(r'(\w+)="([^"]*)"', r))
        rels[a["Id"]] = "xl/" + a["Target"].lstrip("/").removeprefix("xl/")
    hojas = {}
    for s in re.findall(r"<sheet [^>]*>", d["xl/workbook.xml"].decode("utf-8")):
        a = dict(re.findall(r'([\w:]+)="([^"]*)"', s))
        hojas[rels[a["r:id"]]] = html.unescape(a["name"]).upper()
    total, faltan = 0, []
    for ruta, hoja in hojas.items():
        def poner(m, hoja=hoja):
            nonlocal total
            celda, estilo, f = m.group(1, 2, 3) if m.group(1) else m.group(4, 5, 6)
            if (hoja, celda) not in valores:
                faltan.append(f"{hoja}!{celda}")
                return m.group(0)
            total += 1
            v = valores[(hoja, celda)]
            if v is None or str(v) in ("", "empty", "nan"):
                return f'<c r="{celda}"{estilo} t="str">{f}<v></v></c>'
            if isinstance(v, str):
                return f'<c r="{celda}"{estilo} t="str">{f}<v>{html.escape(v, quote=False)}</v></c>'
            return f'<c r="{celda}"{estilo}>{f}<v>{float(v)!r}</v></c>'
        x = d[ruta].decode("utf-8")
        n = x.count("<f>")
        antes = total + len(faltan)
        d[ruta] = _CELDA.sub(poner, x).encode("utf-8")
        if total + len(faltan) - antes != n:
            raise ValueError(f"{hoja}: {n} fórmulas en la hoja y {total + len(faltan) - antes} reconocidas")
    if faltan:
        raise ValueError(f"{len(faltan)} fórmulas sin resultado: {', '.join(faltan[:5])}")
    with zipfile.ZipFile(xlsx, "w", zipfile.ZIP_DEFLATED) as z:
        for i, _ in partes:
            z.writestr(i, d[i.filename], zipfile.ZIP_DEFLATED)
    return total


def destinos() -> dict[str, Path]:
    """Rutas de publicar.txt. Crea el archivo vacío la primera vez."""
    if not CONFIG.exists():
        CONFIG.write_text(PLANTILLA, encoding="utf-8")
    out = {}
    for linea in CONFIG.read_text(encoding="utf-8-sig").splitlines():
        k, _, v = linea.partition("=")
        k, v = k.strip(), v.strip().strip('"')
        if not v or k.startswith("#"):
            continue
        if k not in LIBROS:
            raise ValueError(f"publicar.txt: '{k}' no es LocalAI ni RegionAI")
        if v.lower().startswith("http"):
            raise ValueError(f"publicar.txt: en {k} va la ruta de la carpeta de OneDrive en tu computadora, no el enlace")
        p = Path(v)
        if p.suffix.lower() != ".xlsx" or not p.is_absolute():
            raise ValueError(f"publicar.txt: en {k} escribe la ruta completa, con el nombre del archivo .xlsx")
        out[k] = p
    if len(set(out.values())) < len(out):
        raise ValueError("publicar.txt: LocalAI y RegionAI tienen la misma ruta")
    return out


def _estado() -> dict:
    return json.loads(ESTADO.read_text(encoding="utf-8")) if ESTADO.exists() else {"listos": {}, "publicados": {}}


def _guardar(e: dict) -> None:
    ESTADO.parent.mkdir(parents=True, exist_ok=True)
    ESTADO.write_text(json.dumps(e, ensure_ascii=False, indent=2), encoding="utf-8")


def marcar_listos(cuentas: dict, errores: list) -> None:
    """Tras validar: solo se puede publicar un libro sin FALLAS, armado sin errores en las fuentes."""
    e = _estado()
    e["listos"] = {n: sha256(OUTPUT / n) for n in LIBROS.values() if n in cuentas and not cuentas[n]["FALLA"] and not errores}
    _guardar(e)


def _escribir_dentro(src: Path, dest: Path) -> None:
    """Mismo archivo, contenido nuevo (en el disco conserva su identidad; OneDrive lo sube como una versión más)."""
    datos = src.read_bytes()
    with open(dest, "r+b" if dest.exists() else "wb") as f:
        f.write(datos)
        f.truncate()
    if sha256(dest) != sha256(src):
        raise OSError("la copia no quedó igual al original")


def publicar(avance=print) -> list[dict]:
    """Publica lo que esté listo y no se haya publicado. Lo que no se pudo (archivo abierto, carpeta inexistente) se reintenta
    en la siguiente corrida, aunque no haya novedades. Devuelve filas para la bitácora."""
    filas = []
    try:
        D = destinos()
    except ValueError as x:
        avance(f"   ! No se publicó: {x}")
        return [{"tipo": "error_publicacion", "fuente": "", "detalle": str(x)}]
    e = _estado()
    for k, dest in D.items():
        src = OUTPUT / LIBROS[k]
        h = sha256(src) if src.exists() else None
        prev = e["publicados"].get(k, {})
        if h and prev.get("sha256") == h and prev.get("ruta") == str(dest) and dest.exists():
            continue
        try:
            if h is None or e["listos"].get(LIBROS[k]) != h:
                raise ValueError("el libro tiene FALLAS, una fuente falló o alguien lo modificó; se conserva la versión publicada")
            if not dest.parent.is_dir():
                raise ValueError(f"no existe la carpeta {dest.parent}")
            if dest.exists() and prev.get("ruta") != str(dest):        # primera vez: respaldo de lo que había
                hist = OUTPUT / "historico"
                hist.mkdir(parents=True, exist_ok=True)
                shutil.copy2(dest, hist / f"ANTES_DE_PUBLICAR__{k}__{datetime.now():%Y%m%d_%H%M%S}{dest.suffix}")
            for i in range(3):
                try:
                    _escribir_dentro(src, dest)
                    break
                except PermissionError:
                    if i == 2:
                        raise ValueError("el archivo está abierto o bloqueado; se reintenta en la siguiente corrida") from None
                    time.sleep(ESPERA)
        except (ValueError, OSError) as x:
            avance(f"   ! {k} no se publicó: {x}")
            filas.append({"tipo": "error_publicacion", "fuente": k, "detalle": str(x)})
            continue
        e["publicados"][k] = {"ruta": str(dest), "sha256": h, "fecha": datetime.now().isoformat(timespec="seconds")}
        _guardar(e)
        avance(f"   {k} publicado en {dest}")
        filas.append({"tipo": "publicado", "fuente": k, "detalle": f"{dest.name}, SHA256 {h[:12]}"})
    return filas
