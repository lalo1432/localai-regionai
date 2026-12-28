"""Actualiza LocalAI_DB (todos los municipios de INEGI) y RegionAI_DB (32 entidades + Nacional) con las fuentes oficiales.

CÓMO USARLO
  - En IDLE: File > Open > actualizar.py y luego Run > Run Module (F5).
  - Con doble clic: ACTUALIZAR.bat (abre una ventana negra y al final pide una tecla).
  - Con un botón en Excel: ver boton_excel.bas y el README.
  - Todos los días en automático: corre una vez programar_tarea.py (crea una tarea de Windows).

QUÉ HACE
  1. Revisa si hay información nueva: ediciones nuevas de la SE (IED), ENOE, ILMM, DataTur y pobreza; y vuelve a
     pedir a Banxico e INEGI las series y tabulados que usan los libros, comparando la huella SHA256.
  2. Si algo cambió (o si es la primera vez en esta carpeta) reprocesa, rearma los dos Excel con fórmulas y los
     valida. Si nada cambió, no toca los libros.
  Resultado: output/LocalAI_DB_2025.xlsx, output/RegionAI_DB_2025.xlsx, output/VALIDACION_*.md y la pestaña
  'Actualización' de cada libro. Los libros anteriores se guardan en output/historico/.

Cambia MODO aquí abajo si quieres otro comportamiento al correrlo desde IDLE.
"""
MODO = "auto"        # "auto" = rearma solo si hay novedades | "revisar" = solo revisa | "forzar" = rearma siempre

import os  # noqa: E402
import sys  # noqa: E402
from datetime import datetime  # noqa: E402
from pathlib import Path  # noqa: E402

AQUI = Path(__file__).resolve().parent
NECESARIOS = {"pandas": "pandas", "numpy": "numpy", "openpyxl": "openpyxl", "yaml": "pyyaml",
              "dotenv": "python-dotenv", "requests": "requests", "formulas": "formulas", "tabulate": "tabulate"}


def _dependencias() -> bool:
    import importlib.util

    falta = [pip for mod, pip in NECESARIOS.items() if importlib.util.find_spec(mod) is None]
    if falta:
        print("Faltan librerías de Python:", ", ".join(falta))
        print("Instálalas una vez. En la ventana de comandos (cmd) escribe:")
        print(f'   "{sys.executable}" -m pip install -r "{AQUI / "requirements.txt"}"')
        print("Si la red de la empresa lo bloquea, pide a TI que autorice pip o que instale esas librerías.")
        return False
    return True


def _tokens() -> bool:
    env = AQUI / ".env"
    if not env.exists():
        env.write_text("# Pega aquí tus tokens (sin comillas). No compartas este archivo.\n"
                       "INEGI_TOKEN=\nBANXICO_TOKEN=\n", encoding="utf-8")
    from dotenv import dotenv_values

    vals = dotenv_values(env, encoding="utf-8")
    falta = [k for k in ("INEGI_TOKEN", "BANXICO_TOKEN") if not (vals.get(k) or "").strip()]
    if falta:
        print("Faltan tokens en", env, "->", ", ".join(falta))
        print("  INEGI:   https://www.inegi.org.mx/app/desarrolladores/generatoken/Usuarios/token_Verify")
        print("  Banxico: https://www.banxico.org.mx/SieAPIRest/service/v1/token")
        print("Ábrelo con el Bloc de notas, pega los tokens, guarda y vuelve a correr este script.")
        if os.name == "nt":
            os.startfile(str(env))  # abre el .env en el Bloc de notas
        return False
    return True


def _red_corporativa():
    """En redes con inspección SSL (comunes en empresas) Python no confía en el certificado del proxy. Si está
    instalada la librería 'truststore', Python usa los certificados de Windows, que sí lo incluyen."""
    try:
        import truststore

        truststore.inject_into_ssl()
    except Exception:
        pass


def main(argv=None) -> int:
    import argparse

    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--modo", choices=["auto", "revisar", "forzar"], default=MODO)
    ap.add_argument("--silencioso", action="store_true", help="escribe todo en output/logs (para la tarea programada)")
    a = ap.parse_args(argv)
    if a.silencioso:
        logs = AQUI / "output" / "logs"
        logs.mkdir(parents=True, exist_ok=True)
        f = open(logs / f"actualizacion_{datetime.now():%Y%m%d_%H%M}.log", "w", encoding="utf-8")
        sys.stdout = sys.stderr = f
    if sys.version_info < (3, 9):
        print("Se necesita Python 3.9 o más reciente.")
        return 2
    if not _dependencias() or not _tokens():
        return 2
    _red_corporativa()
    sys.path.insert(0, str(AQUI / "src"))
    from localai.actualizacion import NoSePuede, actualizar

    print(f"Actualización LocalAI/RegionAI · {datetime.now():%Y-%m-%d %H:%M} · modo {a.modo}")
    try:
        res = actualizar(a.modo, avance=lambda s: print(s, flush=True))
    except NoSePuede as e:
        print("\nNO SE ACTUALIZÓ.", e)
        return 3
    rev = res["revision"]
    print()
    if rev["novedades"]:
        print("Novedades encontradas:")
        for n in rev["novedades"]:
            print("  -", n)
    else:
        print("Sin novedades en las fuentes.")
    for e in rev["errores"]:
        print("  ! No se pudo revisar:", e)
    if res["armado"]:
        print("\nLibros rearmados y validados:")
        from localai.geografia import NUEVOS, leer_nuevos
        try:
            faltan = [c for c, x in leer_nuevos().items() if x["problema"]]
        except Exception:                      # abierto en Excel: el aviso sale en la siguiente corrida
            faltan = []
        if faltan:
            print(f"  ! Hay {len(faltan)} municipios nuevos por rellenar en {NUEVOS.name}. Llénalos ahí y vuelve a correr.")
        for k, v in res["armado"]["cuentas"].items():
            print(f"  {k}: OK {v['OK']} · ALERTA {v['ALERTA']} · FALLA {v['FALLA']}  ->  {v['reporte']}")
        for e in res["armado"]["errores"]:
            print("  ! Fuente con problema:", e)
        print("\nArchivos en:", AQUI / "output")
    else:
        print("Los libros no se modificaron.")
    return 0


if __name__ == "__main__":
    codigo = main()
    if "idlelib" not in sys.modules:   # en IDLE no se cierra la ventana; en cmd/tarea se devuelve el código
        sys.exit(codigo)
