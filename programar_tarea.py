"""Programa en Windows (Programador de tareas) la revisión diaria de LocalAI/RegionAI.

Córrelo UNA vez desde IDLE (F5). Crea la tarea 'LocalAI RegionAI actualizacion' que todos los días a la HORA indicada
ejecuta actualizar.py --modo auto --silencioso con pythonw (sin ventana). Si hay novedades rearma los libros; el
detalle queda en output/logs/ y en la pestaña 'Actualización' de cada libro.

Para quitarla: cambia ACCION a "borrar" y vuelve a correr. Para verla: Programador de tareas de Windows.
La laptop debe estar encendida a esa hora (si no, Windows la corre al encenderla: opción StartWhenAvailable).
"""
HORA = "08:00"
ACCION = "crear"        # "crear" o "borrar"
NOMBRE = "LocalAI RegionAI actualizacion"

import os  # noqa: E402
import subprocess  # noqa: E402
import sys  # noqa: E402
import tempfile  # noqa: E402
from pathlib import Path  # noqa: E402

AQUI = Path(__file__).resolve().parent


def _xml(pythonw: Path) -> str:
    """Definición de la tarea: diaria, solo con el usuario conectado, y se pone al corriente si la laptop estaba apagada."""
    from xml.sax.saxutils import escape as e

    exe, script, carpeta = e(str(pythonw)), e(str(AQUI / "actualizar.py")), e(str(AQUI))
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>2026-01-01T{HORA}:00</StartBoundary>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
    </CalendarTrigger>
  </Triggers>
  <Settings>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>true</RunOnlyIfNetworkAvailable>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT2H</ExecutionTimeLimit>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
  </Settings>
  <Actions>
    <Exec>
      <Command>"{exe}"</Command>
      <Arguments>"{script}" --modo auto --silencioso</Arguments>
      <WorkingDirectory>{carpeta}</WorkingDirectory>
    </Exec>
  </Actions>
</Task>"""


def main():
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    if ACCION == "borrar":
        cmd = ["schtasks", "/Delete", "/TN", NOMBRE, "/F"]
    else:
        xml = Path(tempfile.gettempdir()) / "localai_tarea.xml"
        xml.write_text(_xml(pythonw), encoding="utf-16")
        cmd = ["schtasks", "/Create", "/TN", NOMBRE, "/XML", str(xml), "/F"]
    if os.name != "nt":
        print("Esto solo funciona en Windows. Comando que se ejecutaría:\n ", " ".join(f'"{c}"' if " " in c else c for c in cmd))
        print("\nDefinición de la tarea:\n" + _xml(pythonw))
        return
    r = subprocess.run(cmd, capture_output=True, text=True)
    print(r.stdout or r.stderr)
    if r.returncode == 0 and ACCION == "crear":
        print(f"Listo: la revisión correrá todos los días a las {HORA}. Bitácora en {AQUI / 'output' / 'logs'}.")
    elif r.returncode != 0:
        print("No se pudo. Si TI bloquea el Programador de tareas, usa ACTUALIZAR.bat a mano o Power Automate Desktop "
              "(flujo programado que ejecute ese .bat).")


if __name__ == "__main__":
    main()
