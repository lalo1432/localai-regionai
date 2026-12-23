"""Pruebas del lector de la EIC 2025 con una hoja mínima (sin internet)."""
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from localai import nacional as n  # noqa: E402


class Hoja:
    """Imita una hoja de solo lectura de openpyxl."""
    title = "40"

    def __init__(self, filas):
        self.ws = Workbook().active
        for f in filas:
            self.ws.append(f)

    def reset_dimensions(self):
        pass

    def iter_rows(self, values_only=True):
        return self.ws.iter_rows(values_only=values_only)


FILAS = [["INEGI"], ["Fecha"], [None], ["Título"], [None],
         ["Entidad federativa", "Municipio", "Sexo", "Estimador", "Edad mediana1", None, "Razón2", None],
         [None, None, None, None, "Total", "Mujeres", "Total", "Infantil"], [None],
         ["15 México", "Total", "Total", "Valor", 32.5, 33.0, 41.0, 28.0],
         ["15 México", "Total", "Total", "Coeficiente de variación", 0.2, 0.3, 0.4, 0.5],
         ["15 México", "057 Naucalpan de Juárez*", "Total", "Valor", 35.7, 36.0, 39.8, 25.0],
         ["15 México", "057 Naucalpan de Juárez*", "Total", "Error estándar", 9, 9, 9, 9],
         ["15 México", "057 Naucalpan de Juárez*", "Total", "Coeficiente de variación", 31.0, 1, 2, 3],
         ["15 México", "057 Naucalpan de Juárez*", "Mujeres", "Valor", 99, 99, 99, 99],
         ["15 México", "058 Nezahualcóyotl", "Total", "Valor", "NA", 1, 2, 3]]


def test_lee_valor_y_cv_por_encabezado():
    out = n._eic_hoja(Hoja(FILAS), {"em": ("Edad mediana", "Total", None), "rz": ("Razón", "Total", None)}, True)
    assert out[(15, "em")][0] == 32.5
    assert out[(15057, "em")][:3] == [35.7, 31.0, 11]     # valor, CV y fila; no toma 'Mujeres' ni 'Error estándar'
    assert out[(15057, "rz")][0] == 39.8
    assert out[(15058, "em")][0] is None                    # lo no publicado queda vacío


def test_columna_que_no_existe_es_error():
    with pytest.raises(ValueError):
        n._eic_hoja(Hoja(FILAS), {"x": ("Edad mediana", "Hombres", None)}, True)
