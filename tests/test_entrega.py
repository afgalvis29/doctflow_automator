"""Pruebas del paso 5 (se corren con: python -m pytest tests)."""
from datetime import date
from pathlib import Path

from modulos import entrega

FESTIVOS = ["2026-10-12"]


def test_martes_reporta_lunes():
    assert entrega.dia_habil_anterior(date(2026, 10, 6), FESTIVOS) == date(2026, 10, 5)


def test_lunes_reporta_viernes():
    assert entrega.dia_habil_anterior(date(2026, 10, 5), FESTIVOS) == date(2026, 10, 2)


def test_martes_despues_de_festivo_reporta_viernes():
    assert entrega.dia_habil_anterior(date(2026, 10, 13), FESTIVOS) == date(2026, 10, 9)


def test_link_carpeta():
    raiz = Path("/x/OneDrive")
    link = entrega.link_carpeta("https://s/Documents", raiz, raiz / "Descargas de documentos" / "08-10-2026")
    assert link == "https://s/Documents/Descargas%20de%20documentos/08-10-2026"
