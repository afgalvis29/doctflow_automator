"""
Pruebas de extractores. Se ejecutan con:   python tests\test_extractores.py
Usan textos de ejemplo (no PDFs reales), así que corren en cualquier computador.
"""
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent.parent))
from modulos import extractores as ex

REGLAS = pd.DataFrame([
    {"orden": 1, "busca_texto": "Requiere al proveedor", "categoria": "Devolución SR incompleto (S)", "razon_devolucion": "Requiere al proveedor", "revisar_razon": "NO"},
    {"orden": 2, "busca_texto": "MODIFICAR", "categoria": "MODIFICAR la decisión", "razon_devolucion": "ORDENAR ...", "revisar_razon": "NO"},
    {"orden": 3, "busca_texto": "CONFIRMAR", "categoria": "CONFIRMAR la decisión de Socio", "razon_devolucion": "cliente debe estar al día", "revisar_razon": "SI"},
    {"orden": 7, "busca_texto": "RECONOCIMIENTO DE LOS EFECTOS DE LA APROBACIÓN TÁCITA",
     "categoria": "ORDENAR el reconocimiento de los efectos de la aprobación tácita al proveedor SOCIO",
     "razon_devolucion": "Hacer efectiva la aprobación pendiente", "revisar_razon": "NO"},
])

TACITA = """DECISIÓN No. DOC - 20268300000000 DEL 20/10/2026 10:00:00
Expediente No. 2026830000000099E
En mérito de lo expuesto, el comité DECIDE: PUNTO PRIMERO: ORDENAR el reconocimiento de los
efectos de la aprobación tácita al proveedor SOCIO DE LA SEDE B, como medida para hacer efectiva la aprobación pendiente, en favor del(a) señor(a) CLIENTE DE PRUEBA, respecto de la petición del 07/09/2025.
PUNTO SEGUNDO: NOTIFICAR."""


def test_aprobacion_tacita():
    regla = ex.homogeneizar(ex.extraer_decision(TACITA)["decision"], REGLAS)
    assert regla["razon_devolucion"] == "Hacer efectiva la aprobación pendiente"
    # una MODIFICAR sigue siendo MODIFICAR
    assert ex.homogeneizar(ex.extraer_decision(DECISIÓN)["decision"], REGLAS)["orden"] == 2

DECISIÓN = """DECISIÓN No. DOC - 20268300000000 DEL 28/09/2026 13:44:32
Expediente No. 2026830000000009E
antecedentes: la empresa DECIDE: CONFIRMAR lo pedido (esto es una cita, no la decisión)
... contrato No 216758 ...
En mérito de lo expuesto, el comité DECIDE: PUNTO PRIMERO: MODIFICAR la decisión,
en el sentido de ORDENAR a la proveedora ... PUNTO SEGUNDO: CONFIRMAR en lo demás."""

DEVOLUCION = """Caso No.: 20268300000000
Fecha: 25/09/2026 11:02:38
EXPEDIENTE: 2026830000000056E
CASO No. 20268300000000
CONTRATO: 26969
una vez revisado se devuelve por la siguiente razón:
- En la interposición de las solicitudes, no se evidencia la decisión RAD-E/4194-
2026, con la cual la empresa resolvió.
- Falta el poder del mandatario.
Como se puede observar, el expediente adolece..."""


def test_decision_usa_el_ultimo_decide():
    d = ex.extraer_decision(DECISIÓN)
    assert d["no_caso"] == "20268300000000"
    assert d["fecha"] == datetime(2026, 9, 28)
    assert d["expediente"] == "2026830000000009E"
    assert d["contrato"] == "216758"
    assert d["decision"].startswith("PUNTO PRIMERO: MODIFICAR")
    assert "SEGUNDO" not in d["decision"]          # se corta en el punto segundo


def test_homogeneizar_gana_la_primera_palabra_del_texto():
    regla = ex.homogeneizar(ex.extraer_decision(DECISIÓN)["decision"], REGLAS)
    assert regla["categoria"] == "MODIFICAR la decisión"
    assert ex.homogeneizar("PUNTO PRIMERO: RECHAZAR", REGLAS) is None


def test_devolucion_varias_razones():
    d = ex.extraer_devolucion(DEVOLUCION)
    assert (d["caso_pdf"], d["no_caso"], d["contrato"]) == ("20268300000000", "20268300000000", "26969")
    assert d["fecha"] == datetime(2026, 9, 25)
    assert len(d["razones"]) == 2
    assert "RAD-E/4194-2026," in d["razones"][0]     # la línea partida quedó unida
    assert d["razones"][1] == "Falta el poder del mandatario."


def test_requiere_al_proveedor():
    pagina = ("Asunto de la comunicación: Requiere al proveedor 20268300000000 contrato 168695\n"
              "Fecha del caso:15/09/2026 10:01:02 a. m.")
    d = ex.extraer_requiere(pagina)
    assert (d["no_caso"], d["contrato"], d["fecha"]) == ("20268300000000", "168695", datetime(2026, 9, 15))
    assert ex.homogeneizar(d["asunto"], REGLAS)["razon_devolucion"] == "Requiere al proveedor"


if __name__ == "__main__":
    for nombre, funcion in list(globals().items()):
        if nombre.startswith("test_"):
            funcion()
            print(f"  ✅ {nombre}")
    print("OK")
