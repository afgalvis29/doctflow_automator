"""
Pruebas de correo_utils. Se ejecutan con:   python tests\test_correo_utils.py
Si todo está bien imprime "OK"; si algo falla, te dice cuál prueba y por qué.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))   # para poder hacer "from modulos import ..."
from modulos import correo_utils

HTML_EJEMPLO = """
<p>Nota: para leer el contenido haga click en el enlace:</p>
<a href="https://ejemplo.com/logo.jpg">imagen</a>
<a href="https://ejemplo.com/viewmessage.php?messageid=idABC123&amp;x=1">Ver contenido</a>
<a href="https://ejemplo.com/unsubscribe.php?email=zzz">Darse de baja</a>
"""


def test_caso_normal():
    asunto = "RV: Notificacion electronica caso documento No 20260000000004"
    assert correo_utils.extraer_caso(asunto) == "20260000000004"


def test_caso_ausente():
    assert correo_utils.extraer_caso("Reunión de las 3 pm, sala 12") is None
    assert correo_utils.extraer_caso("") is None
    assert correo_utils.extraer_caso(None) is None


def test_link_correcto_entre_varios():
    link = correo_utils.extraer_link(HTML_EJEMPLO)
    assert link == "https://ejemplo.com/viewmessage.php?messageid=idABC123&x=1"


def test_link_ausente():
    assert correo_utils.extraer_link("<a href='https://otra.com'>hola</a>") is None
    assert correo_utils.extraer_link("") is None


if __name__ == "__main__":
    for nombre, funcion in list(globals().items()):
        if nombre.startswith("test_"):
            funcion()
            print(f"  ✅ {nombre}")
    print("OK")
