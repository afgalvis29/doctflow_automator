"""
correo_utils.py — Funciones "puras" para leer datos de un correo.

"Pura" significa: recibe texto, devuelve texto. No abre Outlook ni toca archivos.
Por eso se pueden probar en cualquier computador (ver tests/).

Equivalen a las dos funciones de tu macro:
  ExtraerCasoDesdeAsunto  ->  extraer_caso
  ExtraerLinkVerContenido     ->  extraer_link
"""
import html as html_lib
import re


def extraer_caso(asunto):
    """Devuelve el primer número de 10 o más dígitos del asunto, o None si no hay.

    Ejemplo: "RV: Notificacion electronica caso documento No 20268304811591"
             -> "20268304811591"
    """
    coincidencia = re.search(r"\d{10,}", asunto or "")
    return coincidencia.group(0) if coincidencia else None


def extraer_link(html):
    """Devuelve el primer link del HTML que contenga 'viewmessage.php', o None.

    Busca todos los href="..." del correo y se queda con el que lleva al
    portal de 4-72 donde está el botón de descarga.
    """
    for href in re.findall(r"""href\s*=\s*["']([^"']+)["']""", html or "", flags=re.IGNORECASE):
        href = html_lib.unescape(href)   # convierte "&amp;" en "&", por si el HTML lo trae así
        if "viewmessage.php" in href.lower():
            return href
    return None
