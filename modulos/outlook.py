"""
outlook.py — Todo lo que habla con Outlook vive SOLO aquí.

Si algún día cambiamos Outlook por otra fuente de correos, solo se reescribe
este archivo y el resto del proyecto no se entera.

Nota: usa Outlook de escritorio (el clásico, el mismo que usa tu macro).
"""
from datetime import datetime

CLASE_CORREO = 43   # en Outlook, 43 = correo normal (las citas, reportes, etc. tienen otro número)


def conectar_carpeta(cuenta, bandeja, carpeta):
    """Devuelve la carpeta de Outlook: cuenta > bandeja de entrada > carpeta."""
    import win32com.client   # se importa aquí adentro para que el resto del proyecto
                             # (y las pruebas) funcionen aunque no haya Outlook instalado
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    return namespace.Folders(cuenta).Folders(bandeja).Folders(carpeta)


def obtener_o_crear_subcarpeta(carpeta, nombre):
    """Devuelve la subcarpeta con ese nombre; si no existe, la crea."""
    try:
        return carpeta.Folders(nombre)
    except Exception:
        return carpeta.Folders.Add(nombre)


def leer_correos(carpeta):
    """Lee TODOS los correos de la carpeta y los devuelve como una lista de diccionarios.

    Primero se lee todo y después (en otro paso) se mueve. Así nunca modificamos
    la lista mientras la recorremos, que era la razón del bucle "de atrás hacia
    adelante" en la macro.
    """
    items = carpeta.Items
    correos = []
    for i in range(1, items.Count + 1):        # Outlook cuenta desde 1, no desde 0
        mail = items.Item(i)
        if mail.Class != CLASE_CORREO:
            continue
        r = mail.ReceivedTime
        correos.append({
            "asunto": mail.Subject or "",
            # se reconstruye como fecha simple (sin zona horaria), como la ve Outlook en pantalla
            "fecha_documento": datetime(r.year, r.month, r.day, r.hour, r.minute, r.second),
            "html": mail.HTMLBody or "",
            "_mail": mail,                      # el objeto original, para poder moverlo después
        })
    return correos


def mover(correo, carpeta_destino, intentos=3):
    """Mueve un correo (de los que devolvió leer_correos) a otra carpeta.
    Si Outlook falla (red, buzón ocupado), espera y reintenta. Si no se pudo, lanza el último error."""
    import time
    ultimo = None
    for intento in range(1, intentos + 1):
        try:
            correo["_mail"].Move(carpeta_destino)
            return
        except Exception as error:
            ultimo = error
            if buzon_lleno(error):          # no sirve reintentar: falla igual
                break
            time.sleep(2 * intento)
    raise ultimo


def buzon_lleno(error):
    """True si Outlook dice que el archivo .ost (copia local del buzón) llegó a su tamaño máximo."""
    texto = str(error).lower()
    return "tamaño máximo" in texto or "maximum size" in texto or "-2147219956" in texto
