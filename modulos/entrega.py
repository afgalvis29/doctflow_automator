"""
entrega.py — Piezas del paso 5: fecha de los documentos, .zip, link de la carpeta y cuerpo del correo.

Funciones "puras" (fechas, nombres, link, HTML) se pueden probar sin Outlook (ver tests/).
"""
import zipfile
from datetime import date, timedelta
from html import escape
from urllib.parse import quote

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]


def dia_habil_anterior(hoy, festivos):
    """Las documentos que se reportan son las del día hábil anterior.
    Martes -> lunes; lunes -> viernes; si el anterior es festivo, se sigue hacia atrás."""
    fest = {date.fromisoformat(f) for f in festivos}
    d = hoy - timedelta(days=1)
    while d.weekday() >= 5 or d in fest:          # 5 = sábado, 6 = domingo
        d -= timedelta(days=1)
    return d


def fecha_larga(d):
    """2026-10-08 -> '08 de octubre de 2026' (como el asunto que ya usas)"""
    return f"{d.day:02d} de {MESES[d.month - 1]} de {d.year}"


def nombre_carpeta(d, formato):
    return formato.format(dd=f"{d.day:02d}", d=d.day, mm=f"{d.month:02d}", aaaa=d.year)


def link_carpeta(onedrive_web, carpeta_onedrive, carpeta):
    """Ruta en el PC -> dirección web en OneDrive.
    ...\\OneDrive - ...\\Descargas de documentos\\08-10-2026 -> https://.../Documents/Descargas%20de%20documentos/08-10-2026"""
    relativa = carpeta.relative_to(carpeta_onedrive).as_posix()
    return onedrive_web.rstrip("/") + "/" + quote(relativa)


def comprimir(archivos, destino):
    """Crea el .zip con los archivos que existan. Devuelve (incluidos, faltantes)."""
    incluidos, faltantes = [], []
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for a in archivos:
            if a.exists():
                z.write(a, arcname=a.name)
                incluidos.append(a.name)
            else:
                faltantes.append(a.name)
    return incluidos, faltantes


# ------------------------------------------------------------------ correo
BORDE = "border:solid windowtext 1.0pt;padding:0cm 3.5pt 0cm 3.5pt"
FUENTE = "font-size:10.0pt;font-family:\"Aptos Narrow\",sans-serif;color:black"


def _celda(valor):
    if hasattr(valor, "strftime"):
        valor = valor.strftime("%d/%m/%Y")
    return escape("" if valor is None else str(valor))


def tabla_html(columnas, filas):
    cab = "".join(f"<td style='{BORDE};background:#1F4E78'><p class=MsoNormal><b><span style='{FUENTE};"
                  f"color:white'>{escape(c)}</span></b></p></td>" for c in columnas)
    cuerpo = "".join(
        "<tr>" + "".join(f"<td style='{BORDE}'><p class=MsoNormal><span style='{FUENTE}'>{_celda(v)}</span></p></td>"
                         for v in fila) + "</tr>" for fila in filas)
    return ("<table class=MsoNormalTable border=0 cellspacing=0 cellpadding=0 style='border-collapse:collapse'>"
            f"<tr>{cab}</tr>{cuerpo}</table>")


def cuerpo_correo(fecha, link, columnas, filas, novedad=""):
    vacio = "<p class=MsoNormal>&nbsp;</p>"
    texto_link = fecha.strftime("%d-%m-%Y")
    nov = f"<p class=MsoNormal><b>Novedad:</b> {escape(novedad)}</p>{vacio}" if novedad else ""
    return (f"<div class=WordSection1><p class=MsoNormal>Buen día,</p>{vacio}"
            f"<p class=MsoNormal><a href='{escape(link)}'>{texto_link}</a></p>{vacio}"
            "<p class=MsoNormal>Adjunto a este correo comparto el reporte con la extracción de los documentos "
            f"correspondientes al {fecha:%d/%m/%Y}</p>{vacio}{nov}"
            f"{tabla_html(columnas, filas)}{vacio}<p class=MsoNormal>Cordialmente</p>{vacio}</div>")


def crear_borrador(cuenta, para, cc, asunto, html, adjuntos):
    """Crea el correo desde `cuenta`, lo deja en Borradores y lo ABRE en pantalla. Nunca lo envía."""
    import win32com.client
    app = win32com.client.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    mail = app.CreateItem(0)
    for c in ns.Accounts:
        if (c.SmtpAddress or "").lower() == cuenta.lower():
            try:
                mail.SendUsingAccount = c
            except Exception:
                mail._oleobj_.Invoke(*(64209, 0, 8, 0, c))
            break
    mail.To = "; ".join(para)
    mail.CC = "; ".join(cc)
    mail.Subject = asunto
    mail.Display()                                   # Outlook pone tu firma
    actual = mail.HTMLBody
    pos = actual.lower().find("<body")
    pos = actual.find(">", pos) + 1 if pos >= 0 else 0
    mail.HTMLBody = actual[:pos] + html + actual[pos:]
    for a in adjuntos:
        mail.Attachments.Add(str(a))
    mail.Save()
    return mail
