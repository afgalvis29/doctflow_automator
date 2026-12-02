"""
base_historica.py — Agrega los casos nuevos a la hoja "Base de datos" del .xlsm.

Usa Excel por dentro (pywin32), igual que una persona: así el archivo .xlsm, su macro
y sus formatos quedan intactos. (Librerías como openpyxl pueden dañar botones o macros.)

Seguridad:
  - Antes de escribir guarda una copia de respaldo (se conservan las últimas 5).
  - Solo agrega casos que NO estén ya en la columna A.
  - Si el archivo ya está abierto en tu Excel, escribe en esa misma ventana y no lo cierra.
"""
import shutil
from datetime import datetime
from pathlib import Path

XL_UP = -4162   # constante de Excel para "Ctrl + flecha arriba"


def respaldar(ruta, carpeta_respaldos, conservar=5):
    carpeta_respaldos.mkdir(parents=True, exist_ok=True)
    copia = carpeta_respaldos / f"{ruta.stem}_{datetime.now():%Y-%m-%d_%H%M%S}{ruta.suffix}"
    shutil.copy2(ruta, copia)
    viejas = sorted(carpeta_respaldos.glob(f"{ruta.stem}_*{ruta.suffix}"))
    for vieja in viejas[:-conservar]:
        vieja.unlink()
    return copia


def agregar_filas(ruta, hoja, filas, carpeta_respaldos):
    """filas = lista de (caso, fecha_documento, link). Devuelve cuántas filas agregó."""
    import win32com.client
    ruta = Path(ruta).resolve()
    respaldar(ruta, carpeta_respaldos)

    excel = win32com.client.Dispatch("Excel.Application")
    libro, lo_abri = None, False
    for abierto in excel.Workbooks:                      # ¿ya está abierto en tu Excel?
        if Path(abierto.FullName).resolve() == ruta:
            libro = abierto
    if libro is None:
        excel.DisplayAlerts = False
        libro = excel.Workbooks.Open(str(ruta))
        lo_abri = True

    try:
        ws = libro.Worksheets(hoja)
        ultima = ws.Cells(ws.Rows.Count, 1).End(XL_UP).Row
        existentes = set()
        if ultima >= 2:
            valores = ws.Range(f"A2:A{ultima}").Value
            valores = valores if isinstance(valores, tuple) else ((valores,),)
            existentes = {str(v[0]).strip().replace(".0", "") for v in valores if v[0] is not None}

        agregadas = 0
        for caso, fecha, link in filas:
            if caso in existentes:
                continue
            ultima += 1
            ws.Cells(ultima, 1).NumberFormat = "@"       # texto, igual que la macro
            ws.Cells(ultima, 1).Value = caso
            # La fecha se escribe como "número de Excel" para que no cambie de hora por zona horaria
            ws.Cells(ultima, 2).Value = (fecha - datetime(1899, 12, 30)).total_seconds() / 86400
            ws.Cells(ultima, 2).NumberFormat = "dd/mm/yyyy hh:mm:ss"
            ws.Cells(ultima, 3).Value = link or ""
            existentes.add(caso)
            agregadas += 1
        libro.Save()
        return agregadas
    finally:
        if lo_abri:
            libro.Close(SaveChanges=False)               # ya se guardó arriba
