"""
paso5_entregar.py — Cierra el día: reporte con su fecha, .zip de los PDF, carpeta compartida y correo.

Qué hace:
  1. Fecha de los documentos = día hábil anterior (hoy 09/10 -> 08/10; un lunes -> el viernes; salta festivos).
  2. Toma el último reporte del paso 4 (ya revisado por ti) y lo renombra: Reporte_documentos_08-10-2026.xlsx
  3. Comprime los PDF de ese reporte:
       Documentos 08-10-2026.zip       (notificaciones / devoluciones, carpeta "Descarga Documentos")
       Decisiones 08-10-2026.zip  (decisiones y avisos, carpeta "Descarga Decisiones")
  4. Crea la carpeta  OneDrive\\Descargas de documentos\\08-10-2026  y guarda ahí los dos .zip.
  5. Deja el BORRADOR del correo "Reporte documentos 08 de octubre de 2026" con el link a esa carpeta,
     la tabla de documentos y el reporte adjunto. Tú lo revisas y le das Enviar.

Corre el paso 5 DESPUÉS de revisar el reporte (hoja "Para revisar").
"""
import re
import sys
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

import config
from modulos import entrega


def libre(ruta):
    """Si ya existe, nombre_2, nombre_3... (nunca se pisa nada)."""
    ruta, n, nueva = Path(ruta), 2, Path(ruta)
    while nueva.exists():
        nueva = ruta.with_name(f"{ruta.stem}_{n}{ruta.suffix}")
        n += 1
    return nueva


def preguntar(texto, defecto=""):
    r = input(f"{texto}" + (f" (Enter = {defecto})" if defecto else "") + ": ").strip()
    return r or defecto


def main():
    print("\n=== PASO 5: ENTREGAR (reporte con fecha, .zip, carpeta y correo) ===")
    hoy = date.today()
    sugerida = entrega.dia_habil_anterior(hoy, config.FESTIVOS)
    if str(hoy.year) not in " ".join(config.FESTIVOS):
        print(f"  ⚠️ La lista FESTIVOS de config.py no tiene el año {hoy.year}: agrégalos.")
    texto = preguntar("Fecha de los documentos que reportas (dd/mm/aaaa)", sugerida.strftime("%d/%m/%Y"))
    fecha = datetime.strptime(texto, "%d/%m/%Y").date()

    # 0) ¿ya se entregó esa fecha? (ej. el correo falló a la mitad): solo se rehace el correo
    ya = config.CARPETA_REPORTES / f"Reporte_documentos_{fecha:%d-%m-%Y}.xlsx"
    if ya.exists():
        print(f"  Ya existe {ya.name} (el .zip y la carpeta ya se hicieron).")
        if preguntar("  ¿Solo armar otra vez el BORRADOR del correo con ese reporte? (s/n)", "s").lower().startswith("s"):
            carpeta = config.CARPETA_ENTREGAS / entrega.nombre_carpeta(fecha, config.FORMATO_CARPETA_DIA)
            correo(fecha, ya, carpeta, [], [])
            return
        sys.exit("No hice nada. Si de verdad quieres volver a entregar esa fecha, renombra o borra ese reporte primero.")

    # 1) reporte: el último del paso 4 (los ya renombrados no se vuelven a tomar)
    reportes = sorted(r for r in config.CARPETA_REPORTES.glob("Reporte_documentos_*.xlsx")
                      if re.fullmatch(r"Reporte_documentos_\d{4}-\d{2}-\d{2}_\d{4}", r.stem))   # los del paso 4
    if not reportes:
        sys.exit(f"❌ No hay reportes del paso 4 en {config.CARPETA_REPORTES}")
    reporte = reportes[-1]
    edad = (datetime.now() - datetime.fromtimestamp(reporte.stat().st_mtime)).days
    if edad > 3:
        sys.exit(f"❌ El último reporte del paso 4 ({reporte.name}) es de hace {edad} días: parece viejo.\n"
                 "   Corre primero el paso 4 (armar el reporte) de hoy.")
    print(f"  Reporte del paso 4: {reporte.name}")
    try:                                            # ¿está abierto en Excel? (no se puede renombrar)
        with open(reporte, "r+b"):
            pass
    except PermissionError:
        sys.exit("❌ El reporte está abierto en Excel. Guárdalo, ciérralo y vuelve a correr el paso 5.")
    final = libre(config.CARPETA_REPORTES / f"Reporte_documentos_{fecha:%d-%m-%Y}.xlsx")

    # 2) qué PDF van en cada .zip: los del reporte (columna Archivo) + las decisiones del control
    documentos = pd.read_excel(reporte, sheet_name="Documentos", dtype=str)
    casos = set(documentos["Caso"].dropna().str.strip())
    notif = sorted({config.CARPETA_NOTIFICACIONES / a for a in documentos["Archivo"].dropna() if a.strip()})
    resol = []
    controles = sorted(config.CARPETA_EXTRACCION.glob("control_descargas_2*.xlsx"))
    if controles:
        control = pd.read_excel(controles[-1], dtype=str)
        if "PDF decisión" in control.columns:
            for _, c in control[control["Caso"].isin(casos)].iterrows():
                nombre = str(c.get("PDF decisión") or "").strip()
                if nombre and nombre.lower() != "nan":
                    resol.append(config.CARPETA_DECISIONES / (nombre if nombre.lower().endswith(".pdf")
                                                                else nombre + ".pdf"))
    resol = sorted(set(resol))

    # 3) carpeta del día en OneDrive\Descargas de documentos
    carpeta = config.CARPETA_ENTREGAS / entrega.nombre_carpeta(fecha, config.FORMATO_CARPETA_DIA)
    carpeta.mkdir(parents=True, exist_ok=True)
    zip_s = libre(carpeta / f"Documentos {fecha:%d-%m-%Y}.zip")
    zip_r = libre(carpeta / f"Decisiones {fecha:%d-%m-%Y}.zip")
    ok_s, falta_s = entrega.comprimir(notif, zip_s)
    print(f"  📦 {zip_s.name}: {len(ok_s)} PDF")
    if resol:
        ok_r, falta_r = entrega.comprimir(resol, zip_r)
        print(f"  📦 {zip_r.name}: {len(ok_r)} PDF")
    else:
        ok_r, falta_r = [], []
        print("  (no hay decisiones en este reporte: no se crea el .zip de decisiones)")
    for f in falta_s + falta_r:
        print(f"  ⚠️ No encontré {f}")

    # 4) renombrar el reporte (después de usarlo)
    reporte.rename(final)
    print(f"  📄 Reporte renombrado: {final.name}")

    correo(fecha, final, carpeta, falta_s, falta_r)


def leer_documentos(final):
    """Lee la hoja Documentos. Si el reporte está abierto en Excel o OneDrive lo tiene ocupado, espera a que lo cierres."""
    while True:
        try:
            return list(load_workbook(final, data_only=True)["Documentos"].iter_rows(values_only=True))
        except PermissionError:
            input(f"  ⚠️ {final.name} está abierto (Excel u OneDrive). Ciérralo y presiona Enter para seguir...")


def correo(fecha, final, carpeta, falta_s, falta_r):
    # 5) link y correo
    link = entrega.link_carpeta(config.ONEDRIVE_WEB, config.CARPETA_ONEDRIVE, carpeta)
    pegado = preguntar("Si prefieres un link de 'Compartir' de OneDrive, pégalo aquí", "usar el link directo")
    if pegado.startswith("http"):
        link = pegado
    novedad = preguntar("Novedad para el correo (Enter = ninguna)", "")
    filas = leer_documentos(final)
    html = entrega.cuerpo_correo(fecha, link, filas[0], filas[1:], novedad)
    asunto = f"Reporte documentos {entrega.fecha_larga(fecha)}"
    entrega.crear_borrador(config.CUENTA_CORREO, config.PARA, config.CC, asunto, html, [final])

    print(f"\n✅ Borrador abierto: '{asunto}'  ({len(filas) - 1} filas en la tabla)")
    print(f"   Carpeta compartida: {carpeta}")
    print(f"   Link: {link}")
    if falta_s or falta_r:
        print("   ⚠️ Faltaron PDF en los .zip (ver arriba): revísalo antes de enviar.")
    print("   Revisa el correo y dale Enviar. (OneDrive debe terminar de subir los .zip para que el link los muestre.)")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n\n" + detalle)
        (Path(__file__).parent / "error_paso5.txt").write_text(detalle, encoding="utf-8")
