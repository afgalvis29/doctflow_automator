"""
paso2_leer_outlook.py — Reemplaza la macro Procesar_Notificaciones_ENTE.

Qué hace (igual que la macro, pero sin abrir Excel):
  1. Lee los correos de la carpeta "Notificaciones"
  2. De cada uno saca: caso (del asunto), fecha_documento (hora en que llegó) y link
  3. Descarta los casos repetidos
  4. Guarda todo en un Excel nuevo (con fecha y hora en el nombre)
  5. SOLO SI config.MOVER_A_PROCESADOS es True: mueve los correos a "Procesados"

Por seguridad arranca en MODO PRUEBA (no mueve nada), para que puedas comparar
su resultado con el de tu macro antes de dejar de usarla.
"""
import traceback
from datetime import datetime

import pandas as pd

import config
from modulos import base_historica, correo_utils, outlook


def cargar_casos_existentes():
    """Junta los casos ya procesados de DOS fuentes:
      1. La hoja 'Base de datos' de tu .xlsm (la misma que revisa la macro)
      2. Todos los Excel que este script ya generó antes en la carpeta Extraccion
    Así, aunque ya no uses la macro, nunca se repite un caso.
    """
    vistos = set()

    if config.RUTA_BASE_HISTORICA:
        try:
            df = pd.read_excel(config.RUTA_BASE_HISTORICA, sheet_name=config.HOJA_BASE_HISTORICA,
                               usecols="A", dtype=str)
            casos = df.iloc[:, 0].dropna().str.strip().str.replace(r"\.0$", "", regex=True)
            vistos |= set(casos)                     # "|=" significa "agregar todos al conjunto"
            print(f"  Base histórica: {len(casos)} casos")
        except Exception as error:
            print(f"  ⚠️ No pude leer la base histórica ({error}). ¿Está abierta en Excel?")

    anteriores = list(config.CARPETA_EXTRACCION.glob("extraccion_*.xlsx"))
    for archivo in anteriores:
        df = pd.read_excel(archivo, dtype={"Caso": str})
        vistos |= set(df["Caso"].dropna().str.strip())
    print(f"  Extracciones anteriores: {len(anteriores)} archivos")
    print(f"  Total casos ya conocidos: {len(vistos)}")
    return vistos


def guardar_excel(filas):
    """Guarda las filas en Extraccion/extraccion_AAAA-MM-DD_HHMM.xlsx y devuelve la ruta."""
    df = pd.DataFrame(filas).sort_values(["Fecha documento", "Caso"])
    config.CARPETA_EXTRACCION.mkdir(parents=True, exist_ok=True)
    ruta = config.CARPETA_EXTRACCION / f"extraccion_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    with pd.ExcelWriter(ruta, engine="openpyxl", datetime_format="DD/MM/YYYY HH:MM:SS") as writer:
        df.to_excel(writer, index=False, sheet_name="Extracción")
        hoja = writer.sheets["Extracción"]
        for columna, ancho in zip("ABC", (18, 22, 95)):
            hoja.column_dimensions[columna].width = ancho
    return ruta


def main():
    modo = "REAL (mueve los correos)" if config.MOVER_A_PROCESADOS else "PRUEBA (solo lee, no mueve nada)"
    print(f"\n=== PASO 2: LEER OUTLOOK ===\nModo: {modo}\n")

    print("Conectando con Outlook...")
    carpeta = outlook.conectar_carpeta(config.CUENTA_OUTLOOK, config.CARPETA_BANDEJA, config.CARPETA_ORIGEN)
    correos = outlook.leer_correos(carpeta)
    print(f"Correos en '{config.CARPETA_ORIGEN}': {len(correos)}")
    if not correos:
        print("No hay nada que procesar.")
        return

    vistos = cargar_casos_existentes()
    filas, a_mover, sin_caso, sin_link, repetidos = [], [], [], [], []
    para_base = {}   # TODOS los casos de la carpeta: si una corrida anterior no alcanzó a escribirlos en la base, se recuperan

    for correo in correos:
        caso = correo_utils.extraer_caso(correo["asunto"])
        if caso is None:
            sin_caso.append(correo["asunto"])   # igual que la macro: estos NO se mueven
            continue

        a_mover.append(correo)
        if caso not in para_base:
            para_base[caso] = (caso, correo["fecha_documento"], correo_utils.extraer_link(correo["html"]))
        if caso in vistos:
            repetidos.append(caso)
            continue
        vistos.add(caso)

        link = correo_utils.extraer_link(correo["html"])
        if link is None:
            sin_link.append(caso)
        filas.append({"Caso": caso, "Fecha documento": correo["fecha_documento"], "Link": link})

    # 1) GUARDAR primero...
    ruta = guardar_excel(filas) if filas else None

    # 1b) Agregar los casos nuevos a la hoja "Base de datos" del .xlsm (lo que antes era copiar y pegar)
    agregadas = None
    if para_base and getattr(config, "ACTUALIZAR_BASE_HISTORICA", False) and config.RUTA_BASE_HISTORICA:
        print("Escribiendo en la base histórica (Excel)...")
        try:
            agregadas = base_historica.agregar_filas(
                config.RUTA_BASE_HISTORICA, config.HOJA_BASE_HISTORICA,
                list(para_base.values()),            # la base solo agrega los que no tenga
                config.CARPETA_EXTRACCION / "respaldos_base")
        except Exception as error:
            print(f"  ⚠️ No pude escribir en la base histórica ({error}). Los datos SÍ quedaron en el Excel de extracción.")
            print("     Cierra el archivo 'Control de descargas.xlsm' (y Excel) y vuelve a correr el paso 2: se completa solo.")
            print(traceback.format_exc())

    # 2) ...y solo después MOVER (si algo falla al guardar, los correos siguen en su carpeta)
    movidos, no_movidos = 0, []
    if config.MOVER_A_PROCESADOS and a_mover:
        print(f"Moviendo {len(a_mover)} correos a '{config.CARPETA_PROCESADOS}'...")
        try:
            destino = outlook.obtener_o_crear_subcarpeta(carpeta, config.CARPETA_PROCESADOS)
        except Exception:
            destino = None
            print(f"  ❌ No encuentro ni pude crear la carpeta '{config.CARPETA_PROCESADOS}' dentro de '{config.CARPETA_ORIGEN}'.")
            print(traceback.format_exc())
        if destino is not None:
            for correo in a_mover:
                try:
                    outlook.mover(correo, destino)
                    movidos += 1
                except Exception as error:
                    no_movidos.append((correo["asunto"], error))
                    if outlook.buzon_lleno(error):
                        print("  ❌ El archivo de Outlook (.ost) de este buzón está LLENO: Outlook no deja mover nada.")
                        print("     No se intentan los demás. Los correos se quedan en su carpeta (mañana no se duplican).")
                        no_movidos += [(c["asunto"], error) for c in a_mover[movidos + len(no_movidos):]]
                        break
            if no_movidos:
                print(f"  ⚠️ {len(no_movidos)} correos NO se pudieron mover. Primer error:")
                print(f"     {no_movidos[0][1]!r}")

    print("\n=== RESULTADO ===")
    print(f"  ✅ Casos nuevos extraídos: {len(filas)}")
    print(f"  ♻️  Repetidos (omitidos):       {len(repetidos)}")
    print(f"  ⚠️  Sin caso en el asunto:  {len(sin_caso)}")
    print(f"  ⚠️  Sin link viewmessage:       {len(sin_link)}")
    for asunto in sin_caso:
        print(f"       - revisar a mano: {asunto}")
    for caso in sin_link:
        print(f"       - sin link: {caso}")
    if ruta:
        print(f"\n📄 Excel guardado en: {ruta}")
    if agregadas is not None:
        print(f"🗂️  {agregadas} casos agregados a la hoja '{config.HOJA_BASE_HISTORICA}' (respaldo en Extraccion\\respaldos_base)")
    if config.MOVER_A_PROCESADOS:
        print(f"📦 {movidos} de {len(a_mover)} correos movidos a '{config.CARPETA_PROCESADOS}'")
        if no_movidos:
            print("   Los que no se movieron siguen en la carpeta; vuelve a correr el paso 2 (no se duplican).")
    else:
        print("🧪 MODO PRUEBA: no se movió ningún correo (siguen en su carpeta).")


if __name__ == "__main__":
    main()
