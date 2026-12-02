"""
paso3_descargar.py — Reemplaza a Power Automate + las descargas manuales.

Para cada caso del último Excel del paso 2:
  1. Abre el link de 4-72 y descarga el PDF de la notificación  -> carpeta "Descarga Documentos"
  2. Abre "Acceso a anexos" (Estado Trámite), guarda el texto de la página y clasifica:
       DEVOLUCION             -> no descarga nada más (todo está en el primer PDF)
       REQUIERE AL PRESTADOR  -> no descarga nada (los datos salen del texto guardado)
       DECISIÓN / AVISO      -> descarga el PDF que termina en 5 (decisión) o 6 (aviso) -> "Descarga Decisiones"
  3. Escribe un Excel de CONTROL con lo que pasó en cada caso (nada queda "por posición")

Uso:
  python paso3_descargar.py pendientes -> SOLO reintenta los "REVISAR" del último control (rápido)
  python paso3_descargar.py prueba 3   -> solo 3 casos, en carpetas de PRUEBA (no toca las reales)
  python paso3_descargar.py            -> todos, en las carpetas reales
Si un PDF ya existe en la carpeta, no lo vuelve a bajar (puedes re-ejecutar sin miedo).
"""
import sys
import time
from datetime import datetime

import pandas as pd
from selenium.webdriver.common.by import By

import config
from modulos import navegador, portal_fuente

NAVEGADOR = getattr(config, "NAVEGADOR", "edge")
RUTA_NAVEGADOR = getattr(config, "RUTA_NAVEGADOR", None)
INTENTOS = 2          # intentos seguidos por caso
VUELTAS = 2           # al final, los que quedaron en REVISAR se vuelven a intentar automáticamente
ESPERA_PAGINA = 90    # segundos máximos para que cargue Estado Trámite
ESPERA_DESCARGA = 180 # segundos máximos por descarga (se extiende si el archivo sigue bajando)


def ultimo_control():
    archivos = sorted(config.CARPETA_EXTRACCION.glob("control_descargas_2*.xlsx"))
    return (archivos[-1], pd.read_excel(archivos[-1], dtype={"Caso": str})) if archivos else (None, None)


def cargar_pendientes(limite=None, solo_revisar=False):
    if solo_revisar:
        nombre, control = ultimo_control()
        if control is None:
            sys.exit("❌ No hay control_descargas anterior. Corre primero el paso 3 completo.")
        malos = control[control["Clasificación"].astype(str).str.startswith("REVISAR")]["Caso"]
        archivos = sorted(config.CARPETA_EXTRACCION.glob("extraccion_*.xlsx"))
        df = pd.read_excel(archivos[-1], dtype={"Caso": str})
        df = df[df["Caso"].isin(malos)]
        print(f"Reintentando {len(df)} caso(s) en REVISAR de {nombre.name}")
        return df
    archivos = sorted(config.CARPETA_EXTRACCION.glob("extraccion_*.xlsx"))
    if not archivos:
        sys.exit("❌ No hay Excel del paso 2 en la carpeta Extraccion. Corre primero el paso 2.")
    df = pd.read_excel(archivos[-1], dtype={"Caso": str})
    print(f"Leyendo {archivos[-1].name}: {len(df)} casos")
    return df.head(limite) if limite else df


class PaginaNoCargo(Exception):
    """Error propio: lo lanzamos para que el caso se REINTENTE en vez de darse por perdido."""


def descargar(driver, carpeta, elemento, nombre_esperado):
    """Hace clic y espera ESE archivo. Si ya existía, no hace nada. Si no llega, lanza error (=reintento)."""
    if (carpeta / nombre_esperado).exists():
        return "YA EXISTÍA"
    navegador.cambiar_carpeta_descargas(driver, carpeta)
    navegador.clic_seguro(driver, elemento)
    if navegador.esperar_descarga(carpeta, nombre_esperado, segundos=ESPERA_DESCARGA) is None:
        raise PaginaNoCargo(f"{nombre_esperado} no llegó en {ESPERA_DESCARGA} s")
    return "OK"


def procesar(driver, fila, carpetas, r):
    caso = fila["Caso"]
    r["etapa"] = "abrir notificación"

    # --- 1. Notificación (4-72) ---
    navegador.ir(driver, fila["Link"])
    adjunto = portal_fuente.esperar_adjunto(driver)
    nombre = adjunto.get_attribute("title")
    r["PDF notificación"] = nombre
    r["etapa"] = "descargar notificación"
    r["Descarga notificación"] = descargar(driver, carpetas["notif"], adjunto, nombre)
    if nombre != f"{caso}.pdf":
        r["Alerta"] = f"El PDF ({nombre}) no coincide con el caso del correo"

    # --- 2. Estado Trámite ---
    link = portal_fuente.link_estado_tramite(driver)
    r["Link estado trámite"] = link
    if not link:
        r["Clasificación"] = "REVISAR - sin botón 'Acceso a anexos'"
        return r
    r["etapa"] = "abrir estado trámite"
    navegador.ir(driver, link)
    if not navegador.esperar_sin_spinner(driver, segundos=ESPERA_PAGINA):
        raise PaginaNoCargo(f"Estado Trámite no cargó en {ESPERA_PAGINA} s")
    texto = portal_fuente.esperar_texto_completo(driver)
    (carpetas["paginas"] / f"{caso}.txt").write_text(texto, encoding="utf-8")

    r["Tipo documental"] = portal_fuente.leer_campo(texto, "Nombre del tipo documental")
    r["Asunto"] = portal_fuente.leer_campo(texto, "Asunto de la comunicación")
    r["Clasificación"] = portal_fuente.clasificar(texto)

    # --- 3. Decisión (solo si aplica) ---
    if r["Clasificación"] == "DECISIÓN":
        boton, nombre_res = portal_fuente.boton_decision(driver)
        if boton is None:
            r["Clasificación"] = "REVISAR - no hay PDF terminado en 5 o 6"
        else:
            r["etapa"] = "descargar decisión"
            r["PDF decisión"] = nombre_res
            r["Descarga decisión"] = descargar(driver, carpetas["resol"], boton, nombre_res)
    r.pop("etapa", None)
    return r


def procesar_con_reintentos(driver, fila, carpetas, n, total):
    print(f"[{n}/{total}] {fila['Caso']} ...", end=" ", flush=True)
    if pd.isna(fila["Link"]):
        print("sin link")
        return {"Caso": fila["Caso"], "Fecha documento": fila["Fecha documento"],
                "Clasificación": "REVISAR - correo sin link"}
    for intento in range(1, INTENTOS + 1):     # si falla, lo reintenta desde el principio
        r = {"Caso": fila["Caso"], "Fecha documento": fila["Fecha documento"]}
        try:
            procesar(driver, fila, carpetas, r)
            r.pop("etapa", None)
            if intento > 1:
                r["Nota"] = f"Funcionó en el intento {intento}"
            break
        except Exception as error:  # un caso con problemas NO detiene a los demás
            etapa = r.pop("etapa", "?")
            r["Clasificación"] = f"REVISAR - error al {etapa}: {type(error).__name__}"
            r["Detalle error"] = (str(error).strip().splitlines() or [""])[0][:200]
            time.sleep(3)
    print(r.get("Clasificación"))
    return r


def main():
    prueba = len(sys.argv) > 1 and sys.argv[1].lower() == "prueba"
    solo_revisar = len(sys.argv) > 1 and sys.argv[1].lower() == "pendientes"
    limite = int(sys.argv[2]) if prueba and len(sys.argv) > 2 else None

    if prueba:
        base = config.CARPETA_EXTRACCION / "prueba_descargas"
        carpetas = {"notif": base / "Descarga Documentos", "resol": base / "Descarga Decisiones"}
    else:
        carpetas = {"notif": config.CARPETA_NOTIFICACIONES, "resol": config.CARPETA_DECISIONES}
    carpetas["paginas"] = config.CARPETA_EXTRACCION / "paginas_estado_tramite"
    for c in carpetas.values():
        c.mkdir(parents=True, exist_ok=True)

    print(f"\n=== PASO 3: DESCARGAS ({'PRUEBA' if prueba else 'REAL'}) ===")
    _, control_anterior = ultimo_control() if solo_revisar else (None, None)
    pendientes = cargar_pendientes(limite, solo_revisar)
    driver = navegador.crear_navegador(carpetas["notif"], NAVEGADOR, RUTA_NAVEGADOR)
    resultados = {}
    try:
        filas = list(pendientes.iterrows())
        for vuelta in range(1, VUELTAS + 1):
            if vuelta > 1:
                filas = [(i, f) for i, f in filas
                         if str(resultados[f["Caso"]].get("Clasificación", "")).startswith("REVISAR")
                         and not pd.isna(f["Link"])]       # sin link no tiene sentido reintentar
                if not filas:
                    break
                print(f"\n🔁 Vuelta {vuelta}: reintentando {len(filas)} caso(s) que quedaron en REVISAR...")
                time.sleep(10)   # le damos un respiro al portal / a la conexión
            for n, (_, fila) in enumerate(filas, start=1):
                resultados[fila["Caso"]] = procesar_con_reintentos(driver, fila, carpetas, n, len(filas))
    finally:
        driver.quit()
    resultados = list(resultados.values())

    control = pd.DataFrame(resultados)
    if solo_revisar and control_anterior is not None:
        # Se une con el control anterior: las filas reintentadas reemplazan a las viejas
        resto = control_anterior[~control_anterior["Caso"].isin(control["Caso"])]
        orden = control_anterior["Caso"].tolist()
        control = pd.concat([resto, control], ignore_index=True)
        control["_o"] = control["Caso"].map({r: i for i, r in enumerate(orden)})
        control = control.sort_values("_o").drop(columns="_o")
    sufijo = "PRUEBA_" if prueba else ""
    ruta = config.CARPETA_EXTRACCION / f"control_descargas_{sufijo}{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    control.to_excel(ruta, index=False)

    print("\n=== RESUMEN ===")
    print(control["Clasificación"].value_counts().to_string())
    print(f"\n📄 Control guardado en: {ruta}")
    print(f"📁 Notificaciones: {carpetas['notif']}")
    print(f"📁 Decisiones:   {carpetas['resol']}")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        from pathlib import Path
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n\n" + detalle)
        (Path(__file__).parent / "error_paso3.txt").write_text(detalle, encoding="utf-8")
        input("\nPresiona Enter para cerrar...")
