"""
paso3_explorar_portal.py — RECONOCIMIENTO del portal (no descarga nada todavía).

Antes de automatizar los clics necesitamos ver por dentro cómo está construida
la página: dónde está el link del PDF, en qué "frame" vive y a dónde lleva el
botón "Acceso a anexos". Este script:
  1. Toma UN link del último Excel del paso 2 (o el que le pases)
  2. Lo abre en el navegador, espera a que cargue y hace scroll
  3. Guarda foto + HTML de la página y de cada frame
  4. Si encuentra el link de "estadotramite", también abre esa página y la guarda
  5. Escribe un reporte.txt con todos los links y botones que vio

Uso:
  python paso3_explorar_portal.py              -> usa el 1er link del último Excel del paso 2
  python paso3_explorar_portal.py 3            -> usa el 3er link (útil para probar una decisión)
  python paso3_explorar_portal.py "https://..."-> usa ese link exacto
"""
import sys
import time
from datetime import datetime

import pandas as pd
from selenium.webdriver.common.by import By

import config
from modulos import navegador

NAVEGADOR = getattr(config, "NAVEGADOR", "edge")     # si no está en config.py, usa Edge
RUTA_NAVEGADOR = getattr(config, "RUTA_NAVEGADOR", None)


def elegir_link():
    argumento = sys.argv[1] if len(sys.argv) > 1 else "1"
    if argumento.startswith("http"):
        return "manual", argumento

    archivos = sorted(config.CARPETA_EXTRACCION.glob("extraccion_*.xlsx"))
    if not archivos:
        sys.exit("❌ No hay Excel del paso 2 en la carpeta Extraccion. Corre primero el paso 2.")
    df = pd.read_excel(archivos[-1], dtype={"Caso": str}).dropna(subset=["Link"])
    fila = int(argumento) - 1
    if fila >= len(df):
        sys.exit(f"❌ El Excel {archivos[-1].name} solo tiene {len(df)} links.")
    print(f"Usando fila {fila + 1} de {archivos[-1].name}")
    return df.iloc[fila]["Caso"], df.iloc[fila]["Link"]


def _links_en_frames(driver):
    """Devuelve los <a> de la página y de sus frames (un nivel), para buscar 'Acceso a anexos'."""
    driver.switch_to.default_content()
    links = list(driver.find_elements(By.TAG_NAME, "a"))
    for i in range(len(driver.find_elements(By.XPATH, "//iframe | //frame"))):
        driver.switch_to.default_content()
        driver.switch_to.frame(i)
        for a in driver.find_elements(By.TAG_NAME, "a"):
            href = a.get_attribute("href")
            if href and "estadotramite" in href.lower():
                return [a]   # se devuelve en cuanto aparece; leemos su href antes de salir del frame
    driver.switch_to.default_content()
    return links


def main():
    caso, link = elegir_link()
    carpeta = config.CARPETA_EXTRACCION / "exploracion_portal" / f"{datetime.now():%Y-%m-%d_%H%M%S}_{caso}"
    carpeta.mkdir(parents=True, exist_ok=True)
    reporte = [f"Caso: {caso}", f"Link: {link}", f"Navegador: {NAVEGADOR}"]

    print(f"\n=== PASO 3: EXPLORAR EL PORTAL ===\nAbriendo {NAVEGADOR}...")
    try:
        driver = navegador.crear_navegador(carpeta, NAVEGADOR, RUTA_NAVEGADOR)
    except Exception as error:
        print(f"\n❌ No pude abrir {NAVEGADOR}:\n{error}")
        print("\nPrueba: en config.py agrega la línea  NAVEGADOR = \"chrome\"  y vuelve a correr.")
        return

    try:
        driver.get(link)
        print(f"Esperando {config.ESPERA_CARGA_SEGUNDOS} s a que cargue...")
        time.sleep(config.ESPERA_CARGA_SEGUNDOS)
        driver.save_screenshot(str(carpeta / "1_notificacion.png"))
        navegador.volcar_pagina(driver, carpeta, "notificacion", reporte)
        driver.save_screenshot(str(carpeta / "2_notificacion_despues_scroll.png"))

        # --- PRUEBA DE DESCARGA de la notificación (el PDF de "Documentos Adjuntos") ---
        adjuntos = driver.find_elements(By.CSS_SELECTOR, "label.filedownload")
        reporte.append(f"\n=== PRUEBA DE DESCARGA: {len(adjuntos)} adjunto(s) en 'Documentos Adjuntos'")
        if adjuntos:
            antes = {p.name for p in carpeta.iterdir()}
            print(f"Haciendo clic en el adjunto '{adjuntos[0].get_attribute('title')}'...")
            adjuntos[0].click()
            archivo = navegador.esperar_descarga(carpeta, antes)
            resultado = f"✅ descargado: {archivo.name}" if archivo else "❌ no apareció ningún archivo en 30 s"
            print(f"  {resultado}")
            reporte.append(f"  {resultado}")

        # --- Página de Estado Trámite (botón "Acceso a anexos") ---
        destinos = [a.get_attribute("href") for a in _links_en_frames(driver)
                    if "estadotramite" in (a.get_attribute("href") or "").lower()]
        driver.switch_to.default_content()
        if destinos:
            print("Abriendo la página de Estado Trámite (puede tardar)...")
            driver.get(destinos[0])
            cargo = navegador.esperar_sin_spinner(driver, segundos=40)
            time.sleep(2)
            reporte.append(f"\n(Estado Trámite {'cargó' if cargo else 'NO terminó de cargar en 40 s'})")
            driver.save_screenshot(str(carpeta / "3_estado_tramite.png"))
            texto = driver.find_element(By.TAG_NAME, "body").text
            (carpeta / "estado_tramite_texto.txt").write_text(texto, encoding="utf-8")
            navegador.volcar_pagina(driver, carpeta, "estado_tramite", reporte)
            navegador.bajar_al_final(driver)
            driver.save_screenshot(str(carpeta / "4_estado_tramite_abajo.png"))
        else:
            reporte.append("\n(No encontré link a 'estadotramite' en esta página)")

        print("\nDejo el navegador abierto 10 s por si quieres mirar...")
        time.sleep(10)
    finally:
        driver.quit()   # "finally" se ejecuta SIEMPRE, haya error o no: nunca queda un navegador zombie

    (carpeta / "reporte.txt").write_text("\n".join(reporte), encoding="utf-8")
    descargados = [p.name for p in carpeta.iterdir() if p.suffix.lower() in (".pdf", ".eml")]
    print(f"\n✅ Listo. Todo quedó en:\n   {carpeta}")
    print(f"   Archivos descargados durante la prueba: {descargados or 'ninguno (normal, aún no damos clics)'}")
    print("\n👉 Comprime esa carpeta y envíamela para construir la descarga automática.")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        # Si algo falla, el error se muestra Y se guarda en un archivo, para que nunca se pierda
        import traceback
        from pathlib import Path
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n")
        print(detalle)
        archivo = Path(__file__).parent / "error_paso3.txt"
        archivo.write_text(detalle, encoding="utf-8")
        print(f"El error también quedó guardado en: {archivo}")
        input("\nPresiona Enter para cerrar...")
