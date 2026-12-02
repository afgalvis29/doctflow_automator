"""
navegador.py — Todo lo que controla el navegador (Selenium) vive SOLO aquí.

Selenium es gratis y de código abierto. Desde la versión 4.6 descarga solo el
"driver" (el programa puente entre Python y Chrome/Edge), así que no hay que
instalar nada a mano.
"""
import time
from pathlib import Path

from selenium import webdriver
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

EXTENSIONES_TEMPORALES = (".crdownload", ".tmp", ".part")   # archivos "a medio bajar"


# Carpeta donde puedes dejar el driver a mano (auto_documentos\driver\msedgedriver.exe).
# Sirve cuando la red de la empresa no deja que Selenium lo descargue solo.
CARPETA_DRIVER = Path(__file__).resolve().parent.parent / "driver"


def _driver_local(navegador):
    """Busca un driver ya descargado: primero en auto_documentos\\driver, luego en la caché de Selenium."""
    nombre = "msedgedriver.exe" if navegador == "edge" else "chromedriver.exe"
    a_mano = CARPETA_DRIVER / nombre
    if a_mano.exists():
        return a_mano
    cache = Path.home() / ".cache" / "selenium" / ("msedgedriver" if navegador == "edge" else "chromedriver")
    if cache.exists():
        encontrados = sorted(cache.rglob(nombre), key=lambda p: p.stat().st_mtime, reverse=True)
        if encontrados:
            return encontrados[0]
    return None


def _abrir(navegador, opciones, ruta_driver=None):
    if navegador == "edge":
        from selenium.webdriver.edge.service import Service
        servicio = Service(executable_path=str(ruta_driver)) if ruta_driver else None
        return webdriver.Edge(options=opciones, service=servicio)
    from selenium.webdriver.chrome.service import Service
    servicio = Service(executable_path=str(ruta_driver)) if ruta_driver else None
    return webdriver.Chrome(options=opciones, service=servicio)


def crear_navegador(carpeta_descargas, navegador="edge", ruta_navegador=None):
    """Abre Chrome o Edge configurado para descargar PDFs SIN preguntar, en carpeta_descargas.

    1) Intenta que Selenium baje el driver solo (necesita internet libre).
    2) Si la red lo bloquea, usa el driver que dejaste en auto_documentos\\driver.
    """
    preferencias = {
        "download.default_directory": str(carpeta_descargas),
        "download.prompt_for_download": False,        # no preguntar "¿dónde guardar?"
        "plugins.always_open_pdf_externally": True,   # descargar el PDF en vez de abrirlo en el visor
    }
    opciones = webdriver.EdgeOptions() if navegador == "edge" else webdriver.ChromeOptions()
    preferencias["https_only_mode_enabled"] = False     # no forzar HTTPS (el portal es http)
    opciones.add_experimental_option("prefs", preferencias)
    # Apaga el aviso "Este sitio no admite una conexión segura" (HTTPS-First / HTTPS automático)
    opciones.add_argument("--disable-features=HttpsUpgrades,HttpsFirstModeV2,HttpsFirstBalancedMode,"
                          "HttpsFirstBalancedModeAutoEnable,HttpsFirstModeV2ForEngagedSites,"
                          "HttpsFirstModeIncognito,msAutomaticHTTPS")
    if ruta_navegador:                                 # solo si el navegador está en una ruta rara
        opciones.binary_location = str(ruta_navegador)

    try:
        return _abrir(navegador, opciones)
    except Exception as error_auto:
        local = _driver_local(navegador)
        if local is None:
            raise RuntimeError(
                "\n\n⚠ No pude conseguir el driver del navegador (la red bloqueó la descarga automática).\n"
                "  Arreglo (una sola vez):\n"
                "   1. En Edge abre  edge://settings/help  y mira la versión (ej. 157.0.xxxx.xx).\n"
                "   2. Descarga 'msedgedriver' de ESA versión (x64) en:\n"
                "      https://developer.microsoft.com/microsoft-edge/tools/webdriver/\n"
                f"   3. Saca msedgedriver.exe del .zip y ponlo en:\n      {CARPETA_DRIVER}\n"
                "   4. Vuelve a correr el paso.\n"
            ) from error_auto
        print(f"ℹ Descarga automática del driver bloqueada; uso el driver local: {local}")
        try:
            return _abrir(navegador, opciones, local)
        except Exception as error_local:
            raise RuntimeError(
                "\n\n⚠ El driver local no sirve con tu versión de Edge (Edge se actualizó).\n"
                "  Mira la versión en edge://settings/help, baja el msedgedriver de ESA versión y\n"
                f"  reemplaza el que está en:\n      {local}\n"
            ) from error_local


def saltar_aviso_http(driver):
    """Si sale el aviso "Este sitio no admite una conexión segura", hace clic en "Continuar al sitio".

    Es un plan B: normalmente el aviso ya viene apagado desde crear_navegador.
    Revisa una sola vez (driver.get ya esperó a que la página cargara), así no demora nada.
    """
    try:
        botones = driver.find_elements(By.ID, "proceed-button")
        if not botones:
            botones = driver.find_elements(By.XPATH, "//button[contains(normalize-space(.), 'Continuar al sitio')]")
        if botones:
            driver.execute_script("arguments[0].click();", botones[0])
            time.sleep(1.5)
            return True
    except Exception:
        pass
    return False


def ir(driver, url):
    """Abre la URL y salta el aviso de conexión no segura si aparece."""
    driver.get(url)
    saltar_aviso_http(driver)


def bajar_al_final(driver):
    """Hace scroll hasta abajo (como tú lo haces con la rueda del mouse)."""
    driver.execute_script("if (document.body) window.scrollTo(0, document.body.scrollHeight);")


def volcar_pagina(driver, carpeta, nombre, reporte, nivel=0, max_nivel=3):
    """Guarda el HTML de la página actual y anota sus links, botones y frames.

    Si la página tiene "frames" (páginas dentro de la página, como el recuadro
    que tienes que clickear), entra a cada uno y repite lo mismo.
    A esto se le llama una función RECURSIVA: una función que se llama a sí misma.
    """
    bajar_al_final(driver)
    time.sleep(1)
    (carpeta / f"{nombre}.html").write_text(driver.page_source, encoding="utf-8")

    sangria = "  " * nivel
    reporte.append(f"\n{sangria}=== {nombre}  (url: {driver.execute_script('return location.href')})")

    for a in driver.find_elements(By.TAG_NAME, "a"):
        texto = (a.text or "").strip().replace("\n", " ")[:70]
        reporte.append(f"{sangria}  LINK   '{texto}' -> {a.get_attribute('href')}")

    botones = driver.find_elements(By.XPATH, "//button | //input[@type='button' or @type='submit']")
    for b in botones:
        texto = (b.text or b.get_attribute("value") or "").strip().replace("\n", " ")[:70]
        onclick = (b.get_attribute("onclick") or "")[:150]
        reporte.append(f"{sangria}  BOTON  '{texto}' id={b.get_attribute('id')} onclick={onclick}")

    # El portal 4-72 NO usa links normales para los adjuntos: usa etiquetas <label> con un
    # atributo "fileid". Por eso las buscamos aparte.
    for d in driver.find_elements(By.XPATH, "//*[@fileid]"):
        reporte.append(f"{sangria}  ADJUNTO '{d.get_attribute('title')}' clase={d.get_attribute('class')} "
                       f"fileid={(d.get_attribute('fileid') or '')[:60]}...")

    # Cualquier elemento cuyo texto mencione un .pdf o .eml (útil en la página de Estado Trámite)
    for e in driver.find_elements(By.XPATH, "//*[not(*) and not(self::script) and (contains(text(), '.pdf') or contains(text(), '.eml'))]"):
        reporte.append(f"{sangria}  ARCHIVO '{e.text.strip()[:70]}' etiqueta=<{e.tag_name}> clase={e.get_attribute('class')}")

    frames = driver.find_elements(By.XPATH, "//iframe | //frame")
    reporte.append(f"{sangria}  FRAMES dentro: {len(frames)}")
    if nivel >= max_nivel:
        return
    for i in range(len(frames)):
        driver.switch_to.frame(i)                       # entrar al frame número i
        volcar_pagina(driver, carpeta, f"{nombre}_frame{i}", reporte, nivel + 1, max_nivel)
        driver.switch_to.parent_frame()                 # volver a la página de afuera


def esperar_sin_spinner(driver, segundos=40):
    """Espera hasta que desaparezca el circulito de "cargando" (clase 'spinner').

    WebDriverWait repite la pregunta cada medio segundo hasta que la respuesta sea
    True o se acabe el tiempo. Es mucho mejor que un sleep fijo: si carga en 3 s,
    sigue en 3 s; si tarda 20 s, espera 20 s.

    La página de Estado Trámite se "redibuja" mientras carga: un elemento que
    encontramos puede desaparecer un instante después (StaleElementReferenceException
    = "referencia vencida"). Por eso le decimos a WebDriverWait que ignore ese error
    y vuelva a preguntar.
    """
    def sin_spinner(d):
        return not any(x.is_displayed() for x in d.find_elements(By.CSS_SELECTOR, ".spinner"))
    try:
        WebDriverWait(driver, segundos, ignored_exceptions=[StaleElementReferenceException]).until(sin_spinner)
        return True
    except TimeoutException:
        return False


def esperar_descarga(carpeta, nombre_esperado, segundos=180):
    """Espera a que aparezca EL archivo esperado (por nombre) completo en la carpeta.

    - Busca el nombre exacto: así un archivo que llega tarde nunca se confunde con otro.
    - Mientras haya un archivo "a medio bajar" (.crdownload / .tmp), sigue esperando
      aunque se pase el tiempo (hasta el doble): con internet lento la descarga avanza
      pero tarda. Devuelve la ruta del archivo o None.
    """
    carpeta = Path(carpeta)
    destino = carpeta / nombre_esperado
    inicio = time.time()
    while True:
        if destino.exists() and destino.stat().st_size > 0:
            time.sleep(0.5)                          # medio segundo extra para que Windows suelte el archivo
            return destino
        transcurrido = time.time() - inicio
        bajando = any(p.name.endswith(EXTENSIONES_TEMPORALES) for p in carpeta.iterdir())
        if transcurrido > segundos and not (bajando and transcurrido < segundos * 2):
            return None
        time.sleep(0.5)


def cambiar_carpeta_descargas(driver, carpeta):
    """Cambia la carpeta de descargas SIN cerrar el navegador.

    Usa una función interna de Chrome/Edge (CDP = Chrome DevTools Protocol).
    Gracias a esto, UN solo Edge guarda las notificaciones en una carpeta y las
    decisiones en otra: ya no hace falta usar Firefox para separarlas.
    """
    driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": str(carpeta)})


def clic_seguro(driver, elemento):
    """Hace clic como una persona; si la página no lo deja, hace el clic por JavaScript.

    Primero mueve la página hasta el elemento (como hacer scroll hasta verlo).
    Si aun así sale 'ElementNotInteractable' (elemento tapado o todavía invisible),
    le pedimos al navegador que dispare el clic directamente con JavaScript.
    """
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", elemento)
    time.sleep(0.3)
    try:
        elemento.click()
    except Exception:
        driver.execute_script("arguments[0].click();", elemento)
