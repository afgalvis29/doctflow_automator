"""
portal_fuente.py — Lo que sabemos de CÓMO están construidas las páginas del portal.

Todo lo aprendido en la exploración (paso 3) quedó aquí. Si un día la
Fuente de control cambia su página, este es el único archivo que hay que ajustar.

  Página 1 (4-72 / viewmessage.php)
    - PDF de la notificación:  <label class="filedownload" title="CASO.pdf">
    - Botón "Acceso a anexos": un <a> DENTRO del recuadro (iframe) que lleva a /estadotramite/
  Página 2 (Estado Trámite)
    - Tarda en cargar (círculo con clase "spinner")
    - Cada archivo es un <button> cuyo texto es el nombre: "20268300856765.pdf"
    - El primero es el de la notificación (termina en 1); la decisión es el primer .pdf que termina en 5 (decisión) o 6 (aviso)
"""
import re
import time

from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

PATRON_DECISIÓN = re.compile(r"^(\d{10,}[56])\.pdf$")   # termina en 5 (decisión) o 6 (aviso) + ".pdf"


def esperar_adjunto(driver, segundos=40):
    """Espera a que el PDF de 'Documentos Adjuntos' esté VISIBLE y lo devuelve.

    Ojo: "existir" no es lo mismo que "verse". El portal crea el adjunto escondido
    (su caja se llama 'adjuntoshidden') y lo muestra cuando termina de cargar.
    Hacer clic antes de que se vea produce el error ElementNotInteractableException.
    """
    selector = (By.CSS_SELECTOR, "label.filedownload")
    try:
        return WebDriverWait(driver, segundos).until(EC.visibility_of_element_located(selector))
    except TimeoutException:
        return driver.find_element(*selector)   # existe pero nunca se vio: lo intentamos igual


def link_estado_tramite(driver):
    """Busca el link 'Acceso a anexos' dentro del recuadro (iframe). Devuelve la URL o None."""
    driver.switch_to.default_content()
    try:
        for i in range(len(driver.find_elements(By.TAG_NAME, "iframe"))):
            driver.switch_to.default_content()
            driver.switch_to.frame(i)
            for a in driver.find_elements(By.TAG_NAME, "a"):
                href = a.get_attribute("href") or ""
                if "estadotramite" in href.lower():
                    return href
        return None
    finally:
        driver.switch_to.default_content()


def esperar_texto_completo(driver, segundos=30):
    """Espera a que la página muestre los datos del caso y su primer archivo. Devuelve el texto.

    Que el círculo desaparezca no garantiza que ya se dibujó todo. Esperamos a ver
    "Nombre del tipo documental:" y al menos un nombre de archivo .pdf. Si no aparecen,
    lanzamos un error para que el caso se reintente.
    """
    limite = time.time() + segundos
    while True:
        try:
            texto = driver.find_element(By.TAG_NAME, "body").text
        except StaleElementReferenceException:
            texto = ""
        if "Nombre del tipo documental" in texto and ".pdf" in texto:
            time.sleep(1)                                    # un segundo más para los bloques de abajo
            return driver.find_element(By.TAG_NAME, "body").text
        if time.time() > limite:
            raise TimeoutException("Estado Trámite cargó incompleto (sin datos del caso)")
        time.sleep(1)


def leer_campo(texto, nombre):
    """Lee 'Nombre del campo: valor' del texto de la página Estado Trámite."""
    m = re.search(rf"{re.escape(nombre)}:\s*(.+)", texto)
    return m.group(1).strip() if m else ""


def clasificar(texto):
    """Decide qué es este caso usando el texto de la página Estado Trámite."""
    tipo = leer_campo(texto, "Nombre del tipo documental").lower()
    asunto = leer_campo(texto, "Asunto de la comunicación").lower()
    # Se revisa PRIMERO "requiere al proveedor": su tipo documental también puede decir "Devolución"
    if "requiere al proveedor" in asunto:
        return "REQUIERE AL PRESTADOR"
    if "devoluci" in tipo:
        return "DEVOLUCION"
    return "DECISIÓN"


def boton_decision(driver, segundos=30):
    """Devuelve (boton, nombre_archivo) del primer PDF terminado en 5 o 6, o (None, None).

    La página sigue dibujando botones un rato después de quitar el círculo de carga.
    Por eso no decidimos "no hay PDF terminado en 5 o 6" a la primera: volvemos a mirar
    cada segundo durante `segundos` antes de rendirnos.
    """
    limite = time.time() + segundos
    while True:
        for boton in driver.find_elements(By.CSS_SELECTOR, "button.btn"):
            try:
                nombre = (boton.text or "").strip()
            except StaleElementReferenceException:   # el botón se redibujó: lo buscamos en la próxima vuelta
                continue
            if PATRON_DECISIÓN.match(nombre):
                return boton, nombre
        if time.time() > limite:
            return None, None
        time.sleep(1)
