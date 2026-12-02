"""
extractores.py — Lee los PDF y las páginas guardadas y saca los datos de cada documento.

Reemplaza a extraer_pdf.py (devoluciones) y extraer_pdf_ENTE.py (decisiones), con
tres mejoras:
  1. Lee el PDF con x_tolerance=1.5: las palabras ya no salen pegadas
     ("Enlainterposición" -> "En la interposición").
  2. En las decisiones busca el ÚLTIMO "DECIDE:" (el de la decisión). El primero
     que aparece en el documento es una cita de los antecedentes y puede engañar.
  3. Todas las funciones reciben TEXTO y devuelven un diccionario: se pueden probar
     sin tener PDFs reales.
"""
import re
from datetime import datetime

import pdfplumber


def leer_pdf(ruta):
    """Devuelve el texto de todas las páginas del PDF."""
    with pdfplumber.open(ruta) as pdf:
        return "\n".join((pagina.extract_text(x_tolerance=1.5) or "") for pagina in pdf.pages)


def buscar(patron, texto, flags=re.IGNORECASE):
    """Devuelve el grupo 1 del patrón, o "" si no lo encuentra."""
    m = re.search(patron, texto, flags)
    return m.group(1).strip() if m else ""


def a_fecha(texto_fecha):
    """'25/09/2026 11:02:38' -> fecha 25/09/2026 (sin hora). Si no se puede leer, devuelve None."""
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", texto_fecha or "")
    if not m:
        return None
    dia, mes, anio = (int(x) for x in m.groups())
    return datetime(anio, mes, dia)


def limpiar(texto):
    """Une las líneas de un párrafo en una sola y quita espacios dobles."""
    texto = re.sub(r"-\n(?=\d)", "-", texto)       # "RAD-E/4194-\n2026" -> "RAD-E/4194-2026"
    return re.sub(r"\s+", " ", texto).strip(" -–•")


# ---------------------------------------------------------------- DEVOLUCIONES
def extraer_devolucion(texto):
    """Datos de una carta de devolución (la notificación terminada en 1)."""
    datos = {
        "caso_pdf": buscar(r"Caso No\.:\s*(\d+)", texto, 0),          # el de arriba (la carta)
        "no_caso": buscar(r"CASO No\.?[:\s]*(\d+)", texto, 0),        # el de la solicitud
        "fecha": a_fecha(buscar(r"Fecha:?\s*([0-9/: ]+)", texto)),
        "expediente": expediente(texto),
        "contrato": buscar(r"CONTRATO:\s*(\d+)", texto),
    }
    razones = []
    # Misma lógica de tu script original, en el mismo orden
    if "en PDF, el cual deberá contener:" in texto:
        bloque = texto.split("en PDF, el cual deberá contener:")[1]
        razones = [linea.strip() for linea in bloque.split("\n") if re.match(r"\d+\.", linea.strip())]
    elif "se devuelve por la siguiente razón" in texto.lower():
        m = re.search(r"se devuelve por la siguiente razón[:\s]*(.*?)Como se puede observar", texto,
                      re.IGNORECASE | re.DOTALL)
        if m:
            items = re.split(r"\n\s*-\s*", "\n" + m.group(1).strip())
            razones = [limpiar(i) for i in items if len(i.strip()) > 5]
    datos["razones"] = razones
    return datos


# ---------------------------------------------------------------- DECISIONES
def extraer_decision(texto):
    """Datos de una decisión (PDF terminado en 5) o de un aviso (terminado en 6) del portal."""
    plano = re.sub(r"\s+", " ", texto)
    datos = {
        "no_caso": buscar(r"No\.\s*DOC\s*[-–—]\s*(\d+)", plano),
        "fecha": a_fecha(buscar(r"DOC\s*[-–—]\s*\d+\s+DEL\s+([0-9/]+)", plano)),   # fecha de firma (título)
        "expediente": expediente(plano),
        "contrato": buscar(r"(?:contrato\s*No\.?|cuenta\s*contrato)\s*:?\s*(\d+)", plano),
        "decision": "",
    }
    # La decisión es el ÚLTIMO "DECIDE:" (decisiones) o "DISPONE:" (avisos), en mayúsculas,
    # hasta el punto segundo / parágrafo
    resto = _texto_decide(plano)
    if resto is not None:
        corte = re.search(r"PUNTO\s*SEGUNDO|PAR[AÁ]GRAFO", resto, re.IGNORECASE)
        datos["decision"] = _sin_encabezados(resto[: corte.start() if corte else 1500])[:1500].strip()
    return datos


# encabezado/pie que se cuela al cambiar de página: "20268300000000 Página 13 de 13", "PU-F-015 V.8 Página 1 de 13"
ENCABEZADO = re.compile(r"(?:\b\d{14}|PU-F-\d+\s+V\.\d+)\s+P[áa]gina\s+\d+\s+de\s+\d+\b")


def _sin_encabezados(t):
    return re.sub(r"\s+", " ", ENCABEZADO.sub(" ", t))


def _texto_decide(plano):
    """Texto desde el PUNTO PRIMERO del ÚLTIMO 'DECIDE:' (decisiones) o 'DISPONE' (avisos).
    Si entre el DECIDE y el PUNTO hay un salto de página (encabezado, pie de página, nota al pie),
    lo salta: busca el PUNTO PRIMERO en los 800 caracteres siguientes."""
    directos = list(re.finditer(r"(?:DECIDE|DISPONE)\s*:?\s*(?=PUNTO)", plano))   # en los avisos va sin ":"
    con_salto = []
    for m in re.finditer(r"(?:DECIDE|DISPONE)\s*:?", plano):
        a = re.search(r"PUNTO\s+PRIMERO", plano[m.end(): m.end() + 800], re.IGNORECASE)
        if a:
            con_salto.append(m.end() + a.start())
    inicios = [m.end() for m in directos] + con_salto
    return plano[max(inicios):] if inicios else None


def expediente(texto):
    """Número de expediente: 'Expediente No. 2026830000000009E' o 'EXPEDIENTE: 2026830000000056E'.
    Debe tener números (si dice 'Expediente No.' y nada más, devuelve '')."""
    plano = re.sub(r"\s+", " ", texto or "")
    m = re.search(r"expediente\s*(?:No\.?|N[°ºo]\.?)?\s*:?\s*(\d{8,}[A-Z]?)\b", plano, re.IGNORECASE)
    return m.group(1) if m else ""


# ---------------------------------------------------------------- REQUIERE AL PRESTADOR
def extraer_requiere(texto_pagina):
    """Datos de un 'Requiere al proveedor' desde el texto de la página Estado Trámite."""
    m = re.search(r"Requiere al proveedor\s+(\d{10,})\s+contrato\s+(\d+)", texto_pagina, re.IGNORECASE)
    return {
        "no_caso": m.group(1) if m else "",
        "contrato": m.group(2) if m else "",
        "fecha": a_fecha(buscar(r"Fecha del caso:\s*([0-9/]+)", texto_pagina)),
        "asunto": buscar(r"Asunto de la comunicación:\s*(.+)", texto_pagina),
    }


# ---------------------------------------------------------------- TABLA DE MOTIVOS
def homogeneizar(texto_decision, reglas):
    """Busca las palabras de la tabla de motivos en el texto y devuelve la regla que aplica.

    Gana la palabra que aparece PRIMERO en el texto (la decisión principal va al inicio
    del punto primero). Si dos aparecen en el mismo lugar, gana la de menor 'orden'.
    `reglas` es la tabla reglas_categorias.xlsx leída con pandas. Devuelve una fila o None.
    """
    texto = (texto_decision or "").upper()
    mejor, mejor_pos = None, None
    for _, regla in reglas.sort_values("orden").iterrows():
        pos = texto.find(str(regla["busca_texto"]).upper().strip())
        if pos >= 0 and (mejor_pos is None or pos < mejor_pos):
            mejor, mejor_pos = regla, pos
    return mejor


# ---------------------------------------------------------------- PERSONA (para buscar el sede)
def extraer_persona(texto, no_cliente=()):
    """Cédula y nombre del cliente, para cuando el documento no trae contrato.
    Ignora los nombres de `no_cliente` (los apoderados de la empresa)."""
    plano = re.sub(r"\s+", " ", texto or "")
    excluir = {_sin_tildes(n) for n in no_cliente}
    ced = re.search(r"(?:c[eé]dula(?:\s+de\s+ciudadan[ií]a)?|C\.\s?C\.)\s*(?:No\.?|N[°o]\.?|n[uú]mero)?\s*:?\s*"
                    r"(\d{1,3}(?:\.\d{3}){1,3}|\d{6,12})", plano, re.IGNORECASE)
    nombre = ""
    patrones = [
        r"apoderad[oa]\s+(?:judicial\s+)?de(?:l|\s+la)?\s+(?:se[ñn]or(?:a)?|client[e])?\s*([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ]{5,70}?)(?=,|\s+identificad|\s+con\s|\s+respecto|\s+quien)",
        r"(?:se[ñn]or(?:a)?|client[e]|solicitante|peticionari[oa])\s+([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ]{5,70}?)(?=,|\s+identificad|\s+con\s|\s+respecto|\s+quien)",
    ]
    for patron in patrones:
        for m in re.finditer(patron, plano):
            candidato = m.group(1).strip()
            if _sin_tildes(candidato) not in excluir and len(candidato.split()) >= 2:
                nombre = candidato
                break
        if nombre:
            break
    return {"cedula": re.sub(r"\D", "", ced.group(1)) if ced else "", "nombre": nombre}


def extraer_referencias(texto):
    """Casos que permiten ubicar el caso cuando el documento no trae contrato (avisos):
    refsocio       -> respuestas de Socio citadas ('RAD-E/22114-2026')
    casos -> casos de 14 dígitos de la solicitud ante el portal ('bajo el caso No.2026...')"""
    plano = re.sub(r"\s+", " ", texto or "")
    refsocio = re.findall(r"RAD-?\s*E\s*/?\s*\d+\s*-\s*\d{4}", plano, re.IGNORECASE)
    rad = re.findall(r"radicad[oa]s?\s*(?:No\.?|N[°o]\.?|n[uú]mero)?\s*:?\s*(\d{14})", plano, re.IGNORECASE)
    return {"refsocio": list(dict.fromkeys(refsocio)), "casos": list(dict.fromkeys(rad))}


def _sin_tildes(t):
    import unicodedata
    return " ".join(unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().upper().split())
