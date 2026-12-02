"""
config_ejemplo.py — Plantilla pública de configuración.

Para usar el proyecto: copia este archivo como config.py y reemplaza los valores de ejemplo.
config.py está en .gitignore: las rutas, cuentas y correos reales nunca se suben al repositorio.
"""
from pathlib import Path

# ---------------- OUTLOOK (paso 2) ----------------
CUENTA_OUTLOOK = "tu_cuenta@empresa.com"
CARPETA_BANDEJA = "Bandeja de entrada"      # carpeta padre de la carpeta de notificaciones
CARPETA_ORIGEN = "Notificaciones"        # donde una regla de Outlook deja los correos
CARPETA_PROCESADOS = "Procesados"           # subcarpeta a donde se mueven ya leídos

# ---------------- CARPETAS DE TRABAJO ----------------
CARPETA_PROYECTO = Path(__file__).parent
CARPETA_BASE = CARPETA_PROYECTO.parent                     # carpeta que contiene el código
CARPETA_NOTIFICACIONES = CARPETA_BASE / "Descarga Documentos"
CARPETA_DECISIONES = CARPETA_BASE / "Descarga Decisiones"
CARPETA_REPORTES = CARPETA_BASE / "Reportes"
CARPETA_EXTRACCION = CARPETA_BASE / "Extraccion"
CARPETA_ONEDRIVE = Path(r"C:\Users\tu_usuario\OneDrive - Empresa")   # raíz de la nube sincronizada
CARPETA_ENTREGAS = CARPETA_ONEDRIVE / "Descargas de documentos"        # paso 5: una carpeta por día

# ---------------- ARCHIVOS DE REFERENCIA ----------------
TABLA_MOTIVOS = CARPETA_PROYECTO / "referencias" / "reglas_categorias.xlsx"
MAESTRO = Path(r"C:\ruta\maestro.xlsx")                  # Excel: contrato -> sede
HOJA_MAESTRO = {"hoja": "Hoja1", "contrato": "ID_CLIENTE", "sede": "SEDE"}
HOJA_PERSONAS = {"hoja": "personas", "contrato": "ID_CLIENTE", "cedula": "Cedula", "nombre": "Nombre"}
NOMBRES_NO_CLIENTE = []          # nombres que aparecen en los PDF pero no son el cliente (ej. apoderados)

# ---------------- PORTAL (paso 3) ----------------
MAX_PESTANAS_SIMULTANEAS = 5     # el portal colapsa con más pestañas
ESPERA_CARGA_SEGUNDOS = 5
NAVEGADOR = "edge"               # "edge" o "chrome"
RUTA_NAVEGADOR = None            # solo si el navegador está en una ruta no estándar

# ---------------- PASO 2 ----------------
MOVER_A_PROCESADOS = False       # False = modo prueba (solo lee) | True = mueve los correos
RUTA_BASE_HISTORICA = None       # Excel con los casos ya procesados (opcional)
HOJA_BASE_HISTORICA = "Base de datos"
ACTUALIZAR_BASE_HISTORICA = True

# ---------------- PASO 5: ENTREGA ----------------
CUENTA_CORREO = "tu_cuenta@empresa.com"            # desde dónde sale el correo del reporte
PARA = ["destinatario@empresa.com"]
CC = []
ONEDRIVE_WEB = "https://empresa-my.sharepoint.com/personal/tu_usuario/Documents"
FORMATO_CARPETA_DIA = "{dd}-{mm}-{aaaa}"
FESTIVOS = ["2026-01-01", "2026-01-12"]           # días no hábiles (formato AAAA-MM-DD)

# ---------------- OPCIONALES (pasos 4, 6 y 7) ----------------
# Si no se definen, el código usa los valores por defecto de cada módulo.
# BASES_CASOS = {"Sede1": r"C:\ruta\Casos Sede1.xlsm"}   # cruce del contrato por caso
# HOJA_BASES_CASOS = "Casos"
# LLENAR_CONTRATO_POR_NOMBRE = True       # si el PDF no trae contrato, intenta por nombre del cliente
# CARPETA_CONSULTAS_DECISIONES = CARPETA_BASE / "consultas_decisiones"   # paso 6
# BASES_DOCUMENTOS = {...}                   # pasos 6 y 7: dónde se archiva el consolidado
# MAX_DESCARGAS_CONSULTA = 60             # paso 6: tope para no ocupar el portal por horas
