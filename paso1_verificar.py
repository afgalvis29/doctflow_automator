"""
paso1_verificar.py — Revisa que la configuración esté bien antes de automatizar nada.

Qué hace:
  1. Lee config.py
  2. Revisa que cada carpeta exista (y si no, te ofrece crearla)
  3. Abre la tabla de motivos y te la muestra
"""
import pandas as pd
import config   # <- así se "trae" otro archivo .py: su nombre sin el .py


def revisar_carpeta(nombre, ruta):
    """Imprime si una carpeta existe. Si no existe, la crea."""
    if ruta.exists():
        print(f"  ✅ {nombre}: {ruta}")
    else:
        ruta.mkdir(parents=True, exist_ok=True)
        print(f"  🆕 {nombre}: no existía, la creé en {ruta}")


print("\n=== 1. CARPETAS ===")
carpetas = {
    "Notificaciones (terminan en 1)": config.CARPETA_NOTIFICACIONES,
    "Decisiones (terminan en 5)": config.CARPETA_DECISIONES,
    "Extracción (paso 2)": config.CARPETA_EXTRACCION,
    "Reportes": config.CARPETA_REPORTES,
    "Entregas (paso 5)": config.CARPETA_ENTREGAS,
}
for nombre, ruta in carpetas.items():
    revisar_carpeta(nombre, ruta)

print("\n=== 2. TABLA DE MOTIVOS ===")
if not config.TABLA_MOTIVOS.exists():
    print(f"  ❌ No encuentro la tabla en {config.TABLA_MOTIVOS}")
else:
    motivos = pd.read_excel(config.TABLA_MOTIVOS)
    print(f"  ✅ {len(motivos)} reglas cargadas:\n")
    print(motivos.to_string(index=False))

print("\n=== 3. ARCHIVOS QUE SE BUSCAN SOLOS ===")
for nombre, ruta in [("Maestro (sede)", config.MAESTRO), ("Base histórica", config.RUTA_BASE_HISTORICA)]:
    print(f"  {'✅' if ruta and ruta.exists() else '❌ NO ENCONTRADO'} {nombre}: {ruta}")
print(f"  Mover correos a Procesados: {config.MOVER_A_PROCESADOS}  |  Actualizar base histórica: "
      f"{getattr(config, 'ACTUALIZAR_BASE_HISTORICA', False)}")

print("\n=== 4. OUTLOOK ===")
print(f"  Cuenta: {config.CUENTA_OUTLOOK}")
print(f"  Carpeta que se leerá: {config.CARPETA_ORIGEN} → se moverán a: {config.CARPETA_PROCESADOS}")

print("\n✅ Paso 1 listo. Si todo salió en verde, pasamos al paso 2.")
