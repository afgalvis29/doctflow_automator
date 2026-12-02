"""Menú de DOCFLOW · DESCARGA MASIVA Y REPORTES: escoge el paso a correr (en vez de muchos .bat)."""
import runpy
import sys
import traceback
from datetime import datetime
from pathlib import Path

AQUI = Path(__file__).parent
OPCIONES = [
    ("1", "Verificar carpetas y configuración", "paso1_verificar.py", []),
    ("2", "Leer Outlook (notificaciones con enlace)", "paso2_leer_outlook.py", []),
    ("3", "Descargar PDF del portal (todos)", "paso3_descargar.py", []),
    ("4", "Reintentar solo los pendientes (REVISAR) del paso 3", "paso3_descargar.py", ["pendientes"]),
    ("5", "Armar el reporte", "paso4_reporte.py", []),
    ("6", "ENTREGAR: reporte con fecha, .zip, carpeta compartida y correo", "paso5_entregar.py", []),
    ("7", "CONSULTA: decisiones de una lista de ID_CLIENTE (busca y descarga lo que falte)", "paso6_decisiones_id_cliente.py", []),
    ("8", "ARCHIVO: pasar al consolidado los PDF de los .zip de 'Descargas de documentos' + índice", "paso7_consolidar.py", []),
]


def main():
    while True:
        print("\n" + "=" * 66)
        print(" DOCFLOW · DESCARGA MASIVA Y REPORTES")
        print("=" * 66)
        for k, t, _, _ in OPCIONES:
            print(f"  {k}. {t}")
        print("  0. Salir")
        e = input("\n¿Qué quieres correr? ").strip()
        if e == "0":
            return
        op = next((o for o in OPCIONES if o[0] == e), None)
        if not op:
            print("Opción no válida.")
            continue
        sys.argv = [op[2]] + op[3]
        try:
            runpy.run_path(str(AQUI / op[2]), run_name="__main__")
        except SystemExit as s:
            if s.code not in (None, 0):
                print(s.code)
        except BaseException:
            # Antes la ventana se cerraba sola y no se veía el error. Ahora se muestra y se guarda.
            detalle = traceback.format_exc()
            print("\n❌ ERROR:\n" + detalle)
            archivo = AQUI / f"error_paso{e}.txt"
            try:
                archivo.write_text(f"{datetime.now():%Y-%m-%d %H:%M}\n{detalle}", encoding="utf-8")
                print(f"(El error quedó guardado en {archivo.name}. Pásaselo a Claude.)")
            except Exception:
                pass
        input("\n(Enter para volver al menú)")


if __name__ == "__main__":
    sys.path.insert(0, str(AQUI))
    main()
