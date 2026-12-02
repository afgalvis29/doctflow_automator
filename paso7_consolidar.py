"""
paso7_consolidar.py — Ordena el ARCHIVO de PDF de documentos a partir de los .zip de "Descargas de documentos".

Dos lugares, dos usos (no es repetir por repetir):
  - ARCHIVO (consulta):  sede_b\\documentos\\descarga_documentos          PDF terminados en 1 (notificación / devolución)
                         sede_b\\documentos\\descarga_decisiones_fuente PDF terminados en 5 (decisión) o 6 (aviso)
    -> TODO lo que se ha descargado, un PDF por caso. Aquí busca la opción 7. NO se borra.
  - ENVÍOS (correo):     OneDrive\\Descargas de documentos\\<dd-mm-aaaa>\\  Documentos <fecha>.zip + Decisiones <fecha>.zip
    -> lo que se mandó ese día (el link del correo apunta aquí). NO se borra ni se mueve.

Qué hace (se puede correr las veces que quieras, nunca pisa ni borra nada):
  1. Saca de cada .zip de "Descargas de documentos" los PDF que todavía NO estén en el archivo.
  2. Escribe  sede_b\\documentos\\indice_documentos.xlsx : cada PDF, qué es, de qué fecha/zip viene y si está en el archivo.
  3. Avisa de los .zip vacíos o dañados y de los días sin .zip de decisiones.
Uso:  python paso7_consolidar.py          (normal)
      python paso7_consolidar.py simular  (solo cuenta, no copia nada)
"""
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd

import config

PDF = re.compile(r"^(\d{14})\.pdf$", re.I)
TIPO = {"1": "Notificación / devolución", "5": "Decisión", "6": "Aviso"}


def fecha_carpeta(nombre):
    try:
        return datetime.strptime(nombre, "%d-%m-%Y")
    except ValueError:
        return None


def main():
    simular = len(sys.argv) > 1 and sys.argv[1].lower() == "simular"
    print(f"\n=== ORDENAR EL ARCHIVO DE DOCUMENTOS {'(SIMULACIÓN)' if simular else ''} ===")
    entregas = Path(config.CARPETA_ENTREGAS)
    destino = {"1": Path(config.CARPETA_NOTIFICACIONES), "5": Path(config.CARPETA_DECISIONES),
               "6": Path(config.CARPETA_DECISIONES)}
    for d in set(destino.values()):
        d.mkdir(parents=True, exist_ok=True)
    existentes = {p.name.lower() for d in set(destino.values()) for p in d.glob("*.pdf")}
    print(f"  En el archivo hoy: {len(existentes)} PDF")

    filas, avisos, copiados = [], [], 0
    dias = sorted([c for c in entregas.iterdir() if c.is_dir() and fecha_carpeta(c.name)],
                  key=lambda c: fecha_carpeta(c.name)) if entregas.exists() else []
    for dia in dias:
        zips = sorted(dia.glob("*.zip"))
        if not any("decision" in z.name.lower() for z in zips):
            avisos.append(f"{dia.name}: no hay .zip de decisiones")
        for z in zips:
            try:
                with zipfile.ZipFile(z) as zf:
                    nombres = [n for n in zf.namelist() if n.lower().endswith(".pdf")]
                    if not nombres:
                        avisos.append(f"{dia.name}/{z.name}: .zip vacío")
                    for n in nombres:
                        base = Path(n).name
                        m = PDF.match(base)
                        if not m:
                            filas.append({"PDF": base, "Caso": "", "Tipo": "Otro", "Fecha carpeta": fecha_carpeta(dia.name),
                                          "Zip": f"{dia.name}/{z.name}", "En el archivo": "No (nombre raro)"})
                            continue
                        rad = m.group(1)
                        tipo = rad[-1]
                        estado = "Ya estaba"
                        if base.lower() not in existentes and tipo in destino:
                            estado = "Copiado hoy" if not simular else "Se copiaría"
                            if not simular:
                                (destino[tipo] / base).write_bytes(zf.read(n))
                                copiados += 1
                            existentes.add(base.lower())
                        filas.append({"PDF": base, "Caso": rad, "Tipo": TIPO.get(tipo, "Otro"),
                                      "Fecha carpeta": fecha_carpeta(dia.name), "Zip": f"{dia.name}/{z.name}",
                                      "En el archivo": estado})
            except zipfile.BadZipFile:
                avisos.append(f"{dia.name}/{z.name}: .zip dañado")

    # PDF que están en el archivo pero en ningún .zip (descargados por la opción 7 o el paso 3 sin entregar)
    en_zip = {f["PDF"].lower() for f in filas}
    for d in sorted(set(destino.values())):
        for p in sorted(d.glob("*.pdf")):
            if p.name.lower() not in en_zip:
                m = PDF.match(p.name)
                filas.append({"PDF": p.name, "Caso": m.group(1) if m else "",
                              "Tipo": TIPO.get(m.group(1)[-1], "Otro") if m else "Otro", "Fecha carpeta": None,
                              "Zip": "(solo en el archivo)", "En el archivo": "Sí"})

    indice = pd.DataFrame(filas).drop_duplicates(["PDF", "Zip"])
    resumen = indice.groupby("Tipo").agg(PDF=("PDF", "nunique")).reset_index()
    ruta = Path(config.CARPETA_BASE) / "indice_documentos.xlsx"
    if not simular:
        with pd.ExcelWriter(ruta, engine="openpyxl") as w:
            resumen.to_excel(w, "Resumen", index=False)
            indice.sort_values(["Fecha carpeta", "Zip", "PDF"], na_position="last").to_excel(w, "Índice", index=False)
            pd.DataFrame({"Aviso": avisos or ["Sin avisos"]}).to_excel(w, "Avisos", index=False)

    print(f"  Días con .zip: {len(dias)} ({dias[0].name} a {dias[-1].name})" if dias else "  No hay carpetas de días")
    print(f"  PDF {'que se copiarían' if simular else 'copiados al archivo'}: "
          f"{copiados if not simular else int((indice['En el archivo'] == 'Se copiaría').sum())}")
    print(resumen.to_string(index=False))
    for a in avisos:
        print(f"  ⚠️ {a}")
    if not simular:
        print(f"\n📄 Índice: {ruta}")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n\n" + detalle)
        (Path(__file__).parent / "error_paso7.txt").write_text(detalle, encoding="utf-8")
