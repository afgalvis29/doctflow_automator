"""
paso4_reporte.py — Reemplaza: extraer_pdf.py + extraer_pdf_ENTE.py + BUSCARV de fecha
+ homogeneización manual + BUSCARV de sede + formato.

Lee el último control_descargas del paso 3 y, caso por caso:
  DEVOLUCION            -> lee el PDF terminado en 1 (una fila por cada razón)
  DECISIÓN            -> lee el PDF terminado en 5 (decisión) o 6 (aviso) y homogeniza con la tabla
  REQUIERE AL PRESTADOR -> lee el texto guardado de la página Estado Trámite
Todo se cruza por NÚMERO DE CASO, nunca por posición.

Resultado: Reportes/Reporte_documentos_AAAA-MM-DD_HHMM.xlsx con 4 hojas:
  Documentos      -> el reporte completo (filas amarillas = revisar)
  Para revisar -> qué revisar y por qué
  Una hoja por sede -> lista para pegar en cada base (sin Archivo ni Sede)

Uso:  python paso4_reporte.py          (usa el último control real)
      python paso4_reporte.py prueba   (usa el último control de PRUEBA y sus carpetas)
"""
import re
import sys
from datetime import datetime

import pandas as pd
from openpyxl.styles import Border, Font, PatternFill, Side

import config
from modulos import extractores as ex
from modulos.maestro import Maestro

COLUMNAS = ["Contrato", "No Caso", "Fecha", "Expediente", "Caso", "Fecha Rad",
            "Categoría", "Razones devolución", "Archivo", "Sede"]
SIN_CATEGORIA = "REVISAR – sin categoría"


# ------------------------------------------------------------------ entradas
def ultimo_control(prueba):
    patron = "control_descargas_PRUEBA_*.xlsx" if prueba else "control_descargas_2*.xlsx"
    archivos = sorted(config.CARPETA_EXTRACCION.glob(patron))
    if not archivos:
        sys.exit(f"❌ No encontré {patron} en {config.CARPETA_EXTRACCION}. Corre primero el paso 3.")
    print(f"Leyendo {archivos[-1].name}")
    return pd.read_excel(archivos[-1], dtype={"Caso": str})


def cargar_maestro():
    """Sede por contrato (Hoja1) y, si no hay contrato, por cédula o nombre (hoja de personas)."""
    ruta = config.MAESTRO
    if not ruta.exists():
        print(f"  ⚠️ No encuentro el maestro en {ruta}: el Sede quedará en blanco.")
        return None
    try:
        cat = Maestro(ruta, config.HOJA_MAESTRO, getattr(config, "HOJA_PERSONAS", None))
    except Exception as error:
        print(f"  ⚠️ No pude leer el maestro {ruta.name}: {error}")
        return None
    for a in cat.avisos:
        print(f"  ⚠️ {a}")
    print(f"  Maestro: {ruta.name} -> {len(cat.por_id_cliente)} contratos, {len(cat.id_cliente_por_cedula)} cédulas, "
          f"{len(cat.id_cliente_por_nombre)} nombres")
    return cat


def cargar_bases():
    """Bases 'Casos a Socio <Sede>' (para avisos sin contrato). None si no hay o no abren."""
    from modulos.bases_casos import BASES_POR_DEFECTO, BasesCasos
    bases_cfg = getattr(config, "BASES_CASOS", BASES_POR_DEFECTO)
    if not bases_cfg:
        return None
    print("  Leyendo las bases de casos (para los documentos sin contrato)...")
    b = BasesCasos(bases_cfg, getattr(config, "HOJA_BASES_CASOS", "Casos"))
    for a in b.avisos:
        print(f"  ⚠️ {a}")
    if b.leidas:
        print(f"  Bases de casos: {', '.join(b.leidas)}")
    return b if b.leidas else None


def _texto_casos(casos):
    return ", ".join(f"{id_cliente} ({mun})" if mun else id_cliente for id_cliente, mun in sorted(casos))


def completar_sin_contrato(f, bases, maestro, llenar_por_nombre):
    """Para un documento SIN contrato (p. ej. avisos), en este orden:
    1. Referencia del socio (RAD-E) o de la solicitud en las bases de casos -> el caso exacto: se llena.
    2. Nombre completo (bases de casos o maestro) con UN solo ID_CLIENTE -> se llena (si LLENAR_CONTRATO_POR_NOMBRE).
    3. Cédula en el maestro con un solo ID_CLIENTE -> se llena.
    4. Varias cuentas, o un nombre solo parecido -> NO se llena; queda en 'Para revisar' con las opciones."""
    nombre = f["_nombre"]
    if bases:
        casos, como, conflicto = bases.buscar(f["_refsocio"], f["_casos"], nombre)
        if conflicto:
            f["_revisar"].append(f"Ojo: {conflicto}")
        if len(casos) == 1 and not conflicto and (como.startswith("caso") or llenar_por_nombre):
            id_cliente, mun = next(iter(casos))
            f["Contrato"], f["Sede"] = id_cliente, mun
            f["_como"] = como
            return
        if len(casos) > 1 or (casos and conflicto):
            f["_revisar"].append(f"Sin contrato; por {como}: ID_CLIENTE {_texto_casos(casos)} -> confirmar")
            return
    if maestro:
        mun, como, idus = maestro.sede("", f["_cedula"], nombre)
        if len(idus) == 1 and mun and (como == "cédula" or llenar_por_nombre):
            f["Contrato"], f["Sede"], f["_como"] = idus[0], mun, f"{como} en el maestro"
            return
        if idus:
            f["Sede"] = mun
            f["_revisar"].append(f"Sin contrato; por {como} ({f['_cedula'] or nombre}) hay varias cuentas: "
                                 f"ID_CLIENTE {', '.join(idus)}")
            return
    sugerencias = []
    for fuente in (bases, maestro):
        if fuente and nombre:
            sugerencias += [f"{id_cliente} {otro.title()}" + (f" ({mun})" if mun else "")
                            for _, otro, id_cliente, mun in fuente.parecidos(nombre)]
    if sugerencias:
        f["_revisar"].append(f"Sin contrato; '{nombre}' no aparece exacto. Parecidos: "
                             f"{'; '.join(dict.fromkeys(sugerencias))} -> confirmar")
    elif f["_refsocio"] or nombre:
        f["_revisar"].append(f"Sin contrato; no encontré {', '.join(f['_refsocio']) or ''} {nombre} en bases ni maestro")


# ------------------------------------------------------------------ un caso
def fila_base(c, archivo=""):
    return {"Caso": c["Caso"], "Fecha Rad": c["Fecha documento"], "Archivo": archivo,
            "Contrato": "", "No Caso": "", "Fecha": None, "Expediente": "",
            "Categoría": "", "Razones devolución": "", "_revisar": [],
            "_cedula": "", "_nombre": "", "_refsocio": [], "_casos": []}


def buscar_archivo(nombre, carpetas):
    """Busca el PDF en la carpeta de decisiones; si no está, en la de notificaciones. None si no existe."""
    if not nombre:
        return None
    for carpeta in (carpetas["resol"], carpetas["notif"]):
        if (carpeta / nombre).exists():
            return carpeta / nombre
    return None


def asunto_relacionado(pagina, numero):
    """Asunto del bloque 'Caso Relacionado: <numero>' en el texto guardado de Estado Trámite."""
    if not pagina.exists():
        return ""
    m = re.search(rf"Caso Relacionado:\s*{numero}\s*\n\s*Asunto de la comunicación:\s*(.+)",
                  pagina.read_text(encoding="utf-8"))
    return m.group(1).strip() if m else ""


def contar_pdfs(carpeta):
    return len(list(carpeta.glob("*.pdf"))) if carpeta.exists() else "LA CARPETA NO EXISTE"


def procesar(c, carpetas, reglas):
    """Devuelve una LISTA de filas (las devoluciones pueden tener varias razones)."""
    caso = c["Caso"]
    clasif = str(c.get("Clasificación", ""))
    notif = carpetas["notif"] / f"{caso}.pdf"
    f = fila_base(c, notif.name)

    if clasif.startswith("REVISAR"):
        f["Categoría"] = "REVISAR"
        f["_revisar"].append(f"El paso 3 no terminó: {clasif}")
        return [f]

    if clasif == "DEVOLUCION":
        if not notif.exists():
            f["_revisar"].append(f"No encuentro {notif.name} en la carpeta de notificaciones")
            return [f]
        texto = ex.leer_pdf(notif)
        d = ex.extraer_devolucion(texto)
        persona = ex.extraer_persona(texto, config.NOMBRES_NO_CLIENTE)
        f.update(_cedula=persona["cedula"], _nombre=persona["nombre"])
        f.update(Contrato=d["contrato"], **{"No Caso": d["no_caso"]}, Fecha=d["fecha"],
                 Expediente=d["expediente"])
        f["Categoría"] = c.get("Tipo documental") or "Devolución SR incompleto (S)"
        if d["caso_pdf"] != caso:
            f["_revisar"].append(f"El PDF dice caso {d['caso_pdf'] or '(vacío)'}, el correo {caso}")
        if not d["razones"]:
            d["razones"] = ["SIN RAZONES DETECTADAS"]
            f["_revisar"].append("No encontré las razones de la devolución en el PDF")
        filas = []
        for razon in d["razones"]:
            g = dict(f, _revisar=list(f["_revisar"]))
            g["Razones devolución"] = razon
            filas.append(g)
        return filas

    if clasif == "REQUIERE AL PRESTADOR":
        pagina = carpetas["paginas"] / f"{caso}.txt"
        if not pagina.exists():
            f["_revisar"].append("No encuentro el texto guardado de la página Estado Trámite")
            return [f]
        d = ex.extraer_requiere(pagina.read_text(encoding="utf-8"))
        f.update(Contrato=d["contrato"], **{"No Caso": d["no_caso"]}, Fecha=d["fecha"])
        if not d["no_caso"]:
            f["_revisar"].append("No pude leer 'Requiere al proveedor <caso> contrato <n>' — revisar a mano")
        decision = d["asunto"] or "Requiere al proveedor"

    elif clasif == "DECISIÓN":
        nombre = str(c.get("PDF decisión", "") or "").strip()
        if nombre and not nombre.lower().endswith(".pdf"):
            nombre += ".pdf"                       # por si el nombre llegó sin la extensión
        resol = buscar_archivo(nombre, carpetas)
        if resol is None:
            f["_revisar"].append(f"No encuentro {nombre or '(sin nombre)'} en {carpetas['resol']}")
            return [f]
        texto = ex.leer_pdf(resol)
        d = ex.extraer_decision(texto)
        persona = ex.extraer_persona(texto, config.NOMBRES_NO_CLIENTE)
        f.update(_cedula=persona["cedula"], _nombre=persona["nombre"])
        refs = ex.extraer_referencias(texto)
        f.update(_refsocio=refs["refsocio"], _casos=[r for r in refs["casos"] if r != d["no_caso"]])
        f.update(Contrato=d["contrato"], **{"No Caso": d["no_caso"]}, Fecha=d["fecha"],
                 Expediente=d["expediente"])
        if d["no_caso"] != resol.stem:
            f["_revisar"].append(f"El PDF dice decisión {d['no_caso'] or '(vacío)'}, el archivo {resol.name}")
        if not d["expediente"] and notif.exists():
            # la decisión a veces no trae el expediente: se busca en la notificación (el PDF que termina en 1)
            d["expediente"] = ex.expediente(ex.leer_pdf(notif))
            f["Expediente"] = d["expediente"]
        if not d["expediente"]:
            f["_revisar"].append("Sin número de expediente (ni en la decisión ni en la notificación): revisar en el portal")
        if not d["decision"]:
            f["_revisar"].append("No encontré el DECIDE de la decisión")
        decision = d["decision"]
    else:
        f["_revisar"].append(f"Clasificación desconocida: {clasif}")
        return [f]

    # --- Homogeneización con la tabla (decisiones, avisos y requiere al proveedor)
    regla = ex.homogeneizar(decision, reglas)
    if regla is None and clasif == "DECISIÓN":
        # Plan B (avisos): usar el asunto del documento en la página Estado Trámite,
        # p. ej. "Aviso de trámite suspensión SR ..."
        asunto = asunto_relacionado(carpetas["paginas"] / f"{caso}.txt", resol.stem)
        if asunto:
            regla = ex.homogeneizar(asunto, reglas)
            decision = decision or asunto
    if regla is None:
        f["Categoría"] = SIN_CATEGORIA
        f["_revisar"].append(f"Ninguna regla de reglas_categorias.xlsx coincide. Texto: {decision[:150]}")
    else:
        f["Categoría"] = regla["categoria"]
        f["Razones devolución"] = regla["razon_devolucion"]
        if str(regla.get("revisar_razon", "")).strip().upper() == "SI":
            f["_revisar"].append(f"Confirmar la razón ('{regla['busca_texto']}' no siempre tiene la misma razón)")
    return [f]


# ------------------------------------------------------------------ documento
def dar_formato(hoja, filas_amarillas=()):
    """Encabezado azul con letra blanca, bordes en todas las celdas, anchos y encabezado fijo."""
    delgado = Side(style="thin", color="999999")
    borde = Border(left=delgado, right=delgado, top=delgado, bottom=delgado)
    amarillo = PatternFill("solid", fgColor="FFF2CC")
    for celda in hoja[1]:
        celda.fill = PatternFill("solid", fgColor="1F4E78")
        celda.font = Font(bold=True, color="FFFFFF")
    for fila in hoja.iter_rows():
        for celda in fila:
            celda.border = borde
            if celda.row in filas_amarillas:
                celda.fill = amarillo
    for columna in hoja.columns:
        largo = max(len(str(c.value)) if c.value is not None else 0 for c in columna)
        hoja.column_dimensions[columna[0].column_letter].width = min(max(12, largo + 2), 60)
    hoja.freeze_panes = "A2"


def main():
    prueba = len(sys.argv) > 1 and sys.argv[1].lower() == "prueba"
    print(f"\n=== PASO 4: EXTRAER Y ARMAR EL REPORTE ({'PRUEBA' if prueba else 'REAL'}) ===")
    if prueba:
        base = config.CARPETA_EXTRACCION / "prueba_descargas"
        carpetas = {"notif": base / "Descarga Documentos", "resol": base / "Descarga Decisiones"}
    else:
        carpetas = {"notif": config.CARPETA_NOTIFICACIONES, "resol": config.CARPETA_DECISIONES}
    carpetas["paginas"] = config.CARPETA_EXTRACCION / "paginas_estado_tramite"

    print(f"  Carpeta notificaciones: {carpetas['notif']}  ->  {contar_pdfs(carpetas['notif'])} PDF")
    print(f"  Carpeta decisiones:   {carpetas['resol']}  ->  {contar_pdfs(carpetas['resol'])} PDF")
    control = ultimo_control(prueba)
    reglas = pd.read_excel(config.TABLA_MOTIVOS)
    maestro = cargar_maestro()

    filas = []
    for _, c in control.iterrows():
        try:
            nuevas = procesar(c, carpetas, reglas)
        except Exception as error:                    # un PDF dañado no detiene el reporte
            nuevas = [fila_base(c)]
            nuevas[0]["_revisar"].append(f"Error leyendo: {type(error).__name__}: {error}")
        filas.extend(nuevas)
        print(f"  {c['Caso']}: {nuevas[0]['Categoría'] or '?'}"
              f"{'  ⚠️' if any(n['_revisar'] for n in nuevas) else ''}")

    bases = cargar_bases() if any(not f["Contrato"] for f in filas) else None
    llenar = getattr(config, "LLENAR_CONTRATO_POR_NOMBRE", True)
    for f in filas:
        f["Sede"] = ""
        if not f["Contrato"]:
            completar_sin_contrato(f, bases, maestro, llenar)
        if maestro and f["Contrato"] and not f["Sede"]:
            mun, como, idus = maestro.sede(f["Contrato"], f["_cedula"], f["_nombre"])
            f["Sede"] = mun
            if f["Contrato"] and not mun:
                f["_revisar"].append(f"El contrato {f['Contrato']} no está en el maestro")
        if not f["Contrato"] and not f["_revisar"]:      # solo si no hay ya otro problema que lo explique
            f["_revisar"].append("Sin contrato")

    df = pd.DataFrame(filas)
    revisar = df[df["_revisar"].map(bool)]
    tabla_revisar = pd.DataFrame({"Caso": revisar["Caso"],
                                  "Qué revisar": revisar["_revisar"].map(" | ".join)}).drop_duplicates()
    if "_como" not in df:
        df["_como"] = None
    hallados = df[df["_como"].notna()]
    tabla_hallados = pd.DataFrame({"Caso": hallados["Caso"], "Contrato": hallados["Contrato"],
                                   "Sede": hallados["Sede"], "Nombre en el documento": hallados["_nombre"],
                                   "Cómo se encontró": hallados["_como"]}).drop_duplicates()
    df = df[COLUMNAS]

    config.CARPETA_REPORTES.mkdir(parents=True, exist_ok=True)
    ruta = config.CARPETA_REPORTES / f"Reporte_documentos_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    with pd.ExcelWriter(ruta, engine="openpyxl", date_format="DD/MM/YYYY",
                        datetime_format="DD/MM/YYYY HH:MM:SS") as writer:
        df.to_excel(writer, index=False, sheet_name="Documentos")
        tabla_revisar.to_excel(writer, index=False, sheet_name="Para revisar")
        if len(tabla_hallados):
            tabla_hallados.to_excel(writer, index=False, sheet_name="Contratos completados")
            dar_formato(writer.sheets["Contratos completados"])
        sedes_reporte = sorted(m for m in df["Sede"].unique() if m)   # una hoja por sede encontrado
        for sede in sedes_reporte:
            parte = df[df["Sede"] == sede].drop(columns=["Archivo", "Sede"])
            parte.to_excel(writer, index=False, sheet_name=sede[:31])
        amarillas = {i + 2 for i in revisar.index}           # +2: encabezado y Excel cuenta desde 1
        dar_formato(writer.sheets["Documentos"], amarillas)
        for nombre in ["Para revisar"] + [m[:31] for m in sedes_reporte]:
            dar_formato(writer.sheets[nombre])
        writer.sheets["Documentos"].auto_filter.ref = writer.sheets["Documentos"].dimensions

    print("\n=== RESUMEN ===")
    print(df["Categoría"].value_counts().to_string())
    print(f"\n  Por sede: {df['Sede'].replace('', '(sin sede)').value_counts().to_dict()}")
    if len(tabla_hallados):
        print(f"  ✅ Contratos completados sin estar en el documento: {len(tabla_hallados)} "
              f"(hoja 'Contratos completados': cómo se encontró cada uno)")
    print(f"  ⚠️ Filas para revisar: {len(revisar)}  (en amarillo y en la hoja 'Para revisar')")
    print(f"\n📄 Reporte: {ruta}")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        from pathlib import Path
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n\n" + detalle)
        (Path(__file__).parent / "error_paso4.txt").write_text(detalle, encoding="utf-8")
        input("\nPresiona Enter para cerrar...")
