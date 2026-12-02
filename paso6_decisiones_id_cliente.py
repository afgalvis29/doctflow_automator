"""
paso6_decisiones_id_cliente.py — Encuentra las decisiones del portal de una lista de ID_CLIENTE (consultas de otras áreas).

NO es parte del proceso diario: no lee Outlook, no toca la "Base de datos" del .xlsm, no crea reportes ni
controles del día (por eso los pasos 3, 4 y 5 siguen igual).

Cómo se usa (menú opción 7):
  1. Pon en  sede_b\\documentos\\consultas_decisiones\\insumos\\  un Excel o txt con los ID_CLIENTE
     (columna "ID_CLIENTE"; si trae el caso de el documento, también se usa).
  2. Corre la opción 7 y escoge el archivo.
  3. Para cada ID_CLIENTE busca TODOS sus documentos (bases consolidadas + reportes diarios + el insumo),
     y para cada documento busca el PDF de la decisión en nuestro consolidado (carpetas y .zip).
  4. Lo que no esté, te pregunta si lo descarga del portal (igual que el paso 3). Lo descargado queda en las
     carpetas de siempre (descarga_documentos / descarga_decisiones_fuente), así el consolidado crece solo.
  5. Deja una carpeta  consultas_decisiones\\<fecha>_<insumo>\\  con:
       Decisiones_<insumo>.xlsx   (hoja "Por ID_CLIENTE" para responder y "Todas los documentos" para revisar)
       pdf\\<ID_CLIENTE>_<decisión>.pdf  y un .zip listo para adjuntar o compartir.
Uso directo:  python paso6_decisiones_id_cliente.py            (normal)
              python paso6_decisiones_id_cliente.py prueba     (lo que descargue va a la carpeta de la consulta, no al consolidado)
"""
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

import config
from modulos import consolidado_documentos as cs

CARPETA = getattr(config, "CARPETA_CONSULTAS_DECISIONES", config.CARPETA_BASE / "consultas_decisiones")
INSUMOS = CARPETA / "insumos"
BASES = getattr(config, "BASES_DOCUMENTOS", cs.BASES_DOCUMENTOS_POR_DEFECTO)
MAX_DESCARGAS = getattr(config, "MAX_DESCARGAS_CONSULTA", 60)      # para no tener el portal ocupado horas


def preguntar(texto, defecto=""):
    r = input(f"{texto}" + (f" (Enter = {defecto})" if defecto else "") + ": ").strip()
    return r or defecto


def elegir_insumo():
    INSUMOS.mkdir(parents=True, exist_ok=True)
    archivos = sorted([p for p in INSUMOS.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".txt", ".csv")
                       and not p.name.startswith("~$")], key=lambda p: p.stat().st_mtime, reverse=True)
    if not archivos:
        sys.exit(f"❌ No hay archivos en {INSUMOS}\n   Pon ahí un Excel o txt con los ID_CLIENTE y vuelve a correr.")
    print("\nArchivos en insumos (el más reciente primero):")
    for i, p in enumerate(archivos, 1):
        print(f"  {i}. {p.name}")
    k = preguntar("¿Cuál?", "1")
    if not k.isdigit() or not 1 <= int(k) <= len(archivos):
        sys.exit("Opción no válida.")
    return archivos[int(k) - 1]


def cargar_documentos(insumo):
    """Todas los documentos conocidas de los ID_CLIENTE pedidos."""
    idus = {f["ID_CLIENTE"] for f in insumo}
    filas, avisos = [], []
    for sede, ruta in BASES.items():
        try:
            print(f"  Leyendo base consolidada de {sede}...", flush=True)
            filas += cs.documentos_de_libro(cs.leer_libro(ruta), f"Base consolidada {sede}", sede)
        except Exception as e:
            avisos.append(f"No pude abrir la base consolidada de {sede} ({type(e).__name__}). "
                          f"Ábrela en tu Excel de escritorio y vuelve a correr; mientras tanto uso los reportes diarios.")
    print("  Leyendo reportes diarios...", flush=True)
    filas += cs.reportes_diarios(config.CARPETA_REPORTES)
    for f in insumo:                                   # lo que trae el insumo (ej. tabla de otra área) también cuenta
        if f["Caso documento"]:
            filas.append({"ID_CLIENTE": f["ID_CLIENTE"], "Sede": f["Sede"], "Fecha documento": None,
                          "Caso documento": f["Caso documento"], "Decisión": "", "Fecha decisión": None,
                          "Expediente": "", "Motivo": "", "Razones": "", "Fuente": "Insumo de la consulta"})
    df = pd.DataFrame(filas)
    if df.empty:
        return df, avisos
    df = df[df["ID_CLIENTE"].isin(idus)].copy()
    # una fila por caso de documento: se junta lo que sabe cada fuente
    juntas = {}
    for r in df.to_dict("records"):
        k = (r["ID_CLIENTE"], r["Caso documento"])
        if k not in juntas:
            juntas[k] = dict(r)
            continue
        j = juntas[k]
        for c in ("Sede", "Fecha documento", "Decisión", "Fecha decisión", "Expediente", "Motivo", "Razones"):
            vacio = j[c] is None or (isinstance(j[c], float) and pd.isna(j[c])) or str(j[c]) == ""
            if vacio and r[c] is not None and str(r[c]) != "":
                j[c] = r[c]
        if r["Fuente"] not in j["Fuente"]:
            j["Fuente"] += f" | {r['Fuente']}"
    return pd.DataFrame(list(juntas.values())), avisos


def ubicar_todo(df, controles, pdfs, zips, links):
    """Llena Tipo, PDF decisión, Dónde está y Link para cada documento."""
    tipos, pdf_res, donde, rutas, link, link_et, accion = [], [], [], [], [], [], []
    for _, r in df.iterrows():
        ctl = controles.get(r["Caso documento"], {})
        tipo = cs.tipo_por_motivo(r["Motivo"], r["Razones"])
        clas = ctl.get("Clasificación", "")
        if clas and not clas.upper().startswith("REVISAR"):
            tipo = {"DECISIÓN": "DECISIÓN", "DEVOLUCION": "DEVOLUCION"}.get(clas.upper(), clas.upper())
        nombre = ctl.get("PDF decisión") or (f"{r['Decisión']}.pdf" if r["Decisión"] else "")
        lugar, ruta = cs.ubicar(nombre, pdfs, zips)
        tipos.append(tipo or "SIN DATO")
        pdf_res.append(nombre)
        donde.append({"Carpeta": "En el consolidado (carpeta)", "Zip": "En un .zip de Descargas de documentos"}.get(lugar, ""))
        rutas.append(ruta)
        link.append(links.get(r["Caso documento"], ""))
        link_et.append(ctl.get("Link estado trámite", ""))
        if lugar:
            accion.append("")
        elif tipo in ("DEVOLUCION", "REQUIERE AL PRESTADOR"):
            accion.append("No aplica (no trae decisión)")
        elif links.get(r["Caso documento"]):
            accion.append("DESCARGAR")
        else:
            accion.append("Sin link: buscar el correo de 4-72 de ese caso")
    df = df.copy()
    df["Tipo"], df["PDF decisión"], df["Dónde está"] = tipos, pdf_res, donde
    df["_ruta"], df["Link 4-72"], df["Link estado trámite"], df["Acción"] = rutas, link, link_et, accion
    return df


def descargar(df, prueba, carpeta_consulta):
    """Descarga del portal los documentos marcadas DESCARGAR, con el mismo código del paso 3."""
    import paso3_descargar as p3
    from modulos import navegador
    pend = df[df["Acción"] == "DESCARGAR"].drop_duplicates("Caso documento")
    if pend.empty:
        return df, []
    if len(pend) > MAX_DESCARGAS:
        print(f"  ⚠️ Son {len(pend)}; descargo las primeras {MAX_DESCARGAS} (MAX_DESCARGAS_CONSULTA en config.py).")
        pend = pend.head(MAX_DESCARGAS)
    if prueba:
        carpetas = {"notif": carpeta_consulta / "descargas_prueba" / "notificaciones",
                    "resol": carpeta_consulta / "descargas_prueba" / "decisiones"}
    else:
        carpetas = {"notif": config.CARPETA_NOTIFICACIONES, "resol": config.CARPETA_DECISIONES}
    carpetas["paginas"] = config.CARPETA_EXTRACCION / "paginas_estado_tramite"
    for c in carpetas.values():
        c.mkdir(parents=True, exist_ok=True)
    driver = navegador.crear_navegador(carpetas["notif"], p3.NAVEGADOR, p3.RUTA_NAVEGADOR)
    resultados = []
    try:
        filas = [pd.Series({"Caso": r["Caso documento"], "Fecha documento": r["Fecha documento"], "Link": r["Link 4-72"]})
                 for _, r in pend.iterrows()]
        for vuelta in (1, 2):
            if vuelta == 2:
                malos = {x["Caso"] for x in resultados if str(x.get("Clasificación", "")).startswith("REVISAR")}
                filas = [f for f in filas if f["Caso"] in malos]
                if not filas:
                    break
                print(f"\n🔁 Reintentando {len(filas)} que quedaron en REVISAR...")
                time.sleep(10)
                resultados = [x for x in resultados if x["Caso"] not in malos]
            for n, f in enumerate(filas, 1):
                resultados.append(p3.procesar_con_reintentos(driver, f, carpetas, n, len(filas)))
    finally:
        driver.quit()
    por_rad = {x["Caso"]: x for x in resultados}
    df = df.copy()
    for i, r in df.iterrows():
        x = por_rad.get(r["Caso documento"])
        if not x:
            continue
        clas = str(x.get("Clasificación", ""))
        df.at[i, "Link estado trámite"] = x.get("Link estado trámite", "") or r["Link estado trámite"]
        if clas == "DECISIÓN" and x.get("PDF decisión"):
            df.at[i, "Tipo"] = "DECISIÓN"
            df.at[i, "PDF decisión"] = x["PDF decisión"]
            df.at[i, "_ruta"] = carpetas["resol"] / x["PDF decisión"]
            df.at[i, "Dónde está"] = "Descargada hoy" + (" (prueba)" if prueba else "")
            df.at[i, "Acción"] = ""
        elif clas in ("DEVOLUCION", "REQUIERE AL PRESTADOR"):
            df.at[i, "Tipo"] = clas
            df.at[i, "Acción"] = "No aplica (no trae decisión)"
        else:
            df.at[i, "Acción"] = f"{clas} {x.get('Detalle error', '')}".strip()
    return df, resultados


def resumen_por_id_cliente(insumo, df):
    filas = []
    for f in insumo:
        id_cliente = f["ID_CLIENTE"]
        g = df[df["ID_CLIENTE"] == id_cliente].copy() if not df.empty else pd.DataFrame()
        if g.empty:
            filas.append({"ID_CLIENTE": id_cliente, "Sede": f["Sede"], "Documentos encontradas": 0,
                          "Decisión a enviar": "", "Fecha documento": None, "Motivo": "", "PDF": "",
                          "Estado": "NO ENCONTRADO: el ID_CLIENTE no está en las bases de documentos ni en los reportes"})
            continue
        g["_f"] = pd.to_datetime(g["Fecha documento"], errors="coerce")
        res = g[g["Tipo"].isin(["DECISIÓN", "AVISO"])]
        # 1° la que ordena la cancelación, 2° la más reciente
        res = res.assign(_o=[cs.ordena_cancelación(m, z) for m, z in zip(res["Motivo"], res["Razones"])])
        res = res.sort_values(["_o", "_f"], ascending=[False, False])
        mun = next((m for m in g["Sede"] if m), f["Sede"])
        if res.empty:
            estado = ("Solo tiene devoluciones / requerimientos (no hay decisión)"
                      if (g["Tipo"].isin(["DEVOLUCION", "REQUIERE AL PRESTADOR"])).all()
                      else "Hay documentos sin clasificar: revisar en 'Todas los documentos'")
            filas.append({"ID_CLIENTE": id_cliente, "Sede": mun, "Documentos encontradas": len(g), "Decisión a enviar": "",
                          "Fecha documento": g["_f"].max(), "Motivo": "", "PDF": "", "Estado": estado})
            continue
        r = res.iloc[0]
        listo = bool(r["Dónde está"])
        filas.append({"ID_CLIENTE": id_cliente, "Sede": mun, "Documentos encontradas": len(g),
                      "Decisión a enviar": r["PDF decisión"].replace(".pdf", ""),
                      "Fecha documento": r["_f"], "Motivo": r["Motivo"] or r["Tipo"],
                      "PDF": f"pdf/{id_cliente}_{r['PDF decisión']}" if listo else "",
                      "Estado": "LISTO" if listo else f"FALTA: {r['Acción'] or 'revisar'}"})
    return pd.DataFrame(filas)


def guardar(carpeta, nombre, insumo, df, resumen, avisos):
    pdf_dir = carpeta / "pdf"
    copiados = []
    for _, r in resumen.iterrows():
        if r["Estado"] == "LISTO":
            fila = df[(df["ID_CLIENTE"] == str(r["ID_CLIENTE"])) & (df["PDF decisión"].str.replace(".pdf", "") == r["Decisión a enviar"])].iloc[0]
            copiados.append(cs.copiar_a(pdf_dir, fila["_ruta"], f"{r['ID_CLIENTE']}_{fila['PDF decisión']}"))
    if copiados:
        with zipfile.ZipFile(carpeta / f"Decisiones {nombre}.zip", "w", zipfile.ZIP_DEFLATED) as z:
            for p in copiados:
                z.write(p, p.name)
    todas = df.drop(columns=["_ruta"]).copy() if not df.empty else df
    if not todas.empty:
        todas = todas.sort_values(["ID_CLIENTE", "Fecha documento"], na_position="last")
        cols = ["ID_CLIENTE", "Sede", "Fecha documento", "Caso documento", "Tipo", "Motivo", "Razones", "PDF decisión",
                "Dónde está", "Acción", "Link 4-72", "Link estado trámite", "Expediente", "Fuente"]
        todas = todas[[c for c in cols if c in todas.columns]]
    resumen = resumen.copy()
    resumen["ID_CLIENTE"] = resumen["ID_CLIENTE"].astype(int)
    if not todas.empty:
        todas["ID_CLIENTE"] = todas["ID_CLIENTE"].astype(int)
    excel = carpeta / f"Decisiones {nombre}.xlsx"
    notas = pd.DataFrame({"Nota": [
        f"Consulta: {nombre} · {datetime.now():%d/%m/%Y %H:%M} · {len(insumo)} ID_CLIENTE",
        "Hoja 'Por ID_CLIENTE': la decisión a enviar es la que ordena la cancelación (MODIFICAR/ORDENAR/REVOCAR); si no hay, la más reciente.",
        "Hoja 'Todas los documentos': TODAS los documentos del ID_CLIENTE (también devoluciones) para revisar si se tomó la correcta.",
        "Los PDF listos están en la carpeta pdf\\ y en el .zip.",
    ] + [f"⚠️ {a}" for a in avisos]})
    with pd.ExcelWriter(excel, engine="openpyxl") as w:
        resumen.to_excel(w, "Por ID_CLIENTE", index=False)
        (todas if not todas.empty else pd.DataFrame({"Sin documentos": []})).to_excel(w, "Todas los documentos", index=False)
        notas.to_excel(w, "Notas", index=False)
    wb = load_workbook(excel)
    azul = Font(name="Arial", color="0563C1", underline="single")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(45, max(10, max(len(str(x.value or "")) for x in col) + 2))
        ws.freeze_panes = "A2"
        titulos = [c.value for c in ws[1]]
        for nombre_col in ("PDF", "Link 4-72", "Link estado trámite"):
            if nombre_col in titulos:
                j = titulos.index(nombre_col) + 1
                for fila in range(2, ws.max_row + 1):
                    c = ws.cell(fila, j)
                    if c.value:
                        c.hyperlink, c.font = c.value, azul
                        if nombre_col != "PDF":
                            c.value = "Abrir"
        if ws.title == "Por ID_CLIENTE":
            amarillo = PatternFill("solid", fgColor="FFF2CC")
            j = titulos.index("Estado") + 1
            for fila in range(2, ws.max_row + 1):
                if ws.cell(fila, j).value != "LISTO":
                    for c in ws[fila]:
                        c.fill = amarillo
    wb.save(excel)
    return excel, copiados


def main():
    prueba = len(sys.argv) > 1 and sys.argv[1].lower() == "prueba"
    print(f"\n=== DECISIONES POR ID_CLIENTE {'(PRUEBA)' if prueba else ''} ===")
    ruta = elegir_insumo()
    insumo = cs.leer_insumo(ruta)
    if not insumo:
        sys.exit(f"❌ No encontré ID_CLIENTE en {ruta.name} (necesito una columna 'ID_CLIENTE' o un ID_CLIENTE por línea).")
    print(f"\n{len({f['ID_CLIENTE'] for f in insumo})} ID_CLIENTE en {ruta.name}")

    print("\n1) Buscando los documentos de cada ID_CLIENTE")
    df, avisos = cargar_documentos(insumo)
    for a in avisos:
        print(f"  ⚠️ {a}")
    print("\n2) Buscando los PDF en el consolidado")
    controles = cs.indice_controles(config.CARPETA_EXTRACCION)
    pdfs = cs.indice_pdfs(config.CARPETA_DECISIONES, config.CARPETA_EXTRACCION / "prueba_descargas" / "Descarga Decisiones")
    zips = cs.indice_zips(config.CARPETA_ENTREGAS)
    links, fechas = cs.links_base_historica(config.RUTA_BASE_HISTORICA, config.HOJA_BASE_HISTORICA)
    print(f"  {len(pdfs)} PDF en carpetas · {len(zips)} PDF dentro de .zip · {len(links)} links de 4-72")
    sedes = cs.sedes_maestro(getattr(config, "MAESTRO", None))
    for f in insumo:
        f["Sede"] = f["Sede"] or sedes.get(f["ID_CLIENTE"], "")
    if not df.empty:
        df["Sede"] = [m or sedes.get(n, "") for n, m in zip(df["ID_CLIENTE"], df["Sede"])]
        df["Fecha documento"] = [fs if fs is not None and not pd.isna(fs) else fechas.get(r)
                              for r, fs in zip(df["Caso documento"], df["Fecha documento"])]
        df = ubicar_todo(df, controles, pdfs, zips, links)

    nombre = cs.norm(ruta.stem).lower().replace(" ", "_")[:40]
    carpeta = CARPETA / f"{datetime.now():%Y-%m-%d_%H%M}_{nombre}"
    carpeta.mkdir(parents=True, exist_ok=True)
    resultados = []
    faltan = 0 if df.empty else int((df["Acción"] == "DESCARGAR").sum())
    if faltan:
        print(f"\n3) Hay {faltan} documento(s) con decisión que NO está en el consolidado.")
        if preguntar("¿Las descargo ahora del portal? (S/N)", "S").upper().startswith("S"):
            df, resultados = descargar(df, prueba, carpeta)
    else:
        print("\n3) No hay nada por descargar.")

    resumen = resumen_por_id_cliente(insumo, df)
    excel, copiados = guardar(carpeta, ruta.stem, insumo, df, resumen, avisos)
    if resultados:
        pd.DataFrame(resultados).to_excel(carpeta / "control_consulta.xlsx", index=False)

    print("\n=== RESUMEN ===")
    print(resumen["Estado"].str.split(":").str[0].value_counts().to_string())
    print(f"\n📄 {excel}")
    print(f"📁 {len(copiados)} PDF listos en {carpeta / 'pdf'}" + (f" (+ .zip)" if copiados else ""))
    print("   Revisa la hoja 'Por ID_CLIENTE' (amarillo = falta algo) antes de enviar.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        detalle = traceback.format_exc()
        print("\n❌ Ocurrió un error:\n\n" + detalle)
        (Path(__file__).parent / "error_paso6.txt").write_text(detalle, encoding="utf-8")
