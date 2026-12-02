"""
consolidado_documentos.py — Todo lo que sirve para encontrar los documentos y decisiones del portal de un ID_CLIENTE.

Fuentes (todas SOLO SE LEEN, nunca se escriben):
  1. Bases consolidadas "Relación de documentos <Sede>" (SharePoint):
     ID_CLIENTE (Contrato) -> casos de documento (terminan en 1) -> decisión (No Caso, termina en 5 o 6).
  2. Los reportes diarios de la herramienta (sede_b\\documentos\\reportes\\Reporte_documentos_*.xlsx), por si la
     base consolidada no se pudo abrir o aún no tiene lo del día.
  3. El insumo de la consulta (si trae el caso del documento, como una tabla de otra área).
Dónde se busca el PDF:
  - sede_b\\documentos\\descarga_decisiones_fuente  (y descarga_documentos para la notificación)
  - los .zip de OneDrive\\Descargas de documentos\\<fecha>\\
  - los Excel de control del paso 3 (dicen qué decisión corresponde a cada caso)
El link para descargar lo que falte sale de "Control de descargas.xlsm" (hoja Base de datos).
"""
import re
import time
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd

# Bases consolidadas por defecto (se pueden cambiar en config.py con BASES_DOCUMENTOS = {...})
_SP = "https://empresa-my.sharepoint.com/sites/ejemplo/Documents"
BASES_DOCUMENTOS_POR_DEFECTO = {
    "Sede1": f"{_SP}/Sede1/Relacion%20Entradas%20y%20Documentos%20ENTE%20a%20SOCIO%20Sede1.xlsx",
    "Sede2": f"{_SP}/Sede2/Relacion%20Entrdas%20Documentos%20ENTE%20a%20SOCIO%20Sede2.xlsx",
}
SEDES = ("Sede1", "Sede2", "Sede3")


# ----------------------------------------------------------------------------------------- utilidades
def norm(texto):
    t = unicodedata.normalize("NFKD", str(texto if texto is not None else "")).encode("ascii", "ignore").decode()
    return " ".join(t.upper().replace(".", " ").split())


def digitos(valor):
    """'28120.0' / 28120 / ' 28120 ' -> '28120'. Texto sin número -> ''."""
    if valor is None:
        return ""
    if isinstance(valor, float):
        if pd.isna(valor):
            return ""
        valor = int(valor)
    s = re.sub(r"\.0$", "", str(valor).strip())
    return s if s.isdigit() else ""


def es_caso(s):
    return bool(re.fullmatch(r"\d{14}", s or ""))


def fecha(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)) or str(valor).strip() == "":
        return None
    if isinstance(valor, datetime):
        return valor
    if hasattr(valor, "year") and hasattr(valor, "month"):        # fechas de Excel (pywintypes)
        try:
            return datetime(valor.year, valor.month, valor.day, getattr(valor, "hour", 0), getattr(valor, "minute", 0))
        except Exception:
            pass
    texto = str(valor).strip()
    iso = re.match(r"^\d{4}-\d{2}-\d{2}", texto)                  # 2026-08-28 (no confundir día y mes)
    d = pd.to_datetime(texto, errors="coerce", dayfirst=not iso, format="ISO8601" if iso else None)
    return None if pd.isna(d) else d.to_pydatetime()


def tipo_por_motivo(motivo, razones=""):
    """Qué es el documento según el motivo de la base: DEVOLUCION, REQUIERE AL PRESTADOR, AVISO o DECISIÓN."""
    m = norm(f"{motivo} {razones}")
    if not m:
        return ""
    if "DEVOLUCION" in m:
        return "DEVOLUCION"
    if "REQUIER" in m:
        return "REQUIERE AL PRESTADOR"
    if "AVISO" in m and "SUSPENSION" in m:
        return "AVISO"
    return "DECISIÓN"


def ordena_cancelación(motivo, razones=""):
    m = norm(f"{motivo} {razones}")
    return any(p in m for p in ("ORDENAR", "MODIFICAR", "REVOCAR", "DESVINCULACION", "RETIRAR DE LA FACTURACION"))


# ----------------------------------------------------------------------------------------- lectura de libros
def leer_libro(ruta):
    """{hoja: filas}. Archivo local -> openpyxl. Link de SharePoint -> TU Excel en solo lectura (como las demás bases)."""
    if Path(str(ruta)).exists():
        import openpyxl
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        return {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}
    from urllib.parse import unquote
    import win32com.client
    ruta = unquote(str(ruta).split("?")[0].strip().strip('"'))
    nombre = ruta.replace("\\", "/").split("/")[-1].lower()
    excel, wb, propio_excel, propio_libro = None, None, False, False
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        wb = next((w for w in excel.Workbooks if w.Name.lower() == nombre), None)
    except Exception:
        excel = None
    if excel is None:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        propio_excel = True
    try:
        if wb is None:
            for intento in range(3):
                try:
                    wb = excel.Workbooks.Open(ruta, UpdateLinks=0, ReadOnly=True)
                    propio_libro = True
                    break
                except Exception:
                    if intento == 2:
                        raise
                    time.sleep(5)
        hojas = {}
        for ws in wb.Worksheets:
            vals = ws.UsedRange.Value
            if vals is None:
                hojas[ws.Name] = []
            elif not isinstance(vals, tuple):
                hojas[ws.Name] = [[vals]]
            else:
                hojas[ws.Name] = [list(r) for r in vals]
        return hojas
    finally:
        if propio_libro:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if propio_excel:
            try:
                excel.Quit()
            except Exception:
                pass


def _fila_titulos(filas, maximo=15):
    """Índice de la fila de títulos: la primera que tenga 'Contrato' o 'ID_CLIENTE' y una columna 'Caso'."""
    for i, f in enumerate(filas[:maximo]):
        t = [norm(x) for x in f]
        if any(x in ("CONTRATO", "ID_CLIENTE") for x in t) and any(x == "CASO" or x.startswith("CASO") for x in t):
            return i
    return None


def _col(titulos, exactos=(), empieza=()):
    t = [norm(x) for x in titulos]
    for n in exactos:
        if norm(n) in t:
            return t.index(norm(n))
    for n in empieza:
        for i, x in enumerate(t):
            if x.startswith(norm(n)):
                return i
    return None


def documentos_de_libro(hojas, fuente, sede_libro=""):
    """Filas de documentos de un libro (todas las hojas que tengan títulos de documentos)."""
    out = []
    for nombre_hoja, filas in hojas.items():
        if norm(nombre_hoja) in ("PARA REVISAR", "CONTRATOS COMPLETADOS"):
            continue
        h = _fila_titulos(filas)
        if h is None:
            continue
        tit = filas[h]
        c = {
            "id_cliente": _col(tit, ("CONTRATO", "ID_CLIENTE")),
            "rad": _col(tit, ("CASO", "CASO DOCUMENTO"), ("DOCUMENTO PORTAL",)),
            "res": _col(tit, ("NO CASO", "N CASO", "NO DE CASO")),
            "fecha_rad": _col(tit, ("FECHA RAD",), ("FECHA DOCUMENTO", "FECHA DE DOCUMENTO")),
            "fecha_res": _col(tit, ("FECHA",)),
            "exp": _col(tit, (), ("EXPEDIENTE",)),
            "motivo": _col(tit, (), ("MOTIVO",)),
            "razones": _col(tit, (), ("RAZONES",)),
            "mun": _col(tit, ("SEDE",)),
            "archivo": _col(tit, ("ARCHIVO",)),
        }
        if c["id_cliente"] is None or c["rad"] is None:
            continue
        mun_hoja = next((m for m in SEDES if norm(m) == norm(nombre_hoja)), "")
        for f in filas[h + 1:]:
            def v(k):
                i = c[k]
                return f[i] if i is not None and i < len(f) else None
            id_cliente, rad = digitos(v("id_cliente")), digitos(v("rad"))
            if not id_cliente or not es_caso(rad):
                continue
            res = digitos(v("res"))
            out.append({
                "ID_CLIENTE": id_cliente,
                "Sede": str(v("mun") or "").strip().title() or mun_hoja or sede_libro,
                "Fecha documento": fecha(v("fecha_rad")),
                "Caso documento": rad,
                "Decisión": res if es_caso(res) else "",
                "Fecha decisión": fecha(v("fecha_res")),
                "Expediente": str(v("exp") or "").strip(),
                "Motivo": str(v("motivo") or "").strip(),
                "Razones": str(v("razones") or "").strip(),
                "Fuente": f"{fuente} · {nombre_hoja}",
            })
    return out


def reportes_diarios(carpeta_reportes):
    """Documentos de todos los Reporte_documentos_*.xlsx (hoja Documentos)."""
    out = []
    for ruta in sorted(Path(carpeta_reportes).glob("Reporte_documentos_*.xlsx")):
        try:
            hojas = leer_libro(ruta)
        except Exception:
            continue
        solo = {k: v for k, v in hojas.items() if norm(k) == "DOCUMENTOS"}
        out += documentos_de_libro(solo or hojas, f"Reporte diario {ruta.stem.replace('Reporte_documentos_', '')}")
    return out


# ----------------------------------------------------------------------------------------- insumo
def leer_insumo(ruta):
    """-> lista de dict {ID_CLIENTE, Caso documento (opcional), Sede (opcional)} en el orden del archivo."""
    ruta = Path(ruta)
    filas = []
    if ruta.suffix.lower() in (".txt", ".csv"):
        for linea in ruta.read_text(encoding="utf-8-sig", errors="ignore").splitlines():
            nums = re.findall(r"(?<!\d)\d{2,14}(?!\d)", linea)
            id_cliente = next((n for n in nums if 2 <= len(n) <= 8), "")
            rad = next((n for n in nums if len(n) == 14), "")
            if id_cliente:
                filas.append({"ID_CLIENTE": id_cliente, "Caso documento": rad, "Sede": ""})
        return _sin_repetir(filas)
    hojas = leer_libro(ruta)
    for nombre, tabla in hojas.items():
        h = None
        for i, f in enumerate(tabla[:15]):
            if any(norm(x) in ("ID_CLIENTE", "CONTRATO", "CUENTA", "ID_CLIENTE ENERGIA") or norm(x).startswith("ID_CLIENTE") for x in f):
                h = i
                break
        if h is None:
            continue
        tit = tabla[h]
        c_id_cliente = next(i for i, x in enumerate(tit) if norm(x) in ("ID_CLIENTE", "CONTRATO", "CUENTA") or norm(x).startswith("ID_CLIENTE"))
        c_rad = _col(tit, ("CASO", "CASO DOCUMENTO"), ("DOCUMENTO PORTAL", "DOCUMENTO"))
        c_mun = _col(tit, ("SEDE",))
        for f in tabla[h + 1:]:
            id_cliente = digitos(f[c_id_cliente] if c_id_cliente < len(f) else None)
            if not id_cliente or len(id_cliente) > 8:
                continue
            rad = digitos(f[c_rad]) if c_rad is not None and c_rad < len(f) else ""
            mun = str(f[c_mun] or "").strip().title() if c_mun is not None and c_mun < len(f) else ""
            filas.append({"ID_CLIENTE": id_cliente, "Caso documento": rad if es_caso(rad) else "", "Sede": mun})
        if filas:
            break
    return _sin_repetir(filas)


def _sin_repetir(filas):
    vistos, out = set(), []
    for f in filas:
        k = (f["ID_CLIENTE"], f["Caso documento"])
        if k not in vistos:
            vistos.add(k)
            out.append(f)
    return out


# ----------------------------------------------------------------------------------------- dónde está cada PDF
def indice_controles(carpeta_extraccion):
    """{caso documento: {clasificación, pdf decisión, link estado trámite}} de TODOS los control_descargas*.xlsx."""
    idx = {}
    for ruta in sorted(Path(carpeta_extraccion).rglob("control_descargas*.xlsx")):
        try:
            df = pd.read_excel(ruta, dtype=str)
        except Exception:
            continue
        if "Caso" not in df.columns:
            continue
        for _, r in df.iterrows():
            rad = digitos(r.get("Caso"))
            if not rad:
                continue
            pdf = str(r.get("PDF decisión") or "").strip()
            clas = str(r.get("Clasificación") or "").strip()
            if clas.upper().startswith("REVISAR") and rad in idx:
                continue                                    # un intento fallido no borra uno bueno
            idx[rad] = {"Clasificación": "" if clas.lower() == "nan" else clas,
                        "PDF decisión": "" if pdf.lower() == "nan" else pdf,
                        "Link estado trámite": str(r.get("Link estado trámite") or "").replace("nan", "")}
    return idx


def indice_pdfs(*carpetas):
    """{nombre.pdf: ruta} de las carpetas (sin subcarpetas)."""
    idx = {}
    for c in carpetas:
        if c and Path(c).exists():
            for p in Path(c).glob("*.pdf"):
                idx.setdefault(p.name.lower(), p)
    return idx


def indice_zips(carpeta_entregas):
    """{nombre.pdf: (zip, nombre dentro del zip)} de todos los .zip de 'Descargas de documentos'."""
    idx = {}
    if not carpeta_entregas or not Path(carpeta_entregas).exists():
        return idx
    for z in sorted(Path(carpeta_entregas).rglob("*.zip")):
        try:
            with zipfile.ZipFile(z) as zf:
                for n in zf.namelist():
                    if n.lower().endswith(".pdf"):
                        idx.setdefault(Path(n).name.lower(), (z, n))
        except zipfile.BadZipFile:
            continue
    return idx


def links_base_historica(ruta, hoja="Base de datos"):
    """({caso: link 4-72}, {caso: fecha documento}) de 'Control de descargas.xlsm'."""
    if not ruta or not Path(ruta).exists():
        return {}, {}
    import openpyxl
    wb = openpyxl.load_workbook(ruta, keep_links=False)        # sin read_only para ver los hipervínculos
    if hoja not in wb.sheetnames:
        return {}, {}
    links, fechas = {}, {}
    for fila in wb[hoja].iter_rows(min_row=2):
        if len(fila) < 3:
            continue
        rad = digitos(fila[0].value)
        if not rad:
            continue
        if len(fila) > 1 and fila[1].value:
            fechas[rad] = fecha(fila[1].value)
        c = fila[2]
        link = c.hyperlink.target if c.hyperlink else (fila[0].hyperlink.target if fila[0].hyperlink else None)
        link = link or (c.value if isinstance(c.value, str) and c.value.startswith("http") else None)
        if link:
            links[rad] = link
    return links, fechas


def sedes_maestro(ruta, hoja="Hoja1"):
    """{ID_CLIENTE: sede} de maestro_socio_casos.xlsx (para los ID_CLIENTE que no traen sede)."""
    if not ruta or not Path(ruta).exists():
        return {}
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    if hoja not in wb.sheetnames:
        return {}
    filas = wb[hoja].iter_rows(values_only=True)
    tit = [norm(x) for x in next(filas)]
    if "ID_CLIENTE" not in tit or "SEDE" not in tit:
        return {}
    i, j = tit.index("ID_CLIENTE"), tit.index("SEDE")
    out = {}
    for f in filas:
        id_cliente = digitos(f[i]) if i < len(f) else ""
        if id_cliente and j < len(f) and f[j]:
            out.setdefault(id_cliente, str(f[j]).strip().title())
    return out


def ubicar(nombre_pdf, pdfs, zips):
    """-> (dónde, ruta o (zip, interno)). dónde = 'Carpeta' / 'Zip' / ''."""
    if not nombre_pdf:
        return "", None
    k = nombre_pdf.lower() if nombre_pdf.lower().endswith(".pdf") else nombre_pdf.lower() + ".pdf"
    if k in pdfs:
        return "Carpeta", pdfs[k]
    if k in zips:
        return "Zip", zips[k]
    return "", None


def copiar_a(destino, origen, nombre_final):
    """Copia un PDF (de carpeta o de dentro de un zip) a la carpeta de la consulta."""
    destino.mkdir(parents=True, exist_ok=True)
    final = destino / nombre_final
    if isinstance(origen, tuple):
        z, interno = origen
        with zipfile.ZipFile(z) as zf, open(final, "wb") as out:
            out.write(zf.read(interno))
    else:
        final.write_bytes(Path(origen).read_bytes())
    return final
