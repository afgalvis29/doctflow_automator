"""bases_casos.py — Busca el ID_CLIENTE de un documento en las bases "Casos a Socio <Sede>.xlsm".

Para qué: los AVISOS (por ejemplo, los de suspensión por posible AT) no traen el contrato. Pero sí traen
  - el caso de la respuesta de Socio (RAD-E/22114-2026)  -> columna "No. de Respuesta final de prorroga Socio"
  - el caso de la solicitud ante el portal (14 dígitos) -> columna "Caso PORTAL de la solicitud..."
  - el nombre del cliente                                    -> columna "Nombre"
Con cualquiera de los dos casos se encuentra la fila EXACTA del caso, y de ahí sale el ID_CLIENTE y el sede
(el sede es el de la base donde se encontró).

Las bases están en SharePoint: se leen con TU Excel (solo lectura). Si ya las tienes abiertas, usa esa ventana.
Si una base no se puede abrir, se avisa y el reporte sigue con lo demás (nunca se detiene por esto).
"""
import re
import time
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path


# Si config.py no trae BASES_CASOS, se usan estas (las mismas de la herramienta de respuestas Socio).
_SP = "https://empresa-my.sharepoint.com/sites/ejemplo/Documents"
BASES_POR_DEFECTO = {m: f"{_SP}/{m}/Casos%20a%20Socio%20{m}.xlsm" for m in ("Sede2", "Sede1", "Sede3")}


def norm(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return " ".join(t.upper().split())


def clave_refsocio(texto):
    """'RAD-E/22114-2026' / 'RADE 22114 - 2026' -> 'RADE221142026'"""
    return re.sub(r"[^0-9A-Z]", "", norm(texto))


def solo_digitos(texto):
    d = re.sub(r"\D", "", re.sub(r"\.0$", "", str(texto or "").strip()))
    return d.lstrip("0")


def _leer_hoja(ruta, hoja):
    """Filas de la hoja como listas (la primera = títulos). Local con openpyxl; SharePoint con Excel."""
    if Path(str(ruta)).exists():
        import openpyxl
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        return [list(r) for r in wb[hoja].iter_rows(values_only=True)]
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
        vals = wb.Worksheets(hoja).UsedRange.Value
        if vals is None:
            return []
        if not isinstance(vals, tuple):
            return [[vals]]
        return [list(r) for r in vals]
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


def _col(titulos, *nombres):
    """Índice de la primera columna cuyo título empiece por alguno de los nombres (sin tildes ni mayúsculas)."""
    t = [norm(x) for x in titulos]
    for n in nombres:
        for i, x in enumerate(t):
            if x == norm(n) or x.startswith(norm(n)):
                return i
    return None


class BasesCasos:
    def __init__(self, bases, hoja):
        self.por_refsocio, self.por_caso, self.por_nombre, self.nombre_de = {}, {}, {}, {}
        self.avisos, self.leidas = [], []
        for sede, ruta in bases.items():
            try:
                filas = _leer_hoja(ruta, hoja)
            except Exception as error:
                self.avisos.append(f"No pude abrir la base de {sede} ({type(error).__name__}). "
                                   f"Ábrela en Excel de escritorio y vuelve a correr el reporte.")
                continue
            if not filas:
                continue
            tit = filas[0]
            c_id_cliente = _col(tit, "ID_CLIENTE")
            c_nom = _col(tit, "Nombre")
            c_refsocio = _col(tit, "No. de Respuesta final de prorroga Socio")
            c_rad = _col(tit, "Caso PORTAL de la solicitud")
            if c_id_cliente is None:
                self.avisos.append(f"La base de {sede} no tiene la columna ID_CLIENTE")
                continue
            n = 0
            for f in filas[1:]:
                id_cliente = solo_digitos(f[c_id_cliente] if c_id_cliente < len(f) else "")
                if not id_cliente:
                    continue
                n += 1
                caso = (id_cliente, sede)
                if c_nom is not None and c_nom < len(f) and norm(f[c_nom]):
                    self.nombre_de.setdefault(caso, set()).add(norm(f[c_nom]))
                if c_refsocio is not None and c_refsocio < len(f):
                    for k in re.findall(r"RAD-?\s*E\s*/?\s*\d+\s*-\s*\d{4}", str(f[c_refsocio] or ""), re.I):
                        self.por_refsocio.setdefault(clave_refsocio(k), set()).add(caso)
                if c_rad is not None and c_rad < len(f):
                    for k in re.findall(r"\d{14}", str(f[c_rad] or "")):
                        self.por_caso.setdefault(k, set()).add(caso)
                if c_nom is not None and c_nom < len(f) and norm(f[c_nom]):
                    self.por_nombre.setdefault(norm(f[c_nom]), set()).add(caso)
            self.leidas.append(f"{sede} ({n} casos)")

    def mismo_nombre(self, caso, nombre):
        """¿El nombre del documento coincide con el de la base para ese caso? (None si no hay con qué comparar)"""
        n = norm(nombre)
        nombres = self.nombre_de.get(caso, set())
        if not n or not nombres:
            return None
        return any(SequenceMatcher(None, n, x).ratio() >= 0.85 or n.startswith(x + " ") or x.startswith(n + " ")
                   for x in nombres)

    def buscar(self, refsocios=(), casos=(), nombre=""):
        """-> (casos {(id_cliente, sede)}, cómo, conflicto).
        Primero por casos (exacto) y se confirma con el nombre; luego por nombre completo.
        conflicto = texto si el caso lleva a un caso cuyo nombre NO es el del documento (no se llena)."""
        for como, claves, indice in (("caso Socio (RAD-E)", [clave_refsocio(x) for x in refsocios], self.por_refsocio),
                                     ("caso de la solicitud", list(casos), self.por_caso)):
            casos = set()
            for k in claves:
                casos |= indice.get(k, set())
            if not casos:
                continue
            buenos = {c for c in casos if self.mismo_nombre(c, nombre) is not False}
            if buenos:
                return buenos, como, ""
            otros = "; ".join(f"{id_cliente} {' / '.join(sorted(self.nombre_de.get((id_cliente, mun), {'?'}))).title()} ({mun})"
                              for id_cliente, mun in sorted(casos))
            conflicto = f"por {como} la base dice {otros}, pero el documento dice {nombre}"
            break
        else:
            conflicto = ""
        if nombre and norm(nombre) in self.por_nombre:
            return set(self.por_nombre[norm(nombre)]), "nombre completo en las bases de casos", conflicto
        return set(), "", conflicto

    def parecidos(self, nombre, minimo=0.88):
        """Nombres muy parecidos (una letra distinta, un apellido de menos): SOLO para sugerir, nunca se llena."""
        n = norm(nombre)
        if not n:
            return []
        out = []
        for otro, casos in self.por_nombre.items():
            r = SequenceMatcher(None, n, otro).ratio()
            if r >= minimo or (len(n.split()) >= 3 and otro.startswith(n.rsplit(" ", 1)[0] + " ") and r >= 0.8):
                out += [(r, otro, id_cliente, mun) for id_cliente, mun in casos]
        return sorted(out, reverse=True)[:3]
