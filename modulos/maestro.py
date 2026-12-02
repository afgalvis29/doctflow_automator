"""
maestro.py — Saca el SEDE de cada documento desde maestro_socio_casos.xlsx.

1. Por contrato (ID_CLIENTE) en la hoja principal ("Hoja1").
2. Si no hay contrato o no aparece: busca a la persona por CÉDULA y, si no, por NOMBRE en la hoja
   "extraccion_pornombre_cedula", toma su ID_CLIENTE y con él el sede de la hoja principal.
   Si la persona tiene varias cuentas y todas son del mismo sede, sirve; si son de sedes
   distintos, NO se adivina (queda para revisar).
"""
import re
import unicodedata
from difflib import SequenceMatcher

import pandas as pd


def norm(texto):
    """'Héctor  Fabio ' -> 'HECTOR FABIO' (sin tildes, mayúsculas, espacios simples)"""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return " ".join(t.upper().split())


def solo_digitos(texto):
    d = re.sub(r"\D", "", re.sub(r"\.0$", "", str(texto or "").strip()))
    return d.lstrip("0")


def _columna(df, nombre):
    """Busca la columna por nombre exacto; si no, sin importar mayúsculas/tildes/espacios."""
    if nombre in df.columns:
        return nombre
    for c in df.columns:
        if norm(c) == norm(nombre):
            return c
    raise KeyError(f"no tiene la columna '{nombre}'. Tiene: {list(df.columns)[:15]}")


def _hoja(libro, nombre):
    for h in libro.sheet_names:
        if norm(h) == norm(nombre):
            return h
    raise KeyError(f"no tiene la hoja '{nombre}'. Hojas: {libro.sheet_names}")


class Maestro:
    def __init__(self, ruta, hoja_maestro, hoja_personas):
        self.por_id_cliente, self.id_cliente_por_cedula, self.id_cliente_por_nombre = {}, {}, {}
        self.avisos = []
        libro = pd.ExcelFile(ruta)
        h = _hoja(libro, hoja_maestro["hoja"])
        df = pd.read_excel(libro, sheet_name=h, dtype=str)
        c_id_cliente, c_mun = _columna(df, hoja_maestro["contrato"]), _columna(df, hoja_maestro["sede"])
        for id_cliente, mun in zip(df[c_id_cliente], df[c_mun]):
            id_cliente, mun = solo_digitos(id_cliente), str(mun or "").strip()
            if id_cliente and mun and mun.lower() != "nan":
                self.por_id_cliente.setdefault(id_cliente, mun)
        if hoja_personas:
            try:
                h = _hoja(libro, hoja_personas["hoja"])
                df = pd.read_excel(libro, sheet_name=h, dtype=str)
                c_id_cliente = _columna(df, hoja_personas["contrato"])
                c_ced = _columna(df, hoja_personas["cedula"])
                c_nom = _columna(df, hoja_personas["nombre"])
                for id_cliente, ced, nom in zip(df[c_id_cliente], df[c_ced], df[c_nom]):
                    id_cliente = solo_digitos(id_cliente)
                    if not id_cliente:
                        continue
                    if solo_digitos(ced):
                        self.id_cliente_por_cedula.setdefault(solo_digitos(ced), set()).add(id_cliente)
                    if norm(nom) and norm(nom) != "NAN":
                        self.id_cliente_por_nombre.setdefault(norm(nom), set()).add(id_cliente)
            except KeyError as e:
                self.avisos.append(f"Hoja de personas: {e}")

    def sede(self, contrato="", cedula="", nombre=""):
        """-> (sede, cómo se encontró, ID_CLIENTE(s) usados). sede = "" si no se pudo."""
        id_cliente = solo_digitos(contrato)
        if id_cliente and id_cliente in self.por_id_cliente:
            return self.por_id_cliente[id_cliente], "contrato", [id_cliente]
        for como, clave, indice in (("cédula", solo_digitos(cedula), self.id_cliente_por_cedula),
                                    ("nombre", norm(nombre), self.id_cliente_por_nombre)):
            if not clave or clave not in indice:
                continue
            idus = sorted(indice[clave])
            muns = {self.por_id_cliente[n] for n in idus if n in self.por_id_cliente}
            if len(muns) == 1:
                return muns.pop(), como, idus
            if len(muns) > 1:
                return "", f"{como} con cuentas en varios sedes", idus
        return "", "", []

    def parecidos(self, nombre, minimo=0.88):
        """Nombres muy parecidos en la hoja de personas: SOLO para sugerir (nunca se llena con esto)."""
        n = norm(nombre)
        if not n:
            return []
        out = []
        for otro, idus in self.id_cliente_por_nombre.items():
            r = SequenceMatcher(None, n, otro).ratio()
            if r >= minimo or (len(n.split()) >= 3 and otro.startswith(n.rsplit(" ", 1)[0] + " ") and r >= 0.8) \
                    or (len(n.split()) >= 3 and n.startswith(otro + " ") and len(otro.split()) >= 3):
                out += [(r, otro, id_cliente, self.por_id_cliente.get(id_cliente, "")) for id_cliente in idus]
        return sorted(out, reverse=True)[:3]
