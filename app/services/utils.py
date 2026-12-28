# Utilidades comunes (fechas, texto, parseo).

import unicodedata
from datetime import datetime
import pandas as pd


def ahora():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def normalizar_texto(texto):
    if not texto:
        return ""
    texto = str(texto).upper().strip()
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )


def buscar_id(valor_excel, diccionario):
    if not valor_excel:
        return None
    val_norm = normalizar_texto(valor_excel)
    for key, val in diccionario.items():
        if normalizar_texto(key) == val_norm:
            return val
    for key, val in diccionario.items():
        key_norm = normalizar_texto(key)
        if val_norm in key_norm or key_norm in val_norm:
            return val
    return None


def s(v):
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    txt = str(v).strip()
    if txt.lower() == "nan":
        return ""
    if txt.endswith(".0"):
        txt = txt[:-2]
    return txt


def upper(v):
    return s(v).upper()


def formatear_fecha_latam(valor):
    txt = s(valor)
    if not txt:
        return ""
    formatos = ["%d/%m/%Y", "%d/%m/%y", "%m/%d/%Y", "%Y-%m-%d"]
    for fmt in formatos:
        try:
            dt = datetime.strptime(txt, fmt)
            return dt.strftime("%d/%m/%Y")
        except ValueError:
            continue
    return txt


def parse_form_datetime_to_iso(value):
    txt = s(value)
    if not txt:
        return ""
    for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M"):
        try:
            dt = datetime.strptime(txt, fmt)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            pass
    return ""
