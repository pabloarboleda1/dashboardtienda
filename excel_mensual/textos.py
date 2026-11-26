"""Utilidades de texto, números y constantes compartidas."""

import re
import unicodedata

import pandas as pd


COLUMNAS_EXCEL_CONSIGNACIONES = "F,G,I,J,N,O,P"
FILA_ENCABEZADO_CONSIGNACIONES = 1  # 0-indexado -> fila 2 de Excel
COLUMNAS_INTERNAS_CONSIGNACIONES = [
    "Retribucion", "Medio_Pago", "Valor_Mercancia", "Envio",
    "Consignacion_Neto", "Fecha_Pago", "Descripcion",
]

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
    7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}
MESES_ALIAS_ARCHIVO = {
    "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6,
    "JULIO": 7, "AGOSTO": 8, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
    "NOVIEMBRE": 11, "DICIEMBRE": 12,
}

# Correcciones para encabezados que a veces se guardan con tildes corruptas
ALIAS_ENCABEZADOS_INVENTARIO = {
    "cantidadvendidafsica": "cantidadvendidafisica",
    "cantdeduccinnmina": "cantdeduccionnomina",
}
ALIAS_ENCABEZADOS_CONSIGNACIONES = {
    "retribucin": "retribucion",
    "consignacin": "consignacion",
    "comisin": "comision",
}


def normalizar_texto(texto):
    texto = str(texto).strip().lower()
    texto = "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")
    texto = re.sub(r"[^a-z0-9]", "", texto)
    return texto


def limpiar_valor_numerico(valor):
    if pd.isna(valor):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = re.sub(r"[^\d,.\-]", "", str(valor))
    if texto == "":
        return None
    tiene_coma, tiene_punto = "," in texto, "." in texto
    if tiene_coma and tiene_punto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif tiene_coma:
        partes = texto.split(",")
        texto = texto.replace(",", "") if len(partes) > 1 and len(partes[-1]) == 3 else texto.replace(",", ".")
    elif tiene_punto:
        partes = texto.split(".")
        if len(partes) > 1 and len(partes[-1]) == 3:
            texto = texto.replace(".", "")
    try:
        return float(texto)
    except ValueError:
        return None


def construir_lookup(columnas, alias_dict):
    lookup = {}
    for col in columnas:
        norm = normalizar_texto(col)
        norm = alias_dict.get(norm, norm)
        lookup[norm] = col
    return lookup


def obtener_columna(lookup, *candidatos):
    for c in candidatos:
        if c in lookup:
            return lookup[c]
    return None


def categoria_retribucion(nombre_producto):
    n = str(nombre_producto).upper()
    if "CAMISETA" in n:
        return "CAMISETAS"
    if "CHAQUETAC" in n or "CHAQUETA" in n:
        return "CHAQUETAS CORTAVIENTOS"
    if "CHOMPA" in n:
        return "CHAQUETAS ABULLONADAS"
    if "GORRA" in n:
        return "GORRAS"
    return None


def detectar_hoja(xls, palabra_clave):
    for nombre in xls.sheet_names:
        if palabra_clave in nombre.strip().lower():
            return nombre
    return None


def detectar_periodo(nombre_archivo, serie_fechas):
    nombre_upper = nombre_archivo.upper()
    mes_num = None
    for nombre_mes, num in MESES_ALIAS_ARCHIVO.items():
        if nombre_mes in nombre_upper:
            mes_num = num
            break
    match_anio = re.search(r"(20\d{2})", nombre_archivo)
    anio = int(match_anio.group(1)) if match_anio else None
    fechas_validas = serie_fechas.dropna() if serie_fechas is not None else pd.Series(dtype="datetime64[ns]")
    if not fechas_validas.empty:
        if mes_num is None:
            mes_num = int(fechas_validas.dt.month.mode()[0])
        if anio is None:
            anio = int(fechas_validas.dt.year.mode()[0])
    if mes_num and anio:
        return f"{MESES_ES[mes_num][:3]} {anio}", anio * 100 + mes_num
    return nombre_archivo, 999999
