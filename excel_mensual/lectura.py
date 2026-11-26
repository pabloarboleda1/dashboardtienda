"""Lectura y limpieza de las hojas de cada archivo mensual."""

import re
import unicodedata

import pandas as pd
import streamlit as st

from excel_mensual.textos import (
    COLUMNAS_EXCEL_CONSIGNACIONES, FILA_ENCABEZADO_CONSIGNACIONES, COLUMNAS_INTERNAS_CONSIGNACIONES,
    ALIAS_ENCABEZADOS_INVENTARIO, normalizar_texto, limpiar_valor_numerico, construir_lookup,
    obtener_columna, detectar_hoja,
)


# --------------------------------------------------------------
# LECTURA: CONSIGNACIONES
# --------------------------------------------------------------
@st.cache_data(show_spinner=False)
def leer_consignaciones(archivo_bytes, nombre_archivo):
    xls = pd.ExcelFile(archivo_bytes)
    hoja = detectar_hoja(xls, "consign")
    if hoja is None:
        return None, "no_encontrada", None
    try:
        df = pd.read_excel(xls, sheet_name=hoja, header=FILA_ENCABEZADO_CONSIGNACIONES, usecols=COLUMNAS_EXCEL_CONSIGNACIONES)
    except Exception as e:
        return None, "error_lectura", str(e)
    if len(df.columns) != len(COLUMNAS_INTERNAS_CONSIGNACIONES):
        return None, "columnas_incorrectas", None
    df.columns = COLUMNAS_INTERNAS_CONSIGNACIONES
    return df, hoja, None


def limpiar_consignaciones(df):
    df = df.copy()
    df["Fecha_Pago"] = pd.to_datetime(df["Fecha_Pago"], dayfirst=True, errors="coerce")
    for col in ["Valor_Mercancia", "Envio", "Consignacion_Neto"]:
        df[col] = df[col].apply(limpiar_valor_numerico)
    df["Medio_Pago"] = df["Medio_Pago"].astype(str).str.strip()
    df["Retribucion"] = df["Retribucion"].astype(str).str.strip()
    df["Descripcion"] = df["Descripcion"].astype(str).str.strip()
    for col in ["Medio_Pago", "Retribucion", "Descripcion"]:
        df.loc[df[col].isin(["nan", "None"]), col] = ""
    df = df.dropna(subset=["Fecha_Pago"])
    df["Medio_Pago"] = df["Medio_Pago"].replace("", "Sin especificar")
    for col in ["Valor_Mercancia", "Envio", "Consignacion_Neto"]:
        df[col] = df[col].fillna(0)
    return df


def explotar_productos(df):
    filas = []
    for _, fila in df.iterrows():
        productos = [p.strip() for p in str(fila["Descripcion"]).split(" - ") if p.strip()]
        for p in productos:
            filas.append({"Producto": p, "Periodo": fila["Periodo"], "Periodo_Orden": fila["Periodo_Orden"]})
    if not filas:
        return pd.DataFrame(columns=["Producto", "Periodo", "Periodo_Orden"])
    return pd.DataFrame(filas)


# --------------------------------------------------------------
# LECTURA: INVENTARIO
# --------------------------------------------------------------
@st.cache_data(show_spinner=False)
def leer_inventario(archivo_bytes, nombre_archivo):
    xls = pd.ExcelFile(archivo_bytes)
    hoja = detectar_hoja(xls, "inventario")
    if hoja is None:
        return None, "no_encontrada"
    try:
        df_bruto = pd.read_excel(xls, sheet_name=hoja, header=0)
    except Exception as e:
        return None, f"error_lectura: {e}"

    lookup = construir_lookup(df_bruto.columns, ALIAS_ENCABEZADOS_INVENTARIO)
    campos_requeridos = {
        "Producto": obtener_columna(lookup, "producto"),
        "Compra_Origen": obtener_columna(lookup, "compraorigen"),
        "Cantidad_Fisica": obtener_columna(lookup, "cantidadvendidafisica"),
        "Cantidad_Online": obtener_columna(lookup, "cantidadvendidaonline"),
        "Cantidad_Nomina": obtener_columna(lookup, "cantdeduccionnomina"),
        "Total_Vendido": obtener_columna(lookup, "totalvendido"),
        "Ingresos_Totales": obtener_columna(lookup, "ingresostotales"),
    }
    faltantes = [k for k, v in campos_requeridos.items() if v is None]
    if faltantes:
        return None, f"faltan_columnas: {', '.join(faltantes)}"

    # Opcionales: si faltan, no se cae la lectura — solo quedan en 0 (se usan para
    # rellenar la hoja Retribución FONDO, no son críticos para el resto de la app).
    campos_opcionales = {
        "Fecha": obtener_columna(lookup, "fecha"),
        "Inventario_Inicial": obtener_columna(lookup, "inventarioinicial"),
        "Costo_Unitario": obtener_columna(lookup, "costounitario"),
        "Costo_Total_Compra": obtener_columna(lookup, "costototalcompra"),
        "Precio_Venta_Unitario": obtener_columna(lookup, "precioventaunitario"),
        "Inventario_Final": obtener_columna(lookup, "inventariofinal"),
        "Utilidad_Bruta": obtener_columna(lookup, "utilidadbruta"),
    }

    campos = {**campos_requeridos, **campos_opcionales}
    df = pd.DataFrame()
    for nombre_interno, col_original in campos.items():
        df[nombre_interno] = df_bruto[col_original] if col_original is not None else pd.NA
    return df, None


def limpiar_inventario(df):
    df = df.copy()
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, errors="coerce")
    df["Producto"] = df["Producto"].astype(str).str.strip()
    df.loc[df["Producto"].isin(["nan", "None", ""]), "Producto"] = None
    df["Compra_Origen"] = df["Compra_Origen"].astype(str).str.strip()
    df.loc[df["Compra_Origen"].isin(["nan", "None"]), "Compra_Origen"] = ""
    campos_numericos = [
        "Cantidad_Fisica", "Cantidad_Online", "Cantidad_Nomina", "Total_Vendido", "Ingresos_Totales",
        "Inventario_Inicial", "Costo_Unitario", "Costo_Total_Compra", "Precio_Venta_Unitario",
        "Inventario_Final", "Utilidad_Bruta",
    ]
    for col in campos_numericos:
        df[col] = df[col].apply(limpiar_valor_numerico).fillna(0)
    df = df.dropna(subset=["Producto"])
    return df


def normalizar_nombre_fondo(nombre):
    """Igual que _normalizar_producto del script original: recorta una 'F' final suelta (ej. 'Camiseta M F')."""
    texto = re.sub(r"\s+", " ", str(nombre).strip())
    texto = re.sub(r"\s+f$", "", texto, flags=re.IGNORECASE)
    texto = "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")
    return texto.strip().lower()


@st.cache_data(show_spinner=False)
def leer_master_fondo(archivo_bytes, nombre_archivo):
    """Lee la lista maestra de productos del Fondo desde la hoja 'Retribución FONDO' (columna B = Producto, D = Compra Origen)."""
    xls = pd.ExcelFile(archivo_bytes)
    hoja = detectar_hoja(xls, "retribuci")
    if hoja is None:
        return pd.DataFrame(columns=["Producto", "Compra_Origen"])
    try:
        grid = pd.read_excel(xls, sheet_name=hoja, header=None)
    except Exception:
        return pd.DataFrame(columns=["Producto", "Compra_Origen"])
    filas_master = []
    r = 1  # fila 2 de Excel = índice 1
    while r < grid.shape[0]:
        producto = grid.iat[r, 1] if grid.shape[1] > 1 else None
        if not isinstance(producto, str) or producto.strip() == "":
            break
        origen = grid.iat[r, 3] if grid.shape[1] > 3 else ""
        filas_master.append({"Producto": producto.strip(), "Compra_Origen": str(origen).strip() if pd.notna(origen) else ""})
        r += 1
    return pd.DataFrame(filas_master)


# --------------------------------------------------------------
# LECTURA: TASAS DE RETRIBUCIÓN AL FONDO
# --------------------------------------------------------------
@st.cache_data(show_spinner=False)
def leer_tasas_retribucion(archivo_bytes, nombre_archivo):
    xls = pd.ExcelFile(archivo_bytes)
    hoja = detectar_hoja(xls, "retribuci")
    if hoja is None:
        return {}
    try:
        grid = pd.read_excel(xls, sheet_name=hoja, header=None)
    except Exception:
        return {}
    filas, columnas = grid.shape
    fila_header, col_articulo, col_total = None, None, None
    for r in range(filas):
        for c in range(columnas):
            v = grid.iat[r, c]
            if isinstance(v, str):
                nv = normalizar_texto(v)
                if nv == "articulo":
                    fila_header, col_articulo = r, c
                if nv.startswith("totalretribucion"):
                    col_total = c
        if fila_header is not None and col_total is not None:
            break
    if fila_header is None or col_total is None:
        return {}
    tasas = {}
    r = fila_header + 1
    while r < filas:
        categoria = grid.iat[r, col_articulo]
        tasa = grid.iat[r, col_total]
        if not isinstance(categoria, str) or categoria.strip() == "":
            break
        tasas[normalizar_texto(categoria)] = float(tasa) if pd.notna(tasa) else None
        r += 1
    return tasas
