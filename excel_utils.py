"""
Utilidades para leer la hoja "Inventario" de un Excel mensual y separar
cada producto en (nombre base, talla, es del Fondo) para poblar el
catálogo de la base de datos.
"""

import re

import pandas as pd

from excel_mensual import textos
from excel_mensual.textos import ALIAS_ENCABEZADOS_INVENTARIO, construir_lookup, obtener_columna

PATRON_TALLA = re.compile(r"\s+(XXXL|XXL|XL|XS|S|M|L)$", flags=re.IGNORECASE)


def categoria_retribucion(nombre_producto):
    return textos.categoria_retribucion(nombre_producto) or "OTRA"


def parsear_producto_inventario(nombre_crudo):
    """'Camiseta Blanca Mujer S F' -> ('Camiseta Blanca Mujer', 'S', True)"""
    texto = re.sub(r"\s+", " ", str(nombre_crudo).strip())
    es_fondo_por_nombre = bool(re.search(r"\s+F$", texto, flags=re.IGNORECASE))
    if es_fondo_por_nombre:
        texto = re.sub(r"\s+F$", "", texto, flags=re.IGNORECASE).strip()
    match = PATRON_TALLA.search(texto)
    if match:
        talla = match.group(1).upper()
        nombre_base = texto[: match.start()].strip()
    else:
        talla = "Única"
        nombre_base = texto
    return nombre_base, talla, es_fondo_por_nombre


def limpiar_valor_numerico(valor):
    return textos.limpiar_valor_numerico(valor) or 0.0


def leer_catalogo_desde_inventario(archivo):
    """Lee la hoja 'Inventario' de un Excel y devuelve una lista de dicts listos para
    previsualizar/importar: nombre, talla, categoria, compra_origen, costo_unitario,
    precio_venta_unitario, stock_actual (= Inventario Final)."""
    xls = pd.ExcelFile(archivo)
    hoja = next((n for n in xls.sheet_names if "inventario" in n.strip().lower()), None)
    if hoja is None:
        return None, "No se encontró una hoja llamada 'Inventario' en este archivo."

    df = pd.read_excel(xls, sheet_name=hoja, header=0)
    lookup = construir_lookup(df.columns, ALIAS_ENCABEZADOS_INVENTARIO)
    col_producto = obtener_columna(lookup, "producto")
    col_origen = obtener_columna(lookup, "compraorigen")
    col_costo = obtener_columna(lookup, "costounitario")
    col_precio = obtener_columna(lookup, "precioventaunitario")
    col_inv_final = obtener_columna(lookup, "inventariofinal")

    faltantes = [n for n, c in [("Producto", col_producto), ("Compra origen", col_origen)] if c is None]
    if faltantes:
        return None, f"Faltan columnas esperadas en 'Inventario': {', '.join(faltantes)}."

    filas = []
    for _, r in df.iterrows():
        nombre_crudo = r[col_producto]
        if pd.isna(nombre_crudo) or not str(nombre_crudo).strip():
            continue
        nombre_base, talla, es_fondo_por_nombre = parsear_producto_inventario(nombre_crudo)
        origen_excel = str(r[col_origen]).strip() if col_origen and pd.notna(r[col_origen]) else ""

        if es_fondo_por_nombre or "fondo" in origen_excel.lower():
            origen_final = "FONDO DE EMPLEADOS"
        elif origen_excel:
            origen_final = origen_excel.upper()
        else:
            origen_final = "OTRO"

        filas.append({
            "nombre_original": str(nombre_crudo).strip(),
            "nombre": nombre_base,
            "talla": talla,
            "categoria": categoria_retribucion(nombre_base),
            "compra_origen": origen_final,
            "costo_unitario": limpiar_valor_numerico(r[col_costo]) if col_costo else 0.0,
            "precio_venta_unitario": limpiar_valor_numerico(r[col_precio]) if col_precio else 0.0,
            "stock_actual": int(limpiar_valor_numerico(r[col_inv_final])) if col_inv_final else 0,
        })

    return filas, None
