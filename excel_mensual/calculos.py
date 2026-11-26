"""Retribución al Fondo, control de calidad y detección de errores."""

import re

import pandas as pd

from common import formato_pesos
from excel_mensual.lectura import normalizar_nombre_fondo
from excel_mensual.textos import normalizar_texto, categoria_retribucion


def es_producto_fondo(compra_origen, producto):
    """Un producto es del Fondo si su Compra Origen lo indica, O si su nombre termina en
    'F' (ej. 'Camiseta Azul M F') — esta segunda señal es la que manda cuando el origen
    viene ambiguo/mixto (ej. 'UCN - FONDO' a nivel de pedido en Consignaciones)."""
    if isinstance(compra_origen, str) and "fondo" in compra_origen.lower():
        return True
    if isinstance(producto, str) and re.search(r"\s+F$", producto.strip(), flags=re.IGNORECASE):
        return True
    return False


def calcular_retribucion(df_inventario, tasas):
    mask_fondo = df_inventario.apply(lambda r: es_producto_fondo(r["Compra_Origen"], r["Producto"]), axis=1)
    df_fondo = df_inventario[mask_fondo & (df_inventario["Total_Vendido"] > 0)].copy()
    if df_fondo.empty:
        return df_fondo.assign(Categoria=[], Tasa=[], Retribucion=[])
    df_fondo["Categoria"] = df_fondo["Producto"].apply(categoria_retribucion)
    df_fondo["Tasa"] = df_fondo["Categoria"].apply(lambda c: tasas.get(normalizar_texto(c)) if c else None)
    df_fondo["Retribucion"] = df_fondo["Total_Vendido"] * df_fondo["Tasa"]
    return df_fondo


CAMPOS_HOJA_FONDO = [
    "Inventario_Inicial", "Costo_Unitario", "Costo_Total_Compra", "Precio_Venta_Unitario",
    "Cantidad_Fisica", "Cantidad_Online", "Cantidad_Nomina", "Total_Vendido",
    "Ingresos_Totales", "Inventario_Final", "Utilidad_Bruta",
]


def calcular_hoja_retribucion_fondo(df_inventario, master_fondo, tasas):
    """Reproduce la hoja 'Retribución FONDO' completa: una fila por producto de la lista
    maestra (aunque no haya vendido nada este periodo), con sus datos de Inventario y la
    retribución calculada — igual que actualizar_retribucion_fondo() del script original."""
    if master_fondo is None or master_fondo.empty or df_inventario is None or df_inventario.empty:
        return pd.DataFrame()

    mask_fondo = df_inventario.apply(lambda r: es_producto_fondo(r["Compra_Origen"], r["Producto"]), axis=1)
    df_fondo = df_inventario[mask_fondo].copy()
    df_fondo["Clave"] = df_fondo["Producto"].apply(normalizar_nombre_fondo)

    agregados = {"Costo_Unitario": "first", "Precio_Venta_Unitario": "first"}
    for c in CAMPOS_HOJA_FONDO:
        agregados.setdefault(c, "sum")
    agregado = df_fondo.groupby("Clave", as_index=False).agg(agregados)
    lookup = agregado.set_index("Clave").to_dict("index")

    filas = []
    for _, fila_master in master_fondo.iterrows():
        nombre = fila_master["Producto"]
        clave = normalizar_nombre_fondo(nombre)
        datos = lookup.get(clave)
        categoria = categoria_retribucion(nombre)
        tasa = tasas.get(normalizar_texto(categoria)) if categoria else None

        fila = {"Producto": nombre, "Compra_Origen": fila_master["Compra_Origen"], "Categoria": categoria, "Tasa": tasa}
        for c in CAMPOS_HOJA_FONDO:
            fila[c] = float(datos[c]) if datos is not None else 0.0
        total_vendido = fila["Total_Vendido"]
        fila["Retribucion"] = (total_vendido * tasa) if (tasa is not None and total_vendido) else 0.0
        fila["Sin_Tasa"] = tasa is None and total_vendido > 0
        fila["Encontrado_En_Inventario"] = datos is not None
        filas.append(fila)

    return pd.DataFrame(filas)


# --------------------------------------------------------------
# CONTROL DE CALIDAD: CONSIGNACIONES vs INVENTARIO
# --------------------------------------------------------------
def comparar_consignaciones_inventario(productos_pedidos_df, df_inventario):
    """Para cada producto individual de un pedido, busca coincidencia parcial en Inventario."""
    productos_inv_norm = set(normalizar_texto(p) for p in df_inventario["Producto"].dropna() if str(p).strip())
    resultado = productos_pedidos_df.copy()
    if resultado.empty:
        resultado["Coincide"] = []
        return resultado

    def coincide(producto):
        pn = normalizar_texto(producto)
        if not pn:
            return True
        return any(pn in inv or inv in pn for inv in productos_inv_norm if inv)

    resultado["Coincide"] = resultado["Producto"].apply(coincide)
    return resultado


# --------------------------------------------------------------
# DETECTOR DE ERRORES EN EL EXCEL
# --------------------------------------------------------------
TOLERANCIA_PESOS = 5  # diferencia máxima ($) tolerada antes de marcar una inconsistencia de fórmula
TOLERANCIA_UNIDADES = 0.01

def _hallazgo(periodo, tipo, severidad, producto, detalle):
    return {"Periodo": periodo, "Tipo": tipo, "Severidad": severidad, "Producto": producto, "Detalle": detalle}


def detectar_errores_inventario(periodo, df_inventario):
    """Revisa un periodo de Inventario en busca de inconsistencias típicas de captura manual."""
    hallazgos = []
    if df_inventario is None or df_inventario.empty:
        return hallazgos

    for _, r in df_inventario.iterrows():
        producto = r["Producto"]

        # 1. Inventario final negativo (imposible)
        if r["Inventario_Final"] < 0:
            hallazgos.append(_hallazgo(periodo, "Inventario final negativo", "alta", producto,
                                        f"Inventario Final = {r['Inventario_Final']:.0f} (no puede ser negativo)"))

        # 2. Total Vendido vs suma de canales
        suma_canales = r["Cantidad_Fisica"] + r["Cantidad_Online"] + r["Cantidad_Nomina"]
        if abs(r["Total_Vendido"] - suma_canales) > TOLERANCIA_UNIDADES:
            hallazgos.append(_hallazgo(periodo, "Total Vendido no cuadra", "alta", producto,
                                        f"Total Vendido={r['Total_Vendido']:.0f}, pero Física+Online+Nómina={suma_canales:.0f}"))

        # 3. Ingresos Totales vs Precio × Unidades vendidas
        ingresos_esperados = r["Precio_Venta_Unitario"] * r["Total_Vendido"]
        if r["Total_Vendido"] > 0 and abs(r["Ingresos_Totales"] - ingresos_esperados) > TOLERANCIA_PESOS:
            hallazgos.append(_hallazgo(periodo, "Ingresos Totales no cuadra", "media", producto,
                                        f"Registrado={formato_pesos(r['Ingresos_Totales'])}, esperado (Precio×Unidades)={formato_pesos(ingresos_esperados)}"))

        # 4. Precio o costo en cero con ventas registradas
        if r["Total_Vendido"] > 0 and r["Precio_Venta_Unitario"] <= 0:
            hallazgos.append(_hallazgo(periodo, "Precio de venta en cero", "media", producto,
                                        "Tiene unidades vendidas pero el Precio Venta Unitario es 0 o está vacío"))
        if r["Total_Vendido"] > 0 and r["Costo_Unitario"] <= 0:
            hallazgos.append(_hallazgo(periodo, "Costo unitario en cero", "media", producto,
                                        "Tiene unidades vendidas pero el Costo Unitario es 0 o está vacío"))

        # 5. Venta con pérdida (costo mayor al precio de venta)
        if r["Costo_Unitario"] > 0 and r["Precio_Venta_Unitario"] > 0 and r["Costo_Unitario"] > r["Precio_Venta_Unitario"]:
            hallazgos.append(_hallazgo(periodo, "Costo mayor al precio de venta", "media", producto,
                                        f"Costo Unitario={formato_pesos(r['Costo_Unitario'])} > Precio Venta={formato_pesos(r['Precio_Venta_Unitario'])}"))

        # 6. Sin Compra Origen asignada
        if not str(r["Compra_Origen"]).strip():
            hallazgos.append(_hallazgo(periodo, "Sin Compra Origen", "baja", producto,
                                        "La fila no tiene un valor en 'Compra origen'"))

    # 7. Productos duplicados dentro del mismo periodo
    conteos = df_inventario["Producto"].value_counts()
    for producto, veces in conteos[conteos > 1].items():
        hallazgos.append(_hallazgo(periodo, "Producto duplicado", "baja", producto,
                                    f"Aparece {int(veces)} veces en Inventario este periodo"))

    return hallazgos


def detectar_productos_fondo_ausentes(periodo, hoja_fondo):
    """Productos de la lista maestra del Fondo que no aparecieron para nada en el Inventario de este periodo."""
    hallazgos = []
    if hoja_fondo is None or hoja_fondo.empty or "Encontrado_En_Inventario" not in hoja_fondo.columns:
        return hallazgos
    ausentes = hoja_fondo[~hoja_fondo["Encontrado_En_Inventario"]]
    for _, r in ausentes.iterrows():
        hallazgos.append(_hallazgo(periodo, "Producto del Fondo ausente", "baja", r["Producto"],
                                    "No aparece en el Inventario de este periodo (ni con 0 ventas) — revisa si falta agregarlo"))
    return hallazgos
