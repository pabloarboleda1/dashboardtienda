"""Genera el 'Análisis de Fin de Mes' sobre el archivo original."""

import io
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

from estilos_excel import (
    XL_COLOR_SUBTOTAL, XL_COLOR_OK, XL_COLOR_ALERT, XL_FUENTE,
    hs as _hs, ss as _ss, ds as _ds,
)
from excel_mensual.textos import detectar_hoja


def _escribir_hoja_analisis(ws, periodo, datos, resumen_ia=None):
    """Llena una hoja (ya creada) con el contenido del análisis de un periodo."""
    ws.sheet_view.showGridLines = False
    fila = 1

    ws.merge_cells(f"A{fila}:F{fila}")
    c = ws[f"A{fila}"]
    c.value = f"ANÁLISIS DE VENTAS — {periodo} — Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    c.font = Font(name=XL_FUENTE, bold=True, size=13, color="FFFFFF")
    c.fill = PatternFill("solid", start_color="1A3A6B", end_color="1A3A6B")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[fila].height = 26
    fila += 2

    # 1. Recuento de prendas vendidas
    ws.merge_cells(f"A{fila}:F{fila}")
    _hs(ws[f"A{fila}"])
    ws[f"A{fila}"].value = "1. RECUENTO DE PRENDAS VENDIDAS (Inventario)"
    fila += 1
    for j, h in enumerate(["Canal", "Cantidad"], start=1):
        _hs(ws.cell(row=fila, column=j, value=h))
    fila += 1
    df_inv = datos["inventario"]
    canales = [
        ("Física", df_inv["Cantidad_Fisica"].sum()),
        ("Online", df_inv["Cantidad_Online"].sum()),
        ("Deducción Nómina", df_inv["Cantidad_Nomina"].sum()),
    ]
    for label, val in canales:
        _ds(ws.cell(row=fila, column=1, value=label))
        _ds(ws.cell(row=fila, column=2, value=int(val)))
        fila += 1
    total_prendas = sum(v for _, v in canales)
    _ss(ws.cell(row=fila, column=1, value="TOTAL PRENDAS VENDIDAS"))
    _ss(ws.cell(row=fila, column=2, value=int(total_prendas)))
    fila += 2

    # 2. Comparación Consignaciones vs Inventario
    ws.merge_cells(f"A{fila}:F{fila}")
    _hs(ws[f"A{fila}"])
    ws[f"A{fila}"].value = "2. CONTROL DE CALIDAD: PEDIDOS vs INVENTARIO"
    fila += 1
    for j, h in enumerate(["Producto (pedido)", "¿En Inventario?"], start=1):
        _hs(ws.cell(row=fila, column=j, value=h))
    fila += 1
    comparacion = datos["comparacion"]
    if comparacion.empty:
        _ds(ws.cell(row=fila, column=1, value="Sin pedidos para este periodo"))
        fila += 1
    else:
        for _, r in comparacion.iterrows():
            bg = XL_COLOR_OK if r["Coincide"] else XL_COLOR_ALERT
            _ds(ws.cell(row=fila, column=1, value=r["Producto"]), bg=bg)
            _ds(ws.cell(row=fila, column=2, value="SÍ" if r["Coincide"] else "NO ENCONTRADO"), bg=bg)
            fila += 1
    fila += 1

    # 3. Ventas netas
    ws.merge_cells(f"A{fila}:F{fila}")
    _hs(ws[f"A{fila}"])
    ws[f"A{fila}"].value = "3. TOTAL VENTAS NETAS"
    fila += 1
    for j, h in enumerate(["Fuente", "Monto ($)"], start=1):
        _hs(ws.cell(row=fila, column=j, value=h))
    fila += 1
    df_cons = datos["consignaciones"]
    filas_ventas = [
        ("Ingresos Totales (Inventario)", df_inv["Ingresos_Totales"].sum()),
        ("Valor Mercancía (Consignaciones, bruto)", df_cons["Valor_Mercancia"].sum()),
        ("Consignación recibida (neto)", df_cons["Consignacion_Neto"].sum()),
    ]
    for label, val in filas_ventas:
        _ds(ws.cell(row=fila, column=1, value=label))
        c2 = ws.cell(row=fila, column=2, value=float(val))
        _ds(c2)
        c2.number_format = "$#,##0"
        fila += 1
    fila += 1

    # 4. Retribución al Fondo de Empleados
    ws.merge_cells(f"A{fila}:F{fila}")
    _hs(ws[f"A{fila}"])
    ws[f"A{fila}"].value = "4. RETRIBUCIÓN AL FONDO DE EMPLEADOS"
    fila += 1
    encabezados_r = ["Producto", "Categoría", "Unidades Vendidas", "Tasa por Unidad ($)", "Retribución ($)"]
    for j, h in enumerate(encabezados_r, start=1):
        _hs(ws.cell(row=fila, column=j, value=h))
    fila += 1
    retribucion = datos["retribucion"]
    total_retribucion = 0
    if retribucion.empty:
        _ds(ws.cell(row=fila, column=1, value="No hay productos del Fondo con ventas este periodo"))
        fila += 1
    else:
        for _, r in retribucion.iterrows():
            sin_tasa = pd.isna(r["Tasa"])
            bg = XL_COLOR_ALERT if sin_tasa else None
            _ds(ws.cell(row=fila, column=1, value=r["Producto"]), bg=bg)
            _ds(ws.cell(row=fila, column=2, value=r["Categoria"] or "Sin categorizar"), bg=bg)
            _ds(ws.cell(row=fila, column=3, value=int(r["Total_Vendido"])), bg=bg)
            c_tasa = ws.cell(row=fila, column=4, value=None if sin_tasa else float(r["Tasa"]))
            c_retrib = ws.cell(row=fila, column=5, value=None if sin_tasa else float(r["Retribucion"]))
            _ds(c_tasa, bg=bg)
            _ds(c_retrib, bg=bg)
            if not sin_tasa:
                c_tasa.number_format = "$#,##0"
                c_retrib.number_format = "$#,##0"
                total_retribucion += r["Retribucion"]
            fila += 1
    _ss(ws.cell(row=fila, column=1, value="TOTAL A RETRIBUIR"))
    ws.merge_cells(f"A{fila}:D{fila}")
    c_total = ws.cell(row=fila, column=5, value=float(total_retribucion))
    _ss(c_total)
    c_total.number_format = "$#,##0"
    fila += 2

    # 5. Resumen generado por IA (opcional)
    if resumen_ia:
        ws.merge_cells(f"A{fila}:F{fila}")
        _hs(ws[f"A{fila}"])
        ws[f"A{fila}"].value = "5. RESUMEN GENERADO POR IA"
        fila += 1
        filas_texto = max(6, len(resumen_ia) // 80 + 2)
        ws.merge_cells(f"A{fila}:F{fila + filas_texto - 1}")
        celda = ws.cell(row=fila, column=1, value=resumen_ia)
        celda.font = Font(name=XL_FUENTE, size=10)
        celda.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        celda.fill = PatternFill("solid", start_color=XL_COLOR_SUBTOTAL, end_color=XL_COLOR_SUBTOTAL)
        ws.row_dimensions[fila].height = 15 * filas_texto
        fila += filas_texto

    widths = {"A": 32, "B": 22, "C": 16, "D": 16, "E": 16, "F": 16}
    for col_l, w in widths.items():
        ws.column_dimensions[col_l].width = w


# Columnas reales de la hoja "Retribución FONDO" en el archivo original (igual que Inventario)
COLUMNAS_EXCEL_HOJA_FONDO = {
    "Inventario_Inicial": 5, "Costo_Unitario": 6, "Costo_Total_Compra": 7, "Precio_Venta_Unitario": 8,
    "Cantidad_Fisica": 9, "Cantidad_Online": 10, "Cantidad_Nomina": 11, "Total_Vendido": 12,
    "Ingresos_Totales": 13, "Inventario_Final": 14, "Utilidad_Bruta": 15, "Retribucion": 16,
}
COLUMNAS_MONEDA_HOJA_FONDO = [6, 7, 8, 13, 15, 16]  # Costo Unitario, Costo Total, Precio Venta, Ingresos, Utilidad, Retribución


def _actualizar_hoja_fondo_original(wb, hoja_fondo):
    """Rellena, DENTRO del propio archivo original, las columnas E-P de la hoja real
    'Retribución FONDO' (fila 2 en adelante = lista maestra), igual que hace el script."""
    if hoja_fondo is None or hoja_fondo.empty:
        return False
    nombre_hoja = detectar_hoja(_FakeXls(wb.sheetnames), "retribuci")
    if nombre_hoja is None:
        return False
    ws = wb[nombre_hoja]

    num_productos = len(hoja_fondo)
    ultima_fila = 1 + num_productos
    for fila_excel in range(2, ultima_fila + 1):
        for col in range(5, 17):
            ws.cell(row=fila_excel, column=col).value = None

    for i, (_, r) in enumerate(hoja_fondo.iterrows()):
        fila_excel = 2 + i
        for campo, col in COLUMNAS_EXCEL_HOJA_FONDO.items():
            valor = r["Retribucion"] if campo == "Retribucion" else r[campo]
            celda = ws.cell(row=fila_excel, column=col, value=float(valor))
            if col in COLUMNAS_MONEDA_HOJA_FONDO:
                celda.number_format = "$#,##0"
        if r.get("Sin_Tasa"):
            relleno = PatternFill("solid", start_color=XL_COLOR_ALERT, end_color=XL_COLOR_ALERT)
            for col in range(2, 17):
                ws.cell(row=fila_excel, column=col).fill = relleno

    fila_total = ultima_fila + 1
    ws.cell(row=fila_total, column=14, value="TOTAL A RETRIBUIR:").font = Font(name=XL_FUENTE, bold=True)
    c_total = ws.cell(row=fila_total, column=16, value=float(hoja_fondo["Retribucion"].sum()))
    c_total.font = Font(name=XL_FUENTE, bold=True)
    c_total.number_format = "$#,##0"
    return True


class _FakeXls:
    """Envoltorio mínimo para reutilizar detectar_hoja() sobre una lista de nombres de hoja."""
    def __init__(self, sheet_names):
        self.sheet_names = sheet_names


def generar_workbook_completo(archivo_bytes, periodo, datos, resumen_ia=None):
    """Abre el archivo ORIGINAL del usuario y le agrega/actualiza ahí mismo la hoja de
    Análisis y la hoja real 'Retribución FONDO' — un solo archivo completo de salida."""
    wb = load_workbook(io.BytesIO(archivo_bytes))

    nombre_analisis = f"Analisis {periodo}"[:31]
    if nombre_analisis in wb.sheetnames:
        del wb[nombre_analisis]
    ws = wb.create_sheet(nombre_analisis)
    _escribir_hoja_analisis(ws, periodo, datos, resumen_ia)

    hoja_fondo = datos.get("hoja_fondo")
    _actualizar_hoja_fondo_original(wb, hoja_fondo)

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return salida
