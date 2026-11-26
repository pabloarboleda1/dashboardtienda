"""
Genera el Excel mensual (Consignaciones, Inventario, Retribución FONDO) desde la base de
datos, con la misma disposición de columnas que lee la página 'Análisis de Excel'.
"""

import io

from openpyxl import Workbook
from openpyxl.comments import Comment

from estilos_excel import hs, ss, ds
from reportes import texto_seguro
from ventas import es_del_fondo

CANAL_A_INVENTARIO = {
    "Física (Consignación)": "fisica",
    "Online (En línea)": "online",
    "Deducción Nómina": "nomina",
}
CANAL_A_MEDIO_PAGO = {
    "Física (Consignación)": "CONSIGNACIÓN",
    "Online (En línea)": "EN LINEA",
    "Deducción Nómina": "NÓMINA",
}
FORMATO_PESOS = "$#,##0"


def nombre_excel(producto):
    """'Camiseta Azul M F'. Sin ' - ', que en Consignaciones separa un producto de otro."""
    if producto is None:
        return "(producto eliminado)"
    nombre = producto.nombre.replace(" - ", " ").strip()
    if nombre.upper().endswith(" F"):
        nombre = nombre[:-2].strip()
    if producto.talla and producto.talla != "Única":
        nombre += f" {producto.talla}"
    return nombre + (" F" if es_del_fondo(producto) else "")


def _fila(hoja, numero, valores, pesos=()):
    """valores: {columna: valor}."""
    for columna, valor in valores.items():
        celda = hoja.cell(row=numero, column=columna, value=texto_seguro(valor) if isinstance(valor, str) else valor)
        ds(celda)
        if columna in pesos:
            celda.number_format = FORMATO_PESOS


def _titulos(hoja, numero, titulos, anchos):
    for j, (titulo, ancho) in enumerate(zip(titulos, anchos), start=1):
        celda = hoja.cell(row=numero, column=j, value=titulo)
        hs(celda)
        hoja.column_dimensions[celda.column_letter].width = ancho


def _totales(ventas):
    cantidades = {"fisica": 0, "online": 0, "nomina": 0}
    for v in ventas:
        clave = CANAL_A_INVENTARIO.get(v.canal)
        if clave:
            cantidades[clave] += v.cantidad
    return (cantidades, sum(v.valor_venta or 0 for v in ventas), sum(v.costo_total or 0 for v in ventas))


def generar_excel_reporte(ventas, productos, compras=(), tasas=()):
    """ventas: Venta vigentes del periodo (con .producto). productos: Producto a listar."""
    por_producto, pedidos = {}, {}
    for v in ventas:
        por_producto.setdefault(v.producto_id, []).append(v)
        pedidos.setdefault(("p", v.pedido_id) if v.pedido_id else ("v", v.id), []).append(v)
    compras_por_producto = {}
    for c in compras:
        compras_por_producto[c.producto_id] = compras_por_producto.get(c.producto_id, 0) + c.costo_total
    productos = sorted(productos, key=lambda p: (p.compra_origen or "", p.nombre, p.talla))

    wb = Workbook()

    # ---------------- Consignaciones: una fila por compra ----------------
    # El análisis lee las columnas F, G, I, J, N, O y P, con encabezados en la fila 2.
    ws1 = wb.active
    ws1.title = "Consignaciones"
    ws1.cell(row=1, column=1, value="CONSIGNACIONES")
    _titulos(ws1, 2, ["N°", "VENTA", "CLIENTE", "IDENTIFICACIÓN", "CANAL", "RETRIBUCIÓN", "MEDIO DE PAGO (CANAL)",
                      "FORMA DE PAGO", "VALOR MERCANCIA", "ENVIO", "UNIDADES", "COMPROBANTE", "OBSERVACIÓN",
                      "CONSIGNACIÓN", "FECHA DE PAGO", "DESCRIPCION"],
             [6, 10, 22, 16, 22, 14, 18, 24, 16, 10, 10, 14, 16, 16, 14, 50])
    for i, lineas in enumerate(sorted(pedidos.values(), key=lambda l: (l[0].fecha, l[0].id)), start=1):
        v = lineas[0]
        origenes = {"FONDO" if x.producto and es_del_fondo(x.producto) else "UCN" for x in lineas}
        total = sum(x.valor_venta or 0 for x in lineas)
        descripcion = " - ".join(n for x in lineas for n in [nombre_excel(x.producto)] * x.cantidad)
        _fila(ws1, i + 2, {
            1: i, 2: v.pedido_id or "", 3: v.cliente_nombre or "", 4: v.cliente_documento or "", 5: v.canal or "",
            6: " - ".join(sorted(origenes, reverse=True)), 7: CANAL_A_MEDIO_PAGO.get(v.canal, v.canal or ""),
            8: v.medio_pago or "", 9: total, 10: 0, 11: sum(x.cantidad for x in lineas),
            12: "SÍ" if v.pedido is not None and v.pedido.comprobante is not None else "NO", 13: "",
            14: total, 15: v.fecha, 16: descripcion,
        }, pesos=(9, 10, 14))
        ws1.cell(row=i + 2, column=15).number_format = "dd/mm/yyyy"

    # ---------------- Inventario ----------------
    ws2 = wb.create_sheet("Inventario")
    _titulos(ws2, 1, ["Producto", "Compra Origen", "Costo Unitario", "Costo Total Compra", "Precio Venta Unitario",
                      "Cantidad Vendida Física", "Cantidad Vendida Online", "Cant Deducción Nómina",
                      "Total Vendido", "Ingresos Totales", "Inventario Final", "Utilidad Bruta"],
             [34, 22, 14, 16, 16, 14, 14, 14, 12, 16, 14, 16])
    ws2["K1"].comment = Comment("Stock actual al momento de exportar, no al cierre del periodo.", "Tienda")
    for fila, p in enumerate(productos, start=2):
        cant, ingresos, costo = _totales(por_producto.get(p.id, []))
        _fila(ws2, fila, {
            1: nombre_excel(p), 2: p.compra_origen or "", 3: p.costo_unitario or 0,
            4: compras_por_producto.get(p.id, 0), 5: p.precio_venta_unitario or 0,
            6: cant["fisica"], 7: cant["online"], 8: cant["nomina"], 9: sum(cant.values()),
            10: ingresos, 11: p.stock_actual or 0, 12: ingresos - costo,
        }, pesos=(3, 4, 5, 10, 12))

    # ---------------- Retribución FONDO ----------------
    # Columna B = producto, D = origen, E..P = cifras. La tabla de tasas va en R:S.
    ws3 = wb.create_sheet("Retribución FONDO")
    _titulos(ws3, 1, ["N°", "Producto", "Categoría", "Compra Origen", "Inventario Inicial", "Costo Unitario",
                      "Costo Total Compra", "Precio Venta Unitario", "Vendida Física", "Vendida Online",
                      "Deducción Nómina", "Total Vendido", "Ingresos Totales", "Inventario Final",
                      "Utilidad Bruta", "Retribución"],
             [6, 34, 24, 22, 12, 14, 16, 16, 12, 12, 12, 12, 16, 14, 16, 16])
    del_fondo = [p for p in productos if es_del_fondo(p)]
    total_retribucion = 0.0
    for i, p in enumerate(del_fondo, start=1):
        vendidas = por_producto.get(p.id, [])
        cant, ingresos, costo = _totales(vendidas)
        retribucion = sum(v.retribucion_fondo or 0 for v in vendidas)
        total_retribucion += retribucion
        _fila(ws3, i + 1, {
            1: i, 2: nombre_excel(p), 3: p.categoria or "", 4: p.compra_origen or "", 5: "",
            6: p.costo_unitario or 0, 7: compras_por_producto.get(p.id, 0), 8: p.precio_venta_unitario or 0,
            9: cant["fisica"], 10: cant["online"], 11: cant["nomina"], 12: sum(cant.values()),
            13: ingresos, 14: p.stock_actual or 0, 15: ingresos - costo, 16: retribucion,
        }, pesos=(6, 7, 8, 13, 15, 16))
    fila_total = len(del_fondo) + 3
    for columna, valor in ((14, "TOTAL A RETRIBUIR"), (16, total_retribucion)):
        celda = ws3.cell(row=fila_total, column=columna, value=valor)
        ss(celda)
        celda.number_format = FORMATO_PESOS

    for columna, titulo, ancho in ((18, "Articulo", 26), (19, "Total retribución por unidad", 28)):
        celda = ws3.cell(row=1, column=columna, value=titulo)
        hs(celda)
        ws3.column_dimensions[celda.column_letter].width = ancho
    for fila, t in enumerate(tasas, start=2):
        _fila(ws3, fila, {18: t.categoria, 19: t.tasa_por_unidad or 0}, pesos=(19,))

    salida = io.BytesIO()
    wb.save(salida)
    salida.seek(0)
    return salida
