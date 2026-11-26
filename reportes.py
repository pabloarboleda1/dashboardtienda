"""Cálculos del dashboard a partir de la base de datos (sin interfaz)."""

import pandas as pd

from models import Venta, Producto

COLUMNAS = ["Compra", "Fecha", "Producto", "Cantidad", "Canal", "Medio de pago", "Cliente",
            "Valor", "Costo", "Utilidad", "Retribución"]


def ventas_df(sesion, desde, hasta):
    """Una fila por producto vendido en el periodo. Excluye las ventas anuladas."""
    filas = (
        sesion.query(Venta, Producto).outerjoin(Producto, Venta.producto_id == Producto.id)
        .filter(Venta.fecha >= desde, Venta.fecha <= hasta, Venta.anulada_en.is_(None))
        .order_by(Venta.fecha.desc(), Venta.id.desc()).all()
    )
    return pd.DataFrame([{
        "Compra": f"#{v.pedido_id}" if v.pedido_id else f"ant-{v.id}",
        "Fecha": v.fecha, "Producto": p.nombre_completo if p else "(eliminado)", "Cantidad": v.cantidad,
        "Canal": v.canal or "Sin especificar", "Medio de pago": v.medio_pago or "Sin registrar",
        "Cliente": v.cliente_nombre or "", "Valor": v.valor_venta or 0, "Costo": v.costo_total or 0,
        "Utilidad": v.utilidad or 0, "Retribución": v.retribucion_fondo or 0,
    } for v, p in filas], columns=COLUMNAS)


def resumen(df):
    ingresos, utilidad = df["Valor"].sum(), df["Utilidad"].sum()
    compras = df["Compra"].nunique()
    return {
        "ingresos": ingresos, "utilidad": utilidad, "compras": compras,
        "unidades": int(df["Cantidad"].sum()), "retribucion": df["Retribución"].sum(),
        "margen": utilidad / ingresos * 100 if ingresos else 0.0,
        "promedio": ingresos / compras if compras else 0.0,
    }


def texto_seguro(valor):
    """Evita que un texto escrito por alguien se ejecute como fórmula al abrirlo en Excel."""
    if isinstance(valor, str) and valor.startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + valor
    return valor
