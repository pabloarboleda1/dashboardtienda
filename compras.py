"""Entradas de mercancía: suman stock, guardan historial y actualizan el costo."""

from sqlalchemy import update, case, func

from models import Producto, Compra


class ErrorCompra(Exception):
    pass


def registrar_entrada(sesion, items, fecha, nota="", promediar_costo=True):
    """items: [{"producto_id", "cantidad", "costo_unitario"}]. Guarda todo o nada.

    Con promediar_costo, el costo del producto pasa a ser el promedio ponderado entre lo
    que había en stock y lo que entra. Las ventas ya registradas no cambian.
    """
    if not items:
        raise ErrorCompra("Agrega al menos un producto.")
    try:
        for item in items:
            pid = item["producto_id"]
            cantidad, costo = int(item["cantidad"]), float(item["costo_unitario"])
            if cantidad < 1 or costo < 0:
                raise ErrorCompra("Revisa las cantidades y costos.")
            stock = func.coalesce(Producto.stock_actual, 0)
            cambios = []
            if promediar_costo:
                promedio = (stock * func.coalesce(Producto.costo_unitario, 0) + cantidad * costo) / (stock + cantidad)
                cambios.append((Producto.costo_unitario, case((stock > 0, promedio), else_=costo)))
            cambios.append((Producto.stock_actual, stock + cantidad))  # va de último (importa en MySQL)
            resultado = sesion.execute(update(Producto).where(Producto.id == pid).ordered_values(*cambios))
            if resultado.rowcount != 1:
                raise ErrorCompra("Uno de los productos ya no existe.")
            sesion.add(Compra(
                producto_id=pid, fecha=fecha, cantidad=cantidad, costo_unitario=costo,
                costo_total=costo * cantidad, nota=nota.strip()[:200] or None,
            ))
        sesion.commit()
    except Exception:
        sesion.rollback()
        raise
