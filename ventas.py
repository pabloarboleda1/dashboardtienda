"""
Lógica del registro de ventas (sin interfaz): comprobantes, guardado de un
pedido con varios productos y consulta de las últimas ventas.
"""

import hashlib
import io
from datetime import datetime

from PIL import Image, ImageOps
from sqlalchemy import update

import almacen
from models import Producto, Venta, Pedido, Comprobante, TasaRetribucion, MEDIO_NOMINA

MAX_BYTES_ORIGINAL = 15 * 1024 * 1024
LADO_MAXIMO_PX = 1600


class ErrorVenta(Exception):
    """Error con un mensaje apto para mostrar a quien registra la venta."""


def preparar_comprobante(datos):
    """Recibe los bytes de una foto y devuelve un JPEG liviano (normalmente < 400 KB)."""
    if len(datos) > MAX_BYTES_ORIGINAL:
        raise ErrorVenta("La imagen pesa más de 15 MB. Usa una más liviana.")
    try:
        imagen = ImageOps.exif_transpose(Image.open(io.BytesIO(datos)))  # respeta la rotación del celular
        imagen.thumbnail((LADO_MAXIMO_PX, LADO_MAXIMO_PX))
        if imagen.mode != "RGB":
            imagen = imagen.convert("RGBA")
            fondo = Image.new("RGB", imagen.size, "white")
            fondo.paste(imagen, mask=imagen.getchannel("A"))
            imagen = fondo
        salida = io.BytesIO()
        imagen.save(salida, "JPEG", quality=80, optimize=True)
    except Exception as e:
        raise ErrorVenta("No se pudo leer la imagen. Usa un archivo JPG, PNG o WEBP.") from e
    return salida.getvalue()


def es_del_fondo(producto):
    return (
        (producto.compra_origen or "").strip().upper() == "FONDO DE EMPLEADOS"
        or producto.nombre.strip().upper().endswith(" F")
    )


def huella_de(jpg):
    return hashlib.sha256(jpg).hexdigest()


def ventas_con_huella(sesion, huella):
    """Números de las compras vigentes que ya usaron esta misma imagen de comprobante."""
    filas = (
        sesion.query(Comprobante.pedido_id)
        .join(Venta, Venta.pedido_id == Comprobante.pedido_id)
        .filter(Comprobante.huella == huella, Venta.anulada_en.is_(None))
        .distinct().all()
    )
    return sorted(f[0] for f in filas)


def crear_comprobante(jpg):
    """Guarda la imagen en Storage si está configurado; si falla, en la base de datos."""
    comprobante = Comprobante(imagen=jpg, huella=huella_de(jpg))
    if almacen.configurado():
        try:
            comprobante.ruta = almacen.guardar(jpg)
            comprobante.imagen = b""
        except almacen.ErrorAlmacen:
            pass
    return comprobante


def leer_comprobante(sesion, pedido_id):
    fila = sesion.query(Comprobante.imagen, Comprobante.ruta).filter_by(pedido_id=pedido_id).one()
    return almacen.leer(fila.ruta) if fila.ruta else bytes(fila.imagen)


def mover_a_storage(sesion, limite=50):
    """Pasa a Storage las fotos que siguen en la base de datos. Devuelve cuántas movió."""
    ids = [f[0] for f in sesion.query(Comprobante.id).filter(Comprobante.ruta.is_(None)).limit(limite)]
    for ident in ids:
        c = sesion.get(Comprobante, ident)
        datos = bytes(c.imagen)
        ruta = almacen.guardar(datos)
        if almacen.leer(ruta) != datos:  # solo se borra la copia local si la remota quedó bien
            raise almacen.ErrorAlmacen("La copia en Storage no coincide con la original.")
        c.ruta, c.huella, c.imagen = ruta, huella_de(datos), b""
        sesion.commit()
    return len(ids)


def anular_venta(sesion, clave, motivo):
    """Anula una compra completa y devuelve las unidades al stock. El registro se conserva."""
    motivo = motivo.strip()
    if not motivo:
        raise ErrorVenta("Escribe el motivo de la anulación.")
    tipo, ident = clave
    columna = Venta.pedido_id if tipo == "pedido" else Venta.id
    try:
        anuladas = 0
        for venta in sesion.query(Venta).filter(columna == ident).all():
            # La condición evita devolver el stock dos veces si se anula al mismo tiempo.
            resultado = sesion.execute(
                update(Venta).where(Venta.id == venta.id, Venta.anulada_en.is_(None))
                .values(anulada_en=datetime.utcnow(), motivo_anulacion=motivo[:200])
            )
            if resultado.rowcount == 1:
                anuladas += 1
                sesion.execute(
                    update(Producto).where(Producto.id == venta.producto_id)
                    .values(stock_actual=Producto.stock_actual + venta.cantidad)
                )
        if not anuladas:
            raise ErrorVenta("Esta venta ya estaba anulada.")
        sesion.commit()
    except Exception:
        sesion.rollback()
        raise


def registrar_pedido(sesion, items, fecha, canal, cliente_nombre="", cliente_documento="", comprobante=None,
                     medio_pago=None):
    """Guarda un pedido completo: o se guardan todos los productos o ninguno.

    items: lista de dicts {"producto_id", "cantidad", "precio_unitario"}.
    comprobante: bytes JPEG ya preparados, o None.
    Devuelve (id_del_pedido, total).
    """
    if not items:
        raise ErrorVenta("Agrega al menos un producto.")
    if canal == "Deducción Nómina":
        medio_pago = MEDIO_NOMINA
    foto = None
    try:
        pedido = Pedido()
        sesion.add(pedido)
        total = 0.0
        for item in items:
            cantidad, precio = int(item["cantidad"]), float(item["precio_unitario"])
            producto = sesion.get(Producto, item["producto_id"])
            if producto is None or cantidad < 1 or precio < 0:
                raise ErrorVenta("Hay un producto con datos no válidos en el carrito.")
            # Descuento de stock en una sola instrucción: si dos personas venden la
            # última unidad al tiempo, solo una de las dos ventas se guarda.
            resultado = sesion.execute(
                update(Producto)
                .where(Producto.id == producto.id, Producto.activo == 1, Producto.stock_actual >= cantidad)
                .values(stock_actual=Producto.stock_actual - cantidad)
            )
            if resultado.rowcount != 1:
                raise ErrorVenta(f"Ya no hay stock suficiente de '{producto.nombre_completo}'.")

            valor = precio * cantidad
            costo = (producto.costo_unitario or 0) * cantidad
            retribucion = 0.0
            if es_del_fondo(producto):
                tasa = sesion.query(TasaRetribucion).filter_by(categoria=producto.categoria).first()
                retribucion = ((tasa.tasa_por_unidad or 0) * cantidad) if tasa else 0.0
            pedido.ventas.append(Venta(
                producto_id=producto.id, fecha=fecha, cantidad=cantidad, canal=canal, medio_pago=medio_pago,
                cliente_nombre=cliente_nombre.strip() or None,
                cliente_documento=cliente_documento.strip() or None,
                valor_venta=valor, costo_total=costo, utilidad=valor - costo, retribucion_fondo=retribucion,
            ))
            total += valor
        if comprobante:  # se sube solo cuando el stock ya quedó validado
            foto = crear_comprobante(comprobante)
            pedido.comprobante = foto
        sesion.commit()
        return pedido.id, total
    except Exception:
        sesion.rollback()
        if foto is not None and foto.__dict__.get("ruta"):
            try:
                almacen.borrar(foto.__dict__["ruta"])
            except almacen.ErrorAlmacen:
                pass
        raise


def ultimas_ventas(sesion, limite=15):
    """Las últimas compras, agrupadas por pedido. Cada venta antigua cuenta como una compra."""
    grupos = {}
    consulta = sesion.query(Venta).order_by(Venta.registrado_en.desc(), Venta.id.desc())
    for venta in consulta.yield_per(100):
        clave = ("pedido", venta.pedido_id) if venta.pedido_id else ("venta", venta.id)
        if clave not in grupos and len(grupos) == limite:
            break
        grupos.setdefault(clave, []).append(venta)
    return list(grupos.items())


def pedidos_con_comprobante(sesion, ids):
    filas = sesion.query(Comprobante.pedido_id).filter(Comprobante.pedido_id.in_(ids)).all()
    return {f[0] for f in filas}


def adjuntar_comprobante(sesion, clave, imagen):
    """Agrega el comprobante a una compra que se guardó sin él (incluye ventas antiguas)."""
    tipo, ident = clave
    if tipo == "venta":
        venta = sesion.get(Venta, ident)
        pedido = venta.pedido or Pedido(registrado_en=venta.registrado_en)
        venta.pedido = pedido
    else:
        pedido = sesion.get(Pedido, ident)
    if pedido.comprobante is None:
        pedido.comprobante = crear_comprobante(imagen)
    sesion.commit()
