"""
====================================================================
 REGISTRO DE VENTAS - GESTOR DE INVENTARIO TIENDA VIRTUAL UCN
====================================================================
Funciona como una caja registradora:
  1. Busca la prenda y toca la talla para agregarla al carrito.
  2. Ajusta cantidades o precios (descuentos).
  3. Elige el canal, adjunta la foto del pago y confirma.
La lógica de guardado está en ventas.py.
====================================================================
"""

import unicodedata
from html import escape

import streamlit as st

import almacen

from common import inyectar_estilos, encabezado, formato_pesos, sidebar_brand, selector_tema, hoy_local
from db import obtener_sesion, solicitar_conexion_si_falta
from models import Producto, CANALES_VENTA, MEDIOS_PAGO, MEDIO_NOMINA
from ventas import (
    ErrorVenta, preparar_comprobante, registrar_pedido, ultimas_ventas,
    pedidos_con_comprobante, adjuntar_comprobante, anular_venta, leer_comprobante,
    huella_de, ventas_con_huella,
)

PRENDAS_POR_PAGINA = 9
TIPOS_IMAGEN = ["jpg", "jpeg", "png", "webp"]

sidebar_brand("Registro de Ventas")
selector_tema()
tema = inyectar_estilos()
st.markdown(
    f"""<style>
    .block-container {{ max-width: 1250px; }}
    .pos-img {{ width:100%; height:130px; object-fit:contain; border-radius:10px; background:{tema['bg_app']}; }}
    .pos-sin-img {{ display:flex; align-items:center; justify-content:center; font-size:2.2rem; }}
    .pos-ir-carrito {{ display:none; }}
    @media (max-width: 640px) {{
        .pos-img {{ height:90px; }}
        .pos-ir-carrito {{ display:block; position:fixed; left:16px; right:16px; bottom:12px; z-index:999;
                           background:#2F6FED; padding:0.8rem; border-radius:12px; text-align:center; font-weight:700; }}
        a.pos-ir-carrito, a.pos-ir-carrito:visited {{ color:#fff; text-decoration:none; }}
        .block-container {{ padding-bottom:6rem; }}
    }}
    .pos-nombre {{ font-weight:700; font-size:0.9rem; line-height:1.25; min-height:2.4rem; margin-top:0.4rem; }}
    .pos-meta {{ font-size:0.76rem; color:{tema['texto_muted']}; }}
    .pos-precio {{ font-weight:800; color:#2F6FED; }}
    .pos-total {{ display:flex; justify-content:space-between; align-items:baseline; padding:0.7rem 0;
                  border-top:2px solid {tema['borde']}; font-weight:700; }}
    .pos-total b {{ font-size:1.7rem; color:#2F6FED; }}
    [data-testid="stVerticalBlockBorderWrapper"] {{ background:{tema['bg_card']}; }}
    </style>""",
    unsafe_allow_html=True,
)
encabezado("Registro de Ventas", "Toca la talla para agregarla, revisa el carrito y confirma el pago.")

if not solicitar_conexion_si_falta():
    st.stop()

sesion = obtener_sesion()
estado = st.session_state
carrito = estado.setdefault("carrito", {})  # {producto_id: {"cantidad", "precio"}}
estado.setdefault("num_venta", 0)           # al cambiar, el formulario de pago queda en blanco


def sin_tildes(texto):
    return "".join(c for c in unicodedata.normalize("NFD", texto.lower()) if unicodedata.category(c) != "Mn")


# ---------------- Acciones del carrito ----------------
def agregar(pid, precio, stock):
    linea = carrito.setdefault(pid, {"cantidad": 0, "precio": float(precio or 0)})
    linea["cantidad"] = min(linea["cantidad"] + 1, stock)


def cambiar(pid, campo):
    carrito[pid][campo] = estado[f"{campo}_{pid}"]


def quitar(pid):
    carrito.pop(pid, None)


def confirmar_venta():
    n = estado["num_venta"]
    archivo = estado.get(f"foto_{n}") or estado.get(f"camara_{n}")
    sesion_venta = obtener_sesion()
    try:
        comprobante = preparar_comprobante(archivo.getvalue()) if archivo else None
        repetido = ventas_con_huella(sesion_venta, huella_de(comprobante)) if comprobante else []
        if repetido and not estado.get(f"repetido_ok_{n}"):
            raise ErrorVenta("Ese comprobante ya se usó en la venta #" + ", #".join(map(str, repetido))
                             + ". Si es un solo pago para varias compras, marca la casilla de confirmación.")
        items = [
            {"producto_id": pid, "cantidad": l["cantidad"], "precio_unitario": l["precio"]}
            for pid, l in carrito.items()
        ]
        pedido_id, total = registrar_pedido(
            sesion_venta, items, estado[f"fecha_{n}"], estado[f"canal_{n}"],
            estado.get(f"cliente_{n}", ""), estado.get(f"documento_{n}", ""), comprobante,
            medio_pago=estado.get(f"medio_{n}"),
        )
    except ErrorVenta as e:
        estado["aviso"] = ("error", str(e))
        return
    except Exception as e:
        estado["aviso"] = ("error", f"No se pudo guardar la venta: {e}")
        return
    finally:
        sesion_venta.close()
    unidades = sum(i["cantidad"] for i in items)
    sin_foto = "" if comprobante else " Quedó sin comprobante: puedes adjuntarlo abajo."
    estado["aviso"] = ("success", f"Venta #{pedido_id} registrada: {unidades} unidad(es) por {formato_pesos(total)}.{sin_foto}")
    carrito.clear()
    estado["num_venta"] += 1


# Los mensajes se guardan en la sesión para que sigan visibles después de recargar.
if "aviso" in estado:
    tipo, mensaje = estado.pop("aviso")
    getattr(st, tipo)(mensaje)

productos = (
    sesion.query(Producto).filter(Producto.activo == 1, Producto.stock_actual > 0)
    .order_by(Producto.nombre, Producto.talla).all()
)
por_id = {p.id: p for p in productos}

# Si el stock cambió desde que se armó el carrito, se ajusta.
for pid in list(carrito):
    if pid not in por_id:
        carrito.pop(pid)
        st.warning("Se quitó del carrito un producto que ya no tiene stock.")
    elif carrito[pid]["cantidad"] > por_id[pid].stock_actual:
        carrito[pid]["cantidad"] = por_id[pid].stock_actual
        st.warning(f"Se ajustó la cantidad de {por_id[pid].nombre_completo} al stock disponible.")

col_catalogo, col_carrito = st.columns([3, 2], gap="large")

# ---------------- 1. Catálogo ----------------
with col_catalogo:
    st.markdown('<div class="section-title">1. Elige los productos</div>', unsafe_allow_html=True)
    if not productos:
        st.warning("No hay productos con stock. Ve a 'Catálogo de Productos' para agregar o importar.")
    else:
        c_buscar, c_categoria = st.columns([3, 2])
        busqueda = c_buscar.text_input("Buscar", placeholder="🔎 Buscar prenda...", label_visibility="collapsed")
        categorias = sorted({p.categoria or "OTRA" for p in productos})
        categoria = c_categoria.selectbox("Categoría", ["Todas las categorías"] + categorias, label_visibility="collapsed")

        prendas = {}  # una tarjeta por prenda y origen, con un botón por talla
        for p in productos:
            if all(t in sin_tildes(p.nombre) for t in sin_tildes(busqueda).split()) \
                    and categoria in ("Todas las categorías", p.categoria or "OTRA"):
                prendas.setdefault((p.nombre, p.compra_origen or "Sin origen"), []).append(p)

        orden_tallas = ["XS", "S", "M", "L", "XL", "XXL", "XXXL"]
        lista = list(prendas.items())
        paginas = max(1, -(-len(lista) // PRENDAS_POR_PAGINA))
        pagina = 1
        if paginas > 1:
            pagina = st.number_input(f"Página (de {paginas})", 1, paginas, 1, key=f"pagina_{busqueda}_{categoria}")
        visibles = lista[(pagina - 1) * PRENDAS_POR_PAGINA: pagina * PRENDAS_POR_PAGINA]
        if not visibles:
            st.caption("Ningún producto coincide con la búsqueda.")

        for inicio in range(0, len(visibles), 3):
            for col, ((nombre, origen), variantes) in zip(st.columns(3), visibles[inicio:inicio + 3]):
                with col.container(border=True):
                    foto = next((v.imagen_base64 for v in variantes
                                 if v.imagen_base64 and v.imagen_base64 != "DEMASIADO_GRANDE"), None)
                    img = (f'<img class="pos-img" src="{escape(foto)}">' if foto
                           else '<div class="pos-img pos-sin-img">🏷️</div>')
                    precios = sorted({v.precio_venta_unitario or 0 for v in variantes})
                    texto_precio = formato_pesos(precios[0])
                    if len(precios) > 1:
                        texto_precio = "Desde " + texto_precio
                    st.markdown(
                        f'{img}<div class="pos-nombre">{escape(nombre)}</div>'
                        f'<div class="pos-meta">{escape(origen)}</div><div class="pos-precio">{texto_precio}</div>',
                        unsafe_allow_html=True,
                    )
                    variantes.sort(key=lambda v: orden_tallas.index(v.talla.upper())
                                   if v.talla.upper() in orden_tallas else len(orden_tallas))
                    for v in variantes:
                        en_carrito = carrito.get(v.id, {}).get("cantidad", 0)
                        libres = v.stock_actual - en_carrito
                        talla = "Agregar" if v.talla == "Única" else f"Talla {v.talla}"
                        st.button(
                            f"＋ {talla} · quedan {libres}", key=f"add_{v.id}", disabled=libres <= 0,
                            width="stretch", on_click=agregar,
                            args=(v.id, v.precio_venta_unitario, v.stock_actual),
                        )

# ---------------- 2 y 3. Carrito y pago ----------------
with col_carrito:
    st.markdown('<div class="section-title" id="carrito">2. Carrito</div>', unsafe_allow_html=True)
    if carrito:  # en el celular el carrito queda abajo: botón fijo para llegar a él
        resumen = formato_pesos(sum(l["cantidad"] * l["precio"] for l in carrito.values()))
        n_items = sum(l["cantidad"] for l in carrito.values())
        st.markdown(f'<a class="pos-ir-carrito" href="#carrito" target="_self">🛒 Ver carrito · {n_items} u. · {resumen}</a>',
                    unsafe_allow_html=True)
    if not carrito:
        st.info("El carrito está vacío. Toca una talla para agregarla.")
    else:
        total = 0.0
        for pid, linea in carrito.items():
            p = por_id[pid]
            with st.container(border=True):
                c_nombre, c_quitar = st.columns([5, 1])
                c_nombre.markdown(f"**{p.nombre_completo}**")
                c_quitar.button("✕", key=f"quitar_{pid}", on_click=quitar, args=(pid,), help="Quitar")
                estado[f"cantidad_{pid}"] = linea["cantidad"]
                estado[f"precio_{pid}"] = linea["precio"]
                c_cant, c_precio = st.columns([2, 3])
                c_cant.number_input("Cantidad", min_value=1, max_value=int(p.stock_actual), step=1,
                                    key=f"cantidad_{pid}", on_change=cambiar, args=(pid, "cantidad"))
                c_precio.number_input("Precio por unidad ($)", min_value=0.0, step=1000.0, format="%.0f",
                                      key=f"precio_{pid}", on_change=cambiar, args=(pid, "precio"))
                subtotal = linea["cantidad"] * linea["precio"]
                total += subtotal
                st.caption(f"Subtotal: {formato_pesos(subtotal)}")
        unidades = sum(l["cantidad"] for l in carrito.values())
        st.markdown(
            f'<div class="pos-total"><span>Total · {unidades} unidad(es)</span><b>{formato_pesos(total)}</b></div>',
            unsafe_allow_html=True,
        )

        st.markdown('<div class="section-title">3. Pago</div>', unsafe_allow_html=True)
        n = estado["num_venta"]
        canal = st.radio("Canal de venta", CANALES_VENTA, key=f"canal_{n}")
        if canal == "Deducción Nómina":
            st.caption(f"Medio de pago: {MEDIO_NOMINA}")
        else:
            st.selectbox("Medio de pago", [m for m in MEDIOS_PAGO if m != MEDIO_NOMINA], key=f"medio_{n}")
        st.date_input("Fecha", value=hoy_local(), max_value=hoy_local(), key=f"fecha_{n}")
        with st.expander("Datos del cliente (opcional)"):
            st.text_input("Nombre del cliente", key=f"cliente_{n}")
            st.text_input("Número de documento", key=f"documento_{n}")

        origen_foto = st.radio("Comprobante de pago", ["Subir imagen", "Tomar foto", "Sin comprobante"],
                               horizontal=True, key=f"origen_foto_{n}")
        archivo = None
        if origen_foto == "Subir imagen":
            archivo = st.file_uploader("Imagen del comprobante", type=TIPOS_IMAGEN, key=f"foto_{n}",
                                       label_visibility="collapsed")
        elif origen_foto == "Tomar foto":
            archivo = st.camera_input("Foto del comprobante", key=f"camara_{n}", label_visibility="collapsed")
        if archivo and origen_foto == "Subir imagen":
            st.image(archivo, width=220)
        if archivo:
            try:
                repetido = ventas_con_huella(sesion, huella_de(preparar_comprobante(archivo.getvalue())))
            except ErrorVenta as e:
                st.error(str(e))
            else:
                if repetido:
                    st.warning("⚠️ Este comprobante ya se usó en la venta #" + ", #".join(map(str, repetido)))
                    st.checkbox("Confirmo que quiero usarlo otra vez", key=f"repetido_ok_{n}")

        st.button(f"✅ Confirmar venta · {formato_pesos(total)}", type="primary",
                  width="stretch", on_click=confirmar_venta)
        st.button("Vaciar carrito", width="stretch", on_click=carrito.clear)

# ---------------- Últimas ventas ----------------
st.markdown('<div class="section-title">Últimas ventas</div>', unsafe_allow_html=True)
grupos = ultimas_ventas(sesion)
if not grupos:
    st.caption("Aún no hay ventas registradas.")
else:
    con_foto = pedidos_con_comprobante(sesion, [i for (t, i), _ in grupos if t == "pedido"])
    for (tipo, ident), lineas in grupos:
        primera = lineas[0]
        tiene = tipo == "pedido" and ident in con_foto
        anulada = all(v.anulada_en for v in lineas)
        total = sum(v.valor_venta or 0 for v in lineas)
        unidades = sum(v.cantidad for v in lineas)
        numero = f"Venta #{ident}" if tipo == "pedido" else "Venta anterior"
        icono = "🚫 ANULADA" if anulada else ("📎" if tiene else "⚠️")
        titulo = (f"{icono}  {numero} · {primera.fecha:%d/%m/%Y} · "
                  f"{unidades} u. · {formato_pesos(total).replace('$', chr(92) + '$')}")
        with st.expander(titulo):
            st.caption(f"{primera.canal} · {primera.medio_pago or 'Medio sin registrar'} · "
                       f"Cliente: {primera.cliente_nombre or '—'}")
            if anulada:
                st.caption(f"Motivo de anulación: {primera.motivo_anulacion}")
            st.dataframe(
                [{"Producto": v.producto.nombre_completo if v.producto else "(eliminado)",
                  "Cantidad": v.cantidad, "Valor": formato_pesos(v.valor_venta or 0),
                  "Utilidad": formato_pesos(v.utilidad or 0),
                  "Retribución": formato_pesos(v.retribucion_fondo or 0)} for v in lineas],
                width="stretch", hide_index=True,
            )
            if tiene:
                if st.toggle("Ver comprobante", key=f"ver_{ident}"):
                    try:
                        foto = leer_comprobante(sesion, ident)
                    except almacen.ErrorAlmacen as e:
                        st.error(str(e))
                    else:
                        st.image(foto, width=360)
                        st.download_button("Descargar", foto, f"comprobante_venta_{ident}.jpg",
                                           "image/jpeg", key=f"bajar_{ident}")
            elif not anulada:
                pendiente = st.file_uploader("Adjuntar comprobante", type=TIPOS_IMAGEN, key=f"adj_{tipo}_{ident}")
                if pendiente and st.button("Guardar comprobante", key=f"guardar_{tipo}_{ident}"):
                    try:
                        jpg = preparar_comprobante(pendiente.getvalue())
                        repetido = ventas_con_huella(sesion, huella_de(jpg))
                        adjuntar_comprobante(sesion, (tipo, ident), jpg)
                    except ErrorVenta as e:
                        st.error(str(e))
                    else:
                        aviso = "Comprobante guardado."
                        if repetido:
                            aviso += " Atención: esa misma imagen está en la venta #" + ", #".join(map(str, repetido))
                        estado["aviso"] = ("warning" if repetido else "success", aviso)
                        st.rerun()
            if not anulada and st.toggle("Anular esta venta", key=f"anular_{tipo}_{ident}"):
                motivo = st.text_input("Motivo", key=f"motivo_{tipo}_{ident}",
                                       placeholder="Ej: devolución, error al digitar")
                st.caption("Las unidades vuelven al stock y la venta deja de contar en los reportes.")
                if st.button("Confirmar anulación", key=f"confirmar_anular_{tipo}_{ident}"):
                    try:
                        anular_venta(sesion, (tipo, ident), motivo)
                    except ErrorVenta as e:
                        st.error(str(e))
                    else:
                        estado["aviso"] = ("success", f"{numero} anulada. El stock quedó devuelto.")
                        st.rerun()

sesion.close()
