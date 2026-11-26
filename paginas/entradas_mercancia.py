"""Entradas de mercancía: registra lo que llega y consulta el historial."""

import streamlit as st

from common import inyectar_estilos, encabezado, formato_pesos, sidebar_brand, selector_tema, hoy_local
from compras import ErrorCompra, registrar_entrada
from db import obtener_sesion, solicitar_conexion_si_falta
from models import Producto, Compra

sidebar_brand("Entradas de Mercancía")
selector_tema()
inyectar_estilos()
encabezado("Entradas de Mercancía", "Registra lo que llega: suma al stock y queda en el historial.")

if not solicitar_conexion_si_falta():
    st.stop()

sesion = obtener_sesion()
estado = st.session_state
lineas = estado.setdefault("entrada", {})  # {producto_id: {"cantidad", "costo_unitario"}}
estado.setdefault("num_entrada", 0)

if "aviso_entrada" in estado:
    st.success(estado.pop("aviso_entrada"))

productos = sesion.query(Producto).filter(Producto.activo == 1).order_by(Producto.nombre, Producto.talla).all()
por_id = {p.id: p for p in productos}
for pid in list(lineas):
    if pid not in por_id:
        lineas.pop(pid)

if not productos:
    st.warning("Primero crea los productos en 'Catálogo de Productos'.")
    st.stop()

st.markdown('<div class="section-title">Agregar producto a la entrada</div>', unsafe_allow_html=True)
elegido = st.selectbox(
    "Producto (escribe para buscar)", list(por_id),
    format_func=lambda i: f"{por_id[i].nombre_completo} · {por_id[i].compra_origen or 'Sin origen'} · stock {por_id[i].stock_actual}",
)
c1, c2 = st.columns(2)
cantidad = c1.number_input("Cantidad que llega", min_value=1, step=1)
costo = c2.number_input("Costo por unidad ($)", min_value=0.0, step=1000.0, format="%.0f",
                        value=float(por_id[elegido].costo_unitario or 0), key=f"costo_{elegido}")
if st.button("＋ Agregar a la lista"):
    lineas[elegido] = {"cantidad": int(cantidad), "costo_unitario": float(costo)}

if lineas:
    st.markdown('<div class="section-title">Entrada por confirmar</div>', unsafe_allow_html=True)
    for pid, linea in lineas.items():
        c_texto, c_quitar = st.columns([8, 1])
        c_texto.write(f"**{por_id[pid].nombre_completo}** — {linea['cantidad']} × {formato_pesos(linea['costo_unitario'])}")
        c_quitar.button("✕", key=f"quitar_entrada_{pid}", on_click=lineas.pop, args=(pid,), help="Quitar")
    total = sum(l["cantidad"] * l["costo_unitario"] for l in lineas.values())
    st.write(f"**Total de la compra: {formato_pesos(total)}**".replace("$", "\\$"))
    n = estado["num_entrada"]
    fecha = st.date_input("Fecha", value=hoy_local(), max_value=hoy_local(), key=f"fecha_entrada_{n}")
    nota = st.text_input("Proveedor o número de factura (opcional)", key=f"nota_entrada_{n}", max_chars=200)
    promediar = st.checkbox("Actualizar el costo del producto (promedio ponderado)", value=True)
    if st.button("Confirmar entrada", type="primary", width="stretch"):
        items = [{"producto_id": pid, **l} for pid, l in lineas.items()]
        try:
            registrar_entrada(sesion, items, fecha, nota, promediar)
        except ErrorCompra as e:
            st.error(str(e))
        else:
            estado["aviso_entrada"] = f"Entrada registrada: {sum(i['cantidad'] for i in items)} unidad(es)."
            lineas.clear()
            estado["num_entrada"] += 1
            st.rerun()

st.markdown('<div class="section-title">Historial de entradas</div>', unsafe_allow_html=True)
historial = sesion.query(Compra).order_by(Compra.registrado_en.desc(), Compra.id.desc()).limit(100).all()
if not historial:
    st.caption("Aún no hay entradas registradas.")
else:
    st.dataframe(
        [{"Fecha": c.fecha, "Producto": c.producto.nombre_completo if c.producto else "(eliminado)",
          "Cantidad": c.cantidad, "Costo unitario": formato_pesos(c.costo_unitario),
          "Total": formato_pesos(c.costo_total), "Nota": c.nota or ""} for c in historial],
        width="stretch", hide_index=True,
    )

sesion.close()
