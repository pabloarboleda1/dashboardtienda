"""Dashboard de ventas, conectado directamente a la base de datos."""

from datetime import timedelta

import plotly.express as px
import streamlit as st
from sqlalchemy import func

import almacen
from common import (
    inyectar_estilos, encabezado, render_kpi, formato_pesos, sidebar_brand, selector_tema, hoy_local, grafico,
    ACENTO_INGRESOS, ACENTO_UNIDADES, ACENTO_UTILIDAD_POS, ACENTO_UTILIDAD_NEG, ACENTO_MARGEN,
)
from db import obtener_sesion, solicitar_conexion_si_falta
from models import Venta, Producto, Comprobante
from reportes import ventas_df, resumen, texto_seguro
from ventas import mover_a_storage

sidebar_brand("Reporte de Ventas")
selector_tema()
tema = inyectar_estilos(ancho=1250)
encabezado("Reporte de Ventas", "Tus ventas registradas, al día.")

if not solicitar_conexion_si_falta():
    st.stop()

sesion = obtener_sesion()
hoy = hoy_local()
inicio_mes = hoy.replace(day=1)
fin_anterior = inicio_mes - timedelta(days=1)
PERIODOS = {
    "Este mes": (inicio_mes, hoy),
    "Mes anterior": (fin_anterior.replace(day=1), fin_anterior),
    "Hoy": (hoy, hoy),
    "Últimos 90 días": (hoy - timedelta(days=89), hoy),
    "Este año": (hoy.replace(month=1, day=1), hoy),
    "Otro rango": None,
}
c1, c2, c3 = st.columns(3)
periodo = c1.selectbox("Periodo", list(PERIODOS))
if PERIODOS[periodo]:
    desde, hasta = PERIODOS[periodo]
else:
    r1, r2 = st.columns(2)
    desde = r1.date_input("Desde", value=inicio_mes)
    hasta = r2.date_input("Hasta", value=hoy)

df = ventas_df(sesion, desde, hasta)
canales = c2.multiselect("Canal", sorted(df["Canal"].unique()), placeholder="Todos")
medios = c3.multiselect("Medio de pago", sorted(df["Medio de pago"].unique()), placeholder="Todos")
if canales:
    df = df[df["Canal"].isin(canales)]
if medios:
    df = df[df["Medio de pago"].isin(medios)]
st.caption(f"Del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y} · las ventas anuladas no cuentan.")


def barras(datos, x, y, titulo, es_dinero=True, horizontal=False):
    """Gráfico de barras de una sola serie."""
    st.markdown(f'<div class="section-title">{titulo}</div>', unsafe_allow_html=True)
    fig = px.bar(datos, x=x, y=y, orientation="h" if horizontal else "v")
    valor = "x" if horizontal else "y"
    formato = "$%{" + valor + ":,.0f}" if es_dinero else "%{" + valor + "}"
    categoria = "%{" + ("y" if horizontal else "x") + "}"
    fig.update_traces(marker_color=ACENTO_INGRESOS, hovertemplate=f"{categoria}<br>{formato}<extra></extra>")
    fig.update_layout(xaxis_title="", yaxis_title="", margin=dict(t=10, l=10, r=10, b=10),
                      height=320, separators=",.", barcornerradius=4)
    if not horizontal:
        fig.update_xaxes(type="category")
    grafico(fig, tema, f"grafico_{titulo}")


if df.empty:
    st.info("No hay ventas registradas con estos filtros.")
else:
    r = resumen(df)
    k = st.columns(4)
    render_kpi(k[0], "Ingresos", formato_pesos(r["ingresos"]), ACENTO_INGRESOS)
    render_kpi(k[1], "Utilidad", formato_pesos(r["utilidad"]),
               ACENTO_UTILIDAD_POS if r["utilidad"] >= 0 else ACENTO_UTILIDAD_NEG)
    render_kpi(k[2], "Margen", f"{r['margen']:.1f}%".replace(".", ","), ACENTO_MARGEN)
    render_kpi(k[3], "Retribución al Fondo", formato_pesos(r["retribucion"]), ACENTO_MARGEN)
    st.write("")
    k = st.columns(3)
    render_kpi(k[0], "Compras", str(r["compras"]), ACENTO_UNIDADES)
    render_kpi(k[1], "Unidades vendidas", str(r["unidades"]), ACENTO_UNIDADES)
    render_kpi(k[2], "Promedio por compra", formato_pesos(r["promedio"]), ACENTO_INGRESOS)

    por_dia = df.groupby("Fecha", as_index=False)["Valor"].sum()
    por_dia["Fecha"] = por_dia["Fecha"].map(lambda f: f"{f:%d/%m/%y}")  # texto: una barra por día
    barras(por_dia, "Fecha", "Valor", "Ingresos por día")
    izq, der = st.columns(2)
    with izq:
        barras(df.groupby("Canal", as_index=False)["Valor"].sum(), "Canal", "Valor", "Ingresos por canal")
    with der:
        barras(df.groupby("Medio de pago", as_index=False)["Valor"].sum(), "Medio de pago", "Valor",
               "Ingresos por medio de pago")
    por_producto = df.groupby("Producto", as_index=False)[["Cantidad", "Utilidad"]].sum()
    izq, der = st.columns(2)
    with izq:
        barras(por_producto.nlargest(5, "Cantidad").iloc[::-1], "Cantidad", "Producto",
               "Más vendidos (unidades)", es_dinero=False, horizontal=True)
    with der:
        barras(por_producto.nlargest(5, "Utilidad").iloc[::-1], "Utilidad", "Producto",
               "Mayor utilidad", horizontal=True)

    st.markdown('<div class="section-title">Detalle de ventas</div>', unsafe_allow_html=True)
    dinero = ["Valor", "Costo", "Utilidad", "Retribución"]
    st.dataframe(df.style.format({c: formato_pesos for c in dinero}), width="stretch", hide_index=True)
    seguro = df.copy()
    for columna in ["Producto", "Cliente"]:
        seguro[columna] = seguro[columna].map(texto_seguro)
    st.download_button("Descargar ventas (CSV)", seguro.to_csv(index=False).encode("utf-8-sig"),
                       f"ventas_{desde:%Y%m%d}_{hasta:%Y%m%d}.csv", "text/csv")

# ---------------- Pendientes ----------------
st.markdown('<div class="section-title">Pendientes</div>', unsafe_allow_html=True)
# Compras vigentes sin foto (todo el historial; el efectivo y la nómina no la necesitan).
sin_foto = (
    sesion.query(func.count(func.distinct(func.coalesce(Venta.pedido_id, -Venta.id))))
    .outerjoin(Comprobante, Comprobante.pedido_id == Venta.pedido_id)
    .filter(Venta.anulada_en.is_(None), Comprobante.id.is_(None),
            func.coalesce(Venta.medio_pago, "").notin_(["Efectivo", "Deducción nómina"]),
            func.coalesce(Venta.canal, "") != "Deducción Nómina")
    .scalar()
)
if sin_foto:
    st.warning(f"{sin_foto} compra(s) sin comprobante de pago. Adjúntalo desde 'Registro de Ventas'.")
else:
    st.caption("Todas las compras que lo requieren tienen comprobante.")

umbral = st.slider("Alerta de stock bajo (unidades)", 0, 15, 3)
bajos = (sesion.query(Producto).filter(Producto.activo == 1, Producto.stock_actual <= umbral)
         .order_by(Producto.stock_actual, Producto.nombre).all())
if bajos:
    st.dataframe([{"Producto": p.nombre_completo, "Origen": p.compra_origen, "Unidades": p.stock_actual}
                  for p in bajos], width="stretch", hide_index=True)
else:
    st.caption("Ningún producto está en o por debajo de ese nivel.")

# ---------------- Espacio de las fotos ----------------
with st.expander("Almacenamiento de comprobantes"):
    en_base, peso = sesion.query(
        func.count(Comprobante.id), func.coalesce(func.sum(func.length(Comprobante.imagen)), 0)
    ).filter(Comprobante.ruta.is_(None)).one()
    en_storage = sesion.query(Comprobante).filter(Comprobante.ruta.isnot(None)).count()
    st.write(f"En la base de datos: **{en_base}** foto(s), {peso / 1_048_576:.1f} MB. "
             f"En Supabase Storage: **{en_storage}**.")
    if not almacen.configurado():
        st.caption("Para usar Storage agrega SUPABASE_URL y SUPABASE_SERVICE_KEY en los Secrets.")
    elif en_base and st.button("Mover hasta 50 fotos a Storage"):
        try:
            movidas = mover_a_storage(sesion)
        except almacen.ErrorAlmacen as e:
            st.error(str(e))
        else:
            st.success(f"{movidas} foto(s) movidas.")

sesion.close()
