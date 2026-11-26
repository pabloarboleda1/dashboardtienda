"""
Análisis de Excel: compara los archivos "Control_Integral_Inventario_<MES>.xlsx".
Solo interfaz; la lógica está en el paquete excel_mensual/.
"""

import io
import zipfile
from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from common import inyectar_estilos, encabezado, render_kpi, formato_pesos, sidebar_brand, selector_tema
from excel_mensual.textos import detectar_periodo
from excel_mensual.lectura import (
    leer_consignaciones, limpiar_consignaciones, explotar_productos, leer_inventario,
    limpiar_inventario, leer_master_fondo, leer_tasas_retribucion,
)
from excel_mensual.calculos import (
    calcular_retribucion, calcular_hoja_retribucion_fondo, comparar_consignaciones_inventario,
    detectar_errores_inventario, detectar_productos_fondo_ausentes,
)
from excel_mensual.salida_excel import generar_workbook_completo
from excel_mensual.ia import (
    GROQ_DISPONIBLE, obtener_api_key_groq, construir_contexto_periodo,
    preguntar_ia_con_herramientas, generar_resumen_ia,
)

ACENTO_INGRESOS = "#2F6FED"
ACENTO_BRUTO = "#8B5CF6"
ACENTO_UNIDADES = "#15B36F"
ACENTO_PEDIDOS = "#F5A524"
ACENTO_ALERTA = "#E5484D"
ACENTO_RETRIBUCION = "#F5A524"
PALETA_CATEGORIAS = ["#2F6FED", "#F5A524", "#15B36F", "#E5484D", "#8B5CF6", "#0EA5B7", "#F45D9C"]

sidebar_brand("Análisis de Excel")
selector_tema()
tema = inyectar_estilos(ancho=1250)


st.sidebar.markdown('<div class="sidebar-section">Archivos mensuales</div>', unsafe_allow_html=True)
archivos_subidos = st.sidebar.file_uploader(
    "Cargar uno o varios archivos (.xlsx)", type=["xlsx"], accept_multiple_files=True,
    label_visibility="collapsed",
    help="Puedes cargar varios archivos mensuales a la vez (ej: Junio, Julio, Agosto) para compararlos.",
)

encabezado("Análisis de Excel", "Compara tus archivos mensuales: ingresos, control de calidad y retribución al Fondo.")

if not archivos_subidos:
    st.info("Carga uno o varios archivos \"Control_Integral_Inventario_<MES>.xlsx\" desde el panel izquierdo.")
    st.caption(
        "La app lee la hoja 'Consignaciones' (pedidos), la hoja 'Inventario' (catálogo y ventas por canal) "
        "y la hoja 'Retribución FONDO' (tasas) — ese formato es fijo."
    )
    st.stop()

# --------------------------------------------------------------
# LECTURA DE TODOS LOS ARCHIVOS
# --------------------------------------------------------------
info_archivos = []
for archivo in archivos_subidos:
    df_cons_bruto, hoja_cons, detalle_error = leer_consignaciones(archivo, archivo.name)
    if df_cons_bruto is None:
        if hoja_cons == "no_encontrada":
            st.error(f"{archivo.name}: no se encontró una hoja llamada 'Consignaciones'.")
        elif hoja_cons == "columnas_incorrectas":
            st.error(f"{archivo.name}: la hoja 'Consignaciones' no tiene las columnas esperadas (F, G, I, J, N, O, P).")
        else:
            st.error(f"{archivo.name}: no se pudo leer 'Consignaciones' ({detalle_error}).")
        continue
    df_cons = limpiar_consignaciones(df_cons_bruto)

    df_inv_bruto, error_inv = leer_inventario(archivo, archivo.name)
    df_inv = limpiar_inventario(df_inv_bruto) if df_inv_bruto is not None else None
    if df_inv is None:
        st.warning(
            f"{archivo.name}: no se pudo leer la hoja 'Inventario' correctamente ({error_inv}). "
            "El control de calidad y la retribución al Fondo no estarán disponibles para este archivo."
        )

    tasas = leer_tasas_retribucion(archivo, archivo.name)
    if df_inv is not None and not tasas:
        st.warning(f"{archivo.name}: no se encontró la tabla de tasas en 'Retribución FONDO'; la retribución no se calculará para este archivo.")

    master_fondo = leer_master_fondo(archivo, archivo.name)
    if df_inv is not None and master_fondo.empty:
        st.warning(f"{archivo.name}: no se encontró la lista de productos en 'Retribución FONDO'; esa hoja no se generará en el Excel para este archivo.")

    etiqueta_sugerida, orden_sugerido = detectar_periodo(archivo.name, df_cons["Fecha_Pago"])
    info_archivos.append({
        "archivo": archivo.name, "archivo_bytes": archivo.getvalue(), "df_cons": df_cons, "df_inv": df_inv,
        "tasas": tasas, "master_fondo": master_fondo,
        "etiqueta_sugerida": etiqueta_sugerida, "orden_sugerido": orden_sugerido,
    })

if not info_archivos:
    st.stop()

todas_confiables = all(info["orden_sugerido"] != 999999 for info in info_archivos)
with st.expander("Periodos detectados por archivo", expanded=not todas_confiables):
    for info in info_archivos:
        info["etiqueta_final"] = st.text_input(
            info["archivo"], value=info["etiqueta_sugerida"], key=f"periodo_{info['archivo']}",
        ) or info["etiqueta_sugerida"]

partes_cons = []
datos_por_periodo = {}
for info in info_archivos:
    periodo = info["etiqueta_final"]
    df_cons_parte = info["df_cons"].copy()
    df_cons_parte["Periodo"] = periodo
    df_cons_parte["Periodo_Orden"] = info["orden_sugerido"]
    df_cons_parte["Archivo"] = info["archivo"]
    partes_cons.append(df_cons_parte)

    productos_pedidos = explotar_productos(df_cons_parte)
    comparacion = comparar_consignaciones_inventario(productos_pedidos, info["df_inv"]) if info["df_inv"] is not None else pd.DataFrame(columns=["Producto", "Periodo", "Periodo_Orden", "Coincide"])
    retribucion = calcular_retribucion(info["df_inv"], info["tasas"]) if info["df_inv"] is not None else pd.DataFrame()
    hoja_fondo = calcular_hoja_retribucion_fondo(info["df_inv"], info["master_fondo"], info["tasas"]) if info["df_inv"] is not None else pd.DataFrame()

    datos_por_periodo[periodo] = {
        "archivo_bytes": info["archivo_bytes"], "archivo_nombre": info["archivo"],
        "inventario": info["df_inv"] if info["df_inv"] is not None else pd.DataFrame(
            columns=["Fecha", "Producto", "Compra_Origen", "Cantidad_Fisica", "Cantidad_Online", "Cantidad_Nomina", "Total_Vendido", "Ingresos_Totales"]
        ),
        "consignaciones": df_cons_parte,
        "productos_pedidos": productos_pedidos,
        "comparacion": comparacion,
        "retribucion": retribucion,
        "hoja_fondo": hoja_fondo,
    }

df = pd.concat(partes_cons, ignore_index=True)
if df.empty:
    st.error("No quedaron pedidos válidos (con fecha de pago) en los archivos cargados.")
    st.stop()

orden_periodos = df[["Periodo", "Periodo_Orden"]].drop_duplicates().sort_values("Periodo_Orden")["Periodo"].tolist()

# --------------------------------------------------------------
# FILTROS
# --------------------------------------------------------------
st.sidebar.markdown('<div class="sidebar-section">Filtros</div>', unsafe_allow_html=True)
periodos_seleccionados = st.sidebar.multiselect("Periodo", options=orden_periodos, default=orden_periodos)

canales_disponibles = sorted(df["Medio_Pago"].unique().tolist())
canales_seleccionados = st.sidebar.multiselect("Canal de venta (Medio de Pago)", options=canales_disponibles, default=canales_disponibles)

df_filtrado = df[df["Periodo"].isin(periodos_seleccionados) & df["Medio_Pago"].isin(canales_seleccionados)]

st.sidebar.markdown('<div class="sidebar-section">Resumen de carga</div>', unsafe_allow_html=True)
for info in info_archivos:
    st.sidebar.caption(f"{info['etiqueta_final']} — {info['archivo']} ({len(info['df_cons'])} pedidos)")

st.sidebar.markdown('<div class="sidebar-section">Asistente de IA (Groq)</div>', unsafe_allow_html=True)
if not GROQ_DISPONIBLE:
    st.sidebar.caption("Falta instalar el paquete 'groq' (agregado a requirements.txt).")
groq_api_key = obtener_api_key_groq()
if GROQ_DISPONIBLE and not groq_api_key:
    clave_ingresada = st.sidebar.text_input(
        "Pega tu Groq API Key", type="password",
        help="Solo se usa en esta sesión, no se guarda en ningún archivo.",
    )
    if clave_ingresada:
        st.session_state["groq_api_key_sesion"] = clave_ingresada
        groq_api_key = clave_ingresada
        st.rerun()
elif GROQ_DISPONIBLE:
    st.sidebar.caption("API key cargada para esta sesión.")

st.sidebar.markdown('<div class="sidebar-section">Análisis de fin de mes</div>', unsafe_allow_html=True)
incluir_resumen_ia = False
if GROQ_DISPONIBLE and groq_api_key:
    incluir_resumen_ia = st.sidebar.checkbox("Incluir resumen ejecutivo generado por IA", value=False)

if st.sidebar.button("Generar Análisis de Fin de Mes", width="stretch"):
    resumen_ia_por_periodo = {}
    if incluir_resumen_ia:
        with st.spinner("Generando resumen con IA..."):
            for periodo in periodos_seleccionados:
                try:
                    contexto = construir_contexto_periodo(periodo, datos_por_periodo[periodo], incluir_pedidos=False)
                    resumen_ia_por_periodo[periodo] = generar_resumen_ia(periodo, contexto, groq_api_key)
                except Exception as e:
                    st.sidebar.warning(f"No se pudo generar el resumen IA de {periodo}: {e}")

    with st.spinner("Generando archivo completo..."):
        if len(periodos_seleccionados) == 1:
            periodo = periodos_seleccionados[0]
            datos = datos_por_periodo[periodo]
            salida = generar_workbook_completo(datos["archivo_bytes"], periodo, datos, resumen_ia_por_periodo.get(periodo))
            nombre_base = datos["archivo_nombre"].rsplit(".", 1)[0]
            st.session_state["excel_analisis"] = salida
            st.session_state["excel_analisis_nombre"] = f"{nombre_base}_Actualizado.xlsx"
            st.session_state["excel_analisis_mime"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        else:
            buffer_zip = io.BytesIO()
            with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                for periodo in periodos_seleccionados:
                    datos = datos_por_periodo[periodo]
                    salida = generar_workbook_completo(datos["archivo_bytes"], periodo, datos, resumen_ia_por_periodo.get(periodo))
                    nombre_base = datos["archivo_nombre"].rsplit(".", 1)[0]
                    zf.writestr(f"{nombre_base}_Actualizado.xlsx", salida.getvalue())
            buffer_zip.seek(0)
            st.session_state["excel_analisis"] = buffer_zip
            st.session_state["excel_analisis_nombre"] = f"Analisis_Ventas_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
            st.session_state["excel_analisis_mime"] = "application/zip"

if "excel_analisis" in st.session_state:
    if len(periodos_seleccionados) > 1:
        st.sidebar.caption("Como hay varios periodos, se genera un .zip con un Excel completo por cada mes.")
    st.sidebar.download_button(
        "Descargar Excel",
        data=st.session_state["excel_analisis"],
        file_name=st.session_state["excel_analisis_nombre"],
        mime=st.session_state["excel_analisis_mime"],
        width="stretch",
    )

if df_filtrado.empty:
    st.warning("No hay datos para los filtros seleccionados.")
    st.stop()

productos_filtrados = explotar_productos(df_filtrado)

# --------------------------------------------------------------
# DETECTOR DE ERRORES EN EL EXCEL
# --------------------------------------------------------------
st.markdown('<div class="section-title">Detector de Errores en el Excel</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="section-caption">Revisa el Inventario de cada periodo seleccionado buscando totales que no cuadran, '
    'precios/costos en cero, ventas con pérdida, inventario negativo, duplicados y productos del Fondo ausentes.</div>',
    unsafe_allow_html=True,
)

hallazgos = []
for periodo in periodos_seleccionados:
    datos_p = datos_por_periodo[periodo]
    hallazgos.extend(detectar_errores_inventario(periodo, datos_p["inventario"]))
    hallazgos.extend(detectar_productos_fondo_ausentes(periodo, datos_p.get("hoja_fondo")))

if not hallazgos:
    st.markdown('<div class="qa-ok">No se encontraron inconsistencias en el Inventario de los periodos seleccionados.</div>', unsafe_allow_html=True)
else:
    df_hallazgos = pd.DataFrame(hallazgos)
    orden_severidad = {"alta": 0, "media": 1, "baja": 2}
    df_hallazgos["_orden"] = df_hallazgos["Severidad"].map(orden_severidad)
    df_hallazgos = df_hallazgos.sort_values(["_orden", "Periodo", "Producto"]).drop(columns="_orden")

    n_alta = (df_hallazgos["Severidad"] == "alta").sum()
    n_media = (df_hallazgos["Severidad"] == "media").sum()
    n_baja = (df_hallazgos["Severidad"] == "baja").sum()

    if n_alta > 0:
        st.markdown(
            f'<div class="qa-alert">{n_alta} inconsistencia(s) de alta severidad, {n_media} media(s) y {n_baja} baja(s) / informativa(s).</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            f'<div class="qa-ok">Sin errores graves — {n_media} inconsistencia(s) media(s) y {n_baja} baja(s) / informativa(s) para revisar.</div>',
            unsafe_allow_html=True,
        )

    etiqueta_severidad = {"alta": "🔴 Alta", "media": "🟡 Media", "baja": "⚪ Baja / informativa"}
    df_mostrar_hallazgos = df_hallazgos.copy()
    df_mostrar_hallazgos["Severidad"] = df_mostrar_hallazgos["Severidad"].map(etiqueta_severidad)
    with st.expander(f"Ver el detalle de los {len(df_hallazgos)} hallazgo(s)", expanded=n_alta > 0):
        st.dataframe(df_mostrar_hallazgos, width="stretch", hide_index=True)

st.write("")

# --------------------------------------------------------------
# KPIs
# --------------------------------------------------------------
ingresos_netos = df_filtrado["Consignacion_Neto"].sum()
valor_bruto = df_filtrado["Valor_Mercancia"].sum()
unidades_totales = len(productos_filtrados)
pedidos_totales = len(df_filtrado)

col1, col2, col3, col4 = st.columns(4)
render_kpi(col1, "Ingresos (Consignación neta)", formato_pesos(ingresos_netos), ACENTO_INGRESOS)
render_kpi(col2, "Valor Mercancía (bruto)", formato_pesos(valor_bruto), ACENTO_BRUTO)
render_kpi(col3, "Unidades vendidas", f"{unidades_totales:,.0f}".replace(",", "."), ACENTO_UNIDADES)
render_kpi(col4, "Pedidos totales", f"{pedidos_totales:,.0f}".replace(",", "."), ACENTO_PEDIDOS)

st.write("")
hay_comparacion = len(periodos_seleccionados) > 1

# --------------------------------------------------------------
# GRÁFICOS
# --------------------------------------------------------------
col_izq, col_der = st.columns(2)

with col_izq:
    st.markdown('<div class="section-title">Ingresos por Canal de Venta</div>', unsafe_allow_html=True)
    por_canal = df_filtrado.groupby("Medio_Pago", as_index=False)["Consignacion_Neto"].sum().sort_values("Consignacion_Neto", ascending=False)
    colores_canal = [PALETA_CATEGORIAS[i % len(PALETA_CATEGORIAS)] for i in range(len(por_canal))]
    fig_canal = px.bar(
        por_canal, x="Medio_Pago", y="Consignacion_Neto", template=tema["plotly_template"],
        text_auto=".2s", labels={"Medio_Pago": "", "Consignacion_Neto": "Ingresos ($)"},
    )
    fig_canal.update_traces(marker_color=colores_canal)
    fig_canal.update_layout(
        showlegend=False, paper_bgcolor=tema["bg_card"], plot_bgcolor=tema["bg_card"],
        font=dict(family="Inter, sans-serif", color=tema["texto"]), margin=dict(t=10, l=10, r=10, b=10),
    )
    st.plotly_chart(fig_canal, width="stretch", key="grafico_canal")

with col_der:
    st.markdown('<div class="section-title">Ingresos vs. Valor Mercancía por Periodo</div>', unsafe_allow_html=True)
    resumen_periodo = (
        df_filtrado.groupby(["Periodo", "Periodo_Orden"], as_index=False)
        .agg(Consignacion_Neto=("Consignacion_Neto", "sum"), Valor_Mercancia=("Valor_Mercancia", "sum"))
        .sort_values("Periodo_Orden")
    )
    fig_periodo = go.Figure()
    fig_periodo.add_trace(go.Bar(
        x=resumen_periodo["Periodo"], y=resumen_periodo["Consignacion_Neto"],
        name="Ingresos (neto)", marker_color=ACENTO_INGRESOS,
        text=resumen_periodo["Consignacion_Neto"].apply(formato_pesos), textposition="outside",
    ))
    fig_periodo.add_trace(go.Bar(
        x=resumen_periodo["Periodo"], y=resumen_periodo["Valor_Mercancia"],
        name="Valor Mercancía (bruto)", marker_color=ACENTO_BRUTO,
        text=resumen_periodo["Valor_Mercancia"].apply(formato_pesos), textposition="outside",
    ))
    fig_periodo.update_layout(
        barmode="group", template=tema["plotly_template"],
        paper_bgcolor=tema["bg_card"], plot_bgcolor=tema["bg_card"],
        font=dict(family="Inter, sans-serif", color=tema["texto"]),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
        margin=dict(t=40, l=10, r=10, b=10),
    )
    st.plotly_chart(fig_periodo, width="stretch", key="grafico_periodo")

st.markdown('<div class="section-title">Top 5 Productos Más Vendidos (unidades)</div>', unsafe_allow_html=True)
if productos_filtrados.empty:
    st.caption("No hay productos identificables en las descripciones filtradas.")
else:
    top_total = productos_filtrados.groupby("Producto", as_index=False).size().rename(columns={"size": "Unidades"})
    top_total = top_total.sort_values("Unidades", ascending=False).head(5)
    productos_top = top_total["Producto"].tolist()
    data_top = productos_filtrados[productos_filtrados["Producto"].isin(productos_top)]

    if hay_comparacion:
        top_por_periodo = data_top.groupby(["Producto", "Periodo", "Periodo_Orden"], as_index=False).size().rename(columns={"size": "Unidades"})
        orden_categoria = top_total.sort_values("Unidades", ascending=True)["Producto"].tolist()
        fig_top = px.bar(
            top_por_periodo, x="Unidades", y="Producto", color="Periodo", orientation="h", barmode="group",
            template=tema["plotly_template"], category_orders={"Producto": orden_categoria, "Periodo": orden_periodos},
            color_discrete_sequence=PALETA_CATEGORIAS,
        )
    else:
        top_ordenado = top_total.sort_values("Unidades", ascending=True)
        fig_top = px.bar(top_ordenado, x="Unidades", y="Producto", orientation="h", template=tema["plotly_template"], text_auto=True)
        fig_top.update_traces(marker_color=ACENTO_INGRESOS)

    fig_top.update_layout(
        paper_bgcolor=tema["bg_card"], plot_bgcolor=tema["bg_card"],
        font=dict(family="Inter, sans-serif", color=tema["texto"]), margin=dict(t=10, l=10, r=10, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
        yaxis_title="", xaxis_title="Unidades vendidas",
    )
    st.plotly_chart(fig_top, width="stretch", key="grafico_top")

# --------------------------------------------------------------
# CONTROL DE CALIDAD: CONSIGNACIONES vs INVENTARIO
# --------------------------------------------------------------
st.write("")
st.markdown('<div class="section-title">Control de Calidad: Pedidos vs. Inventario</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="section-caption">Compara cada producto de los pedidos filtrados contra el catálogo de Inventario del mismo periodo.</div>',
    unsafe_allow_html=True,
)

comparaciones_filtradas = []
for periodo in periodos_seleccionados:
    comp = datos_por_periodo[periodo]["comparacion"]
    if not comp.empty:
        comparaciones_filtradas.append(comp)

if not comparaciones_filtradas:
    st.caption("No hay datos de Inventario disponibles para calcular el control de calidad.")
else:
    comp_total = pd.concat(comparaciones_filtradas, ignore_index=True)
    total_prod = len(comp_total)
    sin_match = comp_total[~comp_total["Coincide"]]
    n_sin_match = len(sin_match)

    if n_sin_match == 0:
        st.markdown(f'<div class="qa-ok">Los {total_prod} productos de los pedidos coinciden con el Inventario.</div>', unsafe_allow_html=True)
    else:
        st.markdown(
            f'<div class="qa-alert">{n_sin_match} de {total_prod} productos de los pedidos no se encontraron en el Inventario del mismo periodo.</div>',
            unsafe_allow_html=True,
        )
        with st.expander("Ver productos sin coincidencia"):
            resumen_sin_match = sin_match.groupby(["Producto", "Periodo"], as_index=False).size().rename(columns={"size": "Veces"})
            st.dataframe(resumen_sin_match.sort_values("Veces", ascending=False), width="stretch", hide_index=True)

# --------------------------------------------------------------
# RETRIBUCIÓN AL FONDO DE EMPLEADOS
# --------------------------------------------------------------
st.write("")
st.markdown('<div class="section-title">Retribución al Fondo de Empleados</div>', unsafe_allow_html=True)

retribuciones_filtradas = []
for periodo in periodos_seleccionados:
    r = datos_por_periodo[periodo]["retribucion"]
    if not r.empty:
        r = r.copy()
        r["Periodo"] = periodo
        retribuciones_filtradas.append(r)

if not retribuciones_filtradas:
    st.caption("No hay productos de origen 'Fondo de Empleados' con ventas en los periodos seleccionados.")
else:
    retribucion_total = pd.concat(retribuciones_filtradas, ignore_index=True)
    total_a_retribuir = retribucion_total["Retribucion"].sum(skipna=True)

    kpi_col, tabla_col = st.columns([1, 2])
    render_kpi(kpi_col, "Total a Retribuir al Fondo", formato_pesos(total_a_retribuir), ACENTO_RETRIBUCION)

    with tabla_col:
        tabla_retribucion = retribucion_total[["Periodo", "Producto", "Categoria", "Total_Vendido", "Tasa", "Retribucion"]].rename(columns={
            "Categoria": "Categoría", "Total_Vendido": "Unidades", "Tasa": "Tasa por Unidad", "Retribucion": "Retribución",
        })
        tabla_retribucion["Categoría"] = tabla_retribucion["Categoría"].fillna("Sin categorizar")
        st.dataframe(
            tabla_retribucion.style.format({"Tasa por Unidad": lambda v: formato_pesos(v) if pd.notna(v) else "—",
                                             "Retribución": lambda v: formato_pesos(v) if pd.notna(v) else "—"}),
            width="stretch", hide_index=True,
        )
    if tabla_retribucion["Categoría"].eq("Sin categorizar").any():
        st.caption("Los productos 'Sin categorizar' no calzan con Camiseta/Chaqueta/Chompa/Gorra y no se incluyen en el total.")

# --------------------------------------------------------------
# COSTOS Y UTILIDAD (INVENTARIO)
# --------------------------------------------------------------
st.write("")
st.markdown('<div class="section-title">Costos y Utilidad (Inventario)</div>', unsafe_allow_html=True)

partes_inv = []
for periodo in periodos_seleccionados:
    dfi = datos_por_periodo[periodo]["inventario"]
    if dfi is not None and not dfi.empty:
        dfi_p = dfi.copy()
        dfi_p["Periodo"] = periodo
        partes_inv.append(dfi_p)

if not partes_inv:
    st.caption("No hay datos de Inventario disponibles para los periodos seleccionados.")
else:
    df_inv_filtrado = pd.concat(partes_inv, ignore_index=True)
    costo_total = df_inv_filtrado["Costo_Total_Compra"].sum()
    ingresos_inv = df_inv_filtrado["Ingresos_Totales"].sum()
    utilidad_total = df_inv_filtrado["Utilidad_Bruta"].sum()
    margen_inv = (utilidad_total / ingresos_inv * 100) if ingresos_inv else 0

    col_c1, col_c2, col_c3, col_c4 = st.columns(4)
    render_kpi(col_c1, "Costo Total Compra", formato_pesos(costo_total), ACENTO_BRUTO)
    render_kpi(col_c2, "Ingresos (Inventario)", formato_pesos(ingresos_inv), ACENTO_INGRESOS)
    render_kpi(col_c3, "Utilidad Bruta", formato_pesos(utilidad_total), ACENTO_UNIDADES if utilidad_total >= 0 else ACENTO_ALERTA)
    render_kpi(col_c4, "Margen sobre Ingresos", f"{margen_inv:,.1f}%".replace(",", "X").replace(".", ",").replace("X", "."), ACENTO_PEDIDOS)

    st.write("")
    vendidos = df_inv_filtrado[df_inv_filtrado["Total_Vendido"] > 0].copy()
    if vendidos.empty:
        st.caption("Ningún producto registra unidades vendidas en Inventario para este filtro.")
    else:
        top_rentabilidad = (
            vendidos.groupby("Producto", as_index=False)
            .agg(Unidades=("Total_Vendido", "sum"), Costo_Unitario=("Costo_Unitario", "first"),
                 Precio_Venta_Unitario=("Precio_Venta_Unitario", "first"), Ingresos=("Ingresos_Totales", "sum"),
                 Utilidad=("Utilidad_Bruta", "sum"))
        )
        top_rentabilidad["Margen %"] = (top_rentabilidad["Utilidad"] / top_rentabilidad["Ingresos"].replace(0, pd.NA) * 100).fillna(0)
        top_rentabilidad = top_rentabilidad.sort_values("Utilidad", ascending=False)

        col_izq2, col_der2 = st.columns(2)
        with col_izq2:
            st.markdown("**Top 5 productos por utilidad**")
            top5_util = top_rentabilidad.head(5)
            fig_util = px.bar(
                top5_util.sort_values("Utilidad", ascending=True), x="Utilidad", y="Producto", orientation="h",
                template=tema["plotly_template"], text_auto=".2s",
            )
            colores_util = [ACENTO_UNIDADES if v >= 0 else ACENTO_ALERTA for v in top5_util.sort_values("Utilidad", ascending=True)["Utilidad"]]
            fig_util.update_traces(marker_color=colores_util)
            fig_util.update_layout(
                paper_bgcolor=tema["bg_card"], plot_bgcolor=tema["bg_card"],
                font=dict(family="Inter, sans-serif", color=tema["texto"]), margin=dict(t=10, l=10, r=10, b=10),
                yaxis_title="", xaxis_title="Utilidad ($)",
            )
            st.plotly_chart(fig_util, width="stretch", key="grafico_utilidad_top")
        with col_der2:
            st.markdown("**Bottom 5 productos por utilidad**")
            bottom5_util = top_rentabilidad.tail(5)
            fig_util_b = px.bar(
                bottom5_util.sort_values("Utilidad", ascending=True), x="Utilidad", y="Producto", orientation="h",
                template=tema["plotly_template"], text_auto=".2s",
            )
            colores_util_b = [ACENTO_UNIDADES if v >= 0 else ACENTO_ALERTA for v in bottom5_util.sort_values("Utilidad", ascending=True)["Utilidad"]]
            fig_util_b.update_traces(marker_color=colores_util_b)
            fig_util_b.update_layout(
                paper_bgcolor=tema["bg_card"], plot_bgcolor=tema["bg_card"],
                font=dict(family="Inter, sans-serif", color=tema["texto"]), margin=dict(t=10, l=10, r=10, b=10),
                yaxis_title="", xaxis_title="Utilidad ($)",
            )
            st.plotly_chart(fig_util_b, width="stretch", key="grafico_utilidad_bottom")

        with st.expander("Ver tabla completa de rentabilidad por producto"):
            tabla_r = top_rentabilidad.rename(columns={
                "Costo_Unitario": "Costo Unitario", "Precio_Venta_Unitario": "Precio Venta Unitario",
            })
            st.dataframe(
                tabla_r.style.format({
                    "Costo Unitario": formato_pesos, "Precio Venta Unitario": formato_pesos,
                    "Ingresos": formato_pesos, "Utilidad": formato_pesos, "Margen %": "{:.1f}%",
                }),
                width="stretch", hide_index=True,
            )

    # --- Alertas de inventario bajo (según el periodo más reciente seleccionado) ---
    # Nota: se muestra siempre que haya datos de Inventario, sin importar si hubo ventas.
    st.write("")
    st.markdown("**Alertas de Inventario Bajo**", unsafe_allow_html=True)
    periodo_reciente = [p for p in orden_periodos if p in periodos_seleccionados]
    periodo_reciente = periodo_reciente[-1] if periodo_reciente else None

    if periodo_reciente is None:
        st.caption("Selecciona al menos un periodo para ver el inventario disponible.")
    else:
        df_inv_reciente = datos_por_periodo[periodo_reciente]["inventario"]
        if df_inv_reciente is None or df_inv_reciente.empty:
            st.caption(f"No hay datos de Inventario para {periodo_reciente}.")
        else:
            stock_actual = df_inv_reciente.groupby("Producto", as_index=False)["Inventario_Final"].sum()
            stock_actual = stock_actual.sort_values("Inventario_Final", ascending=True)
            umbral = st.slider(
                "Umbral de unidades para alerta", min_value=0, max_value=15, value=3,
                help=f"Se muestran los productos con Inventario Final ≤ este valor, según el periodo más reciente seleccionado ({periodo_reciente}).",
            )
            bajo_umbral = stock_actual[stock_actual["Inventario_Final"] <= umbral]
            st.caption(f"Inventario de referencia: {periodo_reciente} (el más reciente entre los periodos seleccionados).")
            if bajo_umbral.empty:
                st.markdown(f'<div class="qa-ok">Ningún producto está en o por debajo de {umbral} unidades.</div>', unsafe_allow_html=True)
            else:
                st.markdown(
                    f'<div class="qa-alert">{len(bajo_umbral)} producto(s) en o por debajo de {umbral} unidades — considera reabastecer.</div>',
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    bajo_umbral.rename(columns={"Inventario_Final": "Unidades Restantes"}),
                    width="stretch", hide_index=True,
                )

# --------------------------------------------------------------
# TABLA COMPARATIVA POR PERIODO
# --------------------------------------------------------------
if hay_comparacion:
    st.write("")
    st.markdown('<div class="section-title">Resumen Comparativo por Periodo</div>', unsafe_allow_html=True)
    unidades_por_periodo = productos_filtrados.groupby("Periodo", as_index=False).size().rename(columns={"size": "Unidades Vendidas"})
    pedidos_por_periodo = df_filtrado.groupby("Periodo", as_index=False).size().rename(columns={"size": "Pedidos"})
    tabla = resumen_periodo.merge(unidades_por_periodo, on="Periodo", how="left").merge(pedidos_por_periodo, on="Periodo", how="left")
    tabla["Unidades Vendidas"] = tabla["Unidades Vendidas"].fillna(0).astype(int)
    tabla = tabla.rename(columns={"Consignacion_Neto": "Ingresos (neto)", "Valor_Mercancia": "Valor Mercancía"})
    tabla = tabla[["Periodo", "Ingresos (neto)", "Valor Mercancía", "Unidades Vendidas", "Pedidos"]]
    st.dataframe(
        tabla.style.format({"Ingresos (neto)": formato_pesos, "Valor Mercancía": formato_pesos}),
        width="stretch", hide_index=True,
    )

st.write("")

# --------------------------------------------------------------
# TABLA DE DATOS FILTRADOS
# --------------------------------------------------------------
st.markdown('<div class="section-title">Pedidos Filtrados</div>', unsafe_allow_html=True)
df_mostrar = df_filtrado[[
    "Periodo", "Fecha_Pago", "Medio_Pago", "Retribucion", "Descripcion",
    "Valor_Mercancia", "Envio", "Consignacion_Neto",
]].sort_values("Fecha_Pago", ascending=False).reset_index(drop=True)
df_mostrar = df_mostrar.rename(columns={
    "Fecha_Pago": "Fecha de Pago", "Medio_Pago": "Canal", "Retribucion": "Retribución",
    "Descripcion": "Descripción", "Valor_Mercancia": "Valor Mercancía", "Envio": "Envío",
    "Consignacion_Neto": "Consignación (neto)",
})
st.dataframe(df_mostrar, width="stretch", hide_index=True)

csv_descarga = df_mostrar.to_csv(index=False).encode("utf-8-sig")
st.download_button("Descargar pedidos filtrados (CSV)", data=csv_descarga, file_name="ventas_filtradas.csv", mime="text/csv")

# --------------------------------------------------------------
# PREGÚNTALE A LA IA
# --------------------------------------------------------------
st.write("")
st.markdown('<div class="section-title">Pregúntale a la IA sobre estos datos</div>', unsafe_allow_html=True)

if not GROQ_DISPONIBLE:
    st.caption("Instala el paquete 'groq' (ver requirements.txt) para activar esta sección.")
elif not groq_api_key:
    st.caption("Pega tu Groq API Key en la barra lateral para activar el chat.")
else:
    if "historial_chat_ia" not in st.session_state:
        st.session_state["historial_chat_ia"] = []

    for msg in st.session_state["historial_chat_ia"]:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    pregunta = st.chat_input("Ej: ¿cuál fue el producto más vendido? ¿por qué bajó la retribución este mes?")
    if pregunta:
        st.session_state["historial_chat_ia"].append({"role": "user", "content": pregunta})
        with st.chat_message("user"):
            st.markdown(pregunta)
        with st.chat_message("assistant"):
            with st.spinner("Consultando los datos..."):
                try:
                    historial_para_ia = [
                        {"role": m["role"], "content": m["content"]}
                        for m in st.session_state["historial_chat_ia"][-6:-1]
                    ]
                    respuesta = preguntar_ia_con_herramientas(
                        pregunta, groq_api_key, periodos_seleccionados, datos_por_periodo, historial=historial_para_ia,
                    )
                except Exception as e:
                    respuesta = f"No se pudo consultar la IA: {e}"
                st.markdown(respuesta)
        st.session_state["historial_chat_ia"].append({"role": "assistant", "content": respuesta})

    if st.session_state.get("historial_chat_ia"):
        if st.button("Limpiar conversación"):
            st.session_state["historial_chat_ia"] = []
            st.rerun()
