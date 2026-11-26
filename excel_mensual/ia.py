"""Asistente de IA (Groq) sobre los datos de los Excel."""

import json

import pandas as pd
import streamlit as st

from common import formato_pesos

try:
    from groq import Groq
    GROQ_DISPONIBLE = True
except ImportError:
    GROQ_DISPONIBLE = False

MODELO_GROQ = "openai/gpt-oss-120b"  # llama-3.3-70b-versatile fue descontinuado por Groq en jun/2026


def obtener_api_key_groq():
    """Busca la key primero en st.secrets (uso permanente) y si no existe, deja que el usuario la pegue en la sesión."""
    try:
        clave_guardada = st.secrets.get("GROQ_API_KEY", "")
    except Exception:
        clave_guardada = ""
    if clave_guardada:
        return clave_guardada
    return st.session_state.get("groq_api_key_sesion", "")


def construir_contexto_periodo(periodo, datos, incluir_pedidos=True):
    """Arma un resumen de texto compacto de un periodo para pasarle a la IA como contexto."""
    df_inv = datos["inventario"]
    df_cons = datos["consignaciones"]
    productos_pedidos = datos["productos_pedidos"]
    comparacion = datos["comparacion"]
    retribucion = datos["retribucion"]

    partes = [f"=== DATOS DEL PERIODO: {periodo} ==="]

    ingresos_neto = df_cons["Consignacion_Neto"].sum()
    valor_bruto = df_cons["Valor_Mercancia"].sum()
    partes.append(f"Ingresos netos (Consignación): {formato_pesos(ingresos_neto)}")
    partes.append(f"Valor Mercancía (bruto): {formato_pesos(valor_bruto)}")
    partes.append(f"Pedidos totales: {len(df_cons)}")
    partes.append(f"Unidades vendidas (según pedidos): {len(productos_pedidos)}")

    if not df_cons.empty:
        por_canal = df_cons.groupby("Medio_Pago")["Consignacion_Neto"].sum().sort_values(ascending=False)
        partes.append("Ingresos por canal: " + ", ".join(f"{c}: {formato_pesos(v)}" for c, v in por_canal.items()))

    if not productos_pedidos.empty:
        top5 = productos_pedidos.groupby("Producto").size().sort_values(ascending=False).head(5)
        partes.append("Top 5 productos más vendidos: " + ", ".join(f"{p} ({n} uds)" for p, n in top5.items()))

    if not df_inv.empty:
        partes.append(
            f"Unidades por canal (Inventario) — Física: {int(df_inv['Cantidad_Fisica'].sum())}, "
            f"Online: {int(df_inv['Cantidad_Online'].sum())}, Nómina: {int(df_inv['Cantidad_Nomina'].sum())}"
        )
        partes.append(f"Ingresos Totales (Inventario): {formato_pesos(df_inv['Ingresos_Totales'].sum())}")

    if not comparacion.empty:
        sin_match = comparacion[~comparacion["Coincide"]]
        if sin_match.empty:
            partes.append("Control de calidad: todos los productos de los pedidos coinciden con Inventario.")
        else:
            partes.append(
                f"Control de calidad: {len(sin_match)} producto(s) de pedidos sin coincidencia en Inventario: "
                + ", ".join(sin_match['Producto'].unique()[:10])
            )

    if not retribucion.empty:
        total_r = retribucion["Retribucion"].sum(skipna=True)
        partes.append(f"Retribución al Fondo de Empleados: {formato_pesos(total_r)}")
        detalle_r = "; ".join(
            f"{r['Producto']} ({r['Categoria'] or 'sin categorizar'}): {int(r['Total_Vendido'])} uds"
            for _, r in retribucion.iterrows()
        )
        partes.append(f"Detalle retribución: {detalle_r}")

    if incluir_pedidos and not df_cons.empty:
        cols = ["Fecha_Pago", "Medio_Pago", "Descripcion", "Valor_Mercancia", "Consignacion_Neto"]
        muestra = df_cons[cols].head(200).copy()
        muestra["Fecha_Pago"] = muestra["Fecha_Pago"].dt.strftime("%d/%m/%Y")
        partes.append("Detalle de pedidos (fecha, canal, descripción, valor mercancía, consignación neta):")
        partes.append(muestra.to_csv(index=False))

    return "\n".join(partes)


def definir_herramientas_ia():
    return [
        {
            "type": "function",
            "function": {
                "name": "consultar_pedidos",
                "description": "Busca pedidos reales en Consignaciones. Úsala para preguntas sobre fechas, canales, valores o descripciones específicas de pedidos.",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "periodo": {"type": "string", "description": "Ej: 'Jun 2026'. Si se omite, busca en todos los periodos seleccionados."},
                        "canal": {"type": "string", "description": "Filtra por canal/medio de pago. Acepta 'Online', 'Física' o el valor literal (ej. 'En línea', 'Consignación')."},
                        "producto_contiene": {"type": "string", "description": "Texto a buscar dentro de la descripción del pedido."},
                    },
                },
            },
        },
        {
            "type": "function",
            "function": {
                "name": "consultar_inventario",
                "description": "Consulta el catálogo de Inventario: costos, precios, unidades vendidas por canal, inventario final y utilidad por producto.",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "periodo": {"type": "string", "description": "Ej: 'Jun 2026'. Si se omite, usa todos los periodos seleccionados."},
                        "producto_contiene": {"type": "string", "description": "Texto a buscar en el nombre del producto."},
                        "solo_con_ventas": {"type": "boolean", "description": "Si es true, solo devuelve productos con unidades vendidas > 0."},
                    },
                },
            },
        },
        {
            "type": "function",
            "function": {
                "name": "consultar_retribucion_fondo",
                "description": "Consulta el detalle de retribución al Fondo de Empleados por producto y periodo.",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "periodo": {"type": "string", "description": "Ej: 'Jun 2026'. Si se omite, usa todos los periodos seleccionados."},
                    },
                },
            },
        },
    ]


def _periodos_objetivo(args, periodos_seleccionados):
    p = args.get("periodo")
    return [p] if p else list(periodos_seleccionados)


def _mapear_canal(canal):
    """Traduce sinónimos comunes en español/inglés a los valores reales de Medio_Pago."""
    if not canal:
        return canal
    c = canal.strip().lower()
    equivalencias = {
        "online": "en linea", "en línea": "en linea", "en linea": "en linea",
        "física": "consignaci", "fisica": "consignaci", "tienda física": "consignaci",
    }
    return equivalencias.get(c, canal)


def ejecutar_herramienta_ia(nombre, args, periodos_seleccionados, datos_por_periodo):
    periodos = [p for p in _periodos_objetivo(args, periodos_seleccionados) if p in datos_por_periodo]
    if not periodos:
        return json.dumps({"error": "periodo no encontrado entre los seleccionados"})

    if nombre == "consultar_pedidos":
        partes = []
        for p in periodos:
            df = datos_por_periodo[p]["consignaciones"].copy()
            if args.get("canal"):
                df = df[df["Medio_Pago"].str.contains(_mapear_canal(args["canal"]), case=False, na=False)]
            if args.get("producto_contiene"):
                df = df[df["Descripcion"].str.contains(args["producto_contiene"], case=False, na=False)]
            partes.append(df)
        resultado = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame()
        if resultado.empty:
            return json.dumps({"resultados": []})
        resultado = resultado[["Fecha_Pago", "Medio_Pago", "Descripcion", "Valor_Mercancia", "Consignacion_Neto"]].head(60).copy()
        resultado["Fecha_Pago"] = resultado["Fecha_Pago"].dt.strftime("%d/%m/%Y")
        return json.dumps({"resultados": json.loads(resultado.to_json(orient="records", force_ascii=False))})

    if nombre == "consultar_inventario":
        partes = []
        for p in periodos:
            df = datos_por_periodo[p]["inventario"].copy()
            if df is None or df.empty:
                continue
            df["Periodo"] = p
            if args.get("producto_contiene"):
                df = df[df["Producto"].str.contains(args["producto_contiene"], case=False, na=False)]
            if args.get("solo_con_ventas"):
                df = df[df["Total_Vendido"] > 0]
            partes.append(df)
        resultado = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame()
        if resultado.empty:
            return json.dumps({"resultados": []})
        cols = ["Periodo", "Producto", "Compra_Origen", "Costo_Unitario", "Precio_Venta_Unitario",
                "Cantidad_Fisica", "Cantidad_Online", "Cantidad_Nomina", "Total_Vendido",
                "Ingresos_Totales", "Inventario_Final", "Utilidad_Bruta"]
        return json.dumps({"resultados": json.loads(resultado[cols].head(80).to_json(orient="records", force_ascii=False))})

    if nombre == "consultar_retribucion_fondo":
        partes = []
        for p in periodos:
            r = datos_por_periodo[p]["retribucion"].copy()
            if r is None or r.empty:
                continue
            r["Periodo"] = p
            partes.append(r)
        resultado = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame()
        if resultado.empty:
            return json.dumps({"resultados": [], "total_a_retribuir": 0})
        cols = ["Periodo", "Producto", "Categoria", "Total_Vendido", "Tasa", "Retribucion"]
        return json.dumps({
            "resultados": json.loads(resultado[cols].to_json(orient="records", force_ascii=False)),
            "total_a_retribuir": float(resultado["Retribucion"].sum(skipna=True)),
        })

    return json.dumps({"error": f"herramienta desconocida: {nombre}"})


def preguntar_ia_con_herramientas(pregunta, api_key, periodos_seleccionados, datos_por_periodo, historial=None):
    cliente = Groq(api_key=api_key)
    mensajes = [{
        "role": "system",
        "content": (
            "Eres un analista de datos para la Tienda Virtual UCN. Tienes herramientas para consultar "
            "pedidos, inventario y retribución al Fondo de Empleados con precisión — úsalas en vez de adivinar "
            "cifras. Si una consulta no devuelve resultados, dilo claramente en vez de inventar. "
            "Responde en español, de forma breve y directa."
        ),
    }]
    if historial:
        mensajes.extend(historial)
    mensajes.append({"role": "user", "content": pregunta})

    herramientas = definir_herramientas_ia()
    for _ in range(5):
        respuesta = cliente.chat.completions.create(
            model=MODELO_GROQ, messages=mensajes, tools=herramientas, tool_choice="auto",
            temperature=0.2, max_tokens=800,
        )
        msg = respuesta.choices[0].message
        if not msg.tool_calls:
            return msg.content
        mensajes.append({
            "role": "assistant",
            "content": msg.content or "",
            "tool_calls": [
                {"id": tc.id, "type": "function", "function": {"name": tc.function.name, "arguments": tc.function.arguments}}
                for tc in msg.tool_calls
            ],
        })
        for tc in msg.tool_calls:
            try:
                args = json.loads(tc.function.arguments or "{}")
            except json.JSONDecodeError:
                args = {}
            resultado = ejecutar_herramienta_ia(tc.function.name, args, periodos_seleccionados, datos_por_periodo)
            mensajes.append({"role": "tool", "tool_call_id": tc.id, "content": resultado})

    return "No pude completar la consulta después de varios intentos — intenta reformular la pregunta."


def generar_resumen_ia(periodo, contexto, api_key):
    cliente = Groq(api_key=api_key)
    mensajes = [
        {
            "role": "system",
            "content": (
                "Eres un analista de negocio para la Tienda Virtual UCN. Escribe un resumen ejecutivo "
                "breve (3-5 párrafos cortos) del desempeño del mes con base en los datos entregados: "
                "qué se vendió, qué canal predominó, hallazgos del control de calidad y de la retribución "
                "al Fondo, y 2-3 recomendaciones concretas. Español, tono profesional y directo, sin inventar cifras."
            ),
        },
        {"role": "user", "content": f"DATOS DEL PERIODO {periodo}:\n{contexto}"},
    ]
    respuesta = cliente.chat.completions.create(model=MODELO_GROQ, messages=mensajes, temperature=0.4, max_tokens=900)
    return respuesta.choices[0].message.content
