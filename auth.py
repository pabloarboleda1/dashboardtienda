"""Contraseña de acceso. Se configura con el secret APP_PASSWORD."""

import hmac
import time

import streamlit as st

MAX_FALLOS = 10
VENTANA_SEGUNDOS = 300


@st.cache_resource
def _fallos():
    return []  # momentos de los intentos fallidos, compartidos entre todas las sesiones


def requerir_acceso():
    """Detiene la app mientras no se haya escrito la contraseña correcta."""
    try:
        clave = str(st.secrets.get("APP_PASSWORD", ""))
    except Exception:
        clave = ""
    if not clave:
        st.error("Falta configurar la contraseña de la tienda.")
        st.markdown("Agrega esta línea en los **Secrets** de la app (o en `.streamlit/secrets.toml`) y recarga:")
        st.code('APP_PASSWORD = "escribe-aqui-una-clave-larga"', language="toml")
        st.stop()

    if st.session_state.get("autenticado"):
        if st.sidebar.button("🔒 Cerrar sesión", width="stretch"):
            st.session_state.clear()
            st.rerun()
        return

    _, centro, _ = st.columns([1, 1.2, 1])
    with centro:
        st.title("🎓 Tienda Virtual UCN")
        with st.form("acceso"):
            intento = st.text_input("Contraseña", type="password")
            entrar = st.form_submit_button("Entrar", type="primary", width="stretch")
        if entrar:
            fallos = _fallos()
            ahora = time.time()
            fallos[:] = [t for t in fallos if ahora - t < VENTANA_SEGUNDOS]
            if len(fallos) >= MAX_FALLOS:
                st.error("Demasiados intentos fallidos. Espera 5 minutos.")
            elif hmac.compare_digest(intento.encode(), clave.encode()):
                st.session_state["autenticado"] = True
                st.rerun()
            else:
                fallos.append(ahora)
                time.sleep(1)
                st.error("Contraseña incorrecta.")
    st.stop()
