"""
Supabase Storage para los comprobantes (opcional). Si no se configuran SUPABASE_URL y
SUPABASE_SERVICE_KEY, las fotos se guardan en la base de datos.
"""

import json
import urllib.error
import urllib.request
import uuid

import streamlit as st

BUCKET = "comprobantes"
PREFIJO = f"{BUCKET}/"


class ErrorAlmacen(Exception):
    pass


def _config():
    try:
        url = str(st.secrets.get("SUPABASE_URL", "")).rstrip("/")
        clave = str(st.secrets.get("SUPABASE_SERVICE_KEY", ""))
    except Exception:
        return None
    return (url, clave) if url and clave else None


def configurado():
    return _config() is not None


def _pedir(metodo, camino, datos=None, tipo=None):
    config = _config()
    if config is None:
        raise ErrorAlmacen("Supabase Storage no está configurado.")
    url, clave = config
    cabeceras = {"apikey": clave}
    if clave.startswith("eyJ"):  # las claves antiguas (JWT) también van en Authorization
        cabeceras["Authorization"] = f"Bearer {clave}"
    if tipo:
        cabeceras["Content-Type"] = tipo
    peticion = urllib.request.Request(f"{url}/storage/v1/{camino}", data=datos, headers=cabeceras, method=metodo)
    try:
        with urllib.request.urlopen(peticion, timeout=20) as respuesta:
            return respuesta.read()
    except urllib.error.HTTPError as e:
        raise ErrorAlmacen(f"Storage respondió {e.code}: {e.read()[:200].decode(errors='replace')}") from e
    except OSError as e:
        raise ErrorAlmacen(f"No se pudo conectar con Storage: {e}") from e


def _asegurar_bucket_privado():
    try:
        info = json.loads(_pedir("GET", f"bucket/{BUCKET}"))
    except ErrorAlmacen:
        cuerpo = json.dumps({"id": BUCKET, "name": BUCKET, "public": False}).encode()
        _pedir("POST", "bucket", cuerpo, "application/json")
        return
    if info.get("public"):
        raise ErrorAlmacen(f"El bucket '{BUCKET}' es público. Hazlo privado en Supabase antes de usarlo.")


def guardar(jpg):
    """Sube la imagen y devuelve su ruta dentro de Storage."""
    _asegurar_bucket_privado()
    ruta = f"{PREFIJO}{uuid.uuid4().hex}.jpg"
    _pedir("POST", f"object/{ruta}", jpg, "image/jpeg")
    return ruta


def leer(ruta):
    return _pedir("GET", f"object/{ruta}")


def borrar(ruta):
    _pedir("DELETE", f"object/{ruta}")
