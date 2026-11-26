# Cómo instalar esta versión

1. **Copia de seguridad** de la base de datos en Supabase.
2. En Streamlit Cloud → *Settings → Secrets*, agrega `APP_PASSWORD` (deja tu `DATABASE_URL` como está).
   Sin la contraseña la app no abre. Ver `.streamlit/secrets.toml.example`.
3. Sube a GitHub **todos** los archivos en un solo commit, respetando las carpetas.
4. No hay que borrar nada: `paginas/reporte_ventas.py` se reemplaza (el análisis de Excel ahora está en
   `paginas/analisis_excel.py`).
5. En Streamlit Cloud, **Reboot app**. Al conectar se crean las tablas y columnas nuevas.
6. Abre la app, entra a *Registro de Ventas* y haz una venta de prueba (luego anúlala).
7. En Supabase → *SQL Editor*, ejecuta `supabase/seguridad_rls.sql`.
8. Opcional, fotos en Storage: agrega `SUPABASE_URL` y `SUPABASE_SERVICE_KEY` en los Secrets, reinicia
   y, en *Reporte de Ventas → Almacenamiento de comprobantes*, mueve las fotos existentes.

Las versiones de `requirements.txt` requieren Python 3.11 o superior.
