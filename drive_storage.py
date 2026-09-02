"""
Almacenamiento del Excel Maestro en Google Drive.

Reemplaza la carga y descarga manual del archivo: la app descarga el
Maestro más reciente desde Drive al empezar a procesar, y sube la
versión actualizada al mismo archivo al terminar.

Requiere en st.secrets:
    st.secrets["gcp_service_account"]
    st.secrets["drive_maestro_file_id"]
"""
import io
import time
import streamlit as st

try:
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
except ImportError:
    Credentials = None
    build = None
    MediaIoBaseDownload = None
    MediaIoBaseUpload = None

SCOPES_DRIVE = ["https://www.googleapis.com/auth/drive"]
MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


# -----------------------------------------------------------------------
# REINTENTOS ANTE ERRORES TRANSITORIOS DE LA API DE GOOGLE DRIVE
# -----------------------------------------------------------------------
def _es_error_transitorio(excepcion):
    """Heurística simple: ¿es un error pasajero de Google (503/429/5xx) que vale la pena reintentar?"""
    texto = str(excepcion)
    return any(codigo in texto for codigo in ("503", "429", "500", "502", "504"))


def _con_reintentos(func, intentos=3, espera_base=2):
    """
    Ejecuta func() reintentando ante errores transitorios de la API de
    Google Drive (ej. "503: The service is currently unavailable"), con
    espera creciente entre intentos. Errores que no son transitorios
    (permisos, archivo no encontrado, etc.) se relanzan de inmediato.
    """
    for intento in range(1, intentos + 1):
        try:
            return func()
        except Exception as e:
            if intento == intentos or not _es_error_transitorio(e):
                raise
            time.sleep(espera_base * intento)


def get_drive_service():
    if build is None:
        return None
    try:
        creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=SCOPES_DRIVE)
        return build("drive", "v3", credentials=creds)
    except Exception as e:
        st.error(f"⚠️ Error de conexión a Google Drive: {e}")
        return None


def descargar_maestro_desde_drive():
    """Descarga el Excel Maestro desde Drive y devuelve un BytesIO listo para pd.read_excel()."""
    servicio = get_drive_service()
    if servicio is None:
        raise RuntimeError("No se pudo conectar a Google Drive.")

    file_id = st.secrets["drive_maestro_file_id"]

    def _intento_descarga():
        solicitud = servicio.files().get_media(fileId=file_id)
        buffer = io.BytesIO()
        descargador = MediaIoBaseDownload(buffer, solicitud)
        completado = False
        while not completado:
            _, completado = descargador.next_chunk()
        buffer.seek(0)
        return buffer

    return _con_reintentos(_intento_descarga)


def subir_maestro_a_drive(buffer_excel):
    """Sube (sobrescribe) el Excel Maestro actualizado al mismo archivo en Drive."""
    servicio = get_drive_service()
    if servicio is None:
        raise RuntimeError("No se pudo conectar a Google Drive para guardar el Maestro.")

    file_id = st.secrets["drive_maestro_file_id"]

    def _intento_subida():
        buffer_excel.seek(0)
        media = MediaIoBaseUpload(buffer_excel, mimetype=MIME_XLSX, resumable=True)
        servicio.files().update(fileId=file_id, media_body=media).execute()

    _con_reintentos(_intento_subida)
    # Dejamos el buffer listo para lectura otra vez (ej: el botón de descarga
    # en pantalla usa este mismo objeto después de subirlo a Drive).
    buffer_excel.seek(0)
