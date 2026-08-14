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
    solicitud = servicio.files().get_media(fileId=file_id)
    buffer = io.BytesIO()
    descargador = MediaIoBaseDownload(buffer, solicitud)
    completado = False
    while not completado:
        _, completado = descargador.next_chunk()
    buffer.seek(0)
    return buffer


def subir_maestro_a_drive(buffer_excel):
    """Sube (sobrescribe) el Excel Maestro actualizado al mismo archivo en Drive."""
    servicio = get_drive_service()
    if servicio is None:
        raise RuntimeError("No se pudo conectar a Google Drive para guardar el Maestro.")

    file_id = st.secrets["drive_maestro_file_id"]
    buffer_excel.seek(0)
    media = MediaIoBaseUpload(buffer_excel, mimetype=MIME_XLSX, resumable=True)
    servicio.files().update(fileId=file_id, media_body=media).execute()
    # Dejamos el buffer listo para lectura otra vez (ej: el botón de descarga
    # en pantalla usa este mismo objeto después de subirlo a Drive).
    buffer_excel.seek(0)
